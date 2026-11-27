"""Lê uma pasta de XMLs de NF-e e gera uma planilha Excel consolidada.

Uso:
    python nfe_para_excel.py PASTA_DOS_XML -o saida/notas.xlsx

A planilha sai com quatro abas:
    Notas        uma linha por nota fiscal
    Itens        uma linha por item de nota
    Resumo       total por emitente e por mês
    Conferência  tudo que merece atenção (arquivo ilegível, nota duplicada,
                 soma dos itens diferente do total, chave ou CNPJ inválido,
                 nota sem protocolo de autorização)
"""
from __future__ import annotations

import argparse
import itertools
import sys
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

TOLERANCIA = Decimal("0.01")


# --------------------------------------------------------------------------
# Validações de documentos
# --------------------------------------------------------------------------

def dv_chave(chave43: str) -> str:
    """Dígito verificador da chave de acesso (módulo 11, pesos de 2 a 9)."""
    pesos = itertools.cycle(range(2, 10))
    soma = sum(int(d) * p for d, p in zip(reversed(chave43), pesos))
    resto = soma % 11
    return "0" if resto in (0, 1) else str(11 - resto)


def chave_valida(chave: str) -> bool:
    return len(chave) == 44 and chave.isdigit() and dv_chave(chave[:43]) == chave[43]


def dv_cnpj(base12: str) -> str:
    """Os dois dígitos verificadores de um CNPJ a partir dos 12 primeiros."""

    def digito(numeros: str, pesos: list[int]) -> str:
        resto = sum(int(n) * p for n, p in zip(numeros, pesos)) % 11
        return "0" if resto < 2 else str(11 - resto)

    d1 = digito(base12, [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
    d2 = digito(base12 + d1, [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
    return d1 + d2


def cnpj_valido(cnpj: str) -> bool:
    if len(cnpj) != 14 or not cnpj.isdigit() or len(set(cnpj)) == 1:
        return False
    return dv_cnpj(cnpj[:12]) == cnpj[12:]


def formatar_cnpj(cnpj: str) -> str:
    if len(cnpj) != 14:
        return cnpj
    return f"{cnpj[:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:]}"


def formatar_reais(valor: Decimal) -> str:
    """1234567.8 -> 'R$ 1.234.567,80'."""
    texto = f"{valor:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")
    return f"R$ {texto}"


# --------------------------------------------------------------------------
# Modelo de dados
# --------------------------------------------------------------------------

@dataclass
class Item:
    numero: int
    codigo: str
    descricao: str
    ncm: str
    cfop: str
    unidade: str
    quantidade: Decimal
    valor_unitario: Decimal
    valor_total: Decimal


@dataclass
class Nota:
    arquivo: str
    chave: str
    numero: str
    serie: str
    emissao: date | None
    natureza: str
    emitente_doc: str
    emitente_nome: str
    emitente_uf: str
    destinatario_doc: str
    destinatario_nome: str
    valor_produtos: Decimal
    valor_frete: Decimal
    valor_desconto: Decimal
    valor_icms: Decimal
    valor_nota: Decimal
    situacao: str
    itens: list[Item] = field(default_factory=list)


@dataclass
class Problema:
    arquivo: str
    tipo: str
    detalhe: str


@dataclass
class Resultado:
    notas: list[Nota] = field(default_factory=list)
    problemas: list[Problema] = field(default_factory=list)
    arquivos_lidos: int = 0


class ErroLeitura(Exception):
    """O arquivo não pôde ser interpretado como NF-e."""


# --------------------------------------------------------------------------
# Leitura do XML
# --------------------------------------------------------------------------

def _sem_namespace(raiz: ET.Element) -> ET.Element:
    for elemento in raiz.iter():
        if isinstance(elemento.tag, str) and "}" in elemento.tag:
            elemento.tag = elemento.tag.split("}", 1)[1]
    return raiz


def _texto(elemento: ET.Element | None, caminho: str, padrao: str = "") -> str:
    if elemento is None:
        return padrao
    achado = elemento.find(caminho)
    if achado is None or achado.text is None:
        return padrao
    return achado.text.strip()


def _decimal(elemento: ET.Element | None, caminho: str) -> Decimal:
    texto = _texto(elemento, caminho)
    if not texto:
        return Decimal("0")
    try:
        return Decimal(texto)
    except InvalidOperation as erro:
        raise ErroLeitura(f"valor numérico inválido em {caminho}: {texto!r}") from erro


def _data(texto: str) -> date | None:
    if not texto:
        return None
    try:
        return datetime.fromisoformat(texto).date()
    except ValueError:
        return None


def ler_nota(caminho: Path) -> Nota:
    """Interpreta um arquivo XML de NF-e (com ou sem protocolo de autorização)."""
    try:
        raiz = _sem_namespace(ET.parse(caminho).getroot())
    except ET.ParseError as erro:
        raise ErroLeitura(f"XML malformado ({erro})") from erro

    if raiz.tag == "nfeProc":
        inf = raiz.find("NFe/infNFe")
        protocolo = raiz.find("protNFe/infProt")
    elif raiz.tag == "NFe":
        inf = raiz.find("infNFe")
        protocolo = None
    else:
        raise ErroLeitura(f"não é uma NF-e (elemento raiz: {raiz.tag})")
    if inf is None:
        raise ErroLeitura("NF-e sem o bloco infNFe")

    chave = _texto(protocolo, "chNFe") or inf.get("Id", "").removeprefix("NFe")
    if protocolo is None:
        situacao = "Sem protocolo de autorização"
    else:
        codigo = _texto(protocolo, "cStat")
        situacao = "Autorizada" if codigo == "100" else f"{codigo} - {_texto(protocolo, 'xMotivo')}"

    ide, emit, dest = inf.find("ide"), inf.find("emit"), inf.find("dest")
    totais = inf.find("total/ICMSTot")

    nota = Nota(
        arquivo=caminho.name,
        chave=chave,
        numero=_texto(ide, "nNF"),
        serie=_texto(ide, "serie"),
        emissao=_data(_texto(ide, "dhEmi") or _texto(ide, "dEmi")),
        natureza=_texto(ide, "natOp"),
        emitente_doc=_texto(emit, "CNPJ") or _texto(emit, "CPF"),
        emitente_nome=_texto(emit, "xNome"),
        emitente_uf=_texto(emit, "enderEmit/UF"),
        destinatario_doc=_texto(dest, "CNPJ") or _texto(dest, "CPF"),
        destinatario_nome=_texto(dest, "xNome"),
        valor_produtos=_decimal(totais, "vProd"),
        valor_frete=_decimal(totais, "vFrete"),
        valor_desconto=_decimal(totais, "vDesc"),
        valor_icms=_decimal(totais, "vICMS"),
        valor_nota=_decimal(totais, "vNF"),
        situacao=situacao,
    )
    for det in inf.findall("det"):
        prod = det.find("prod")
        nota.itens.append(
            Item(
                numero=int(det.get("nItem", "0") or 0),
                codigo=_texto(prod, "cProd"),
                descricao=_texto(prod, "xProd"),
                ncm=_texto(prod, "NCM"),
                cfop=_texto(prod, "CFOP"),
                unidade=_texto(prod, "uCom"),
                quantidade=_decimal(prod, "qCom"),
                valor_unitario=_decimal(prod, "vUnCom"),
                valor_total=_decimal(prod, "vProd"),
            )
        )
    return nota


def conferir(nota: Nota) -> list[Problema]:
    """Regras de conferência aplicadas a cada nota lida."""
    problemas = []

    def anotar(tipo: str, detalhe: str) -> None:
        problemas.append(Problema(nota.arquivo, tipo, detalhe))

    if not chave_valida(nota.chave):
        anotar("Chave de acesso inválida", f"chave lida: {nota.chave or '(vazia)'}")
    if len(nota.emitente_doc) == 14 and not cnpj_valido(nota.emitente_doc):
        anotar("CNPJ do emitente inválido", formatar_cnpj(nota.emitente_doc))
    soma_itens = sum((item.valor_total for item in nota.itens), Decimal("0"))
    if abs(soma_itens - nota.valor_produtos) > TOLERANCIA:
        anotar(
            "Soma dos itens difere do total",
            f"itens somam {formatar_reais(soma_itens)}, total de produtos informa {formatar_reais(nota.valor_produtos)}",
        )
    if nota.situacao != "Autorizada":
        anotar("Situação da nota", nota.situacao)
    if nota.emissao is None:
        anotar("Data de emissão ausente", "campo dhEmi não encontrado ou ilegível")
    return problemas


def processar_pasta(pasta: Path) -> Resultado:
    """Lê todos os .xml da pasta (e subpastas) e devolve notas e problemas."""
    resultado = Resultado()
    vistas: dict[str, str] = {}
    for caminho in sorted(pasta.rglob("*.xml")):
        resultado.arquivos_lidos += 1
        try:
            nota = ler_nota(caminho)
        except ErroLeitura as erro:
            resultado.problemas.append(Problema(caminho.name, "Arquivo não lido", str(erro)))
            continue
        if nota.chave and nota.chave in vistas:
            resultado.problemas.append(
                Problema(caminho.name, "Nota duplicada", f"mesma chave de {vistas[nota.chave]}; ignorada nos totais")
            )
            continue
        if nota.chave:
            vistas[nota.chave] = caminho.name
        resultado.notas.append(nota)
        resultado.problemas.extend(conferir(nota))
    return resultado


# --------------------------------------------------------------------------
# Gravação da planilha
# --------------------------------------------------------------------------

_CABECALHO = PatternFill("solid", start_color="1F4E78")
_FONTE_CABECALHO = Font(bold=True, color="FFFFFF")
_FONTE_TOTAL = Font(bold=True)
_DINHEIRO = "#,##0.00"
_QUANTIDADE = "#,##0.####"
_DATA = "DD/MM/YYYY"


def _aba(livro: Workbook, titulo: str, colunas: list[tuple[str, int, str | None]], linhas: list[list]):
    """Cria uma aba com cabeçalho formatado, filtro e painel congelado."""
    aba = livro.create_sheet(titulo)
    aba.append([nome for nome, _, _ in colunas])
    for linha in linhas:
        aba.append(linha)
    for indice, (_, largura, formato) in enumerate(colunas, start=1):
        letra = get_column_letter(indice)
        aba.column_dimensions[letra].width = largura
        celula = aba.cell(row=1, column=indice)
        celula.fill, celula.font = _CABECALHO, _FONTE_CABECALHO
        celula.alignment = Alignment(vertical="center", wrap_text=True)
        if formato:
            for linha_idx in range(2, aba.max_row + 1):
                aba.cell(row=linha_idx, column=indice).number_format = formato
    aba.freeze_panes = "A2"
    if linhas:
        aba.auto_filter.ref = aba.dimensions
    return aba


def gravar_excel(resultado: Resultado, destino: Path) -> None:
    livro = Workbook()
    livro.remove(livro.active)
    notas = sorted(resultado.notas, key=lambda n: (n.emissao or date.min, n.emitente_nome, n.numero))

    _aba(
        livro,
        "Notas",
        [
            ("Emissão", 12, _DATA), ("Número", 10, None), ("Série", 7, None),
            ("Emitente", 38, None), ("CNPJ emitente", 20, None), ("UF", 5, None),
            ("Destinatário", 34, None), ("Natureza da operação", 28, None),
            ("Produtos (R$)", 15, _DINHEIRO), ("Frete (R$)", 12, _DINHEIRO),
            ("Desconto (R$)", 14, _DINHEIRO), ("ICMS (R$)", 12, _DINHEIRO),
            ("Total da nota (R$)", 17, _DINHEIRO), ("Itens", 7, None),
            ("Situação", 26, None), ("Chave de acesso", 48, None), ("Arquivo", 32, None),
        ],
        [
            [
                n.emissao, n.numero, n.serie, n.emitente_nome, formatar_cnpj(n.emitente_doc),
                n.emitente_uf, n.destinatario_nome, n.natureza, float(n.valor_produtos),
                float(n.valor_frete), float(n.valor_desconto), float(n.valor_icms),
                float(n.valor_nota), len(n.itens), n.situacao, n.chave, n.arquivo,
            ]
            for n in notas
        ],
    )

    _aba(
        livro,
        "Itens",
        [
            ("Emissão", 12, _DATA), ("Nota", 10, None), ("Emitente", 38, None), ("Item", 6, None),
            ("Código", 12, None), ("Descrição", 40, None), ("NCM", 11, None), ("CFOP", 7, None),
            ("Unidade", 9, None), ("Quantidade", 12, _QUANTIDADE),
            ("Valor unitário (R$)", 17, _DINHEIRO), ("Valor do item (R$)", 17, _DINHEIRO),
        ],
        [
            [
                n.emissao, n.numero, n.emitente_nome, i.numero, i.codigo, i.descricao, i.ncm,
                i.cfop, i.unidade, float(i.quantidade), float(i.valor_unitario), float(i.valor_total),
            ]
            for n in notas
            for i in n.itens
        ],
    )

    por_grupo: dict[tuple[str, str, str], list[Decimal]] = defaultdict(lambda: [Decimal("0"), Decimal("0")])
    for n in resultado.notas:
        mes = n.emissao.strftime("%Y-%m") if n.emissao else "sem data"
        grupo = por_grupo[(mes, n.emitente_nome, formatar_cnpj(n.emitente_doc))]
        grupo[0] += 1
        grupo[1] += n.valor_nota
    linhas_resumo = [[mes, nome, doc, int(qtd), float(total)] for (mes, nome, doc), (qtd, total) in sorted(por_grupo.items())]
    resumo = _aba(
        livro,
        "Resumo",
        [("Mês", 10, None), ("Emitente", 38, None), ("CNPJ emitente", 20, None),
         ("Notas", 8, None), ("Total (R$)", 16, _DINHEIRO)],
        linhas_resumo,
    )
    resumo.append(["Total geral", "", "", len(resultado.notas), float(sum((n.valor_nota for n in resultado.notas), Decimal("0")))])
    for celula in resumo[resumo.max_row]:
        celula.font = _FONTE_TOTAL
    resumo.cell(row=resumo.max_row, column=5).number_format = _DINHEIRO

    _aba(
        livro,
        "Conferência",
        [("Arquivo", 32, None), ("O que foi encontrado", 32, None), ("Detalhe", 80, None)],
        [[p.arquivo, p.tipo, p.detalhe] for p in resultado.problemas],
    )

    destino.parent.mkdir(parents=True, exist_ok=True)
    livro.save(destino)


# --------------------------------------------------------------------------
# Linha de comando
# --------------------------------------------------------------------------

def main(argumentos: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Consolida XMLs de NF-e em uma planilha Excel.")
    parser.add_argument("pasta", type=Path, help="pasta com os arquivos .xml (subpastas incluídas)")
    parser.add_argument("-o", "--saida", type=Path, default=Path("saida/notas.xlsx"), help="arquivo .xlsx de destino")
    opcoes = parser.parse_args(argumentos)

    if not opcoes.pasta.is_dir():
        print(f"Pasta não encontrada: {opcoes.pasta}", file=sys.stderr)
        return 2

    resultado = processar_pasta(opcoes.pasta)
    try:
        gravar_excel(resultado, opcoes.saida)
    except PermissionError:
        print(f"Não foi possível gravar {opcoes.saida}. Feche a planilha no Excel e rode de novo.", file=sys.stderr)
        return 1

    total = sum((n.valor_nota for n in resultado.notas), Decimal("0"))
    print(f"Arquivos lidos:      {resultado.arquivos_lidos}")
    print(f"Notas consolidadas:  {len(resultado.notas)}")
    print(f"Valor total:         {formatar_reais(total)}")
    print(f"Pontos de atenção:   {len(resultado.problemas)} (aba Conferência)")
    print(f"Planilha gravada em: {opcoes.saida}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

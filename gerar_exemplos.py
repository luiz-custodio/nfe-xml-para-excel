"""Gera XMLs sintéticos no layout da NF-e 4.00 para demonstrar o conversor.

Todos os dados são fictícios: empresas, CNPJs, produtos e valores são
sorteados a partir de uma semente fixa, então o resultado é sempre o mesmo.
Os arquivos trazem um subconjunto dos campos da NF-e e não têm assinatura
digital; servem só para demonstração e testes.

Além das notas normais, o conjunto inclui de propósito os casos que a aba
"Conferência" deve apontar: arquivo truncado, nota duplicada, soma dos itens
diferente do total, chave de acesso com dígito errado, nota sem protocolo e
um XML que não é NF-e.

Uso:
    python gerar_exemplos.py            # grava em ./exemplos
    python gerar_exemplos.py outra_pasta
"""
from __future__ import annotations

import random
import shutil
import sys
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from pathlib import Path
from xml.sax.saxutils import escape

from nfe_para_excel import dv_chave, dv_cnpj

NAMESPACE = "http://www.portalfiscal.inf.br/nfe"
FUSO = timezone(timedelta(hours=-3))
CODIGO_UF = {"RS": "43", "SC": "42", "PR": "41", "SP": "35"}

EMITENTES = [
    ("Aurora Materiais de Escritório Ltda", "RS", "Porto Alegre"),
    ("Cedro Embalagens Indústria e Comércio S.A.", "SC", "Joinville"),
    ("Papelaria Horizonte Distribuidora Ltda", "PR", "Curitiba"),
    ("Ferragens Monte Claro Ltda", "RS", "Caxias do Sul"),
    ("Límpido Produtos de Limpeza Ltda", "SP", "Campinas"),
]
DESTINATARIO = "Oficina Modelo Comércio de Peças Ltda"

PRODUTOS = [
    ("Papel sulfite A4 75g, resma 500 folhas", "48025610", "RS", "24.90"),
    ("Caixa de papelão 40x30x30", "48191000", "UN", "6.35"),
    ("Fita adesiva transparente 45mm x 100m", "39191010", "RL", "5.80"),
    ("Caneta esferográfica azul, caixa com 50", "96081000", "CX", "38.00"),
    ("Parafuso sextavado 1/4 x 2, cento", "73181500", "CT", "21.40"),
    ("Detergente neutro 5 litros", "34022000", "GL", "17.25"),
    ("Luva nitrílica, caixa com 100", "40151900", "CX", "42.70"),
    ("Etiqueta adesiva 100x50, rolo", "48211000", "RL", "13.10"),
    ("Toner compatível preto", "84439933", "UN", "89.90"),
    ("Pano multiuso, pacote com 5", "63071000", "PC", "9.60"),
]


def _cnpj(sorteio: random.Random) -> str:
    base = f"{sorteio.randrange(10_000_000, 99_999_999)}0001"
    return base + dv_cnpj(base)


def _chave(uf: str, emissao: datetime, cnpj: str, serie: int, numero: int, codigo: int) -> str:
    chave43 = f"{CODIGO_UF[uf]}{emissao:%y%m}{cnpj}55{serie:03d}{numero:09d}1{codigo:08d}"
    return chave43 + dv_chave(chave43)


def _xml_nota(*, chave, uf, municipio, emit_cnpj, emit_nome, dest_cnpj, emissao, serie, numero,
              codigo, itens, total_produtos, frete, desconto, com_protocolo=True) -> str:
    base_icms = total_produtos - desconto
    icms = (base_icms * Decimal("0.12")).quantize(Decimal("0.01"))
    total_nota = total_produtos - desconto + frete

    detalhes = []
    for indice, (cod, descricao, ncm, unidade, quantidade, unitario, total_item) in enumerate(itens, start=1):
        detalhes.append(
            f'      <det nItem="{indice}">\n'
            f"        <prod><cProd>{cod}</cProd><cEAN>SEM GTIN</cEAN><xProd>{escape(descricao)}</xProd>"
            f"<NCM>{ncm}</NCM><CFOP>5102</CFOP><uCom>{unidade}</uCom><qCom>{quantidade:.4f}</qCom>"
            f"<vUnCom>{unitario:.4f}</vUnCom><vProd>{total_item:.2f}</vProd></prod>\n"
            f"      </det>"
        )

    nfe = (
        f'  <NFe xmlns="{NAMESPACE}">\n'
        f'    <infNFe Id="NFe{chave}" versao="4.00">\n'
        f"      <ide><cUF>{CODIGO_UF[uf]}</cUF><cNF>{codigo:08d}</cNF><natOp>Venda de mercadoria</natOp>"
        f"<mod>55</mod><serie>{serie}</serie><nNF>{numero}</nNF><dhEmi>{emissao.isoformat()}</dhEmi>"
        f"<tpNF>1</tpNF><tpAmb>2</tpAmb></ide>\n"
        f"      <emit><CNPJ>{emit_cnpj}</CNPJ><xNome>{escape(emit_nome)}</xNome>"
        f"<enderEmit><xMun>{escape(municipio)}</xMun><UF>{uf}</UF></enderEmit></emit>\n"
        f"      <dest><CNPJ>{dest_cnpj}</CNPJ><xNome>{escape(DESTINATARIO)}</xNome></dest>\n"
        + "\n".join(detalhes) + "\n"
        f"      <total><ICMSTot><vBC>{base_icms:.2f}</vBC><vICMS>{icms:.2f}</vICMS>"
        f"<vProd>{total_produtos:.2f}</vProd><vFrete>{frete:.2f}</vFrete><vDesc>{desconto:.2f}</vDesc>"
        f"<vNF>{total_nota:.2f}</vNF></ICMSTot></total>\n"
        f"    </infNFe>\n"
        f"  </NFe>\n"
    )
    if not com_protocolo:
        return '<?xml version="1.0" encoding="UTF-8"?>\n' + nfe.replace("  <NFe", "<NFe", 1)
    recebimento = emissao + timedelta(minutes=2)
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<nfeProc versao="4.00" xmlns="{NAMESPACE}">\n'
        f"{nfe}"
        f'  <protNFe versao="4.00"><infProt><tpAmb>2</tpAmb><chNFe>{chave}</chNFe>'
        f"<dhRecbto>{recebimento.isoformat()}</dhRecbto><nProt>{CODIGO_UF[uf]}{codigo:013d}</nProt>"
        f"<cStat>100</cStat><xMotivo>Autorizado o uso da NF-e</xMotivo></infProt></protNFe>\n"
        "</nfeProc>\n"
    )


def gerar(destino: Path, quantidade: int = 24, semente: int = 2026) -> list[Path]:
    """Grava os XMLs de exemplo em `destino` e devolve a lista de arquivos."""
    sorteio = random.Random(semente)
    if destino.exists():
        shutil.rmtree(destino)
    destino.mkdir(parents=True)

    emitentes = [(nome, uf, municipio, _cnpj(sorteio)) for nome, uf, municipio in EMITENTES]
    dest_cnpj = _cnpj(sorteio)
    proximo_numero = {cnpj: sorteio.randrange(1200, 9000) for *_, cnpj in emitentes}
    inicio = datetime(2026, 8, 3, 8, 0, tzinfo=FUSO)
    # Cada emitente avança no calendário a cada nota, para a numeração subir junto com a data.
    proxima_data = {cnpj: inicio + timedelta(days=sorteio.randrange(0, 10)) for *_, cnpj in emitentes}
    arquivos: list[Path] = []

    def nova_nota(indice: int, ajuste=None) -> tuple[str, str]:
        nome, uf, municipio, cnpj = emitentes[indice % len(emitentes)]
        emissao = proxima_data[cnpj] + timedelta(hours=sorteio.randrange(0, 9), minutes=sorteio.randrange(0, 60))
        proxima_data[cnpj] += timedelta(days=sorteio.randrange(6, 19))
        proximo_numero[cnpj] += sorteio.randrange(1, 40)
        numero, codigo = proximo_numero[cnpj], sorteio.randrange(10_000_000, 99_999_999)
        itens, total = [], Decimal("0")
        for produto in sorteio.sample(range(len(PRODUTOS)), k=sorteio.randrange(1, 5)):
            descricao, ncm, unidade, preco = PRODUTOS[produto]
            quantidade_item = Decimal(sorteio.randrange(1, 60))
            unitario = Decimal(preco)
            total_item = (quantidade_item * unitario).quantize(Decimal("0.01"))
            itens.append((f"P{produto + 1:03d}", descricao, ncm, unidade, quantidade_item, unitario, total_item))
            total += total_item
        frete = Decimal(sorteio.choice(["0.00", "0.00", "35.00", "58.50"]))
        desconto = Decimal(sorteio.choice(["0.00", "0.00", "0.00", "12.00"]))
        chave = _chave(uf, emissao, cnpj, 1, numero, codigo)
        parametros = dict(
            chave=chave, uf=uf, municipio=municipio, emit_cnpj=cnpj, emit_nome=nome, dest_cnpj=dest_cnpj,
            emissao=emissao, serie=1, numero=numero, codigo=codigo, itens=itens, total_produtos=total,
            frete=frete, desconto=desconto,
        )
        if ajuste is not None:
            parametros.update(ajuste(parametros))
        return parametros["chave"], _xml_nota(**parametros)

    def gravar(nome: str, conteudo: str) -> Path:
        caminho = destino / nome
        caminho.write_text(conteudo, encoding="utf-8")
        arquivos.append(caminho)
        return caminho

    ultimo_normal = ("", "")
    for indice in range(quantidade):
        chave, xml = nova_nota(indice)
        gravar(f"{chave}-procNFe.xml", xml)
        ultimo_normal = (chave, xml)

    # Casos que a aba "Conferência" deve apontar
    gravar(f"copia de {ultimo_normal[0]}-procNFe.xml", ultimo_normal[1])

    chave, xml = nova_nota(1, ajuste=lambda p: {"total_produtos": p["total_produtos"] + Decimal("100.00")})
    gravar(f"{chave}-procNFe.xml", xml)

    def chave_com_digito_errado(p: dict) -> dict:
        digito = (int(p["chave"][-1]) + 1) % 10
        return {"chave": p["chave"][:-1] + str(digito)}

    chave, xml = nova_nota(2, ajuste=chave_com_digito_errado)
    gravar(f"{chave}-procNFe.xml", xml)

    chave, xml = nova_nota(3, ajuste=lambda p: {"com_protocolo": False})
    gravar(f"{chave}-nfe.xml", xml)

    chave, xml = nova_nota(4)
    gravar(f"{chave}-procNFe-truncado.xml", xml[: len(xml) // 2])

    gravar(
        "retorno-de-outro-sistema.xml",
        '<?xml version="1.0" encoding="UTF-8"?>\n<retorno><codigo>0</codigo><mensagem>ok</mensagem></retorno>\n',
    )
    return arquivos


if __name__ == "__main__":
    pasta = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "exemplos"
    gerados = gerar(pasta)
    print(f"{len(gerados)} arquivos gravados em {pasta}")

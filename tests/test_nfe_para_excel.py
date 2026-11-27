from decimal import Decimal
from pathlib import Path
import sys

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import gerar_exemplos
import nfe_para_excel as nfe


@pytest.fixture(scope="module")
def pasta(tmp_path_factory) -> Path:
    destino = tmp_path_factory.mktemp("xml") / "exemplos"
    gerar_exemplos.gerar(destino)
    return destino


@pytest.fixture(scope="module")
def resultado(pasta) -> nfe.Resultado:
    return nfe.processar_pasta(pasta)


def test_digito_da_chave_de_acesso():
    # Exemplo calculado à mão: pesos 2..9 da direita para a esquerda, módulo 11.
    chave43 = "4326081234567800019555001000001234112345678"
    digito = nfe.dv_chave(chave43)
    assert nfe.chave_valida(chave43 + digito)
    errado = str((int(digito) + 1) % 10)
    assert not nfe.chave_valida(chave43 + errado)


def test_cnpj():
    assert nfe.dv_cnpj("112223330001") == "81"  # 11.222.333/0001-81, exemplo clássico de documentação
    assert nfe.cnpj_valido("11222333000181")
    assert not nfe.cnpj_valido("11222333000182")
    assert not nfe.cnpj_valido("00000000000000")
    assert nfe.formatar_cnpj("11222333000181") == "11.222.333/0001-81"


def test_valor_em_reais():
    assert nfe.formatar_reais(Decimal("1234567.8")) == "R$ 1.234.567,80"
    assert nfe.formatar_reais(Decimal("0")) == "R$ 0,00"


def test_contagem_de_arquivos_e_notas(pasta, resultado):
    arquivos = list(pasta.glob("*.xml"))
    assert resultado.arquivos_lidos == len(arquivos) == 30
    # 24 normais + soma errada + chave errada + sem protocolo = 27 notas;
    # ficam de fora a cópia duplicada, o arquivo truncado e o XML que não é NF-e.
    assert len(resultado.notas) == 27


def test_conferencia_aponta_cada_caso_plantado(resultado):
    tipos = sorted(p.tipo for p in resultado.problemas)
    assert tipos == sorted([
        "Nota duplicada",
        "Soma dos itens difere do total",
        "Chave de acesso inválida",
        "Situação da nota",
        "Arquivo não lido",  # truncado
        "Arquivo não lido",  # não é NF-e
    ])
    detalhes = {p.arquivo: p.detalhe for p in resultado.problemas if p.tipo == "Arquivo não lido"}
    assert "não é uma NF-e" in detalhes["retorno-de-outro-sistema.xml"]
    assert any("malformado" in d for d in detalhes.values())


def test_campos_de_uma_nota(resultado):
    nota = next(n for n in resultado.notas if n.situacao == "Autorizada" and nfe.chave_valida(n.chave))
    assert nota.emissao is not None and nota.emissao.year == 2026
    assert nfe.cnpj_valido(nota.emitente_doc)
    assert nota.itens, "a nota deve trazer itens"
    assert nota.valor_nota == nota.valor_produtos - nota.valor_desconto + nota.valor_frete


def test_nota_sem_protocolo_e_lida(resultado):
    sem_protocolo = [n for n in resultado.notas if n.situacao == "Sem protocolo de autorização"]
    assert len(sem_protocolo) == 1
    assert nfe.chave_valida(sem_protocolo[0].chave), "a chave vem do atributo Id quando não há protocolo"


def test_planilha_gerada_bate_com_as_notas(resultado, tmp_path):
    destino = tmp_path / "saida" / "notas.xlsx"
    nfe.gravar_excel(resultado, destino)
    livro = load_workbook(destino)
    assert livro.sheetnames == ["Notas", "Itens", "Resumo", "Conferência"]

    notas = livro["Notas"]
    assert notas.max_row == len(resultado.notas) + 1
    cabecalho = [c.value for c in notas[1]]
    coluna_total = cabecalho.index("Total da nota (R$)") + 1
    soma_planilha = sum(Decimal(str(notas.cell(row=r, column=coluna_total).value)) for r in range(2, notas.max_row + 1))
    soma_notas = sum(n.valor_nota for n in resultado.notas)
    assert soma_planilha == soma_notas

    resumo = livro["Resumo"]
    ultima = resumo.max_row
    assert resumo.cell(row=ultima, column=1).value == "Total geral"
    assert resumo.cell(row=ultima, column=4).value == len(resultado.notas)
    assert Decimal(str(resumo.cell(row=ultima, column=5).value)) == soma_notas

    assert livro["Itens"].max_row == sum(len(n.itens) for n in resultado.notas) + 1
    assert livro["Conferência"].max_row == len(resultado.problemas) + 1


def test_linha_de_comando(pasta, tmp_path, capsys):
    destino = tmp_path / "cli.xlsx"
    assert nfe.main([str(pasta), "-o", str(destino)]) == 0
    assert destino.exists()
    assert "Notas consolidadas:  27" in capsys.readouterr().out
    assert nfe.main([str(tmp_path / "nao-existe")]) == 2

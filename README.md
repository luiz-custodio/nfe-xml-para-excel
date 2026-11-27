# XML de NF-e para Excel

Lê uma pasta com XMLs de nota fiscal eletrônica e entrega uma planilha Excel consolidada, com uma aba de conferência que aponta o que precisa de atenção.

Feito para escritórios de contabilidade e para o financeiro ou compras de empresas que recebem dezenas ou centenas de notas por mês e hoje digitam ou copiam os dados à mão.

![Prévia das abas Resumo e Conferência](docs/previa.png)

*Prévia gerada a partir da planilha de exemplo deste repositório.*

## O que muda

| Hoje, à mão | Com a ferramenta |
|---|---|
| Abrir cada XML ou DANFE e copiar número, fornecedor, data e valor | Um comando lê a pasta inteira |
| Itens da nota ficam de fora ou em outra planilha | Aba própria com todos os itens, NCM, CFOP, quantidade e valor |
| Nota duplicada ou arquivo corrompido só aparece no fechamento | Aba "Conferência" lista o problema e o arquivo |

No conjunto de exemplo, 30 arquivos são lidos e conferidos em menos de um segundo.

## O que a planilha traz

- **Notas:** uma linha por nota, com emissão, número, emitente, CNPJ, destinatário, produtos, frete, desconto, ICMS, total, situação e chave de acesso.
- **Itens:** uma linha por item de cada nota.
- **Resumo:** quantidade de notas e valor total por emitente e por mês, com total geral.
- **Conferência:** o que foi encontrado em cada arquivo com problema.

As quatro abas saem com filtro, cabeçalho congelado e valores em formato numérico, prontas para tabela dinâmica ou para alimentar um painel.

## O que a conferência aponta

- Arquivo que não é NF-e ou está truncado.
- Nota duplicada (mesma chave de acesso em dois arquivos); a cópia não entra nos totais.
- Soma dos itens diferente do total de produtos.
- Chave de acesso ou CNPJ do emitente com dígito verificador errado.
- Nota sem protocolo de autorização ou com situação diferente de "autorizada".

## Como rodar

Requer Python 3.10 ou mais recente.

```
pip install -r requirements.txt
python gerar_exemplos.py
python nfe_para_excel.py exemplos -o saida/notas.xlsx
```

Para usar com as suas notas, troque `exemplos` pela pasta onde estão os XMLs. Subpastas são lidas também.

Testes: `python -m pytest`

## Dados de exemplo

Os XMLs de `exemplos/` são sintéticos. Empresas, CNPJs, produtos e valores foram sorteados; qualquer coincidência com dados reais é acidental. Eles trazem um subconjunto dos campos da NF-e 4.00 e não têm assinatura digital.

## Limites

- Lê NF-e modelo 55 (e NFC-e com a mesma estrutura). NFS-e de prefeitura, CT-e e eventos de cancelamento não são lidos.
- Não consulta a SEFAZ: a situação vem do protocolo gravado no próprio XML.
- Colunas extras (por exemplo ST, IPI, centro de custo) e integração com sistema contábil são adaptadas sob medida.

---

## English

Reads a folder of Brazilian electronic invoice XML files (NF-e) and produces one Excel workbook: invoices, line items, a summary by supplier and month, and a review sheet that flags unreadable files, duplicates, totals that do not match the line items, invalid access keys or tax IDs, and invoices without an authorization protocol.

```
pip install -r requirements.txt
python gerar_exemplos.py
python nfe_para_excel.py exemplos -o saida/notas.xlsx
```

Sample data is synthetic. Python 3.10+, `openpyxl` only; tests run with `pytest`.

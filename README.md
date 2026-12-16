# Contador de páginas PMOC

Protótipo em Python para conferir a quantidade de páginas de um lote de PMOCs antes de pedir orçamento à gráfica. Não edita nem sobrescreve arquivos originais. O lote de demonstração é fictício.

## O problema

Ao preparar um lote de Planos de Manutenção, Operação e Controle (PMOCs) para impressão, contar os arquivos da pasta não dizia quantas páginas a gráfica cobraria. Uma única planilha podia conter várias fichas, e somar os PDFs consolidados junto com os originais duplicaria a contagem.

A solução foi separar a regra de contagem por formato. O script percorre uma pasta por PMOC, detalha as páginas por arquivo e consolida os subtotais em um CSV opcional. O código pode ser adaptado a outros lotes com a mesma estrutura. Os dados usados neste projeto são fictícios.

## Como executar

Use Python 3.10 ou superior, de preferência em um ambiente virtual. No Windows, se `python` não for reconhecido, tente `py`.

```bash
python -m pip install -r requirements.txt
python gerar_demo.py
python pmoc.py demo --csv orcamento.csv
python -m unittest -v
```

A saída detalha cada arquivo, soma por PMOC e informa o total. Com LibreOffice, a demo dá **5 arquivos e 7 páginas** (Alfa 3, Beta 4). Sem LibreOffice, dá **5 páginas conhecidas** e um Word pendente. O CSV é opcional, deve ficar fora da pasta de entrada e não sobrescreve um arquivo existente.

## Regras e limites

- Cada subpasta direta é um PMOC. Subpastas internas são lidas como anexos. Use apenas originais; deixe fora PDFs consolidados, para evitar dupla contagem. Arquivos na raiz não entram.
- Excel (`.xlsx`, `.xlsm`): uma página orçada por aba visível com células preenchidas. Abas sem conteúdo de célula e abas ocultas ficam de fora. Fórmulas contam como conteúdo; imagens sem células preenchidas, gráficos isolados e o formato antigo `.xls` não são cobertos. A contagem não valida corte de texto, escala ou quebra real na impressão, nem exporta fichas.
- PDF: conta as páginas do arquivo, incluindo ARTs e páginas vazias eventualmente presentes neles.
- Word (`.doc`, `.docx`): converte **uma cópia temporária** com LibreOffice e conta as páginas do PDF gerado. A paginação pode diferir do Word se fontes ou configurações divergirem. No Windows, se necessário, indique `--soffice "C:\Program Files\LibreOffice\program\soffice.exe"`.
- Arquivos compatíveis que falharem aparecem como pendentes; não são tratados como zero. Códigos de saída: 0 completo, 1 erro de entrada/saída, 2 resultado parcial. Extensões não suportadas não entram no inventário.

## Estrutura do projeto

| Arquivo | Para que serve |
| --- | --- |
| `pmoc.py` | Interface de linha de comando e regras de contagem. |
| `gerar_demo.py` | Cria um lote fictício com Excel, Word e PDF. |
| `test_pmoc.py` | Testes automatizados das regras de contagem. |
| `requirements.txt` | Dependências do Python. |

## Licença

[MIT](LICENSE). Você pode usar e adaptar o código conforme os termos da licença.

# Automacao Plano de Saude

[![CI](https://img.shields.io/github/actions/workflow/status/MarlonPasseri/Automa-Plano-de-Saude/ci.yml?branch=main&style=for-the-badge&label=CI)](https://github.com/MarlonPasseri/Automa-Plano-de-Saude/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](#instalacao)
[![Windows](https://img.shields.io/badge/Windows-Desktop-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#interface-grafica)
[![Issues](https://img.shields.io/github/issues/MarlonPasseri/Automa-Plano-de-Saude?style=for-the-badge)](https://github.com/MarlonPasseri/Automa-Plano-de-Saude/issues)
[![Stars](https://img.shields.io/github/stars/MarlonPasseri/Automa-Plano-de-Saude?style=for-the-badge)](https://github.com/MarlonPasseri/Automa-Plano-de-Saude/stargazers)

Automacao em Python para ler PDFs de plano de saude, consolidar valores familiares por competencia e preencher a planilha de rateio com rastreabilidade.

## Visao Geral

O projeto hoje:

- le PDFs de Bradesco e SulAmerica de forma recursiva;
- extrai os beneficiarios e calcula o valor familiar;
- tenta casar nomes da planilha com nomes completos dos PDFs;
- preenche `VALOR PLANO` e `VALOR FINAL` na base modelo;
- gera abas de auditoria como `ValoresPlanos`, `FamiliasPlanos` e `ConferenciaPlanos`;
- oferece interface grafica para operacao no Windows.

## Instalacao

```bash
pip install -r requirements.txt
```

## Interface Grafica

No Windows, voce pode abrir a interface de duas formas:

```bash
python preencher_plano_saude.py
```

Ou, sem abrir terminal:

```text
interface_plano_saude.pyw
```

Na interface voce pode:

- selecionar a pasta raiz com os PDFs;
- escolher a planilha modelo para preenchimento automatico;
- informar um CSV de aliases opcional;
- definir o arquivo `.xlsx` de saida;
- acompanhar avisos e progresso no log da propria janela.

## Uso Via CLI

### Preencher a planilha modelo

```bash
python preencher_plano_saude.py ^
  --pdf-root "C:\\Users\\marlon.soares\\Desktop\\Plano De Saude - Alumar" ^
  --template "C:\\Users\\marlon.soares\\Downloads\\BASE DADOS - 13 - SEM SALAIRO - MARLINHO.xlsx" ^
  --output "C:\\Users\\marlon.soares\\Desktop\\rateio-plano-saude-preenchido.xlsx"
```

### Gerar apenas o resumo consolidado

```bash
python preencher_plano_saude.py ^
  --pdf-root "C:\\Users\\marlon.soares\\Desktop\\Plano De Saude - Alumar" ^
  --output "C:\\Users\\marlon.soares\\Desktop\\resumo-planos.xlsx"
```

## Alias Opcional

Se algum nome da planilha nao casar automaticamente, crie um CSV com:

```csv
nome_planilha,nome_pdf
Laila,LAILA NOME COMPLETO
```

E rode:

```bash
python preencher_plano_saude.py ^
  --pdf-root "C:\\caminho\\dos\\pdfs" ^
  --template "C:\\caminho\\modelo.xlsx" ^
  --output "C:\\caminho\\saida.xlsx" ^
  --aliases "C:\\caminho\\aliases.csv"
```

## Estrutura

```text
plano_saude/
  parsers.py
  matching.py
  workbook.py
  processing.py
tests/
preencher_plano_saude.py
interface_plano_saude.pyw
```

## Testes

Rodar a suite local:

```bash
python -m unittest discover -s tests -v
```

## Layouts Cobertos

Hoje o parser cobre os layouts de exemplo:

- `BRADESCO-25-01.pdf`
- `81H0J - 25-01.pdf`

Se algum PDF vier com layout diferente, ele sera listado nos avisos da execucao.

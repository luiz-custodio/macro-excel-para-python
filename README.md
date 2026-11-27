# Macro de Excel refeita em Python, conferida célula a célula

Uma planilha de comissões tem uma macro que gera um extrato por vendedor. Este projeto refaz essa macro em Python: o programa grava os mesmos arquivos, com a mesma formatação e o mesmo gráfico, sem abrir o Excel. Para provar que o resultado é o mesmo, um conferidor compara cada célula com o que o próprio Excel calculou.

![Extrato gerado e números medidos](docs/capa.png)

Todos os nomes, pedidos e valores são fictícios.

## O problema

É um desenho comum em planilhas de escritório: uma aba com fórmulas mostra os dados de uma pessoa por vez, escolhida por um número. Para gerar um arquivo para cada pessoa, uma macro troca o número, espera o Excel recalcular, copia a aba, converte em valores e salva. Repete isso para todos.

Funciona, mas o Excel fica ocupado do começo ao fim, o tempo cresce com o volume e ninguém confere se os arquivos saíram certos.

## Resultado medido

| | Macro no Excel | Programa em Python |
|---|---|---|
| Tempo para os 40 extratos | 10,3 s | 0,8 s |
| Precisa do Excel aberto | Sim | Não |
| Conferência do resultado | Nenhuma | 14.872 células comparadas, 0 divergências |

- Os números saem idênticos até o último dígito: a maior diferença entre um valor do programa e o do Excel é zero.
- Os dois tempos foram medidos na mesma máquina. A macro rodou com o Excel em segundo plano, que é a condição mais favorável a ela, e variou de 10 a 13 segundos entre rodadas. O programa variou de 0,7 a 0,8 segundo.
- Não medi volumes maiores neste exemplo.

![Saída dos dois comandos](docs/terminal.png)

## O que a conferência pegou

A conferência não é enfeite. Durante o desenvolvimento ela acusou dois erros que passariam despercebidos:

1. **Arredondamento.** O `round()` do Python arredonda de um jeito diferente do `ARRED` do Excel. Com ele, 8 células saíam erradas em 1 centavo, em 3 dos 40 extratos. O programa usa uma função que imita o Excel, e um teste garante que a conferência acusa se alguém trocar.
2. **Erro na própria planilha.** Num mês sem vendas, a fórmula do aviso de devoluções dividia por zero. O programa não tinha o erro, a planilha tinha, e a comparação mostrou a diferença. A fórmula foi corrigida.

## Como funciona

1. **Leitura única.** `calculo.py` lê a planilha uma vez e monta índices em memória. Cada fórmula da aba tem uma função equivalente, e as somas seguem a mesma ordem do Excel para que os centavos fechem.
2. **Gravação sobre um modelo.** `escritor.py` parte de um modelo exportado do Excel e troca só os valores das células. Todo o resto do arquivo é copiado como está: formatos, células mescladas, formatação condicional e o gráfico. A alternativa usual, abrir e salvar o modelo com a biblioteca openpyxl, reconstrói o gráfico e muda a aparência dele (neste exemplo, as linhas de grade e a borda), e levou 1,5 s para gravar os 40 arquivos, contra 0,1 s da troca direta.
3. **Conferência.** `validar.py` gera os 40 extratos e compara cada célula com os arquivos da pasta `referencia_excel`, que a macro gravou no Excel.

Conferi também a aparência: exportando em PDF pelo Excel o arquivo da macro e o do programa para um mesmo vendedor, as duas páginas saem idênticas pixel a pixel.

![Extrato de um vendedor](docs/extrato.png)

## Como rodar

```
pip install -r requirements.txt

python gerar_extratos.py        # grava os 40 extratos na pasta saida
python validar.py               # confere com os arquivos gravados pelo Excel
python -m pytest                # 30 testes, sem precisar do Excel
```

Para rodar a macro original, abra `comissoes.xlsm` no Excel, habilite as macros e execute `GerarExtratos` (Alt+F8). O código dela está em texto puro em [macro/GerarExtratos.bas](macro/GerarExtratos.bas). O programa em Python só lê os dados da planilha e nunca executa a macro.

## Arquivos

| Arquivo | Para quê |
|---|---|
| `comissoes.xlsm` | A planilha: vendas, vendedores, regras de comissão, a aba `Extrato` com as fórmulas e a macro |
| `macro/GerarExtratos.bas` | Código da macro original |
| `gerar_extratos.py` | O programa que substitui a macro |
| `calculo.py` | As fórmulas da aba `Extrato`, em Python |
| `escritor.py` | Gravação sobre o modelo, preservando formatação e gráfico |
| `validar.py` | Conferência célula a célula |
| `modelo.xlsx` | Modelo exportado do Excel, que o programa preenche |
| `referencia_excel/` | Os 40 arquivos que a macro gravou: o gabarito |
| `_gerador/` | Scripts que criaram a planilha de exemplo e o gabarito |
| `tests/` | Testes automatizados |

## Limites

- O gabarito cobre outubro de 2026, um mês de 31 dias. O caso de mês com 30 dias foi comparado com o Excel uma vez, para três vendedores, e não faz parte da conferência automática.
- Os arquivos do gabarito são os que o Excel gravou. Depois disso só foram removidos os metadados que identificam a máquina (autor e caminho da pasta); nenhuma célula foi alterada.
- As regras de comissão, bônus e descanso remunerado são um exemplo, não uma orientação trabalhista.

## Origem

A técnica vem de um projeto real em que substituí uma macro que gerava um arquivo por cliente, para centenas de clientes. Este repositório é um exemplo novo, escrito do zero com dados fictícios.

---

## English

An Excel workbook has a VBA macro that produces one commission statement per salesperson by switching a selector cell, waiting for Excel to recalculate, copying the sheet and saving it. This project replaces that macro with a Python program that writes the same files, with the same formatting and chart, without opening Excel. A checker then compares every cell with the files Excel itself saved: 40 files, 14,872 cells, zero differences, with numbers identical to the last digit. On the same machine the macro took 10.3 s and the program 0.8 s.

The checker caught two real errors during development: Python's `round()` differs from Excel's `ROUND` by one cent in a few cells, and the workbook itself had a division by zero in months with no sales. All data is fictional.

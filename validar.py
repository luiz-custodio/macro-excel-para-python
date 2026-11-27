# -*- coding: utf-8 -*-
"""
Confere os extratos gerados em Python com os que a macro gravou no Excel,
célula a célula.

O gabarito é a pasta referencia_excel: os arquivos que a macro GerarExtratos
salvou, com os valores que o próprio Excel calculou. A conferência lê os .xlsx
já gravados em disco, então cobre o cálculo e também a etapa de escrita.

    python validar.py                # gera numa pasta temporária e confere
    python validar.py --pasta saida  # confere uma pasta já gerada

Vale rodar de novo depois de qualquer mudança nas fórmulas da planilha: se a
macro e o programa deixarem de dar o mesmo resultado, a conferência acusa.
"""

import argparse
import datetime
import sys
import tempfile
from collections import namedtuple
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

import calculo
import gerar_extratos

REFERENCIA = gerar_extratos.RAIZ / "referencia_excel"
BLOCOS = [("Cabeçalho e resumo", 1, 11),
          ("Tabela diária", calculo.CABECALHO_DIAS, calculo.TOTAL_DIAS + 1),
          ("Linhas e indicadores", calculo.CABECALHO_LINHAS, calculo.TOTAL_LINHAS)]
TOLERANCIA = 1e-9       # diferença aceita entre dois números

Diferenca = namedtuple("Diferenca", "arquivo celula obtido esperado")
Resultado = namedtuple("Resultado", "arquivos iguais diferentes diferencas faltando sobrando "
                                    "maior_diferenca")


def _normalizar(valor):
    """Datas viram número de série; vazio e texto vazio são a mesma coisa."""
    if valor is None:
        return ""
    if isinstance(valor, (datetime.datetime, datetime.date)):
        return calculo.serial(valor)
    if isinstance(valor, str):
        return valor.strip()
    return valor


def _numerico(valor):
    return isinstance(valor, (int, float)) and not isinstance(valor, bool)


def iguais(obtido, esperado):
    obtido, esperado = _normalizar(obtido), _normalizar(esperado)
    if _numerico(obtido) and _numerico(esperado):
        return abs(obtido - esperado) <= max(TOLERANCIA, abs(esperado) * 1e-12)
    return obtido == esperado


def _bloco(linha):
    for nome, inicio, fim in BLOCOS:
        if inicio <= linha <= fim:
            return nome
    return "Outras células"


def comparar_arquivo(obtido, esperado):
    """Compara todas as células preenchidas de dois arquivos.

    Devolve ({bloco: [iguais, diferentes]}, [Diferenca, ...], maior diferença
    encontrada entre dois números).
    """
    aba_obtida = openpyxl.load_workbook(obtido).worksheets[0]
    aba_esperada = openpyxl.load_workbook(esperado).worksheets[0]
    placar = {}
    diferencas = []
    maior = 0.0
    ultima_linha = max(aba_obtida.max_row, aba_esperada.max_row)
    ultima_coluna = max(aba_obtida.max_column, aba_esperada.max_column)
    for linha in range(1, ultima_linha + 1):
        for coluna in range(1, ultima_coluna + 1):
            valor_obtido = aba_obtida.cell(linha, coluna).value
            valor_esperado = aba_esperada.cell(linha, coluna).value
            if _normalizar(valor_obtido) == "" and _normalizar(valor_esperado) == "":
                continue
            contagem = placar.setdefault(_bloco(linha), [0, 0])
            if _numerico(valor_obtido) and _numerico(valor_esperado):
                maior = max(maior, abs(valor_obtido - valor_esperado))
            if iguais(valor_obtido, valor_esperado):
                contagem[0] += 1
            else:
                contagem[1] += 1
                celula = f"{get_column_letter(coluna)}{linha}"
                diferencas.append(Diferenca(Path(obtido).name, celula, valor_obtido, valor_esperado))
    return placar, diferencas, maior


def comparar_pastas(obtida, esperada=REFERENCIA):
    """Compara cada arquivo da pasta gerada com o de mesmo nome na referência."""
    nomes_obtidos = {arquivo.name for arquivo in Path(obtida).glob("*.xlsx")}
    nomes_esperados = {arquivo.name for arquivo in Path(esperada).glob("*.xlsx")}
    placar = {}
    diferencas = []
    maior = 0.0
    for nome in sorted(nomes_obtidos & nomes_esperados):
        parcial, novas, diferenca = comparar_arquivo(Path(obtida) / nome, Path(esperada) / nome)
        maior = max(maior, diferenca)
        for bloco, (ok, erro) in parcial.items():
            contagem = placar.setdefault(bloco, [0, 0])
            contagem[0] += ok
            contagem[1] += erro
        diferencas.extend(novas)
    return Resultado(arquivos=len(nomes_obtidos & nomes_esperados),
                     iguais={bloco: ok for bloco, (ok, _) in placar.items()},
                     diferentes={bloco: erro for bloco, (_, erro) in placar.items()},
                     diferencas=diferencas,
                     faltando=sorted(nomes_esperados - nomes_obtidos),
                     sobrando=sorted(nomes_obtidos - nomes_esperados),
                     maior_diferenca=maior)


def _milhar(numero):
    return f"{numero:,}".replace(",", ".")


def imprimir(resultado):
    """Mostra o placar e devolve True se tudo confere."""
    ordem = [nome for nome, _, _ in BLOCOS] + ["Outras células"]
    for bloco in ordem:
        if bloco not in resultado.iguais:
            continue
        ok, erro = resultado.iguais[bloco], resultado.diferentes[bloco]
        marca = "OK    " if erro == 0 else "FALHOU"
        print(f"{marca}  {bloco:<22} {_milhar(ok):>7} células iguais, {_milhar(erro)} diferentes")
    for diferenca in resultado.diferencas[:15]:
        print(f"        {diferenca.arquivo}  {diferenca.celula}: "
              f"obtido {diferenca.obtido!r}, esperado {diferenca.esperado!r}")
    for nome in resultado.faltando:
        print(f"FALTOU  {nome} (existe na referência e não foi gerado)")
    for nome in resultado.sobrando:
        print(f"SOBROU  {nome} (foi gerado e não existe na referência)")

    total = sum(resultado.iguais.values()) + sum(resultado.diferentes.values())
    divergencias = sum(resultado.diferentes.values())
    print()
    print(f"{resultado.arquivos} arquivos, {_milhar(total)} células conferidas, "
          f"{_milhar(divergencias)} divergências.")
    print(f"Maior diferença entre dois números: {resultado.maior_diferenca:g}")
    return divergencias == 0 and not resultado.faltando and not resultado.sobrando


def main(argumentos=None):
    analisador = argparse.ArgumentParser(description="Confere os extratos com os do Excel.")
    analisador.add_argument("--pasta", type=Path, default=None,
                            help="pasta já gerada (padrão: gera numa pasta temporária)")
    opcoes = analisador.parse_args(argumentos)

    if opcoes.pasta:
        resultado = comparar_pastas(opcoes.pasta)
    else:
        with tempfile.TemporaryDirectory() as temporaria:
            arquivos = gerar_extratos.gerar(destino=temporaria)
            print(f"{len(arquivos)} extratos gerados em Python. Conferindo com os arquivos "
                  "gravados pelo Excel...\n")
            resultado = comparar_pastas(temporaria)
    return 0 if imprimir(resultado) else 1


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""
Gera um extrato de comissões por vendedor, sem abrir o Excel.

Faz o mesmo que a macro GerarExtratos (macro/GerarExtratos.bas): lê a planilha
comissoes.xlsm e grava um arquivo por vendedor, com a mesma formatação e o
mesmo gráfico. A diferença é que a base é lida uma vez só e nada é recalculado
pelo Excel.

    python gerar_extratos.py                 # todos os vendedores, na pasta saida
    python gerar_extratos.py --ate 5         # só os 5 primeiros
    python gerar_extratos.py --destino X     # outra pasta de saída
"""

import argparse
import sys
import time
from pathlib import Path

import calculo
import escritor

RAIZ = Path(__file__).resolve().parent
ORIGEM = RAIZ / "comissoes.xlsm"
MODELO = RAIZ / "modelo.xlsx"
DESTINO = RAIZ / "saida"


def gerar(origem=ORIGEM, modelo=MODELO, destino=DESTINO, ate=None, base=None):
    """Grava os extratos e devolve a lista de arquivos, na ordem dos vendedores."""
    base = base or calculo.carregar_base(origem)
    molde = escritor.Modelo(modelo, calculo.celulas_calculadas())
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    arquivos = []
    for numero in sorted(base.vendedores)[:ate]:
        caminho = destino / calculo.nome_do_arquivo(base.vendedores[numero])
        molde.gravar(caminho, calculo.calcular_extrato(base, numero))
        arquivos.append(caminho)
    return arquivos


def _segundos(valor):
    return f"{valor:.1f}".replace(".", ",") + " s"


def main(argumentos=None):
    analisador = argparse.ArgumentParser(description="Gera um extrato de comissões por vendedor.")
    analisador.add_argument("--origem", type=Path, default=ORIGEM, help="planilha com a base")
    analisador.add_argument("--modelo", type=Path, default=MODELO, help="modelo exportado do Excel")
    analisador.add_argument("--destino", type=Path, default=DESTINO, help="pasta de saída")
    analisador.add_argument("--ate", type=int, default=None, help="gera só os N primeiros")
    opcoes = analisador.parse_args(argumentos)

    for arquivo in (opcoes.origem, opcoes.modelo):
        if not arquivo.exists():
            print(f"Não achei {arquivo}.")
            return 2

    inicio = time.perf_counter()
    base = calculo.carregar_base(opcoes.origem)
    leitura = time.perf_counter() - inicio
    pedidos = f"{sum(quantos for _, quantos in base.por_dia.values()):,}".replace(",", ".")
    print(f"Base lida em {_segundos(leitura)}: {pedidos} pedidos de "
          f"{len(base.vendedores)} vendedores")

    inicio = time.perf_counter()
    arquivos = gerar(opcoes.origem, opcoes.modelo, opcoes.destino, opcoes.ate, base)
    gravacao = time.perf_counter() - inicio
    print(f"{len(arquivos)} extratos gravados em {_segundos(gravacao)} na pasta {opcoes.destino.name}")
    print(f"Tempo total: {_segundos(leitura + gravacao)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

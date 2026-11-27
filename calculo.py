# -*- coding: utf-8 -*-
"""
Calcula em Python tudo o que, na aba Extrato da planilha, e formula.

A planilha tem um seletor (Extrato!B4, o numero do vendedor). A macro troca esse
numero, espera o Excel recalcular e salva uma copia da aba; repete isso para
cada vendedor. Aqui a base e lida uma unica vez, indexada em memoria, e cada
extrato sai de consultas a esses indices.

Cada funcao abaixo espelha uma formula. A ordem das somas e a mesma do Excel
(linha a linha, de cima para baixo), para que os centavos fechem.
"""

import datetime
from collections import defaultdict, namedtuple
from decimal import ROUND_HALF_UP, Decimal

import openpyxl

EPOCA = datetime.date(1899, 12, 30)     # dia zero do numero de serie do Excel
DIAS_SEMANA = ["domingo", "segunda-feira", "terça-feira", "quarta-feira",
               "quinta-feira", "sexta-feira", "sábado"]     # ordem do WEEKDAY

# ------------------------------------------------------------ layout da aba
# (linha, coluna) de cada celula calculada. O gerador da planilha de exemplo
# (_gerador/gerar_base.py) usa as mesmas constantes para escrever as formulas.
COL_A, COL_B, COL_C, COL_D, COL_E, COL_F, COL_G, COL_H, COL_I = range(1, 10)

NUMERO = (4, COL_B)
NOME = (5, COL_B)
CODIGO = (6, COL_B)
REGIAO = (7, COL_B)
MES = (8, COL_B)                 # digitado na planilha: primeiro dia do mes

META = (4, COL_E)
LIQUIDO = (5, COL_E)
PCT_META = (6, COL_E)
TAXA = (7, COL_E)
DIAS_UTEIS = (8, COL_E)

COMISSAO = (4, COL_I)
ADICIONAL = (5, COL_I)
BONUS = (6, COL_I)
DSR = (7, COL_I)
TOTAL = (8, COL_I)

AVISO = (10, COL_A)

CABECALHO_DIAS = 12
PRIMEIRO_DIA = 13
ULTIMO_DIA = 43                  # 31 linhas, uma por dia do mes
TOTAL_DIAS = 44

CABECALHO_LINHAS = 46
PRIMEIRA_LINHA = 47
TOTAL_LINHAS = 52                # as linhas de produto ficam entre as duas

PEDIDOS_MES = (47, COL_I)
TICKET = (48, COL_I)
MAIOR_PEDIDO = (49, COL_I)
MELHOR_DIA = (50, COL_I)
MEDIA_DIA_UTIL = (51, COL_I)

AVISO_META = "Meta atingida: bônus de meta aplicado."
AVISO_MINIMA = "Abaixo de 80% da meta: comissão na faixa mínima."
AVISO_DEVOLUCAO = "Devoluções acima de 5% do vendido."

Vendedor = namedtuple("Vendedor", "numero codigo nome regiao meta")
Base = namedtuple("Base", "vendedores faixas bonus linhas feriados mes "
                          "por_dia por_linha maior")


# ------------------------------------------------------------- utilitarios

def serial(valor):
    """Data -> numero de serie do Excel (as datas do exemplo sao de 2026)."""
    if isinstance(valor, datetime.datetime):
        valor = valor.date()
    if isinstance(valor, datetime.date):
        return (valor - EPOCA).days
    return valor


def dia_da_semana(numero_serie):
    """WEEKDAY do Excel: 1 = domingo ... 7 = sabado."""
    return ((EPOCA + datetime.timedelta(days=numero_serie)).weekday() + 1) % 7 + 1


def arredondar(valor, casas=2):
    """ROUND do Excel: meio para cima, sobre os 15 digitos que o Excel enxerga.

    O round() do Python arredonda o meio para o par e olha o numero binario
    inteiro; 2.675 vira 2.67. No Excel, ROUND(2.675; 2) da 2.68.
    """
    decimal = Decimal(format(valor, ".15g"))
    return float(decimal.quantize(Decimal(1).scaleb(-casas), rounding=ROUND_HALF_UP))


def nome_seguro(texto):
    """Tira o que o Windows nao aceita em nome de arquivo (igual a macro)."""
    for proibido in '\\/:*?"<>|':
        texto = texto.replace(proibido, "-")
    return texto.strip()


def nome_do_arquivo(vendedor):
    return nome_seguro(f"{vendedor.codigo} - {vendedor.nome}") + ".xlsx"


# ------------------------------------------------------------ leitura da base

def _linhas(planilha, colunas):
    for linha in planilha.iter_rows(min_row=2, max_col=colunas, values_only=True):
        if linha[0] is None:
            continue
        yield linha


def carregar_base(caminho):
    """Le a planilha uma vez e monta os indices usados por todos os extratos."""
    pasta = openpyxl.load_workbook(caminho, read_only=True, data_only=True, keep_vba=False)

    vendedores = {}
    for numero, codigo, nome, regiao, meta in _linhas(pasta["Vendedores"], 5):
        vendedores[int(numero)] = Vendedor(int(numero), codigo, nome, regiao, meta)

    faixas = [(inicio, taxa) for inicio, taxa in _linhas(pasta["Faixas"], 2)]
    bonus = pasta["Faixas"]["E2"].value
    linhas = [(nome, adicional) for nome, adicional in _linhas(pasta["Linhas"], 2)]
    feriados = {serial(data) for data, _ in _linhas(pasta["Feriados"], 2)}
    mes = serial(pasta["Extrato"].cell(*MES).value)

    # SUMIFS e COUNTIFS da aba Vendas, resolvidos numa passada so.
    por_dia = defaultdict(lambda: [0.0, 0])        # (codigo, dia, situacao) -> [soma, quantos]
    por_linha = defaultdict(float)                 # (codigo, linha) -> soma do faturado
    maior = defaultdict(float)                     # codigo -> maior pedido faturado
    for data, _pedido, codigo, _cliente, linha, valor, situacao in _linhas(pasta["Vendas"], 7):
        celula = por_dia[(codigo, serial(data), situacao)]
        celula[0] += valor
        celula[1] += 1
        if situacao == "Faturado":
            por_linha[(codigo, linha)] += valor
            if valor > maior[codigo]:
                maior[codigo] = valor
    pasta.close()

    return Base(vendedores, faixas, bonus, linhas, feriados, mes,
                dict(por_dia), dict(por_linha), dict(maior))


# ----------------------------------------------------------------- o extrato

def _dias_do_mes(primeiro):
    """Coluna A da tabela: comeca no dia 1 e para quando o mes vira."""
    inicio = EPOCA + datetime.timedelta(days=primeiro)
    dias = []
    for deslocamento in range(ULTIMO_DIA - PRIMEIRO_DIA + 1):
        dia = inicio + datetime.timedelta(days=deslocamento)
        dias.append(primeiro + deslocamento if dia.month == inicio.month else None)
    return dias


def _taxa_da_faixa(faixas, percentual):
    """VLOOKUP aproximado: a ultima faixa cujo inicio nao passa do percentual."""
    taxa = None
    for inicio, valor in faixas:
        if inicio <= percentual:
            taxa = valor
    return taxa


def calcular_extrato(base, numero):
    """Devolve {(linha, coluna): valor} com todas as celulas calculadas."""
    vendedor = base.vendedores[numero]
    codigo = vendedor.codigo
    celulas = {
        NUMERO: numero,
        NOME: vendedor.nome,
        CODIGO: codigo,
        REGIAO: vendedor.regiao,
        MES: base.mes,
        META: vendedor.meta,
    }

    def soma(dia, situacao):
        return base.por_dia.get((codigo, dia, situacao), (0.0, 0))

    # --- tabela diaria ------------------------------------------------------
    acumulado = 0.0
    total_pedidos, total_vendido, total_devolvido, total_liquido = 0, 0.0, 0.0, 0.0
    dias_uteis = dias_no_mes = 0
    melhor_valor, melhor_dia = None, None
    for posicao, dia in enumerate(_dias_do_mes(base.mes)):
        linha = PRIMEIRO_DIA + posicao
        if dia is None:                       # mes com menos de 31 dias
            for coluna in range(COL_A, COL_I + 1):
                celulas[(linha, coluna)] = ""
            continue
        dias_no_mes += 1
        semana = dia_da_semana(dia)
        util = not (semana == 1 or dia in base.feriados)
        dias_uteis += util

        faturado, n_faturado = soma(dia, "Faturado")
        devolvido, n_devolvido = soma(dia, "Devolvido")
        pedidos = n_faturado + n_devolvido
        vendido = faturado + devolvido
        liquido = vendido - devolvido
        acumulado += liquido

        celulas[(linha, COL_A)] = dia
        celulas[(linha, COL_B)] = DIAS_SEMANA[semana - 1]
        celulas[(linha, COL_C)] = "Sim" if util else "Não"
        celulas[(linha, COL_D)] = pedidos
        celulas[(linha, COL_E)] = vendido
        celulas[(linha, COL_F)] = devolvido
        celulas[(linha, COL_G)] = liquido
        celulas[(linha, COL_H)] = acumulado
        celulas[(linha, COL_I)] = acumulado / vendedor.meta if vendedor.meta else ""

        total_pedidos += pedidos
        total_vendido += vendido
        total_devolvido += devolvido
        total_liquido += liquido
        if melhor_valor is None or liquido > melhor_valor:
            melhor_valor, melhor_dia = liquido, dia

    celulas[(TOTAL_DIAS, COL_D)] = total_pedidos
    celulas[(TOTAL_DIAS, COL_E)] = total_vendido
    celulas[(TOTAL_DIAS, COL_F)] = total_devolvido
    celulas[(TOTAL_DIAS, COL_G)] = total_liquido
    celulas[(TOTAL_DIAS, COL_I)] = total_liquido / vendedor.meta if vendedor.meta else ""

    # --- por linha de produto -----------------------------------------------
    vendido_linhas = [base.por_linha.get((codigo, nome), 0.0) for nome, _ in base.linhas]
    total_linhas = 0.0
    for valor in vendido_linhas:
        total_linhas += valor
    soma_participacao, soma_adicional = 0.0, 0.0
    for posicao, ((nome, adicional), valor) in enumerate(zip(base.linhas, vendido_linhas)):
        linha = PRIMEIRA_LINHA + posicao
        participacao = valor / total_linhas if total_linhas else 0
        comissao = arredondar(valor * adicional)
        celulas[(linha, COL_A)] = nome
        celulas[(linha, COL_B)] = valor
        celulas[(linha, COL_C)] = participacao
        celulas[(linha, COL_D)] = adicional
        celulas[(linha, COL_E)] = comissao
        soma_participacao += participacao
        soma_adicional += comissao
    celulas[(TOTAL_LINHAS, COL_B)] = total_linhas
    celulas[(TOTAL_LINHAS, COL_C)] = soma_participacao
    celulas[(TOTAL_LINHAS, COL_E)] = soma_adicional

    # --- resumo -------------------------------------------------------------
    percentual = total_liquido / vendedor.meta if vendedor.meta > 0 else 0
    taxa = _taxa_da_faixa(base.faixas, percentual)
    comissao = arredondar(total_liquido * taxa)
    bonus = base.bonus if percentual >= 1 else 0
    descanso = dias_no_mes - dias_uteis
    dsr = arredondar((comissao + soma_adicional) / dias_uteis * descanso) if dias_uteis else 0

    celulas[LIQUIDO] = total_liquido
    celulas[PCT_META] = percentual
    celulas[TAXA] = taxa
    celulas[DIAS_UTEIS] = dias_uteis
    celulas[COMISSAO] = comissao
    celulas[ADICIONAL] = soma_adicional
    celulas[BONUS] = bonus
    celulas[DSR] = dsr
    celulas[TOTAL] = ((comissao + soma_adicional) + bonus) + dsr

    aviso = AVISO_META if percentual >= 1 else (AVISO_MINIMA if percentual < 0.8 else "")
    if total_vendido > 0 and total_devolvido / total_vendido > 0.05:
        aviso = f"{aviso} {AVISO_DEVOLUCAO}"
    celulas[AVISO] = aviso.strip()

    # --- indicadores --------------------------------------------------------
    celulas[PEDIDOS_MES] = total_pedidos
    celulas[TICKET] = total_vendido / total_pedidos if total_pedidos else 0
    celulas[MAIOR_PEDIDO] = base.maior.get(codigo, 0)
    celulas[MELHOR_DIA] = melhor_dia if melhor_valor and melhor_valor > 0 else ""
    celulas[MEDIA_DIA_UTIL] = total_liquido / dias_uteis if dias_uteis else 0

    return celulas


def celulas_calculadas():
    """Conjunto das posicoes que o gerador escreve em todo extrato."""
    alvo = {NUMERO, NOME, CODIGO, REGIAO, MES, META, LIQUIDO, PCT_META, TAXA, DIAS_UTEIS,
            COMISSAO, ADICIONAL, BONUS, DSR, TOTAL, AVISO,
            PEDIDOS_MES, TICKET, MAIOR_PEDIDO, MELHOR_DIA, MEDIA_DIA_UTIL}
    for linha in range(PRIMEIRO_DIA, ULTIMO_DIA + 1):
        alvo.update((linha, coluna) for coluna in range(COL_A, COL_I + 1))
    alvo.update((TOTAL_DIAS, coluna) for coluna in (COL_D, COL_E, COL_F, COL_G, COL_I))
    for linha in range(PRIMEIRA_LINHA, TOTAL_LINHAS):
        alvo.update((linha, coluna) for coluna in range(COL_A, COL_E + 1))
    alvo.update((TOTAL_LINHAS, coluna) for coluna in (COL_B, COL_C, COL_E))
    return alvo

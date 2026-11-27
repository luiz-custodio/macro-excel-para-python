# -*- coding: utf-8 -*-
"""
Testes do gerador de extratos. Rodam sem o Excel: o gabarito sao os arquivos
que a macro gravou, guardados em referencia_excel.

    python -m pytest
"""

import datetime
import sys
import zipfile
from pathlib import Path

import pytest

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

import calculo  # noqa: E402
import escritor  # noqa: E402
import gerar_extratos  # noqa: E402
import validar  # noqa: E402


@pytest.fixture(scope="module")
def base():
    return calculo.carregar_base(gerar_extratos.ORIGEM)


# ---------------------------------------------------------------- regras

@pytest.mark.parametrize("valor, esperado", [
    (2.675, 2.68),          # o round() do Python daria 2.67
    (1.005, 1.01),
    (0.125, 0.13),
    (-2.675, -2.68),
    (284.815, 284.82),
    (10.0, 10.0),
])
def test_arredonda_como_o_excel(valor, esperado):
    assert calculo.arredondar(valor) == esperado


def test_dia_da_semana_segue_o_weekday_do_excel():
    quinta = calculo.serial(datetime.date(2026, 10, 1))
    domingo = calculo.serial(datetime.date(2026, 10, 4))
    assert calculo.dia_da_semana(quinta) == 5
    assert calculo.dia_da_semana(domingo) == 1


@pytest.mark.parametrize("percentual, taxa", [
    (0.0, 0.015), (0.7999, 0.015), (0.8, 0.025), (0.9999, 0.025),
    (1.0, 0.035), (1.1999, 0.035), (1.2, 0.045), (2.5, 0.045),
])
def test_taxa_muda_exatamente_no_limite_da_faixa(base, percentual, taxa):
    assert calculo._taxa_da_faixa(base.faixas, percentual) == taxa


def test_nome_de_arquivo_troca_caracteres_proibidos():
    assert calculo.nome_seguro(' V01 - Ana/Bia: "x" ') == "V01 - Ana-Bia- -x-"


def test_domingo_e_feriado_nao_contam_como_dia_util(base):
    extrato = calculo.calcular_extrato(base, 1)
    linha_do_feriado = calculo.PRIMEIRO_DIA + 11        # 12/10, segunda-feira
    linha_do_domingo = calculo.PRIMEIRO_DIA + 3         # 04/10
    assert extrato[(linha_do_feriado, calculo.COL_B)] == "segunda-feira"
    assert extrato[(linha_do_feriado, calculo.COL_C)] == "Não"
    assert extrato[(linha_do_domingo, calculo.COL_C)] == "Não"
    assert extrato[calculo.DIAS_UTEIS] == 26


def test_total_a_pagar_e_a_soma_das_parcelas(base):
    for numero in base.vendedores:
        extrato = calculo.calcular_extrato(base, numero)
        parcelas = sum(extrato[posicao] for posicao in
                       (calculo.COMISSAO, calculo.ADICIONAL, calculo.BONUS, calculo.DSR))
        assert extrato[calculo.TOTAL] == pytest.approx(parcelas, abs=0.005)


def test_bonus_so_para_quem_bateu_a_meta(base):
    for numero in base.vendedores:
        extrato = calculo.calcular_extrato(base, numero)
        esperado = base.bonus if extrato[calculo.PCT_META] >= 1 else 0
        assert extrato[calculo.BONUS] == esperado


def test_mes_de_30_dias_deixa_a_ultima_linha_em_branco(base):
    novembro = base._replace(mes=calculo.serial(datetime.date(2026, 11, 1)))
    extrato = calculo.calcular_extrato(novembro, 1)
    assert all(extrato[(calculo.ULTIMO_DIA, coluna)] == "" for coluna in range(1, 10))
    assert extrato[(calculo.ULTIMO_DIA - 1, calculo.COL_A)] == calculo.serial(datetime.date(2026, 11, 30))
    assert extrato[calculo.DIAS_UTEIS] == 23            # 30 dias - 5 domingos - 2 feriados em dia de semana


# ------------------------------------------------- conferencia com o Excel

def test_todos_os_extratos_batem_com_os_do_excel(tmp_path):
    arquivos = gerar_extratos.gerar(destino=tmp_path)
    resultado = validar.comparar_pastas(tmp_path)

    assert len(arquivos) == 40
    assert resultado.arquivos == 40
    assert resultado.faltando == [] and resultado.sobrando == []
    assert sum(resultado.diferentes.values()) == 0, resultado.diferencas[:5]
    assert sum(resultado.iguais.values()) > 14000
    assert resultado.maior_diferenca == 0


def test_conferencia_acusa_regra_alterada(base, tmp_path):
    alterada = base._replace(bonus=base.bonus + 1)
    gerar_extratos.gerar(destino=tmp_path, base=alterada)
    resultado = validar.comparar_pastas(tmp_path)

    com_bonus = sum(1 for numero in base.vendedores
                    if calculo.calcular_extrato(base, numero)[calculo.PCT_META] >= 1)
    # cada vendedor com bonus diverge em duas celulas: o bonus e o total a pagar
    assert sum(resultado.diferentes.values()) == 2 * com_bonus


def test_conferencia_pega_o_arredondamento_do_python(base, tmp_path, monkeypatch):
    monkeypatch.setattr(calculo, "arredondar", lambda valor, casas=2: round(valor, casas))
    gerar_extratos.gerar(destino=tmp_path, base=base)
    resultado = validar.comparar_pastas(tmp_path)

    assert sum(resultado.diferentes.values()) > 0
    assert all(abs(d.obtido - d.esperado) < 0.011 for d in resultado.diferencas)


def test_arquivo_faltando_aparece_no_resultado(tmp_path):
    gerar_extratos.gerar(destino=tmp_path, ate=3)
    resultado = validar.comparar_pastas(tmp_path)
    assert resultado.arquivos == 3
    assert len(resultado.faltando) == 37


# ------------------------------------------------------------- gravacao

def test_gravacao_so_mexe_na_planilha_e_no_grafico(tmp_path):
    arquivo = gerar_extratos.gerar(destino=tmp_path, ate=2)[1]
    with zipfile.ZipFile(gerar_extratos.MODELO) as modelo, zipfile.ZipFile(arquivo) as gerado:
        assert gerado.namelist() == modelo.namelist()
        alteradas = [nome for nome in modelo.namelist() if modelo.read(nome) != gerado.read(nome)]
    assert sorted(alteradas) == ["xl/charts/chart1.xml", "xl/worksheets/sheet1.xml"]


def test_grafico_guarda_os_valores_do_proprio_vendedor(base, tmp_path):
    arquivo = gerar_extratos.gerar(destino=tmp_path, ate=2)[1]
    extrato = calculo.calcular_extrato(base, 2)
    with zipfile.ZipFile(arquivo) as gerado:
        grafico = gerado.read("xl/charts/chart1.xml").decode("utf-8")
    primeiro_dia = escritor._numero(extrato[(calculo.PRIMEIRO_DIA, calculo.COL_G)])
    ultimo_dia = escritor._numero(extrato[(calculo.ULTIMO_DIA, calculo.COL_G)])
    assert f'<c:pt idx="0"><c:v>{primeiro_dia}</c:v></c:pt>' in grafico
    assert f'<c:pt idx="30"><c:v>{ultimo_dia}</c:v></c:pt>' in grafico


def test_modelo_sem_uma_celula_esperada_e_recusado():
    alvo = calculo.celulas_calculadas() | {(200, 1)}
    with pytest.raises(ValueError, match="Exporte o modelo de novo"):
        escritor.Modelo(gerar_extratos.MODELO, alvo)


def test_texto_com_caracteres_especiais_e_gravado_inteiro(base, tmp_path):
    import openpyxl
    molde = escritor.Modelo(gerar_extratos.MODELO, calculo.celulas_calculadas())
    extrato = calculo.calcular_extrato(base, 1)
    extrato[calculo.NOME] = 'Souza & Filhos <"teste">'
    destino = tmp_path / "especial.xlsx"
    molde.gravar(destino, extrato)
    assert openpyxl.load_workbook(destino).active.cell(*calculo.NOME).value == 'Souza & Filhos <"teste">'


# ------------------------------------------------------- linha de comando

def test_linha_de_comando_gera_so_os_primeiros(tmp_path, capsys):
    codigo = gerar_extratos.main(["--ate", "3", "--destino", str(tmp_path)])
    saida = capsys.readouterr().out
    assert codigo == 0
    assert len(list(tmp_path.glob("*.xlsx"))) == 3
    assert "3 extratos gravados" in saida


def test_linha_de_comando_avisa_quando_falta_a_planilha(tmp_path, capsys):
    codigo = gerar_extratos.main(["--origem", str(tmp_path / "nao_existe.xlsm")])
    assert codigo == 2
    assert "Não achei" in capsys.readouterr().out

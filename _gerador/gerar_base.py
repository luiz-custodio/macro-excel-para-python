# -*- coding: utf-8 -*-
"""
Monta a planilha de exemplo: dados ficticios, a aba Extrato com as formulas e o
grafico. O resultado (comissoes_base.xlsx) ainda nao tem a macro nem valores
calculados; quem completa e o Excel, pelo montar_no_excel.ps1.

Todos os nomes, pedidos e valores sao inventados e saem sempre iguais (semente
fixa), para que a referencia gravada pelo Excel continue valendo.

    python _gerador/gerar_base.py
"""

import datetime
import random
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import NumFmt
from openpyxl.drawing.text import CharacterProperties, ParagraphProperties
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import calculo as C  # noqa: E402

SEMENTE = 20261001
MES = datetime.date(2026, 10, 1)
N_VENDEDORES = 40

NOMES = ["Ana", "Bruno", "Carla", "Diego", "Elisa", "Fábio", "Gabriela", "Heitor",
         "Isabela", "João", "Karina", "Leandro", "Marina", "Nelson", "Olívia",
         "Paulo", "Rafaela", "Sérgio", "Tatiane", "Vítor"]
SOBRENOMES = ["Almeida", "Barros", "Cardoso", "Duarte", "Esteves", "Ferraz",
              "Guimarães", "Lacerda", "Moura", "Nogueira", "Pacheco", "Queiroz",
              "Rezende", "Siqueira", "Teixeira", "Vasconcelos"]
REGIOES = ["Sul", "Sudeste", "Centro-Oeste", "Nordeste", "Norte"]
RAMOS = ["Mercado", "Padaria", "Farmácia", "Papelaria", "Pet Shop", "Autopeças",
         "Ferragens", "Ótica", "Livraria", "Restaurante", "Oficina", "Clínica"]
LUGARES = ["Boa Vista", "São Jorge", "Central", "do Vale", "Bela Vista", "Primavera",
           "Santa Rita", "do Porto", "Jardim", "Aurora", "Horizonte", "das Flores",
           "Planalto", "do Lago", "Esperança", "Nova Era", "Ipê", "Colina"]
LINHAS = [("Básica", 0.0, 0.35), ("Profissional", 0.005, 0.28), ("Premium", 0.015, 0.15),
          ("Serviços", 0.01, 0.12), ("Acessórios", 0.0, 0.10)]
FAIXAS = [(0.0, 0.015), (0.8, 0.025), (1.0, 0.035), (1.2, 0.045)]
BONUS = 600
FERIADOS = [(datetime.date(2026, 9, 7), "Independência"),
            (datetime.date(2026, 10, 12), "Nossa Senhora Aparecida"),
            (datetime.date(2026, 11, 2), "Finados"),
            (datetime.date(2026, 11, 15), "Proclamação da República"),
            (datetime.date(2026, 11, 20), "Consciência Negra"),
            (datetime.date(2026, 12, 25), "Natal")]

AZUL = "1F3A5F"
CINZA = "F2F4F7"
VERDE = "E6F2EA"
BORDA = Side(style="thin", color="D0D5DD")
MOEDA = "#,##0.00"
PERCENTUAL = "0.0%"
DATA = "dd/mm/yyyy"


# ------------------------------------------------------------------ os dados

def gerar_dados():
    sorteio = random.Random(SEMENTE)

    pares = [(n, s) for n in NOMES for s in SOBRENOMES]
    sorteio.shuffle(pares)
    vendedores = []
    for numero in range(1, N_VENDEDORES + 1):
        nome, sobrenome = pares[numero - 1]
        vendedores.append({
            "numero": numero, "codigo": f"V{numero:03d}", "nome": f"{nome} {sobrenome}",
            "regiao": sorteio.choice(REGIOES),
            "meta": sorteio.randrange(90, 250, 10) * 1000,
            "desempenho": sorteio.uniform(0.62, 1.32),
            "devolucao": sorteio.choice([0.02, 0.03, 0.03, 0.04, 0.08]),
        })

    clientes = sorted({f"{sorteio.choice(RAMOS)} {sorteio.choice(LUGARES)}" for _ in range(900)})

    feriados = {data for data, _ in FERIADOS}
    dias, pesos = [], []
    dia = MES
    while dia.month == MES.month:
        dias.append(dia)
        if dia.weekday() == 6 or dia in feriados:
            pesos.append(0.04)
        elif dia.weekday() == 5:
            pesos.append(0.5)
        else:
            pesos.append(1.0)
        dia += datetime.timedelta(days=1)

    nomes_linhas = [nome for nome, _, _ in LINHAS]
    pesos_linhas = [peso for _, _, peso in LINHAS]
    vendas = []
    for vendedor in vendedores:
        alvo = vendedor["meta"] * vendedor["desempenho"]
        vendido = 0.0
        while vendido < alvo:
            valor = max(25.0, round(sorteio.lognormvariate(5.4, 0.8), 2))
            acaso = sorteio.random()
            if acaso < 0.04:
                situacao = "Cancelado"
            elif acaso < 0.04 + vendedor["devolucao"]:
                situacao = "Devolvido"
            else:
                situacao = "Faturado"
                vendido += valor
            vendas.append([sorteio.choices(dias, pesos)[0], sorteio.random(), vendedor["codigo"],
                           sorteio.choice(clientes), sorteio.choices(nomes_linhas, pesos_linhas)[0],
                           valor, situacao])
    vendas.sort(key=lambda venda: (venda[0], venda[1]))
    for posicao, venda in enumerate(vendas):
        venda[1] = 100001 + posicao
    return vendedores, vendas


# ----------------------------------------------------------------- as abas

def _cabecalho(planilha, titulos, larguras):
    for coluna, (titulo, largura) in enumerate(zip(titulos, larguras), start=1):
        celula = planilha.cell(1, coluna, titulo)
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=AZUL)
        planilha.column_dimensions[get_column_letter(coluna)].width = largura
    planilha.freeze_panes = "A2"


def abas_de_dados(pasta, vendedores, vendas):
    aba = pasta.create_sheet("Vendas")
    _cabecalho(aba, ["Data", "Pedido", "Vendedor", "Cliente", "Linha", "Valor", "Situação"],
               [12, 10, 10, 30, 14, 12, 12])
    for venda in vendas:
        aba.append(venda)
    for linha in range(2, len(vendas) + 2):
        aba.cell(linha, 1).number_format = DATA
        aba.cell(linha, 6).number_format = MOEDA

    aba = pasta.create_sheet("Vendedores")
    _cabecalho(aba, ["Nº", "Código", "Nome", "Região", "Meta mensal"], [6, 10, 26, 16, 14])
    for v in vendedores:
        aba.append([v["numero"], v["codigo"], v["nome"], v["regiao"], v["meta"]])
        aba.cell(aba.max_row, 5).number_format = MOEDA

    aba = pasta.create_sheet("Faixas")
    _cabecalho(aba, ["% da meta a partir de", "Taxa de comissão", "", "Regra", "Valor"],
               [22, 18, 4, 34, 12])
    for inicio, taxa in FAIXAS:
        aba.append([inicio, taxa])
        aba.cell(aba.max_row, 1).number_format = "0%"
        aba.cell(aba.max_row, 2).number_format = PERCENTUAL
    aba["D2"] = "Bônus ao atingir a meta (R$)"
    aba["E2"] = BONUS
    aba["E2"].number_format = MOEDA

    aba = pasta.create_sheet("Linhas")
    _cabecalho(aba, ["Linha de produto", "Adicional de comissão"], [20, 22])
    for nome, adicional, _ in LINHAS:
        aba.append([nome, adicional])
        aba.cell(aba.max_row, 2).number_format = PERCENTUAL

    aba = pasta.create_sheet("Feriados")
    _cabecalho(aba, ["Data", "Feriado"], [12, 30])
    for data, nome in FERIADOS:
        aba.append([data, nome])
        aba.cell(aba.max_row, 1).number_format = DATA


def _rotulo(aba, referencia, texto, mesclar=None):
    celula = aba[referencia]
    celula.value = texto
    celula.font = Font(color="475467")
    celula.fill = PatternFill("solid", fgColor=CINZA)
    celula.border = Border(bottom=BORDA)
    if mesclar:
        aba.merge_cells(mesclar)
        aba[mesclar.split(":")[1]].border = Border(bottom=BORDA)


def _valor(aba, posicao, formula, formato=None, negrito=False, alinhamento="right"):
    celula = aba.cell(*posicao)
    celula.value = formula
    celula.border = Border(bottom=BORDA)
    celula.alignment = Alignment(horizontal=alinhamento)
    if formato:
        celula.number_format = formato
    if negrito:
        celula.font = Font(bold=True)
    return celula


def aba_extrato(aba):
    aba.title = "Extrato"
    aba.sheet_view.showGridLines = False
    for coluna, largura in zip("ABCDEFGHI", [13, 17, 11, 17, 15, 14, 15, 15, 14]):
        aba.column_dimensions[coluna].width = largura

    aba.merge_cells("A1:I1")
    aba["A1"] = "Extrato de comissões"
    aba["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    aba["A1"].fill = PatternFill("solid", fgColor=AZUL)
    aba["A1"].alignment = Alignment(vertical="center", indent=1)
    aba.row_dimensions[1].height = 30
    aba.merge_cells("A2:I2")
    aba["A2"] = "Distribuidora Exemplo Ltda. · dados fictícios"
    aba["A2"].font = Font(italic=True, color="667085")
    aba["A2"].alignment = Alignment(indent=1)

    busca = "MATCH($B$4,Vendedores!$A:$A,0)"
    _rotulo(aba, "A4", "Nº")
    _valor(aba, C.NUMERO, 1, alinhamento="left")
    _rotulo(aba, "A5", "Vendedor")
    _valor(aba, C.NOME, f"=INDEX(Vendedores!$C:$C,{busca})", negrito=True, alinhamento="left")
    aba.merge_cells("B5:C5")
    _rotulo(aba, "A6", "Código")
    _valor(aba, C.CODIGO, f"=INDEX(Vendedores!$B:$B,{busca})", alinhamento="left")
    _rotulo(aba, "A7", "Região")
    _valor(aba, C.REGIAO, f"=INDEX(Vendedores!$D:$D,{busca})", alinhamento="left")
    _rotulo(aba, "A8", "Mês")
    _valor(aba, C.MES, MES, 'mmmm" de "yyyy', alinhamento="left")
    aba.merge_cells("B8:C8")

    _rotulo(aba, "D4", "Meta do mês")
    _valor(aba, C.META, f"=INDEX(Vendedores!$E:$E,{busca})", MOEDA)
    _rotulo(aba, "D5", "Vendido líquido")
    _valor(aba, C.LIQUIDO, "=G44", MOEDA)
    _rotulo(aba, "D6", "% da meta")
    _valor(aba, C.PCT_META, "=IF(E4>0,E5/E4,0)", PERCENTUAL, negrito=True)
    _rotulo(aba, "D7", "Taxa da faixa")
    _valor(aba, C.TAXA, "=VLOOKUP(E6,Faixas!$A$2:$B$5,2,TRUE)", PERCENTUAL)
    _rotulo(aba, "D8", "Dias úteis")
    _valor(aba, C.DIAS_UTEIS, '=COUNTIF(C13:C43,"Sim")')

    _rotulo(aba, "G4", "Comissão da faixa", "G4:H4")
    _valor(aba, C.COMISSAO, "=ROUND(E5*E7,2)", MOEDA)
    _rotulo(aba, "G5", "Adicional por linha", "G5:H5")
    _valor(aba, C.ADICIONAL, "=E52", MOEDA)
    _rotulo(aba, "G6", "Bônus de meta", "G6:H6")
    _valor(aba, C.BONUS, "=IF(E6>=1,Faixas!$E$2,0)", MOEDA)
    _rotulo(aba, "G7", "Descanso remunerado (DSR)", "G7:H7")
    _valor(aba, C.DSR, "=IF(E8>0,ROUND((I4+I5)/E8*(COUNT(A13:A43)-E8),2),0)", MOEDA)
    _rotulo(aba, "G8", "Total a pagar", "G8:H8")
    total = _valor(aba, C.TOTAL, "=SUM(I4:I7)", MOEDA, negrito=True)
    for referencia in ("G8", "H8"):
        aba[referencia].fill = PatternFill("solid", fgColor=VERDE)
        aba[referencia].font = Font(bold=True)
    total.fill = PatternFill("solid", fgColor=VERDE)

    aba.merge_cells("A10:I10")
    aba["A10"] = ('=TRIM(IF(E6>=1,"' + C.AVISO_META + '",IF(E6<0.8,"' + C.AVISO_MINIMA + '",""))'
                  '&IF(E44>0,IF(F44/E44>0.05," ' + C.AVISO_DEVOLUCAO + '",""),""))')
    aba["A10"].font = Font(bold=True, color="B54708")
    aba["A10"].alignment = Alignment(indent=1)

    # --- tabela diaria ------------------------------------------------------
    titulos = ["Data", "Dia da semana", "Dia útil", "Pedidos", "Vendido",
               "Devolvido", "Líquido", "Acumulado", "% da meta"]
    for coluna, titulo in enumerate(titulos, start=1):
        celula = aba.cell(C.CABECALHO_DIAS, coluna, titulo)
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=AZUL)
        celula.alignment = Alignment(horizontal="left" if coluna <= 3 else "right")

    def criterio(situacao, linha):
        return (f'Vendas!$C:$C,$B$6,Vendas!$A:$A,$A{linha},Vendas!$G:$G,"{situacao}"')

    for linha in range(C.PRIMEIRO_DIA, C.ULTIMO_DIA + 1):
        vazia = f'$A{linha}=""'
        if linha == C.PRIMEIRO_DIA:
            data = "=$B$8"
        else:
            data = f'=IF(A{linha - 1}="","",IF(MONTH(A{linha - 1}+1)=MONTH($B$8),A{linha - 1}+1,""))'
        formulas = [
            (data, DATA),
            (f'=IF({vazia},"",CHOOSE(WEEKDAY(A{linha}),"domingo","segunda-feira","terça-feira",'
             '"quarta-feira","quinta-feira","sexta-feira","sábado"))', None),
            (f'=IF({vazia},"",IF(OR(WEEKDAY(A{linha})=1,COUNTIF(Feriados!$A:$A,A{linha})>0),'
             '"Não","Sim"))', None),
            (f'=IF({vazia},"",COUNTIFS({criterio("Faturado", linha)})'
             f'+COUNTIFS({criterio("Devolvido", linha)}))', "0"),
            (f'=IF({vazia},"",SUMIFS(Vendas!$F:$F,{criterio("Faturado", linha)})'
             f'+SUMIFS(Vendas!$F:$F,{criterio("Devolvido", linha)}))', MOEDA),
            (f'=IF({vazia},"",SUMIFS(Vendas!$F:$F,{criterio("Devolvido", linha)}))', MOEDA),
            (f'=IF({vazia},"",E{linha}-F{linha})', MOEDA),
            (f'=IF({vazia},"",SUM($G${C.PRIMEIRO_DIA}:G{linha}))', MOEDA),
            (f'=IF(OR({vazia},$E$4=0),"",H{linha}/$E$4)', PERCENTUAL),
        ]
        for coluna, (formula, formato) in enumerate(formulas, start=1):
            celula = aba.cell(linha, coluna, formula)
            celula.border = Border(bottom=BORDA)
            celula.alignment = Alignment(horizontal="left" if coluna <= 3 else "right")
            if formato:
                celula.number_format = formato

    faixa = f"A{C.PRIMEIRO_DIA}:I{C.ULTIMO_DIA}"
    aba.conditional_formatting.add(faixa, FormulaRule(
        formula=[f'$C{C.PRIMEIRO_DIA}="Não"'], font=Font(color="98A2B3"),
        fill=PatternFill("solid", bgColor=CINZA)))
    aba.conditional_formatting.add(f"I{C.PRIMEIRO_DIA}:I{C.TOTAL_DIAS}", CellIsRule(
        operator="greaterThanOrEqual", formula=["1"], font=Font(bold=True, color="067647")))

    aba.cell(C.TOTAL_DIAS, 1, "Total")
    intervalo = f"{C.PRIMEIRO_DIA}:{{c}}{C.ULTIMO_DIA}"
    for coluna, formato in ((4, "0"), (5, MOEDA), (6, MOEDA), (7, MOEDA)):
        letra = get_column_letter(coluna)
        aba.cell(C.TOTAL_DIAS, coluna, f"=SUM({letra}{intervalo.format(c=letra)})").number_format = formato
    aba.cell(C.TOTAL_DIAS, 9, f'=IF($E$4=0,"",G{C.TOTAL_DIAS}/$E$4)').number_format = PERCENTUAL
    for coluna in range(1, 10):
        celula = aba.cell(C.TOTAL_DIAS, coluna)
        celula.font = Font(bold=True)
        celula.fill = PatternFill("solid", fgColor=CINZA)
        celula.alignment = Alignment(horizontal="left" if coluna <= 3 else "right")

    # --- por linha de produto e indicadores ---------------------------------
    for coluna, titulo in enumerate(["Linha", "Vendido líquido", "Participação",
                                     "Adicional", "Comissão"], start=1):
        celula = aba.cell(C.CABECALHO_LINHAS, coluna, titulo)
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=AZUL)
        celula.alignment = Alignment(horizontal="left" if coluna == 1 else "right")
    for posicao in range(len(LINHAS)):
        linha = C.PRIMEIRA_LINHA + posicao
        formulas = [
            (f"=Linhas!A{posicao + 2}", None),
            (f'=SUMIFS(Vendas!$F:$F,Vendas!$C:$C,$B$6,Vendas!$E:$E,A{linha},Vendas!$G:$G,"Faturado")', MOEDA),
            (f"=IF($B${C.TOTAL_LINHAS}=0,0,B{linha}/$B${C.TOTAL_LINHAS})", PERCENTUAL),
            (f"=Linhas!B{posicao + 2}", PERCENTUAL),
            (f"=ROUND(B{linha}*D{linha},2)", MOEDA),
        ]
        for coluna, (formula, formato) in enumerate(formulas, start=1):
            celula = aba.cell(linha, coluna, formula)
            celula.border = Border(bottom=BORDA)
            celula.alignment = Alignment(horizontal="left" if coluna == 1 else "right")
            if formato:
                celula.number_format = formato
    aba.cell(C.TOTAL_LINHAS, 1, "Total")
    primeira, ultima = C.PRIMEIRA_LINHA, C.TOTAL_LINHAS - 1
    aba.cell(C.TOTAL_LINHAS, 2, f"=SUM(B{primeira}:B{ultima})").number_format = MOEDA
    aba.cell(C.TOTAL_LINHAS, 3, f"=SUM(C{primeira}:C{ultima})").number_format = PERCENTUAL
    aba.cell(C.TOTAL_LINHAS, 5, f"=SUM(E{primeira}:E{ultima})").number_format = MOEDA
    for coluna in range(1, 6):
        celula = aba.cell(C.TOTAL_LINHAS, coluna)
        celula.font = Font(bold=True)
        celula.fill = PatternFill("solid", fgColor=CINZA)
        celula.alignment = Alignment(horizontal="left" if coluna == 1 else "right")

    aba.merge_cells(f"G{C.CABECALHO_LINHAS}:I{C.CABECALHO_LINHAS}")
    celula = aba.cell(C.CABECALHO_LINHAS, 7, "Indicadores do mês")
    celula.font = Font(bold=True, color="FFFFFF")
    for coluna in (7, 8, 9):
        aba.cell(C.CABECALHO_LINHAS, coluna).fill = PatternFill("solid", fgColor=AZUL)
    dias = f"{C.PRIMEIRO_DIA}:{{c}}{C.ULTIMO_DIA}"
    liquidos, datas = "G" + dias.format(c="G"), "A" + dias.format(c="A")
    indicadores = [
        ("Pedidos no mês", C.PEDIDOS_MES, f"=D{C.TOTAL_DIAS}", "0"),
        ("Ticket médio", C.TICKET, f"=IF(D{C.TOTAL_DIAS}>0,E{C.TOTAL_DIAS}/D{C.TOTAL_DIAS},0)", MOEDA),
        ("Maior pedido", C.MAIOR_PEDIDO,
         '=_xlfn.MAXIFS(Vendas!$F:$F,Vendas!$C:$C,$B$6,Vendas!$G:$G,"Faturado")', MOEDA),
        ("Melhor dia", C.MELHOR_DIA,
         f'=IF(MAX({liquidos})>0,INDEX({datas},MATCH(MAX({liquidos}),{liquidos},0)),"")', DATA),
        ("Média por dia útil", C.MEDIA_DIA_UTIL, "=IF(E8>0,E5/E8,0)", MOEDA),
    ]
    for rotulo, posicao, formula, formato in indicadores:
        linha = posicao[0]
        _rotulo(aba, f"G{linha}", rotulo, f"G{linha}:H{linha}")
        _valor(aba, posicao, formula, formato)

    # --- grafico ------------------------------------------------------------
    grafico = BarChart()
    grafico.type = "col"
    grafico.title = "Vendido líquido por dia (R$)"
    grafico.title.overlay = False
    fonte = CharacterProperties(sz=1100, b=True, solidFill="344054")
    grafico.title.tx.rich.p[0].pPr = ParagraphProperties(defRPr=fonte)
    grafico.title.tx.rich.p[0].r[0].rPr = fonte
    grafico.roundedCorners = False
    grafico.legend = None
    grafico.height, grafico.width = 7.2, 24.6
    grafico.gapWidth = 60
    grafico.add_data(Reference(aba, min_col=7, min_row=C.PRIMEIRO_DIA, max_row=C.ULTIMO_DIA))
    grafico.set_categories(Reference(aba, min_col=1, min_row=C.PRIMEIRO_DIA, max_row=C.ULTIMO_DIA))
    grafico.series[0].graphicalProperties.solidFill = "2E6DA4"
    grafico.series[0].graphicalProperties.line.solidFill = "2E6DA4"
    grafico.x_axis.numFmt = NumFmt(formatCode="d", sourceLinked=False)
    grafico.y_axis.numFmt = NumFmt(formatCode="#,##0", sourceLinked=False)
    grafico.x_axis.delete = False
    grafico.y_axis.delete = False
    aba.add_chart(grafico, "A54")

    aba.page_setup.orientation = "portrait"
    aba.page_setup.paperSize = aba.PAPERSIZE_A4
    aba.page_setup.fitToWidth = 1
    aba.page_setup.fitToHeight = 1
    aba.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    aba.print_area = "A1:I69"
    aba.page_margins.left = aba.page_margins.right = 0.4
    aba.page_margins.top = aba.page_margins.bottom = 0.4


def main():
    vendedores, vendas = gerar_dados()
    pasta = Workbook()
    aba_extrato(pasta.active)
    abas_de_dados(pasta, vendedores, vendas)
    destino = Path(__file__).resolve().parent / "comissoes_base.xlsx"
    pasta.save(destino)
    faturado = sum(v[5] for v in vendas if v[6] == "Faturado")
    print(f"{destino.name}: {len(vendedores)} vendedores, {len(vendas)} pedidos, "
          f"R$ {faturado:,.2f} faturados")


if __name__ == "__main__":
    main()

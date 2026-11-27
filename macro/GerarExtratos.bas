Attribute VB_Name = "ModExtratos"
Option Explicit

'==============================================================================
' GerarExtratos
'
' A macro original: gera um arquivo por vendedor, do jeito mais comum de fazer
' isso no Excel. Para cada vendedor ela
'
'   1. troca o numero em Extrato!B4 e espera o Excel recalcular a pasta;
'   2. copia a aba Extrato para uma pasta nova;
'   3. converte as formulas em valores e remove o vinculo com esta pasta;
'   4. salva como "<codigo> - <nome>.xlsx" e fecha.
'
' Funciona, mas o Excel fica ocupado do comeco ao fim, e o tempo cresce com o
' numero de vendedores e com o tamanho da aba Vendas.
'
' O mesmo resultado sai do gerar_extratos.py sem abrir o Excel. Os arquivos que
' esta macro grava sao a referencia usada pelo validar.py para conferir o
' programa celula a celula.
'==============================================================================

Public Sub GerarExtratos()
    Dim segundos As Double
    segundos = GerarExtratosEm(ThisWorkbook.Path & "\saida_macro")
    MsgBox "Extratos gerados em " & Format(segundos, "0.0") & " segundos.", vbInformation
End Sub


' Faz o trabalho e devolve o tempo gasto, em segundos.
Public Function GerarExtratosEm(ByVal pasta As String) As Double
    Dim guia As Worksheet
    Dim novo As Workbook
    Dim i As Long, total As Long, original As Long
    Dim nome As String
    Dim t0 As Double

    t0 = Timer
    Set guia = ThisWorkbook.Worksheets("Extrato")
    total = Application.WorksheetFunction.Max(ThisWorkbook.Worksheets("Vendedores").Range("A:A"))
    original = guia.Range("B4").Value

    If Right$(pasta, 1) <> "\" Then pasta = pasta & "\"
    If Len(Dir(pasta, vbDirectory)) = 0 Then MkDir pasta

    Application.DisplayAlerts = False
    For i = 1 To total
        guia.Range("B4").Value = i
        nome = NomeSeguro(guia.Range("B6").Text & " - " & guia.Range("B5").Text)

        guia.Copy
        Set novo = ActiveWorkbook
        With novo.Worksheets(1).UsedRange
            .Value = .Value
        End With
        QuebrarVinculos novo
        novo.SaveAs Filename:=pasta & nome & ".xlsx", FileFormat:=xlOpenXMLWorkbook
        novo.Close SaveChanges:=False
    Next i

    guia.Range("B4").Value = original
    Application.DisplayAlerts = True
    GerarExtratosEm = Timer - t0
End Function


'==============================================================================
' ExportarModelo
'
' Grava modelo.xlsx: a aba Extrato sem formulas, com a formatacao, as celulas
' mescladas, a formatacao condicional e o grafico. E o esqueleto que o
' gerar_extratos.py preenche. So precisa rodar de novo quando o desenho da aba
' mudar.
'==============================================================================

Public Sub ExportarModelo()
    ExportarModeloEm ThisWorkbook.Path & "\modelo.xlsx"
    MsgBox "Modelo gravado em " & ThisWorkbook.Path & "\modelo.xlsx", vbInformation
End Sub


Public Sub ExportarModeloEm(ByVal destino As String)
    Dim novo As Workbook

    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Extrato").Copy
    Set novo = ActiveWorkbook
    With novo.Worksheets(1).UsedRange
        .Value = .Value
    End With
    QuebrarVinculos novo
    novo.SaveAs Filename:=destino, FileFormat:=xlOpenXMLWorkbook
    novo.Close SaveChanges:=False
    Application.DisplayAlerts = True
End Sub


' A copia da aba nasce com um vinculo para esta pasta, mesmo depois de as
' formulas virarem valores. Sem remover, cada arquivo abre com o aviso de
' "vinculos externos".
Private Sub QuebrarVinculos(ByVal pasta As Workbook)
    Dim vinculos As Variant, k As Long
    vinculos = pasta.LinkSources(xlExcelLinks)
    If IsEmpty(vinculos) Then Exit Sub
    For k = LBound(vinculos) To UBound(vinculos)
        pasta.BreakLink Name:=vinculos(k), Type:=xlLinkTypeExcelLinks
    Next k
End Sub


' Tira o que o Windows nao aceita em nome de arquivo. Sem isso, um unico nome
' com "/" derruba a rodada no meio.
Private Function NomeSeguro(ByVal s As String) As String
    Dim proibidos As Variant, k As Long
    proibidos = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For k = LBound(proibidos) To UBound(proibidos)
        s = Replace(s, proibidos(k), "-")
    Next k
    NomeSeguro = Trim(s)
End Function

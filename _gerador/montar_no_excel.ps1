# Completa a planilha de exemplo no Excel:
#   1. abre comissoes_base.xlsx, injeta a macro e salva como comissoes.xlsm, ja calculada;
#   2. roda ExportarModelo  -> modelo.xlsx;
#   3. roda GerarExtratos   -> referencia_excel\*.xlsx, medindo o tempo.
#
# Precisa do Excel instalado e da opcao "Confiar no acesso ao modelo de objeto do
# projeto do VBA" ligada (Central de Confiabilidade > Configuracoes de Macro).
# So e necessario rodar de novo se a planilha de exemplo mudar.
#
#   powershell -ExecutionPolicy Bypass -File _gerador\montar_no_excel.ps1

$ErrorActionPreference = 'Stop'
$raiz = Split-Path -Parent $PSScriptRoot
$base = Join-Path $PSScriptRoot 'comissoes_base.xlsx'
$xlsm = Join-Path $raiz 'comissoes.xlsm'
$modelo = Join-Path $raiz 'modelo.xlsx'
$referencia = Join-Path $raiz 'referencia_excel'
$macro = Join-Path $raiz 'macro\GerarExtratos.bas'

if (Test-Path $referencia) { Remove-Item (Join-Path $referencia '*.xlsx') -Force }
foreach ($arquivo in @($xlsm, $modelo)) { if (Test-Path $arquivo) { Remove-Item $arquivo -Force } }

# A linha "Attribute VB_Name" so vale para Arquivo > Importar; aqui o nome vai a parte.
$codigo = (Get-Content $macro -Encoding UTF8 | Where-Object { $_ -notmatch '^Attribute VB_Name' }) -join "`r`n"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$pasta = $null
try {
    $pasta = $excel.Workbooks.Open($base)
    $modulo = $pasta.VBProject.VBComponents.Add(1)
    $modulo.Name = 'ModExtratos'
    $modulo.CodeModule.AddFromString($codigo)

    $excel.CalculateFull()
    $pasta.SaveAs($xlsm, 52)          # 52 = pasta habilitada para macro

    $excel.Run('ExportarModeloEm', $modelo) | Out-Null
    $segundos = $excel.Run('GerarExtratosEm', $referencia)
    $pasta.Save()

    $arquivos = (Get-ChildItem $referencia -Filter *.xlsx).Count
    $texto = '{0} arquivos em {1:N1} segundos' -f $arquivos, $segundos
    Set-Content -Path (Join-Path $referencia 'tempo_da_macro.txt') -Value $texto -Encoding UTF8
    Write-Output "Macro: $texto"
}
finally {
    if ($pasta) { $pasta.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

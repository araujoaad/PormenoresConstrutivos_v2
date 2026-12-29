param([string]$Excel)
$ErrorActionPreference = 'Stop'
try {
    $python = Join-Path $PSScriptRoot 'python\python.exe'
    if (-not (Test-Path -LiteralPath $python)) { throw 'Falta instalar: faça duplo clique em instalar.bat.' }

    if (-not $Excel) {
        Add-Type -AssemblyName System.Windows.Forms
        $janela = New-Object System.Windows.Forms.OpenFileDialog
        $janela.Title = 'Escolha o Excel com os elementos construtivos'
        $janela.Filter = 'Excel 97-2003 (*.xls)|*.xls'
        if ($janela.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { exit 0 }
        $Excel = $janela.FileName
    }
    $base = Join-Path (Split-Path -Parent $Excel) ([IO.Path]::GetFileNameWithoutExtension($Excel))
    $saida = "${base}_pormenores.dxf"

    [Console]::OutputEncoding = [Text.Encoding]::UTF8
    Write-Host 'A desenhar...'
    & $python -X utf8 (Join-Path $PSScriptRoot 'gerador.py') $Excel $saida
    if ($LASTEXITCODE -ne 0) {
        throw 'Não foi possível criar o desenho. Se o .dxf anterior estiver aberto no AutoCAD, feche-o.'
    }
    Start-Process explorer.exe -ArgumentList "/select,`"$saida`""
    Write-Host ''
    Write-Host 'Pode fechar esta janela.' -ForegroundColor Green
    Start-Sleep -Seconds 8
}
catch {
    Write-Host ''
    Write-Host "Erro: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

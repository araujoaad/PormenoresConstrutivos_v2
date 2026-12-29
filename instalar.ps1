# Instala o programa dentro desta pasta. Só precisa de internet desta vez.
$ErrorActionPreference = 'Stop'
$pasta  = $PSScriptRoot
$url    = 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip'
$md5    = 'fe8ef205f2e9c3ba44d0cf9954e1abd3'
$zip    = Join-Path $pasta 'python-embed.zip'
$python = Join-Path $pasta 'python'
$libs   = Join-Path $pasta 'libs'

try {
    if (-not [Environment]::Is64BitOperatingSystem) { throw 'É necessário Windows de 64 bits.' }
    $rodas = @(Get-ChildItem -LiteralPath $pasta -Filter *.whl)
    if ($rodas.Count -lt 6) { throw 'Faltam ficheiros .whl. Volte a descarregar o pack completo do GitHub.' }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    foreach ($d in $python, $libs) {
        if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force }
    }

    # aceita o ficheiro já descarregado à mão para esta pasta
    $manual = Join-Path $pasta 'python-3.12.10-embed-amd64.zip'
    if (Test-Path -LiteralPath $manual) {
        Copy-Item -LiteralPath $manual -Destination $zip -Force
    } else {
        Write-Host 'A descarregar o Python de python.org (cerca de 11 MB)...'
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = 'SilentlyContinue'
        Invoke-WebRequest -Uri $url -OutFile $zip -UseBasicParsing
    }
    if ((Get-FileHash -LiteralPath $zip -Algorithm MD5).Hash -ne $md5) {
        throw 'O ficheiro do Python veio incompleto ou alterado. Tente outra vez.'
    }

    Write-Host 'A instalar...'
    [IO.Compression.ZipFile]::ExtractToDirectory($zip, $python)
    Remove-Item -LiteralPath $zip
    New-Item -ItemType Directory -Path $libs | Out-Null
    foreach ($r in $rodas) { [IO.Compression.ZipFile]::ExtractToDirectory($r.FullName, $libs) }
    Set-Content -LiteralPath (Join-Path $python 'python312._pth') -Value 'python312.zip', '.', '..\libs' -Encoding ASCII

    & (Join-Path $python 'python.exe') -c 'import ezdxf, xlrd'
    if ($LASTEXITCODE -ne 0) { throw 'O Python foi instalado mas não arranca correctamente.' }

    $atalho = (New-Object -ComObject WScript.Shell).CreateShortcut(
        (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Pormenores construtivos.lnk'))
    $atalho.TargetPath = Join-Path $pasta 'Pormenores.bat'
    $atalho.WorkingDirectory = $pasta
    $atalho.Save()

    Write-Host ''
    Write-Host 'Instalação concluída. Há um atalho no Ambiente de trabalho.' -ForegroundColor Green
}
catch {
    Write-Host ''
    Write-Host "Erro: $($_.Exception.Message)" -ForegroundColor Red
}

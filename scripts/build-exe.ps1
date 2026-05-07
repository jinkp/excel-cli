param(
    [switch]$Clean
)

$ErrorActionPreference = 'Stop'

if ($Clean) {
    if (Test-Path -LiteralPath "build") {
        Remove-Item -LiteralPath "build" -Recurse -Force
    }

    if (Test-Path -LiteralPath "dist") {
        Remove-Item -LiteralPath "dist" -Recurse -Force
    }
}

python -m pip install -e ".[dist]"
python -m PyInstaller --noconfirm --clean "excel-context.spec"

"Exe generado en: dist\excel-context.exe"

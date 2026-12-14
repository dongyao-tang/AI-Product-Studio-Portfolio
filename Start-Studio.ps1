param(
    [ValidateRange(1,65535)][int]$Port = 8765,
    [string]$Database = (Join-Path $PSScriptRoot 'data/studio.sqlite3'),
    [string]$Python
)
$ErrorActionPreference = 'Stop'
if (!$Python) {
    $Python = Join-Path $PSScriptRoot '.venv/Scripts/python.exe'
    if (!(Test-Path -LiteralPath $Python)) {
        $command = Get-Command python -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if (!$command) { throw 'Install Python 3.10+ and create .venv, or specify -Python.' }
        $Python = $command.Source
    }
}
& $Python -B -c 'import openpyxl, PIL'
if ($LASTEXITCODE -ne 0) { throw 'Install dependencies with the selected Python: python -m pip install -r requirements.txt' }
& $Python -B (Join-Path $PSScriptRoot 'app.py') --port $Port --database $Database
exit $LASTEXITCODE

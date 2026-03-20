Set-Location -LiteralPath $PSScriptRoot

$pyScriptPath = Join-Path $PSScriptRoot 'app.py'

if (Get-Command python -ErrorAction SilentlyContinue) {
    python $pyScriptPath
    exit $LASTEXITCODE
}

if (Get-Command py -ErrorAction SilentlyContinue) {
    py $pyScriptPath
    exit $LASTEXITCODE
}

throw 'Python was not found. Install Python 3 and run this script again.'

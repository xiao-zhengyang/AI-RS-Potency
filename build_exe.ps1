param([string]$Python = "python")
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
function Invoke-CheckedPython {
    & $script:Python @args
    if ($LASTEXITCODE -ne 0) { throw "Python failed with exit code $LASTEXITCODE" }
}
Invoke-CheckedPython -m venv .venv
$script:Python = Join-Path $PSScriptRoot ".venv\Scripts\python.exe"
Invoke-CheckedPython -m pip install -r requirements.txt "pyinstaller>=6.16,<7"
Invoke-CheckedPython -m unittest discover -s tests -v
Invoke-CheckedPython -m PyInstaller --clean --noconfirm --onefile --windowed --name AI-RS-Potency --hidden-import matplotlib.backends.backend_agg --collect-data docx main.py
Invoke-CheckedPython main.py --examples dist
$exe = Join-Path $PSScriptRoot 'dist\AI-RS-Potency.exe'
$proc = Start-Process -FilePath $exe -ArgumentList '--smoke-test' -PassThru
if (-not $proc.WaitForExit(180000)) { $proc.Kill(); throw 'Application smoke test timed out.' }
if ($proc.ExitCode -ne 0) { throw "Smoke test failed with exit code $($proc.ExitCode)." }
Get-FileHash -Algorithm SHA256 -Path $exe

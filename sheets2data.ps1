# Runs sheets2data from this folder in PowerShell. If Windows says scripts are disabled, use .\sheets2data.cmd instead.
$before = $env:SHEETS2DATA_COMMAND
try { $env:SHEETS2DATA_COMMAND = './sheets2data'; & "$PSScriptRoot/bin/sheets2data.ps1" @args } finally { $env:SHEETS2DATA_COMMAND = $before }
exit $LASTEXITCODE

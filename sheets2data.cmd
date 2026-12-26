@echo off
rem Runs sheets2data from this folder in the Command Prompt.
setlocal
set "SHEETS2DATA_COMMAND=./sheets2data"
"%~dp0bin\sheets2data.cmd" %*

@echo off
cd /d "%~dp0"
set "EXE_FOUND="
for %%f in ("*.exe") do set "EXE_FOUND=%%f"
if not defined EXE_FOUND goto RUN_PY
start "" "%EXE_FOUND%"
exit /b 0
:RUN_PY
python "%~dp0create_ballots.py"

@echo off
cd /d "%~dp0"
py -3 -m venv .venv || goto error
".venv\Scripts\python.exe" -m pip install pywin32 || goto error
powershell -NoProfile -Command "$ErrorActionPreference='Stop'; $d=(Get-Location).Path; $w=New-Object -ComObject WScript.Shell; $s=$w.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) ('Del R'+[char]237+'o VBA Sync.lnk'))); $s.TargetPath=Join-Path $d '.venv\Scripts\pythonw.exe'; $s.Arguments='manager.py'; $s.WorkingDirectory=$d; $s.IconLocation=(Join-Path $d 'sync.ico'); $s.Save()" || goto error
".venv\Scripts\python.exe" manager.py || goto error
exit /b
:error
echo Comprueba Python 3, el lanzador py y la conexion a Internet.
pause

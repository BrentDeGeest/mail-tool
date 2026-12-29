@echo off
rem Double-click once: puts Mail Swipe with its own icon on your Desktop.
cd /d "%~dp0"
powershell -NoProfile -Command "$d=(Get-Location).Path; $s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Mail Swipe.lnk'); $s.TargetPath=$d+'\Mail Swipe.bat'; $s.WorkingDirectory=$d; $s.IconLocation=$d+'\swipe\icons\icon.ico'; $s.Save()"
if errorlevel 1 (echo That did not work.) else (echo Done. Mail Swipe is on your Desktop.)
pause

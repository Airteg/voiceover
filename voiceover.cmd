@echo off
rem Команда voiceover: озвучування документів з теки prepared поточної теки.
chcp 65001 >nul
set PYTHONUTF8=1
python "%~dp0voiceover.py" %*

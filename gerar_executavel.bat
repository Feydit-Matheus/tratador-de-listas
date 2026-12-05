@echo off
REM Gera dist\TratadorDeListas.exe (rodar no Windows, com Python instalado)
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --name TratadorDeListas tratador_listas.py
echo.
echo Executavel gerado em dist\TratadorDeListas.exe
pause

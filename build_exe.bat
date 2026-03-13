@echo off
cd /d "%~dp0"

if not exist "envio_whatsapp.py" (
    echo ERRO: Execute este arquivo na pasta do PROJETO.
    echo Esta pasta deve conter: envio_whatsapp.py e envio_whatsapp.spec
    echo Caminho correto: C:\Projetos\Envio Whatsapp Python
    pause
    exit /b 1
)

if exist "venv\Scripts\activate.bat" (
    call venv\Scripts\activate.bat
)
echo Instalando PyInstaller...
python -m pip install pyinstaller

echo.
echo Gerando o executavel...
python -m PyInstaller --clean envio_whatsapp.spec

echo.
echo Pronto! O arquivo esta em: %CD%\dist\EnvioWhatsapp.exe
echo.
echo Para distribuir, copie para uma pasta:
echo   - EnvioWhatsapp.exe
echo   - mensagem.txt
echo   - mensagem_atraso_alto.txt
echo   - Pasta "Contatos compilados" (sera criada automaticamente na primeira execucao)
echo.
pause

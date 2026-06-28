@echo off
setlocal enabledelayedexpansion
set "VERSION=3.0"
title Office MCP - Instalador de Dependencias v%VERSION%

:: =============================================
::  CORES
:: =============================================
for /f "delims=" %%a in ('echo prompt $E ^| cmd') do set "ESC=%%a"
set "C_I=%ESC%[96m" & set "C_O=%ESC%[92m" & set "C_W=%ESC%[93m" & set "C_E=%ESC%[91m" & set "C_N=%ESC%[0m"

echo ========================================
echo   Office MCP - Instalador de Dependencias
echo ========================================
echo.

:: =============================================
::  TENTAR POWERSHELL PRIMEIRO
:: =============================================
where powershell >nul 2>&1
if %errorlevel% equ 0 (
    echo %C_I%[INFO] Executando instalador PowerShell (multi-metodo)...%C_N%
    echo.
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dpn0.ps1" -NoPause
    if !errorlevel! equ 0 exit /b 0
    echo.
    echo %C_W%[WARN] PowerShell falhou. Usando fallback Batch...%C_N%
    echo.
)

:: =============================================
::  VERIFICAR PYTHON (com instalacao)
:: =============================================
:check_python
where python >nul 2>&1
if %errorlevel% neq 0 (
    echo %C_W%[WARN] Python nao encontrado. Tentando instalar...%C_N%
    goto :install_python
)
for /f "tokens=*" %%a in ('python --version 2^>^&1') do echo %C_O%[OK] %%a%C_N%
goto :install_pkgs

:: ---- Instalar Python via winget ----
:install_python
echo.
echo ===== METODO 1: winget =====
where winget >nul 2>&1
if %errorlevel% equ 0 (
    winget install "Python.Python.3.12" --accept-source-agreements --accept-package-agreements 2>nul
    if !errorlevel! equ 0 (
        echo %C_O%[OK] Python instalado via winget!%C_N%
        goto :refresh_path
    ) else (
        echo %C_W%[WARN] winget falhou%C_N%
    )
) else (
    echo %C_W%[WARN] winget indisponivel%C_N%
)

:: ---- Instalar Python via scoop ----
echo.
echo ===== METODO 2: scoop =====
where scoop >nul 2>&1
if %errorlevel% equ 0 (
    call scoop install python 2>nul
    if !errorlevel! equ 0 (
        echo %C_O%[OK] Python instalado via scoop!%C_N%
        goto :refresh_path
    ) else (
        echo %C_W%[WARN] scoop falhou%C_N%
    )
) else (
    echo %C_W%[WARN] scoop indisponivel%C_N%
)

:: ---- Instalar Python via chocolatey ----
echo.
echo ===== METODO 3: chocolatey =====
where choco >nul 2>&1
if %errorlevel% equ 0 (
    choco install python -y --no-progress 2>nul
    if !errorlevel! equ 0 (
        echo %C_O%[OK] Python instalado via chocolatey!%C_N%
        goto :refresh_path
    ) else (
        echo %C_W%[WARN] choco falhou%C_N%
    )
) else (
    echo %C_W%[WARN] chocolatey indisponivel%C_N%
)

:: ---- Instalar Python via download direto ----
echo.
echo ===== METODO 4: Download python.org =====
echo %C_I%[INFO] Baixando instalador oficial do Python...%C_N%
set "TEMP_DIR=%TEMP%"
set "INSTALLER=%TEMP_DIR%\python-3.12-installer.exe"
set "PYTHON_URL=https://www.python.org/ftp/python/3.12.9/python-3.12.9-amd64.exe"

:: Tentar download com bitsadmin (nativo do Windows)
bitsadmin /transfer "PythonInstall" %PYTHON_URL% "%INSTALLER%" >nul 2>&1
if %errorlevel% neq 0 (
    :: Fallback: curl
    curl -L -o "%INSTALLER%" %PYTHON_URL% 2>nul
    if !errorlevel! neq 0 (
        echo %C_E%[ERRO] Nao foi possivel baixar o Python%C_N%
        echo %C_W%[WARN] Baixe manualmente de: https://www.python.org/downloads/%C_N%
        pause
        exit /b 1
    )
)

echo %C_O%[OK] Download concluido!%C_N%
echo %C_I%[INFO] Instalando Python (pode levar alguns minutos)...%C_N%
"%INSTALLER%" /quiet InstallAllUsers=0 PrependPath=1 Include_test=0 2>nul
if %errorlevel% equ 0 (
    echo %C_O%[OK] Python instalado com sucesso!%C_N%
    goto :refresh_path
) else (
    echo %C_W%[WARN] Instalacao com falha (tentando modo admin)...%C_N%
    "%INSTALLER%" /quiet InstallAllUsers=1 PrependPath=1 Include_test=0 2>nul
)

:refresh_path
:: Atualizar PATH na sessao atual
for /f "tokens=*" %%a in ('where python 2^>nul') do set "PYTHON_PATH=%%~dpa"
if defined PYTHON_PATH (
    set "PATH=%PYTHON_PATH%;%PYTHON_PATH%Scripts;%PATH%"
    echo %C_O%[OK] PATH atualizado!%C_N%
    goto :check_python
)

:: Procurar Python em locais comuns
for %%d in (
    "%LOCALAPPDATA%\Programs\Python\Python312"
    "%LOCALAPPDATA%\Programs\Python\Python313"
    "%ProgramFiles%\Python312"
    "%ProgramFiles%\Python313"
    "%USERPROFILE%\scoop\apps\python\current"
) do (
    if exist "%%~d\python.exe" (
        set "PATH=%%~d;%%~d\Scripts;%PATH%"
        echo %C_O%[OK] Python encontrado em: %%~d%C_N%
        goto :check_python
    )
)

echo %C_E%[ERRO] Python nao encontrado apos instalacao.%C_N%
echo %C_W%[WARN] Tente reiniciar o terminal e executar novamente.%C_N%
pause
exit /b 1

:: =============================================
::  CONFIGURAR PATH PARA PIP
:: =============================================
:install_pkgs
:: Garantir que Scripts do pip esteja no PATH
for /f "tokens=*" %%a in ('where python 2^>nul') do set "PY_DIR=%%~dpa"
if defined PY_DIR (
    if exist "%PY_DIR%Scripts\pip.exe" (
        set "PATH=%PY_DIR%Scripts;%PATH%"
        echo %C_O%[OK] Pip no PATH%C_N%
    )
)

:: =============================================
::  ATUALIZAR PIP
:: =============================================
echo.
echo ===== Atualizando pip =====
python -m pip install --upgrade pip 2>nul
echo %C_O%[OK] Pip atualizado%C_N%

:: =============================================
::  INSTALAR PACOTES
:: =============================================
set "PKG_BASE=openpyxl python-docx python-pptx pywin32 mcp"
set "PKG_ADV=power-pptx excelize docx-revisions PyMuPDF easyocr msoffcrypto-tool"

echo.
echo ===== Instalando bibliotecas base =====
python -m pip install --upgrade %PKG_BASE%
if %errorlevel% equ 0 (
    echo %C_O%[OK] Bibliotecas base instaladas%C_N%
) else (
    echo %C_W%[WARN] Tentando metodo alternativo...%C_N%
    pip install --upgrade %PKG_BASE%
)

echo.
echo ===== Instalando bibliotecas avancadas =====
python -m pip install --upgrade %PKG_ADV%
if %errorlevel% equ 0 (
    echo %C_O%[OK] Bibliotecas avancadas instaladas%C_N%
    goto :fim
)

:: Fallback 2: pip direto
pip install --upgrade %PKG_BASE% %PKG_ADV% 2>nul
if %errorlevel% equ 0 goto :fim

:: Fallback 3: pip --user
python -m pip install --upgrade --user %PKG_BASE% %PKG_ADV% 2>nul
if %errorlevel% equ 0 goto :fim

:: Fallback 4: pip --no-cache
python -m pip install --upgrade --no-cache-dir %PKG_BASE% %PKG_ADV% 2>nul
if %errorlevel% equ 0 goto :fim

echo %C_E%[ERRO] Todos os metodos falharam.%C_N%
echo %C_W%[WARN] Instale manualmente:%C_N%
echo   python -m pip install %PKG_BASE% %PKG_ADV%
pause
exit /b 1

:: =============================================
::  FIM
:: =============================================
:fim
echo.
echo ========================================
echo   INSTALACAO CONCLUIDA COM SUCESSO!
echo ========================================
echo.
echo %C_I%[INFO] Python: %C_N%
python --version
echo %C_I%[INFO] Pip:    %C_N%
python -m pip --version
echo.
echo %C_I%[INFO] Para ativar, adicione ao .opencode/opencode.jsonc:%C_N%
echo.
echo   {
echo     "mcp": {
echo       "office-mcp": {
echo         "type": "local",
echo         "command": ["python", "scripts/office_mcp.py"],
echo         "enabled": true
echo       }
echo     }
echo   }
echo.
if "%~1"=="" pause
exit /b 0

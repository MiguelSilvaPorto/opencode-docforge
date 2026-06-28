@echo off
setlocal enabledelayedexpansion

set "VERSION=2.0"
title Office MCP - Instalador de Dependencias v%VERSION%

:: =============================================
::  CORES (ANSI)
:: =============================================
for /f "delims=" %%a in ('echo prompt $E ^| cmd') do set "ESC=%%a"
set "C_INFO=%ESC%[96m"
set "C_OK=%ESC%[92m"
set "C_WARN=%ESC%[93m"
set "C_ERRO=%ESC%[91m"
set "C_RESET=%ESC%[0m"

:: =============================================
::  DETECTAR AMBIENTE
:: =============================================
where python >nul 2>&1
if %errorlevel% neq 0 (
    echo %C_ERRO%[ERRO] Python nao encontrado no PATH.%C_RESET%
    echo %C_INFO%[INFO] Instale Python via:%C_RESET%
    echo   winget install Python.Python.3.12
    echo   scoop install python
    echo   https://python.org/downloads/
    pause
    exit /b 1
)

:: Mostrar versoes
for /f "tokens=*" %%a in ('python --version 2^>^&1') do set "PY_VER=%%a"
echo %C_OK%[OK]   %PY_VER%%C_RESET%

:: =============================================
::  LISTA DE PACOTES
:: =============================================
set "PKG_BASE=openpyxl python-docx python-pptx pywin32 mcp"
set "PKG_ADV=power-pptx excelize docx-revisions PyMuPDF easyocr msoffcrypto-tool"

:: =============================================
::  TENTAR POWERSHELL PRIMEIRO (mais robusto)
:: =============================================
echo.
echo %C_INFO%[INFO] Verificando PowerShell disponivel...%C_RESET%
where powershell >nul 2>&1
if %errorlevel% equ 0 (
    echo %C_INFO%[INFO] Usando instalador PowerShell (multi-metodo)...%C_RESET%
    echo.
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dpn0.ps1" -NoPause
    if !errorlevel! equ 0 (
        exit /b 0
    ) else (
        echo.
        echo %C_WARN%[WARN] PowerShell falhou. Usando metodo fallback via pip...%C_RESET%
        echo.
    )
) else (
    echo %C_WARN%[WARN] PowerShell nao disponivel. Usando metodo classico via pip...%C_RESET%
)

:: =============================================
::  METODO FALLBACK 1: python -m pip
:: =============================================
echo.
echo ========================================
echo   METODO 1: python -m pip
echo ========================================

echo.
echo [1/3] Atualizando pip...
python -m pip install --upgrade pip
if %errorlevel% neq 0 (
    echo %C_ERRO%[ERRO] Falha ao atualizar pip via python -m pip%C_RESET%
    goto :method2
)

echo.
echo [2/3] Instalando bibliotecas base...
python -m pip install --upgrade %PKG_BASE%
if %errorlevel% equ 0 (
    echo %C_OK%[OK] Bibliotecas base instaladas%C_RESET%
) else (
    echo %C_WARN%[WARN] Falha em algumas bibliotecas base%C_RESET%
)

echo.
echo [3/3] Instalando bibliotecas avancadas...
python -m pip install --upgrade %PKG_ADV%
if %errorlevel% equ 0 (
    echo %C_OK%[OK] Bibliotecas avancadas instaladas%C_RESET%
    goto :fim_sucesso
) else (
    echo %C_WARN%[WARN] Falha em algumas bibliotecas avancadas. Tentando metodo 2...%C_RESET%
)

:: =============================================
::  METODO FALLBACK 2: pip direto
:: =============================================
:method2
echo.
echo ========================================
echo   METODO 2: pip direto
echo ========================================

where pip >nul 2>&1
if %errorlevel% equ 0 (
    echo [1/1] Instalando todos os pacotes via pip...
    pip install --upgrade %PKG_BASE% %PKG_ADV%
    if !errorlevel! equ 0 (
        goto :fim_sucesso
    ) else (
        echo %C_WARN%[WARN] pip direto falhou. Tentando metodo 3...%C_RESET%
    )
) else (
    echo %C_WARN%[WARN] pip nao encontrado no PATH%C_RESET%
)

:: =============================================
::  METODO FALLBACK 3: pip --user
:: =============================================
:method3
echo.
echo ========================================
echo   METODO 3: pip --user (escopo usuario)
echo ========================================

python -m pip install --upgrade --user %PKG_BASE% %PKG_ADV%
if %errorlevel% equ 0 (
    goto :fim_sucesso
) else (
    echo %C_WARN%[WARN] pip --user falhou. Tentando metodo 4...%C_RESET%
)

:: =============================================
::  METODO FALLBACK 4: pip sem cache
:: =============================================
:method4
echo.
echo ========================================
echo   METODO 4: pip --no-cache-dir
echo ========================================

python -m pip install --upgrade --no-cache-dir %PKG_BASE% %PKG_ADV%
if %errorlevel% equ 0 (
    goto :fim_sucesso
) else (
    echo %C_WARN%[WARN] pip --no-cache falhou. Tentando metodo 5...%C_RESET%
)

:: =============================================
::  METODO FALLBACK 5: conda
:: =============================================
:method5
echo.
echo ========================================
echo   METODO 5: conda forge
echo ========================================

where conda >nul 2>&1
if %errorlevel% equ 0 (
    for %%p in (%PKG_BASE% %PKG_ADV%) do (
        echo Instalando %%p via conda...
        conda install -y -c conda-forge %%p 2>nul
    )
    goto :fim
) else (
    echo %C_WARN%[WARN] conda nao encontrado. Tentando metodo 6...%C_RESET%
)

:: =============================================
::  METODO FALLBACK 6: uv pip
:: =============================================
:method6
echo.
echo ========================================
echo   METODO 6: uv pip
echo ========================================

where uv >nul 2>&1
if %errorlevel% equ 0 (
    uv pip install --upgrade %PKG_BASE% %PKG_ADV%
    if !errorlevel! equ 0 (
        goto :fim_sucesso
    )
) else (
    echo %C_WARN%[WARN] uv nao encontrado.%C_RESET%
)

:: =============================================
::  TODOS OS METODOS FALHARAM
:: =============================================
:method7
echo.
echo ========================================
echo   INSTALACAO MANUAL NECESSARIA
echo ========================================
echo %C_ERRO%[ERRO] Todos os metodos automaticos falharam.%C_RESET%
echo.
echo %C_INFO%[INFO] Instale manualmente com:%C_RESET%
echo.
echo   python -m pip install ^
echo     openpyxl python-docx python-pptx pywin32 mcp ^
echo     power-pptx excelize docx-revisions PyMuPDF ^
echo     easyocr msoffcrypto-tool
echo.
goto :fim

:: =============================================
::  SUCESSO
:: =============================================
:fim_sucesso
echo.
echo ========================================
echo   INSTALACAO CONCLUIDA COM SUCESSO!
echo ========================================
goto :fim

:: =============================================
::  FIM
:: =============================================
:fim
echo.
echo %C_INFO%[INFO] Office MCP pronto para uso!%C_RESET%
echo.
echo Para ativar, adicione ao .opencode/opencode.jsonc:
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

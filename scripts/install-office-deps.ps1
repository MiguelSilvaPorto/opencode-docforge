param(
    [switch]$Global
)

$ErrorActionPreference = "Continue"
$host.UI.RawUI.WindowTitle = "Office MCP - Instalador de Dependencias"

# =============================================
# CONFIGURACAO
# =============================================
$PACKAGES_BASE = @(
    "openpyxl",
    "python-docx",
    "python-pptx",
    "pywin32",
    "mcp"
)

$PACKAGES_AVANCADOS = @(
    "power-pptx",
    "excelize",
    "docx-revisions",
    "PyMuPDF",
    "easyocr",
    "msoffcrypto-tool"
)

$ALL_PACKAGES = $PACKAGES_BASE + $PACKAGES_AVANCADOS

# =============================================
# METODOS DE INSTALACAO (em ordem de prioridade)
# =============================================
$METHODS = @(
    @{ Name = "python -m pip";       Command = "python -m pip install --upgrade {0}" },
    @{ Name = "pip direto";          Command = "pip install --upgrade {0}" },
    @{ Name = "pip --user";          Command = "pip install --upgrade --user {0}" },
    @{ Name = "pip --no-cache";      Command = "pip install --upgrade --no-cache-dir {0}" },
    @{ Name = "uv pip";              Command = "uv pip install --upgrade {0}" },
    @{ Name = "conda forge";         Command = "conda install -y -c conda-forge {0}" },
    @{ Name = "pipx";                Command = "pipx install {0}" }
)

# =============================================
# CORES
# =============================================
$C_RED = "$([char]0x1b)[91m"
$C_GREEN = "$([char]0x1b)[92m"
$C_YELLOW = "$([char]0x1b)[93m"
$C_CYAN = "$([char]0x1b)[96m"
$C_RESET = "$([char]0x1b)[0m"

function Write-Info  { Write-Host "[INFO] $args" -ForegroundColor Cyan }
function Write-Ok    { Write-Host "[OK]   $args" -ForegroundColor Green }
function Write-Warn  { Write-Host "[WARN] $args" -ForegroundColor Yellow }
function Write-Erro  { Write-Host "[ERRO] $args" -ForegroundColor Red }
function Write-Header { Write-Host "`n$('=' * 50)" -ForegroundColor Magenta; Write-Host "  $args" -ForegroundColor Magenta; Write-Host "$('=' * 50)" -ForegroundColor Magenta }

# =============================================
# DETECCAO DE AMBIENTE
# =============================================
function Test-Command($cmd) {
    try { $null = Get-Command $cmd -ErrorAction Stop; return $true } catch { return $false }
}

function Test-PythonPackage($pkg) {
    $name = $pkg -replace '[-_]', '[-_]'
    try {
        $r = python -c "import pkg_resources; pkg_resources.get_distribution('$pkg')" 2>&1
        if ($LASTEXITCODE -eq 0) { return $true }
    } catch {}
    try {
        $r = python -c "import $name" 2>&1
        if ($LASTEXITCODE -eq 0) { return $true }
    } catch {}
    return $false
}

function Install-PackageWithFallback($pkg) {
    Write-Host "  Instalando $($C_CYAN)$pkg$($C_RESET)..."

    foreach ($method in $METHODS) {
        $name = $method.Name
        $cmdTemplate = $method.Command
        $cmd = $cmdTemplate -f $pkg

        Write-Host "    -> tentando: $name" -NoNewline

        if ($name -eq "pipx") {
            # pipx install é diferente (instala em ambiente isolado)
            $result = cmd /c "$cmd 2>&1" 2>&1
            $exitCode = $LASTEXITCODE
        } else {
            $result = Invoke-Expression "$cmd 2>&1" 2>&1
            $exitCode = $LASTEXITCODE
        }

        if ($exitCode -eq 0) {
            Write-Host " $($C_GREEN)OK$($C_RESET)"
            return $true
        } else {
            Write-Host " $($C_RED)FALHOU$($C_RESET)"
        }
    }

    # Ultimo recurso: git clone + pip install
    Write-Host "    -> ultimo recurso: git clone + pip install" -NoNewline
    $tempDir = "$env:TEMP\office_mcp_$pkg"
    try {
        Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
        $repoUrl = "https://github.com/$pkg/$pkg"  # palpite
        git clone --depth 1 $repoUrl $tempDir 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) {
            Push-Location $tempDir
            python -m pip install . 2>&1 | Out-Null
            Pop-Location
            if ($LASTEXITCODE -eq 0) {
                Write-Host " $($C_GREEN)OK$($C_RESET)"
                Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
                return $true
            }
        }
        Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
    } catch {}
    Write-Host " $($C_RED)FALHOU$($C_RESET)"

    return $false
}

# =============================================
# MAIN
# =============================================
Clear-Host
Write-Header "OFFICE MCP - Instalador de Dependencias"
Write-Info "Iniciando instalacao em: $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')"
Write-Info "Python: $(python --version 2>&1)"
Write-Info "Pip:    $(python -m pip --version 2>&1)"
Write-Info ""

# ---- 1. Verificar Python ----
if (-not (Test-Command "python")) {
    Write-Erro "Python nao encontrado no PATH."
    Write-Info "Tente instalar via:"
    Write-Info "  winget install Python.Python.3.12"
    Write-Info "  scoop install python"
    Write-Info "  ou baixe em: https://python.org/downloads/"
    pause
    exit 1
}
Write-Ok "Python encontrado: $(python --version 2>&1)"

# ---- 2. Atualizar pip ----
Write-Header "Atualizando pip"
python -m pip install --upgrade pip 2>&1 | Out-Null
if ($LASTEXITCODE -eq 0) {
    Write-Ok "pip atualizado com sucesso"
} else {
    Write-Warn "Nao foi possivel atualizar pip (continuando mesmo assim)"
}

# ---- 3. Detectar metodos disponiveis ----
Write-Header "Metodos de instalacao disponiveis"
foreach ($m in $METHODS) {
    $cmdName = ($m.Command -split ' ')[0]
    $disp = if ($cmdName -eq "conda") { "conda" } elseif ($cmdName -eq "uv") { "uv" } elseif ($cmdName -eq "pipx") { "pipx" } else { "pip" }
    if (Test-Command $disp) { Write-Ok "$($m.Name)" } else { Write-Warn "$($m.Name) (INDISPONIVEL)" }
}

# ---- 4. Verificar pacotes ja instalados ----
Write-Header "Verificando pacotes ja instalados"
$toInstall = @()
foreach ($pkg in $ALL_PACKAGES) {
    if (Test-PythonPackage $pkg) {
        Write-Ok "$pkg ja instalado"
    } else {
        Write-Warn "$pkg necessario"
        $toInstall += $pkg
    }
}

# ---- 5. Instalar pacotes faltantes ----
if ($toInstall.Count -eq 0) {
    Write-Header "Todas as dependencias ja estao instaladas!"
} else {
    Write-Header "Instalando $($toInstall.Count) pacotes pendentes"
    $success = 0
    $failed = @()

    foreach ($pkg in $toInstall) {
        if (Install-PackageWithFallback $pkg) {
            $success++
            Write-Ok "$pkg instalado com sucesso"
        } else {
            $failed += $pkg
            Write-Erro "$pkg FALHOU apos tentar todos os metodos"
        }
    }

    # ---- 6. Relatorio final ----
    Write-Header "RELATORIO FINAL"
    Write-Info "Total de pacotes: $($ALL_PACKAGES.Count)"
    Write-Info "Ja instalados:     $($ALL_PACKAGES.Count - $toInstall.Count)"
    if ($success -gt 0) { Write-Ok "Instalados agora:   $success" }
    if ($failed.Count -gt 0) {
        Write-Erro "Falharam:           $($failed.Count)"
        Write-Erro "Pacotes com falha: $($failed -join ', ')"
        Write-Warn "Tente instalar manualmente com:"
        foreach ($f in $failed) {
            Write-Warn "  python -m pip install $f"
        }
    }

    if ($failed.Count -eq 0) {
        Write-Header "INSTALACAO CONCLUIDA COM SUCESSO!"
    } else {
        Write-Header "INSTALACAO PARCIAL - $($failed.Count) pacote(s) falharam"
    }
}

Write-Info ""
Write-Info "Para usar o Office MCP, adicione ao seu opencode.jsonc:"
Write-Info '{'
Write-Info '  "mcp": {'
Write-Info '    "office-mcp": {'
Write-Info '      "type": "local",'
Write-Info '      "command": ["python", "scripts/office_mcp.py"],'
Write-Info '      "enabled": true'
Write-Info '    }'
Write-Info '  }'
Write-Info '}'
Write-Info ""

if (-not $args.Contains("-NoPause")) { pause }

param(
    [switch]$Global
)

$ErrorActionPreference = "Continue"
$host.UI.RawUI.WindowTitle = "Office MCP - Instalador de Dependencias"

# =============================================
# CONFIGURACAO
# =============================================
$PYTHON_VERSION = "3.12"
$PACKAGES_BASE = @("openpyxl", "python-docx", "python-pptx", "pywin32", "mcp")
$PACKAGES_AVANCADOS = @("power-pptx", "excelize", "docx-revisions", "PyMuPDF", "easyocr", "msoffcrypto-tool")
$ALL_PACKAGES = $PACKAGES_BASE + $PACKAGES_AVANCADOS

$PYTHON_INSTALL_METHODS = @(
    @{ Name = "winget";          Desc = "Windows Package Manager" },
    @{ Name = "scoop";           Desc = "Scoop package manager" },
    @{ Name = "choco";           Desc = "Chocolatey package manager" },
    @{ Name = "installer";       Desc = "Download oficial python.org" }
)

$PIP_METHODS = @(
    @{ Name = "python -m pip";   Cmd = "python -m pip install --upgrade {0}" },
    @{ Name = "pip direto";      Cmd = "pip install --upgrade {0}" },
    @{ Name = "pip --user";      Cmd = "pip install --upgrade --user {0}" },
    @{ Name = "pip --no-cache";  Cmd = "pip install --upgrade --no-cache-dir {0}" },
    @{ Name = "uv pip";          Cmd = "uv pip install --upgrade {0}" },
    @{ Name = "conda forge";     Cmd = "conda install -y -c conda-forge {0}" },
    @{ Name = "pipx";            Cmd = "pipx install {0}" }
)

# =============================================
# CORES
# =============================================
$C_R = "$([char]0x1b)[91m"; $C_G = "$([char]0x1b)[92m"
$C_Y = "$([char]0x1b)[93m"; $C_C = "$([char]0x1b)[96m"
$C_M = "$([char]0x1b)[95m"; $C_N = "$([char]0x1b)[0m"

function Write-I  { Write-Host "[INFO] $args" -ForegroundColor Cyan }
function Write-O  { Write-Host "[OK]   $args" -ForegroundColor Green }
function Write-W  { Write-Host "[WARN] $args" -ForegroundColor Yellow }
function Write-E  { Write-Host "[ERRO] $args" -ForegroundColor Red }
function Write-H  { Write-Host "`n$('=' * 50)" -ForegroundColor Magenta; Write-Host "  $args" -ForegroundColor Magenta; Write-Host "$('=' * 50)" -ForegroundColor Magenta }

function Test-Cmd($cmd) {
    try { $null = Get-Command $cmd -ErrorAction Stop; return $true } catch { return $false }
}

function Is-Admin {
    $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object System.Security.Principal.WindowsPrincipal($id)
    return $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

# =============================================
# INSTALACAO DO PYTHON (4 metodos)
# =============================================
function Install-Python {
    Write-H "PYTHON NAO ENCONTRADO"
    Write-I "Tentando instalar Python $PYTHON_VERSION automaticamente..."
    Write-I ""

    # --- METODO 1: winget ---
    if (Test-Cmd "winget") {
        Write-I "[1/4] Tentando winget install Python..."
        $result = winget install "Python.Python.$PYTHON_VERSION" --accept-source-agreements --accept-package-agreements 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-O "Python instalado via winget!"
            Refresh-Path
            if (Test-Cmd "python") { return $true }
            # winget as vezes nao atualiza PATH imediatamente
            $wingetPaths = @(
                "$env:LOCALAPPDATA\Microsoft\WindowsApps\python$($PYTHON_VERSION -replace '\.')*.exe",
                "$env:ProgramFiles\Python$($PYTHON_VERSION -replace '\.')\*",
                "$env:LOCALAPPDATA\Programs\Python\Python$($PYTHON_VERSION -replace '\.')\*"
            )
            foreach ($pattern in $wingetPaths) {
                $matches = Get-ChildItem $pattern -ErrorAction SilentlyContinue
                if ($matches) {
                    $dir = $matches[0].Directory.FullName
                    Add-ToPath $dir
                    Add-ToPath "$dir\Scripts"
                    Refresh-Path
                    if (Test-Cmd "python") { return $true }
                }
            }
        } else {
            Write-W "winget falhou (codigo $LASTEXITCODE)"
        }
    } else {
        Write-W "winget indisponivel (requer Windows 10 1809+)"
    }

    # --- METODO 2: scoop ---
    if (Test-Cmd "scoop") {
        Write-I "[2/4] Tentando scoop install python..."
        $result = scoop install python 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-O "Python instalado via scoop!"
            Refresh-Path
            if (Test-Cmd "python") { return $true }
        } else {
            Write-W "scoop falhou"
        }
    } else {
        Write-W "scoop indisponivel (instale com: 'iwr -useb get.scoop.sh | iex')"
    }

    # --- METODO 3: chocolatey ---
    if (Test-Cmd "choco") {
        Write-I "[3/4] Tentando choco install python..."
        $result = choco install python -y --no-progress 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-O "Python instalado via chocolatey!"
            Refresh-Path
            if (Test-Cmd "python") { return $true }
            $chocoPath = "$env:ProgramData\chocolatey\lib\python\tools"
            if (Test-Path $chocoPath) {
                Add-ToPath $chocoPath
                Add-ToPath "$chocoPath\Scripts"
                Refresh-Path
                if (Test-Cmd "python") { return $true }
            }
        } else {
            Write-W "choco falhou"
        }
    } else {
        Write-W "chocolatey indisponivel (instale com: 'Set-ExecutionPolicy Bypass -Scope Process; [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072; iex ((New-Object System.Net.WebClient).DownloadString('https://community.chocolatey.org/install.ps1'))')"
    }

    # --- METODO 4: Download direto do python.org ---
    Write-I "[4/4] Baixando instalador oficial do python.org..."
    $arch = if ([Environment]::Is64BitOperatingSystem) { "64" } else { "32" }
    $url = "https://www.python.org/ftp/python/$PYTHON_VERSION.9/python-$PYTHON_VERSION.9-amd$arch.exe"
    $installer = "$env:TEMP\python-$PYTHON_VERSION-installer.exe"

    try {
        Write-I "  Download: $url"
        $wc = New-Object System.Net.WebClient
        $wc.DownloadFile($url, $installer)
        Write-O "  Download concluido!"

        Write-I "  Executando instalador silencioso..."
        $targetDir = "$env:LOCALAPPDATA\Programs\Python\Python$($PYTHON_VERSION -replace '\.')"
        $args = "/quiet InstallAllUsers=0 TargetDir=`"$targetDir`" PrependPath=1 Include_test=0"
        $proc = Start-Process -FilePath $installer -ArgumentList $args -Wait -PassThru

        if ($proc.ExitCode -eq 0) {
            Write-O "Python instalado via instalador oficial!"
            Add-ToPath $targetDir
            Add-ToPath "$targetDir\Scripts"
            Refresh-Path
            if (Test-Cmd "python") { return $true }
        } else {
            Write-W "Instalador falhou (codigo $($proc.ExitCode))"
            Write-W "Tentando modo: InstallAllUsers=1..."
            $args = "/quiet InstallAllUsers=1 TargetDir=`"$targetDir`" PrependPath=1 Include_test=0"
            $proc = Start-Process -FilePath $installer -ArgumentList $args -Wait -PassThru
            if ($proc.ExitCode -eq 0 -or $proc.ExitCode -eq 3010) {
                Write-O "Python instalado via instalador oficial (modo admin)!"
                Add-ToPath $targetDir
                Add-ToPath "$targetDir\Scripts"
                Refresh-Path
                if (Test-Cmd "python") { return $true }
            }
        }
    } catch {
        Write-E "Falha no download/instalacao: $_"
    }

    return $false
}

# =============================================
# CONFIGURACAO DE PATH
# =============================================
function Add-ToPath($dir) {
    if (-not (Test-Path $dir)) { return }
    $currentPath = [Environment]::GetEnvironmentVariable("Path", "User")
    if ($currentPath -split ";" -notcontains $dir) {
        $newPath = "$currentPath;$dir"
        [Environment]::SetEnvironmentVariable("Path", $newPath, "User")
        Write-O "  PATH adicionado: $dir"
    }
}

function Refresh-Path {
    $env:Path = [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" +
                [Environment]::GetEnvironmentVariable("Path", "User")
}

function Ensure-PythonInPath {
    if (Test-Cmd "python") { return $true }

    Write-I "Procurando Python em locais comuns..."

    $possiblePaths = @(
        "$env:LOCALAPPDATA\Programs\Python\Python*",
        "$env:LOCALAPPDATA\Microsoft\WindowsApps\python*",
        "$env:ProgramFiles\Python*",
        "$env:ProgramData\chocolatey\lib\python\tools",
        "$env:USERPROFILE\scoop\apps\python\current"
    )

    foreach ($pattern in $possiblePaths) {
        $dirs = Get-ChildItem $pattern -Directory -ErrorAction SilentlyContinue
        foreach ($dir in $dirs) {
            $pythonExe = Join-Path $dir.FullName "python.exe"
            if (Test-Path $pythonExe) {
                Add-ToPath $dir.FullName
                Add-ToPath "$($dir.FullName)\Scripts"
                Write-O "Python encontrado em: $($dir.FullName)"
                Refresh-Path
                if (Test-Cmd "python") { return $true }
            }
        }
    }

    return $false
}

# =============================================
# VERIFICACAO DE PACOTE PYTHON
# =============================================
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

# =============================================
# INSTALACAO DE PACOTE COM FALLBACK
# =============================================
function Install-PackageWithFallback($pkg) {
    Write-Host "  Instalando $($C_C)$pkg$($C_N)..."

    foreach ($method in $PIP_METHODS) {
        $name = $method.Name
        $cmd = $method.Cmd -f $pkg

        Write-Host "    -> tentando: $name" -NoNewline

        if ($name -eq "pipx") {
            $result = cmd /c "$cmd 2>&1" 2>&1
            $exitCode = $LASTEXITCODE
        } else {
            $result = Invoke-Expression "$cmd 2>&1" 2>&1
            $exitCode = $LASTEXITCODE
        }

        if ($exitCode -eq 0) {
            Write-Host " $($C_G)OK$($C_N)"
            return $true
        } else {
            Write-Host " $($C_R)FALHOU$($C_N)"
        }
    }

    # Ultimo recurso: git clone + pip install
    Write-Host "    -> ultimo recurso: git clone + pip install" -NoNewline
    $tempDir = "$env:TEMP\office_mcp_$pkg"
    try {
        Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
        $repoUrl = "https://github.com/$pkg/$pkg"
        git clone --depth 1 $repoUrl $tempDir 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) {
            Push-Location $tempDir
            python -m pip install . 2>&1 | Out-Null
            Pop-Location
            if ($LASTEXITCODE -eq 0) {
                Write-Host " $($C_G)OK$($C_N)"
                Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
                return $true
            }
        }
        Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
    } catch {}
    Write-Host " $($C_R)FALHOU$($C_N)"

    return $false
}

# =============================================
# MAIN
# =============================================
Clear-Host
Write-H "OFFICE MCP - Instalador de Dependencias"
Write-I "Iniciando: $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')"
Write-I "Administrador: $(Is-Admin)"
Write-I ""

# ---- 1. Verificar / Instalar Python ----
$pythonOk = Test-Cmd "python"
if (-not $pythonOk) {
    # Tenta achar em locais comuns primeiro
    $pythonOk = Ensure-PythonInPath
}

if (-not $pythonOk) {
    $installed = Install-Python
    if (-not $installed) {
        Write-E "NAO foi possivel instalar Python automaticamente."
        Write-E "Instale manualmente e execute este script novamente."
        Write-I "  https://www.python.org/downloads/"
        Write-I ""
        Write-I "Ou via linha de comando:"
        Write-I "  winget install Python.Python.$PYTHON_VERSION"
        Write-I "  scoop install python"
        Write-I "  choco install python"
        pause
        exit 1
    }
}

Write-O "Python: $(python --version 2>&1)"
$pipVer = python -m pip --version 2>&1
Write-O "Pip:    $pipVer"

# ---- 2. Configurar PATH para Scripts (pip) se necessario ----
$pythonDir = (Get-Command python).Source | Split-Path -Parent
$scriptsDir = Join-Path $pythonDir "Scripts"
if (Test-Path $scriptsDir) {
    Add-ToPath $scriptsDir
    Refresh-Path
}

# ---- 3. Atualizar pip ----
Write-H "Atualizando pip"
python -m pip install --upgrade pip 2>&1 | Out-Null
if ($LASTEXITCODE -eq 0) {
    Write-O "pip atualizado"
} else {
    Write-W "Nao foi possivel atualizar pip (continuando)"
}

# ---- 4. Detectar metodos de instalacao disponiveis ----
Write-H "Metodos de instalacao disponiveis"
foreach ($m in $PIP_METHODS) {
    $cmdName = ($m.Cmd -split ' ')[0]
    switch ($cmdName) {
        "conda" { if (Test-Cmd "conda") { Write-O "$($m.Name)" } else { Write-W "$($m.Name) (INDISPONIVEL)" } }
        "uv"    { if (Test-Cmd "uv")    { Write-O "$($m.Name)" } else { Write-W "$($m.Name) (INDISPONIVEL)" } }
        "pipx"  { if (Test-Cmd "pipx")  { Write-O "$($m.Name)" } else { Write-W "$($m.Name) (INDISPONIVEL)" } }
        "pip"   { Write-O "$($m.Name)" }
        default { Write-O "$($m.Name)" }
    }
}

# ---- 5. Verificar pacotes ja instalados ----
Write-H "Verificando pacotes"
$toInstall = @()
foreach ($pkg in $ALL_PACKAGES) {
    if (Test-PythonPackage $pkg) {
        Write-O "$pkg ja instalado"
    } else {
        Write-W "$pkg pendente"
        $toInstall += $pkg
    }
}

# ---- 6. Instalar pacotes faltantes ----
if ($toInstall.Count -eq 0) {
    Write-H "Todas as dependencias ja estao instaladas!"
} else {
    Write-H "Instalando $($toInstall.Count) pacote(s) pendente(s)"
    $success = 0; $failed = @()

    foreach ($pkg in $toInstall) {
        if (Install-PackageWithFallback $pkg) {
            $success++
            Write-O "$pkg instalado"
        } else {
            $failed += $pkg
            Write-E "$pkg FALHOU apos todos os metodos"
        }
    }

    Write-H "RELATORIO FINAL"
    Write-I "Total:      $($ALL_PACKAGES.Count)"
    Write-I "Pre-instalados: $($ALL_PACKAGES.Count - $toInstall.Count)"
    if ($success -gt 0) { Write-O "Instalados agora: $success" }
    if ($failed.Count -gt 0) {
        Write-E "Falharam: $($failed.Count)"
        Write-W "Instale manualmente:"
        foreach ($f in $failed) { Write-W "  python -m pip install $f" }
    }

    if ($failed.Count -eq 0) {
        Write-H "INSTALACAO CONCLUIDA COM SUCESSO!"
    } else {
        Write-H "INSTALACAO PARCIAL - $($failed.Count) falha(s)"
    }
}

Write-I ""
Write-I "Python:  $(python --version 2>&1)"
Write-I "Pip:     $(python -m pip --version 2>&1)"
if (Test-Cmd "conda") { Write-I "Conda:   disponivel" }
if (Test-Cmd "uv")    { Write-I "UV:      disponivel" }
if (Test-Cmd "pipx")  { Write-I "Pipx:    disponivel" }
Write-I ""
Write-I "Office MCP pronto! Configure no .opencode/opencode.jsonc:"
Write-I '  "mcp": { "office-mcp": { "type": "local", "command": ["python", "scripts/office_mcp.py"], "enabled": true } }'
Write-I ""

if (-not $args.Contains("-NoPause")) { pause }

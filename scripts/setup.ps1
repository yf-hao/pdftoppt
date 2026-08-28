[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

$ProjectRoot = Split-Path -Parent $PSScriptRoot
$EnvironmentName = if ($env:PDFTOPPT_ENV_NAME) { $env:PDFTOPPT_ENV_NAME } else { "pdftoppt" }
$MinicondaRoot = if ($env:MINICONDA_DIR) {
    $env:MINICONDA_DIR
} else {
    Join-Path $env:LOCALAPPDATA "Miniconda3"
}
$TessdataSource = if ($env:PDFTOPPT_TESSDATA_SOURCE) {
    $env:PDFTOPPT_TESSDATA_SOURCE
} else {
    Join-Path $ProjectRoot "artifacts\tessdata\chi_sim.traineddata"
}
$TessdataChecksumFile = Join-Path $ProjectRoot "locks\tessdata.sha256"
$CondaLockVersion = if ($env:PDFTOPPT_CONDA_LOCK_VERSION) { $env:PDFTOPPT_CONDA_LOCK_VERSION } else { "4.0.2" }

function Write-Log {
    param([string]$Message)
    Write-Host "[pdftoppt] $Message"
}

function Invoke-Conda {
    param([string[]]$Arguments)
    & $script:CondaExecutable @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "Conda command failed with exit code $LASTEXITCODE"
    }
}

function Test-CondaLockVersion {
    $VersionOutput = (& $script:CondaExecutable run --no-capture-output --name base conda-lock --version 2>$null | Out-String).Trim()
    return $LASTEXITCODE -eq 0 -and $VersionOutput -match ("conda-lock, version " + [regex]::Escape($CondaLockVersion))
}

function Invoke-CondaLock {
    param([string[]]$Arguments)
    & $script:CondaExecutable run --no-capture-output --name base conda-lock @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "conda-lock command failed with exit code $LASTEXITCODE"
    }
}

$CondaExecutable = $env:CONDA_EXE
if (-not $CondaExecutable) {
    $CondaCommand = Get-Command conda.exe -ErrorAction SilentlyContinue
    if ($CondaCommand) {
        $CondaExecutable = $CondaCommand.Source
    }
}
if (-not $CondaExecutable) {
    $KnownCondaPaths = @(
        (Join-Path $MinicondaRoot "Scripts\conda.exe"),
        (Join-Path $env:USERPROFILE "miniconda3\Scripts\conda.exe")
    )
    $CondaExecutable = $KnownCondaPaths |
        Where-Object { Test-Path -LiteralPath $_ } |
        Select-Object -First 1
}

if (-not $CondaExecutable) {
    $InstallerPath = Join-Path $env:TEMP "pdftoppt-miniconda.exe"
    $InstallerUrl = "https://repo.anaconda.com/miniconda/Miniconda3-latest-Windows-x86_64.exe"
    Write-Log "Conda not found; downloading Miniconda."
    Invoke-WebRequest -UseBasicParsing -Uri $InstallerUrl -OutFile $InstallerPath
    $InstallerArguments = @(
        "/InstallationType=JustMe",
        "/RegisterPython=0",
        "/AddToPath=0",
        "/S",
        "/D=$MinicondaRoot"
    )
    $Installer = Start-Process -FilePath $InstallerPath -ArgumentList $InstallerArguments -Wait -PassThru
    Remove-Item -LiteralPath $InstallerPath -Force
    if ($Installer.ExitCode -ne 0) {
        throw "Miniconda installer failed with exit code $($Installer.ExitCode)"
    }
    $CondaExecutable = Join-Path $MinicondaRoot "Scripts\conda.exe"
}

if (-not (Test-Path -LiteralPath $CondaExecutable)) {
    throw "Conda executable not found: $CondaExecutable"
}

$LockFile = Join-Path $ProjectRoot "locks\pdftoppt-win-64.lock.yml"
if (-not (Test-Path -LiteralPath $LockFile)) {
    throw "Missing platform lock file: $LockFile"
}

if (-not (Test-CondaLockVersion)) {
    Write-Log "Installing conda-lock in the base environment"
    Invoke-Conda @("install", "--name", "base", "--channel", "conda-forge", "conda-lock=$CondaLockVersion", "--yes")
}
if (-not (Test-CondaLockVersion)) {
    throw "conda-lock $CondaLockVersion is not available in the base environment"
}

$LockRenderDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ("pdftoppt-lock-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force -Path $LockRenderDirectory | Out-Null
$RenderedEnvironment = Join-Path $LockRenderDirectory "pdftoppt-win-64.lock.yml"
try {
    Invoke-CondaLock @(
        "render", $LockFile,
        "--platform", "win-64",
        "--kind", "env",
        "--filename-template", (Join-Path $LockRenderDirectory "pdftoppt-{platform}.lock")
    )
    if (-not (Test-Path -LiteralPath $RenderedEnvironment)) {
        throw "Failed to render platform lock file: $LockFile"
    }

$EnvironmentList = & $CondaExecutable env list
$EnvironmentPattern = "^\s*" + [regex]::Escape($EnvironmentName) + "\s"
if ($EnvironmentList -match $EnvironmentPattern) {
    Write-Log "Updating Conda environment: $EnvironmentName"
    Invoke-Conda @("env", "update", "--name", $EnvironmentName, "--file", $RenderedEnvironment, "--prune")
} else {
    Write-Log "Creating Conda environment: $EnvironmentName"
    Invoke-Conda @("env", "create", "--name", $EnvironmentName, "--file", $RenderedEnvironment)
}
} finally {
    if (Test-Path -LiteralPath $LockRenderDirectory) {
        Remove-Item -LiteralPath $LockRenderDirectory -Recurse -Force
    }
}

Invoke-Conda @(
    "run", "--no-capture-output", "--name", $EnvironmentName,
    "python", "-m", "pip", "install", "--no-deps", "--editable", $ProjectRoot
)

if (-not (Test-Path -LiteralPath $TessdataSource)) {
    throw "Missing Tesseract model: $TessdataSource"
}
if (-not (Test-Path -LiteralPath $TessdataChecksumFile)) {
    throw "Missing Tesseract checksum file: $TessdataChecksumFile"
}
$ChecksumEntry = Get-Content -LiteralPath $TessdataChecksumFile |
    Where-Object { $_ -match "^\s*[0-9A-Fa-f]{64}\s+artifacts/tessdata/chi_sim\.traineddata\s*$" } |
    Select-Object -First 1
if (-not $ChecksumEntry -or $ChecksumEntry -notmatch "^\s*([0-9A-Fa-f]{64})\s+artifacts/tessdata/chi_sim\.traineddata\s*$") {
    throw "Invalid Tesseract checksum entry in $TessdataChecksumFile"
}
$ExpectedTessdataHash = $Matches[1].ToLowerInvariant()
$ActualTessdataHash = (Get-FileHash -LiteralPath $TessdataSource -Algorithm SHA256).Hash.ToLowerInvariant()
if ($ActualTessdataHash -ne $ExpectedTessdataHash) {
    throw "Tesseract model checksum mismatch for $TessdataSource"
}
$EnvironmentPrefix = (& $CondaExecutable run --no-capture-output --name $EnvironmentName python -c "import sys; print(sys.prefix)").Trim()
$TessdataDirectory = Join-Path $EnvironmentPrefix "share\tessdata"
New-Item -ItemType Directory -Force -Path $TessdataDirectory | Out-Null
Copy-Item -LiteralPath $TessdataSource -Destination (Join-Path $TessdataDirectory "chi_sim.traineddata") -Force

$ActivateDirectory = Join-Path $EnvironmentPrefix "etc\conda\activate.d"
$DeactivateDirectory = Join-Path $EnvironmentPrefix "etc\conda\deactivate.d"
New-Item -ItemType Directory -Force -Path $ActivateDirectory, $DeactivateDirectory | Out-Null
Set-Content -LiteralPath (Join-Path $ActivateDirectory "pdftoppt-tessdata.ps1") -Encoding ASCII -Value '$env:TESSDATA_PREFIX = Join-Path $env:CONDA_PREFIX "share\tessdata"'
Set-Content -LiteralPath (Join-Path $ActivateDirectory "pdftoppt-tessdata.bat") -Encoding ASCII -Value '@set TESSDATA_PREFIX=%CONDA_PREFIX%\share\tessdata'
Set-Content -LiteralPath (Join-Path $DeactivateDirectory "pdftoppt-tessdata.ps1") -Encoding ASCII -Value 'if ($env:TESSDATA_PREFIX -eq (Join-Path $env:CONDA_PREFIX "share\tessdata")) { Remove-Item Env:TESSDATA_PREFIX }'
Set-Content -LiteralPath (Join-Path $DeactivateDirectory "pdftoppt-tessdata.bat") -Encoding ASCII -Value '@if "%TESSDATA_PREFIX%"=="%CONDA_PREFIX%\share\tessdata" set TESSDATA_PREFIX='

Invoke-Conda @("run", "--no-capture-output", "--name", $EnvironmentName, "pdftoppt", "--help")
& $CondaExecutable run --no-capture-output --name $EnvironmentName tesseract --list-langs 2>$null |
    Select-String -SimpleMatch "chi_sim" | Out-Null
if ($LASTEXITCODE -ne 0) {
    throw "Tesseract cannot find chi_sim.traineddata"
}

Write-Log "Setup complete."
Write-Log "Open a new PowerShell and run: conda activate $EnvironmentName"
Write-Log "Then convert a file with: pdftoppt new.pdf"

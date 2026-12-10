# FL Reserve Calculator - setup (started by Install.bat in the tool folder).
#   1. Python 3.12.10 for the current user, only if it is not already there (no admin rights needed).
#   2. The .venv with OCHRE, xlwings and the other packages (Code\Setup\setup_env.py).
#   3. The simulation homes (GitHub Release "homes-v1"), unpacked next to Combo.
#   4. Unblocks the downloaded files so Excel allows the workbook's macros.
# Safe to run again: finished steps are skipped. A log is written to install.log.

$ErrorActionPreference = "Stop"
$ProgressPreference    = "SilentlyContinue"   # much faster downloads in Windows PowerShell

$Root      = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
$PyVersion = "3.12.10"
$PyExe     = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"   # where the Run OCHRE button looks
$PyUrl     = "https://www.python.org/ftp/python/$PyVersion/python-$PyVersion-amd64.exe"
$HomesUrl  = "https://github.com/PortlandStatePowerLab/flex_load_reserve_calculator/releases/download/homes-v1/simulation_homes_v1.zip"
$HomesTest = Join-Path $Root "HPWH\HPWH All Input Files\bldg"

Start-Transcript -Path (Join-Path $Root "install.log") -Force | Out-Null

function Step($text) { Write-Host ""; Write-Host "==> $text" -ForegroundColor Cyan }

function Show-Popup($text, $icon) {
    # Message box at the end of setup, so users do not have to read the console window.
    try {
        Add-Type -AssemblyName PresentationFramework
        [System.Windows.MessageBox]::Show($text, "FL Reserve Calculator - Setup", "OK", $icon) | Out-Null
    } catch { }   # no pop-up possible (e.g. remote session): the console text is enough
}

function Get-PyVersion($exe) {
    if (-not (Test-Path $exe)) { return $null }
    try { return ((& $exe --version) 2>&1).ToString().Trim().Split(" ")[1] } catch { return $null }
}

try {
    Write-Host "FL Reserve Calculator setup in: $Root"

    # 1. Python 3.12.10 --------------------------------------------------------------------------------
    Step "Checking for Python $PyVersion"
    if ((Get-PyVersion $PyExe) -eq $PyVersion) {
        Write-Host "Found $PyExe"
    } else {
        Write-Host "Not found - downloading Python $PyVersion from python.org..."
        $pyInstaller = Join-Path $env:TEMP "python-$PyVersion-amd64.exe"
        Invoke-WebRequest -Uri $PyUrl -OutFile $pyInstaller -UseBasicParsing
        Write-Host "Installing Python $PyVersion for this user (silent, about 1-2 minutes)..."
        $pyArgs = "/quiet InstallAllUsers=0 PrependPath=0 Include_test=0 Include_doc=0 Shortcuts=0 " +
                "AssociateFiles=0 Include_launcher=1 InstallLauncherAllUsers=0"
        $p = Start-Process -FilePath $pyInstaller -ArgumentList $pyArgs -Wait -PassThru
        Remove-Item $pyInstaller -ErrorAction SilentlyContinue
        if ($p.ExitCode -ne 0) { throw "The Python installer stopped with code $($p.ExitCode)." }
        if ((Get-PyVersion $PyExe) -ne $PyVersion) {
            throw "Python $PyVersion was not found at $PyExe after installing."
        }
        Write-Host "Python $PyVersion installed."
    }

    # 2. Virtual environment + OCHRE -------------------------------------------------------------------
    Step "Creating the .venv and installing OCHRE and packages (first time: 5-10 minutes)"
    $code = Join-Path $Root "Code"
    & $PyExe -c "import sys; sys.path.insert(0, r'$code'); from Setup import setup_env; setup_env.prepare_environment()"
    if ($LASTEXITCODE -ne 0) { throw "Setting up the .venv failed (see the messages above)." }

    # 3. Simulation homes ------------------------------------------------------------------------------
    Step "Checking the simulation homes"
    if (Test-Path $HomesTest) {
        Write-Host "Already in place."
    } else {
        $zip = Join-Path $env:TEMP "simulation_homes_v1.zip"
        Write-Host "Downloading the simulation homes (about 360 MB)..."
        Invoke-WebRequest -Uri $HomesUrl -OutFile $zip -UseBasicParsing
        Write-Host "Unpacking (about 5 GB, a few minutes)..."
        tar -xf $zip -C $Root
        if ($LASTEXITCODE -ne 0) { throw "Unpacking the simulation homes failed." }
        Remove-Item $zip -ErrorAction SilentlyContinue
        if (-not (Test-Path $HomesTest)) { throw "The simulation homes were not found after unpacking." }
        Write-Host "Simulation homes ready."
    }

    # 4. Unblock files downloaded from the internet (otherwise Excel blocks the macros) ----------------
    Step "Unblocking the downloaded files"
    Get-ChildItem -LiteralPath $Root -Recurse -File -Include *.xlsm, *.py, *.bat, *.ps1, *.xml |
        Where-Object { $_.FullName -notmatch '\\\.venv\\' } | Unblock-File

    Write-Host ""
    Write-Host "Setup complete." -ForegroundColor Green
    Write-Host "Open 'FL Reserve Calculator.xlsm', click 'Enable Content' if Excel asks, and start with 'Type of Flex Load'."
    Show-Popup ("Setup completed successfully.`n`n" +
                "Open 'FL Reserve Calculator.xlsm' in this folder and click 'Enable Content' if Excel asks.") "Information"
}
catch {
    Write-Host ""
    Write-Host "Setup stopped: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Nothing is lost - fix the problem and run Install.bat again. Details are in install.log."
    Write-Host "No internet, or Python blocked by your IT? Install Python $PyVersion from $PyUrl and run Install.bat again."
    Stop-Transcript | Out-Null
    Show-Popup ("Setup did not finish:`n`n$($_.Exception.Message)`n`n" +
                "Nothing is lost - fix the problem and run Install.bat again.`n" +
                "Details are in install.log in this folder.") "Error"
    exit 1
}
Stop-Transcript | Out-Null

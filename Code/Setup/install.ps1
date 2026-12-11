# FL Reserve Calculator - setup (started by Install.bat in the tool folder).
# Shows a small progress window (no console) while it:
#   1. Checks that Python 3.12.10 is installed (it does NOT install Python; that may need admin approval).
#   2. Creates the .venv with OCHRE, xlwings and the other packages (Code\Setup\setup_env.py).
#   3. Downloads the simulation homes (GitHub Release "homes-v1")
#   4. and unpacks them next to Combo.
# Then unblocks the downloaded files so Excel allows the workbook's macros.
# Safe to run again: finished steps are skipped. Everything is logged to install.log.

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$Root      = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
$Log       = Join-Path $Root "install.log"
$PyVersion = "3.12.10"
$PyPage    = "https://www.python.org/downloads/release/python-31210/"
$HomesUrl  = "https://github.com/PortlandStatePowerLab/flex_load_reserve_calculator/releases/download/homes-v1/simulation_homes_v1.zip"
$Title     = "FL Reserve Calculator - Setup"

"=== FL Reserve Calculator setup, $(Get-Date -Format 'yyyy-MM-dd HH:mm') ===" | Set-Content -Path $Log

# Shared between the window (this thread) and the background worker
$state = [hashtable]::Synchronized(@{ Status = "Starting..."; Percent = 0; Marquee = $true; Result = $null; Message = "" })

# ---------------------------------------------------------------------------------------------------
# Background worker: does the actual setup and reports progress through $state
# ---------------------------------------------------------------------------------------------------
$worker = {
    param($state, $Root, $Log, $PyVersion, $HomesUrl)
    $ErrorActionPreference = "Stop"

    function Log($text)      { Add-Content -Path $Log -Value "$(Get-Date -Format 'HH:mm:ss')  $text" }
    function Report($text, $percent, $marquee) {
        $state.Status = $text; $state.Percent = $percent; $state.Marquee = $marquee; Log $text
    }
    function Get-PyVersion($exe) {
        if (-not $exe -or -not (Test-Path $exe)) { return $null }
        try { return ((& $exe --version) 2>&1).ToString().Trim().Split(" ")[1] } catch { return $null }
    }
    function Run-Hidden($exe, $arguments, $what) {
        # Runs a program in this (hidden) console - no window appears; its output goes into install.log
        $out = Join-Path $env:TEMP "flrc_setup_out.txt"
        $err = Join-Path $env:TEMP "flrc_setup_err.txt"
        $p = Start-Process -FilePath $exe -ArgumentList $arguments -NoNewWindow -Wait -PassThru `
                           -RedirectStandardOutput $out -RedirectStandardError $err
        foreach ($f in $out, $err) { if (Test-Path $f) { Get-Content $f | Add-Content -Path $Log; Remove-Item $f } }
        if ($p.ExitCode -ne 0) { throw "$what failed (exit code $($p.ExitCode))." }
    }

    try {
        # 1. Python 3.12.10 (must already be installed) -------------------------------------------
        Report "Step 1 of 4: Checking for Python $PyVersion..." 0 $true
        $candidates = @((Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"),   # per-user install
                        (Join-Path $env:ProgramFiles "Python312\python.exe"))                    # all-users install
        $py = $candidates | Where-Object { (Get-PyVersion $_) -eq $PyVersion } | Select-Object -First 1
        if (-not $py -and (Get-Command py -ErrorAction SilentlyContinue)) {
            try {
                $viaLauncher = ((& py -3.12 -c "import sys; print(sys.executable)") 2>$null | Select-Object -First 1)
                if ((Get-PyVersion $viaLauncher) -eq $PyVersion) { $py = $viaLauncher.Trim() }
            } catch { }
        }
        if (-not $py) { Log "Python $PyVersion not found."; $state.Result = "NoPython"; return }
        Log "Found $py"

        # 2. Virtual environment + OCHRE ---------------------------------------------------------
        Report "Step 2 of 4: Installing OCHRE and Python packages (first time: 5-10 minutes)..." 0 $true
        $code = Join-Path $Root "Code"
        Run-Hidden $py ("-c `"import sys; sys.path.insert(0, r'$code'); " +
                        "from Setup import setup_env; setup_env.prepare_environment()`"") "Installing OCHRE and packages"

        # 3-4. Simulation homes ------------------------------------------------------------------
        if (Test-Path (Join-Path $Root "HPWH\HPWH All Input Files\bldg")) {
            Log "Simulation homes already in place."
        } else {
            $zip = Join-Path $env:TEMP "simulation_homes_v1.zip"
            Report "Step 3 of 4: Downloading the simulation homes..." 0 $false
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            $response = [Net.HttpWebRequest]::Create($HomesUrl).GetResponse()
            $total = $response.ContentLength
            $inStream = $response.GetResponseStream()
            $outStream = [IO.File]::Create($zip)
            try {
                $buffer = New-Object byte[] (1MB); $done = 0
                while (($n = $inStream.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    $outStream.Write($buffer, 0, $n); $done += $n
                    if ($total -gt 0) {
                        $state.Percent = [int](100 * $done / $total)
                        $state.Status = "Step 3 of 4: Downloading the simulation homes... {0:N0} of {1:N0} MB" -f ($done / 1MB), ($total / 1MB)
                    }
                }
            } finally { $outStream.Close(); $inStream.Close(); $response.Close() }
            Log "Downloaded $([int]($done / 1MB)) MB."

            Report "Step 4 of 4: Unpacking the simulation homes (about 5 GB, a few minutes)..." 0 $true
            Run-Hidden "tar.exe" "-xf `"$zip`" -C `"$Root`"" "Unpacking the simulation homes"
            Remove-Item $zip -ErrorAction SilentlyContinue
            if (-not (Test-Path (Join-Path $Root "HPWH\HPWH All Input Files\bldg"))) {
                throw "The simulation homes were not found after unpacking."
            }
        }

        # Unblock files downloaded from the internet (otherwise Excel blocks the macros) -----------
        Report "Finishing setup..." 100 $true
        Get-ChildItem -LiteralPath $Root -Recurse -File -Include *.xlsm, *.py, *.bat, *.ps1, *.xml |
            Where-Object { $_.FullName -notmatch '\\\.venv\\' } | Unblock-File
        Log "Setup complete."
        $state.Result = "OK"
    }
    catch {
        $state.Message = $_.Exception.Message
        Log "ERROR: $($state.Message)"
        $state.Result = "Error"
    }
}

# ---------------------------------------------------------------------------------------------------
# Progress window
# ---------------------------------------------------------------------------------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = $Title
$form.ClientSize = New-Object System.Drawing.Size(520, 120)
$form.FormBorderStyle = "FixedDialog"; $form.MaximizeBox = $false; $form.MinimizeBox = $true
$form.StartPosition = "CenterScreen"
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

$status = New-Object System.Windows.Forms.Label
$status.Location = New-Object System.Drawing.Point(16, 14); $status.Size = New-Object System.Drawing.Size(488, 36)
$status.Text = "Starting..."
$form.Controls.Add($status)

$bar = New-Object System.Windows.Forms.ProgressBar
$bar.Location = New-Object System.Drawing.Point(16, 54); $bar.Size = New-Object System.Drawing.Size(488, 22)
$bar.Minimum = 0; $bar.Maximum = 100; $bar.Style = "Marquee"; $bar.MarqueeAnimationSpeed = 30
$form.Controls.Add($bar)

$hint = New-Object System.Windows.Forms.Label
$hint.Location = New-Object System.Drawing.Point(16, 88); $hint.Size = New-Object System.Drawing.Size(488, 20)
$hint.ForeColor = [System.Drawing.Color]::Gray
$hint.Text = "Please keep this window open. Details are saved in install.log in the tool folder."
$form.Controls.Add($hint)

# Start the worker in the background
$runspace = [RunspaceFactory]::CreateRunspace(); $runspace.Open()
$ps = [PowerShell]::Create(); $ps.Runspace = $runspace
[void]$ps.AddScript($worker).AddArgument($state).AddArgument($Root).AddArgument($Log).AddArgument($PyVersion).AddArgument($HomesUrl)
$handle = $ps.BeginInvoke()

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 250
$timer.Add_Tick({
    $status.Text = $state.Status
    if ($state.Marquee) {
        if ($bar.Style -ne "Marquee") { $bar.Style = "Marquee" }
    } else {
        if ($bar.Style -ne "Continuous") { $bar.Style = "Continuous" }
        $bar.Value = [Math]::Max(0, [Math]::Min(100, [int]$state.Percent))
    }
    if (-not $state.Result) { return }

    $timer.Stop()
    switch ($state.Result) {
        "OK" {
            $bar.Style = "Continuous"; $bar.Value = 100; $status.Text = "Setup complete."
            [System.Windows.Forms.MessageBox]::Show($form,
                "Setup completed successfully.`n`nOpen 'FL Reserve Calculator.xlsm' in this folder and click 'Enable Content' if Excel asks.",
                $Title, "OK", "Information") | Out-Null
        }
        "NoPython" {
            $answer = [System.Windows.Forms.MessageBox]::Show($form,
                ("Python $PyVersion is required but was not found on this PC.`n`n" +
                 "1. Install Python $PyVersion (Windows installer, 64-bit) from python.org.`n" +
                 "    If your PC needs administrator approval, ask your IT support.`n" +
                 "2. Run Install.bat again.`n`n" +
                 "Open the Python $PyVersion download page now?"),
                $Title, "YesNo", "Warning")
            if ($answer -eq "Yes") { Start-Process $PyPage }
        }
        "Error" {
            [System.Windows.Forms.MessageBox]::Show($form,
                ("Setup did not finish:`n`n$($state.Message)`n`n" +
                 "Nothing is lost - fix the problem and run Install.bat again.`n" +
                 "Details are in install.log in this folder."),
                $Title, "OK", "Error") | Out-Null
        }
    }
    $form.Close()
})

$form.Add_FormClosing({
    param($sender, $e)
    if (-not $state.Result) {
        $answer = [System.Windows.Forms.MessageBox]::Show($form,
            "Setup is still running. Stop it now?`n`nYou can run Install.bat again later; finished steps are skipped.",
            $Title, "YesNo", "Question")
        if ($answer -ne "Yes") { $e.Cancel = $true; return }
        Add-Content -Path $Log -Value "$(Get-Date -Format 'HH:mm:ss')  Stopped by the user."
        $timer.Stop()
        [void]$ps.BeginStop($null, $null)
    }
})

$form.Add_Shown({ $form.Activate(); $timer.Start() })
[void]$form.ShowDialog()
if ($state.Result) { $runspace.Close() } else { [Environment]::Exit(1) }   # stopped by the user: end right away
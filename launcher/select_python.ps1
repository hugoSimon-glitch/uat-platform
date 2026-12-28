param(
    [switch]$ConfigureOnly
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ProjectDir = Split-Path -Parent $PSScriptRoot
$ConfigPath = Join-Path $ProjectDir "python_location.json"
$ReqPath    = Join-Path $ProjectDir "requirements.txt"

function Load-Config {
    if (Test-Path $ConfigPath) {
        try {
            $raw = Get-Content -Path $ConfigPath -Raw -Encoding UTF8
            $obj = $raw | ConvertFrom-Json
            return @{
                pythonPath = [string]($obj.pythonPath)
                dataDir    = [string]($obj.dataDir)
            }
        } catch {}
    }
    return @{ pythonPath = ""; dataDir = "" }
}

function Save-Config([string]$pyPath, [string]$dataDir) {
    $payload = [ordered]@{
        pythonPath = $pyPath.Trim()
        dataDir    = $dataDir.Trim()
        updatedAt  = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ")
    }
    $json = $payload | ConvertTo-Json -Depth 4
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($ConfigPath, $json + "`n", $utf8NoBom)
}

function Find-CandidatePythons {
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $list = New-Object System.Collections.ArrayList

    function Add-IfExists([string]$p) {
        if (-not $p) { return }
        try {
            if (Test-Path $p -PathType Leaf) {
                $full = (Resolve-Path $p).Path
                if ($full -notlike "*WindowsApps*" -and $seen.Add($full)) {
                    [void]$list.Add($full)
                }
            }
        } catch {}
    }

    $cfg = Load-Config
    Add-IfExists $cfg.pythonPath

    foreach ($base in @($ProjectDir, (Split-Path -Parent $ProjectDir))) {
        foreach ($rel in @(
            "python\python.exe",
            "portable-python\python.exe",
            "PortablePython\python.exe",
            "PortablePython\App\Python\python.exe",
            ".venv\Scripts\python.exe",
            "venv\Scripts\python.exe"
        )) {
            Add-IfExists (Join-Path $base $rel)
        }
    }

    foreach ($cmd in @("python", "python3")) {
        $found = Get-Command $cmd -ErrorAction SilentlyContinue
        if ($found -and $found.Source) { Add-IfExists $found.Source }
    }

    $scanRoots = @(
        (Join-Path $env:LOCALAPPDATA "Programs\Python"),
        (Join-Path $env:USERPROFILE "Desktop"),
        (Join-Path $env:USERPROFILE "Downloads"),
        "C:\Tools", "C:\Portable", "C:\Python",
        "D:\Tools", "D:\Portable", "D:\Python"
    )
    foreach ($root in $scanRoots) {
        if (-not (Test-Path $root -PathType Container)) { continue }
        Add-IfExists (Join-Path $root "python.exe")
        try {
            $children = Get-ChildItem -Path $root -Directory -ErrorAction SilentlyContinue | Select-Object -First 35
            foreach ($d in $children) {
                if ($d.Name -match "py|winpython|conda|portable|embed|venv") {
                    Add-IfExists (Join-Path $d.FullName "python.exe")
                    Add-IfExists (Join-Path $d.FullName "python\python.exe")
                    Add-IfExists (Join-Path $d.FullName "App\Python\python.exe")
                    $subs = Get-ChildItem -Path $d.FullName -Directory -ErrorAction SilentlyContinue | Select-Object -First 10
                    foreach ($sub in $subs) {
                        if ($sub.Name -match "python") {
                            Add-IfExists (Join-Path $sub.FullName "python.exe")
                        }
                    }
                }
            }
        } catch {}
    }
    return $list
}

function Test-PythonExe([string]$exePath) {
    if (-not $exePath -or -not (Test-Path $exePath -PathType Leaf)) {
        return @{ ok = $false; message = "File not found: $exePath"; missing = @(); hasPip = $false }
    }
    $probe = "import importlib.util, json, sys; pkgs=['fastapi','uvicorn','openpyxl','multipart','pip']; print(json.dumps({'ver':sys.version.split()[0],'pkgs':{p:importlib.util.find_spec(p) is not None for p in pkgs}}))"
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $exePath
        $psi.Arguments = "-c `"$probe`""
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $proc = [System.Diagnostics.Process]::Start($psi)
        if (-not $proc.WaitForExit(15000)) {
            $proc.Kill()
            return @{ ok = $false; message = "Timed out while probing python.exe"; missing = @(); hasPip = $false }
        }
        $stdout = $proc.StandardOutput.ReadToEnd().Trim()
        $stderr = $proc.StandardError.ReadToEnd().Trim()
        if ($proc.ExitCode -ne 0 -or -not $stdout) {
            return @{ ok = $false; message = "Python error (exit $($proc.ExitCode)): $stderr"; missing = @(); hasPip = $false }
        }
        $lastLine = ($stdout -split "`r?`n")[-1]
        $info = $lastLine | ConvertFrom-Json
        $missing = @()
        foreach ($p in @("fastapi", "uvicorn", "openpyxl", "multipart")) {
            if (-not $info.pkgs.$p) { $missing += $p }
        }
        $hasPip = [bool]$info.pkgs.pip
        if ($missing.Count -eq 0) {
            return @{ ok = $true; ready = $true; message = "OK: Python $($info.ver) - All required packages installed."; missing = @(); hasPip = $hasPip }
        } else {
            return @{ ok = $true; ready = $false; message = "Python $($info.ver) found, missing packages: $($missing -join ', ') (pip available: $hasPip)"; missing = $missing; hasPip = $hasPip }
        }
    } catch {
        return @{ ok = $false; message = "Failed to execute python.exe: $($_.Exception.Message)"; missing = @(); hasPip = $false }
    }
}

$cfg = Load-Config
$candidates = Find-CandidatePythons

# Build WinForms dialog
[System.Windows.Forms.Application]::EnableVisualStyles()
$form = New-Object System.Windows.Forms.Form
$form.Text = "UAT Platform - Portable Python Location Selector"
$form.Size = New-Object System.Drawing.Size(680, 405)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = "Select Portable Python (python.exe) Location"
$lblTitle.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$lblTitle.Location = New-Object System.Drawing.Point(20, 16)
$lblTitle.AutoSize = $true
$form.Controls.Add($lblTitle)

$lblDesc = New-Object System.Windows.Forms.Label
$lblDesc.Text = "Map your office PC's Portable Python path. Settings are saved to python_location.json for future launches."
$lblDesc.Location = New-Object System.Drawing.Point(20, 44)
$lblDesc.Size = New-Object System.Drawing.Size(625, 22)
$lblDesc.ForeColor = [System.Drawing.Color]::DimGray
$form.Controls.Add($lblDesc)

# Auto-detected dropdown
$lblDetect = New-Object System.Windows.Forms.Label
$lblDetect.Text = "Detected Python Installations (quick pick):"
$lblDetect.Location = New-Object System.Drawing.Point(20, 76)
$lblDetect.AutoSize = $true
$form.Controls.Add($lblDetect)

$cmbCandidates = New-Object System.Windows.Forms.ComboBox
$cmbCandidates.Location = New-Object System.Drawing.Point(20, 98)
$cmbCandidates.Size = New-Object System.Drawing.Size(625, 26)
$cmbCandidates.DropDownStyle = "DropDownList"
foreach ($c in $candidates) { [void]$cmbCandidates.Items.Add($c) }
$form.Controls.Add($cmbCandidates)

# Python path textbox + Browse
$lblPy = New-Object System.Windows.Forms.Label
$lblPy.Text = "Portable Python Executable Path (python.exe):"
$lblPy.Location = New-Object System.Drawing.Point(20, 134)
$lblPy.AutoSize = $true
$form.Controls.Add($lblPy)

$txtPy = New-Object System.Windows.Forms.TextBox
$txtPy.Location = New-Object System.Drawing.Point(20, 156)
$txtPy.Size = New-Object System.Drawing.Size(515, 26)
$txtPy.Text = if ($cfg.pythonPath) { $cfg.pythonPath } elseif ($candidates.Count -gt 0) { $candidates[0] } else { "" }
$form.Controls.Add($txtPy)

$btnBrowsePy = New-Object System.Windows.Forms.Button
$btnBrowsePy.Text = "Browse..."
$btnBrowsePy.Location = New-Object System.Drawing.Point(545, 155)
$btnBrowsePy.Size = New-Object System.Drawing.Size(100, 27)
$form.Controls.Add($btnBrowsePy)

# Optional Data Dir
$lblData = New-Object System.Windows.Forms.Label
$lblData.Text = "Optional Local Data Folder (leave blank to use project .\data\):"
$lblData.Location = New-Object System.Drawing.Point(20, 192)
$lblData.AutoSize = $true
$form.Controls.Add($lblData)

$txtData = New-Object System.Windows.Forms.TextBox
$txtData.Location = New-Object System.Drawing.Point(20, 214)
$txtData.Size = New-Object System.Drawing.Size(515, 26)
$txtData.Text = $cfg.dataDir
$form.Controls.Add($txtData)

$btnBrowseData = New-Object System.Windows.Forms.Button
$btnBrowseData.Text = "Folder..."
$btnBrowseData.Location = New-Object System.Drawing.Point(545, 213)
$btnBrowseData.Size = New-Object System.Drawing.Size(100, 27)
$form.Controls.Add($btnBrowseData)

# Status box
$txtStatus = New-Object System.Windows.Forms.TextBox
$txtStatus.Location = New-Object System.Drawing.Point(20, 252)
$txtStatus.Size = New-Object System.Drawing.Size(625, 54)
$txtStatus.Multiline = $true
$txtStatus.ReadOnly = $true
$txtStatus.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
$txtStatus.Text = "Click 'Test Python' to check version & packages, or 'Save & Launch' directly."
$form.Controls.Add($txtStatus)

# Action buttons
$btnTest = New-Object System.Windows.Forms.Button
$btnTest.Text = "Test Python"
$btnTest.Location = New-Object System.Drawing.Point(20, 320)
$btnTest.Size = New-Object System.Drawing.Size(115, 32)
$form.Controls.Add($btnTest)

$btnInstall = New-Object System.Windows.Forms.Button
$btnInstall.Text = "Install Packages (pip)"
$btnInstall.Location = New-Object System.Drawing.Point(145, 320)
$btnInstall.Size = New-Object System.Drawing.Size(155, 32)
$form.Controls.Add($btnInstall)

$btnCancel = New-Object System.Windows.Forms.Button
$btnCancel.Text = "Cancel"
$btnCancel.Location = New-Object System.Drawing.Point(410, 320)
$btnCancel.Size = New-Object System.Drawing.Size(95, 32)
$form.Controls.Add($btnCancel)

$btnSave = New-Object System.Windows.Forms.Button
$btnSave.Text = if ($ConfigureOnly) { "Save Mapping" } else { "Save && Launch" }
$btnSave.Location = New-Object System.Drawing.Point(515, 320)
$btnSave.Size = New-Object System.Drawing.Size(130, 32)
$btnSave.BackColor = [System.Drawing.Color]::FromArgb(29, 78, 216)
$btnSave.ForeColor = [System.Drawing.Color]::White
$btnSave.FlatStyle = "Flat"
$form.Controls.Add($btnSave)

$cmbCandidates.Add_SelectedIndexChanged({
    if ($cmbCandidates.SelectedItem) {
        $txtPy.Text = [string]$cmbCandidates.SelectedItem
    }
})

$btnBrowsePy.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "Select Portable Python Executable (python.exe)"
    $dlg.Filter = "Python Executable (python*.exe)|python*.exe|Executable (*.exe)|*.exe"
    $dlg.CheckFileExists = $true
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtPy.Text = $dlg.FileName
        $res = Test-PythonExe $dlg.FileName
        $txtStatus.Text = $res.message
    }
})

$btnBrowseData.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Select local data folder for SQLite DB & evidence files"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtData.Text = $dlg.SelectedPath
    }
})

$btnTest.Add_Click({
    $txtStatus.Text = "Testing Python executable..."
    $form.Refresh()
    $res = Test-PythonExe $txtPy.Text.Trim()
    $txtStatus.Text = $res.message
})

$btnInstall.Add_Click({
    $exe = $txtPy.Text.Trim()
    if (-not $exe -or -not (Test-Path $exe -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show("Please select a valid python.exe first.", "Invalid Path", "OK", "Warning")
        return
    }
    $txtStatus.Text = "Running pip install -r requirements.txt ... Please wait."
    $btnInstall.Enabled = $false
    $btnSave.Enabled = $false
    $form.Refresh()
    try {
        $p = Start-Process -FilePath $exe -ArgumentList @("-m", "pip", "install", "--disable-pip-version-check", "-r", "`"$ReqPath`"") -Wait -PassThru
        $res = Test-PythonExe $exe
        if ($p.ExitCode -eq 0) {
            $txtStatus.Text = "pip install completed! " + $res.message
        } else {
            $txtStatus.Text = "pip install exited with code $($p.ExitCode). " + $res.message
        }
    } catch {
        $txtStatus.Text = "Failed to launch pip: $($_.Exception.Message)"
    } finally {
        $btnInstall.Enabled = $true
        $btnSave.Enabled = $true
    }
})

$script:savedOk = $false

$btnSave.Add_Click({
    $exe = $txtPy.Text.Trim().Trim('"')
    $res = Test-PythonExe $exe
    $txtStatus.Text = $res.message
    if (-not $res.ok) {
        [System.Windows.Forms.MessageBox]::Show($res.message, "Invalid Python Path", "OK", "Error")
        return
    }
    if (-not $res.ready) {
        $choice = [System.Windows.Forms.MessageBox]::Show(
            "$($res.message)`r`n`r`nSave this path anyway? (You can click 'Install Packages (pip)' first.)",
            "Missing Required Packages",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        if ($choice -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }
    }
    Save-Config $exe $txtData.Text.Trim()
    $script:savedOk = $true
    $form.Close()
})

$btnCancel.Add_Click({
    $script:savedOk = $false
    $form.Close()
})

[void]$form.ShowDialog()

if ($script:savedOk) { exit 0 } else { exit 2 }

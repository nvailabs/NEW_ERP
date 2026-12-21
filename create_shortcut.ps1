# Creates two desktop shortcuts: one to start the app, one to update it.
# Works from any folder: every path is built from the folder this script is in.
$here    = Split-Path -Parent $MyInvocation.MyCommand.Path
$desktop = [Environment]::GetFolderPath("Desktop")
$ws      = New-Object -ComObject WScript.Shell

# Icon file kept next to this script (same folder as launch.bat)
$appIcon = Join-Path $here "ERP_Data_Matcher_V310_Option3.ico"

function New-Link($name, $target, $desc, $iconIndex) {
    $s = $ws.CreateShortcut((Join-Path $desktop "$name.lnk"))
    $s.TargetPath       = Join-Path $here $target
    $s.WorkingDirectory = $here
    $s.WindowStyle      = 1
    $s.Description      = $desc

    if ($name -eq "ERP Migration Assistant" -and (Test-Path $appIcon)) {
        $s.IconLocation = "$appIcon,0"
    }
    else {
        if ($name -eq "ERP Migration Assistant") {
            Write-Host "Icon file not found at $appIcon - using a standard Windows icon instead."
        }
        $s.IconLocation = "$env:SystemRoot\System32\shell32.dll,$iconIndex"
    }

    $s.Save()
    Write-Host "Desktop shortcut created: $name"
}

New-Link "ERP Migration Assistant"        "launch.bat" "Start the ERP Migration Assistant" 165
New-Link "Update ERP Migration Assistant" "update.bat" "Download the latest version"       238
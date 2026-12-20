# Creates two desktop shortcuts: one to start the app, one to update it
$here    = Split-Path -Parent $MyInvocation.MyCommand.Path
$desktop = [Environment]::GetFolderPath("Desktop")
$ws      = New-Object -ComObject WScript.Shell

function New-Link($name, $target, $desc, $iconIndex) {
    $s = $ws.CreateShortcut((Join-Path $desktop "$name.lnk"))
    $s.TargetPath       = Join-Path $here $target
    $s.WorkingDirectory = $here
    $s.WindowStyle      = 1
    $s.Description      = $desc
    $s.IconLocation     = "$env:SystemRoot\System32\shell32.dll,$iconIndex"
    $s.Save()
    Write-Host "Desktop shortcut created: $name"
}

New-Link "ERP Migration Assistant"        "launch.bat" "Start the ERP Migration Assistant" 165
New-Link "Update ERP Migration Assistant" "update.bat" "Download the latest version"       238

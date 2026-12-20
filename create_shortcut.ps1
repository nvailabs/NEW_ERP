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

    if ($name -eq "ERP Migration Assistant") {
        $s.IconLocation = "C:\Users\User\Downloads\erp_migration_assistant (3)\erp_migration_assistant\ERP_Data_Matcher_V310_Option3.ico,0"
    }
    else {
        $s.IconLocation = "$env:SystemRoot\System32\shell32.dll,$iconIndex"
    }

    $s.Save()
    Write-Host "Desktop shortcut created: $name"
}

New-Link "ERP Migration Assistant"        "launch.bat" "Start the ERP Migration Assistant" 165
New-Link "Update ERP Migration Assistant" "update.bat" "Download the latest version"       238
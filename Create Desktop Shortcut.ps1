# Creates a "Laptop to Vercel" shortcut on the desktop that runs the converter GUI without a console window
$script   = Join-Path $PSScriptRoot "Convert Word To PDF GUI.ps1"
$desktop  = [Environment]::GetFolderPath('Desktop')
$shell    = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut((Join-Path $desktop "Laptop to Vercel.lnk"))

$shortcut.TargetPath       = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$shortcut.Arguments        = "-WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File `"$script`""
$shortcut.WorkingDirectory = $PSScriptRoot
$shortcut.IconLocation     = Join-Path $PSScriptRoot "Laptop to Vercel.ico"
$shortcut.Description      = "Convert The Guide to PDF and upload it with the complete pack to Vercel (progress window)"
$shortcut.Save()

# The tool was called "Books to PDF" before: remove that old shortcut so only one icon is left
Remove-Item -LiteralPath (Join-Path $desktop "Books to PDF.lnk") -ErrorAction SilentlyContinue

Write-Host "Shortcut created: $(Join-Path $desktop 'Laptop to Vercel.lnk')"

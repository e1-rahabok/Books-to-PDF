# Builds "Isvara Complete Pack.zip": one zip of the Word manuscripts, calculators, diagrams and reports.
# The zip is rebuilt only when a file in those folders was added, removed or changed (compared by SHA-256).
# Paths inside the zip keep their place under $PackRoot, for example "Calculators/Sizing.xlsx".
param(
    [string]$PackRoot    = "C:\Users\iwan rahabok\Box\Private Cloud Management",
    [string[]]$PackFolders = @("The Guide\Editable format", "Calculators", "Diagrams", "Reports"),   # relative to $PackRoot
    [string]$ZipPath     = (Join-Path $env:LOCALAPPDATA "LaptopToVercel\Isvara Complete Pack.zip")
)

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$zipName     = Split-Path $ZipPath -Leaf
$sourcesPath = "$ZipPath.sources.txt"   # the file list and hashes the current zip was built from

# Opens with read-write sharing, so a document open in Word can still be read
function Open-SharedRead($path) {
    return [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
}

function Get-SharedFileHash($path) {
    $stream = Open-SharedRead $path
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        return ([System.BitConverter]::ToString($sha.ComputeHash($stream)) -replace '-', '')
    } finally {
        $stream.Dispose()
    }
}

# A missing folder would make an incomplete pack, so keep the previous zip instead
foreach ($folder in $PackFolders) {
    if (-not (Test-Path (Join-Path $PackRoot $folder))) {
        Write-Host "Complete pack not built: folder '$folder' was not found in '$PackRoot'." -ForegroundColor Red
        return
    }
}

# Every file to pack (hidden files and Word's "~$" lock files are left out), with its path inside the zip
$entries = @()
foreach ($folder in $PackFolders) {
    # Files are listed from the folder's own full name, so cutting it off the front leaves the path inside the folder
    $base = (Get-Item -LiteralPath (Join-Path $PackRoot $folder)).FullName.TrimEnd('\')
    foreach ($file in Get-ChildItem -LiteralPath $base -File -Recurse | Where-Object { $_.Name -notlike '~$*' }) {
        $entries += [pscustomobject]@{
            File = $file
            Name = ($folder.Trim('\') + '\' + $file.FullName.Substring($base.Length + 1)) -replace '\\', '/'
        }
    }
}
$entries = @($entries | Sort-Object Name)

$sources = ($entries | ForEach-Object { "$($_.Name)|$(Get-SharedFileHash $_.File.FullName)" }) -join "`n"
$previous = $null
if (Test-Path $sourcesPath) { $previous = (Get-Content $sourcesPath -Raw).Trim() }
if ((Test-Path $ZipPath) -and $previous -eq $sources) {
    Write-Host "Complete pack: no change since the last build of '$zipName'." -ForegroundColor DarkGray
    return
}

Write-Host "Complete pack: building '$zipName' from $($entries.Count) file(s)..." -ForegroundColor Yellow
$started = Get-Date
New-Item -ItemType Directory -Force -Path (Split-Path $ZipPath) | Out-Null
$tmp = "$ZipPath.tmp"
try {
    $zip = [System.IO.Compression.ZipFile]::Open($tmp, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($entry in $entries) {
            $zipEntry = $zip.CreateEntry($entry.Name, [System.IO.Compression.CompressionLevel]::Optimal)
            $zipEntry.LastWriteTime = $entry.File.LastWriteTime
            $in  = Open-SharedRead $entry.File.FullName
            $out = $zipEntry.Open()
            try { $in.CopyTo($out) } finally { $out.Dispose(); $in.Dispose() }
        }
    } finally {
        $zip.Dispose()
    }
    Move-Item -Path $tmp -Destination $ZipPath -Force
    Set-Content -Path $sourcesPath -Value $sources -Encoding UTF8
} catch {
    Remove-Item -Path $tmp -Force -ErrorAction SilentlyContinue
    Write-Host "Complete pack failed: $($_.Exception.Message)" -ForegroundColor Red
    return
}
$sizeMB = [math]::Round((Get-Item $ZipPath).Length / 1MB, 1)
Write-Host "Complete pack: built '$zipName' ($sizeMB MB) in $([int]((Get-Date) - $started).TotalSeconds) seconds." -ForegroundColor Green

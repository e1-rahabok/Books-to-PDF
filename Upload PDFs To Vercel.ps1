# Uploads the book PDFs, the heading-only TOC Word files and "Isvara Complete Pack.zip" to the Vercel Blob store when their content changed.
# Each upload replaces the file with the same name. The read-write token is stored DPAPI-encrypted outside the repository (see "Set Vercel Token.ps1").
param(
    [string]$PdfFolderPath  = "C:\Users\iwan rahabok\Box\Private Cloud Management\The Guide",
    [string]$WordFolderPath = "C:\Users\iwan rahabok\Box\Private Cloud Management\The Guide\Editable format",
    [string]$TocFolderPath,                   # defaults to a 'TOC' folder next to the PDFs
    [string[]]$BookNames,                     # base names to consider; defaults to every book in the folders
    [string]$BlobPrefix    = "downloads/",
    [string]$TokenPath     = "$HOME\.secrets\vercel-blob-isvara-media.xml",
    [string]$StatePath     = "$HOME\.secrets\vercel-upload-state.json",   # SHA-256 of each file at its last upload
    [string]$PackPath      = (Join-Path $env:LOCALAPPDATA "LaptopToVercel\Isvara Complete Pack.zip")   # built by "Make Complete Pack.ps1"
)

if (-not $TocFolderPath) { $TocFolderPath = Join-Path $PdfFolderPath "TOC" }

$apiUrl     = "https://blob.vercel-storage.com"
$apiVersion = "11"

# Build the heading-only TOC files first (silent unless one fails)
& (Join-Path $PSScriptRoot "Make TOC Word Files.ps1") -WordFolderPath $WordFolderPath -TocFolderPath $TocFolderPath -BookNames $BookNames

# Rebuild the complete pack zip if any of its files changed
& (Join-Path $PSScriptRoot "Make Complete Pack.ps1") -ZipPath $PackPath

if (-not (Test-Path $TokenPath)) {
    Write-Host "Vercel upload skipped: no token at '$TokenPath'. Run 'Set Vercel Token.ps1' once to add it." -ForegroundColor Yellow
    return
}
$token   = (Import-Clixml $TokenPath).GetNetworkCredential().Password
$headers = @{ authorization = "Bearer $token"; "x-api-version" = $apiVersion }

# PDFs first, then TOC Word files, then the complete pack. Each entry: local file, blob path, content type, and a key for the saved hash.
$pdfFiles = @(Get-ChildItem -Path $PdfFolderPath -Filter "*.pdf" |
              Where-Object { -not $BookNames -or $BookNames -contains $_.BaseName })
$tocFiles = @()
if (Test-Path $TocFolderPath) {
    $tocFiles = @(Get-ChildItem -Path $TocFolderPath -Filter "*.docx" |
                  Where-Object { -not $BookNames -or $BookNames -contains $_.BaseName })
}
$items = @()
foreach ($pdf in $pdfFiles) {
    $items += [pscustomobject]@{ File = $pdf; Key = $pdf.Name; Pathname = $BlobPrefix + $pdf.Name; ContentType = "application/pdf"; IsToc = $false }
}
foreach ($toc in $tocFiles) {
    $items += [pscustomobject]@{ File = $toc; Key = "toc/" + $toc.Name; Pathname = $BlobPrefix + "toc/" + $toc.Name; ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"; IsToc = $true }
}
if (Test-Path $PackPath) {
    $pack = Get-Item $PackPath
    $items += [pscustomobject]@{ File = $pack; Key = $pack.Name; Pathname = $BlobPrefix + $pack.Name; ContentType = "application/zip"; IsToc = $false }
}
$total = $items.Count
$index = 0

# Hashes saved at the last successful upload, keyed by file name
$uploadedHashes = @{}
if (Test-Path $StatePath) {
    (Get-Content $StatePath -Raw | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $uploadedHashes[$_.Name] = $_.Value }
}

Write-Host "Vercel Blob: checking $total file(s) for changes, uploading only changed files to '$BlobPrefix'" -ForegroundColor Cyan

foreach ($item in $items) {
    $index++
    $file = $item.File

    $hash = (Get-FileHash -Path $file.FullName -Algorithm SHA256).Hash
    if ($uploadedHashes[$item.Key] -eq $hash) {
        # TOC files are kept out of the progress window: report them only in verbose output
        if ($item.IsToc) { Write-Verbose "TOC unchanged: '$($file.Name)'" }
        else { Write-Host "[$index/$total] Unchanged: '$($file.Name)' (not uploaded)" -ForegroundColor DarkGray }
        continue
    }

    if (-not $item.IsToc) {
        Write-Host -NoNewline "[$index/$total] Uploading '$($file.Name)' ($([math]::Round($file.Length / 1MB, 1)) MB)..." -ForegroundColor Yellow
    }
    $putHeaders = $headers + @{
        "x-vercel-blob-access"    = "public"
        "x-content-type"          = $item.ContentType
        "x-add-random-suffix"     = "0"
        "x-allow-overwrite"       = "1"
        "x-cache-control-max-age" = "60"   # so readers get a replaced file within a minute
    }
    try {
        $result = Invoke-RestMethod -Method Put -Uri "$apiUrl/?pathname=$([uri]::EscapeDataString($item.Pathname))" `
                                    -Headers $putHeaders -InFile $file.FullName -ContentType $item.ContentType
        if ($item.IsToc) { Write-Verbose "TOC uploaded: $($result.url)" }
        else { Write-Host "`r[$index/$total] UPLOADED: $($result.url)" -ForegroundColor Green }
        $uploadedHashes[$item.Key] = $hash
        $uploadedHashes | ConvertTo-Json | Set-Content -Path $StatePath -Encoding UTF8
    } catch {
        Write-Host ""
        Write-Host "Upload failed for '$($file.Name)': $($_.Exception.Message) $($_.ErrorDetails.Message)" -ForegroundColor Red
        throw
    }
}

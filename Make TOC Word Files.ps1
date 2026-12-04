# Writes one small Word file per book that holds only its heading paragraphs (Heading 1-7 styles).
# The heading paragraphs keep their original style, so they look the same as in the manuscript.
# Pictures, headers, footers and body text are left out. No Word is needed: the .docx is read and written as a zip package.
param(
    [string]$WordFolderPath = "C:\Users\iwan rahabok\Box\Private Cloud Management\The Guide\Editable format",
    [string]$TocFolderPath,                   # where the TOC files are written; defaults to a 'TOC' folder next to the PDFs
    [string[]]$BookNames                      # Word base names to process; defaults to every .docx in the folder
)

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not $TocFolderPath) { $TocFolderPath = Join-Path "C:\Users\iwan rahabok\Box\Private Cloud Management\The Guide" "TOC" }

$wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
$rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# Parts copied unchanged: the styles and the theme/numbering they need. Everything else is left out.
$keepParts = @{
    "word/styles.xml"     = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
    "word/numbering.xml"  = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
    "word/fontTable.xml"  = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"
    "word/theme/theme1.xml" = "application/vnd.openxmlformats-officedocument.theme+xml"
}
$relTypes = @{
    "word/styles.xml"     = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
    "word/numbering.xml"  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
    "word/fontTable.xml"  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable"
    "word/theme/theme1.xml" = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
}

function Write-ZipText($zip, $name, $text) {
    $entry  = $zip.CreateEntry($name)
    $stream = $entry.Open()
    $bytes  = [System.Text.Encoding]::UTF8.GetBytes($text)
    $stream.Write($bytes, 0, $bytes.Length)
    $stream.Close()
}

# Writes the heading-only package for one Word file. Returns the number of headings written.
function New-TocDocx($sourcePath, $targetPath) {
    $src = [System.IO.Compression.ZipFile]::OpenRead($sourcePath)
    $tmp = "$targetPath.tmp"
    try {
        $docEntry = $src.GetEntry("word/document.xml")
        if (-not $docEntry) { throw "word/document.xml not found" }

        $xml = New-Object System.Xml.XmlDocument
        $stream = $docEntry.Open()
        $xml.Load($stream)
        $stream.Close()

        $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
        $ns.AddNamespace("w", $wNs)
        $ns.AddNamespace("r", $rNs)

        $body = $xml.SelectSingleNode("/w:document/w:body", $ns)

        # Top-level paragraphs whose style is Heading 1 to Heading 6, in document order
        $headings = @()
        foreach ($node in @($body.ChildNodes)) {
            if ($node.LocalName -ne "p") { continue }
            $style = $node.SelectSingleNode("w:pPr/w:pStyle", $ns)
            if ($style -and ($style.GetAttribute("val", $wNs) -match '^Heading[1-7]$')) { $headings += $node }
        }

        # Keep the last section properties (page size and margins), without the links to headers and footers
        $sectPr = $body.SelectSingleNode("w:sectPr", $ns)
        if ($sectPr) {
            $sectPr = $sectPr.CloneNode($true)
            foreach ($ref in @($sectPr.SelectNodes("w:headerReference | w:footerReference", $ns))) { [void]$sectPr.RemoveChild($ref) }
        }

        $body.RemoveAll()
        foreach ($p in $headings) {
            $clone = $p.CloneNode($true)
            # Remove what points at parts that are not in the new package
            foreach ($n in @($clone.SelectNodes(".//w:bookmarkStart | .//w:bookmarkEnd | .//w:pPr/w:sectPr", $ns))) { [void]$n.ParentNode.RemoveChild($n) }
            foreach ($n in @($clone.SelectNodes(".//w:r[w:drawing or w:pict or w:object or w:footnoteReference or w:endnoteReference]", $ns))) { [void]$n.ParentNode.RemoveChild($n) }
            foreach ($el in @($clone.SelectNodes(".//*[@r:id or @r:embed or @r:link]", $ns))) {
                foreach ($attr in @("id", "embed", "link")) { if ($el.HasAttribute($attr, $rNs)) { $el.RemoveAttribute($attr, $rNs) } }
            }
            [void]$body.AppendChild($clone)
        }
        if ($sectPr) { [void]$body.AppendChild($sectPr) }

        # Build the new package
        $out = [System.IO.Compression.ZipFile]::Open($tmp, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $overrides = @(
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            )
            $rels = @()
            foreach ($part in $keepParts.Keys) {
                $partEntry = $src.GetEntry($part)
                if (-not $partEntry) { continue }
                $e = $out.CreateEntry($part)
                $in = $partEntry.Open(); $o = $e.Open(); $in.CopyTo($o); $o.Close(); $in.Close()
                $overrides += "<Override PartName=`"/$part`" ContentType=`"$($keepParts[$part])`"/>"
                $rels += "<Relationship Id=`"rId$($rels.Count + 1)`" Type=`"$($relTypes[$part])`" Target=`"$($part -replace '^word/', '')`"/>"
            }

            Write-ZipText $out "[Content_Types].xml" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
                '<Default Extension="xml" ContentType="application/xml"/>' +
                ($overrides -join "") + '</Types>')
            Write-ZipText $out "_rels/.rels" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
                '</Relationships>')
            Write-ZipText $out "word/_rels/document.xml.rels" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                ($rels -join "") + '</Relationships>')

            $e = $out.CreateEntry("word/document.xml")
            $o = $e.Open()
            $xml.Save($o)
            $o.Close()
        } finally {
            $out.Dispose()
        }
        return $headings.Count
    } finally {
        $src.Dispose()
    }
}

New-Item -ItemType Directory -Force -Path $TocFolderPath | Out-Null

$wordFiles = @(Get-ChildItem -Path $WordFolderPath -Filter "*.docx" |
               Where-Object { $_.Name -notlike '~$*' -and (-not $BookNames -or $BookNames -contains $_.BaseName) })

foreach ($file in $wordFiles) {
    $tocPath = Join-Path $TocFolderPath $file.Name
    if ((Test-Path $tocPath) -and -not ((Get-Item $tocPath).LastWriteTime -lt $file.LastWriteTime)) {
        Write-Verbose "TOC up to date: '$($file.Name)'"
        continue
    }
    try {
        $count = New-TocDocx $file.FullName $tocPath
        Move-Item -Path "$tocPath.tmp" -Destination $tocPath -Force
        Write-Verbose "TOC created: '$($file.Name)' ($count headings)"
    } catch {
        Remove-Item -Path "$tocPath.tmp" -Force -ErrorAction SilentlyContinue
        Write-Host "TOC failed for '$($file.Name)': $($_.Exception.Message)" -ForegroundColor Red
    }
}

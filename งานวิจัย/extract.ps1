param(
    [string]$DocxPath,
    [string]$OutputDir,
    [string]$TextOutPath
)

# Expand archive to temporary folder
$tempDir = Join-Path $env:TEMP (New-Guid).ToString()
$tempZip = Join-Path $env:TEMP "$((New-Guid).ToString()).zip"
Copy-Item -Path $DocxPath -Destination $tempZip -Force
$tempDir = Join-Path $env:TEMP (New-Guid).ToString()
Expand-Archive -Path $tempZip -DestinationPath $tempDir -Force
Remove-Item -Path $tempZip -Force

# Copy images
$mediaDir = Join-Path $tempDir "word\media"
if (Test-Path $mediaDir) {
    Copy-Item -Path "$mediaDir\*" -Destination $OutputDir -Force
}

# Extract text
$xmlPath = Join-Path $tempDir "word\document.xml"
if (Test-Path $xmlPath) {
    [xml]$xml = Get-Content $xmlPath
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
    
    $paragraphs = $xml.SelectNodes("//w:p", $ns)
    $text = @()
    foreach ($p in $paragraphs) {
        $text += $p.InnerText
    }
    $text -join "`r`n" | Out-File -FilePath $TextOutPath -Encoding utf8
}

# Cleanup
Remove-Item -Path $tempDir -Recurse -Force

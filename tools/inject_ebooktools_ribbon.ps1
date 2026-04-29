param(
    [Parameter(Mandatory = $true)]
    [string]$Path
)

$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $Path)) {
    throw "File not found: $Path"
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("ebooktools_ribbon_" + [guid]::NewGuid().ToString("N"))
$backup = "$Path.bak_ribbon"

try {
    New-Item -ItemType Directory -Path $tempRoot | Out-Null
    [System.IO.Compression.ZipFile]::ExtractToDirectory($Path, $tempRoot)

    $customDir = Join-Path $tempRoot "customUI"
    New-Item -ItemType Directory -Force -Path $customDir | Out-Null

    $customUi14Path = Join-Path $customDir "customUI14.xml"
    $customUiPath = Join-Path $customDir "customUI.xml"
    $customUi14 = @'
<?xml version="1.0" encoding="UTF-8"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabEbookTools" label="EbookTools" insertAfterMso="TabHome">
        <group id="grpEbookTools" label="EbookTools">
          <button id="btnLaunchEbookTools"
                  label="Deschide EbookTools"
                  size="large"
                  imageMso="FileOpen"
                  onAction="RibbonLaunchEbookTools"
                  screentip="Deschide formularul EbookTools"
                  supertip="Porneste formularul EbookTools pentru documentul curent." />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
'@
    $customUi = @'
<?xml version="1.0" encoding="UTF-8"?>
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">
  <ribbon>
    <tabs>
      <tab id="tabEbookTools" label="EbookTools" insertAfterMso="TabHome">
        <group id="grpEbookTools" label="EbookTools">
          <button id="btnLaunchEbookTools"
                  label="Deschide EbookTools"
                  size="large"
                  imageMso="FileOpen"
                  onAction="RibbonLaunchEbookTools"
                  screentip="Deschide formularul EbookTools"
                  supertip="Porneste formularul EbookTools pentru documentul curent." />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
'@
    [System.IO.File]::WriteAllText($customUi14Path, $customUi14, [System.Text.UTF8Encoding]::new($false))
    [System.IO.File]::WriteAllText($customUiPath, $customUi, [System.Text.UTF8Encoding]::new($false))

    $relsPath = Join-Path $tempRoot "_rels\.rels"
    [xml]$rels = Get-Content -LiteralPath $relsPath -Raw
    $relNs = "http://schemas.openxmlformats.org/package/2006/relationships"
    $existingRel = $rels.Relationships.Relationship | Where-Object {
        $_.Type -eq "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" -or
        $_.Type -eq "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" -or
        $_.Target -eq "customUI/customUI14.xml" -or
        $_.Target -eq "customUI/customUI.xml"
    }
    foreach ($node in @($existingRel)) {
        [void]$node.ParentNode.RemoveChild($node)
    }
    $rel14 = $rels.CreateElement("Relationship", $relNs)
    $rel14.SetAttribute("Id", "rIdEbookToolsCustomUI14")
    $rel14.SetAttribute("Type", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility")
    $rel14.SetAttribute("Target", "customUI/customUI14.xml")
    [void]$rels.DocumentElement.AppendChild($rel14)
    $rel2006 = $rels.CreateElement("Relationship", $relNs)
    $rel2006.SetAttribute("Id", "rIdEbookToolsCustomUI")
    $rel2006.SetAttribute("Type", "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility")
    $rel2006.SetAttribute("Target", "customUI/customUI.xml")
    [void]$rels.DocumentElement.AppendChild($rel2006)
    $rels.Save($relsPath)

    $typesPath = Join-Path $tempRoot "[Content_Types].xml"
    [xml]$types = Get-Content -LiteralPath $typesPath -Raw
    $typesNs = "http://schemas.openxmlformats.org/package/2006/content-types"
    $existingOverride = $types.Types.Override | Where-Object {
        $_.PartName -eq "/customUI/customUI14.xml" -or $_.PartName -eq "/customUI/customUI.xml"
    }
    foreach ($node in @($existingOverride)) {
        [void]$node.ParentNode.RemoveChild($node)
    }
    foreach ($partName in @("/customUI/customUI14.xml", "/customUI/customUI.xml")) {
        $override = $types.CreateElement("Override", $typesNs)
        $override.SetAttribute("PartName", $partName)
        $override.SetAttribute("ContentType", "application/vnd.ms-office.customUI+xml")
        [void]$types.DocumentElement.AppendChild($override)
    }
    $types.Save($typesPath)

    if (Test-Path -LiteralPath $backup) {
        Remove-Item -LiteralPath $backup -Force
    }
    Copy-Item -LiteralPath $Path -Destination $backup -Force
    Remove-Item -LiteralPath $Path -Force
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::CreateNew)
    try {
        $archive = [System.IO.Compression.ZipArchive]::new($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            Get-ChildItem -LiteralPath $tempRoot -Recurse -File | ForEach-Object {
                $relative = $_.FullName.Substring($tempRoot.Length).TrimStart('\', '/')
                $entryName = $relative.Replace('\', '/')
                [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $_.FullName, $entryName) | Out-Null
            }
        }
        finally {
            $archive.Dispose()
        }
    }
    finally {
        $fs.Dispose()
    }
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}

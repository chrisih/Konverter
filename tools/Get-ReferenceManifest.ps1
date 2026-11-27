param(
    [string]$RepositoryRoot = (Split-Path $PSScriptRoot -Parent),
    [string]$OutputPath
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-EntryXml($entry) {
    $reader = [IO.StreamReader]::new($entry.Open())
    try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
}

$templates = foreach ($name in @('Stream_Master.potx', 'Beamer_Master.potx')) {
    $path = Join-Path $RepositoryRoot "Konverter/$name"
    $archive = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $presentation = Read-EntryXml ($archive.GetEntry('ppt/presentation.xml'))
        $layouts = foreach ($entry in ($archive.Entries | Where-Object { $_.FullName -match '^ppt/slideLayouts/slideLayout\d+\.xml$' })) {
            $doc = Read-EntryXml $entry
            $shapes = foreach ($shape in $doc.SelectNodes('//*[local-name()="spTree"]/*[local-name()="sp"]')) {
                $properties = $shape.SelectSingleNode('.//*[local-name()="cNvPr"]')
                $placeholder = $shape.SelectSingleNode('.//*[local-name()="ph"]')
                $extent = $shape.SelectSingleNode('.//*[local-name()="xfrm"]/*[local-name()="ext"]')
                [ordered]@{
                    Name = $properties.name
                    PlaceholderType = if ($placeholder) { $placeholder.type } else { $null }
                    PlaceholderIndex = if ($placeholder) { $placeholder.idx } else { $null }
                    WidthPt = if ($extent) { [math]::Round([double]$extent.cx / 12700, 4) } else { $null }
                }
            }
            [ordered]@{ Name = $doc.sldLayout.cSld.name; Shapes = @($shapes) }
        }
        $fonts = foreach ($entry in ($archive.Entries | Where-Object { $_.FullName -match '^ppt/.*\.xml$' })) {
            $doc = Read-EntryXml $entry
            $doc.SelectNodes('//*[@typeface]') | ForEach-Object { $_.typeface } | Where-Object { $_ -and $_ -notmatch '^\+' }
        }
        [ordered]@{
            File = "Konverter/$name"
            SHA256 = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            WidthPt = [double]$presentation.presentation.sldSz.cx / 12700
            HeightPt = [double]$presentation.presentation.sldSz.cy / 12700
            Fonts = @($fonts | Sort-Object -Unique)
            Layouts = @($layouts)
        }
    } finally { $archive.Dispose() }
}
$result = [ordered]@{ SchemaVersion = 1; Templates = @($templates) } | ConvertTo-Json -Depth 10
if ($OutputPath) {
    [IO.File]::WriteAllText([IO.Path]::GetFullPath($OutputPath), $result + "`n", [Text.UTF8Encoding]::new($false))
} else { $result }

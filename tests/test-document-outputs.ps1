# Tests run in Windows PowerShell 5.1 with no Freshservice credentials.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$SourcePath = Join-Path $PSScriptRoot '..\Freshservice-KnowledgeBase-Exporter.ps1'
$ParserErrors = $null
$Tokens = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseFile($SourcePath, [ref]$Tokens, [ref]$ParserErrors)
if ($ParserErrors.Count -gt 0) {
    $ParserErrors | ForEach-Object { Write-Error $_.ToString() }
    throw "PowerShell parsing failed with $($ParserErrors.Count) error(s)."
}
Write-Host 'PowerShell syntax: PASS'
$Functions = $Ast.FindAll({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
foreach ($Function in $Functions) {
    Invoke-Expression $Function.Extent.Text
}

# Backward compatibility: settings created by v3.4.2 have no output format
# or image preferences. The GUI must not throw under StrictMode.
$LegacySettings = @'
{"Domain":"example.freshservice.com","SourceMode":"Automatic","OpenFolder":true,"RememberConfiguration":true,"RememberApiKey":false}
'@ | ConvertFrom-Json
$KnownFormats = @('HTML', 'JSON', 'DOCX', 'PDF')
$SavedFormats = @(
    Get-OptionalSettingValue -Settings $LegacySettings -Name 'OutputFormats' |
        Where-Object { $_ -in $KnownFormats }
)
if ($SavedFormats.Count -ne 0) { throw 'Legacy settings unexpectedly returned output formats.' }
$LegacyImages = Get-OptionalSettingValue -Settings $LegacySettings -Name 'DownloadImages'
if ($null -ne $LegacyImages) { throw 'Legacy settings unexpectedly returned an image preference.' }
$DefaultFormats = if ($SavedFormats.Count -gt 0) { $SavedFormats } else { @('HTML', 'JSON') }
$DefaultImages = if ($null -ne $LegacyImages) { [bool]$LegacyImages } else { $true }
if (($DefaultFormats -join ',') -ne 'HTML,JSON' -or -not $DefaultImages) {
    throw 'Legacy settings defaults have changed.'
}

$CurrentSettings = @'
{"OutputFormats":["DOCX","PDF"],"DownloadImages":false}
'@ | ConvertFrom-Json
$CurrentFormats = @(Get-OptionalSettingValue -Settings $CurrentSettings -Name 'OutputFormats')
$CurrentImages = Get-OptionalSettingValue -Settings $CurrentSettings -Name 'DownloadImages'
if (($CurrentFormats -join ',') -ne 'DOCX,PDF' -or $CurrentImages -ne $false) {
    throw 'Current settings were not restored accurately.'
}
if ($null -ne (Get-OptionalSettingValue -Settings $null -Name 'OutputFormats')) {
    throw 'Missing settings object should return null.'
}
Write-Host 'v3.4.x preferences migration and v3.5 option restoration: PASS'


$Temporary = Join-Path ([IO.Path]::GetTempPath()) ('fs-kb-test-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $Temporary -Force | Out-Null
try {
    Add-Type -AssemblyName System.Drawing
    $Bitmap = [Drawing.Bitmap]::new(8, 8)
    $Memory = [IO.MemoryStream]::new()
    try {
        $Bitmap.Save($Memory, [Drawing.Imaging.ImageFormat]::Png)
        $Base64 = [Convert]::ToBase64String($Memory.ToArray())
    }
    finally { $Bitmap.Dispose(); $Memory.Dispose() }

    $Html = '<html><body><h1>Example article</h1><p>Paragraph with accents: éà.</p>' +
        '<p><img alt="Example" src="data:image/png;base64,' + $Base64 + '"></p>' +
        '<h2>Next section</h2><p>Second paragraph</p></body></html>'
    $Output = Save-ArticleMedia -Html $Html -ArticleDirectory $Temporary -ArticleBaseName 'example' -ArticleUrl 'https://example.freshservice.com/a/solutions/articles/123' -TenantHost 'example.freshservice.com' -ApiHeaders @{ Authorization = 'Basic not-a-real-key' }
    if ($Output.Downloaded -ne 1 -or $Output.Failed -ne 0) { throw 'Inline image download test failed.' }
    if ($Output.Html -notmatch 'example_media/image-001.png') { throw 'HTML source was not localized.' }
    if (-not (Test-Path -LiteralPath (Join-Path $Temporary 'example_media\image-001.png'))) { throw 'Image was not saved.' }
    Write-Host 'Offline HTML/media: PASS'

    $Docx = Join-Path $Temporary 'article.docx'
    Write-ArticleDocx -Html $Output.Html -ArticleDirectory $Temporary -OutputPath $Docx
    if (-not (Test-Path -LiteralPath $Docx -PathType Leaf)) { throw 'DOCX output is missing.' }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $Zip = [IO.Compression.ZipFile]::OpenRead($Docx)
    try {
        foreach ($Name in @('[Content_Types].xml','_rels/.rels','word/document.xml','word/_rels/document.xml.rels','word/media/image1.png')) {
            if ($null -eq $Zip.GetEntry($Name)) { throw "Required DOCX part missing: $Name" }
        }
        $Reader = [IO.StreamReader]::new($Zip.GetEntry('word/document.xml').Open())
        try { $DocXml = $Reader.ReadToEnd() } finally { $Reader.Dispose() }
        [void]([xml]$DocXml)
        if ($DocXml -notmatch 'Example article' -or $DocXml -notmatch 'rIdImage1') { throw 'DOCX article body is incomplete.' }
    }
    finally { $Zip.Dispose() }
    Write-Host 'DOCX structure and embedded image: PASS'

    $Browser = Find-PdfBrowser
    if (-not $Browser) { throw 'PDF smoke test cannot run: Edge or Chrome is missing on Windows runner.' }
    $LocalHtml = Join-Path $Temporary 'article.html'
    $Pdf = Join-Path $Temporary ('article-' + [char]0x00E9 + '.pdf')
    Set-Content -LiteralPath $LocalHtml -Value $Output.Html -Encoding UTF8
    Write-ArticlePdf -HtmlPath $LocalHtml -PdfPath $Pdf -BrowserPath $Browser
    if ((Get-Item -LiteralPath $Pdf).Length -lt 1000) { throw 'PDF is unexpectedly small.' }
    Write-Host 'PDF output with local image and Unicode filename: PASS'

    if (Test-AllowedImageUri -Uri ([Uri]'http://example.org/a.png') -TenantHost 'example.freshservice.com') { throw 'HTTP image should be blocked.' }
    if (Test-AllowedImageUri -Uri ([Uri]'https://127.0.0.1/a.png') -TenantHost 'example.freshservice.com') { throw 'Loopback image should be blocked.' }
    Write-Host 'Image URL policy: PASS'
}
finally {
    Remove-Item -LiteralPath $Temporary -Recurse -Force -ErrorAction SilentlyContinue
}

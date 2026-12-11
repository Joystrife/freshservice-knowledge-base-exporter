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

    $JpegBitmap = [Drawing.Bitmap]::new(8, 8)
    $JpegMemory = [IO.MemoryStream]::new()
    try {
        $JpegBitmap.Save($JpegMemory, [Drawing.Imaging.ImageFormat]::Jpeg)
        $JpegHtml = '<img src="data:image/jpg;base64,' + [Convert]::ToBase64String($JpegMemory.ToArray()) + '">'
        $JpegOutput = Save-ArticleMedia -Html $JpegHtml -ArticleDirectory $Temporary -ArticleBaseName 'jpeg' -ArticleUrl 'https://example.freshservice.com/a/solutions/articles/123' -TenantHost 'example.freshservice.com' -ApiHeaders @{ Authorization = 'Basic not-a-real-key' }
        if ($JpegOutput.Downloaded -ne 1 -or $JpegOutput.Failed -ne 0) { throw 'Embedded JPEG alias test failed.' }
        $PngBytes = [IO.File]::ReadAllBytes((Join-Path $Temporary 'jpeg_media\image-001.png'))
        if ([BitConverter]::ToString($PngBytes, 0, 8) -ne '89-50-4E-47-0D-0A-1A-0A') { throw 'Image conversion did not generate PNG.' }
    }
    finally { $JpegMemory.Dispose(); $JpegBitmap.Dispose() }
    Write-Host 'Embedded JPEG alias and in-memory PNG encoding: PASS'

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


# Staging and bounded transfer, including a real destination > MAX_PATH.
$TestParent = Join-Path ([IO.Path]::GetTempPath()) ('fs-kb-transfer-test-' + [Guid]::NewGuid().ToString('N').Substring(0,8))
$DeepParent = Join-Path $TestParent ('d' * 65)
$DeepParent = Join-Path $DeepParent ('e' * 65)
[void](New-Item -ItemType Directory -Path $DeepParent -Force)
$Session = $null
try {
    $Session = New-ExportStagingSession -DestinationParent $DeepParent
    $Nested = Join-Path $Session.Root ('category-' + ('c' * 32))
    $Nested = Join-Path $Nested ('folder-' + ('f' * 32))
    [void](New-Item -ItemType Directory -Path $Nested -Force)
    $TextPath = Join-Path $Nested '12345678901_media-test.txt'
    [IO.File]::WriteAllText($TextPath, 'synthetic long-path file')
    $Relative = $TextPath.Substring($Session.Root.Length + 1)
    $Expected = (Get-FileHash -LiteralPath $TextPath -Algorithm SHA256).Hash
    $LongTarget = $Session.FinalRoot + '\' + $Relative
    if ($LongTarget.Length -le 260) { throw 'Long-path test did not exceed MAX_PATH.' }
    $Manifest = New-ExportTransferManifest -Staging $Session
    if (@($Manifest.Batches).Count -ne 1) { throw 'Small export should use one transfer batch.' }
    if ($DeepParent.Length -le 120) { throw 'Destination test must exceed the former UI limit.' }
    $UiAst = @($Functions | Where-Object { $_.Name -eq 'Get-ExportConfiguration' })[0]
    if ($UiAst.Extent.Text -match '\$ExportPath\.Length\s*-gt\s*120') {
        throw 'The obsolete destination path cap is still active in the GUI.'
    }
    # An unexpected file must be rejected before Robocopy sees the subtree.
    $Unexpected = Join-Path $Nested 'unexpected.txt'
    [IO.File]::WriteAllText($Unexpected, 'not in manifest')
    $Rejected = $false
    try { [void](Complete-ExportTransfer -ManifestPath $Session.Manifest) }
    catch {
        if ($_.Exception.Message -notmatch 'Unexpected staged files') { throw }
        $Rejected = $true
    }
    if (-not $Rejected -or [FsKbTransferNative]::Exists($Session.FinalRoot) -or
        -not (Test-Path -LiteralPath $Unexpected)) {
        throw 'Unexpected staged files must be retained without starting transfer.'
    }
    Remove-Item -LiteralPath $Unexpected
    Write-Host 'Long destination selection and unexpected-file rejection: PASS'

    $Result = Complete-ExportTransfer -ManifestPath $Session.Manifest
    if ($Result.VerifiedFiles -ne 1 -or [FsKbTransferNative]::Hash($LongTarget) -ne $Expected) {
        throw 'Long-path transfer did not preserve content.'
    }
    if (Test-Path -LiteralPath $Session.Session) { throw 'Verified staging session was not cleaned.' }
    Write-Host 'Long-path verified Robocopy transfer and staging cleanup: PASS'

    # Force multiple batches and simulate corruption after manifest creation.
    $Session = New-ExportStagingSession -DestinationParent $TestParent
    $One = Join-Path $Session.Root 'a.txt'
    $Two = Join-Path $Session.Root 'b.txt'
    [IO.File]::WriteAllText($One, 'first file')
    [IO.File]::WriteAllText($Two, 'second file')
    $Manifest = New-ExportTransferManifest -Staging $Session -MaximumBytes 12
    if (@($Manifest.Batches).Count -ne 2) { throw 'Expected two bounded batches.' }
    $First = @($Manifest.Batches[0].Files)[0]
    $Second = @($Manifest.Batches[1].Files)[0]
    $FirstPath = Join-Path $Session.Root $First.Relative
    $SecondPath = Join-Path $Session.Root $Second.Relative
    $Original = [IO.File]::ReadAllBytes($SecondPath)
    [IO.File]::WriteAllText($SecondPath, 'unexpected contents')
    $Failed = $false
    try { [void](Complete-ExportTransfer -ManifestPath $Session.Manifest) }
    catch {
        if ($_.Exception.Message -notmatch 'SHA-256 verification failed|staged file changed') { throw }
        $Failed = $true
    }
    if (-not $Failed -or -not (Test-Path -LiteralPath $SecondPath) -or -not (Test-Path -LiteralPath $Session.Manifest)) {
        throw 'Corrupt batch was not retained for recovery.'
    }
    if (Test-Path -LiteralPath $FirstPath) { throw 'Verified first batch should have released staging space.' }
    if ([FsKbTransferNative]::Hash($Session.FinalRoot + '\' + $First.Relative) -ne $First.SHA256) {
        throw 'Previously verified batch was not preserved.'
    }
    [IO.File]::WriteAllBytes($SecondPath, $Original)
    $Result = Complete-ExportTransfer -ManifestPath $Session.Manifest
    if ($Result.VerifiedFiles -ne 2 -or (Test-Path -LiteralPath $Session.Session)) {
        throw 'Transfer-only recovery did not complete.'
    }
    if ([FsKbTransferNative]::Hash($Result.ExportRoot + '\' + $Second.Relative) -ne $Second.SHA256) {
        throw 'Recovered file is not identical to the manifest.'
    }
    if ($LASTEXITCODE -ne 0) { throw 'A successful native copy must not leave a failing PowerShell exit code.' }
    Write-Host 'Bounded transfer, integrity failure retention and transfer-only resume: PASS'
}
finally {
    if ($null -ne $Session -and (Test-Path -LiteralPath $Session.Session)) {
        Remove-Item -LiteralPath $Session.Session -Recurse -Force -ErrorAction SilentlyContinue
    }
    # The runner is disposable; a legacy provider may not remove deep paths.
    Remove-Item -LiteralPath $TestParent -Recurse -Force -ErrorAction SilentlyContinue
}


# Exercise the complete export orchestrator without a tenant or Office.
# Stub only remote reads, progress UI and optional Excel automation.
$IntegrationParent = Join-Path ([IO.Path]::GetTempPath()) ('fs-kb-integration-' + [Guid]::NewGuid().ToString('N').Substring(0,8))
[void](New-Item -ItemType Directory -Path $IntegrationParent)
$Input = Join-Path $IntegrationParent 'inventory.csv'
@('ID;Title;Category;Folder','100001;Example one;Example category;Example folder','100001;Example one;Example category;Example folder','100002;Example two;Example category;Example folder') |
    Set-Content -LiteralPath $Input -Encoding UTF8
$script:MockArticleReads = 0
function Update-ProgressWindow { param($ProgressWindow, $Message) }
function Export-ObjectsToXlsx { param($Rows, $Path, $WorksheetName) return $false }
function Get-FreshservicePagedCollection {
    param($BaseUri, $CollectionProperty, $Headers, $PerPage, $ProgressWindow)
    if ($CollectionProperty -eq 'categories') { return [PSCustomObject]@{ id = 101; name = 'Example category' } }
    if ($CollectionProperty -eq 'folders') {
        return [PSCustomObject]@{ id = 102; name = 'Example folder'; category_id = 101; parent_id = $null; workspace_id = 1 }
    }
    throw 'Unexpected collection request.'
}
function Invoke-FreshserviceGet {
    param($Uri, $Headers)
    $script:MockArticleReads++
    $Id = [long]($Uri.Split('/')[-1])
    if ($Id -eq 100002) { throw 'Synthetic API failure' }
    return [PSCustomObject]@{ article = [PSCustomObject]@{
        id = $Id; title = 'Example one'; folder_id = 102; category_id = 101
        description = '<p>Example article content.</p>'; description_text = 'Example article content.'
        workspace_id = 1; status = 2; article_type = 1
        created_at = '2025-01-01T00:00:00Z'; updated_at = '2025-01-02T00:00:00Z'
    } }
}
try {
    $Config = [PSCustomObject]@{
        Domain = 'example.freshservice.com'; ApiKey = 'synthetic-only'; BasicPassword = 'X'
        ExportPath = $IntegrationParent; SourceMode = 'Manual'; SourceFile = $Input
        OutputFormats = @('HTML','JSON','DOCX','PDF'); DownloadImages = $true
    }
    $Run = Export-FreshserviceKnowledgeBaseFromReport -Configuration $Config -ProgressWindow ([PSCustomObject]@{})
    if ($Run.SourceRowCount -ne 3 -or $Run.UniqueIdCount -ne 2 -or $script:MockArticleReads -ne 2 -or
        $Run.SuccessCount -ne 1 -or $Run.FailureCount -ne 1 -or
        $Run.HtmlSaved -ne 1 -or $Run.JsonSaved -ne 1 -or $Run.DocxSaved -ne 1 -or $Run.PdfSaved -ne 1) {
        throw 'Full export counters or deduplication changed.'
    }
    $Inventory = @(Import-Csv -LiteralPath (Join-Path $Run.ExportRoot 'articles-clean.csv') -Delimiter ';')
    $Success = @($Inventory | Where-Object { $_.ApiResult -eq 'Success' })[0]
    foreach ($Field in @('HtmlFile','JsonFile','DocxFile','PdfFile')) {
        $Relative = $Success.$Field
        if ([string]::IsNullOrWhiteSpace($Relative) -or [IO.Path]::IsPathRooted($Relative) -or
            -not [FsKbTransferNative]::Exists((Join-Path $Run.ExportRoot $Relative))) {
            throw "Final inventory has an invalid relative output path: $Field"
        }
    }
    $Errors = @(Import-Csv -LiteralPath (Join-Path $Run.ExportRoot 'export-errors.csv') -Delimiter ';')
    if ($Errors.Count -ne 1 -or $Errors[0].Level -ne 'ArticleApi') { throw 'API errors were not retained in final export.' }
    if (-not (Test-Path -LiteralPath (Join-Path $Run.ExportRoot 'transfer-receipt.txt')) -or
        -not (Test-Path -LiteralPath $Input)) { throw 'Transfer receipt or original inventory is missing.' }
    Write-Host 'End-to-end mocked export: deduplication, four formats, relative paths and error reporting: PASS'
}
finally {
    Remove-Item -LiteralPath $IntegrationParent -Recurse -Force -ErrorAction SilentlyContinue
}

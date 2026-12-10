# Local OneNote MCP bridge for Windows desktop OneNote.
# Uses the installed OneNote COM API. It can read notebooks, create pages and change
# anything on an existing page (after backing it up); it never deletes whole pages.
$ErrorActionPreference = 'Stop'
# MCP messages are UTF-8. The console defaults to an OEM code page, which would
# corrupt dashes and accented letters in page text.
$script:Utf8 = New-Object System.Text.UTF8Encoding($false)
$script:StdIn = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), $script:Utf8)
$script:StdOut = New-Object System.IO.StreamWriter([Console]::OpenStandardOutput(), $script:Utf8)
$script:App = $null
$script:Namespace = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
# The hierarchy (all notebooks/sections/pages) is cached as plain XML text so repeated
# list/search calls don't make OneNote re-walk every notebook each time.
$script:HierarchyXml = $null
$script:HierarchyFetchedAt = [datetime]::MinValue
$script:HierarchyCacheSeconds = 30
# Upper bound on how many pages find_attachments/read_pdf open per call. Opening every
# page forces OneNote to load every section on its UI thread, which can freeze it.
$script:MaxPagesScanned = 100
$script:MaxPagesRendered = 50
# Pages are copied here before edit_page changes them. Kept out of AppData, which some
# packaged apps redirect to private storage that is removed with the app.
$script:BackupFolder = Join-Path $env:USERPROFILE 'OneNoteBridgeBackups'
$script:BackupDays = 14

# The COM connection is opened lazily within a request and released when the request
# ends (see Close-OneNote in the main loop). Holding it for the life of the bridge kept
# OneNote running hidden, and left a dead connection behind if OneNote was closed.
function Connect-OneNote {
    if ($null -eq $script:App) {
        $script:App = New-Object -ComObject OneNote.Application
    }
}

function Close-OneNote {
    if ($null -ne $script:App) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:App) } catch { }
        $script:App = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

function Get-OneNoteHierarchy {
    $age = ((Get-Date) - $script:HierarchyFetchedAt).TotalSeconds
    if ($null -eq $script:HierarchyXml -or $age -gt $script:HierarchyCacheSeconds) {
        Connect-OneNote
        $xmlText = ''
        $script:App.GetHierarchy('', 4, [ref]$xmlText)
        $script:HierarchyXml = $xmlText
        $script:HierarchyFetchedAt = Get-Date
    }
    return [xml]$script:HierarchyXml
}

# Where a section sits. Sections can be nested in section groups (each student's area in
# a Class Notebook is one), so walk all the way up to the notebook.
function Get-SectionLocation($Section) {
    $names = @()
    $notebook = ''
    $deleted = $false
    $writable = $true
    $shared = $false
    $node = $Section
    while ($null -ne $node -and $node.LocalName -in @('Section', 'SectionGroup', 'Notebook')) {
        $name = $node.GetAttribute('name')
        if ($node.LocalName -eq 'Notebook') { $notebook = $name } else { $names = @($name) + $names }
        # Class Notebook shared areas start with "_" (_Content Library, _Collaboration Space).
        # They are writable unless OneNote marks them read-only for this account.
        if ($name.StartsWith('_')) { $shared = $true }
        foreach ($flag in 'isRecycleBin', 'isInRecycleBin', 'isDeletedPages') {
            if ($node.GetAttribute($flag) -eq 'true') { $deleted = $true }
        }
        foreach ($flag in 'readOnly', 'locked') {
            if ($node.GetAttribute($flag) -eq 'true') { $writable = $false }
        }
        $node = $node.ParentNode
    }
    return [pscustomobject]@{
        notebook = $notebook
        section = $names -join ' / '
        path = (@($notebook) + $names | Where-Object { $_ }) -join ' / '
        deleted = $deleted
        writable = $writable -and -not $deleted
        shared = $shared
    }
}

# All pages except deleted ones.
function Get-PageRows {
    $doc = Get-OneNoteHierarchy
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($section in $doc.SelectNodes('//one:Section', $manager)) {
        $location = Get-SectionLocation $section
        if ($location.deleted) { continue }
        foreach ($page in $section.SelectNodes('one:Page', $manager)) {
            if ($page.GetAttribute('isInRecycleBin') -eq 'true') { continue }
            $rows.Add([pscustomobject]@{
                id = $page.GetAttribute('ID')
                title = $page.GetAttribute('name')
                section = $location.section
                notebook = $location.notebook
                lastModifiedTime = $page.GetAttribute('lastModifiedTime')
            })
        }
    }
    return ,$rows.ToArray()
}

function Get-NotebookRows {
    $pages = Get-PageRows
    $doc = Get-OneNoteHierarchy
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    $rows = @()
    foreach ($notebook in $doc.SelectNodes('//one:Notebook', $manager)) {
        $name = $notebook.GetAttribute('name')
        $rows += [pscustomobject]@{ name = $name; page_count = @($pages | Where-Object { $_.notebook -eq $name }).Count }
    }
    return ,$rows
}

# OneNote stores a text run as inline HTML. Returns it as the same markup create_page and
# edit_page accept, so rewriting a line keeps its formatting.
function ConvertFrom-OneNoteInline([string]$Html) {
    $text = [regex]::Replace($Html, '\r?\n', ' ')
    $text = [regex]::Replace($text, '<br\s*/?>', "`n")
    $mark = [string][char]2   # stands in for "<" and ">" in markers while tags are removed
    # A formatted non-breaking space is still only a space, and back-to-back pieces with the
    # same style are one piece; otherwise their markers pile up (**a****b**).
    $text = $text.Replace('&nbsp;', [string][char]0xA0)
    $twins = [regex]'(?is)<span\b([^>]*)>((?:(?!<span\b|</span>).)*)</span><span\1>'
    while ($twins.IsMatch($text)) { $text = $twins.Replace($text, '<span$1>$2') }
    $innermostSpan = [regex]'(?is)<span\b([^>]*)>((?:(?!<span\b).)*?)</span>'
    $toMarkers = [System.Text.RegularExpressions.MatchEvaluator] {
        param($match)
        $style = $match.Groups[1].Value
        $inner = $match.Groups[2].Value
        $core = $inner.Trim()
        if ($core -eq '') { return $inner }
        if ($style -match 'vertical-align:\s*(super|sub)') {
            $tag = if ($Matches[1] -eq 'super') { 'sup' } else { 'sub' }
            $core = "${mark}$tag$([char]3)$core${mark}/$tag$([char]3)"
        }
        if ($style -match 'text-decoration:[^;''"]*underline') { $core = "__${core}__" }
        if ($style -match 'font-weight:\s*bold') { $core = "**$core**" }
        if ($style -match 'font-style:\s*italic') { $core = "*$core*" }
        if ($style -match 'text-decoration:[^;''"]*line-through') { $core = "~~$core~~" }
        if ($style -match '(?<![-\w])color:\s*(#[0-9a-fA-F]{6}|[a-zA-Z]+)') {
            $color = $Matches[1]
            if ($color -notin @('black', '#000000', 'windowtext', 'automatic', 'inherit')) { $core = "{color:$color}$core{/color}" }
        }
        if ($style -match '(?:mso-highlight|background(?:-color)?):\s*(#[0-9a-fA-F]{6}|[a-zA-Z]+)') {
            $back = $Matches[1]
            if ($back -in @('yellow', '#ffff00')) { $core = "==$core==" }
            elseif ($back -notin @('none', 'white', 'transparent', '#ffffff')) { $core = "{bg:$back}$core{/bg}" }
        }
        $lead = $inner.Substring(0, $inner.Length - $inner.TrimStart().Length)
        $trail = $inner.Substring($inner.TrimEnd().Length)
        return "$lead$core$trail"
    }
    while ($innermostSpan.IsMatch($text)) { $text = $innermostSpan.Replace($text, $toMarkers) }
    $toLink = [System.Text.RegularExpressions.MatchEvaluator] {
        param($match)
        $url = ($match.Groups[1].Value + $match.Groups[2].Value).Replace('(', '%28').Replace(')', '%29').Replace(' ', '%20')
        $label = [regex]::Replace($match.Groups[3].Value, '<[^>]+>', '').Replace('[', '\[').Replace(']', '\]')
        return "[$label]($url)"
    }
    $text = [regex]::Replace($text, '(?is)<a\b[^>]*?href\s*=\s*(?:"([^"]*)"|''([^'']*)'')[^>]*>(.*?)</a>', $toLink)
    $text = [regex]::Replace($text, '<[^>]+>', '')
    $text = $text.Replace($mark, '<').Replace([string][char]3, '>')
    return [System.Net.WebUtility]::HtmlDecode($text)
}

# OneNote moves formatting that covers a whole run (color in particular) out of the text
# onto the run's or the line's style attribute, so it is added back around the markup.
$script:LineStyle = '(?i)(?<![-\w])(color|font-weight|font-style|text-decoration|background(-color)?|mso-highlight)\s*:[^;]*;?'
function Add-StyleMarkers([string]$Value, [string]$Style) {
    $style = @([regex]::Matches($Style, $script:LineStyle) | ForEach-Object { $_.Value.TrimEnd(';') }) -join ';'
    if ($Value.Contains('{color:')) { $style = $style -replace '(?i)(?<![-\w])color\s*:[^;]*;?', '' }
    if (-not $style -or $Value.Trim() -eq '') { return $Value }
    $mark = [string][char]4
    return (ConvertFrom-OneNoteInline "<span style='$style'>$mark</span>").Replace($mark, $Value)
}

function Get-LineMarkup($Line) {
    $value = @($Line.SelectNodes("*[local-name()='T']") | ForEach-Object { Add-StyleMarkers (ConvertFrom-OneNoteInline $_.InnerText) $_.GetAttribute('style') }) -join ''
    return Add-StyleMarkers $value $Line.GetAttribute('style')
}

# Fingerprint of a page's lines (text, order, indentation, bullets) and loose objects,
# used to refuse an edit based on an outdated read. OneNote's lastModifiedTime does not
# reliably advance after a change. Runs are joined per line because moving the cursor
# splits them without changing the text.
function Get-PageRevision($Doc) {
    $parts = @(foreach ($oe in $Doc.SelectNodes("//*[local-name()='OE']")) {
        $depth = $oe.SelectNodes("ancestor::*[local-name()='OE']").Count
        $bullet = $null -ne $oe.SelectSingleNode("*[local-name()='List']")
        $oe.GetAttribute('objectID') + "|$depth|$bullet|$($oe.GetAttribute('style'))|" + (@($oe.SelectNodes("*[local-name()='T']") | ForEach-Object { $_.GetAttribute('style') + $_.InnerText }) -join '')
    })
    $parts += @($Doc.DocumentElement.ChildNodes | Where-Object { $_.GetAttribute('objectID') } | ForEach-Object { $_.GetAttribute('objectID') })
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hash = $sha.ComputeHash($script:Utf8.GetBytes($parts -join "`n")) } finally { $sha.Dispose() }
    return [BitConverter]::ToString($hash).Replace('-', '').Substring(0, 16)
}

# Every line in the page's text boxes, numbered the way edit_page expects.
function Get-PageLines($Doc) {
    $number = 0
    $rows = @(foreach ($oe in $Doc.SelectNodes("/*/*[local-name()='Outline']//*[local-name()='OE']")) {
        $number++
        $runs = @($oe.SelectNodes("*[local-name()='T']"))
        if ($runs.Count -gt 0) {
            $value = Get-LineMarkup $oe
        } else {
            $kind = @($oe.ChildNodes | Where-Object { $_.LocalName -in @('Image', 'Table', 'InsertedFile', 'MediaFile', 'InkDrawing', 'InkWord') }) | Select-Object -First 1
            $value = if ($null -ne $kind) { "[$($kind.LocalName)]" } else { '' }
        }
        [pscustomobject]@{
            n = $number
            level = $oe.SelectNodes("ancestor::*[local-name()='OE']").Count
            bullet = $null -ne $oe.SelectSingleNode("*[local-name()='List']")
            text = $value
        }
    })
    return ,$rows
}

function Get-PageText([string]$PageId, [switch]$WithLines) {
    Connect-OneNote
    $xmlText = ''
    $script:App.GetPageContent($PageId, [ref]$xmlText, 0)
    [xml]$doc = $xmlText
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    # Visit each text node exactly once (a parent line must not repeat its nested lines).
    # Several runs in the same line are joined.
    $lines = New-Object System.Collections.Generic.List[string]
    $previousOwner = $null
    foreach ($node in $doc.SelectNodes('//one:T|//one:OCRText', $manager)) {
        if ($node.LocalName -ne 'T') {
            $lines.Add($node.InnerText)
        } elseif (-not [object]::ReferenceEquals($node.ParentNode, $previousOwner)) {
            $lines.Add((Get-LineMarkup $node.ParentNode))
        }
        $previousOwner = $node.ParentNode
    }
    $text = @($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join "`n"
    $titleRuns = @($doc.SelectNodes('//one:Title//one:T', $manager) | ForEach-Object { ConvertFrom-OneNoteInline $_.InnerText })
    $title = $titleRuns -join ''
    $resources = @()
    foreach ($node in $doc.SelectNodes('//one:InsertedFile|//one:File|//one:Link', $manager)) {
        $attrs = @{}
        foreach ($attribute in $node.Attributes) { $attrs[$attribute.Name] = $attribute.Value }
        if ($node.LocalName -eq 'InsertedFile') {
            $cache = $attrs['pathCache']
            $cacheExists = $false
            if (-not [string]::IsNullOrWhiteSpace($cache)) { $cacheExists = Test-Path -LiteralPath $cache -PathType Leaf }
            $resources += [pscustomobject]@{
            type = $node.LocalName
            attributes = $attrs
            child_text = (@($node.SelectNodes('.//one:T|.//one:FileName|.//one:Path', $manager) | ForEach-Object { $_.InnerText }) -join ' ')
                cache_available = $cacheExists
            }
        } else {
            $resources += [pscustomobject]@{
                type = $node.LocalName
                attributes = $attrs
                child_text = (@($node.SelectNodes('.//one:T|.//one:FileName|.//one:Path', $manager) | ForEach-Object { $_.InnerText }) -join ' ')
            }
        }
    }
    $result = [ordered]@{ id = $PageId; title = $title; revision = Get-PageRevision $doc; text = $text; resources = $resources }
    if ($WithLines) {
        $result.lines = Get-PageLines $doc
        # Images, ink and files placed on the page outside any text box.
        $result.objects = @($doc.DocumentElement.ChildNodes |
            Where-Object { $_.LocalName -in @('Image', 'InkDrawing', 'InsertedFile', 'MediaFile') } |
            ForEach-Object { [pscustomobject]@{ object = $_.GetAttribute('objectID'); type = $_.LocalName } })
    }
    return [pscustomobject]$result
}

function Get-OfficePackageText([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        # Sort slides by number, so slide 10 follows slide 9 rather than slide 1.
        $entries = @($archive.Entries |
            Where-Object { $_.FullName -match '^word/document\.xml$|^ppt/slides/slide\d+\.xml$' } |
            Sort-Object { [int]('0' + ($_.FullName -replace '\D', '')) })
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($entry in $entries) {
            $stream = $entry.Open()
            try {
                $xml = New-Object System.Xml.XmlDocument
                $xml.Load($stream)
                # Visit each run once, grouped by its nearest paragraph, so text boxes are
                # not repeated. Word's "Fallback" element is a second copy of a text box.
                $previousParagraph = $null
                foreach ($run in $xml.SelectNodes("//*[local-name()='t'][not(ancestor::*[local-name()='Fallback'])]")) {
                    $paragraph = $run.SelectSingleNode("ancestor::*[local-name()='p'][1]")
                    if ($null -ne $paragraph -and [object]::ReferenceEquals($paragraph, $previousParagraph)) {
                        $parts[$parts.Count - 1] += $run.InnerText
                    } else {
                        $parts.Add($run.InnerText)
                    }
                    $previousParagraph = $paragraph
                }
            } finally { $stream.Dispose() }
        }
        return (@($parts | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join "`n")
    } finally { $archive.Dispose() }
}

# Prefers pdftotext (installed with Git for Windows); falls back to Python with pypdf.
function Get-PdfText([string]$Path) {
    $outFile = Join-Path $env:TEMP ("onenote-bridge-" + [guid]::NewGuid().ToString('N') + '.txt')
    # Native tools write warnings to stderr; keep them from cutting the call short.
    $ErrorActionPreference = 'Continue'
    try {
        $problems = @()
        $candidates = @((Get-Command pdftotext.exe -ErrorAction SilentlyContinue).Source)
        foreach ($root in $env:ProgramFiles, (Join-Path $env:LOCALAPPDATA 'Programs')) {
            $candidates += Join-Path $root 'Git\mingw64\bin\pdftotext.exe'
        }
        $pdftotext = $candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
        if ($pdftotext) {
            $log = (& $pdftotext -enc UTF-8 $Path $outFile 2>&1 | Out-String).Trim()
            if ($LASTEXITCODE -eq 0) { return [IO.File]::ReadAllText($outFile) }
            $problems += "pdftotext: $log"
        } else {
            $problems += 'pdftotext was not found (it comes with Git for Windows).'
        }
        $python = Get-Command py -ErrorAction SilentlyContinue
        $prefix = @('-3')
        if ($null -eq $python) {
            $python = Get-Command python -ErrorAction SilentlyContinue
            $prefix = @()
        }
        if ($python) {
            $extractor = Join-Path $PSScriptRoot 'extract_pdf.py'
            $log = @(& $python.Source @prefix $extractor $Path $outFile 2>&1 | ForEach-Object { "$_" })
            if ($LASTEXITCODE -eq 0) { return [IO.File]::ReadAllText($outFile) }
            # The last line of a Python traceback names the actual error.
            $problems += "Python: $($log | Select-Object -Last 1)"
        } else {
            $problems += 'Python 3 was not found.'
        }
        throw "PDF text extraction failed. $($problems -join ' ')"
    } finally {
        Remove-Item -LiteralPath $outFile -Force -ErrorAction SilentlyContinue
    }
}

# Renders pages of a scanned PDF to PNG files with the PDF renderer built into Windows.
function Export-PdfPageImages([string]$Path, [string]$CacheName) {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
    $forResult = $asTask | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
    $forAction = $asTask | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
    $await = {
        param($Operation, [type]$Type)
        $task = $forResult.MakeGenericMethod($Type).Invoke($null, @($Operation))
        [void]$task.Wait()
        $task.Result
    }

    $fullPath = (Get-Item -LiteralPath $Path).FullName
    $file = & $await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($fullPath)) ([Windows.Storage.StorageFile])
    $pdf = & $await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $folder = Join-Path $env:TEMP "onenote-bridge-pages-$CacheName-$((Get-Item -LiteralPath $Path).Length)"
    [void](New-Item -ItemType Directory -Force -Path $folder)
    $images = @()
    $count = [Math]::Min([int]$pdf.PageCount, $script:MaxPagesRendered)
    for ($i = 0; $i -lt $count; $i++) {
        $page = $pdf.GetPage($i)
        $memory = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        try {
            $options = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $options.DestinationWidth = 1400
            [void]$forAction.Invoke($null, @($page.RenderToStreamAsync($memory, $options))).Wait()
            $image = Join-Path $folder ('page-{0:d3}.png' -f ($i + 1))
            $source = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($memory.GetInputStreamAt(0))
            $target = [IO.File]::Create($image)
            try { $source.CopyTo($target) } finally { $target.Dispose(); $source.Dispose() }
            $images += $image
        } finally {
            $memory.Dispose()
            $page.Dispose()
        }
    }
    return [pscustomobject]@{ page_count = [int]$pdf.PageCount; images = $images }
}

function Read-OneNoteAttachment([string]$PageId, [string]$AttachmentName) {
    $page = Get-PageText $PageId
    $attachment = @($page.resources | Where-Object {
        $_.type -eq 'InsertedFile' -and (
            [string]$_.attributes['preferredName'] -eq $AttachmentName -or
            [string]$_.attributes['pathSource'] -eq $AttachmentName
        )
    }) | Select-Object -First 1
    if ($null -eq $attachment) { throw "Attachment not found on page: $AttachmentName" }
    $path = [string]$attachment.attributes['pathCache']
    $allowedRoots = @((Join-Path $env:LOCALAPPDATA 'Microsoft\OneNote'), $env:TEMP) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    $resolved = $null
    if (-not [string]::IsNullOrWhiteSpace($path)) { $resolved = (Resolve-Path -LiteralPath $path -ErrorAction SilentlyContinue).Path }
    if ($null -eq $resolved -or -not (Test-Path -LiteralPath $resolved -PathType Leaf)) { throw 'OneNote reports an attachment, but its cached file is not available locally.' }
    $allowed = $false
    foreach ($root in $allowedRoots) {
        $rootPath = [IO.Path]::GetFullPath($root).TrimEnd('\') + '\'
        if ($resolved.StartsWith($rootPath, [StringComparison]::OrdinalIgnoreCase)) { $allowed = $true; break }
    }
    if (-not $allowed) { throw 'The attachment cache path is outside OneNote and temporary cache folders; refusing to read it.' }
    # OneNote stores attachment blobs as .bin files even when the original is a PDF/DOCX.
    # Use the trusted display name from the InsertedFile node to identify the file type.
    $extension = [IO.Path]::GetExtension($AttachmentName).ToLowerInvariant()
    $workingPath = $resolved
    $temporaryCopy = $null
    if ([IO.Path]::GetExtension($resolved).ToLowerInvariant() -ne $extension) {
        # The same attachment reuses one name, so copies of scanned PDFs don't pile up.
        $copyName = 'onenote-bridge-{0}-{1}{2}' -f [IO.Path]::GetFileNameWithoutExtension($resolved), (Get-Item -LiteralPath $resolved -Force).Length, $extension
        $temporaryCopy = Join-Path $env:TEMP $copyName
        # Replace any earlier copy first: it can be read-only, like OneNote's cache files.
        if (Test-Path -LiteralPath $temporaryCopy) { Remove-Item -LiteralPath $temporaryCopy -Force }
        Copy-Item -LiteralPath $resolved -Destination $temporaryCopy
        $workingPath = $temporaryCopy
    }
    $keepTemporaryPdf = $false
    try {
    if ($extension -in @('.docx', '.pptx')) {
        $body = Get-OfficePackageText $workingPath
    } elseif ($extension -eq '.txt') {
        # Reads UTF-8 by default. (Get-Content assumes the ANSI code page and returns a
        # string that serializes to JSON as an object.)
        $body = [IO.File]::ReadAllText($workingPath)
    } elseif ($extension -eq '.pdf') {
        $body = Get-PdfText $workingPath
    } else {
        throw "Unsupported attachment format: $extension"
    }
    $hasText = -not [string]::IsNullOrWhiteSpace([string]$body)
    if ($extension -eq '.pdf' -and -not $hasText -and $null -ne $temporaryCopy) { $keepTemporaryPdf = $true }
    $sourcePath = $resolved
    if ($keepTemporaryPdf) { $sourcePath = $workingPath }
    $status = 'text_extracted'
    if (-not $hasText) { $status = 'no_text_layer' }
    $result = [ordered]@{ page_id=$PageId; name=$AttachmentName; format=$extension; text=$body; extraction_status=$status; visual_read_path=$sourcePath }
    if ($extension -eq '.pdf' -and -not $hasText) {
        try {
            $rendered = Export-PdfPageImages $workingPath ([IO.Path]::GetFileNameWithoutExtension($resolved))
            $result.page_count = $rendered.page_count
            $result.page_images = @($rendered.images)
            $result.note = "Scanned PDF with no text layer. Open the page_images files to read it ($(@($rendered.images).Count) of $($rendered.page_count) pages rendered)."
        } catch {
            $result.note = "Scanned PDF with no text layer, and its pages could not be rendered: $($_.Exception.Message)"
        }
    }
    return [pscustomobject]$result
    } finally {
        if (-not $keepTemporaryPdf -and $null -ne $temporaryCopy -and (Test-Path -LiteralPath $temporaryCopy)) {
            Remove-Item -LiteralPath $temporaryCopy -Force -ErrorAction SilentlyContinue
        }
    }
}

function Find-OneNoteAttachments([string]$Query) {
    $found = @()
    # Get-PageRows already returns an array (via the unary comma); don't wrap it in @().
    $rows = Get-PageRows
    $hasQuery = -not [string]::IsNullOrWhiteSpace($Query)
    # Pages whose title/section/notebook match come first, then the most recently
    # modified pages; only the first $script:MaxPagesScanned are opened.
    $locationRows = @()
    $otherRows = @()
    # Escape so characters such as [ ] in a query are matched literally.
    $pattern = '*' + [System.Management.Automation.WildcardPattern]::Escape($Query) + '*'
    $pagesFailed = 0
    foreach ($row in $rows) {
        if ($hasQuery -and ($row.title -like $pattern -or $row.section -like $pattern -or $row.notebook -like $pattern)) {
            $locationRows += $row
        } else {
            $otherRows += $row
        }
    }
    $ordered = @($locationRows) + @($otherRows | Sort-Object lastModifiedTime -Descending)
    $toScan = @($ordered | Select-Object -First $script:MaxPagesScanned)
    foreach ($row in $toScan) {
        $pageMatches = (-not $hasQuery) -or
            $row.title -like $pattern -or $row.section -like $pattern -or $row.notebook -like $pattern
        # One page that cannot be opened (still syncing, locked) must not fail the search.
        try { $page = Get-PageText $row.id } catch { $pagesFailed++; continue }
        foreach ($resource in $page.resources) {
            if ($resource.type -ne 'InsertedFile') { continue }
            $name = [string]$resource.attributes['preferredName']
            if ([string]::IsNullOrWhiteSpace($name)) { $name = [IO.Path]::GetFileName([string]$resource.attributes['pathSource']) }
            $nameMatches = (-not $hasQuery) -or $name -like $pattern
            if ($pageMatches -or $nameMatches) {
                $found += [pscustomobject]@{
                    page_id = $row.id
                    page_title = $row.title
                    section = $row.section
                    notebook = $row.notebook
                    name = $name
                    format = [IO.Path]::GetExtension($name).ToLowerInvariant()
                    cache_available = [bool]$resource.cache_available
                }
            }
        }
    }
    $notScanned = $rows.Count - $toScan.Count
    $note = ''
    if ($notScanned -gt 0) {
        $note = "Only the $($toScan.Count) best-matching or most recently modified pages were opened; $notScanned older pages were skipped. Use a query that matches the page title, section, or notebook to reach older pages."
    }
    if ($pagesFailed -gt 0) { $note = "$note $pagesFailed page(s) could not be opened.".Trim() }
    return [pscustomobject]@{
        matches = @($found)
        pages_scanned = $toScan.Count
        pages_not_scanned = $notScanned
        note = $note
    }
}

function Read-OneNotePdf([string]$Query, [string]$AttachmentName) {
    $search = Find-OneNoteAttachments $Query
    $found = @($search.matches | Where-Object {
        $_.format -eq '.pdf' -and $_.name -ieq $AttachmentName
    })
    if ($found.Count -eq 0) {
        $hint = 'Use find_attachments to see available names.'
        if ($search.pages_not_scanned -gt 0) { $hint = "$($search.note) $hint" }
        throw "No PDF named '$AttachmentName' matched the page search '$Query'. $hint"
    }
    if ($found.Count -gt 1) {
        $locations = @($found | ForEach-Object { "'$($_.name)' on '$($_.page_title)' ($($_.notebook) / $($_.section))" }) -join '; '
        throw "More than one matching PDF was found. Narrow page_query. Matches: $locations"
    }
    return Read-OneNoteAttachment $found[0].page_id $found[0].name
}

function Get-SectionRows {
    $doc = Get-OneNoteHierarchy
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    $rows = @()
    foreach ($section in $doc.SelectNodes('//one:Section', $manager)) {
        $location = Get-SectionLocation $section
        $rows += [pscustomobject]@{
            id = $section.GetAttribute('ID')
            path = $location.path
            writable = $location.writable
            shared = $location.shared
        }
    }
    return ,$rows
}

# Turns one line of note markup into the inline HTML OneNote accepts inside a text run.
# ==highlight== {bg:#00ff00}other highlight{/bg} {color:red}text{/color} **bold** *italic*
# __underline__ ~~strikethrough~~ <sup>x</sup> <sub>x</sub> [text](https://...)
# A backslash keeps a marker character literal, e.g. \*not italic\*.
function ConvertTo-OneNoteInline([string]$Text) {
    # Finished pieces are set aside so later rules cannot alter them (a URL with "__").
    $pieces = New-Object System.Collections.Generic.List[string]
    $slot = [string][char]1
    $toLink = [System.Text.RegularExpressions.MatchEvaluator] {
        param($match)
        $url = $match.Groups[2].Value.Replace('&', '&amp;').Replace('"', '%22').Replace('<', '%3C').Replace('>', '%3E')
        $label = ConvertTo-OneNoteInline $match.Groups[1].Value
        $pieces.Add("<a href=`"$url`">$label</a>")
        return "$slot$($pieces.Count - 1)$slot"
    }
    $toLiteral = [System.Text.RegularExpressions.MatchEvaluator] {
        param($match)
        $pieces.Add($match.Groups[1].Value)
        return "$slot$($pieces.Count - 1)$slot"
    }
    $work = [regex]::Replace($Text, '(?<!\\)\[((?:\\.|[^\[\]\\])+)\]\(((?:https?|mailto|onenote):[^()\s]*)\)', $toLink)
    $work = [regex]::Replace($work, '\\([*_~=\[\]{}])', $toLiteral)
    $html = $work.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')

    $color = '(#[0-9a-fA-F]{6}|[a-zA-Z]+)'
    # A marker must touch its text, so "a == b and c == d" is left alone.
    $rules = @(
        @('==(?=\S)(.+?)(?<=\S)==', '<span style="background:yellow;mso-highlight:yellow">$1</span>'),
        @("\{bg:$color\}(.+?)\{/bg\}", '<span style="background:$1;mso-highlight:$1">$2</span>'),
        @("\{color:$color\}(.+?)\{/color\}", '<span style="color:$1">$2</span>'),
        @('&lt;sup&gt;(.+?)&lt;/sup&gt;', '<span style="vertical-align:super">$1</span>'),
        @('&lt;sub&gt;(.+?)&lt;/sub&gt;', '<span style="vertical-align:sub">$1</span>'),
        @('\*\*\*(?=[^\s*])(.+?)(?<=[^\s*])\*\*\*', '<span style="font-weight:bold;font-style:italic">$1</span>'),
        @('\*\*(?=\S)(.+?)(?<=\S)\*\*', '<span style="font-weight:bold">$1</span>'),
        @('__(?=\S)(.+?)(?<=\S)__', '<span style="text-decoration:underline">$1</span>'),
        @('~~(?=\S)(.+?)(?<=\S)~~', '<span style="text-decoration:line-through">$1</span>'),
        # Not inside a word, so 2*3*4 and *args stay as typed.
        @('(?<![\w*])\*(?=[^\s*])(.+?)(?<=[^\s*])\*(?![\w*])', '<span style="font-style:italic">$1</span>')
    )
    foreach ($rule in $rules) { $html = [regex]::Replace($html, $rule[0], $rule[1]) }
    for ($i = $pieces.Count - 1; $i -ge 0; $i--) { $html = $html.Replace("$slot$i$slot", $pieces[$i]) }
    return $html
}

function Add-OneNoteElement($Parent, [string]$Name) {
    $child = $Parent.OwnerDocument.CreateElement('one', $Name, $script:Namespace)
    [void]$Parent.AppendChild($child)
    return $child
}

function Add-OneNoteLine($Container, [string]$Html, [bool]$Bullet) {
    $oe = Add-OneNoteElement $Container 'OE'
    if ($Bullet) {
        $list = Add-OneNoteElement $oe 'List'
        $mark = Add-OneNoteElement $list 'Bullet'
        $mark.SetAttribute('bullet', '2')
    }
    $run = Add-OneNoteElement $oe 'T'
    [void]$run.AppendChild($oe.OwnerDocument.CreateCDataSection($Html))
    return $oe
}

# Puts a picture from a file on this computer into a line.
function Add-OneNoteImage($Line, [string]$Path) {
    # Local drive paths only, so adding a picture never reaches out to the network.
    if ($Path -notmatch '^[A-Za-z]:[\\/]' -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Image not found. Give the full path of a file on this computer: $Path"
    }
    Add-Type -AssemblyName System.Drawing
    $bytes = [IO.File]::ReadAllBytes($Path)
    $source = New-Object IO.MemoryStream(, $bytes)
    try { $picture = [Drawing.Image]::FromStream($source) } catch { throw "Not a picture OneNote can take: $Path" }
    try {
        $format = 'png'
        if ($picture.RawFormat.Guid -eq [Drawing.Imaging.ImageFormat]::Jpeg.Guid) {
            $format = 'jpg'
        } elseif ($picture.RawFormat.Guid -ne [Drawing.Imaging.ImageFormat]::Png.Guid) {
            $converted = New-Object IO.MemoryStream
            $picture.Save($converted, [Drawing.Imaging.ImageFormat]::Png)
            $bytes = $converted.ToArray()
        }
        # Pixels to points, shrunk to fit the width of a normal text box.
        $width = $picture.Width * 0.75
        $height = $picture.Height * 0.75
        if ($width -gt 500) { $height = $height * 500 / $width; $width = 500 }
    } finally { $picture.Dispose(); $source.Dispose() }
    $image = Add-OneNoteElement $Line 'Image'
    $image.SetAttribute('format', $format)
    $size = Add-OneNoteElement $image 'Size'
    $size.SetAttribute('width', $width.ToString([Globalization.CultureInfo]::InvariantCulture))
    $size.SetAttribute('height', $height.ToString([Globalization.CultureInfo]::InvariantCulture))
    $size.SetAttribute('isSetByUser', 'true')
    $data = Add-OneNoteElement $image 'Data'
    $data.InnerText = [Convert]::ToBase64String($bytes)
}

# Builds a table from "| a | b |" rows. A "|---|---|" second row marks a header row.
function Add-OneNoteTable($Container, [string[]]$Rows) {
    $cells = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Rows) {
        $inner = $row.Trim()
        $inner = $inner.Substring(1, $inner.Length - 2)
        $cells.Add(@([regex]::Split($inner, '(?<!\\)\|') | ForEach-Object { $_.Trim().Replace('\|', '|') }))
    }
    $header = $false
    if ($cells.Count -gt 1 -and @($cells[1] | Where-Object { $_ -notmatch '^:?-+:?$' }).Count -eq 0) {
        $header = $true
        $cells.RemoveAt(1)
    }
    $columnCount = ($cells | ForEach-Object { @($_).Count } | Measure-Object -Maximum).Maximum
    $oe = Add-OneNoteElement $Container 'OE'
    $table = Add-OneNoteElement $oe 'Table'
    $table.SetAttribute('bordersVisible', 'true')
    if ($header) { $table.SetAttribute('hasHeaderRow', 'true') }
    $columns = Add-OneNoteElement $table 'Columns'
    for ($c = 0; $c -lt $columnCount; $c++) {
        $column = Add-OneNoteElement $columns 'Column'
        $column.SetAttribute('index', "$c")
        $column.SetAttribute('width', '120')
    }
    foreach ($values in $cells) {
        $rowElement = Add-OneNoteElement $table 'Row'
        for ($c = 0; $c -lt $columnCount; $c++) {
            $cell = Add-OneNoteElement $rowElement 'Cell'
            $children = Add-OneNoteElement $cell 'OEChildren'
            $value = if ($c -lt @($values).Count) { @($values)[$c] } else { '' }
            [void](Add-OneNoteLine $children (ConvertTo-OneNoteInline $value) $false)
        }
    }
    return $oe
}

# Content markup: "## Heading", "- bullet" (two spaces per nesting level), "| a | b |"
# table rows, "![](C:\path\picture.png)" pictures; other lines are plain paragraphs.
# Inline formatting is described at ConvertTo-OneNoteInline.
function Add-OneNoteContent($Body, [string]$Content) {
    $lastAtLevel = @{}
    $deepest = -1
    $written = 0
    $source = @($Content -split "`r?`n")
    $rowPattern = '^\s*\|.*\|\s*$'
    $imagePattern = '^!\[[^\]]*\]\((.+)\)\s*$'

    for ($i = 0; $i -lt $source.Count; $i++) {
        $line = $source[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -match '^##\s+(.*)$') {
            if ($written -gt 0) { [void](Add-OneNoteLine $Body '' $false) }
            [void](Add-OneNoteLine $Body (ConvertTo-OneNoteInline "**$($Matches[1])**") $false)
            $lastAtLevel = @{}
            $deepest = -1
            $written++
            continue
        }

        $indent = $line.Length - $line.TrimStart().Length
        $text = $line.TrimStart()
        $bullet = $text.StartsWith('- ')
        if ($bullet) { $text = $text.Substring(2) }
        $isTable = -not $bullet -and $line -match $rowPattern
        $isImage = $text -match $imagePattern
        $imagePath = if ($isImage) { $Matches[1] } else { '' }

        # Bullets nest by indentation; an indented table or picture sits under a bullet.
        $level = 0
        if ($bullet -or $isTable -or $isImage) { $level = [Math]::Min([int][Math]::Floor($indent / 2), $deepest + 1) }
        $container = $Body
        if ($level -gt 0) {
            $parent = $lastAtLevel[$level - 1]
            $container = $parent.SelectSingleNode("*[local-name()='OEChildren']")
            if ($null -eq $container) { $container = Add-OneNoteElement $parent 'OEChildren' }
        }

        if ($isTable) {
            $rows = @($line)
            while ($i + 1 -lt $source.Count -and $source[$i + 1] -match $rowPattern) { $i++; $rows += $source[$i] }
            $added = Add-OneNoteTable $container $rows
        } elseif ($isImage) {
            $added = Add-OneNoteElement $container 'OE'
            if ($bullet) { Set-LineBullet $added $true }
            Add-OneNoteImage $added $imagePath
        } else {
            $value = if ($bullet) { $text } else { $line }
            $added = Add-OneNoteLine $container (ConvertTo-OneNoteInline $value) $bullet
        }

        if ($bullet) {
            $lastAtLevel[$level] = $added
            $deepest = $level
        } elseif (-not $isTable -and -not $isImage) {
            $lastAtLevel = @{}
            $deepest = -1
        }
        $written++
    }
}

function New-OneNotePage([string]$SectionId, [string]$Title, [string]$Content) {
    if ([string]::IsNullOrWhiteSpace($Title)) { throw 'title is required.' }
    if ([string]::IsNullOrWhiteSpace($Content)) { throw 'content is required.' }
    $script:HierarchyXml = $null
    $sections = Get-SectionRows
    $section = @($sections | Where-Object { $_.id -eq $SectionId }) | Select-Object -First 1
    if ($null -eq $section) { throw 'Section not found. Use list_sections to get a section_id.' }
    if (-not $section.writable) { throw "Refusing to write to a read-only, locked or deleted section: $($section.path)" }
    $pages = Get-OneNoteHierarchy
    $manager = New-Object System.Xml.XmlNamespaceManager($pages.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    foreach ($page in $pages.SelectNodes('//one:Page', $manager)) {
        if ($page.ParentNode.GetAttribute('ID') -eq $SectionId -and $page.GetAttribute('name') -eq $Title -and
            $page.GetAttribute('isInRecycleBin') -ne 'true') {
            throw "A page titled '$Title' already exists in $($section.path). Choose another title."
        }
    }

    $pageId = ''
    $script:App.CreateNewPage($SectionId, [ref]$pageId, 0)
    try {
        $doc = New-Object System.Xml.XmlDocument
        $root = $doc.CreateElement('one', 'Page', $script:Namespace)
        [void]$doc.AppendChild($root)
        $root.SetAttribute('ID', $pageId)
        $titleElement = Add-OneNoteElement $root 'Title'
        [void](Add-OneNoteLine $titleElement (ConvertTo-OneNoteInline $Title) $false)
        $outline = Add-OneNoteElement $root 'Outline'
        $position = Add-OneNoteElement $outline 'Position'
        $position.SetAttribute('x', '36.0')
        $position.SetAttribute('y', '86.4')
        $size = Add-OneNoteElement $outline 'Size'
        $size.SetAttribute('width', '560.0')
        $size.SetAttribute('height', '20.0')
        $size.SetAttribute('isSetByUser', 'true')
        $body = Add-OneNoteElement $outline 'OEChildren'

        Add-OneNoteContent $body $Content
        $script:App.UpdatePageContent($doc.OuterXml)
    } catch {
        # Remove only the blank page created above (it goes to the notebook recycle bin).
        try { $script:App.DeleteHierarchy($pageId) } catch { }
        throw
    }
    $script:HierarchyXml = $null
    try { $script:App.SyncHierarchy($pageId) } catch { }
    return [pscustomobject]@{ page_id = $pageId; title = $Title; section = $section.path; shared = $section.shared }
}

# ---- Backups ----------------------------------------------------------------------

# Deletes the bridge's own backups once they are older than $script:BackupDays. Only
# names that start with a backup timestamp are touched.
function Remove-OldBackups {
    if (-not (Test-Path -LiteralPath $script:BackupFolder)) { return }
    $cutoff = (Get-Date).AddDays(-$script:BackupDays)
    foreach ($item in @(Get-ChildItem -LiteralPath $script:BackupFolder -Force)) {
        if ($item.Name -notmatch '^(\d{8}-\d{6})-\d{3}-') { continue }
        try {
            $taken = [datetime]::ParseExact($Matches[1], 'yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture)
            if ($taken -lt $cutoff) { Remove-Item -LiteralPath $item.FullName -Recurse -Force }
        } catch { }
    }
}

# Saves the page XML (with images and ink) and copies of its attached files. Returns the
# folder and the IDs of anything that could not be saved, which must not be deleted.
function Save-PageBackup([string]$PageId, [string]$SectionId, [string]$Revision) {
    $xmlText = ''
    $script:App.GetPageContent($PageId, [ref]$xmlText, 1)
    [xml]$full = $xmlText
    if ((Get-PageRevision $full) -ne $Revision) { throw 'The page changed since it was read. Call read_page again; nothing was saved.' }
    $title = $full.DocumentElement.GetAttribute('name')
    $safeName = $title -replace '[^\w\- ]', '_'
    if ($safeName.Length -gt 50) { $safeName = $safeName.Substring(0, 50) }
    $name = '{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss-fff'), $safeName.Trim()
    $folder = Join-Path $script:BackupFolder $name
    [void](New-Item -ItemType Directory -Force -Path $folder)
    [IO.File]::WriteAllText((Join-Path $folder 'page.xml'), $xmlText, $script:Utf8)

    $unsaved = @()
    $files = @()
    $index = 0
    foreach ($node in @($full.SelectNodes("//*[local-name()='InsertedFile' or local-name()='MediaFile']"))) {
        $cache = $node.GetAttribute('pathCache')
        if ($cache -and (Test-Path -LiteralPath $cache -PathType Leaf)) {
            $fileName = $node.GetAttribute('preferredName') -replace '[\\/:*?"<>|]', '_'
            if (-not $fileName) { $fileName = 'attachment.bin' }
            $relative = "files\$index\$fileName"
            [void](New-Item -ItemType Directory -Force -Path (Join-Path $folder "files\$index"))
            Copy-Item -LiteralPath $cache -Destination (Join-Path $folder $relative)
            $files += @{ index = $index; file = $relative }
        } else {
            $unsaved += $node.SelectSingleNode('ancestor-or-self::*[@objectID][1]').GetAttribute('objectID')
        }
        $index++
    }
    foreach ($node in @($full.SelectNodes("//*[local-name()='Image' or local-name()='InkDrawing' or local-name()='InkWord']"))) {
        if ($null -eq $node.SelectSingleNode("*[local-name()='Data']")) {
            $unsaved += $node.SelectSingleNode('ancestor-or-self::*[@objectID][1]').GetAttribute('objectID')
        }
    }
    $meta = @{ page_id = $PageId; section_id = $SectionId; title = $title; files = @($files) }
    [IO.File]::WriteAllText((Join-Path $folder 'meta.json'), (ConvertTo-Json -InputObject $meta -Depth 5), $script:Utf8)
    return [pscustomobject]@{ name = $name; path = $folder; unsaved = @($unsaved) }
}

function Get-BackupRows {
    $rows = @()
    if (Test-Path -LiteralPath $script:BackupFolder) {
        foreach ($folder in @(Get-ChildItem -LiteralPath $script:BackupFolder -Directory | Sort-Object Name -Descending)) {
            $metaPath = Join-Path $folder.FullName 'meta.json'
            if (-not (Test-Path -LiteralPath $metaPath)) { continue }
            $meta = [IO.File]::ReadAllText($metaPath) | ConvertFrom-Json
            $rows += [pscustomobject]@{ backup = $folder.Name; title = $meta.title; page_id = $meta.page_id }
        }
    }
    return ,$rows
}

# Puts a backup into a new page next to the original, so restoring overwrites nothing.
function Restore-PageBackup([string]$Name) {
    if ($Name -notmatch '^\d{8}-\d{6}-\d{3}-[\w\- ]*$') { throw 'Not a backup name. Use list_backups.' }
    $folder = Join-Path $script:BackupFolder $Name
    $metaPath = Join-Path $folder 'meta.json'
    if (-not (Test-Path -LiteralPath $metaPath)) { throw 'Backup not found. Use list_backups.' }
    $meta = [IO.File]::ReadAllText($metaPath) | ConvertFrom-Json
    $script:HierarchyXml = $null
    $sections = Get-SectionRows
    $section = @($sections | Where-Object { $_.id -eq $meta.section_id }) | Select-Object -First 1
    if ($null -eq $section -or -not $section.writable) { throw 'The section this page came from is missing or read-only.' }

    [xml]$doc = [IO.File]::ReadAllText((Join-Path $folder 'page.xml'))
    $fileNodes = @($doc.SelectNodes("//*[local-name()='InsertedFile' or local-name()='MediaFile']"))
    foreach ($entry in @($meta.files)) {
        if ($null -eq $entry) { continue }
        $node = $fileNodes[[int]$entry.index]
        $node.RemoveAttribute('pathCache')
        $node.SetAttribute('pathSource', (Join-Path $folder $entry.file))
    }
    foreach ($node in @($doc.SelectNodes("//*[local-name()='CallbackID']"))) { [void]$node.ParentNode.RemoveChild($node) }
    foreach ($node in @($doc.SelectNodes('//*'))) {
        foreach ($attribute in 'objectID', 'lastModifiedTime', 'creationTime', 'selected', 'isCurrentlyViewed', 'author', 'authorInitials', 'authorResolutionID', 'lastModifiedBy', 'lastModifiedByInitials', 'lastModifiedByResolutionID') {
            $node.RemoveAttribute($attribute)
        }
    }
    $titleRun = @($doc.SelectNodes("/*/*[local-name()='Title']//*[local-name()='T']")) | Select-Object -Last 1
    if ($null -ne $titleRun) {
        $html = $titleRun.InnerText + ' (restored)'
        $titleRun.RemoveAll()
        [void]$titleRun.AppendChild($doc.CreateCDataSection($html))
    }
    $doc.DocumentElement.RemoveAttribute('name')

    Connect-OneNote
    $pageId = ''
    $script:App.CreateNewPage($meta.section_id, [ref]$pageId, 0)
    try {
        $doc.DocumentElement.SetAttribute('ID', $pageId)
        $script:App.UpdatePageContent($doc.OuterXml)
    } catch {
        # Remove only the blank page created above.
        try { $script:App.DeleteHierarchy($pageId) } catch { }
        throw
    }
    $script:HierarchyXml = $null
    try { $script:App.SyncHierarchy($pageId) } catch { }
    return [pscustomobject]@{ page_id = $pageId; section = $section.path; restored_from = $Name }
}

# ---- Editing ----------------------------------------------------------------------

function Set-RunHtml($Element, [string]$Html) {
    $runs = @($Element.SelectNodes("*[local-name()='T']"))
    $runs[0].RemoveAll()
    [void]$runs[0].AppendChild($Element.OwnerDocument.CreateCDataSection($Html))
    foreach ($extra in @($runs | Select-Object -Skip 1)) { [void]$Element.RemoveChild($extra) }
}

function Set-LineBullet($Line, [bool]$Bullet) {
    $list = $Line.SelectSingleNode("*[local-name()='List']")
    if ($null -ne $list) { [void]$Line.RemoveChild($list) }
    if (-not $Bullet) {
        # OneNote keeps the bullet on a line it already knows, so write it as a new line.
        $Line.RemoveAttribute('objectID')
        return
    }
    $list = $Line.OwnerDocument.CreateElement('one', 'List', $script:Namespace)
    $mark = Add-OneNoteElement $list 'Bullet'
    $mark.SetAttribute('bullet', '2')
    # The schema puts List after tags and metadata but before the line's content.
    $content = @($Line.ChildNodes | Where-Object { $_.LocalName -notin @('MediaIndex', 'Tag', 'OutlookTask', 'Meta') }) | Select-Object -First 1
    [void]$Line.InsertBefore($list, $content)
}

# Takes a line (with everything indented under it) out of the page.
function Remove-LineElement($Line) {
    $parent = $Line.ParentNode
    [void]$parent.RemoveChild($Line)
    if ($null -eq $parent.SelectSingleNode("*[local-name()='OE']")) {
        $owner = $parent.ParentNode
        if ($owner.LocalName -eq 'OE') { [void]$owner.RemoveChild($parent) }
        elseif ($owner.LocalName -eq 'Cell') { [void](Add-OneNoteLine $parent '' $false) }
    }
}

# Places lines before, after or indented under another line, keeping their order.
function Add-LinesAt($Lines, [string]$Where, $Anchor) {
    if ($Where -eq 'under') {
        $container = $Anchor.SelectSingleNode("*[local-name()='OEChildren']")
        if ($null -eq $container) { $container = Add-OneNoteElement $Anchor 'OEChildren' }
        foreach ($line in $Lines) { [void]$container.AppendChild($line) }
    } elseif ($Where -eq 'before') {
        foreach ($line in $Lines) { [void]$Anchor.ParentNode.InsertBefore($line, $Anchor) }
    } else {
        $previous = $Anchor
        foreach ($line in $Lines) { [void]$previous.ParentNode.InsertAfter($line, $previous); $previous = $line }
    }
}

# Applies a list of operations to one page. Line numbers are the ones read_page returned;
# they keep pointing at the same lines while the operations run. Nothing is saved unless
# every operation is valid and the page has been backed up.
function Edit-OneNotePage([string]$PageId, [string]$Revision, $Operations) {
    if ([string]::IsNullOrWhiteSpace($Revision)) { throw 'revision is required. Take it from read_page.' }
    $Operations = @($Operations | Where-Object { $null -ne $_ })
    if ($Operations.Count -eq 0) { throw 'operations is required.' }

    $script:HierarchyXml = $null
    $hierarchy = Get-OneNoteHierarchy
    $pageNode = $hierarchy.SelectNodes("//*[local-name()='Page']") | Where-Object { $_.GetAttribute('ID') -eq $PageId } | Select-Object -First 1
    if ($null -eq $pageNode) { throw 'Page not found. Use search_pages to get a page_id.' }
    $location = Get-SectionLocation $pageNode.ParentNode
    if (-not $location.writable -or $pageNode.GetAttribute('isInRecycleBin') -eq 'true') {
        throw "Refusing to edit a page in a read-only, locked or deleted section: $($location.path)"
    }
    $sectionId = $pageNode.ParentNode.GetAttribute('ID')

    Connect-OneNote
    $xmlText = ''
    $script:App.GetPageContent($PageId, [ref]$xmlText, 0)
    [xml]$doc = $xmlText
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    if ((Get-PageRevision $doc) -ne $Revision) { throw 'The page changed since it was read. Call read_page again; nothing was saved.' }

    $lines = @($doc.SelectNodes('/one:Page/one:Outline//one:OE', $manager))
    $outlines = @($doc.SelectNodes('/one:Page/one:Outline', $manager))
    $changed = @{}
    $removedIds = @()
    $dropObjects = @()
    $warnings = @()
    $titleChanged = $false

    function Get-Line($Number) {
        $index = [int]$Number
        if ($index -lt 1 -or $index -gt $lines.Count) { throw "There is no line $Number. Lines run from 1 to $($lines.Count)." }
        $line = $lines[$index - 1]
        if ($null -eq $line.SelectSingleNode('ancestor::one:Outline', $manager)) { throw "Line $Number was already deleted by an earlier operation." }
        return $line
    }
    function Get-Anchor($Operation) {
        $given = @('before', 'after', 'under' | Where-Object { $null -ne $Operation.$_ })
        if ($given.Count -gt 1) { throw 'Use only one of before, after or under.' }
        if ($given.Count -eq 0) { return $null }
        return [pscustomobject]@{ where = $given[0]; line = Get-Line $Operation.($given[0]) }
    }
    function Set-Changed($Element) {
        $outline = $Element.SelectSingleNode('ancestor-or-self::one:Outline', $manager)
        $changed[$outline.GetAttribute('objectID')] = $outline
    }

    foreach ($operation in $Operations) {
        switch ([string]$operation.op) {
            'replace' {
                $line = Get-Line $operation.line
                if ($null -eq $operation.text -and $null -eq $operation.bullet) { throw 'replace needs text or bullet.' }
                if ($null -ne $operation.text) {
                    if ([string]$operation.text -match '[\r\n]') { throw 'replace text must be a single line. Use insert to add lines.' }
                    $runs = @($line.SelectNodes('one:T', $manager))
                    if ($runs.Count -eq 0) { throw "Line $($operation.line) is not text (image, table or file)." }
                    $raw = @($runs | ForEach-Object { $_.InnerText }) -join ''
                    if ($raw -match '(?i)font-family|font-size') {
                        $warnings += "Line $($operation.line) lost a custom font or size; the backup has the original."
                    }
                    Set-RunHtml $line (ConvertTo-OneNoteInline ([string]$operation.text))
                    if ($line.GetAttribute('style') -match $script:LineStyle) {
                        # The new markup decides the formatting. OneNote keeps old line
                        # formatting on a line it already knows, so write it as a new one.
                        $line.SetAttribute('style', ($line.GetAttribute('style') -replace $script:LineStyle, ''))
                        $line.RemoveAttribute('objectID')
                    }
                }
                if ($null -ne $operation.bullet) { Set-LineBullet $line ([bool]$operation.bullet) }
                Set-Changed $line
            }
            'delete' {
                if ($operation.object) {
                    $object = @($doc.DocumentElement.ChildNodes | Where-Object { $_.LocalName -ne 'Outline' -and $_.GetAttribute('objectID') -eq [string]$operation.object }) | Select-Object -First 1
                    if ($null -eq $object) { throw "No such object on this page: $($operation.object)" }
                    $removedIds += [string]$operation.object
                    $dropObjects += [string]$operation.object
                } else {
                    $line = Get-Line $operation.line
                    Set-Changed $line
                    $removedIds += @($line.SelectNodes('descendant-or-self::*[@objectID]') | ForEach-Object { $_.GetAttribute('objectID') })
                    Remove-LineElement $line
                }
            }
            'move' {
                $line = Get-Line $operation.line
                $anchor = Get-Anchor $operation
                if ($null -eq $anchor) { throw 'move needs before, after or under.' }
                $step = $anchor.line
                while ($null -ne $step) {
                    if ([object]::ReferenceEquals($step, $line)) { throw 'A line cannot be moved next to or under itself or its own sub-lines.' }
                    $step = $step.ParentNode
                }
                $from = $line.SelectSingleNode('ancestor::one:Outline', $manager)
                $to = $anchor.line.SelectSingleNode('ancestor::one:Outline', $manager)
                Set-Changed $line
                Set-Changed $anchor.line
                Remove-LineElement $line
                # Moving between text boxes: OneNote assigns new IDs in the destination.
                if (-not [object]::ReferenceEquals($from, $to)) {
                    foreach ($node in @($line.SelectNodes('descendant-or-self::*[@objectID]'))) { $node.RemoveAttribute('objectID') }
                }
                Add-LinesAt @($line) $anchor.where $anchor.line
            }
            'insert' {
                if ($null -eq $operation.text) { throw 'insert needs text.' }
                $anchor = Get-Anchor $operation
                $holder = $doc.CreateElement('one', 'OEChildren', $script:Namespace)
                Add-OneNoteContent $holder ([string]$operation.text)
                if (-not $holder.HasChildNodes) { [void](Add-OneNoteLine $holder '' $false) }
                $new = @($holder.ChildNodes)
                if ($null -ne $anchor) {
                    foreach ($item in $new) {
                        foreach ($attribute in 'quickStyleIndex', 'style') {
                            if ($anchor.line.HasAttribute($attribute)) { $item.SetAttribute($attribute, ($anchor.line.GetAttribute($attribute) -replace $script:LineStyle, '')) }
                        }
                    }
                    Add-LinesAt $new $anchor.where $anchor.line
                    Set-Changed $anchor.line
                } else {
                    # No position given: add to the end of the last text box.
                    $outline = @($doc.SelectNodes('/one:Page/one:Outline', $manager)) | Select-Object -Last 1
                    if ($null -eq $outline) {
                        $outline = Add-OneNoteElement $doc.DocumentElement 'Outline'
                        [void](Add-OneNoteElement $outline 'OEChildren')
                    }
                    $container = $outline.SelectSingleNode('one:OEChildren', $manager)
                    foreach ($item in $new) { [void]$container.AppendChild($item) }
                    $changed[$outline.GetAttribute('objectID')] = $outline
                }
            }
            'set_title' {
                if ([string]::IsNullOrWhiteSpace([string]$operation.text) -or [string]$operation.text -match '[\r\n]') { throw 'set_title needs one line of text.' }
                $titleLine = $doc.SelectSingleNode('/one:Page/one:Title/one:OE', $manager)
                if ($null -eq $titleLine) { throw 'This page has no title box.' }
                Set-RunHtml $titleLine (ConvertTo-OneNoteInline ([string]$operation.text))
                $titleChanged = $true
            }
            default { throw "Unknown op '$($operation.op)'. Use replace, insert, delete, move or set_title." }
        }
    }

    $backup = Save-PageBackup $PageId $sectionId $Revision
    $lost = @($removedIds | Where-Object { $backup.unsaved -contains $_ })
    if ($lost.Count -gt 0) { throw "Nothing was changed: an image or file being deleted could not be backed up (it may not be synced yet)." }

    # A text box with no lines left is removed as a whole.
    foreach ($outline in $outlines) {
        if ($null -eq $outline.SelectSingleNode('one:OEChildren/one:OE', $manager)) {
            $outlineId = $outline.GetAttribute('objectID')
            $dropObjects += $outlineId
            $changed.Remove($outlineId)
        }
    }
    # Send back only what changed, plus the style and tag definitions it uses.
    $keep = @($changed.Values)
    if ($titleChanged) { $keep += $doc.SelectSingleNode('/one:Page/one:Title', $manager) }
    foreach ($node in @($doc.DocumentElement.ChildNodes)) {
        if ($node.LocalName -in @('QuickStyleDef', 'TagDef')) { continue }
        if (@($keep | Where-Object { [object]::ReferenceEquals($_, $node) }).Count -eq 0) {
            [void]$doc.DocumentElement.RemoveChild($node)
        }
    }
    # Look once more right before saving, in case something was typed meanwhile. OneNote is
    # also given the modified time so it can reject the save itself if that has moved.
    $latestText = ''
    $script:App.GetPageContent($PageId, [ref]$latestText, 0)
    [xml]$latest = $latestText
    if ((Get-PageRevision $latest) -ne $Revision) { throw 'The page changed while the edit was being prepared. Call read_page again; nothing was saved.' }
    $expected = [datetime]::Parse($latest.DocumentElement.GetAttribute('lastModifiedTime'), [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
    try {
        if ($keep.Count -gt 0) { $script:App.UpdatePageContent($doc.OuterXml, $expected) }
        foreach ($objectId in $dropObjects) { $script:App.DeletePageContent($PageId, $objectId) }
    } catch {
        throw "OneNote did not finish the edit: $($_.Exception.Message) Call read_page to check the page. Backup: $($backup.name)"
    }
    $script:HierarchyXml = $null
    try { $script:App.SyncHierarchy($PageId) } catch { }
    try { Remove-OldBackups } catch { }
    return [pscustomobject]@{ page_id = $PageId; operations_applied = $Operations.Count; section = $location.path; shared = $location.shared; backup = $backup.name; backup_path = $backup.path; warnings = @($warnings) }
}

function Send-Result($Id, $Result, $IsError = $false) {
    $payload = @{ jsonrpc = '2.0'; id = $Id; result = $Result }
    if ($IsError) { $payload = @{ jsonrpc = '2.0'; id = $Id; error = $Result } }
    $script:StdOut.WriteLine(($payload | ConvertTo-Json -Depth 30 -Compress))
    $script:StdOut.Flush()
}

# Old backups are cleared each time the bridge starts, and again after each edit.
try { Remove-OldBackups } catch { }

while ($null -ne ($line = $script:StdIn.ReadLine())) {
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    # Cleared so an unreadable line is not answered with the previous request's id.
    $request = $null
    try {
        $request = $line | ConvertFrom-Json
        switch ($request.method) {
            'initialize' {
                Send-Result $request.id @{
                    protocolVersion = '2024-11-05'
                    capabilities = @{ tools = @{} }
                    serverInfo = @{ name = 'local-onenote'; version = '0.5.0' }
                }
            }
            'notifications/initialized' { }
            'ping' { Send-Result $request.id @{} }
            'tools/list' {
                $toolList = @(
                    @{ name='list_notebooks'; description='List local OneNote notebooks available to the signed-in desktop account (read-only).'; inputSchema=@{ type='object'; properties=@{} } },
                    @{ name='search_pages'; description='Search local OneNote page titles by text (read-only). Deleted pages are left out.'; inputSchema=@{ type='object'; properties=@{ query=@{type='string';description='Text to find in page titles'} }; required=@('query') } },
                    @{ name='read_page'; description='Read page text, a revision code and numbered lines with indent level (both for edit_page), and attachment names and availability from a local OneNote page (read-only). Formatting appears as markers. Inline: ==highlight==, {bg:green}other highlight{/bg}, {color:red}text{/color}, **bold**, *italic*, __underline__, ~~strikethrough~~, <sup>x</sup>, <sub>x</sub>, [text](https://...).'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID returned by search_pages'} }; required=@('page_id') } },
                    @{ name='read_attachment'; description='Read a cached DOCX, PPTX, TXT, or PDF attached to a local OneNote page (read-only).'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID returned by search_pages'}; attachment_name=@{type='string';description='Exact preferredName shown by read_page'} }; required=@('page_id','attachment_name') } }
                    @{ name='find_attachments'; description='Find files attached to local OneNote pages by filename, page title, section, or notebook. Returns page IDs and exact filenames for read_pdf/read_attachment. Opens at most 100 pages per call (location matches first, then most recently modified); pages_not_scanned and note report what was skipped.'; inputSchema=@{ type='object'; properties=@{ query=@{type='string';description='Text to match against attachment names and OneNote page locations'} }; required=@('query') } }
                    @{ name='read_pdf'; description='Read a PDF attached in OneNote. Give the exact attachment_name and optionally a page_query such as a class or page title; no page ID is needed. The result reports whether text was extracted; for scanned PDFs it also returns page_images (PNG files to open and read) and visual_read_path, a .pdf copy.'; inputSchema=@{ type='object'; properties=@{ attachment_name=@{type='string';description='Exact PDF filename, e.g. New Criticism.pdf'}; page_query=@{type='string';description='Optional text to narrow the OneNote page title, section, or notebook'} }; required=@('attachment_name') } }
                    @{ name='list_sections'; description='List OneNote sections with their full path (notebook / section group / section), ID, whether create_page and edit_page may write there, and whether it is a shared Class Notebook area.'; inputSchema=@{ type='object'; properties=@{} } }
                    @{ name='create_page'; description='Create a new page in a OneNote section. Refuses read-only, locked or deleted sections and duplicate titles. Pages in shared Class Notebook areas are visible to other people. Content markup: "## Heading", "- bullet" with two spaces per nesting level, "| a | b |" table rows (a "|---|---|" second row makes a header), "![](C:\full\path.png)" for a picture on this computer, other lines are paragraphs. Inline: ==highlight==, {bg:green}other highlight{/bg}, {color:red}text{/color}, **bold**, *italic*, __underline__, ~~strikethrough~~, <sup>x</sup>, <sub>x</sub>, [text](https://...).'; inputSchema=@{ type='object'; properties=@{ section_id=@{type='string';description='Section ID returned by list_sections'}; title=@{type='string';description='Page title'}; content=@{type='string';description='Page body in the markup described above'} }; required=@('section_id','title','content') } }
                    @{ name='edit_page'; description='Change anything on an existing page. Call read_page first and pass its revision. operations run in order, and line numbers always mean the lines as read_page numbered them: {op:"replace", line, text and/or bullet}; {op:"insert", text, and before, after or under a line (none = end of page)} where text may be several lines in create_page markup, including tables and pictures (to add or remove table rows or columns, delete the table and insert it again); {op:"delete", line} removes the line and everything indented under it; {op:"delete", object} removes a loose image or file; {op:"move", line, before, after or under} moves a line with its sub-lines ("under" indents it); {op:"set_title", text}. The page is backed up first, and the edit is refused if the page changed since read_page. Does not delete whole pages. Pages in shared Class Notebook areas are visible to other people, so only edit them when the user asked for that page.'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID'}; revision=@{type='string';description='revision value returned by read_page'}; operations=@{type='array';items=@{type='object';properties=@{ op=@{type='string';enum=@('replace','insert','delete','move','set_title')}; line=@{type='integer'}; before=@{type='integer'}; after=@{type='integer'}; under=@{type='integer'}; text=@{type='string'}; bullet=@{type='boolean'}; object=@{type='string'} };required=@('op')}} }; required=@('page_id','revision','operations') } }
                    @{ name='list_backups'; description='List the page backups edit_page made, newest first. They are deleted after 14 days.'; inputSchema=@{ type='object'; properties=@{} } }
                    @{ name='restore_backup'; description='Restore a backup as a new page in the original section, titled with "(restored)". The current page is not touched.'; inputSchema=@{ type='object'; properties=@{ backup=@{type='string';description='Backup name from list_backups or edit_page'} }; required=@('backup') } }
                )
                Send-Result $request.id @{ tools = $toolList }
            }
            'tools/call' {
                $name = $request.params.name
                $argumentsObject = $request.params.arguments
                if ($name -eq 'list_notebooks') {
                    $notebooks = Get-NotebookRows
                    $data = ConvertTo-Json -InputObject @($notebooks) -Depth 10 -Compress
                } elseif ($name -eq 'search_pages') {
                    $pattern = '*' + [System.Management.Automation.WildcardPattern]::Escape([string]$argumentsObject.query) + '*'
                    $pages = Get-PageRows
                    $hits = @($pages | Where-Object { $_.title -like $pattern })
                    # -InputObject keeps zero or one result a JSON list.
                    $data = ConvertTo-Json -InputObject $hits -Depth 10 -Compress
                } elseif ($name -eq 'read_page') {
                    $page = Get-PageText ([string]$argumentsObject.page_id) -WithLines
                    $data = $page | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'read_attachment') {
                    $page = Read-OneNoteAttachment ([string]$argumentsObject.page_id) ([string]$argumentsObject.attachment_name)
                    $data = $page | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'find_attachments') {
                    $data = Find-OneNoteAttachments ([string]$argumentsObject.query) | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'read_pdf') {
                    $page = Read-OneNotePdf ([string]$argumentsObject.page_query) ([string]$argumentsObject.attachment_name)
                    $data = $page | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'list_sections') {
                    $sections = Get-SectionRows
                    $data = ConvertTo-Json -InputObject $sections -Depth 10 -Compress
                } elseif ($name -eq 'create_page') {
                    $created = New-OneNotePage ([string]$argumentsObject.section_id) ([string]$argumentsObject.title) ([string]$argumentsObject.content)
                    $data = $created | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'edit_page') {
                    $edited = Edit-OneNotePage ([string]$argumentsObject.page_id) ([string]$argumentsObject.revision) $argumentsObject.operations
                    $data = $edited | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'list_backups') {
                    $backups = Get-BackupRows
                    $data = ConvertTo-Json -InputObject $backups -Depth 10 -Compress
                } elseif ($name -eq 'restore_backup') {
                    $restored = Restore-PageBackup ([string]$argumentsObject.backup)
                    $data = $restored | ConvertTo-Json -Depth 10 -Compress
                } else {
                    throw "Unknown tool: $name"
                }
                Send-Result $request.id @{ content = @(@{ type='text'; text=[string]$data }) }
            }
            default {
                if ($null -ne $request.id) {
                    Send-Result $request.id @{ code = -32601; message = "Method not found: $($request.method)" } $true
                }
            }
        }
    } catch {
        if ($null -ne $request.id) {
            Send-Result $request.id @{ content = @(@{ type='text'; text=$_.Exception.Message }); isError=$true }
        }
    } finally {
        Close-OneNote
    }
}

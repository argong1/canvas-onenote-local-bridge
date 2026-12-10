# Local OneNote MCP bridge for Windows desktop OneNote.
# Uses the installed OneNote COM API. It can read notebooks, create new pages and change
# individual lines on existing pages (after backing them up); it never deletes pages.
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

# OneNote stores a text run as inline HTML. Returns plain text, keeping highlight, bold
# and underline as the same markers create_page accepts.
function ConvertFrom-OneNoteInline([string]$Html) {
    $text = [regex]::Replace($Html, '\r?\n', ' ')
    $text = [regex]::Replace($text, '<br\s*/?>', "`n")
    $innermostSpan = [regex]'(?is)<span\b([^>]*)>((?:(?!<span\b).)*?)</span>'
    $toMarkers = [System.Text.RegularExpressions.MatchEvaluator] {
        param($match)
        $style = $match.Groups[1].Value
        $inner = $match.Groups[2].Value
        $core = $inner.Trim()
        if ($core -eq '') { return $inner }
        if ($style -match 'text-decoration:\s*underline') { $core = "__${core}__" }
        if ($style -match 'font-weight:\s*bold') { $core = "**$core**" }
        if ($style -match '(mso-highlight|background(-color)?):(?!\s*(none|white|transparent|#ffffff))') { $core = "==$core==" }
        $lead = $inner.Substring(0, $inner.Length - $inner.TrimStart().Length)
        $trail = $inner.Substring($inner.TrimEnd().Length)
        return "$lead$core$trail"
    }
    while ($innermostSpan.IsMatch($text)) { $text = $innermostSpan.Replace($text, $toMarkers) }
    $text = [regex]::Replace($text, '<[^>]+>', '')
    return [System.Net.WebUtility]::HtmlDecode($text)
}

# Fingerprint of every text line on a page, used to refuse an edit based on an outdated
# read. OneNote's lastModifiedTime does not reliably advance after a change. Runs are
# joined per line because moving the cursor splits them without changing the text.
function Get-PageRevision($Doc) {
    $parts = foreach ($oe in $Doc.SelectNodes("//*[local-name()='OE'][*[local-name()='T']]")) {
        $oe.GetAttribute('objectID') + '|' + (@($oe.SelectNodes("*[local-name()='T']") | ForEach-Object { $_.InnerText }) -join '')
    }
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hash = $sha.ComputeHash($script:Utf8.GetBytes(@($parts) -join "`n")) } finally { $sha.Dispose() }
    return [BitConverter]::ToString($hash).Replace('-', '').Substring(0, 16)
}

function Get-PageText([string]$PageId) {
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
        $isRun = $node.LocalName -eq 'T'
        $value = if ($isRun) { ConvertFrom-OneNoteInline $node.InnerText } else { $node.InnerText }
        if ($isRun -and [object]::ReferenceEquals($node.ParentNode, $previousOwner)) {
            $lines[$lines.Count - 1] += $value
        } else {
            $lines.Add($value)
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
    return [pscustomobject]@{ id = $PageId; title = $title; revision = Get-PageRevision $doc; text = $text; resources = $resources }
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
function ConvertTo-OneNoteInline([string]$Text) {
    $html = $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
    # A marker must touch its text, so "a == b and c == d" is left alone.
    $html = [regex]::Replace($html, '==(?=\S)(.+?)(?<=\S)==', '<span style="background:yellow;mso-highlight:yellow">$1</span>')
    $html = [regex]::Replace($html, '\*\*(?=\S)(.+?)(?<=\S)\*\*', '<span style="font-weight:bold">$1</span>')
    $html = [regex]::Replace($html, '__(?=\S)(.+?)(?<=\S)__', '<span style="text-decoration:underline">$1</span>')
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

# Content markup: "## Heading", "- bullet" (two spaces per nesting level), other lines
# are plain paragraphs. Inline: ==highlight==, **bold**, __underline__.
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

        $lastAtLevel = @{}
        $deepest = -1
        $written = 0
        foreach ($line in ($Content -split "`r?`n")) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            if ($line -match '^##\s+(.*)$') {
                if ($written -gt 0) { [void](Add-OneNoteLine $body '' $false) }
                [void](Add-OneNoteLine $body (ConvertTo-OneNoteInline "**$($Matches[1])**") $false)
                $lastAtLevel = @{}
                $deepest = -1
            } elseif ($line -match '^( *)- (.*)$') {
                $level = [Math]::Min([int][Math]::Floor($Matches[1].Length / 2), $deepest + 1)
                $text = $Matches[2]
                $container = $body
                if ($level -gt 0) {
                    $parent = $lastAtLevel[$level - 1]
                    $container = $parent.SelectSingleNode("*[local-name()='OEChildren']")
                    if ($null -eq $container) { $container = Add-OneNoteElement $parent 'OEChildren' }
                }
                $lastAtLevel[$level] = Add-OneNoteLine $container (ConvertTo-OneNoteInline $text) $true
                $deepest = $level
            } else {
                [void](Add-OneNoteLine $body (ConvertTo-OneNoteInline $line) $false)
                $lastAtLevel = @{}
                $deepest = -1
            }
            $written++
        }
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

# Replaces whole body lines. $Edits holds objects with "find" (the line exactly as
# read_page shows it) and "replace". Nothing is saved unless every edit is valid.
function Edit-OneNotePage([string]$PageId, [string]$Revision, $Edits) {
    if ([string]::IsNullOrWhiteSpace($Revision)) { throw 'revision is required. Take it from read_page.' }
    $Edits = @($Edits | Where-Object { $null -ne $_ })
    if ($Edits.Count -eq 0) { throw 'edits is required.' }

    $script:HierarchyXml = $null
    $hierarchy = Get-OneNoteHierarchy
    $pageNode = $hierarchy.SelectNodes("//*[local-name()='Page']") | Where-Object { $_.GetAttribute('ID') -eq $PageId } | Select-Object -First 1
    if ($null -eq $pageNode) { throw 'Page not found. Use search_pages to get a page_id.' }
    $location = Get-SectionLocation $pageNode.ParentNode
    if (-not $location.writable -or $pageNode.GetAttribute('isInRecycleBin') -eq 'true') {
        throw "Refusing to edit a page in a read-only, locked or deleted section: $($location.path)"
    }

    Connect-OneNote
    $xmlText = ''
    $script:App.GetPageContent($PageId, [ref]$xmlText, 0)
    [xml]$doc = $xmlText
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    if ((Get-PageRevision $doc) -ne $Revision) { throw 'The page changed since it was read. Call read_page again; nothing was saved.' }

    $lines = @(foreach ($oe in $doc.SelectNodes('//one:Outline//one:OE[one:T]', $manager)) {
        $runs = @($oe.SelectNodes('one:T', $manager))
        $markup = @($runs | ForEach-Object { ConvertFrom-OneNoteInline $_.InnerText }) -join ''
        [pscustomobject]@{ oe = $oe; runs = $runs; markup = $markup.Trim() }
    })
    $planned = @()
    foreach ($edit in $Edits) {
        $find = ([string]$edit.find).Trim()
        $replace = [string]$edit.replace
        if ($find -eq '') { throw 'Each edit needs "find": the current line as read_page shows it.' }
        if ([string]::IsNullOrWhiteSpace($replace) -or $replace -match '[\r\n]') {
            throw 'Each "replace" must be one non-empty line. edit_page does not add or remove lines.'
        }
        $hits = @($lines | Where-Object { $_.markup -ceq $find })
        if ($hits.Count -ne 1) { throw "'$find' matches $($hits.Count) lines; it must match exactly one. Nothing was saved." }
        if (@($planned | Where-Object { [object]::ReferenceEquals($_.line, $hits[0]) }).Count -gt 0) { throw "Two edits target the same line: '$find'" }
        $raw = @($hits[0].runs | ForEach-Object { $_.InnerText }) -join ''
        if ($raw -match '(?i)<a\s|font-style:\s*italic|line-through|vertical-align|(?<![-\w])color:') {
            throw "'$find' has a link or formatting that edit_page would lose (italic, color, strikethrough, super/subscript). Nothing was saved."
        }
        $planned += [pscustomobject]@{ line = $hits[0]; html = ConvertTo-OneNoteInline $replace }
    }

    [void](New-Item -ItemType Directory -Force -Path $script:BackupFolder)
    $safeName = $doc.DocumentElement.GetAttribute('name') -replace '[^\w\- ]', '_'
    if ($safeName.Length -gt 60) { $safeName = $safeName.Substring(0, 60) }
    $backup = Join-Path $script:BackupFolder ('{0}-{1}.xml' -f (Get-Date -Format 'yyyyMMdd-HHmmss-fff'), $safeName)
    [IO.File]::WriteAllText($backup, $xmlText, $script:Utf8)

    $changed = @()
    foreach ($item in $planned) {
        $run = $item.line.runs[0]
        $run.RemoveAll()
        [void]$run.AppendChild($doc.CreateCDataSection($item.html))
        foreach ($extra in @($item.line.runs | Select-Object -Skip 1)) { [void]$item.line.oe.RemoveChild($extra) }
        $changed += $item.line.oe.SelectSingleNode('ancestor::one:Outline', $manager)
    }
    # Send back only the outlines that changed, plus the style and tag definitions they use.
    foreach ($node in @($doc.DocumentElement.ChildNodes)) {
        if ($node.LocalName -in @('QuickStyleDef', 'TagDef')) { continue }
        if (@($changed | Where-Object { [object]::ReferenceEquals($_, $node) }).Count -eq 0) {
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
        $script:App.UpdatePageContent($doc.OuterXml, $expected)
    } catch {
        throw "OneNote did not save the edit: $($_.Exception.Message) Call read_page again. Backup: $backup"
    }
    $script:HierarchyXml = $null
    try { $script:App.SyncHierarchy($PageId) } catch { }
    return [pscustomobject]@{ page_id = $PageId; lines_changed = $planned.Count; section = $location.path; shared = $location.shared; backup_path = $backup }
}

function Send-Result($Id, $Result, $IsError = $false) {
    $payload = @{ jsonrpc = '2.0'; id = $Id; result = $Result }
    if ($IsError) { $payload = @{ jsonrpc = '2.0'; id = $Id; error = $Result } }
    $script:StdOut.WriteLine(($payload | ConvertTo-Json -Depth 30 -Compress))
    $script:StdOut.Flush()
}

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
                    serverInfo = @{ name = 'local-onenote'; version = '0.3.0' }
                }
            }
            'notifications/initialized' { }
            'ping' { Send-Result $request.id @{} }
            'tools/list' {
                $toolList = @(
                    @{ name='list_notebooks'; description='List local OneNote notebooks available to the signed-in desktop account (read-only).'; inputSchema=@{ type='object'; properties=@{} } },
                    @{ name='search_pages'; description='Search local OneNote page titles by text (read-only). Deleted pages are left out.'; inputSchema=@{ type='object'; properties=@{ query=@{type='string';description='Text to find in page titles'} }; required=@('query') } },
                    @{ name='read_page'; description='Read page text, a revision code (for edit_page), and attachment names and availability from a local OneNote page (read-only). Highlight, bold and underline appear as ==text==, **text**, __text__.'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID returned by search_pages'} }; required=@('page_id') } },
                    @{ name='read_attachment'; description='Read a cached DOCX, PPTX, TXT, or PDF attached to a local OneNote page (read-only).'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID returned by search_pages'}; attachment_name=@{type='string';description='Exact preferredName shown by read_page'} }; required=@('page_id','attachment_name') } }
                    @{ name='find_attachments'; description='Find files attached to local OneNote pages by filename, page title, section, or notebook. Returns page IDs and exact filenames for read_pdf/read_attachment. Opens at most 100 pages per call (location matches first, then most recently modified); pages_not_scanned and note report what was skipped.'; inputSchema=@{ type='object'; properties=@{ query=@{type='string';description='Text to match against attachment names and OneNote page locations'} }; required=@('query') } }
                    @{ name='read_pdf'; description='Read a PDF attached in OneNote. Give the exact attachment_name and optionally a page_query such as a class or page title; no page ID is needed. The result reports whether text was extracted; for scanned PDFs it also returns page_images (PNG files to open and read) and visual_read_path, a .pdf copy.'; inputSchema=@{ type='object'; properties=@{ attachment_name=@{type='string';description='Exact PDF filename, e.g. New Criticism.pdf'}; page_query=@{type='string';description='Optional text to narrow the OneNote page title, section, or notebook'} }; required=@('attachment_name') } }
                    @{ name='list_sections'; description='List OneNote sections with their full path (notebook / section group / section), ID, whether create_page and edit_page may write there, and whether it is a shared Class Notebook area.'; inputSchema=@{ type='object'; properties=@{} } }
                    @{ name='create_page'; description='Create a new page in a OneNote section. Refuses read-only, locked or deleted sections and duplicate titles. Pages in shared Class Notebook areas are visible to other people. Content markup: "## Heading", "- bullet" with two spaces per nesting level, other lines are paragraphs; inline ==highlight==, **bold**, __underline__.'; inputSchema=@{ type='object'; properties=@{ section_id=@{type='string';description='Section ID returned by list_sections'}; title=@{type='string';description='Page title'}; content=@{type='string';description='Page body in the markup described above'} }; required=@('section_id','title','content') } }
                    @{ name='edit_page'; description='Replace whole lines on an existing page: text, ==highlight==, **bold**, __underline__. Does not add, remove or move lines, edit the title, or delete pages. The page is backed up first, and the edit is refused if the page changed since read_page. Pages in shared Class Notebook areas are visible to other people, so only edit them when the user asked for that page.'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID'}; revision=@{type='string';description='revision value returned by read_page'}; edits=@{type='array';description='Lines to replace';items=@{type='object';properties=@{ find=@{type='string';description='The current line exactly as read_page shows it, including markers'}; replace=@{type='string';description='The new line, using the same markers'} };required=@('find','replace')}} }; required=@('page_id','revision','edits') } }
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
                    $page = Get-PageText ([string]$argumentsObject.page_id)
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
                    $edited = Edit-OneNotePage ([string]$argumentsObject.page_id) ([string]$argumentsObject.revision) $argumentsObject.edits
                    $data = $edited | ConvertTo-Json -Depth 10 -Compress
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

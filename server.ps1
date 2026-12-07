# Read-only local OneNote MCP bridge for Windows desktop OneNote.
# Uses the installed OneNote COM API; it never changes notebook content.
$ErrorActionPreference = 'Stop'
$script:App = $null
$script:Namespace = 'http://schemas.microsoft.com/office/onenote/2013/onenote'

function Get-OneNoteHierarchy {
    if ($null -eq $script:App) {
        $script:App = New-Object -ComObject OneNote.Application
    }
    $xmlText = ''
    $script:App.GetHierarchy('', 4, [ref]$xmlText)
    return [xml]$xmlText
}

function Get-PageRows {
    $doc = Get-OneNoteHierarchy
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    $rows = @()
    foreach ($page in $doc.SelectNodes('//one:Page', $manager)) {
        $section = $page.ParentNode
        $notebook = $section.ParentNode
        $rows += [pscustomobject]@{
            id = $page.GetAttribute('ID')
            title = $page.GetAttribute('name')
            section = $section.GetAttribute('name')
            notebook = $notebook.GetAttribute('name')
            lastModifiedTime = $page.GetAttribute('lastModifiedTime')
        }
    }
    return ,$rows
}

function Get-PageText([string]$PageId) {
    if ($null -eq $script:App) {
        $script:App = New-Object -ComObject OneNote.Application
    }
    $xmlText = ''
    $script:App.GetPageContent($PageId, [ref]$xmlText, 0)
    [xml]$doc = $xmlText
    $manager = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $manager.AddNamespace('one', $script:Namespace)
    $textParts = @()
    foreach ($node in $doc.SelectNodes('//one:OE', $manager)) {
        $part = @($node.SelectNodes('.//one:T|.//one:OCRText', $manager) | ForEach-Object { $_.InnerText }) -join ''
        if (-not [string]::IsNullOrWhiteSpace($part)) { $textParts += $part }
    }
    $text = $textParts -join "`n"
    $title = ''
    $titleNode = $doc.SelectSingleNode('//one:Title//one:T', $manager)
    if ($null -ne $titleNode) { $title = $titleNode.InnerText }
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
    return [pscustomobject]@{ id = $PageId; title = $title; text = $text; resources = $resources }
}

function Get-OfficePackageText([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entries = @($archive.Entries | Where-Object { $_.FullName -match '^word/document\.xml$|^ppt/slides/slide\d+\.xml$' } | Sort-Object FullName)
        $parts = @()
        foreach ($entry in $entries) {
            $stream = $entry.Open()
            try {
                $xml = New-Object System.Xml.XmlDocument
                $xml.Load($stream)
                foreach ($paragraph in $xml.SelectNodes("//*[local-name()='p']")) {
                    $value = @($paragraph.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join ''
                    if (-not [string]::IsNullOrWhiteSpace($value)) { $parts += $value }
                }
            } finally { $stream.Dispose() }
        }
        return ($parts -join "`n")
    } finally { $archive.Dispose() }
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
        $temporaryCopy = Join-Path $env:TEMP ("onenote-bridge-" + [guid]::NewGuid().ToString('N') + $extension)
        Copy-Item -LiteralPath $resolved -Destination $temporaryCopy
        $workingPath = $temporaryCopy
    }
    $keepTemporaryPdf = $false
    try {
    if ($extension -in @('.docx', '.pptx')) {
        $body = Get-OfficePackageText $workingPath
    } elseif ($extension -eq '.txt') {
        $body = Get-Content -LiteralPath $workingPath -Raw
    } elseif ($extension -eq '.pdf') {
        $extractor = Join-Path $PSScriptRoot 'extract_pdf.py'
        $pythonCommand = Get-Command py -ErrorAction SilentlyContinue
        $pythonPrefix = @('-3')
        if ($null -eq $pythonCommand) {
            $pythonCommand = Get-Command python -ErrorAction SilentlyContinue
            $pythonPrefix = @()
        }
        if ($null -eq $pythonCommand) { throw 'Python 3 is required to read PDF attachments. Install Python 3 and rerun the bridge setup.' }
        $body = (& $pythonCommand.Source @pythonPrefix $extractor $workingPath 2>&1 | Out-String)
        if ($LASTEXITCODE -ne 0) { throw "PDF text extraction failed: $body" }
    } else {
        throw "Unsupported attachment format: $extension"
    }
    $hasText = -not [string]::IsNullOrWhiteSpace([string]$body)
    if ($extension -eq '.pdf' -and -not $hasText -and $null -ne $temporaryCopy) { $keepTemporaryPdf = $true }
    $sourcePath = $resolved
    if ($keepTemporaryPdf) { $sourcePath = $workingPath }
    $status = 'text_extracted'
    if (-not $hasText) { $status = 'no_text_layer' }
    return [pscustomobject]@{ page_id=$PageId; name=$AttachmentName; format=$extension; text=$body; extraction_status=$status; visual_read_path=$sourcePath }
    } finally {
        if (-not $keepTemporaryPdf -and $null -ne $temporaryCopy -and (Test-Path -LiteralPath $temporaryCopy)) {
            Remove-Item -LiteralPath $temporaryCopy -Force -ErrorAction SilentlyContinue
        }
    }
}

function Find-OneNoteAttachments([string]$Query) {
    $matches = @()
    foreach ($row in (Get-PageRows)) {
        $pageMatches = [string]::IsNullOrWhiteSpace($Query) -or
            $row.title -like "*$Query*" -or $row.section -like "*$Query*" -or $row.notebook -like "*$Query*"
        $page = Get-PageText $row.id
        foreach ($resource in $page.resources) {
            if ($resource.type -ne 'InsertedFile') { continue }
            $name = [string]$resource.attributes['preferredName']
            if ([string]::IsNullOrWhiteSpace($name)) { $name = [IO.Path]::GetFileName([string]$resource.attributes['pathSource']) }
            $nameMatches = [string]::IsNullOrWhiteSpace($Query) -or $name -like "*$Query*"
            if ($pageMatches -or $nameMatches) {
                $matches += [pscustomobject]@{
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
    return ,$matches
}

function Read-OneNotePdf([string]$Query, [string]$AttachmentName) {
    $matches = @(Find-OneNoteAttachments $Query | Where-Object {
        $_.format -eq '.pdf' -and $_.name -ieq $AttachmentName
    })
    if ($matches.Count -eq 0) { throw "No PDF named '$AttachmentName' matched the page search '$Query'. Use find_attachments to see available names." }
    if ($matches.Count -gt 1) {
        $locations = @($matches | ForEach-Object { "'$($_.name)' on '$($_.page_title)' ($($_.notebook) / $($_.section))" }) -join '; '
        throw "More than one matching PDF was found. Narrow page_query. Matches: $locations"
    }
    return Read-OneNoteAttachment $matches[0].page_id $matches[0].name
}

function Send-Result($Id, $Result, $IsError = $false) {
    $payload = @{ jsonrpc = '2.0'; id = $Id; result = $Result }
    if ($IsError) { $payload = @{ jsonrpc = '2.0'; id = $Id; error = $Result } }
    [Console]::Out.WriteLine(($payload | ConvertTo-Json -Depth 30 -Compress))
    [Console]::Out.Flush()
}

while ($null -ne ($line = [Console]::In.ReadLine())) {
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    try {
        $request = $line | ConvertFrom-Json
        switch ($request.method) {
            'initialize' {
                Send-Result $request.id @{
                    protocolVersion = '2024-11-05'
                    capabilities = @{ tools = @{} }
                    serverInfo = @{ name = 'local-onenote-readonly'; version = '0.1.0' }
                }
            }
            'notifications/initialized' { }
            'ping' { Send-Result $request.id @{} }
            'tools/list' {
                $toolList = @(
                    @{ name='list_notebooks'; description='List local OneNote notebooks available to the signed-in desktop account (read-only).'; inputSchema=@{ type='object'; properties=@{} } },
                    @{ name='search_pages'; description='Search local OneNote page titles by text (read-only).'; inputSchema=@{ type='object'; properties=@{ query=@{type='string';description='Text to find in page titles'} }; required=@('query') } },
                    @{ name='read_page'; description='Read page text plus attachment names and availability from a local OneNote page (read-only).'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID returned by search_pages'} }; required=@('page_id') } },
                    @{ name='read_attachment'; description='Read a cached DOCX, PPTX, TXT, or PDF attached to a local OneNote page (read-only).'; inputSchema=@{ type='object'; properties=@{ page_id=@{type='string';description='OneNote page ID returned by search_pages'}; attachment_name=@{type='string';description='Exact preferredName shown by read_page'} }; required=@('page_id','attachment_name') } }
                    @{ name='find_attachments'; description='Find files attached to local OneNote pages by filename, page title, section, or notebook. Returns page IDs and exact filenames for read_pdf/read_attachment.'; inputSchema=@{ type='object'; properties=@{ query=@{type='string';description='Text to match against attachment names and OneNote page locations'} }; required=@('query') } }
                    @{ name='read_pdf'; description='Read a PDF attached in OneNote. Give the exact attachment_name and optionally a page_query such as a class or page title; no page ID is needed. The result reports whether text was extracted; for scanned PDFs it also returns visual_read_path, a real .pdf path for Codex PDF visual reading.'; inputSchema=@{ type='object'; properties=@{ attachment_name=@{type='string';description='Exact PDF filename, e.g. New Criticism.pdf'}; page_query=@{type='string';description='Optional text to narrow the OneNote page title, section, or notebook'} }; required=@('attachment_name') } }
                )
                Send-Result $request.id @{ tools = $toolList }
            }
            'tools/call' {
                $name = $request.params.name
                $argumentsObject = $request.params.arguments
                if ($name -eq 'list_notebooks') {
                    $pages = Get-PageRows
                    $notebooks = @($pages | Group-Object notebook | ForEach-Object {
                        [pscustomobject]@{ name=$_.Name; page_count=$_.Count }
                    })
                    $data = $notebooks | ConvertTo-Json -Depth 10 -Compress
                } elseif ($name -eq 'search_pages') {
                    $query = [string]$argumentsObject.query
                    $pages = Get-PageRows
                    $matches = @($pages | Where-Object { $_.title -like "*$query*" })
                    $data = $matches | ConvertTo-Json -Depth 10 -Compress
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
    }
}


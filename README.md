# OneNote Local Bridge for Codex and Claude Code

A small, read-only MCP server that lets Codex and Claude Code search your locally synced OneNote notebooks, read page text, and extract text from attached PDFs, Word files, PowerPoint files, and text files. The bridge itself makes no network requests; content you ask it to read is returned to Codex or Claude Code for the model to answer.

## Quick setup

Requirements: Windows, desktop OneNote signed in with the notebook synced, Python 3, and at least one of Codex CLI or Claude Code CLI installed and available on `PATH`.

Clone the repository, then run the setup script:

```powershell
git clone https://github.com/argong1/onenote-local-bridge.git
cd onenote-local-bridge; powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\setup.ps1
```

The script installs the small PDF text-reading dependency and registers the bridge with whichever agent CLIs are installed. The registration is user-wide, so the bridge is available across projects. It replaces an existing MCP server named `onenote-local` with this checkout's path, making setup safe to rerun.

Restart Codex and Claude Code after setup, or reconnect `onenote-local` from Claude Code's `/mcp` panel. The clients launch the local server automatically when they need its tools; there is no separate server window to keep open.

## OneNote tools

- `list_notebooks` lists local notebooks.
- `search_pages` finds pages by title.
- `read_page` returns page text and attachment names.
- `find_attachments` searches attachment filenames and OneNote page locations.
- `read_pdf` reads an attached PDF by filename. It can also read PDFs with scanned pages by returning a local `.pdf` path for visual reading.
- `read_attachment` reads a cached PDF, DOCX, PPTX, or TXT by page ID and exact filename.

For a PDF, search with `find_attachments`, then pass the exact returned filename to `read_pdf`. Page ID is not required. If multiple pages have a same-named PDF, use `page_query` to narrow the page, section, or notebook.

## Troubleshooting

- **No OneNote notebooks or COM errors:** Open desktop OneNote, sign in, and wait for the notebook to sync. The bridge requires the Windows desktop app; it does not use OneNote web or Microsoft Graph.
- **`Python 3 is required`:** Install Python 3 and ensure `py` or `python` is available in PowerShell, then rerun setup.
- **PDF text extraction fails:** Rerun `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\setup.ps1` to install `pypdf`.
- **Tools do not appear:** Restart the agent, or use `/mcp` in Claude Code to reconnect the server.

## Security and scope

The MCP tools only list, search, and read local OneNote content. They do not create, edit, or delete pages. The server does not make network requests. The setup script writes MCP configuration to your local Codex and/or Claude Code user settings; those settings are not included in this repository.


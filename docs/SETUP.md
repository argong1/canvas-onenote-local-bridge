# Setup guide

This guide installs the local Canvas and OneNote MCP servers for Codex and Claude Code on Windows.

## Before you start

Install or have available:

- Windows PowerShell
- Git
- Node.js LTS, which includes npm
- Python 3
- Codex CLI and/or Claude Code CLI
- Desktop OneNote, signed in with your notebooks synced
- A Canvas personal API token, if your school permits personal tokens and MCP/API use

The Canvas site must be the HTTPS site root, such as `https://school.instructure.com`. The setup script prompts for it and checks that the token can access the account profile before saving it.

## Install both servers

Open PowerShell and run:

```powershell
git clone https://github.com/argong1/canvas-onenote-local-bridge.git
cd canvas-onenote-local-bridge; powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\setup.ps1
```

Enter your Canvas URL when prompted. Then enter your personal API token in the secure prompt; PowerShell does not echo the token. The script verifies the token with a read-only profile request, stores it encrypted for your Windows account, installs the pinned `canvas-lms-mcp` package, installs the OneNote PDF reader, and registers the servers with the installed Codex and Claude Code CLIs.

Restart Codex and Claude Code to load their tools. Claude Code can also reconnect `canvas-lms` from its `/mcp` panel. The agents launch these local processes on demand, so no separate server window is needed.

## What Canvas access is enabled

The server is filtered to the student role and exposes Canvas course and assignment tools plus student-facing discussion and quiz tools. It enables the server's opt-in tools for uploading and submitting your own assignment work. Canvas permissions still depend on the token and account.

The bridge also adds tools to take your own Classic Quizzes; see Quiz tools in the README.

Irreversible deletion tools are blocked. The setup only checks your profile; it does not submit assignments, post to discussions, start a quiz, or change Canvas content. Assignment submissions may be final or consume an attempt. Review what the agent is about to send and confirm that specific action when prompted.

## What OneNote access is enabled

The OneNote server reads the notebooks your desktop app has synced. It can also create pages with `create_page` and edit existing pages with `edit_page`. Both writing tools handle highlight in any color, text color, bold, italic, underline, strikethrough, superscript, subscript, links, tables, and pictures from files on this computer: `==highlight==`, `{bg:lime}highlight{/bg}`, `{color:red}text{/color}`, `**bold**`, `*italic*`, `__underline__`, `~~struck~~`, `<sup>x</sup>`, `<sub>x</sub>`, `[text](https://example.com)`, `| a | b |` table rows, and `![](C:\full\path.png)`. A backslash keeps a marker character literal. `edit_page` can change anything on an existing page: reword, format, add, delete, move, and indent lines, add pictures and tables, delete images and files, and change the title. It takes the `revision` code from `read_page` and refuses to save if the page's lines changed since then. It cannot delete whole pages. Before every edit it saves the page, with its images, ink, and attached files, to a folder in `OneNoteBridgeBackups` in your user folder. `list_backups` shows them and `restore_backup` recreates one as a new page, leaving the current page alone. Backups older than 14 days are deleted automatically when the bridge starts and after each edit. Both writing tools refuse sections that are read-only, locked, or deleted. Shared Class Notebook areas that your account can write to, such as the Collaboration Space, are allowed, so changes there are visible to other people. Review the page and the change before approving either action. If you want read-only access, deny `create_page`, `edit_page`, and `restore_backup` in your agent's tool permissions.

## Reinstall or update

From the cloned repository, rerun:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\setup.ps1
```

Setup is safe to rerun. It replaces the user-level MCP registrations with paths from the current checkout and asks for a Canvas URL and token again.

## Troubleshooting

- **`Node.js ... is required`:** Install Node.js LTS, open a new PowerShell window, and rerun setup.
- **`Python 3 is required`:** Install Python 3 and ensure `py -3` or `python` works in PowerShell.
- **Token verification returns 401 or 403:** Check that the token is current, the URL is correct, and the school allows this token and API access. Create or authorize a token through your institution's approved Canvas process.
- **The server cannot find the token after setup:** Run setup again under the same Windows account that runs Codex/Claude Code. DPAPI-encrypted tokens can only be read by that Windows user on that machine.
- **Canvas tools are missing:** Restart the agent or reconnect its `canvas-lms` MCP server.
- **OneNote reports no notebooks:** Open the Windows desktop OneNote app, sign in, and wait for sync to complete.
- **A dependency install fails:** Check network access to npm/PyPI, then rerun setup.

## Local files and secrets

The setup stores Canvas configuration under `%LOCALAPPDATA%\CanvasOneNoteBridge\canvas\`. `canvas-token.xml` is encrypted with Windows DPAPI for the current user; `canvas-base-url.txt` contains only the Canvas host. Neither belongs in Git. The package is pinned to version `2.11.1` so the setup does not silently pick up an unrelated future version.

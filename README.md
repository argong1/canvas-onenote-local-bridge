# Canvas and OneNote Local Bridge

A pair of local MCP servers for Codex and Claude Code on Windows. Canvas provides student course, assignment, discussion, quiz, and submission tools. OneNote provides search and read access to locally synced notebooks and supported attachments, and can create and edit pages.

The setup script connects both servers to whichever supported agent CLIs are installed. Each server starts on demand when the agent needs it; there is no server window to keep open.

## Quick setup

Requirements: Windows, Node.js LTS with npm, Python 3, desktop OneNote signed in and synced, and at least one of Codex CLI or Claude Code CLI installed on `PATH`. Your Canvas institution must allow API access, and you need a personal Canvas API token.

Run these two commands in PowerShell:

```powershell
git clone https://github.com/argong1/canvas-onenote-local-bridge.git
cd canvas-onenote-local-bridge; powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\setup.ps1
```

Setup asks for your Canvas site URL and token. Token input is hidden; the token is verified against Canvas and stored encrypted for your Windows account. It installs the pinned Canvas MCP package, the OneNote PDF reader, and registers both servers with Codex and/or Claude Code. Restart the clients after setup, or reconnect `canvas-lms` in Claude Code's `/mcp` panel.

## Get a Canvas token

For Eastside Prep, the Canvas site is [https://eastsideprep.instructure.com](https://eastsideprep.instructure.com). Sign in there, then:

1. In Canvas global navigation, select **Account**, then **Settings**.
2. Scroll to **Approved Integrations** and select **+ New Access Token**.
3. Enter a purpose such as `My local Canvas MCP`, choose an expiration date, and select **Generate Token**. Canvas requires an expiration date for student tokens.
4. Copy the token when Canvas displays it. Treat it like your password; Canvas may not show it again.
5. Run `setup.ps1`. At the prompts, enter `https://eastsideprep.instructure.com` and paste the token into the hidden token prompt.

Use a manually generated token only for your own local setup when your school permits this integration method. Instructure documents manual tokens as a testing method, says users must not be asked to generate tokens for an application, and requires OAuth for applications used by multiple users. Canvas Cloud developer keys are issued by an institution administrator. The school must also approve the MCP integration; see the [Canvas API policy](https://www.instructure.com/policies/canvas-api-policy), [Canvas token guidance](https://community.instructure.com/en/kb/articles/662901-how-do-i-manage-api-access-tokens-in-my-user-account), and [Canvas OAuth guidance](https://developerdocs.instructure.com/services/canvas/oauth2/file.oauth). For a different school, use its Canvas site and follow its administrator-approved authentication method.

## Canvas permissions

The Canvas server exposes student actions for assignments, discussions, and quizzes, including uploading and submitting your own assignment work. Canvas itself still enforces the token's permissions. Irreversible deletion tools are blocked. Assignment submissions can be final or consume an attempt, so review the content and confirm the specific submit action when your agent requests it.

The server does not submit, post, or edit anything during setup. Read [docs/SETUP.md](docs/SETUP.md) for token instructions, exact permissions, and troubleshooting.

## Submit a file from disk

The `upload_submission_file` tool takes the file as base64 text inside the tool call, so an agent has to write out every character. That is impractical for slide decks, PDFs, and images. `submit-file.js` reads the file from disk and sends it through the same local Canvas server. Run it from the cloned folder after setup.

Preview first. This reads the assignment and sends nothing:

```powershell
node .\submit-file.js --course 12345 --assignment 67890 --file "C:\path\to\slides.pptx"
```

Then add `--submit` to upload and submit:

```powershell
node .\submit-file.js --course 12345 --assignment 67890 --file "C:\path\to\slides.pptx" --submit
```

The course and assignment IDs are the two numbers in the assignment's address (`/courses/12345/assignments/67890`). Repeat `--file` to attach several files to one submission. After submitting, the script downloads each file up to 10 MB back from Canvas and checks that it matches your copy. The launcher loads your token as usual; the script never reads it.

If you ask an agent to do this, have it show you the preview and get your approval before it adds `--submit`.

## Quiz tools

`quiz-tools.mjs` adds taking your own Classic Quizzes, which the Canvas MCP package does not offer.

- `get_my_quiz_attempt` shows the quiz settings and, if an attempt is open, its questions and saved answers. It starts nothing.
- `start_quiz_attempt` starts an attempt. This uses one up and starts any time limit.
- `save_quiz_answers` saves answers without submitting.
- `submit_quiz_attempt` submits for grading, which cannot be undone.

Starting and submitting require a confirmation flag, so review what your agent is about to do before approving it. The tools are for entering answers you have chosen; check your class rules about using AI with quizzes. New Quizzes and quizzes that require LockDown Browser are not supported.

## OneNote tools

- `list_notebooks` lists local notebooks and their page counts.
- `search_pages` finds pages by title. Deleted pages are left out.
- `read_page` returns page text and attachment names. Highlight, bold, and underline appear as `==text==`, `**text**`, and `__text__`.
- `find_attachments` searches attachment filenames and OneNote page locations.
- `read_pdf` reads an attached PDF by filename. For scanned PDFs it renders up to 50 pages as PNG images in your temporary folder.
- `read_attachment` reads cached PDF, DOCX, PPTX, or TXT files by page ID and exact filename.
- `list_sections` lists sections with their full path and whether a page can be created there.
- `create_page` creates a new page from a section ID, title, and content. In the content, `## Heading` starts a section, `- bullet` makes a list (two spaces per nesting level), and the highlight, bold, and underline markers above are applied.

To keep OneNote responsive, `find_attachments` and `read_pdf` open at most 100 pages per call: pages whose title, section, or notebook match first, then the most recently modified. To reach an attachment on an older page, search by its page title, section, or notebook.

The OneNote bridge uses the Windows desktop app's local COM API. It does not use OneNote web or Microsoft Graph. `create_page`, `edit_page`, and `restore_backup` are the only tools that change OneNote, and OneNote syncs their changes as usual. `create_page` adds a new page and refuses a title already used in the section. Both writing tools handle highlight in any color, text color, bold, italic, underline, strikethrough, superscript, subscript, links, tables, and pictures from files on this computer: `==highlight==`, `{bg:lime}highlight{/bg}`, `{color:red}text{/color}`, `**bold**`, `*italic*`, `__underline__`, `~~struck~~`, `<sup>x</sup>`, `<sub>x</sub>`, `[text](https://example.com)`, `| a | b |` table rows, and `![](C:\full\path.png)`. A backslash keeps a marker character literal. `edit_page` can change anything on an existing page: reword, format, add, delete, move, and indent lines, add pictures and tables, delete images and files, and change the title. It takes the `revision` code from `read_page` and refuses to save if the page's lines changed since then. It cannot delete whole pages. Before every edit it saves the page, with its images, ink, and attached files, to a folder in `OneNoteBridgeBackups` in your user folder. `list_backups` shows them and `restore_backup` recreates one as a new page, leaving the current page alone. Backups older than 14 days are deleted automatically when the bridge starts and after each edit. Both writing tools refuse sections that are read-only, locked, or deleted. Shared Class Notebook areas that your account can write to, such as the Collaboration Space, are allowed, so changes there are visible to other people.

## Troubleshooting

- **No OneNote notebooks or COM errors:** Open desktop OneNote, sign in, and wait for notebooks to sync.
- **Canvas token verification fails:** Confirm the Canvas site URL is the root URL (for example, `https://school.instructure.com`) and the token is valid and allowed by your institution.
- **Python, Node.js, or agent CLI not found:** Install the missing prerequisite, make sure it is on `PATH`, and rerun setup.
- **Tools do not appear:** Restart Codex and Claude Code, or reconnect the server in Claude Code's `/mcp` panel.
- **PDF text extraction fails:** The bridge uses `pdftotext` from Git for Windows first, then Python with `pypdf`. Rerun setup to install `pypdf`.

## Security

Canvas credentials are stored in a Windows DPAPI-encrypted file under your local application data folder and are not written into this repository or passed as a command-line argument. Canvas content is sent to the Canvas site you enter and to the agent when requested. OneNote content is read locally and returned to the agent. Do not commit your token or the generated local settings.

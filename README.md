# Outlook Todoist

Outlook add-in that adds the open email to Todoist as a task - a port of `..\thunderbird-todoist`
(v0.7.2). It uses a personal Todoist API token and **no Microsoft sign-in**, so it needs no Entra
app registration or admin consent (the official Todoist add-in fails here with "Authentication
token exchange failed").

## What it does

An **Add to Todoist** button on a read email opens a pane, which can be pinned so it follows the
selected email. You can set:

- task title and description, pre-filled from a format (`%author%`, `%subject%`, `%msgurl%`, ...)
- due date, project and assignee (assignee shows only for shared projects)
- whether to add the mail content to the description, laid out like the email: paragraphs,
  headings, bold and italics, lists, links and quotes (Todoist has no tables, so a small table
  becomes `a | b` rows)
- whether to add attachments, each uploaded as a comment on the task. Inline images such as
  signature logos are skipped, and OneDrive/SharePoint links are added as link comments.

The gear icon opens Settings: API token, default project, default due date, task format, and
whether mail content is added by default. Settings are stored in the mailbox (Office
roamingSettings), so they follow you to every Outlook - **except the token**.

## How the token is protected

A Todoist personal API token never expires and gives full access to the account, so it is
treated as a secret, not a setting (`scripts/secret.js`):

- **Encrypted with AES-GCM** under a key the browser generates with `extractable: false`. The
  browser's crypto engine holds the key; no script, including this add-in, can read or export
  it, only use it on this origin. That was verified: export is refused with `InvalidAccessError`.
- **It never goes to the mailbox.** roamingSettings are plain text there, readable by mailbox
  admins and by apps with mailbox access. Version 1.0 kept the token there; the current version
  moves it into the encrypted store on first load and deletes the mailbox copy.
- **It's never shown again.** Settings only say whether a token is stored. Typing a new one
  replaces it, and **Forget token** removes it.
- **It's stored per device.** Each browser or Outlook install has its own key, so you enter the
  token once on each one. If that storage is unavailable (private window, blocked site data),
  the token is held in memory for that pane session only and never written in plain text.

What this cannot protect against: code running in the pane can use the token, because it has
to in order to call Todoist. So **whoever can change the hosted files controls the token** -
turn on two-factor sign-in for the account that hosts them. If the token might ever have
leaked, reset it in Todoist (Settings → Integrations → Developer → Issue a new API token). That
invalidates the old one everywhere.

`%msgurl%` opens the email in Outlook on the web. Outlook can change an item's id when a message
moves folder, so add the task before filing the email.

## Files

| File | Purpose |
|---|---|
| `manifest.xml` | What you install in Outlook. It holds the hosting address. |
| `taskpane.html`, `taskpane.css` | The pane |
| `scripts/settings.js` | roamingSettings and the localStorage project cache |
| `scripts/secret.js` | Encrypted token store (non-extractable AES-GCM key in IndexedDB) |
| `scripts/todoist.js` | Todoist API v1 calls |
| `scripts/mail.js` | Reads the email through Office.js |
| `scripts/markdown.js` | Turns the email's HTML into the Markdown Todoist displays |
| `scripts/taskpane.js` | Pane controller |
| `assets/icon-*.png` | Icons (16/32/80 for the ribbon, 64/128 for the add-in list) |
| `index.html` | A placeholder page at the folder URL (the manifest's support link) |

## Hosting (GitHub Pages)

Outlook loads the pane from HTTPS every time it opens. The files are served by GitHub Pages
from the public repository `hceter/outlook-todoist`, at `https://hceter.github.io/outlook-todoist/`.
They contain no token. A Bitbucket repository can't do this unless it is named
`<workspace>.bitbucket.io`.

1. Put this folder's contents at the repository root, so `taskpane.html` is at the top level.
2. Go to Settings → Pages → Deploy from a branch → `main`, `/ (root)`.
3. Check that `https://hceter.github.io/outlook-todoist/taskpane.html` loads.

Every URL in `manifest.xml` points at that address. If the account or repository name ever
changes, update them and bump `<Version>`.

## Install

Outlook → Get Add-ins (or https://aka.ms/olksideload) → My add-ins → Custom Addins →
**Add a custom add-in → Add from file…** → `manifest.xml`. Then open an email and choose
**Add to Todoist**. In new Outlook and on the web it's under the Apps button. The first time,
paste your token from Todoist → Settings → Integrations → Developer, then press **Load projects**
and **Save**.

## Updating

- **Pane or script changes:** push the files. Outlook picks them up the next time the pane
  opens, so there's no reinstall. A hard refresh may be needed if a browser cached the old file.
- **Manifest changes** (buttons, icons, URLs): bump `<Version>`, then remove the add-in and add
  it again.

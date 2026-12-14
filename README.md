# Outlook Drag & Drop (Chrome / Edge extension)

Drag attachments from **Outlook on the web** straight into **File Explorer or the desktop**, instead of using each attachment's Download menu.

Current version: **0.2.6**. Works in the browser and in the installed Outlook web app (PWA).

## Install (developer mode)

1. Download and unzip `outlook-dragdrop-extension-vX.Y.Z.zip` into a new folder (or use the `extension` folder of this repo).
2. Open `chrome://extensions` (or `edge://extensions`) and turn on **Developer mode**.
3. Click **Load unpacked** and choose the folder that contains `manifest.json`.
4. Open Outlook on the web (`outlook.office.com` or `outlook.cloud.microsoft`) and press Ctrl+Shift+R.

To update: remove the old extension, unzip the new version into a **new** folder and load that. The panel title shows the running version.

## Use

- A pastel-yellow pill (black text) appears at the bottom right. Click it to open the panel.
- The top of the panel is a table of the open conversation's emails (newest first): date & time, From, To, subject, number of attachments, days since today. It refreshes when you open another conversation. Click a row to select an email: its attachments scroll to the top of the attachment list and turn light orange. Click an attachment (or a message line in the list) and its email row scrolls to the top of the table and turns light orange.
- **Download selected email (PDF)** saves the selected row (header + body text). **Download whole conversation (PDF)** saves all messages, oldest first. PDFs are text only (no attachments, images or web links); characters outside Western European text print as "?".
- Select an email conversation. The panel lists its attachments, grouped per message with date and sender, in the order Outlook shows them.
- **Drag** a row into an open File Explorer window or onto the desktop. Hover the row for a second first so the file is preloaded.
- **Save** on a message header saves that message's files into a folder you pick. **Save all** creates one sub-folder per message.
- Selecting another conversation rescans automatically. "Show all loaded files" lists everything seen so far.
- **Copy diagnostics** copies technical details (no file names or ids) to paste when reporting a problem.

## How it works

- PDFs are built in the browser by `pdf.js` (no libraries). The email list and bodies come from Outlook's own `/api/v2.0` mail API, using the signed-in session. This is unofficial and was tested only against a mock, not a live tenant.

- A content script runs in the page and reuses the signed-in user's own Outlook session; there is no app registration and the manifest requests no permissions.
- Attachments are listed through Outlook's own mail service (`/api/v2.0`) for the selected conversation. If that is unavailable it falls back to scanning the page and the requests Outlook itself makes.
- Files are fetched ahead of the drag into a `blob:` URL, then handed to the browser with the Chromium-only `DownloadURL` drag format. If a file is not preloaded the drag is cancelled rather than saving a broken file.

## Limits

- Chrome / Edge (Chromium) only.
- Relies on undocumented Outlook behaviour, so an Outlook update can break it.
- Inline images, attached emails and cloud-link attachments are not supported.
- Download policies set by your organization are not bypassed; if a file is blocked, ask your IT team.

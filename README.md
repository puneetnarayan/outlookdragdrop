# Outlook Attachment Drag & Drop (Chrome / Edge)

Drag attachments from Outlook on the web (`outlook.office.com` and `outlook.cloud.microsoft`) straight into a File Explorer window.

## Install (dev)
1. Chrome/Edge → `chrome://extensions` / `edge://extensions` → enable **Developer mode**.
2. **Load unpacked** → select the `extension/` folder.
3. Open Outlook on the web, open an email with attachments.
4. A blue "📎 N attachments" pill appears bottom-right. Open File Explorer yourself, then drag a row from the panel (or the attachment card itself) into it.
5. **Save all to folder…** writes every attachment into a folder you pick (multi-file drag is not supported by the browser mechanism used here).

## How it works
Runs in the page's JS world, observes Outlook's own `service.svc` responses to learn attachment ids/names, and sets Chromium's `DownloadURL` drag data (`mime:filename:url`) so Explorer downloads the file on drop. No permissions, no background worker.

## Unverified (needs testing on a real tenant)
- Outlook's JSON shape (`AttachmentId.Id`, `Name`) and the `/owa/service.svc/s/GetFileAttachment` URL + `X-OWA-CANARY` handling are from memory, not confirmed. If drops produce an HTML file or fail, check the console for `[ODD]` lines and `window.__odd`.
- `DownloadURL` drag-out is a non-standard Chromium feature; verify in current Chrome/Edge on Windows.
- Outlook may change internals at any time; this approach can break.

## Next
PWA (installed Outlook) once the extension is confirmed working.

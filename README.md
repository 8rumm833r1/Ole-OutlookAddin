# Ole-OutlookAddin

Outlook add-in for Notation. Two buttons on an open mail.

## To Ole
One click forwards the open mail, with its attachments, to `ole@notation.design`. Forward only, never a reply. For Outlook on Mac, on the web and on iPhone.

## File to project
Opens the Ole side panel on the right (Mac and web, not iPhone). Click the pin icon at the top of the panel: it then stays open and follows the selected mail.
- Select client and project, adjust the folder label.
- The add-in saves the attachments to
  `Kundendaten / <Client> / <Project> / 1_Input / YYMMDD_Input <Full name of sender>_<Label>`.
- Option: save the email text as an .md file in the same folder.
- "+ New client" and "+ New project" create the folders. A new project gets `1_Input`, `2_WIP`, `3_Output`, `4_Admin`.
- If a project has no `1_Input` folder, the add-in creates it.
- It learns, without AI: after each filing it keeps sender -> client and project, and company domain -> client and project, in `Kundendaten/_ole-memory.json`. Next time it preselects: 1. a project whose name is in the email, 2. the last project of this sender, 3. the last project for the sender's company. A line under the project shows why.
- Status: the button shows "Saving…", then "Saved ✓". A mail that was filed before shows a green notice with date, place and a link, and the button says "File again".
- No AI. The files go from Outlook directly to SharePoint.
- The panel also has "Send to Ole" with an optional note.

## Panel v2 (menu)
The panel opens with a menu: 1 Forward to Ole, 2 Store files, 3 Send email drafted by Ole. A back arrow at the top right returns to the menu. Star a function to make it the default; without a star, the last used function opens for each new mail. Details: `SPEC-panel-v2.md`.

### Send email drafted by Ole
Select a mail from Ole that holds an OLE-MAIL block, then click "Create email". The add-in creates the mail in Drafts (To, CC, BCC, subject, send time, attachments from another mail), opens it, and moves Ole's mail to Archive. You check it and click Send. Needs the Graph permission `Mail.ReadWrite` (delegated, admin consent).

## Files
- `manifest.xml`: upload this file in the Microsoft 365 admin center (Integrated apps).
- `config.js`: recipient, Entra client ID, tenant ID, site and path of the Kundendaten folder, folder names. Never put a sharing link here: the repo is public.
- `commands.js`: the function behind the "To Ole" button.
- `taskpane.html`, `taskpane.js`: the side panel.

## Setup for "File to project"
1. Entra admin center > App registrations > the Ole app > API permissions: add Microsoft Graph, delegated, `Files.ReadWrite.All`. Grant admin consent.
2. `config.js`: site and path of the Kundendaten folder.
3. Microsoft 365 admin center > Integrated apps: update the add-in with the new `manifest.xml`.

## Test
`npm i jsdom@24` in `test/`, then `node test/panel.test.js`. It runs the panel with a simulated Outlook and SharePoint.

Hosted with GitHub Pages from the `main` branch.

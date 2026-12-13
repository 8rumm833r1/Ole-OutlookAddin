# Ole panel v2: menu, default function, "Send email drafted by Ole"

Status: live since 2026-12-12 (PR #1, #2). Open work: see ROADMAP.md.
UI draft (clickable): https://claude.ai/artifact/JhHQVXgGfcV39MDRy2fGqf

## 1. What changes

The side panel becomes a menu with functions. Today's panel content moves into functions 1 and 2. Function 3 is new.

| # | Function | State |
|---|---|---|
| 1 | Forward to Ole | exists ("Send to Ole" in the panel, "To Ole" button) |
| 2 | Store files | exists ("File to project") |
| 3 | Send email drafted by Ole | new |
| … | more later | |

The "To Ole" ribbon button (`commands.js`) stays as it is.

## 2. Navigation

- **Menu:** a list of the functions. One row per function: number, name, one-line hint, chevron. A star button at the right end of each row.
- **Function screen:** title at the top left. At the top right: a "Default" star toggle and a back arrow (44 × 44 px). The back arrow goes to the menu.
- **Bottom bar (all screens):** the selected mail (subject, number of attachments).
- New functions are added as rows. No other menu levels.

## 3. Default function

Goal: bulk work with one click per mail. The panel is pinned and follows the selected mail (`ItemChanged`).

When a new mail is selected, the panel opens:
1. the **starred** function, if one is starred; else
2. the **last used** function; else
3. the menu.

- One star at most. Tap the star again to remove it.
- The back arrow always shows the menu. It does not change the default.
- Store `defaultFn` and `lastFn` in `Office.context.roamingSettings`, so they follow Iwan to other devices.
- A line under the menu says which default is active: "Default: Store files (starred)" or "Default: last used (Store files)".

## 4. Function 3: Send email drafted by Ole

### 4.1 Flow

1. Ole sends Iwan a mail (from ole@notation.design to Iwan only). Ole never sends mail to anybody else.
2. The mail has a readable text first, then one OLE-MAIL block at the end.
3. Iwan selects that mail. The panel opens function 3 (or he picks it).
4. The panel reads the block and shows: To, CC, BCC, subject, send time, attachments, and a text preview.
5. Iwan clicks **Create email**. The add-in:
   1. creates a draft in Iwan's mailbox with Graph (all fields, attachments, send time). Ole (the `recipient` in config.js) is always added to BCC, so Ole sees what went out;
   2. opens the draft with `Office.context.mailbox.displayMessageForm(draftId)`;
   3. moves Ole's mail to the Archive folder.
6. Iwan checks the mail and clicks Send. The add-in never sends a mail by itself.

### 4.2 Block format

Plain text in the mail body, between two marker lines. JSON inside.

```
<<<OLE-MAIL
{
  "v": 1,
  "to": ["hans.muster@example.com"],
  "cc": ["anna.beispiel@example.com"],
  "bcc": [],
  "subject": "Invoice 2026-042 unpaid",
  "send_at": "2026-12-14T08:30:00+01:00",
  "attachments": [
    { "name": "Invoice-2026-042.pdf", "source_internet_message_id": "<ABC123@example.outlook.com>" }
  ],
  "body": "Hello,\n\nInvoice **2026-042** is still unpaid.\n\n- The due date was 16.10.2026.\n- Which charge option did your bank use?\n\nKind regards,\nIwan"
}
OLE-MAIL>>>
```

| Field | Required | Rule |
|---|---|---|
| `v` | yes | format version, now 1 |
| `to` | yes | at least one address |
| `cc`, `bcc` | no | lists of addresses |
| `subject` | yes | final subject line |
| `send_at` | no | ISO 8601 with offset. Empty = send when Iwan clicks Send |
| `attachments` | no | files to take from another mail in Iwan's mailbox (see 4.4) |
| `body` | yes | text with `\n` line breaks. Only `**bold**` and lines that start with `- ` (bullets) |

Parsing:
- Read the body as text (`item.body.getAsync(Office.CoercionType.Text)`).
- Take the text between the last `<<<OLE-MAIL` and `OLE-MAIL>>>`.
- If there is no block, or the JSON is invalid, or a required field is missing: show "No valid Ole draft in this mail" and the reason. Do not create a draft.
- Check every address with a simple pattern. Show a red line for a bad one.

### 4.3 Formatting rule

Mail clients show styled HTML differently. So the add-in writes minimal HTML only:
- a line becomes text plus `<br>`; an empty line becomes an empty line;
- `**x**` becomes `<b>x</b>`;
- consecutive `- ` lines become one `<ul><li>…</li></ul>`;
- no font, size, color, margin or class attributes; no `<p>` (it adds spacing in some clients).

Iwan's own default font then applies. Escape `<`, `>` and `&` in the text before the conversion.

### 4.4 Attachments

For each entry in `attachments`:
1. Find the source mail in Iwan's mailbox: `GET /me/messages?$filter=internetMessageId eq '<id>'`.
2. If not found: search by file name (`$search="attachment:<name>"`), newest first.
3. Take the attachment with the same name (`GET /me/messages/{id}/attachments`).
4. Add it to the new draft (`POST /me/messages/{draftId}/attachments`, fileAttachment, base64). Files over 3 MB: not attached in v1 of the build; the panel names them so Iwan adds them by hand.

Files that Ole makes (for example an invoice PDF from Infinity) cannot be attached to Ole's mail by Ole's connector. So Ole uploads them to the folder `Ole_Outbox` (config `oleOutboxPath`) in the main library of the Geschaeftsdaten site, and names them in the block:

```
"attachments": [{ "name": "Invoice-2026-042.pdf", "sharepoint_path": "Ole_Outbox/Invoice-2026-042.pdf" }]
```

The add-in takes such a file only if the selected mail is from Ole (`config.recipient`) and the path is inside `Ole_Outbox`. Before the search above, the add-in also checks the attachments of the selected mail itself.

If a file is not found: create the draft without it and show "Not found: Invoice-2026-042.pdf. Add it by hand." in the panel.

### 4.5 Send time

If `send_at` is set, the draft gets the MAPI deferred send time, so Exchange holds the mail until then after Iwan clicks Send:

```
"singleValueExtendedProperties": [
  { "id": "SystemTime 0x3FEF", "value": "<send_at in UTC>" }
]
```

The panel shows the time in local time. If `send_at` is in the past: show a warning and leave the field out.

### 4.6 Archive

After the draft is created and opened: `POST /me/messages/{oleMailId}/move` with `{"destinationId": "archive"}`.
Get the Graph id of the selected mail with `Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0)`.
If the move fails: show a short notice. The draft stays valid.

Known risk: if Iwan closes the draft without sending, Ole's mail is already in Archive. It is not lost.

### 4.7 Permissions

- Graph, delegated: add `Mail.ReadWrite` (create draft, read attachments, move mail). `Mail.Send` stays for function 1. `Files.ReadWrite.All` stays for function 2.
- Entra admin center > App registrations > the Ole app > API permissions: add `Mail.ReadWrite`, grant admin consent.
- Narrow the file access: replace `Files.ReadWrite.All` with `Sites.Selected`, and grant the Ole app write access to the Geschaeftsdaten site only (Graph: `POST /sites/{siteId}/permissions`, role `write`, done once by an admin). A stolen token then reaches one site, not all files.
- Manifest: `ReadItem` is enough for the panel. Requirement set: Mailbox 1.3 stays; `displayMessageForm` and `convertToRestId` are in 1.1/1.3.

## 5. Security

- The add-in code is public by design (GitHub Pages). It holds no secrets. Never put a sharing link, token or client data in the repo.
- `main` is protected: changes go live only through a pull request. Two-factor sign-in is on for GitHub.
- Option for later: private repo, hosted on Azure Static Web Apps (free plan).

## 6. What Ole (Claude) does

- Every mail draft that Iwan must send goes to Iwan as a mail with the readable text and one OLE-MAIL block.
- The body follows 4.3: plain text, only bold and `- ` bullets.
- Ole sends to Iwan only. Never to an external address.

## 7. Tests

Extend `test/panel.test.js` with:
- menu → function → back arrow → menu;
- default: starred beats last used; no star → last used; nothing → menu; values read from and written to roamingSettings;
- block parsing: valid block; no block; broken JSON; missing `to`; two blocks (take the last);
- formatting: bold, bullets, escaping of `<` and `&`, no `<p>`;
- Create email: Graph calls in order (create draft, attachments, open, move), deferred send time in UTC, missing attachment → draft without it plus notice.

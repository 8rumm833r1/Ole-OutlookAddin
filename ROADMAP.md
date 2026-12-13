# Ole add-in: roadmap

One list for all work on the add-in. Claude updates it at the end of each task.
Order: Now, Next, Later, Ideas, Done. Newest done on top.

## Now

- **Test panel v2 in Outlook.** Menu, default star, function 3. PR #2 (script cache) is merged. Iwan: close Outlook completely, open it again, click through the menu. If a click does nothing: screenshot to Claude.

## Next

1. **Narrow file access.** Replace `Files.ReadWrite.All` with `Sites.Selected`, write access to the Geschaeftsdaten site only. Spec 4.7. Needs Iwan in Entra (iwan-adm) and one admin call to grant the site.
2. **Function 3: attachments over 3 MB.** Today the panel names them and Iwan adds them by hand. Use an upload session.
3. **Delete the duplicate Entra app** "To Ole" that the add-in does not use. Check its client ID first: the add-in uses the one in `config.js`.

## Later

- Private repo, hosted on Azure Static Web Apps (free plan). Spec 5.
- Function 2 on iPhone (today: Mac and web only).

## Ideas (not decided)

Add Iwan's new function ideas here. Each idea: one line, date, the problem it solves.

- 261213 **Function 4 "Log contact" (CRM).** Problem: no follow-up on proposals, no list of contacts. One click on a mail writes the person to one Excel list in SharePoint (name, company, address, last contact, subject) and sets a follow-up date. The panel shows the last contact and the open follow-up for the selected mail. No AI. Open: the list (file, place, columns) is defined in the Claude project "Notation Marketing and Strategy". Build only after the list exists.

## Done

- 261213 Panel start-up made robust: buttons work even if no mail is selected or the mail cannot be read; errors show in the status line. Script version v=4.
- 261213 Function 3 attaches files from the Ole outbox folder (`sharepoint_path`), only for mails from Ole. Skill `/DraftMail` makes every chat use this format. Setup: Iwan creates `Ole_Outbox` in the Geschaeftsdaten main library and shares it with Ole (edit).
- 261212 Ole icon v2, manifest 1.2.2.0 (PR #3, #5).
- 261212 Roadmap and CLAUDE.md added; spec status set to live.
- 261212 Ole always in BCC on mails from function 3.
- 261212 Script cache fix (`?v=2`), bullets without extra space (PR #2).
- 261212 Panel v2: menu, default function (star or last used), function 3 "Send email drafted by Ole", Mail.ReadWrite in Entra (PR #1).
- 261212 GitHub two-factor sign-in on, `main` protected.
- 261210 Saving / Saved state, notice for a mail that was filed before.
- 261210 Learning without AI: sender, company domain, project name in the mail (`_ole-memory.json`).
- 261209 Panel can be pinned and follows the selected mail (manifest 1.2).
- 261209 Function 2 "Store files": `Kundendaten / Client / Project / 1_Input / YYMMDD_Input Name_Label`, new client and project, `.md` of the mail.
- 261202 "To Ole" button: forwards the open mail to Ole.

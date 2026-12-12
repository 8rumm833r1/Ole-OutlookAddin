# Ole Outlook add-in: rules for Claude

Read this first in every chat about the add-in. Then read `ROADMAP.md`.
Read the sections of `SPEC-panel-v2.md` that the task touches.

## What this is

Outlook add-in of Notation (Iwan Hänggi). Hosted with GitHub Pages from `main`.
- `commands.js`: "To Ole" ribbon button, forwards the mail to Ole.
- `taskpane.html`, `taskpane.js`: the Ole side panel (menu with functions).
- `config.js`: public IDs and folder settings. No secrets.
- `manifest.xml`: Iwan uploads it in the Microsoft 365 admin center.
- `test/panel.test.js`: simulated Outlook and SharePoint (jsdom).

## Start of a task

1. Read `ROADMAP.md`. Find the item. If the task is not on it, add it before you start.
2. Read the related spec section.
3. Say in one line what you will change.

## End of a task (always)

1. Run the test: `npm i jsdom@24` in `test/`, then `node test/panel.test.js`. All checks must pass. Add checks for new behaviour.
2. Update `ROADMAP.md`: move the item to Done with the date (YYMMDD). Add new open points.
3. Update `SPEC-panel-v2.md` if the behaviour changed.
4. If `taskpane.js` or `config.js` changed: raise `?v=` in `taskpane.html` by one (Outlook caches scripts).
5. If `manifest.xml` changed: raise `<Version>`. Tell Iwan to upload it (account iwan-adm, admin center > Settings > Integrated apps).
6. `main` is protected. Push a branch and open a pull request. Iwan merges.

## Rules

- The repo is public. Use example data only (Hans Muster, example.com). Never a real address, a sharing link, a token or client data.
- "Store files" (function 2) uses no AI. Files go from Outlook to SharePoint only. Do not change this: it is the NDA-safe path.
- Ole never sends mail to other people. Function 3 only creates a draft; Iwan clicks Send.
- New permissions in Entra: name them and explain why. Iwan grants them (account iwan-adm).

## How to talk to Iwan

- Answer first. Short. Simple English (ASD-STE100 style).
- One recommendation. An alternative only if the decision is close or cannot be undone.
- One question at a time. Tell him about risks directly.

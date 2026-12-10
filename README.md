# Ask AUM

An Outlook add-in for putting questions to AUM by email. It shows each person the AUM skills they may ask about, with suggested questions, and opens the email ready to send. AUM itself is in `shuklz/AUM` (private); its plan for this add-in is `docs/ASK_AUM_PLAN.md` there.

This repo holds code only: no names, no skill lists, no questions. Everything a person sees comes from their own menu file at run time.

## How it works

1. AUM publishes one `<email>.json` per user to the AUM-Users SharePoint site, shared read-only with that user alone.
2. The pane signs in as the person using Outlook (MSAL.js, nested app authentication) and reads their own file through Microsoft Graph with their own token.
3. They pick a skill, then a question (or type one). The pane opens a new email to AUM's mailbox with `[Skill]` in the subject, or fills the draft they opened it from if that draft is still blank. They press Send.
4. AUM checks the sender against its own user list before answering, as for any email. The add-in only makes asking easy; it is not the security.

## Files

- `taskpane.html`, `taskpane.css`, `taskpane.js`: the pane.
- `ask.js`: the parts with no Outlook in them (file name, subject line, checking a menu), tested with Node. Keep `subjectFor` in step with `subject_for` in AUM's `questionbank/store.py`.
- `config.js`: the app registration, tenant and library. Identifiers only; a browser app can hold no secret.
- `auth.html`: sign-in for an Outlook without nested app authentication, opened in an Office dialog. **Not yet tried in a real Outlook.**
- `commands.html`: the function file the manifest must name; it does nothing.
- `manifest.xml`: what IT deploys (or what is sideloaded for a test).
- `vendor/msal-browser.min.js`: Microsoft's `@azure/msal-browser` 5.31.1 (MIT), kept here so the pane loads no third-party CDN but Office's own `office.js`.
- `test/`: `node --test test/`, and `demo-menu.json`, a made-up menu.

## Trying it

- Without Outlook: serve the folder (`python3 -m http.server 8765`) and open `http://localhost:8765/taskpane.html?demo`. It shows the made-up menu, and Compose shows the email instead of opening it.
- In Outlook: once the pages are on GitHub Pages, sideload `manifest.xml` (Outlook on the web: <https://aka.ms/olksideload>, Add a custom add-in, Add from file). Open a message and press Ask AUM.

## What the app registration needs (Corporate IT)

On the Ask AUM registration (`config.js` has its client ID), under Single-page application redirect URIs:

- `brk-multihub://shuklz.github.io` (nested app authentication)
- `https://shuklz.github.io/AUM-Ask/auth.html` (the fallback sign-in)

Delegated `Files.Read.All` and `User.Read`, with admin consent.

## Changing it

A change to the pages goes live when it is pushed. A change to `manifest.xml` (a new button, a new address) needs its `<Version>` raised and IT to deploy it again.

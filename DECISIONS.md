# MJ Dashboard - decisions, findings, open items

Read this before re-discussing anything. Code notes are in `CLAUDE.md`.

## Architecture (decided)
- Dashboard page hosted on GitHub Pages (`docs/index.html`, repo r3u-software/mj-dashboard, Pages serves `/docs`). Local PowerShell backend does the Outlook scanning and answers the page.
- Backend is delivered as a self-extracting `docs/MJ_Dashboard_Backend.bat` (built by `build.ps1`), downloadable from a button on the page. Company laptop: no admin rights, ever.
- **Transport: plain `http://localhost:47615`.** Browsers treat localhost as secure, so the HTTPS page may call it: no certificate, no Windows prompt. The first design used a self-signed HTTPS cert in the CurrentUser store; it worked but Windows shows an unavoidable "install root certificate" prompt, so it was dropped. `-Https` remains as an optional fallback only.
- Only the Pages origin may read (CORS + Origin check), plus a per-run token. Safari blocks http-localhost; Chrome/Edge/Firefox are fine. Chrome may show a one-time "local network access" prompt - the user must allow it.
- Page detects the backend by polling `/status`; if the backend restarts (new `runId`) the page reloads itself.

## Pairing code (decided 2026-12-12)
- The origin check alone was not enough: every GitHub Pages site of r3u-software shares the origin `https://r3u-software.github.io`, and `/status` handed the token to that origin, so any of those sites could read the mail list or call `/open`.
- Fix: the backend makes a random 8-character code at start (shown in its window only); every data request must carry it. The page asks for it once per backend start. 20 wrong tries make a new code (stops guessing). Other people will run the tool too, so the code must stay simple to type: no 0/O or 1/I/L, dash and case ignored.
- The code is kept in sessionStorage only, never localStorage (localStorage is shared by every site on the github.io origin).
- The full fix for the shared origin would be a custom domain or a separate GitHub account for this page; not done.

## Auto-sync (decided + bugs already found - do not re-introduce)
- Every 30 s after the first full scan; new mail is added without a rescan and a toast shows the count.
- BUG 1: filtering by "received since last check" misses mail Outlook downloads late (it keeps the old ReceivedTime). Now: when a folder's item count changes, re-read newest-first for 7 days and keep unseen EntryIDs.
- BUG 2: never use `Items.Restrict` with dates - Outlook parses the text with Windows regional settings (dd/MM vs MM/dd) and silently returns wrong counts (seen on en-PH). Compare ReceivedTime in PowerShell instead.
- BUG 3: meeting invites are Outlook class 53, not 43, so they were skipped by the scan and the sync. "Email" now = classes 43, 53, 54, 55, 56, 46.
- If Outlook is closed the backend restarts it in the background (max once a minute). Outlook may keep running hidden after its window closes (COM reference) - normal.
- Scan reads only Inbox folders and their subfolders of every mailbox in the profile (skips Deleted, Junk, Drafts, Sent, etc.).

## How it was tested
- Tested on the dev PC: HTTP/CORS/token behaviour, demo mode (`-Demo`), page rendering, the "backend not found" panel, sync logic against a live Outlook (read-only), meeting-invite fix confirmed by the user on the work laptop.
- The `-Https` path and the Windows trust prompt were exercised once by the user (works), not by automated tests.
- Test approach: `-Demo -NoBrowser -Port <other> -AllowOrigin http://localhost:<port>` plus a local `python -m http.server` copy of the page. Do not kill the user's own running backend (it holds port 47615).

## Open items / ideas not built
- "Start backend" button on the page via a per-user custom URL protocol (`mjdashboard://start`, registered in HKCU on the first `.bat` run, no admin). Browser shows its own confirmation each time unless the user ticks "always allow". Agreed in principle; the user asked for a visual explanation first; not built.
- DECIDED 2026-12-12: the `.bat` no longer opens the dashboard tab (it duplicated the tab when started from the page). `backend.ps1 -OpenBrowser` restores it. Side effect: started from the desktop, the user opens the page themselves. Not yet pushed to GitHub Pages.
- CSV is written only for the first scan, not for synced mail.
- Mail delivered more than 7 days late is not picked up by sync.
- Not verified: HTTPS fallback on a locked-down machine whose policy blocks the trust prompt.

## 2026-12-12 - TCS processing error report (built, not pushed to GitHub yet)
- Dashboard: new "Generate TCS report" button (ticked categories; categories that look like TCS get a "TCS" tag). It hands the emails to `tcs.html` through localStorage (same origin) and opens it in a new tab.
- Backend v2.3: `/tcs/mail` (full body + attachments: pictures, PDF, TIF read with the built-in Windows text recognition; xlsx/docx/txt as text; temp files deleted) and `/tcs/lists` (reads `TCS Lookup Lists.xlsx` from the .bat folder, a "TCS Processing Error" sub-folder, or Downloads). Still read-only, no admin.
- `tcs.html`: one editable row per email in the 2026 sheet's column order, expandable email + zoomable attachment viewer + source log, Export to Excel in the 2026 sheet layout.
- Real supplier data lives only in the Drive xlsx on the user's PC, never in this public repo.
- Tested against the demo backend only (-Demo draws one invoice picture). NOT yet tested against real Outlook mail, real TIF/PDF attachments, or the live GitHub Pages site.

## 2026-12-13 TCS report: thread attachments and amount picking
- Backend `/tcs/mail` now also reads the attachments of other mails in the same Outlook conversation (up to 6, newest first; `GetConversation`, with a `ConversationTopic` search in the mail's folder and Sent Items when conversation view is off). Their pictures are captioned "[earlier mail <date>, <sender>] ...".
- The same picture repeated in several mails of a thread is shown once (MD5 of the file). Limit raised from 14 to 24 pictures per email, with a note when it is hit.
- OneDrive / SharePoint links in the body get a note: they are links, not files, and cannot be downloaded.
- Amount (Inv Amt): a figure that appears in both the email text and a picture wins. If the picture was read with one confusable digit wrong (8/3, 0/8, 1/7 ...) the email's figure is used and the page says so. A figure named in the email wording is next; a picture-only labelled total is last. Inv Amt always stays an orange "check" cell: it may be a price difference, not the invoice total.
- Not verified on real Outlook mail: conversation lookup depends on the store (it can be off for PST / IMAP stores).

## 2026-12-13 TCS supplier list: default link kept out of the public repo
- The Drive file link is NOT put in the public page. The backend looks for a one-line text file `TCS list link.txt` (lines starting with # are ignored) in the same places it looks for `TCS Lookup Lists.xlsx` (the .bat folder, a "TCS Processing Error" folder, the Drive for desktop folder, Downloads).
- Order: link pasted on the page > `TCS list link.txt` > a local copy of the .xlsx. A bad or offline link falls back to the local copy.

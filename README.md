# checkOut for Outlook

The real Outlook add-in: plain HTML, CSS and JavaScript with no build step, so no Node.js is needed.

## What it does
- **Reading an email: "Send checkOut link"** (on the message toolbar).
  - Reads only that email: the sender, the date it arrived and its text.
  - Suggests:
    - the apartment ("Apartment 4B", "Apt 12", "Unit 3C", "#14B");
    - what kind of email it is: moving out, asking about leaving, or something else. Staff can change it.
  - Opens a reply with the agreed wording and the checkOut link button, for staff to check and send.
  - When a resident is only asking about leaving, the reply offers a chat with the property manager and has no link.
- **Writing a new email: "Add checkOut link"** (on the compose toolbar).
  - This is for notice given by text, letter or in person.
  - Staff type the resident's email, name and apartment and the date notice was provided. The add-in fills in that email's recipient, subject and text, above any signature.
  - "Copy link to send by text" is always offered.
- **Pinned with no email selected:** the same form opens a new email instead.
- **Remembers** each resident it's used for (email, name and apartment), so they fill in next time. It keeps up to 200, in the mailbox's own add-in settings.
- **First run** asks for the building name, an optional sign-off and the checklist address.

It never sends anything by itself. The permission is `ReadWriteItem`: the add-in can read and write only the item that's open, not the rest of the mailbox.

## Files
| File | What it is |
|---|---|
| `manifest.xml` | The template that tells Outlook about the add-in. Its addresses are placeholders (`https://YOUR-HOST`). |
| `taskpane.html`, `taskpane.js` | The panel. |
| `commands.html` | An empty page the manifest requires. |
| `support.html` | The help page linked from the manifest. |
| `checklist.html` | A copy of `../move-out-notice.html`, used as the demo checklist when no checklist address is set. Copy it again when the form changes. |
| `assets/` | Icons and the door image used in the email button. Redraw them with `tools/make-icons.ps1`. |
| `tools/set-host.ps1` | Writes `manifest.hosted.xml` with your real address. |

## Try it without Outlook
Open `taskpane.html` in a browser. With no Outlook connection it runs as a demo with an example email. The dark bar at the top switches between:
- reading an email;
- writing a new email;
- pinned with no email.

## Put it into your own Outlook
1. **Host this folder on HTTPS.** Outlook only loads add-ins from HTTPS addresses. The simplest free option, with no tools needed:
   1. Create a GitHub account and a new **public** repository, for example `checkout-addin`.
   2. Choose "Add file", then "Upload files", and drag in everything in this folder.
   3. In the repository's settings, open **Pages**. Set the source to "Deploy from a branch", choose `main` and `/ (root)`, and save.
   4. After a minute it's live at `https://YOUR-GITHUB-NAME.github.io/checkout-addin/`. Open `.../taskpane.html` there to check it loads.

   Cloudflare Pages or Netlify, both with folder upload, work the same way.
2. **Write the manifest for that address.** In PowerShell, in this folder, run:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\tools\set-host.ps1 -Url https://YOUR-GITHUB-NAME.github.io/checkout-addin
   ```
   This creates `manifest.hosted.xml`. Upload that file to Outlook, not `manifest.xml`.
3. **Add it to Outlook.**
   1. In Outlook on the web, open any email.
   2. Choose **Apps** (or the "…" menu), then **Add apps**.
   3. Open **My apps**, then **Add a custom app**, then **Add from file**, and pick `manifest.hosted.xml`.

   The direct link `https://aka.ms/olksideload` opens the same screen. Once added, the add-in also appears in the new Outlook for Windows and in classic Outlook for the same account.
   
   Work accounts: if "Add a custom app" is missing, the organization's admin has turned it off. They can deploy the manifest for chosen users instead, in the Microsoft 365 admin center under **Settings**, then **Integrated apps**.
4. **Use it.** Open a resident's email and press **Send checkOut link**. The first time, enter the building name.

After changing any file, upload it to the repository again. Outlook picks up the new version, sometimes only after Outlook is restarted. Re-add the manifest only when `manifest.xml` itself changes, and raise its `<Version>` when it does.

## Not built yet (needs a backend)
- **Notices aren't recorded anywhere** except in the email that's sent. The reference (`MO-XXXXXX`) is made in the add-in.
- **The link isn't signed and doesn't expire.** It carries the reference, building, apartment and notice date, but never the name or email. The checklist doesn't read these yet: the demo checklist still shows its example resident.
- **No staff sign-in, accounts or billing.**
- **Shared mailboxes:** the manifest turns on `SupportsSharedFolders`. Test this early, since support varies between Outlook versions.
- **The manifest hasn't been checked with Microsoft's validator**, which needs Node.js (`npx office-addin-manifest validate manifest.hosted.xml`). Outlook checks it when you add it and names any problem.

checkOut is not affiliated with Microsoft.

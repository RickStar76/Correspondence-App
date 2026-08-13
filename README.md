# ACC Correspondence Outlook Add-in

Adds a "Send to ACC" button when reading an email in Outlook. Clicking it opens
Outlook's native Forward window, pre-addressed to the selected project's ACC
Correspondence inbox. You review the forward and click Send in Outlook to
finish submitting it into ACC.

## Files

- `manifest.xml` — tells Outlook where to find the add-in and adds the ribbon button.
- `taskpane.html` / `taskpane.css` / `taskpane.js` — the panel UI shown when you click the button.
- `config.json` — the list of projects and their Correspondence email addresses. **This is the file you edit whenever a project is added.**
- `assets/` — icons for the ribbon button.

## One-time setup

1. **Upload these files to GitHub Pages** (or any HTTPS host):
   - Create a GitHub repository.
   - Upload every file in this folder (keep the `assets` folder structure).
   - In the repo, go to **Settings → Pages**, set the source to your main branch, save.
   - GitHub will give you a URL like `https://YOUR_USERNAME.github.io/YOUR_REPO/`.

2. **Update the URLs in `manifest.xml`**:
   - Replace every occurrence of `REPLACE_WITH_YOUR_GITHUB_USERNAME` and
     `REPLACE_WITH_REPO_NAME` with your actual GitHub username and repository name.
   - Re-upload the corrected `manifest.xml` to the same repository.

3. **Sideload the add-in in Outlook**:
   - Outlook desktop: **Get Add-ins → My add-ins → Add a custom add-in → Add from file** → select your corrected `manifest.xml`.
   - Outlook on the web: **Settings (gear) → Get Add-ins → My add-ins → Add from file**.

## Adding a new ACC project

ACC does not expose the Correspondence email address through any API, so this
step is manual no matter what:

1. In ACC, open the project → **Correspondence → Settings**, and copy the
   project's unique Correspondence email address.
2. Edit `config.json` in this repo (GitHub lets you edit text files directly
   in the browser — open the file, click the pencil/edit icon, save).
3. Add a new entry to the `projects` array:

```json
{
  "name": "New Project Name",
  "correspondenceEmail": "the-address-you-copied@mail.correspondence.autodesk.com"
}
```

4. Commit the change. The dropdown in the add-in updates automatically the
   next time someone opens the task pane — no redeploy of the other files needed.

## Known limitations

- Requires the user to click **Send** in Outlook after the Forward window
  opens (semi-automatic by design — avoids needing a Microsoft Entra app
  registration and Graph API permissions).
- `Office.context.mailbox.item.forward` requires Outlook to support Mailbox
  requirement set 1.9+ (current Outlook desktop, web, and Mac all qualify;
  older Outlook 2016 builds may not — verify in your environment).
- No verification that ACC actually ingested the message; that confirmation
  currently has to be checked manually in the ACC Correspondence tool.

# Summon Sign-Off — Outlook add-in project

Your collection is included in `signoffs.json` (47 entries). I corrected the obvious spelling/spacing in two entries: “Taco Bell drive-through” and “Dorito dust”; the meaning is unchanged.

## Important: host the web app before sideloading
Outlook add-ins load their task pane from an HTTPS website. The manifest currently contains the placeholder `YOUR-GITHUB-USERNAME`. It will not install successfully until you publish these files and replace that placeholder with your GitHub Pages username.

### Publish with GitHub Pages
1. Create/sign in to a GitHub account and create a public repository named `summon-signoff`.
2. Upload the contents of this folder (keep the `assets` folder).
3. In the repository, open **Settings → Pages**.
4. Under Build and deployment, choose **Deploy from a branch**, select `main` and `/ (root)`, then Save.
5. Wait for GitHub Pages to publish the site. The site URL should be `https://YOUR-GITHUB-USERNAME.github.io/summon-signoff/`.
6. In `manifest.xml`, replace every occurrence of `YOUR-GITHUB-USERNAME` with your actual GitHub username. Save the file.

### Install in New Outlook
1. In Outlook, open **My add-ins → Add a custom add-in → Add from File**.
2. Select the updated `manifest.xml`.
3. Open a new message. Look for **Summon Sign-Off** on the message ribbon.
4. Open it, click in the email body where the sign-off should go, then click **Insert into email**.

The add-in shuffles the list so every entry is used once before the collection repeats. The current shuffled position is stored in the browser's local storage.

## Notes
- This is a personal prototype. The task pane needs internet access to load from GitHub Pages and the Office.js CDN.
- The add-in inserts at the current cursor position. Click in the message body before pressing Insert.
- You can edit `signoffs.json` to add or remove sign-offs, then upload the updated file to GitHub.
- If Outlook rejects the manifest, send the exact error message; manifest support can vary by Outlook build and account.

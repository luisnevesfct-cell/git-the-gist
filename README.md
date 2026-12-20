# Git the gist

An Outlook add-in, built on Microsoft's Office Add-in task pane template (Yeoman generator, JavaScript, XML manifest), that will save Outlook email messages as Markdown notes for Obsidian.

## Current status

This repository holds the **unmodified starting template**. It installs and builds successfully, but it does not yet export anything to Obsidian. At present it:

- adds a **Show Task Pane** button to the ribbon when a message is open in read mode;
- displays the subject of the selected message when **Run** is pressed in the task pane;
- adds a **Perform an action** button that shows an informational notification.

## Repository structure

| Path | Purpose |
|---|---|
| `manifest.xml` | Add-in manifest: identity, permissions, ribbon buttons and the URLs Outlook loads |
| `src/taskpane/` | Task pane user interface (`taskpane.html`, `taskpane.css`) and logic (`taskpane.js`) |
| `src/commands/` | Function file for ribbon commands that run without a task pane |
| `assets/` | Icons referenced by the manifest |
| `webpack.config.js` | Build and local HTTPS development server configuration |
| `package.json` | Dependencies and npm scripts |

## Prerequisites (on every computer)

1. **Node.js** LTS release (which includes npm): <https://nodejs.org>
2. **Git**: <https://git-scm.com>
3. A **Microsoft 365 account** whose tenant permits custom add-ins to be sideloaded. Some university tenants disable this; if the upload option is missing, ask your Microsoft 365 administrators.
4. Access to this repository on GitHub (it is public, so no sign-in is needed to clone it).

## Hosted version (recommended): use it on any computer

The add-in is built and published automatically to **GitHub Pages** at <https://luisnevesfct-cell.github.io/git-the-gist/> by the workflow in `.github/workflows/deploy-pages.yml`, every time a commit reaches `main`. No local server, Node.js or certificate is needed to *use* it.

1. Download the hosted manifest: <https://luisnevesfct-cell.github.io/git-the-gist/manifest.xml> (save it as `manifest.xml`).
2. Sideload it once, following Microsoft's guide, [Sideload Outlook add-ins for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing): open the **Add-ins for Outlook** dialogue, choose **My add-ins**, then **Add a custom add-in** and **Add from file**, and select the downloaded file.
3. Open any email message; the add-in buttons appear on the ribbon or under the **Apps** menu.

Sideloading is tied to your mailbox, so the add-in then appears wherever you use Outlook (web, new Outlook for Windows, Mac). Code changes pushed to `main` go live within a few minutes without sideloading again; only changes to the manifest itself (for example new buttons or permissions) need the manifest to be removed and added again.

Do not sideload both the hosted and the local manifest at the same time: they share the same add-in ID.

### One-off GitHub setting

In the repository, go to **Settings > Pages** and set **Source** to **GitHub Actions**. Progress of each deployment is shown under the **Actions** tab.

## Local development

Use this only when changing the code and you want to test before publishing.

### Setting up on a new computer

```bash
git clone https://github.com/luisnevesfct-cell/git-the-gist.git
cd git-the-gist
npm ci
npx office-addin-dev-certs install
```

`npm ci` installs the exact dependency versions recorded in `package-lock.json`. The certificate command creates and trusts a local HTTPS certificate, because Outlook only loads add-ins over HTTPS. You will be asked to approve the certificate the first time on each machine. The certificate is stored in your user profile, not in this repository, and must never be committed.

### Running and sideloading the local version

#### Outlook on the web or the new Outlook for Windows

1. Start the local development server and leave it running:

   ```bash
   npm run dev-server
   ```

2. In a browser, open <https://localhost:3000/taskpane.html> once to confirm the certificate is trusted.
3. Sideload `manifest.xml` from the root of this folder, as described above (after removing the hosted add-in).
4. Open any email message; the add-in buttons appear on the ribbon or under the **Apps** menu.

The root `manifest.xml` points to `https://localhost:3000`, so this version only works on a computer where `npm run dev-server` is running.

#### Classic Outlook desktop (Windows)

```bash
npm start   # builds, starts the dev server and sideloads automatically
npm stop    # stops the server and removes the sideloaded add-in
```

## How hosting works

- The root `manifest.xml` always uses `https://localhost:3000` URLs, for local development.
- `urlProd` in `webpack.config.js` is set to `https://luisnevesfct-cell.github.io/git-the-gist/`. During `npm run build`, webpack copies the manifest into `dist/` and replaces every `localhost` URL with that address.
- The GitHub Actions workflow runs `npm ci` and `npm run build`, then publishes `dist/` to GitHub Pages.
- If the repository is renamed or moved, update `urlProd` and re-sideload the new hosted manifest.

## Useful scripts

| Command | Effect |
|---|---|
| `npm run dev-server` | Serve the add-in at `https://localhost:3000` |
| `npm run build` | Production build into `dist/` |
| `npm run watch` | Rebuild on every file change |
| `npm run validate` | Validate `manifest.xml` against Microsoft's online service |
| `npm run lint` / `npm run lint:fix` | Check or fix code style |

## Recommended next steps

- Replace the template placeholders in `manifest.xml`: `Description`, `SupportUrl`, `AppDomains` and the "Contoso" ribbon labels.
- Change `DefaultLocale` from `en-UK` to `en-GB`, which is the valid locale code for British English.
- Implement the Markdown export in `src/taskpane/taskpane.js` (front matter, body conversion and hand-off to Obsidian).

## Licence

Based on Microsoft's [Office-Addin-TaskPane-JS](https://github.com/OfficeDev/Office-Addin-TaskPane-JS) template, released under the MIT licence.

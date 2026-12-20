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
4. Access to this private repository on GitHub.

## Setting up on a new computer

```bash
git clone https://github.com/luisnevesfct-cell/git-the-gist.git
cd git-the-gist
npm ci
npx office-addin-dev-certs install
```

`npm ci` installs the exact dependency versions recorded in `package-lock.json`. The certificate command creates and trusts a local HTTPS certificate, because Outlook only loads add-ins over HTTPS. You will be asked to approve the certificate the first time on each machine. The certificate is stored in your user profile, not in this repository, and must never be committed.

## Running and sideloading

### Outlook on the web or the new Outlook for Windows

1. Start the local development server and leave it running:

   ```bash
   npm run dev-server
   ```

2. In a browser, open <https://localhost:3000/taskpane.html> once to confirm the certificate is trusted.
3. Sideload the manifest by following Microsoft's guide, [Sideload Outlook add-ins for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing). In summary: open the **Add-ins for Outlook** dialogue, choose **My add-ins**, then **Add a custom add-in** and **Add from file**, and select `manifest.xml` from this folder.
4. Open any email message; the add-in buttons appear on the ribbon or under the **Apps** menu.

Sideloading is tied to your mailbox rather than the computer, so once added it appears everywhere you use Outlook. It will, however, only **work** on a computer where `npm run dev-server` is running (see the next section).

### Classic Outlook desktop (Windows)

```bash
npm start   # builds, starts the dev server and sideloads automatically
npm stop    # stops the server and removes the sideloaded add-in
```

## Important limitation: `localhost`

Every URL in `manifest.xml` points to `https://localhost:3000`. Outlook therefore loads the add-in from whichever computer you are using at that moment, so each machine needs the clone, `npm ci`, the certificate and a running dev server.

To use the add-in on any computer **without** a local server, the built files must be hosted on a public HTTPS address, and the manifest updated to point at it:

1. Choose a host (for example GitHub Pages, Azure Static Web Apps or university web hosting). Note that GitHub Pages on a free personal account requires the repository to be public.
2. Set `urlProd` in `webpack.config.js` to that address.
3. Run `npm run build`; webpack writes the production files to `dist/`, replacing `localhost` URLs in the copied manifest with `urlProd`.
4. Publish the contents of `dist/` to the host and sideload `dist/manifest.xml` instead.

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

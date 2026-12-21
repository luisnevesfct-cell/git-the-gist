# Git the gist

An Outlook add-in, built on Microsoft's Office Add-in task pane template (Yeoman generator, JavaScript, XML manifest), that will save Outlook email messages as Markdown notes for Obsidian.

## Current status

Open an email in Outlook and choose **Save to Obsidian** on the ribbon. The task pane shows a preview and offers two buttons.

### Save as task

**Save as task** creates a note in the **Luis Second Brain** vault, in the `TaskNotes/Tasks` folder, in the TaskNotes task format:

```markdown
---
title: "<email subject>"
status: todo
priority: normal
scheduled: <date the email arrived>
projects:
  - "[[_<first Outlook category>]]"
dateCreated: <now>
dateModified: <now>
tags:
  - task
---
<email body converted to Markdown>

Source: email from <sender name> <sender address>, <date received>
```

### Save as resource

**Save as resource** writes the email to the `Clippings` folder instead, in the same shape as notes created by the Obsidian Web Clipper:

```markdown
---
title: "<email subject>"
source: "mailto:<sender address>"
author:
  - "[[<sender name>]]"
published: <date the email arrived>
created: <today>
description: "<first 160 characters of the body>"
projects:
  - "[[_<first Outlook category>]]"
tags:
  - "clippings"
---
<email body converted to Markdown>
```

`projects` is only included when the email has a category.

### Several emails at once

Select several emails in the message list and open **Save to Obsidian**. The pane lists the selection and shows **Save next as task (1 of N)** and **Save next as resource (1 of N)**. Each click saves the next email as its own note, then moves on; you can mix tasks and resources.

- Every note in the selection uses the **first** selected email's category as its project.
- Each note keeps its own subject, body, sender and date received.
- One click per email is needed because browsers and Outlook only let a page open one `obsidian://` link per click.
- Multi-select needs Mailbox requirement set 1.15 (current Outlook on the web, new Outlook for Windows and recent Microsoft 365 desktop builds). Older clients fall back to single-email mode. Because of this the add-in asks for the **ReadWriteMailbox** permission, which Outlook requires for multi-select; the add-in only reads messages.
- To archive afterwards, keep the emails selected and press your **Archive task** Quick Step: Quick Steps act on the whole selection.

### Keyboard shortcuts

While the task pane has focus, press **T** to save as a task and **R** to save as a resource (in multi-select mode, each press saves the next email). Click once inside the pane first if Outlook has the focus. Outlook does not support add-in shortcuts that work from anywhere in the window ([Microsoft documentation](https://learn.microsoft.com/en-us/office/dev/add-ins/design/keyboard-shortcuts) lists Excel, PowerPoint and Word only), and browsers reserve **Ctrl+T** for a new tab, so the shortcuts are single keys inside the pane.

### Details common to both

- The note's file name is the subject, with characters that are invalid in file names replaced by `-`.
- The project link is the first Outlook category with an underscore added in front (for example, the category *University Strategy* becomes `[[_University Strategy]]`). If the category already starts with `_`, no second underscore is added. If the email has no category, `projects` is written as an empty list.
- The body is converted from HTML to Markdown, keeping headings, bold and italic text, links, lists and tables. Embedded images and tracking pixels are dropped, with an image's alt text kept where it has one. If the HTML cannot be read, the plain-text body is used instead. Reading categories requires Outlook support for Mailbox requirement set 1.8, which current versions of Outlook on the web, the new Outlook for Windows and Microsoft 365 desktop provide.
- The vault, task folder and resource folder can be changed under **Settings** in the task pane. They roam with your Microsoft 365 account.
- The note is handed to Obsidian through an `obsidian://new` link, so Obsidian must be installed on the computer you are using. Long emails are passed through the clipboard instead of the link.

## Repository structure

| Path | Purpose |
|---|---|
| `manifest.xml` | Add-in manifest: identity, permissions, ribbon buttons and the URLs Outlook loads |
| `src/taskpane/` | Task pane user interface (`taskpane.html`, `taskpane.css`), Outlook logic (`taskpane.js`), note formatting (`note.js`) and HTML to Markdown conversion (`markdown.js`, using Turndown) |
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

## Archiving the email after saving (Quick Step)

Office.js cannot move messages itself, and doing it automatically would need a Microsoft Graph app registration. Instead, a one-click Outlook **Quick Step** moves the email to `@archive` after you have saved it. Set it up once per mailbox; it then appears in Outlook on the web and the new Outlook for Windows. See Microsoft's guide, [Automate common or repetitive tasks with Quick steps in Outlook](https://support.microsoft.com/en-us/outlook/mail/automate-common-or-repetitive-tasks-with-quick-steps-in-outlook).

1. Open **Settings > Mail > Quick steps** and choose **New quick step**.
2. Name it, for example, **Archive task**.
3. Add the action **Move to folder** and pick `@archive`.
4. Optionally add a second action, **Mark as read**, and assign a keyboard shortcut (for example **Ctrl+Shift+1**).
5. Save.

Workflow: open the email, press **Save as task in Obsidian**, then press the **Archive task** Quick Step (or its shortcut).

Classic Outlook for Windows keeps its own Quick Steps on the **Home** tab, so create the same Quick Step there if you use it.

## Licence

Based on Microsoft's [Office-Addin-TaskPane-JS](https://github.com/OfficeDev/Office-Addin-TaskPane-JS) template, released under the MIT licence.

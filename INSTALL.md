# Install the M365 connector (m365-any) for Claude

The M365 connector lets Claude work in your Microsoft 365 account: mail, calendar, To Do and Planner, Teams chats, SharePoint, and Azure DevOps Git. It signs in **as you** and can only do what you approve.

You don't need an administrator, and you don't need to register anything in Azure.

## What you need

- **Windows 10 or 11.** (macOS and Linux work too; the paths are different. See the end of this guide.)
- **Node.js 20 or newer**, except for the bundle in the Claude desktop app, which brings its own. To check, open PowerShell and run `node --version`. If it's missing or older than v20, install the LTS version from <https://nodejs.org>.
- **Claude Code or the Claude desktop app.**
- **A Microsoft account.** A work or school account (for example `you@intelligentagency.ai`) gets everything below. A personal account (Outlook.com, Hotmail, or your own domain on Outlook.com) gets mail, calendar, To Do and your OneDrive files.
- **The `m365-any` source** from <https://github.com/VirtualOS-ai/m365-any>, except for the bundle.

## Claude desktop app: install the bundle

1. Download **[m365-any.mcpb](https://github.com/VirtualOS-ai/m365-any/releases/latest/download/m365-any.mcpb)**.
2. Open it (double-click it, or drag it onto the Claude desktop app). Claude shows an install dialog.
3. Keep the defaults. They already set the shared app's client id, and the Azure DevOps organization for `@virtualos.ai` and `@intelligentagency.ai` accounts. If you use Azure DevOps in another organization, put its name in **Default Azure DevOps organization**.
4. Install it, then go to [step 4, Sign in](#4-sign-in).

Steps 1 to 3 below are for Claude Code, or for running from source.

## 1. Put the files in place

Clone the repository to `C:\Tools\m365-any`:

```powershell
git clone https://github.com/VirtualOS-ai/m365-any C:\Tools\m365-any
```

Without git, use **Code → Download ZIP** on the GitHub page and unzip it there. You can use another folder, but then change the path in every command below.

## 2. Build it

Open PowerShell and run:

```powershell
cd C:\Tools\m365-any
npm install
npm run build
```

When it finishes, `C:\Tools\m365-any\dist\index.js` exists. If you want to check the build, `npm test` runs the offline tests.

## 3. Add it to Claude

The connector uses a shared app registration. Its client id is `c86ef911-9c11-44a4-bcd5-862f8dd63b0b`. It isn't a secret, and everyone uses the same one.

### Claude Code

Run this once in PowerShell:

```powershell
claude mcp add m365-any --scope user -e M365_CLIENT_ID=c86ef911-9c11-44a4-bcd5-862f8dd63b0b -e AZURE_DEVOPS_ORG=IntelligentAgencyInc -- node C:/Tools/m365-any/dist/index.js
```

- `--scope user` makes the connector available in every project, not just the folder you're in.
- `AZURE_DEVOPS_ORG` is your Azure DevOps organization: the name in `https://dev.azure.com/<name>`. Change it if yours is different. If you don't use Azure DevOps, leave out that `-e` part.

Run `claude mcp list` to confirm the connector shows up. Then start a new Claude Code session.

### Claude desktop app

1. Open **Settings → Developer → Edit Config**. That opens `claude_desktop_config.json`.
2. Add `m365-any` inside `mcpServers`. If the file is empty, use this as the whole file:

   ```json
   {
     "mcpServers": {
       "m365-any": {
         "command": "node",
         "args": ["C:/Tools/m365-any/dist/index.js"],
         "env": {
           "M365_CLIENT_ID": "c86ef911-9c11-44a4-bcd5-862f8dd63b0b",
           "AZURE_DEVOPS_ORG": "IntelligentAgencyInc"
         }
       }
     }
   }
   ```

3. Quit Claude completely (from the system tray too), then open it again.

## 4. Sign in

In a Claude chat, ask:

> Sign in to Microsoft 365 with m365-any.

A browser window opens to the Microsoft sign-in page. Choose your work account and approve the permissions it lists. Then go back to Claude and ask:

> Who am I signed in as in M365?

If Claude answers with your name and email, you're done.

**A personal account?** Ask Claude to *sign in my personal Microsoft account* and give the address (for example `you@outlook.com`). It can then use your mail, calendar, To Do and OneDrive; Teams, SharePoint, Planner, free/busy and Azure DevOps need a work or school account.

**More permissions are added as you need them.** The first sign-in only lets Claude see your name and email. The first time you ask for something new, like your mail, Teams chats or SharePoint, Claude asks you to approve that permission group, and another browser window opens. You approve each group once.

**Azure DevOps is a separate sign-in.** The first time you ask about a repository or pull request, you'll approve it in a browser the same way.

**If no browser window opens,** ask Claude to *sign in with a device code*. Claude gives you a code to enter at <https://microsoft.com/devicelogin>.

## What it can do

| Area | Read | Change (each change shows a preview first) |
|---|---|---|
| Mail | list, search and read messages | save drafts, send mail |
| Calendar | your events; when people are free or busy | create and change events; accept, tentatively accept or decline invitations |
| To Do and Planner | your lists, tasks and plans | create and update tasks; assign Planner tasks |
| Teams | your teams, channels and chats; chat messages | send a chat message; post to a channel; message a person |
| People | search the directory and your frequent contacts | none |
| SharePoint | sites, lists, libraries; read Word, PDF and text files | add and update list items; create lists; add and change columns |
| Your OneDrive | your own files; read Word, PDF and text files | none |
| Azure DevOps Git | projects, repos, branches, commits, files, pull requests | open a pull request; comment on one |

**Every change is previewed first.** Before anything is sent, posted or saved, Claude shows you what it would do. It only goes ahead after you agree. The connector can't delete anything, push code, or merge or complete pull requests.

**It can't do these, because they need an administrator:** read Teams *channel* messages (chats work), read meeting transcripts, or read the whole directory.

## Troubleshooting

| What you see | What to do |
|---|---|
| The m365-any tools don't show up in Claude | Check that `C:\Tools\m365-any\dist\index.js` exists (step 2), and that `node --version` shows v20 or newer. In Claude Code, run `claude mcp list`. Restart Claude after any change. |
| "M365_CLIENT_ID isn't set" | The client id is missing from the config in step 3. Add it and restart Claude. |
| "Need admin approval" on the Microsoft page | Your organization blocks users from approving apps themselves. An administrator approves the connector once for everyone at `https://login.microsoftonline.com/<your-domain>/adminconsent?client_id=c86ef911-9c11-44a4-bcd5-862f8dd63b0b` (for example, `<your-domain>` is `intelligentagency.ai`). |
| "isn't approved yet for you@…" | A new permission group is needed. Let Claude sign you in for it, approve in the browser, then ask again. |
| Azure DevOps says no organization is set | Add `AZURE_DEVOPS_ORG` (step 3), or name the organization in your request. |
| "More than one account is signed in" | Tell Claude which account to use, for example "using you@company.com". |

## Several accounts or tenants

You can sign in to more than one work account, even in different organizations. Ask Claude to sign in again and give the other address. After that, say which account you mean when you ask for something.

## Removing it

- **Sign out:** ask Claude to *sign out of m365-any*. This removes your saved sign-in from this computer.
- **Remove the connector:** in Claude Code, run `claude mcp remove m365-any --scope user`. In the desktop app, uninstall the **M365 Any** extension if you installed the bundle; otherwise delete the `m365-any` block from the config file.
- **Delete saved data:** delete the folder `%APPDATA%\m365-any`.

## Your data

Your sign-in is saved only on your computer, in `%APPDATA%\m365-any\token-cache.json`. Treat that file like a password: don't copy it or share it. Files you ask Claude to download are saved in `%APPDATA%\m365-any\downloads`. The connector talks only to Microsoft (Microsoft 365 and Azure DevOps). It sends nothing anywhere else.

## On macOS or Linux

The steps are the same, with these differences:

- Use a path like `~/Tools/m365-any` instead of `C:\Tools\m365-any`, and the full path to `dist/index.js` in the config.
- Saved data lives in `~/.config/m365-any` instead of `%APPDATA%\m365-any`.

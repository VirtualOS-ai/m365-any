# m365-any

An MCP server for **Microsoft 365** and **Azure DevOps Git** that signs in as *you*, to **any work or school tenant** or a **personal Microsoft account**, with permissions you approve yourself. No administrator is needed for anything it asks for (a tenant's own consent policy can still tighten that).

It replaces `m365-sync`: that server was fixed to one tenant and had no Teams chat tools.

## What it can do

61 tools. Mail; calendar (read, free/busy, create and change events, answer invitations); To Do and Planner (including assigning Planner tasks); Teams (list teams, channels and chats; read your chats; post to a channel; direct-message a person); your own OneDrive files (Word, PDF and text read as text); the directory; SharePoint sites, lists (create lists, add and change columns), items and documents (Word, PDF and text read as text); and Azure DevOps Git (read, open pull requests, comment).

Personal Microsoft accounts (Outlook.com, Hotmail, Live, or your own domain on Outlook.com) get mail, calendar, To Do and OneDrive. Teams, SharePoint, Planner, the directory, free/busy and Azure DevOps need a work or school account.

**Safety.** Every tool that changes something **previews by default**: it returns what it would do and changes nothing, until it is called again with `confirm: true`. `dm_user` names who the message would go to before it sends. Nothing here pushes, merges, completes a pull request, or deletes anything: not mail, events, list items, lists or columns.

## Install in Claude Desktop

Download **[m365-any.mcpb](https://github.com/VirtualOS-ai/m365-any/releases/latest/download/m365-any.mcpb)** and open it (double-click it, or drag it onto Claude Desktop). Claude shows an install dialog; the defaults work for any work, school or personal Microsoft account. Then ask Claude to sign you in (`auth_sign_in`).

The steps below are for running the server from source or registering your own app.

## Set up

1. **Register the app once** (a public client that any work or school tenant, and personal Microsoft accounts, can sign in to):
   ```
   node scripts/register-app.mjs                 # prints the plan, changes nothing
   node scripts/register-app.mjs --apply         # does it, in the tenant the Azure CLI is signed in to
   ```
   Use `--config-dir ~/.azure-vOS` to pick which Azure CLI profile (tenant) owns the app. After the first `--apply`, personal-account sign-in can take a few minutes to start working.
2. **Give the server its client id and each account's Azure DevOps organization** (see `mcp.example.json`):
   - `M365_CLIENT_ID=<the id the script printed>`
   - `M365_DEVOPS_ORGS` is JSON from an account to its Azure DevOps organization (the name in `dev.azure.com/<name>`). A key is a username, a tenant id, or an email domain with a leading `@`:
     `{"@virtualos.ai":"virutalos","@intelligentagency.ai":"IntelligentAgencyInc"}`
   - An Azure DevOps tool uses, in order: the `organization` argument, the signed-in account's entry in `M365_DEVOPS_ORGS`, then `AZURE_DEVOPS_ORG` if set. `auth_list_accounts` shows the one each account will use.
3. `npm install && npm run build && npm test`
4. In Claude, call **`auth_sign_in`** (start with group `base`). A browser window opens; approve; retry. Each further permission group is approved the first time a tool needs it.

## Any tenant, several accounts

`auth_sign_in` takes `login_hint` (the account), `tenant`, and `personal` (true for a personal Microsoft account). Sign in once per account; tools take an optional `account` when more than one is signed in. Tokens are cached in `%APPDATA%\m365-any\token-cache.json`.

Each tenant gets its own copy of the app the first time someone signs in. If a tenant blocks user consent, its administrator approves the app once at
`https://login.microsoftonline.com/<tenant>/adminconsent?client_id=<client id>`.

Microsoft 365 groups and Azure DevOps groups are separate sign-ins (they are different Microsoft services).

A personal Microsoft account signs in with `personal: true` and can use only the groups marked for personal accounts below. Tools that need a work or school account say so in their description, and refuse a personal account with a plain message.

## Permission groups

Each tool needs one group; a group is approved the first time a tool uses it. `node scripts/check-scopes.mjs` re-checks every scope below against Microsoft's own definitions.

| Group | Service | Scopes | Personal accounts |
|---|---|---|---|
| `base` | Microsoft 365 | `User.Read` | yes |
| `directory` | Microsoft 365 | `User.ReadBasic.All`, `People.Read` | no |
| `mail_read` | Microsoft 365 | `Mail.Read` | yes |
| `mail_send` | Microsoft 365 | `Mail.ReadWrite`, `Mail.Send` | yes |
| `calendar_read` | Microsoft 365 | `Calendars.Read` | yes, except free/busy |
| `calendar_write` | Microsoft 365 | `Calendars.ReadWrite` | yes |
| `todo` | Microsoft 365 | `Tasks.ReadWrite` | yes for To Do; Planner is work only |
| `files_read` | Microsoft 365 | `Files.Read` | yes |
| `teams_read` | Microsoft 365 | `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `Chat.Read`, `ChatMessage.Read` | no |
| `chat_write` | Microsoft 365 | `Chat.Create`, `Chat.ReadWrite`, `ChatMessage.Send`, `User.ReadBasic.All` | no |
| `channel_post` | Microsoft 365 | `ChannelMessage.Send` | no |
| `sharepoint_read` | Microsoft 365 | `Sites.Read.All`, `Files.Read.All` | no |
| `sharepoint_write` | Microsoft 365 | `Sites.ReadWrite.All` | no |
| `sharepoint_manage` | Microsoft 365 | `Sites.Manage.All` | no |
| `devops_read` | Azure DevOps | `vso.code`, `vso.project` | no |
| `devops_write` | Azure DevOps | `vso.code_write` | no |

**Left out on purpose, because each needs an administrator:** reading channel messages (`ChannelMessage.Read.All`), meeting transcripts (`OnlineMeetingTranscript.Read.All`), and full directory reads (`User.Read.All`, `Directory.Read.All`). They could be added later as optional groups.

## Tools

| Tool | Group | Kind | What it does |
|---|---|---|---|
| `auth_groups` | none | read | List the permission groups this server can ask for, what each one lets the tools do, and which tools to use it for. |
| `auth_list_accounts` | none | read | Show which accounts are signed in (any tenant) and whether a sign-in is waiting for you to finish in a browser. |
| `auth_sign_in` | none | read | Sign in, or approve more permission groups for an account. |
| `auth_sign_out` | none | read | Remove one account's saved sign-in from this computer. |
| `me` | `base` | read | Who you are signed in as: your name, email and job title. |
| `users_search` | `directory` | read | Find people in the directory by name or email. |
| `user_get` | `directory` | read | Get one person's basic card by email address (user principal name) or id. |
| `people_search` | `directory` | read | Find the people you work with most (ranked by how often you deal with them), by name. |
| `mail_list` | `mail_read` | read | List messages in a mail folder, newest first, or search your mail. |
| `mail_get` | `mail_read` | read | Read one message in full (as plain text), with its recipients. |
| `mail_create_draft` | `mail_send` | read | Save a draft in your Drafts folder. |
| `mail_send_draft` | `mail_send` | previews, then `confirm: true` | Send a draft you saved earlier. |
| `mail_send` | `mail_send` | previews, then `confirm: true` | Send an email as you, straight away. |
| `calendar_list_events` | `calendar_read` | read | List your calendar events between two times (recurring events are expanded), soonest first. |
| `calendar_get_event` | `calendar_read` | read | Read one event in full: its time, place, notes (as text), organizer, attendees and how each has answered, and your own answer. |
| `calendar_free_busy` | `calendar_read` | read | See when people (or rooms) are free or busy. |
| `calendar_create_event` | `calendar_write` | previews, then `confirm: true` | Create an event in your calendar. With attendees it is a meeting, and they get invitations. Can add a Teams link. |
| `calendar_update_event` | `calendar_write` | previews, then `confirm: true` | Change an event you organize, or add and take off attendees. Only what you give changes. |
| `calendar_respond` | `calendar_write` | previews, then `confirm: true` | Answer a meeting invitation: accept, tentative or decline, with an optional note. |
| `todo_list_lists` | `todo` | read | List your Microsoft To Do lists. |
| `todo_list_tasks` | `todo` | read | List the tasks in one To Do list. |
| `todo_create_task` | `todo` | previews, then `confirm: true` | Add a task to one of your To Do lists. |
| `todo_update_task` | `todo` | previews, then `confirm: true` | Change a To Do task: its title, notes, due date, importance, or mark it done or not started. |
| `planner_my_tasks` | `todo` | read | List the Planner tasks assigned to you. |
| `planner_plan_tasks` | `todo` | read | List the tasks in one Planner plan, and the plan's buckets. |
| `planner_create_task` | `todo` | previews, then `confirm: true` | Create a Planner task in a plan, optionally assigned to people (given by email address or id). |
| `planner_assign_task` | `todo` | previews, then `confirm: true` | Assign a Planner task to people, or take people off it. |
| `teams_list_joined` | `teams_read` | read | List the Teams you belong to. |
| `channels_list` | `teams_read` | read | List the channels of one team. |
| `chats_list` | `teams_read` | read | List your chats (one-to-one, group and meeting chats) with who is in them. |
| `chat_messages_list` | `teams_read` | read | Read the latest messages in one of your chats, newest first. |
| `channel_send_message` | `channel_post` | previews, then `confirm: true` | Post a new message to a Teams channel as you. |
| `chat_send_message` | `chat_write` | previews, then `confirm: true` | Send a message in a chat you already have (use chats_list for its id). |
| `dm_user` | `chat_write` | previews, then `confirm: true` | Send a direct message to one person in your own organization, by email address. |
| `sites_search` | `sharepoint_read` | read | Find SharePoint sites by name. |
| `site_by_url` | `sharepoint_read` | read | Get a SharePoint site from its address parts, e.g. |
| `site_drives` | `sharepoint_read` | read | List a site's document libraries (each is a "drive" for the file tools). |
| `lists_list` | `sharepoint_read` | read | List a site's SharePoint lists and libraries. |
| `list_columns` | `sharepoint_read` | read | Show a list's columns: each one's id, name, type, whether it is required, indexed, unique or read-only, and the choices of a choice column. |
| `list_items` | `sharepoint_read` | read | Read items from a SharePoint list, with their column values. |
| `list_item_create` | `sharepoint_write` | previews, then `confirm: true` | Add an item to a SharePoint list. |
| `list_item_update` | `sharepoint_write` | previews, then `confirm: true` | Change some column values of an item in a SharePoint list. |
| `list_create` | `sharepoint_manage` | previews, then `confirm: true` | Create a SharePoint list on a site, optionally with columns. |
| `list_column_create` | `sharepoint_manage` | previews, then `confirm: true` | Add a column to a SharePoint list: text, note, number, currency, yes/no, date, date and time, choice, person or hyperlink. |
| `list_column_update` | `sharepoint_manage` | previews, then `confirm: true` | Change a column's display name, description, or whether it is required, indexed, unique or hidden, or a choice column's choices. |
| `drive_children` | `sharepoint_read` | read | List the files and folders in a document library or one of its folders. |
| `file_read_text` | `sharepoint_read` | read | Read a document in a SharePoint library as text. |
| `file_download` | `sharepoint_read` | read | Save a file from SharePoint to this computer (a folder under the server's data folder) and return where it is. |
| `onedrive_children` | `files_read` | read | List the files and folders in your own OneDrive, or in one of its folders. |
| `onedrive_read_text` | `files_read` | read | Read a document in your own OneDrive as text. |
| `onedrive_download` | `files_read` | read | Save a file from your own OneDrive to this computer and return where it is. |
| `devops_projects` | `devops_read` | read | List the projects in an Azure DevOps organization you can see. |
| `devops_repos` | `devops_read` | read | List the Git repositories in a project. |
| `devops_branches` | `devops_read` | read | List a repository's branches with the commit each points to. |
| `devops_commits` | `devops_read` | read | List the latest commits on a branch. |
| `devops_items` | `devops_read` | read | List the files and folders in a folder of a repository, on a branch. |
| `devops_file` | `devops_read` | read | Read one text file from a repository, on a branch. |
| `devops_pull_requests` | `devops_read` | read | List a repository's pull requests (active by default). |
| `devops_pull_request` | `devops_read` | read | Read one pull request in full: its description, reviewers and comment threads. |
| `devops_pull_request_create` | `devops_write` | previews, then `confirm: true` | Open a pull request from one branch into another. |
| `devops_pull_request_comment` | `devops_write` | previews, then `confirm: true` | Comment on a pull request: a new thread, or a reply when thread_id is given. |

## Known limits

- Personal Microsoft accounts get mail, calendar (not free/busy), To Do (not Planner) and OneDrive. Microsoft offers Teams, SharePoint, the directory and Azure DevOps only to work or school accounts.
- Nothing is deleted, and meetings can't be cancelled from here. Declining an invitation with `calendar_respond` usually takes it off your calendar.
- Lists can't be renamed and their descriptions can't be changed: Microsoft Graph v1.0 has no call for that. A column's internal name and type can't be changed either.
- A new choice column takes one value; multi-select choice columns aren't offered.
- Azure DevOps sign-in requests the granular `vso.*` scopes; if a tenant only honours `user_impersonation`, change the group in `src/scopes.ts`.
- Planner calls that reach plans owned by Microsoft 365 groups may need group permissions that need an administrator; Planner assignment uses `Tasks.ReadWrite`.
- Person and lookup columns in SharePoint lists are written by id (for example `OwnerLookupId`).
- Word (`.docx`) and PDF are read as text; PowerPoint, Excel and images are saved with `file_download` instead.
- A direct message works inside the tenant you are signed in to. Whether Graph can open a chat with a person in another tenant is not verified.
- Reading free/busy shows event details only where the other person shares them.

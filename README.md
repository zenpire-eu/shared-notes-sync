# Shared Notes Sync

Syncs an Obsidian vault with a SharePoint folder: alone across your devices, or together with colleagues. Notes are plain files and can be edited offline. Changes made at the same time are merged.

> **Status: early, in first real use** (version 1.1.1, December 2026). Keep a backup of your notes.
>
> - **Works on real Microsoft 365:** syncing from Windows with a SharePoint folder and with a company OneDrive, and sending changes from an iPad to both.
> - **Not confirmed yet:** receiving changes on the iPad, and two people working in the same vault.
> - **No test reported yet:** iPhone, macOS and Linux.
>
> The automated tests run against a simulated Microsoft server and a simulated Obsidian.

## Credits

This is a modified copy of [OneDrive + Enterprise SharePoint + Teams Sync](https://github.com/woutervanranst/Obsidian-Enterprise-Sync) 1.0.11 by **Wouter Van Ranst**, published under the MIT license. The idea, the sign-in, the settings wizard, the version history, the sharing dialog and the simulated test server are that project's work. This copy is independent: please report problems with it here and not to the original author. The changes were written with Claude Code.

## What was corrected

| Original 1.0.11 | This copy |
|---|---|
| A note renamed in SharePoint left an old copy here, and a deletion of that copy deleted the note for everyone | Notes and folders are tracked by their Microsoft id, renames are followed |
| After a folder rename, later edits did not reach the colleague | Fixed the same way |
| Deleting a folder also removed a colleague's note in it that had not been seen yet | A remote folder is deleted only when it is empty |
| Text typed during a merge was lost | The merge works on the text as it is at that moment |
| An edit could be lost when the upload was refused twice | It is merged with the next sync |
| An emptied vault on one device deleted everything for everyone | Unusually many missing notes are held until you choose "delete" or "restore" |
| One file that SharePoint refuses stopped the whole sync | The others continue, the file is listed under "Not synced" in the settings |
| Renaming in Obsidian lost the version history | The file is renamed in SharePoint as well |
| Sign-in on iPhone could fail to open the browser | The address is prepared before the tap, and can also be copied |
| Access to all files and all sites of the account | Only approved sites (`Sites.Selected`) by default |
| Obsidian settings were shared by default | Off by default |
| A company's ids and the author's app registration for personal accounts were built in | Removed, everybody uses their own app registration |
| A copy of all notes was written to disk on every sync | Written only after changes, in its own file |

Notes deleted by a colleague go to the `.trash` folder of the vault.

## Setup by the administrator (once)

1. In the Entra admin center, register an application for this organization only.
2. Under Authentication, add the platform "Mobile and desktop applications" with the redirect address `obsidian://entra-sync-auth`. No client secret.
3. Add the delegated Microsoft Graph permissions `User.Read`, `Sites.Selected` and `offline_access`, and grant admin consent.
4. For every site that holds a vault, give this application the role `write`. In Graph Explorer, signed in as an administrator with the permission `Sites.FullControl.All`:

   `GET https://graph.microsoft.com/v1.0/sites/{host}:/sites/{site name}` shows the site id. Then

   `POST https://graph.microsoft.com/v1.0/sites/{site id}/permissions`

   ```json
   {
     "roles": ["write"],
     "grantedToIdentities": [
       { "application": { "id": "{application id}", "displayName": "Shared Notes Sync" } }
     ]
   }
   ```

A person reaches only what both the application and the person may open.

## Install

Take `main.js`, `manifest.json` and `styles.css` from the [releases](https://github.com/zenpire-eu/shared-notes-sync/releases) or from `npm run build`, copy them to `.obsidian/plugins/shared-notes-sync/` in the vault, restart Obsidian and enable the plugin under Community plugins. The helper plugin BRAT can also install it from `zenpire-eu/shared-notes-sync`. This worked on Windows and should work the same way on iPhone and iPad.

In the plugin settings: Enterprise, enter tenant id and application id, sign in, then open or create the vault by its SharePoint address. Every vault has its own copy of the plugin, its own sign-in and its own target.

A personal Microsoft account works too, with an app registration of your own that allows personal accounts and has the permissions `User.Read`, `Files.ReadWrite.All` and `offline_access`. This gives the plugin access to the whole OneDrive.

## Limits

- Obsidian syncs only while it is open. On iPhone and iPad, open it once online after writing offline.
- One file may have at most 250 MB.
- If two people change the same picture, both versions are kept.
- `.obsidian` is synced only if switched on in the settings.

## Development

`npm ci --ignore-scripts`, `npx tsc --noEmit`, `npm test`, `npm run build`. `RUNS=1000 SEED=1 node --test test/random.test.mjs` runs more random cases.

## License

MIT, see `LICENSE`.

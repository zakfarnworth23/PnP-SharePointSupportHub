# Support Hub for SharePoint

Two SharePoint Framework apps that share the same lists, and the releases site they are installed from.

| Folder | What it is |
| --- | --- |
| [`panel`](panel) | The Support tab on every page, where staff send requests and follow them |
| [`helpdesk`](helpdesk) | The full page where IT Support and the Site Team manage requests |
| [`release`](release) | Makes the releases site and the updater |
| [`tools/flows`](tools/flows) | Makes and tests the Power Automate packages in the `flow` folders |

## Branches and releases

| Branch | Site | For |
| --- | --- | --- |
| `stage` | https://releases.stage.pnp.supporthub.farnworth.org.uk | Testing |
| `prod` | https://releases.pnp.supporthub.farnworth.org.uk | Live. Not switched on yet |

Vercel builds `stage` when it is pushed. The build runs every test, and nothing is published if one fails. Other branches are never built. To switch `prod` on, add `"prod": true` under `git.deploymentEnabled` in `vercel.json`.

The addresses are in `release/apps.mjs`.

### Password

`middleware.js` asks for a password before Vercel serves anything except `install.ps1`, which is the script that asks for it. Set it as `RELEASES_PASSWORD` in the Vercel project's environment variables, at least 12 characters, then redeploy. Changing it signs everyone out. Without it, the site stays shut.

To release a change:

1. Raise the version of the app you changed in its `package.json`, `package-lock.json`, `config/package-solution.json` (twice) and the first line of its READ ME.
2. Add `release/notes/<app>-<version>.txt`, with one line for each thing that changed. People see these before they update.
3. Push to `stage`, and install it with the updater from the stage site.
4. When you're happy, merge `stage` into `prod`.

`npm run check` tells you if a version number, a note or a copied file was missed.

## The updater

`install.ps1` asks for the password and starts `Update.ps1`. That reads `latest.json`, downloads whatever is newer than what you have, checks it against the SHA-256 in `latest.json`, and runs that version's own installer. The `.cmd` on the releases page does the same thing by double-click. The stage site's copies use stage.

The installers run as a Global Administrator, so anyone who can push to this repository, or change its Vercel project, can run code as one. Keep two-factor sign-in on for both, and protect `prod`.

## Build it yourself

Node 22 is needed.

```
npm ci
npm run install:apps
npm run release    # makes the site in /site
```

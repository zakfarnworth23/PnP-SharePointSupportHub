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
| `stage` | https://releases.stage.farnworth.org.uk | Testing |
| `prod` | https://releases.farnworth.org.uk | Live |

Vercel builds each branch when it is pushed (`vercel.json`). The build runs every test, and nothing is published if one fails.

To release a change:

1. Raise the version of the app you changed in its `package.json`, `package-lock.json`, `config/package-solution.json` (twice) and the first line of its READ ME.
2. Add `release/notes/<app>-<version>.txt`, with one line for each thing that changed. People see these before they update.
3. Push to `stage`, and install it with the updater from the stage site.
4. When you're happy, merge `stage` into `prod`.

`npm run check` tells you if a version number, a note or a copied file was missed.

## The updater

`release/updater` is a small script that people keep. It reads `latest.json` from its site, downloads whatever is newer than what they have, checks it against the SHA-256 in `latest.json`, and runs that version's own installer. The stage site gives out an updater that uses stage.

The installers run as a Global Administrator, so anyone who can push to this repository, or change its Vercel project, can run code as one. Keep two-factor sign-in on for both, and protect `prod`.

## Build it yourself

Node 22 is needed.

```
npm ci
npm run install:apps
npm run release    # makes the site in /site
```

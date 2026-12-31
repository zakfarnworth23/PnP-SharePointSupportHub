# Support Hub for SharePoint

Two SharePoint Framework apps that share the same lists, an optional Knowledge Base and optional intranet cards, and the releases site they are installed from.

| Folder | What it is |
| --- | --- |
| [`panel`](panel) | The Support tab on every page, where staff send requests and follow them |
| [`helpdesk`](helpdesk) | The full page where IT Support and the Site Team manage requests |
| [`knowledge`](knowledge) | Optional. Help articles, with search, templates and approvals |
| [`cards`](cards) | Optional. Cards for an intranet that show requests, help articles and service status |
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

`middleware.js` asks for a password before Vercel serves anything except `install.ps1`, `knowledge-base.ps1` and `intranet-cards.ps1`, which are the scripts that ask for it. Set it as `RELEASES_PASSWORD` in the Vercel project's environment variables, at least 12 characters, then redeploy. Changing it signs everyone out. Without it, the site stays shut.

To release a change:

1. Raise the version of the app you changed in its `package.json`, `package-lock.json`, `config/package-solution.json` (twice) and the first line of its READ ME.
2. Add `release/notes/<app>-<version>.txt`, with one line for each thing that changed. People see these before they update.
3. Push to `stage`, and install it with the updater from the stage site.
4. When you're happy, merge `stage` into `prod`.

`npm run check` tells you if a version number, a note or a copied file was missed.

## The updater

`install.ps1` asks for the releases password and starts `Update.ps1` in PowerShell 7. That has you sign in to a Microsoft 365 tenant, then:

- finds its SharePoint address, and the "Support Hub Setup" app registration if the installer has run there before
- reads the installed versions from the tenant's App Catalog, so it never relies on what this PC did last
- runs the full set-up on a new tenant, or only updates what is out of date on an existing one

Downloads are checked against the SHA-256 in `latest.json`. Answers are kept for each tenant in `%LocalAppData%\Support Hub`, and files in `Documents\Support Hub\<tenant>`. The sign-in uses Microsoft's Azure PowerShell app, as PnP PowerShell does, because a new tenant has no app registration yet. The `.cmd` on the releases page does the same by double-click. The stage site's copies use stage.

The installers run as a Global Administrator, so anyone who can push to this repository, or change its Vercel project, can run code as one. Keep two-factor sign-in on for both, and protect `prod`.

## Knowledge Base

It is a product of its own, installed with `knowledge-base.ps1`. That is `install.ps1` with `-Product knowledge`. The usual line never adds it, but keeps it up to date once it is there, and either line updates the other apps if they are installed.

`/sites/KnowledgeBase` has the portal and the `Knowledge Areas` list. Each area is a site of its own, such as `/sites/KnowledgeBase-it-help`, because SharePoint only has one Site Pages library for each site, and permissions and content approval are set there:

| Group | Can |
| --- | --- |
| `IT help Readers` | Read published articles. Everyone is in it if the area is for everyone |
| `IT help Writers` | Write articles, and send them for approval |
| `IT help Approvers` | Also approve them, using a permission level the installer adds |

If the Support Hub is there, the installer puts `KnowledgeUrl` in its settings. The Helpdesk and the side panel show nothing about articles without it. Internal areas are never offered in a reply.

## Sites

A site is a place, such as a school or an office. `Support Hub Sites` on the Support Hub site has a row for each. The first one uses the original lists. Every other site has its own copy of each list, with the site at the end of its address (`Lists/SupportHubRequests-hillside`) and nothing inherited, so SharePoint enforces who can use it:

| Group | Can |
| --- | --- |
| `Hillside Requesters` | Send requests to both teams, and see their own |
| `IT Support Staff - Hillside` | Manage that site's IT requests |
| `Site Team Staff - Hillside` | Manage that site's Site Team requests |

The installer makes them and then fills in `SetUpAs`, which is when the apps start to show the site. Request numbers start again in each list. If the teams are on different SharePoint sites, the requesters group is on both.

## Emails

`panel/installer/Files/emails.json` has the wording and layout. The installer uses it to fill `Support Hub Emails`, and `node release/emails.mjs` copies it into both apps, for rows that are missing. Run that after changing it. The Power Automate flows have their own plain wording.

## Build it yourself

Node 22 is needed.

```
npm ci
npm run install:apps
npm run release    # makes the site in /site
```

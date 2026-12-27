# Support Hub

A side panel that slides out from the right, for SharePoint and Microsoft Teams (SPFx 1.24.2, React 18).

![Design](design/support-hub-design.png)

| Button | What it does |
| --- | --- |
| IT Support | Opens a form. Saves the answers and attachments to the `IT Support Requests` list, and emails them to IT from the signed-in user's own mailbox. |
| Site Team | The same for the Site Team, with its own categories, the `Site Team Requests` list and its own email address. Also links to the Site Team website if one is set. |
| My Incidents & Requests | Lists the user's own requests to both teams, each labelled IT Support or Site Team, with their status and updates. |

The logo is at the top. The version at the bottom comes from `version` in `package.json`.

## Set up

Run `2 - INSTALL (double-click me).cmd` from a packed installer folder; `installer/1 - READ ME FIRST.txt` has the steps. To pack one, copy the contents of `installer` and add:

- `sharepoint/solution/support-hub.sppkg` as `Files/support-hub.sppkg`
- everything in `flow` into `Files/flows`

The panel looks for its settings at `/sites/SupportHub`. For a different address, change `siteUrl` in the two files in `sharepoint/assets`, `DEFAULT_SITE_URL` in `src/common/services/SupportHubService.ts`, the web part manifest and `installer/Files/Setup.ps1`, then rebuild.

## Customise

Owners of the Support Hub site see a paintbrush in the panel, which opens a Customise page with a live preview. It saves to the `Support Hub Settings` list, which can also be edited directly. No redeployment is needed. Open panels pick changes up straight away; the closed tab can take 5 minutes.

| Title | SettingValue |
| --- | --- |
| LogoUrl | An https address, or a path such as `/sites/SupportHub/SiteAssets/logo.png` |
| OrganisationName | Shown when there is no logo |
| AccentColour | Such as `#0f6cbd`. Empty uses the SharePoint site's colour. Adjusted automatically so text stays readable |
| Appearance | `Auto` (matches the device), `Light` or `Dark`. Each person can also switch with the moon or sun button |
| TabText, WelcomeTitle, RequestsLabel | Wording |
| ITSupportName, ITSupportDescription, SiteTeamName, SiteTeamDescription | The two team buttons. The names are also used in emails the panel sends |
| ITSiteUrl | Site that holds `IT Support Requests` |
| SiteTeamSiteUrl | Site that holds `Site Team Requests` |
| ITSupportEmail | Where IT requests are sent |
| SiteTeamEmail | Where Site Team requests are sent |
| SiteTeamUrl | Optional website link. Must start with `https://` |
| TrackRequests | `Yes` or `No`. See below. |

To move a team to a different site, run the installer again rather than editing the setting, so that the list and flow are set up too. Existing requests stay in the old list.

## The Helpdesk

The full-page app for the teams is a separate solution, `support-hub-helpdesk`, which uses the same lists. These files are the same in both, so copy any change across: `src/common/theme.ts`, `src/common/components/Icons.tsx` and `useHub.ts`, `src/common/services` (except `HelpdeskService`), and `installer/Files/Common.ps1`.

## Request tracking

To send emails without saving to the lists, set `TrackRequests` to `No` in the settings list. *My Incidents & Requests* is then hidden.

- Each request is saved to its team's list and emailed to that team, with a link to the list item.
- The team changes the *Status* column and types replies in the *Updates* column. *Updates* appends: every entry is kept with its author and date, and users see them all in the panel.
- When a user adds an update in the panel, it goes into the same column and the team is emailed from the user's mailbox.
- Resolved requests are only under *Resolved* and *All*. A number on *Resolved* shows when one of them has something new.
- When a team replies or changes a status, the user sees a count on the tab and a *New update* label. What has been read is remembered per device.
- Users only see their own requests. Members of the `IT Support Staff` and `Site Team Staff` groups see and manage everything in their own team's list. Site owners see both.
- Users can edit their own list items, including the status, if they open the list directly.
- The panel shows a user's latest 500 requests to each team.

### Email users when a team replies or changes the status

Teams make these changes in SharePoint, so Power Automate sends the emails. Each list has its own flow. They use standard connectors only and check every 5 minutes.

1. Run the installer. It points each flow package at that team's site and list.
2. In [Power Automate](https://make.powerautomate.com), choose *My flows* > *Import* > *Import Package (Legacy)* and upload one of the packages. Repeat for the other. Sign in with a shared account that is an owner of both team sites.
3. Next to each connection, choose *Select during import* and pick or create one, then *Import*.
4. Open the flow and turn it on.
5. Test it on a request that someone else reported: change the status, then add an update.

The flow writes to the `NotifiedVersion` column to remember what it has sent, so leave that column alone. After it sends an email, *Modified By* shows the flow's account.

## Change the form

The categories come from the *Category* column of each team's list, and the Audio Visual popup options from the *Equipment* column of `IT Support Requests`. Edit the column's choices in SharePoint and the form follows; no rebuild is needed. The popup appears for the category named `Audio Visual`, so keep that name.

If the choices can't be read, the form uses the built-in ones in `src/common/services/ISupportHubService.ts`. The priorities are also set there.

Attachments can total 3 MB, because Microsoft Graph limits a sent email to 4 MB. Large JPEG, PNG and WebP photos are shrunk automatically.

## Develop

```
npm install
npm run build    # lint, tests and the .sppkg package
npm run start    # local debugging; set SPFX_SERVE_TENANT_DOMAIN first
```

For a release, raise the version in both `package.json` and `config/package-solution.json`.

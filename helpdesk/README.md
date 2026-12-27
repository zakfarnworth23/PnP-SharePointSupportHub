# Support Hub Helpdesk

The full-page SharePoint app where IT Support and the Site Team manage requests (SPFx 1.24.2, React 18). It uses the lists set up by the Support Hub panel, which is the separate `support-hub` solution.

![Screens](design/helpdesk-screens.png)

The *Support Hub Helpdesk* web part (`src/common/helpdesk`) is the full-page app for the teams. The installer puts it on `/sites/SupportHub/SitePages/Helpdesk.aspx`.

- A team only appears for people whose permissions on its list include *Override List Behaviors*, which the staff group gets. SharePoint enforces the same rule on the data.
- Internal notes are in a separate list per team that people who send requests can't open, because they can read their own list items.
- Emails go from the team's address if the member of staff has *Send as* on it in Exchange (and `Mail.Send.Shared` is approved). Otherwise they go from the member of staff, with the team's address as the reply address. `NotifiedVersion` is updated at the same time so that the *send emails* flow doesn't repeat them.
- Email replies are saved by the *receive replies* flow as `[Email from Name <address>]` and the text. `readEntry` and `cleanEmail` in `SupportHubService.ts` show who wrote them and remove quoted emails.
- A team can't change the other team's list, so a passed-on or logged request holds the person in `OnBehalfOf` until the receiving team opens its queue, which makes them the item's creator.

## Files shared with the panel

These are the same in both solutions, so copy any change across: `src/common/theme.ts`, `src/common/components`, `src/common/services` (except `HelpdeskService`), and `installer/Files/Common.ps1`.

## Set up

`installer/1 - READ ME FIRST.txt` has the steps. To pack an installer folder, copy the contents of `installer` and add `sharepoint/solution/support-hub-helpdesk.sppkg` to `Files`, and everything in `flow` to `Files/flows`.

## Develop

```
npm install
npm run build    # lint, tests and the .sppkg package
```

For a release, raise the version in both `package.json` and `config/package-solution.json`.

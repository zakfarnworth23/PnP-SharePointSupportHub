# Support Hub Intranet Cards

A SharePoint Framework web part that is one card, with an entry in the page editor for each kind. It is optional, and needs the Support Hub.

Its installer adds two lists to the Support Hub site that everyone can read. Staff change `Lists/SupportHubStatus` from the Helpdesk. The Helpdesk also fills in `Lists/SupportHubFigures`, because only staff can see everybody's requests.

The files listed in `release/check.mjs` are shared with the other apps, and must be the same in each.

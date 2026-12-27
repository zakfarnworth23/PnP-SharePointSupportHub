# Support Hub Knowledge Base

A SharePoint Framework app with two web parts: the portal, and a footer for each article. It is optional, and works with or without the other two apps.

Each area is a SharePoint site of its own, so SharePoint's own permissions and content approval decide who reads, writes and approves. Articles are ordinary site pages. The Helpdesk and the side panel find it from `KnowledgeUrl` in the Support Hub's settings, which its installer fills in.

The files listed in `release/check.mjs` are shared with the other apps, and must be the same in each.

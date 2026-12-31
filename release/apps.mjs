export const APPS = [
  { key: 'panel', folder: 'panel', name: 'Support Hub Panel', package: 'support-hub.sppkg', product: 'hub', summary: 'The Support tab that all staff use' },
  { key: 'helpdesk', folder: 'helpdesk', name: 'Support Hub Helpdesk', package: 'support-hub-helpdesk.sppkg', product: 'hub', summary: 'The full page where the teams manage requests' },
  { key: 'knowledge', folder: 'knowledge', name: 'Support Hub Knowledge Base', package: 'support-hub-knowledge.sppkg', product: 'knowledge', summary: 'Help articles that people can search, with templates and approvals' },
  { key: 'cards', folder: 'cards', name: 'Support Hub Intranet Cards', package: 'support-hub-cards.sppkg', product: 'cards', summary: 'Cards for your intranet that show requests, help articles and service status' }
];

/** What can be installed on its own. Each has its own script and file to double-click. */
export const PRODUCTS = [
  { key: 'hub', name: 'Support Hub', script: 'install.ps1', command: 'Support-Hub' },
  { key: 'knowledge', name: 'Knowledge Base', script: 'knowledge-base.ps1', command: 'Knowledge-Base' },
  { key: 'cards', name: 'Intranet Cards', script: 'intranet-cards.ps1', command: 'Intranet-Cards' }
];

/** Where each branch is published. The downloads have the address written into them, so change it here if it moves. */
export const SITES = {
  live: 'https://releases.pnp.supporthub.farnworth.org.uk',
  test: 'https://releases.stage.pnp.supporthub.farnworth.org.uk'
};

/** The flows on the releases page. The installers make copies that are filled in for the person's own sites. */
export const FLOWS = ['IT Support', 'Site Team'].flatMap(team => {
  const id = team.replace(' ', '-');
  return [
    { name: `${team}: emails`, main: true, summary: 'puts replies, and anyone copied in, into the Helpdesk, and turns new emails into requests. For a shared mailbox',
      from: `helpdesk/flow/${id}-Emails-shared.zip`, file: `${id}-emails.zip` },
    { name: `${team}: emails, own mailbox`, summary: 'use this instead if the team’s address is one person’s own mailbox. It only takes replies',
      from: `helpdesk/flow/${id}-Emails-own.zip`, file: `${id}-emails-own-mailbox.zip` },
    { name: `${team}: send emails`, summary: 'only needed if people change requests in the SharePoint list instead of the Helpdesk',
      from: `panel/flow/${id}-Email-Users.zip`, file: `${id}-send-emails.zip` }
  ];
});

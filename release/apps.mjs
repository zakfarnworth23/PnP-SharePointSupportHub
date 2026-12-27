export const APPS = [
  { key: 'panel', folder: 'panel', name: 'Support Hub Panel', package: 'support-hub.sppkg', summary: 'The Support tab that all staff use' },
  { key: 'helpdesk', folder: 'helpdesk', name: 'Support Hub Helpdesk', package: 'support-hub-helpdesk.sppkg', summary: 'The full page where the teams manage requests' }
];

/** Where each branch is published. The downloads have the address written into them, so change it here if it moves. */
export const SITES = {
  live: 'https://releases.pnp.supporthub.farnworth.org.uk',
  test: 'https://releases.stage.pnp.supporthub.farnworth.org.uk'
};

/** The flows on the releases page, which fills them in. The ones the apps can do without are in a section of their own. */
export const FLOWS = ['IT Support', 'Site Team'].flatMap(team => {
  const id = team.replace(' ', '-');
  const mailbox = team === 'IT Support' ? 'it' : 'siteTeam';
  return [
    { name: `${team}: receive replies`, main: true, mailbox, save: `${team} - receive replies.zip`,
      from: `helpdesk/flow/${id}-Email-Replies-shared.zip`, file: `${id}-receive-replies-shared.zip` },
    { name: `${team}: receive replies, own mailbox`, summary: 'if the team’s address is one person’s own mailbox. Use it instead of the one above, not as well', save: `${team} - receive replies.zip`,
      from: `helpdesk/flow/${id}-Email-Replies-own.zip`, file: `${id}-receive-replies-own.zip` },
    { name: `${team}: send emails`, summary: 'if people change requests in the SharePoint list instead of the Helpdesk. After importing it, open it and choose the list', save: `${team} - send emails.zip`,
      from: `panel/flow/${id}-Email-Users.zip`, file: `${id}-send-emails.zip` }
  ];
});

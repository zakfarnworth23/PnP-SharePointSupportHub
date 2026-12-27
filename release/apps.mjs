export const APPS = [
  { key: 'panel', folder: 'panel', name: 'Support Hub Panel', package: 'support-hub.sppkg', summary: 'The Support tab that all staff use' },
  { key: 'helpdesk', folder: 'helpdesk', name: 'Support Hub Helpdesk', package: 'support-hub-helpdesk.sppkg', summary: 'The full page where the teams manage requests' }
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
    { name: `${team}: receive replies`, main: true, summary: 'puts people’s email replies into the Helpdesk conversation, from the team’s shared mailbox',
      from: `helpdesk/flow/${id}-Email-Replies-shared.zip`, file: `${id}-receive-replies.zip` },
    { name: `${team}: new requests from email`, main: true, summary: 'turns new emails to the team’s shared mailbox into requests, if they are from your own domains',
      from: `helpdesk/flow/${id}-New-Requests.zip`, file: `${id}-new-requests-from-email.zip` },
    { name: `${team}: receive replies, own mailbox`, summary: 'use this instead if the team’s address is one person’s own mailbox',
      from: `helpdesk/flow/${id}-Email-Replies-own.zip`, file: `${id}-receive-replies-own-mailbox.zip` },
    { name: `${team}: send emails`, summary: 'only needed if people change requests in the SharePoint list instead of the Helpdesk',
      from: `panel/flow/${id}-Email-Users.zip`, file: `${id}-send-emails.zip` }
  ];
});

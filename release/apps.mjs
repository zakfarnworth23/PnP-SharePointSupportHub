export const APPS = [
  { key: 'panel', folder: 'panel', name: 'Support Hub Panel', package: 'support-hub.sppkg', summary: 'The Support tab that all staff use' },
  { key: 'helpdesk', folder: 'helpdesk', name: 'Support Hub Helpdesk', package: 'support-hub-helpdesk.sppkg', summary: 'The full page where the teams manage requests' }
];

/** Where each branch is published. The downloads have the address written into them, so change it here if it moves. */
export const SITES = {
  live: 'https://releases.pnp.supporthub.farnworth.org.uk',
  test: 'https://releases.stage.pnp.supporthub.farnworth.org.uk'
};

/** The blank flows on the releases page. The installers make copies that are filled in for the person's own sites. */
export const FLOWS = ['IT Support', 'Site Team'].flatMap(team => {
  const id = team.replace(' ', '-');
  return [
    { name: `${team}: send emails`, from: `panel/flow/${id}-Email-Users.zip`, file: `${id}-send-emails-BLANK.zip`,
      summary: 'emails the person when their request is answered or its status changes' },
    { name: `${team}: receive replies, shared mailbox`, from: `helpdesk/flow/${id}-Email-Replies-shared.zip`, file: `${id}-receive-replies-shared-BLANK.zip`,
      summary: 'puts email replies into the Helpdesk conversation, from a shared mailbox' },
    { name: `${team}: receive replies, own mailbox`, from: `helpdesk/flow/${id}-Email-Replies-own.zip`, file: `${id}-receive-replies-own-BLANK.zip`,
      summary: 'the same, from someone’s own mailbox' }
  ];
});

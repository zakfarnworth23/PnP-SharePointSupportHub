export const APPS = [
  { key: 'panel', folder: 'panel', name: 'Support Hub Panel', package: 'support-hub.sppkg', summary: 'The Support tab that all staff use' },
  { key: 'helpdesk', folder: 'helpdesk', name: 'Support Hub Helpdesk', package: 'support-hub-helpdesk.sppkg', summary: 'The full page where the teams manage requests' }
];

/** Where each branch is published. The downloads have the address written into them, so change it here if it moves. */
export const SITES = {
  live: 'https://releases.pnp.supporthub.farnworth.org.uk',
  test: 'https://releases.stage.pnp.farnworth.org.uk'
};

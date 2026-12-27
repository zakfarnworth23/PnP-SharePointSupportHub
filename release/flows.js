// On the releases page: fills in a Power Automate flow with someone's own SharePoint site and mailbox, in their browser.
// Nothing they type leaves it.
import { strFromU8, strToU8, unzipSync, zipSync } from './fflate.js';

/** The site from the address of any page on it, or nothing if it isn't a SharePoint address. */
export function readSite(text) {
  const match = /^(?:https:\/\/)?([\w-]+\.sharepoint\.com)(\/(?:sites|teams)\/[\w.~%-]+)?(?:[/?#].*)?$/i.exec(text.trim());
  return match && !/-admin\./i.test(match[1]) ? `https://${match[1]}${match[2] || '/sites/SupportHub'}` : undefined;
}

export const readMailbox = text => (/^[^@\s"'\\<>]+@[^@\s"'\\<>]+\.[^@\s"'\\<>]+$/.exec(text.trim()) || [])[0];

export function fillFlow(zip, site, mailbox) {
  const files = unzipSync(zip);
  for (const name of Object.keys(files).filter(n => n.endsWith('/definition.json'))) {
    files[name] = strToU8(strFromU8(files[name]).replace(/"dataset":"https:\/\/[^"]*"/g, () => `"dataset":"${site}"`).replace(/YOURMAILBOX/g, () => mailbox));
  }
  return zipSync(files);
}

const form = document.getElementById('flow-form');
const field = name => form.elements.namedItem(name);
const saved = 'support-hub-flow-details';
try { Object.entries(JSON.parse(localStorage.getItem(saved) || '{}')).forEach(([name, value]) => { field(name).value = value; }); } catch { /* It starts empty. */ }

form.addEventListener('submit', event => event.preventDefault());
form.querySelectorAll('button[data-file]').forEach(button => button.addEventListener('click', async () => {
  const status = document.getElementById('flow-status');
  const say = (text, bad) => { status.textContent = text; status.className = bad ? 'bad' : ''; };
  const { file, needs, save } = button.dataset;
  const site = readSite(field('site').value);
  const mailbox = needs ? readMailbox(field(needs).value) : '';
  if (!site) { say('Type the address of your Support Hub site, such as https://contoso.sharepoint.com/sites/SupportHub.', true); field('site').focus(); return; }
  if (needs && !mailbox) { say('Type the full email address of that team’s mailbox.', true); field(needs).focus(); return; }
  try { localStorage.setItem(saved, JSON.stringify({ site: field('site').value, it: field('it').value, siteTeam: field('siteTeam').value })); } catch { /* Not essential. */ }
  try {
    const response = await fetch(`/${file}`);
    if (!response.ok) { throw new Error(String(response.status)); }
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([fillFlow(new Uint8Array(await response.arrayBuffer()), site, mailbox)], { type: 'application/zip' }));
    link.download = save;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 60000);
    say(`Downloaded ${save}, for ${site}${mailbox && ` and ${mailbox}`}.`);
  } catch {
    say('That couldn’t be downloaded. Refresh the page, sign in and try again.', true);
  }
}));

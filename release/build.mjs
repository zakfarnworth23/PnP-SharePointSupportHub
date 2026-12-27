// Builds and tests both apps, then makes the website in /site: the downloads, latest.json and a page that lists them.
import { execSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zipSync } from 'fflate';
import { APPS, FLOWS, SITES } from './apps.mjs';
import { page } from './page.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const site = join(root, 'site');
// Vercel sets this. Only the prod branch is production; everything else is for testing.
const live = process.env.VERCEL_ENV === 'production';
const channel = live ? 'live' : 'test';
const baseUrl = SITES[channel];

const files = {};
const addFolder = (from, to, into) => {
  for (const name of readdirSync(from)) {
    const path = join(from, name);
    if (['answers.json', 'setup-log.txt', 'Flows'].includes(name)) { continue; }
    if (statSync(path).isDirectory()) { addFolder(path, `${to}/${name}`, into); } else { into[`${to}/${name}`] = readFileSync(path); }
  }
};
// Notepad needs Windows line endings.
const windows = text => Buffer.from(text.replace(/\r?\n/g, '\r\n'));
const save = (name, contents) => {
  const zip = zipSync(contents, { level: 9 });
  writeFileSync(join(site, name), zip);
  files[name] = { file: name, sha256: createHash('sha256').update(zip).digest('hex'), size: zip.length };
  return files[name];
};
const escape = text => text.replace(/&/g, '&amp;').replace(/</g, '&lt;');

rmSync(site, { recursive: true, force: true });
mkdirSync(site, { recursive: true });

// Shown at the bottom of both apps.
const channelName = live ? 'Prod' : 'Stage';
for (const app of APPS) {
  const file = join(root, app.folder, 'src/common/channel.ts');
  writeFileSync(file, readFileSync(file, 'utf8').replace(/= '(Stage|Prod)';/, `= '${channelName}';`));
}

const released = {};
for (const app of APPS) {
  const folder = join(root, app.folder);
  if (!process.argv.includes('--skip-build')) { execSync('npm run build', { cwd: folder, stdio: 'inherit' }); }
  const version = JSON.parse(readFileSync(join(folder, 'package.json'), 'utf8')).version;
  const contents = {};
  addFolder(join(folder, 'installer'), app.name, contents);
  addFolder(join(folder, 'flow'), `${app.name}/Files/flows`, contents);
  contents[`${app.name}/Files/${app.package}`] = readFileSync(join(folder, 'sharepoint/solution', app.package));
  const readMe = `${app.name}/1 - READ ME FIRST.txt`;
  contents[readMe] = windows(contents[readMe].toString());
  const notes = readFileSync(join(root, `release/notes/${app.key}-${version}.txt`), 'utf8').trim().split(/\r?\n/);
  const { id } = JSON.parse(readFileSync(join(folder, 'config/package-solution.json'), 'utf8')).solution;
  released[app.key] = { id, name: app.name, version, notes, ...save(`${app.name.replace(/ /g, '-')}-${version}.zip`, contents) };
}

const indent = (text, by) => text.replace(/^(?=.)/gm, by);
const download = readFileSync(join(root, 'release/updater/download.ps1'), 'utf8').trimEnd();
const fill = (name, by = '') => readFileSync(join(root, 'release/updater', name), 'utf8')
  .replace('__DOWNLOAD__', () => indent(download, by)).replace(/__BASE_URL__/g, baseUrl).replace(/__CHANNEL__/g, channel);
writeFileSync(join(site, 'install.ps1'), fill('install.ps1', '  '));
writeFileSync(join(site, 'Update.ps1'), fill('Update.ps1'));
copyFileSync(join(root, 'panel/installer/Files/Common.ps1'), join(site, 'Common.ps1'));
const command = live ? 'Support-Hub.cmd' : 'Support-Hub-TEST.cmd';
writeFileSync(join(site, command), windows(fill('support-hub.cmd')));

writeFileSync(join(site, 'latest.json'), JSON.stringify({ channel, released: new Date().toISOString(), apps: released }, undefined, 2));

for (const flow of FLOWS) { copyFileSync(join(root, flow.from), join(site, flow.file)); }
copyFileSync(join(root, 'release/flows.js'), join(site, 'flows.js'));
copyFileSync(join(root, 'node_modules/fflate/esm/browser.js'), join(site, 'fflate.js'));
const flowData = f => `data-file="${f.file}" data-save="${f.save}"${f.mailbox ? ` data-needs="${f.mailbox}"` : ''}`;

const line = `irm ${baseUrl}/install.ps1 | iex`;
writeFileSync(join(site, 'index.html'), page(`Support Hub releases${live ? '' : ' (test)'}`, `<h1>Support Hub releases</h1>
${live ? '' : `<p class="test">These are test versions, and they install on whichever SharePoint you sign in to. The live ones will be at <a href="${SITES.live}">${SITES.live.replace('https://', '')}</a>.</p>`}
<section>
<h2>Install or update</h2>
<p>Both ways ask for this site’s password, then ask you to sign in to the Microsoft 365 tenant you want. They see what is installed there, and either set everything up or update it. Nothing changes until you say yes.</p>
<h3>Download and double-click</h3>
<p>Keep the file. You can use it for every update, and for more than one tenant.</p>
<p><a class="button" href="/${command}" download>Download ${command}</a></p>
<h3>Or paste this into PowerShell 7</h3>
<div class="line"><code id="line">${line}</code><button class="button" type="button" id="copy">Copy</button></div>
</section>
<section>
<h2>Power Automate flows</h2>
<p>These put people’s email replies into the Helpdesk conversation. You need one for each team. Type your details and the downloads are filled in, ready to import. Your details stay in this browser.</p>
<form id="flow-form">
<label for="site">Support Hub site</label><input id="site" name="site" placeholder="https://contoso.sharepoint.com/sites/SupportHub" autocomplete="off">
<label for="it">IT Support mailbox</label><input id="it" name="it" type="email" autocomplete="off">
<label for="siteTeam">Site Team mailbox</label><input id="siteTeam" name="siteTeam" type="email" autocomplete="off">
<p class="buttons">${FLOWS.filter(f => f.main).map(f => `<button class="button" type="button" ${flowData(f)}>${f.name}</button>`).join('')}</p>
<p id="flow-status" role="status"></p>
<details><summary>Other flows, which most people don’t need</summary><ul>${FLOWS.filter(f => !f.main).map(f => `<li><button class="link" type="button" ${flowData(f)}>${f.name}</button>, ${f.summary}</li>`).join('')}</ul></details>
</form>
<p>To import one: <a href="https://make.powerautomate.com">make.powerautomate.com</a>, then My flows, Import, Import Package (Legacy). Pick your connections, import it, then turn it on. Use an account that can open the mailbox and is an owner of the site.</p>
<p>If you have more than one site, or a team’s list is on another SharePoint site, use the ones the installer makes instead. They are in Documents, Support Hub, your tenant’s name, then the Flows folder for each app.</p>
</section>
${APPS.map(app => [app, released[app.key]]).map(([app, r]) => `<section>
<h2>${r.name} ${r.version}</h2>
<p>${app.summary}</p>
<ul>${r.notes.map(n => `<li>${escape(n)}</li>`).join('')}</ul>
<p><a href="/${r.file}">Download the zip</a> to install it by hand.</p>
</section>`).join('\n')}
<section><p>Developed by <a href="https://www.farnworth.org.uk">Zak Farnworth</a>. <a href="/sign-out">Sign out</a></p></section>
<script>
document.getElementById('copy').onclick = function () {
  var button = this;
  navigator.clipboard.writeText(document.getElementById('line').textContent).then(function () {
    button.textContent = 'Copied';
    setTimeout(function () { button.textContent = 'Copy'; }, 2000);
  });
};
</script>
<script type="module" src="/flows.js"></script>`));
console.log(`Made the ${channel} site for ${baseUrl}: ${Object.keys(files).join(', ')}`);

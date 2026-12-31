// Builds and tests the apps, then makes the website in /site: the downloads, latest.json and a page that lists them.
import { execSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zipSync } from 'fflate';
import { APPS, FLOWS, PRODUCTS, SITES } from './apps.mjs';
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

// Shown at the bottom of each app.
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
  if (existsSync(join(folder, 'flow'))) { addFolder(join(folder, 'flow'), `${app.name}/Files/flows`, contents); }
  contents[`${app.name}/Files/${app.package}`] = readFileSync(join(folder, 'sharepoint/solution', app.package));
  const readMe = `${app.name}/1 - READ ME FIRST.txt`;
  contents[readMe] = windows(contents[readMe].toString());
  const notes = readFileSync(join(root, `release/notes/${app.key}-${version}.txt`), 'utf8').trim().split(/\r?\n/);
  const { id, name: title } = JSON.parse(readFileSync(join(folder, 'config/package-solution.json'), 'utf8')).solution;
  released[app.key] = { id, title, package: app.package, product: app.product, name: app.name, version, notes, ...save(`${app.name.replace(/ /g, '-')}-${version}.zip`, contents) };
}

const indent = (text, by) => text.replace(/^(?=.)/gm, by);
const download = readFileSync(join(root, 'release/updater/download.ps1'), 'utf8').trimEnd();
const fill = (name, by = '') => readFileSync(join(root, 'release/updater', name), 'utf8')
  .replace('__DOWNLOAD__', () => indent(download, by)).replace(/__BASE_URL__/g, baseUrl).replace(/__CHANNEL__/g, channel);
writeFileSync(join(site, 'Update.ps1'), fill('Update.ps1'));
copyFileSync(join(root, 'panel/installer/Files/Common.ps1'), join(site, 'Common.ps1'));
const commandFile = product => `${product.command}${live ? '' : '-TEST'}.cmd`;
for (const product of PRODUCTS) {
  const forProduct = text => text.replace(/__PRODUCT_NAME__/g, product.name).replace(/__PRODUCT__/g, product.key).replace(/__SCRIPT__/g, product.script);
  writeFileSync(join(site, product.script), forProduct(fill('install.ps1', '  ')));
  writeFileSync(join(site, commandFile(product)), windows(forProduct(fill('support-hub.cmd'))));
}

writeFileSync(join(site, 'latest.json'), JSON.stringify({ channel, released: new Date().toISOString(), apps: released }, undefined, 2));

for (const flow of FLOWS) { copyFileSync(join(root, flow.from), join(site, flow.file)); }
const flowLink = f => `<li><a href="/${f.file}">${f.name}</a>: ${f.summary}</li>`;

const [hub, knowledge, cards] = PRODUCTS;
const install = product => {
  const file = commandFile(product);
  return `<h3>Download and double-click</h3>
<p>Keep the file. You can use it for every update, and for more than one tenant.</p>
<p><a class="button" href="/${file}" download>Download ${file}</a></p>
<h3>Or paste this into PowerShell 7</h3>
<div class="line"><code>irm ${baseUrl}/${product.script} | iex</code><button class="button copy" type="button">Copy</button></div>`;
};
const release = app => `<h2>${released[app.key].name} ${released[app.key].version}</h2>
<p>${app.summary}</p>
<ul>${released[app.key].notes.map(n => `<li>${escape(n)}</li>`).join('')}</ul>
<p><a href="/${released[app.key].file}">Download the zip</a> to install it by hand.</p>`;
writeFileSync(join(site, 'index.html'), page(`Support Hub releases${live ? '' : ' (test)'}`, `<h1>Support Hub releases</h1>
${live ? '' : `<p class="test">These are test versions, and they install on whichever SharePoint you sign in to. The live ones will be at <a href="${SITES.live}">${SITES.live.replace('https://', '')}</a>.</p>`}
<section>
<h2>Install or update Support Hub</h2>
<p>The side panel and the Helpdesk. Both ways ask for this site’s password, then ask you to sign in to the Microsoft 365 tenant you want. They see what is installed there, and either set everything up or update it. Nothing changes until you say yes.</p>
${install(hub)}
</section>
<section>
<h2>Install or update the Knowledge Base</h2>
<p>Optional. Help articles that people can search, with templates, approvals and a private area for IT. It works on its own. If Support Hub is there, it connects by itself: staff can send articles from the Helpdesk, and people find them in the side panel.</p>
${install(knowledge)}
</section>
<section>
<h2>Install or update the Intranet Cards</h2>
<p>Optional, and needs Support Hub. Cards for your home page that show people a reply to their request, a service that isn’t working or a help article. The article cards need the Knowledge Base too.</p>
${install(cards)}
</section>
<section>
<h2>Power Automate flows</h2>
<p>You need one for each team.</p>
<ul>${FLOWS.filter(f => f.main).map(flowLink).join('')}</ul>
<p>Most people don’t need these:</p>
<ul>${FLOWS.filter(f => !f.main).map(flowLink).join('')}</ul>
<p>Go to <a href="https://make.powerautomate.com">make.powerautomate.com</a>, then My flows, Import, Import Package (Legacy). After importing one, edit it. Choose the mailbox in the first step, then change the three steps that say CHANGE THIS: your Support Hub site, the mailbox again, and your domains. In the send emails ones, choose your site and list instead. Then save it and turn it on.</p>
<p>If you have an earlier “receive replies” or “new requests from email” flow, delete it. This does both jobs, and you would get everything twice.</p>
</section>
${APPS.map(app => `<section>
${release(app)}
</section>`).join('\n')}
<section><p>Developed by <a href="https://www.farnworth.org.uk">Zak Farnworth</a>. <a href="/sign-out">Sign out</a></p></section>
<script>
document.querySelectorAll('.copy').forEach(function (button) {
  button.onclick = function () {
    navigator.clipboard.writeText(button.previousElementSibling.textContent).then(function () {
      button.textContent = 'Copied';
      setTimeout(function () { button.textContent = 'Copy'; }, 2000);
    });
  };
});
</script>`));
console.log(`Made the ${channel} site for ${baseUrl}: ${Object.keys(files).join(', ')}`);

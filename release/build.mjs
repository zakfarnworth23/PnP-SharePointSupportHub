// Builds and tests both apps, then makes the website in /site: the downloads, latest.json and a page that lists them.
import { execSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zipSync } from 'fflate';
import { APPS } from './apps.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const site = join(root, 'site');
// Vercel sets this. Only the prod branch is production; everything else is for testing.
const live = process.env.VERCEL_ENV === 'production';
const channel = live ? 'live' : 'test';
const baseUrl = live ? 'https://releases.farnworth.org.uk' : 'https://releases.stage.farnworth.org.uk';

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
  released[app.key] = { name: app.name, version, notes, ...save(`${app.name.replace(/ /g, '-')}-${version}.zip`, contents) };
}

const updater = {};
addFolder(join(root, 'release/updater'), 'Support Hub Updater', updater);
const script = 'Support Hub Updater/Files/Update.ps1';
updater[script] = Buffer.from(updater[script].toString().replace('__BASE_URL__', baseUrl).replace('__CHANNEL__', channel));
updater['Support Hub Updater/READ ME.txt'] = windows(updater['Support Hub Updater/READ ME.txt'].toString());
const updaterFile = save('Support-Hub-Updater.zip', updater);

writeFileSync(join(site, 'latest.json'), JSON.stringify({ channel, released: new Date().toISOString(), apps: released }, undefined, 2));

const card = (title, summary, file, extra = '') => `<section><h2>${title}</h2><p>${summary}</p>${extra}<p><a class="button" href="/${file.file}">Download</a></p></section>`;
writeFileSync(join(site, 'index.html'), `<!doctype html>
<html lang="en-GB">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width"><meta name="robots" content="noindex">
<title>Support Hub releases${live ? '' : ' (test)'}</title>
<style>
:root{color-scheme:light dark;--page:#fff;--text:#242424;--sub:#5c5c5c;--line:#e5e5e5;--accent:#03787c;--on:#fff}
@media (prefers-color-scheme:dark){:root{--page:#1f1f1f;--text:#f5f5f5;--sub:#b8b8b8;--line:#3d3d3d;--accent:#4fb0b4;--on:#101414}}
body{max-width:680px;margin:0 auto;padding:48px 24px;font:16px/24px "Segoe UI",system-ui,sans-serif;color:var(--text);background:var(--page)}
h1{margin:0 0 8px;font-size:30px;line-height:38px;font-weight:600}h2{margin:0;font-size:20px;font-weight:600}p{margin:8px 0;color:var(--sub)}
section{padding:24px 0;border-top:1px solid var(--line)}ul{margin:8px 0;padding-left:20px}a{color:var(--accent)}
.button{display:inline-block;padding:8px 20px;font-weight:600;text-decoration:none;color:var(--on);background:var(--accent);border-radius:2px}
.test{padding:12px 16px;color:#7a4100;background:#fdebcf;border-radius:4px}
</style>
</head>
<body>
<h1>Support Hub releases</h1>
${live ? '' : `<p class="test">These are test versions. The live ones are at <a href="https://releases.farnworth.org.uk">releases.farnworth.org.uk</a>.</p>`}
${card('Updater', 'Download this once. Each time you run it, it fetches and installs the newest versions.', updaterFile)}
${APPS.map(app => released[app.key]).map((r, i) => card(`${r.name} ${r.version}`, APPS[i].summary, r, `<ul>${r.notes.map(n => `<li>${escape(n)}</li>`).join('')}</ul>`)).join('\n')}
<section><p>Developed by <a href="https://www.farnworth.org.uk">Zak Farnworth</a></p></section>
</body>
</html>
`);
console.log(`Made the ${channel} site: ${Object.keys(files).join(', ')}`);

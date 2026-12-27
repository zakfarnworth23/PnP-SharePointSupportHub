// Stops a release if the two apps have drifted apart, or a version number was only changed in one place.
import { readFileSync, existsSync } from 'node:fs';
import { APPS } from './apps.mjs';

const problems = [];
const read = path => readFileSync(new URL(`../${path}`, import.meta.url), 'utf8');

const SHARED = [
  'src/common/theme.ts', 'src/common/components/Icons.tsx', 'src/common/components/useHub.ts', 'src/common/components/usePolling.ts',
  'src/common/services/ISupportHubService.ts', 'src/common/services/SupportHubService.ts', 'src/common/services/attachments.ts',
  'src/common/services/unread.ts', 'installer/Files/Common.ps1'
];
for (const file of SHARED) {
  if (read(`panel/${file}`) !== read(`helpdesk/${file}`)) {
    problems.push(`${file} is different in panel and helpdesk. Copy the change to both.`);
  }
}
for (const app of APPS) {
  const version = JSON.parse(read(`${app.folder}/package.json`)).version;
  const solution = JSON.parse(read(`${app.folder}/config/package-solution.json`)).solution;
  for (const [where, found] of [['package-solution.json', solution.version], ['package-solution.json feature', solution.features[0].version]]) {
    if (found !== `${version}.0`) { problems.push(`${app.folder}: package.json is ${version} but ${where} is ${found}.`); }
  }
  if (!read(`${app.folder}/installer/1 - READ ME FIRST.txt`).split('\n')[0].endsWith(version)) {
    problems.push(`${app.folder}: the first line of the READ ME doesn't say ${version}.`);
  }
  if (!existsSync(new URL(`../release/notes/${app.key}-${version}.txt`, import.meta.url))) {
    problems.push(`${app.folder}: release/notes/${app.key}-${version}.txt is missing. Say what changed, one line each.`);
  }
}
if (problems.length) {
  console.error(problems.map(p => `- ${p}`).join('\n'));
  process.exit(1);
}
console.log('Versions, notes and shared files are all in step.');

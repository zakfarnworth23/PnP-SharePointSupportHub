// Stops a release if the apps have drifted apart, or a version number was only changed in one place.
import { readFileSync, existsSync } from 'node:fs';
import { APPS } from './apps.mjs';
import { COPIES, makeDefaults } from './emails.mjs';

const problems = [];
const read = path => readFileSync(new URL(`../${path}`, import.meta.url), 'utf8');

const SHARED = [
  'src/common/theme.ts', 'src/common/components/Icons.tsx', 'src/common/components/useHub.ts', 'src/common/components/usePolling.ts', 'src/common/services/sharePoint.ts',
  'src/common/services/ISupportHubService.ts', 'src/common/services/IKnowledgeService.ts', 'src/common/services/KnowledgeService.ts', 'src/common/services/SupportHubService.ts', 'src/common/services/attachments.ts',
  'src/common/services/unread.ts', 'src/common/channel.ts', 'src/common/services/emails.ts', 'src/common/services/logo.ts', 'installer/Files/Common.ps1'
];
for (const file of SHARED) {
  for (const other of ['helpdesk', 'knowledge', 'cards']) {
    if (read(`panel/${file}`) !== read(`${other}/${file}`)) { problems.push(`${file} is different in panel and ${other}. Copy the change to both.`); }
  }
}
// Only some of the apps have these. The first one is where to change them.
const PARTLY_SHARED = {
  'src/common/components/PeopleField.tsx': ['panel', 'helpdesk', 'knowledge'],
  'src/common/components/LinkText.tsx': ['panel', 'helpdesk'],
  'src/common/components/useArticles.ts': ['panel', 'helpdesk'],
  'src/common/services/HelpdeskService.ts': ['helpdesk', 'cards'],
  'src/common/services/StatusService.ts': ['helpdesk', 'cards'],
  'src/common/services/serviceStatus.ts': ['helpdesk', 'cards']
};
for (const [file, [first, ...others]] of Object.entries(PARTLY_SHARED)) {
  for (const other of others) {
    if (read(`${first}/${file}`) !== read(`${other}/${file}`)) { problems.push(`${file} is different in ${first} and ${other}. Copy the change to both.`); }
  }
}
for (const copy of COPIES) {
  if (read(copy) !== makeDefaults()) { problems.push(`${copy} is out of date. Run: node release/emails.mjs`); }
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

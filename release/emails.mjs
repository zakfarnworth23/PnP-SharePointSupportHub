// The wording and layout of the emails live in panel/installer/Files/emails.json, which fills the SharePoint list.
// This copies them into each app, for when a row in the list has been deleted. Run it after changing that file.
import { readFileSync, writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const root = new URL('../', import.meta.url);
export const COPIES = ['panel', 'helpdesk', 'knowledge', 'cards'].map(app => `${app}/src/common/services/emailDefaults.ts`);

export function makeDefaults() {
  const { emails, layout } = JSON.parse(readFileSync(new URL('panel/installer/Files/emails.json', root), 'utf8'));
  const text = value => `'${value.replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/\n/g, '\\n')}'`;
  const row = ([name, email]) => `  '${name}': {\n${Object.entries(email).map(([key, value]) => `    ${key}: ${text(value)}`).join(',\n')}\n  }`;
  return `// Made by release/emails.mjs from panel/installer/Files/emails.json. Change it there.\n\nexport const EMAIL_DEFAULTS = {\n${Object.entries(emails).map(row).join(',\n')}\n};\n\nexport const EMAIL_LAYOUT: string = [\n${layout.split('\n').map(line => `  ${text(line)}`).join(',\n')}\n].join('\\n');\n`;
}

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
  for (const copy of COPIES) { writeFileSync(new URL(copy, root), makeDefaults()); }
}

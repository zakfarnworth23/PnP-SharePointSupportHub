// Makes the email designs. node design/emails/make.mjs
import { writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
const here = fileURLToPath(new URL('.', import.meta.url));
const accent = '#03787c';
const font = "'Segoe UI','Segoe UI Web (West European)',-apple-system,Roboto,Helvetica,Arial,sans-serif";
const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
const logo = 'data:image/svg+xml;base64,' + Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="170" height="40"><rect x="1" y="1" width="168" height="38" rx="3" fill="#f3f2f1" stroke="#8a8886" stroke-dasharray="5 4"/><text x="85" y="25" text-anchor="middle" font-family="Segoe UI,Arial" font-size="14" font-weight="600" fill="#605e5c">YOUR LOGO</text></svg>').toString('base64');

const p = (html, extra = '') => `<p style="margin:0 0 16px;font-family:${font};font-size:15px;line-height:22px;color:#323130;${extra}">${html}</p>`;
const quote = q => `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 24px;"><tr><td bgcolor="#f3f2f1" style="padding:16px 20px;font-family:${font};font-size:15px;line-height:22px;color:#323130;background:#f3f2f1;">
<span style="font-weight:600;">${esc(q.by)}</span> <span style="font-size:13px;color:#605e5c;">${esc(q.at)}</span><br>${esc(q.text)}</td></tr></table>`;
const details = rows => `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 24px;border-top:1px solid #e1dfdd;">${Object.entries(rows).map(([k, v]) => `
<tr><td width="130" valign="top" style="padding:9px 12px 9px 0;font-family:${font};font-size:14px;line-height:20px;color:#605e5c;border-bottom:1px solid #e1dfdd;">${k}</td><td valign="top" style="padding:9px 0;font-family:${font};font-size:14px;line-height:20px;color:#323130;border-bottom:1px solid #e1dfdd;">${esc(v)}</td></tr>`).join('')}</table>`;
const button = text => `<table role="presentation" cellpadding="0" cellspacing="0" style="margin:0 0 8px;"><tr><td bgcolor="${accent}" style="background:${accent};border-radius:2px;"><a href="#" style="display:inline-block;padding:9px 20px;font-family:${font};font-size:15px;line-height:20px;font-weight:600;color:#ffffff;text-decoration:none;">${text}</a></td></tr></table>`;

export const email = e => `<!doctype html>
<html lang="en-GB"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>${esc(e.subject)}</title></head>
<body style="margin:0;padding:0;background:#f3f2f1;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#f3f2f1" style="background:#f3f2f1;"><tr><td align="center" style="padding:24px 12px 32px;">
<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;">
${e.replyable ? `<tr><td style="padding:0 0 12px;font-family:${font};font-size:12px;line-height:16px;color:#605e5c;">Reply above this line to add to your request</td></tr>` : ''}
<tr><td bgcolor="#ffffff" style="background:#ffffff;border:1px solid #e1dfdd;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0">
<tr><td style="padding:24px 32px 20px;border-bottom:1px solid #e1dfdd;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td><img src="${logo}" alt="Your organisation" height="40" style="display:block;height:40px;border:0;"></td><td align="right" style="font-family:${font};font-size:14px;line-height:20px;color:#605e5c;">${e.team}</td></tr></table></td></tr>
<tr><td style="padding:28px 32px 32px;">
<h1 style="margin:0 0 4px;font-family:${font};font-size:24px;line-height:32px;font-weight:600;color:#201f1e;">${esc(e.heading)}</h1>
<p style="margin:0 0 20px;font-family:${font};font-size:14px;line-height:20px;color:#605e5c;">${esc(e.about)}</p>
${e.message.map(m => p(esc(m))).join('\n')}
${e.quote ? quote(e.quote) : ''}
${e.rows ? details(e.rows) : ''}
${button(e.button)}
</td></tr></table></td></tr>
<tr><td style="padding:16px 4px 0;font-family:${font};font-size:12px;line-height:18px;color:#605e5c;">${esc(e.footer)}<br>Your organisation</td></tr>
</table></td></tr></table></body></html>`;

const req = '#1042, No picture on the projector';
const rows = { Site: 'Riverside', Location: 'Room 7', Category: 'Audio Visual, Projector', Priority: 'High' };
const you = 'You’re getting this because you sent this request.';
const staff = 'You’re getting this because you’re in the IT Support team for Riverside.';
export const emails = [
  { key: 'new-request', name: 'New request', to: 'The team', team: 'IT Support', subject: '[IT Support Riverside #1042] No picture on the projector', heading: 'New request', about: req, message: [], quote: { by: 'Sam Reid', at: 'Today, 09:10', text: 'It turns on, but the screen stays blank. I have a lesson at 11.' }, rows, button: 'Open the request', footer: staff },
  { key: 'reply', name: 'The team replied', to: 'The person', replyable: true, team: 'IT Support', subject: '[IT Support Riverside #1042] No picture on the projector', heading: 'IT Support has replied', about: req, message: ['Hi Sam,'], quote: { by: 'Priya Shah', at: 'Today, 09:32', text: 'Thanks for letting us know. Could you check whether the cable at the back of the PC is pushed in?' }, rows: { Status: 'Waiting for your reply' }, button: 'View your request', footer: you + ' To answer, reply to this email or open the Support tab on any SharePoint page.' },
  { key: 'resolved', name: 'Status changed', to: 'The person', replyable: true, team: 'IT Support', subject: '[IT Support Riverside #1042] No picture on the projector', heading: 'Your request is resolved', about: req, message: ['Hi Sam,'], quote: { by: 'Priya Shah', at: 'Today, 10:15', text: 'All sorted. The cable had come loose, so I’ve swapped it for a longer one.' }, rows: { Status: 'Resolved' }, button: 'View your request', footer: you + ' If it isn’t fixed, reply to this email and we’ll look again.' },
  { key: 'person-update', name: 'The person replied or closed it', to: 'The team', team: 'IT Support', subject: '[IT Support Riverside #1042] Update: No picture on the projector', heading: 'Sam Reid has added an update', about: req, message: [], quote: { by: 'Sam Reid', at: 'Today, 09:40', text: 'I pushed it back in and it works, thank you!' }, rows: { Site: 'Riverside', Status: 'In progress' }, button: 'Open the request', footer: staff },
  { key: 'assigned', name: 'Assigned to you', to: 'A team member', team: 'IT Support', subject: 'Assigned to you: IT Support request 1042, No picture on the projector', heading: 'This request is now yours', about: req, message: ['Hi Priya,', 'Tom Baker assigned this request to you.'], quote: { by: 'Sam Reid', at: 'Today, 09:10', text: 'It turns on, but the screen stays blank. I have a lesson at 11.' }, rows, button: 'Open the request', footer: 'You’re getting this because the request was assigned to you.' },
  { key: 'mentioned', name: 'You were mentioned', to: 'A team member', team: 'IT Support', subject: 'You were mentioned: IT Support request 1042, No picture on the projector', heading: 'Priya Shah mentioned you', about: req, message: ['Hi Tom,'], quote: { by: 'Priya Shah', at: 'Internal note, today, 09:45', text: '@Tom Baker do we have a spare HDMI cable in the store room?' }, button: 'Open the request', footer: 'You’re getting this because someone in your team mentioned you.' },
  { key: 'logged', name: 'Logged for you', to: 'The person', replyable: true, team: 'Site Team', subject: '[Site Team Hillside #208] Radiator not working', heading: 'We’ve logged a request for you', about: '#208, Radiator not working', message: ['Hi Nia,', 'Chris Webb logged this for you. We’ll email you when there is news.'], quote: { by: 'Your request', at: 'Today, 08:40', text: 'The radiator by the window is cold, and has been since Monday.' }, rows: { Site: 'Hillside', Location: 'Office 2', Category: 'Heating or lighting', Priority: 'Normal' }, button: 'View your request', footer: 'You’re getting this because the Site Team logged a request for you. To answer, reply to this email.' }
];
for (const e of emails) { writeFileSync(here + e.key + '.html', email(e)); }
const attr = s => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
writeFileSync(here + 'all-emails.html', `<!doctype html><html lang="en-GB"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>Support Hub email designs</title><style>
body{margin:0;font:15px/22px 'Segoe UI',system-ui,sans-serif;color:#242424;background:#fff}header{padding:24px 24px 12px;max-width:1100px;margin:auto}h1{margin:0 0 4px;font-size:24px;line-height:32px;font-weight:600}p{margin:0;color:#5c5c5c}
main{max-width:1100px;margin:auto;padding:12px 24px 48px;display:grid;grid-template-columns:230px minmax(0,1fr);gap:24px}nav{display:flex;flex-direction:column;gap:2px}
button{padding:8px 12px;font:inherit;text-align:left;color:inherit;background:none;border:0;border-left:3px solid transparent;cursor:pointer}button small{display:block;color:#5c5c5c;font-size:13px;line-height:18px}button[aria-pressed=true]{background:#e5f1f1;border-color:${accent};font-weight:600}button small{font-weight:400}
.mail{border:1px solid #d1d1d1}.mail>div{padding:12px 16px;border-bottom:1px solid #d1d1d1;overflow-wrap:anywhere}iframe{display:block;width:100%;height:760px;border:0}@media(max-width:760px){main{grid-template-columns:minmax(0,1fr)}}
</style></head><body><header><h1>Support Hub email designs</h1><p>Your logo and main colour come from the Support Hub settings.</p></header><main><nav>${emails.map((e, i) => `<button aria-pressed="${!i}" data-i="${i}">${e.name}<small>To: ${e.to}</small></button>`).join('')}</nav>
<div class="mail"><div><strong id="s"></strong></div><iframe id="f" title="Email"></iframe></div></main>
<script>var E=${JSON.stringify(emails.map(e => ({ s: e.subject, h: email(e) }))).replace(/</g, '\\u003c')};function show(i){document.getElementById('s').textContent=E[i].s;document.getElementById('f').srcdoc=E[i].h;document.querySelectorAll('nav button').forEach(function(b,n){b.setAttribute('aria-pressed',n===i)})}document.querySelectorAll('nav button').forEach(function(b){b.onclick=function(){show(+b.dataset.i)}});show(0)</script></body></html>`);

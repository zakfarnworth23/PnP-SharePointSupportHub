import { EMAIL_DEFAULTS, EMAIL_LAYOUT } from './emailDefaults';
import type { IEmailLogo } from './logo';

export type EmailKey = keyof typeof EMAIL_DEFAULTS;

/** A row in the Support Hub Emails list. */
export interface IEmailRow {
  Title?: string;
  SendIt?: string;
  EmailSubject?: string;
  Heading?: string;
  Message?: string;
  ButtonText?: string;
  Footer?: string;
  LayoutHtml?: string;
}

export interface IEmailContent {
  /**
   * person: to whoever sent the request. Their answer goes into the conversation, so the subject keeps its tag.
   * team: to the team's address.
   * staff: between staff. It never has the tag, so an answer can't end up where the person who sent the request sees it.
   */
  audience: 'person' | 'team' | 'staff';
  /** For example [IT Support #42]. */
  tag: string;
  title: string;
  id?: number;
  /** For {first name}, {who} and so on. */
  words: Record<string, string>;
  quote?: { by: string; at: string; text: string };
  details?: Record<string, string>;
  link: string;
}

export interface IEmailBrand {
  organisation: string;
  colour: string;
  textColour: string;
  logo?: IEmailLogo;
}

/** The email replies flow cuts off everything from this line down, so it must stay exactly like this. */
export const REPLY_ABOVE: string = '--- Reply above this line ---';
export const LOGO_ID: string = 'support-hub-logo';
const LAYOUT_ROW: string = 'layout';
const FONT: string = '\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif';

export const escapeHtml = (text: string): string => text
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
const withBreaks = (text: string): string => escapeHtml(text.trim()).replace(/\r?\n/g, '<br>');
/** An article is written as its title, a colon and its address, and shows as its title. */
const withLinks = (html: string, colour: string): string => {
  const link = (url: string, text: string): string => `<a href="${url}" style="color:${colour};">${text}</a>`;
  return html.split('<br>').map(line => {
    const article: RegExpExecArray | null = /^(.+): (https:\/\/[^\s<>]+)$/.exec(line);
    return article && article[1].indexOf('https://') === -1 ? link(article[2], article[1])
      : line.replace(/https:\/\/(?:&amp;|[^\s<>&])*(?:&amp;|[^\s<>&.,;:!?)\]])/g, url => link(url, url));
  }).join('<br>');
};

/** Fills in words such as {first name}. Anything in brackets that isn't one of them is left alone. */
export function fill(text: string, words: Record<string, string>): string {
  return text.replace(/\{([^{}]+)\}/g, (all, name: string) => {
    const key: string = name.trim().toLowerCase();
    return Object.prototype.hasOwnProperty.call(words, key) ? words[key] : all;
  });
}

const paragraph = (html: string): string =>
  `<p style="margin:0 0 16px;font-family:${FONT};font-size:15px;line-height:22px;color:#323130;">${html}</p>`;

const quoteBox = ({ by, at, text }: { by: string; at: string; text: string }, colour: string): string =>
  '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 24px;"><tr>' +
  `<td bgcolor="#f3f2f1" style="padding:16px 20px;font-family:${FONT};font-size:15px;line-height:22px;color:#323130;background:#f3f2f1;">` +
  `<span style="font-weight:600;">${escapeHtml(by)}</span> <span style="font-size:13px;color:#605e5c;">${escapeHtml(at)}</span><br>${withLinks(withBreaks(text), colour)}</td></tr></table>`;

const detailsTable = (details: Record<string, string>): string => {
  const cell: string = `font-family:${FONT};font-size:14px;line-height:20px;border-bottom:1px solid #e1dfdd;`;
  const rows: string = Object.keys(details).filter(name => details[name]).map(name =>
    `<tr><td width="130" valign="top" style="padding:9px 12px 9px 0;color:#605e5c;${cell}">${escapeHtml(name)}</td>` +
    `<td valign="top" style="padding:9px 0;color:#323130;${cell}">${withBreaks(details[name])}</td></tr>`).join('');
  return rows && `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 24px;border-top:1px solid #e1dfdd;">${rows}</table>`;
};

const buttonLink = (text: string, link: string, brand: IEmailBrand): string => !text.trim() || !link ? '' :
  `<table role="presentation" cellpadding="0" cellspacing="0"><tr><td bgcolor="${brand.colour}" style="background:${brand.colour};border-radius:2px;">` +
  `<a href="${escapeHtml(link)}" style="display:inline-block;padding:9px 20px;font-family:${FONT};font-size:15px;line-height:20px;font-weight:600;color:${brand.textColour};text-decoration:none;">` +
  `${escapeHtml(text)}</a></td></tr></table>`;

const findRow = (rows: IEmailRow[], name: string): IEmailRow | undefined =>
  rows.filter(row => (row.Title || '').trim().toLowerCase() === name.toLowerCase())[0];

/** False if this email has been turned off in the list. */
export const isTurnedOn = (key: EmailKey, rows: IEmailRow[]): boolean => (findRow(rows, key)?.SendIt || '').trim().toLowerCase() !== 'no';

/** Makes an email from the list's wording, or the built-in wording for a row that has been deleted. */
export function buildEmail(key: EmailKey, rows: IEmailRow[], content: IEmailContent, brand: IEmailBrand): { subject: string; html: string } {
  const row: IEmailRow | undefined = findRow(rows, key);
  const standard = EMAIL_DEFAULTS[key];
  const { audience, title, tag } = content;
  const staffTag: string = tag.replace(/[[\]]/g, '').replace(/ #/, ' request ');
  const words: Record<string, string> = {
    ...content.words,
    title,
    number: content.id === undefined ? '' : String(content.id),
    organisation: brand.organisation,
    tag: audience === 'staff' ? staffTag : tag,
    subject: audience === 'staff' ? `${staffTag}, ${title}` : `${tag} ${title}`
  };

  let subject: string = fill(row?.EmailSubject?.trim() || standard.subject, words);
  if (audience === 'staff') {
    subject = subject.replace(/#/g, '');
  } else if (audience === 'person') {
    // The email replies flow finds the request from these two.
    subject = subject.indexOf(tag) === -1 ? `${tag} ${subject}` : subject;
    subject = subject.indexOf(title) === -1 ? `${subject} - ${title}` : subject;
  }

  const safe: Record<string, string> = {};
  Object.keys(words).forEach(name => { safe[name] = escapeHtml(words[name]); });
  const wording = (text: string): string => fill(escapeHtml(text), safe);
  // A message can be left empty on purpose, but a heading can't.
  const message: string = row ? row.Message || '' : standard.message;
  const { logo } = brand;
  const replyLine: string = audience === 'person' ? REPLY_ABOVE : '';
  const parts: Record<string, string> = {
    ...safe,
    colour: brand.colour,
    logo: logo
      ? `<img src="cid:${LOGO_ID}" alt="${safe.organisation}" width="${logo.width}" height="${logo.height}" style="display:block;border:0;">`
      : safe.organisation,
    'reply line': replyLine && `<div style="padding:0 0 12px;">${replyLine}</div>`,
    heading: wording(row?.Heading?.trim() || standard.heading),
    about: escapeHtml(content.id === undefined ? title : `#${content.id}, ${title}`),
    message: message.trim().split(/(?:\r?\n){2,}/).filter(text => text.trim()).map(text => paragraph(wording(text.trim()).replace(/\r?\n/g, '<br>'))).join(''),
    quote: content.quote ? quoteBox(content.quote, brand.colour) : '',
    details: content.details ? detailsTable(content.details) : '',
    button: buttonLink(fill(row?.ButtonText?.trim() || standard.button, words), content.link, brand),
    footer: wording(row ? row.Footer || '' : standard.footer)
  };

  // A layout without the message in it would send empty emails.
  const custom: string = findRow(rows, LAYOUT_ROW)?.LayoutHtml || '';
  const layout: string = /\{\s*quote\s*\}/i.test(custom) ? custom : EMAIL_LAYOUT;
  const body: string = fill(layout, parts);
  return {
    subject: subject.replace(/[\r\n]+/g, ' ').trim(),
    html: replyLine && body.indexOf(REPLY_ABOVE) === -1 ? `<div>${REPLY_ABOVE}</div>${body}` : body
  };
}

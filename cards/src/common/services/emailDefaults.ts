// Made by release/emails.mjs from panel/installer/Files/emails.json. Change it there.

export const EMAIL_DEFAULTS = {
  'New request': {
    subject: '{subject}',
    heading: 'New request',
    message: '',
    button: 'Open the request',
    footer: 'You’re getting this because you’re in the {team} team.'
  },
  'Team replied': {
    subject: '{subject}',
    heading: '{team} has replied',
    message: 'Hi {first name},',
    button: 'View your request',
    footer: 'You’re getting this because you sent this request, or are copied in on it. To answer, reply to this email or open the Support tab on any SharePoint page.'
  },
  'Resolved': {
    subject: '{subject}',
    heading: 'Your request is resolved',
    message: 'Hi {first name},',
    button: 'View your request',
    footer: 'You’re getting this because you sent this request, or are copied in on it. If it isn’t fixed, reply to this email and we’ll look again.'
  },
  'Status changed': {
    subject: '{subject}',
    heading: 'Your request has a new status',
    message: 'Hi {first name},',
    button: 'View your request',
    footer: 'You’re getting this because you sent this request, or are copied in on it. To answer, reply to this email or open the Support tab on any SharePoint page.'
  },
  'Person replied': {
    subject: '{tag} Update: {title}',
    heading: '{who} has added an update',
    message: '',
    button: 'Open the request',
    footer: 'You’re getting this because you’re in the {team} team.'
  },
  'Person closed it': {
    subject: '{tag} Closed: {title}',
    heading: '{who} has closed this request',
    message: '',
    button: 'Open the request',
    footer: 'You’re getting this because you’re in the {team} team.'
  },
  'You were mentioned': {
    subject: 'You were mentioned: {subject}',
    heading: '{who} mentioned you',
    message: 'Hi {first name},',
    button: 'Open the request',
    footer: 'You’re getting this because someone in your team mentioned you.'
  },
  'Assigned to you': {
    subject: 'Assigned to you: {subject}',
    heading: 'This request is now yours',
    message: 'Hi {first name},\n\n{who} assigned this request to you.',
    button: 'Open the request',
    footer: 'You’re getting this because the request was assigned to you.'
  },
  'Logged for you': {
    subject: '{subject}',
    heading: 'We’ve logged a request for you',
    message: 'Hi {first name},\n\n{who} logged this for you. We’ll email you when there is news.',
    button: 'View your request',
    footer: 'You’re getting this because someone raised a request for you. To answer, reply to this email.'
  }
};

export const EMAIL_LAYOUT: string = [
  '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#f3f2f1" style="background:#f3f2f1;"><tr><td align="center" style="padding:24px 12px 32px;">',
  '<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;">',
  '<tr><td style="font-family:\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif;font-size:12px;line-height:16px;color:#605e5c;">{reply line}</td></tr>',
  '<tr><td bgcolor="#ffffff" style="background:#ffffff;border:1px solid #e1dfdd;">',
  '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">',
  '<tr><td style="padding:24px 32px 20px;border-bottom:1px solid #e1dfdd;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>',
  '<td style="font-family:\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif;font-size:18px;line-height:24px;font-weight:600;color:#201f1e;">{logo}</td>',
  '<td align="right" style="font-family:\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif;font-size:14px;line-height:20px;color:#605e5c;">{team}</td>',
  '</tr></table></td></tr>',
  '<tr><td style="padding:28px 32px 32px;">',
  '<h1 style="margin:0 0 4px;font-family:\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif;font-size:24px;line-height:32px;font-weight:600;color:#201f1e;">{heading}</h1>',
  '<p style="margin:0 0 20px;font-family:\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif;font-size:14px;line-height:20px;color:#605e5c;">{about}</p>',
  '{message}',
  '{quote}',
  '{details}',
  '{button}',
  '</td></tr></table></td></tr>',
  '<tr><td style="padding:16px 4px 0;font-family:\'Segoe UI\',\'Segoe UI Web (West European)\',-apple-system,Roboto,Helvetica,Arial,sans-serif;font-size:12px;line-height:18px;color:#605e5c;">{footer}<br>{organisation}</td></tr>',
  '</table></td></tr></table>'
].join('\n');

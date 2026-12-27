import * as React from 'react';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import type { Appearance } from '../theme';
import type { IHubSettings, ISupportHubService, TeamKey } from '../services/ISupportHubService';

export interface ICustomisePageProps {
  service: ISupportHubService;
  /** Includes any changes being previewed. */
  settings: IHubSettings;
  accentInUse: string;
  onPreview: (settings: IHubSettings | undefined) => void;
  onReload: () => Promise<void>;
  onBack: () => void;
}

const MODES: { key: Appearance; text: string }[] = [
  { key: 'Auto', text: 'Match each person’s device' },
  { key: 'Light', text: 'Light' },
  { key: 'Dark', text: 'Dark' }
];
const isEmail = (value: string): boolean => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(value.trim());

/** Lets site owners change how the Support Hub looks, with every change shown straight away. */
export const CustomisePage: React.FC<ICustomisePageProps> = ({ service, settings, accentInUse, onPreview, onReload, onBack }) => {
  const [original] = React.useState(settings);
  const [logo, setLogo] = React.useState<File>();
  const [status, setStatus] = React.useState<'editing' | 'saving' | 'saved'>('editing');
  const [error, setError] = React.useState('');
  const fileInput = React.useRef<HTMLInputElement>(null);
  const saving: boolean = status === 'saving';

  // Leaving the page, by any route, drops changes that weren't saved.
  React.useEffect(() => () => onPreview(undefined), []);

  const change = (changes: Partial<IHubSettings>): void => {
    setStatus('editing');
    onPreview({ ...settings, ...changes });
  };
  const changeTeam = (team: TeamKey, changes: Partial<IHubSettings['teams']['it']>): void =>
    change({ teams: { ...settings.teams, [team]: { ...settings.teams[team], ...changes } } });
  const changeEmail = (team: TeamKey, value: string): void => change({ teamEmails: { ...settings.teamEmails, [team]: value } });

  const chooseLogo = (file: File | undefined): void => {
    if (!file) {
      return;
    }
    if (!/^image\/(png|jpeg|gif|webp|svg\+xml)$/.test(file.type) || file.size > 5000000) {
      setError('Choose a PNG, JPG, SVG, GIF or WebP picture smaller than 5 MB.');
      return;
    }
    setError('');
    setLogo(file);
    change({ logoUrl: URL.createObjectURL(file) });
  };

  const save = async (): Promise<void> => {
    if (!isEmail(settings.teamEmails.it) || !isEmail(settings.teamEmails.siteTeam)) {
      setError('Enter a full email address for each team.');
      return;
    }
    if (settings.siteTeamUrl && !/^https:\/\/\S+$/.test(settings.siteTeamUrl)) {
      setError('The website address must start with https://');
      return;
    }
    setStatus('saving');
    setError('');
    try {
      const logoUrl: string = logo ? await service.uploadLogo(logo) : settings.logoUrl;
      await service.saveSettings({ ...settings, logoUrl });
      setLogo(undefined);
      await onReload();
      onPreview(undefined);
      setStatus('saved');
    } catch {
      setStatus('editing');
      setError('Your changes couldn’t be saved. You need to be an owner of the Support Hub site.');
    }
  };

  const team = (key: TeamKey, title: string): React.ReactElement => (
    <section className={styles.section}>
      <h3 className={styles.subtitle}>{title}</h3>
      <TextField label="Button name" maxLength={40} value={settings.teams[key].name} disabled={saving}
        onChange={(_, value) => changeTeam(key, { name: value || '' })} />
      <TextField label="Text under the name" maxLength={80} value={settings.teams[key].description} disabled={saving}
        onChange={(_, value) => changeTeam(key, { description: value || '' })} />
      <TextField label="Send requests to" type="email" value={settings.teamEmails[key]} disabled={saving}
        onChange={(_, value) => changeEmail(key, value || '')} />
      {key === 'siteTeam' && (
        <TextField label="Website (optional)" placeholder="https://" value={settings.siteTeamUrl} disabled={saving}
          onChange={(_, value) => change({ siteTeamUrl: value || '' })} />
      )}
      <a className={styles.websiteLink} href={service.getListUrl(key)} target="_blank" rel="noopener noreferrer">
        Open the list to edit categories <Icon name="external" size={16} />
      </a>
    </section>
  );

  return (
    <div className={styles.form}>
      <button type="button" className={styles.back} onClick={onBack}><Icon name="back" size={16} /> Back</button>
      <h2 className={styles.title}>Customise</h2>
      <p className={styles.intro}>Changes show here straight away. Nobody else sees them until you save.</p>

      <section className={styles.section}>
        <h3 className={styles.subtitle}>Look</h3>
        <div>
          <div className={styles.fieldLabel}>Logo</div>
          <input ref={fileInput} type="file" accept="image/png,image/jpeg,image/svg+xml,image/gif,image/webp" hidden aria-label="Logo"
            onChange={event => { chooseLogo(event.target.files?.[0]); event.target.value = ''; }} />
          <div className={styles.buttonRow}>
            <DefaultButton text={settings.logoUrl ? 'Change logo' : 'Choose a logo'} disabled={saving} onClick={() => fileInput.current?.click()} />
            {settings.logoUrl && (
              <button type="button" className={styles.linkButton} disabled={saving}
                onClick={() => { setLogo(undefined); change({ logoUrl: '' }); }}>Remove</button>
            )}
          </div>
        </div>
        <TextField label="Name" description="Shown when there is no logo" maxLength={40} value={settings.organisationName} disabled={saving}
          onChange={(_, value) => change({ organisationName: value || '' })} />
        <div>
          <label className={styles.fieldLabel} htmlFor="support-hub-colour">Main colour</label>
          <div className={styles.buttonRow}>
            <input id="support-hub-colour" type="color" className={styles.colour} disabled={saving}
              value={settings.accentColour || accentInUse} onChange={event => change({ accentColour: event.target.value })} />
            {settings.accentColour
              ? <button type="button" className={styles.linkButton} disabled={saving} onClick={() => change({ accentColour: '' })}>Use SharePoint’s colour</button>
              : <span className={styles.buttonHint}>Using SharePoint’s colour</span>}
          </div>
        </div>
        <Dropdown label="Light or dark" options={MODES} selectedKey={settings.appearance} disabled={saving}
          onRenderCaretDown={() => <Icon name="down" size={16} />}
          onChange={(_, option) => option && change({ appearance: option.key as Appearance })} />
      </section>

      <section className={styles.section}>
        <h3 className={styles.subtitle}>Wording</h3>
        <TextField label="Tab on the edge of the page" maxLength={20} value={settings.tabText} disabled={saving}
          onChange={(_, value) => change({ tabText: value || '' })} />
        <TextField label="Welcome message" maxLength={60} value={settings.welcomeTitle} disabled={saving}
          onChange={(_, value) => change({ welcomeTitle: value || '' })} />
        <TextField label="Requests button" maxLength={40} value={settings.requestsLabel} disabled={saving}
          onChange={(_, value) => change({ requestsLabel: value || '' })} />
      </section>

      {team('it', original.teams.it.name)}
      {team('siteTeam', original.teams.siteTeam.name)}

      <section className={styles.section}>
        <h3 className={styles.subtitle}>Sites and emails</h3>
        <p className={styles.fieldHint}>These are kept in lists. Changes to them show within about 5 minutes. To set up a site you have added, run the installer again.</p>
        <a className={styles.websiteLink} href={service.getHubListUrl('sites')} target="_blank" rel="noopener noreferrer">Edit sites and their addresses <Icon name="external" size={16} /></a>
        <a className={styles.websiteLink} href={service.getHubListUrl('emails')} target="_blank" rel="noopener noreferrer">Edit the emails <Icon name="external" size={16} /></a>
      </section>

      <div className={styles.saveBar}>
        {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
        {status === 'saved' && <MessageBar messageBarType={MessageBarType.success}>Saved. Everyone gets the new look within about 5 minutes.</MessageBar>}
        <div className={styles.buttonRow}>
          <PrimaryButton text={saving ? 'Saving…' : 'Save'} disabled={saving} onClick={() => { save().catch(() => undefined); }} />
          <DefaultButton text="Undo changes" disabled={saving} onClick={() => { setLogo(undefined); setError(''); setStatus('editing'); onPreview(undefined); }} />
        </div>
      </div>
    </div>
  );
};

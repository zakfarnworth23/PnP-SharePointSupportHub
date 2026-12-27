import * as React from 'react';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './SupportHub.module.scss';
import { Icon, type IconName } from './Icons';
import { CustomisePage } from './CustomisePage';
import { HelpSearch } from './HelpSearch';
import { RequestForm } from './RequestForm';
import { MyIncidents } from './MyIncidents';
import { useHub, type IHubState } from './useHub';
import { CHANNEL } from '../channel';
import type { IHubSettings, ISupportHubService, TeamKey } from '../services/ISupportHubService';

export interface ISupportHubProps {
  service: ISupportHubService;
  userName: string;
  userEmail: string;
  version: string;
}

interface IHubContentProps extends ISupportHubProps {
  hub: IHubState;
  /** A request to open at, from a link in an email. */
  openRequest?: string;
  /** A team's form to open at, from the Knowledge Base. */
  openTeam?: TeamKey;
  /** Set when shown in the side panel; adds a close button to the header. */
  onClose?: () => void;
}

interface IHubButtonProps {
  icon: IconName;
  label: string;
  hint: string;
  count?: number;
  disabled?: boolean;
  onClick: () => void;
}

const HubButton: React.FC<IHubButtonProps> = ({ icon, label, hint, count = 0, disabled, onClick }) => (
  <button type="button" className={styles.hubButton} disabled={disabled} onClick={onClick}>
    <span className={styles.buttonIcon}><Icon name={icon} size={24} /></span>
    <span className={styles.buttonText}>
      <span className={styles.buttonLabel}>{label}</span>
      <span className={styles.buttonHint}>{hint}</span>
    </span>
    {count > 0 && <span className={styles.count} aria-label={`${count} new`}>{count}</span>}
    {!disabled && <Icon name="chevron" size={18} />}
  </button>
);

export const HubContent: React.FC<IHubContentProps> = ({ service, userName, userEmail, version, hub, openRequest, openTeam, onClose }) => {
  const { settings, settingsFailed, theme, unread } = hub;
  const [page, setPage] = React.useState<'home' | 'myIncidents' | 'customise' | TeamKey>(openRequest ? 'myIncidents' : openTeam || 'home');
  const [canCustomise, setCanCustomise] = React.useState(false);

  React.useEffect(() => {
    let current: boolean = true;
    service.canCustomise().then(can => { if (current) { setCanCustomise(can); } }, () => undefined);
    return () => { current = false; };
  }, [service]);

  const renderTeamButton = (all: IHubSettings, team: TeamKey, icon: IconName): React.ReactElement => {
    const ready: boolean = all.sites.some(site => !!site.teamEmails[team]);
    return (
      <HubButton icon={icon} label={all.teams[team].name} disabled={!ready} onClick={() => setPage(team)}
        hint={ready ? all.teams[team].description : 'The email address hasn’t been set yet'} />
    );
  };

  const knowledge = service.getKnowledge();
  const renderHome = (all: IHubSettings): React.ReactElement => (
    <>
      <h2 className={styles.title}>{all.welcomeTitle}</h2>
      <p className={styles.intro}>Signed in as {userName}</p>
      {knowledge && <HelpSearch service={service} knowledge={knowledge} />}
      {renderTeamButton(all, 'it', 'headset')}
      {renderTeamButton(all, 'siteTeam', 'team')}
      {all.trackRequests && (
        <HubButton icon="list" label={all.requestsLabel} count={unread.length} onClick={() => setPage('myIncidents')}
          hint={unread.length ? 'You have a reply or a status change' : 'Check progress and add updates'} />
      )}
    </>
  );

  return (
    <div className={styles.hub} style={theme.vars}>
      <header className={styles.header}>
        {settings?.logoUrl
          ? <img className={`${styles.logo} ${theme.dark ? styles.logoOnDark : ''}`} src={settings.logoUrl} alt={settings.organisationName} />
          : <span className={styles.logoFallback}>{settings?.organisationName}</span>}
        <span className={styles.headerButtons}>
          {canCustomise && page !== 'customise' && (
            <button type="button" className={styles.iconButton} title="Customise" aria-label="Customise" onClick={() => setPage('customise')}>
              <Icon name="brush" />
            </button>
          )}
          {page !== 'customise' && (
            <button type="button" className={styles.iconButton} onClick={hub.toggleDark}
              title={theme.dark ? 'Use light mode' : 'Use dark mode'} aria-label={theme.dark ? 'Use light mode' : 'Use dark mode'}>
              <Icon name={theme.dark ? 'sun' : 'moon'} />
            </button>
          )}
          {onClose && (
            <button type="button" className={styles.iconButton} title="Close" aria-label="Close Support Hub" onClick={onClose}>
              <Icon name="close" />
            </button>
          )}
        </span>
      </header>

      <main className={styles.body}>
        {settingsFailed && (
          <MessageBar messageBarType={MessageBarType.warning}>
            Support Hub settings couldn’t be loaded, so some buttons may not work.
          </MessageBar>
        )}
        {!settings && <Spinner label="Loading…" />}
        {settings && page === 'home' && renderHome(settings)}
        {settings && (page === 'it' || page === 'siteTeam') && (
          <RequestForm service={service} userName={userName} userEmail={userEmail} team={settings.teams[page]}
            manySites={settings.sites.length > 1} websiteUrl={page === 'siteTeam' ? settings.siteTeamUrl : undefined}
            requestsLabel={settings.requestsLabel} trackRequests={settings.trackRequests} onBack={() => setPage('home')} />
        )}
        {settings && page === 'myIncidents' && (
          <MyIncidents service={service} settings={settings} userEmail={userEmail} unread={unread} onSeen={hub.onSeen} openRequest={openRequest}
            onBack={() => setPage('home')} />
        )}
        {settings && page === 'customise' && (
          <CustomisePage service={service} settings={settings} accentInUse={String((theme.vars as Record<string, string>)['--hub-accent'])}
            onPreview={hub.preview} onReload={hub.reload} onBack={() => setPage('home')} />
        )}
      </main>

      <footer className={styles.footer}>
        <div>{CHANNEL} version {version}</div>
        <div>Developed by <a href="https://www.farnworth.org.uk" target="_blank" rel="noopener noreferrer">Zak Farnworth</a></div>
      </footer>
    </div>
  );
};

/** The Support Hub placed directly on a page, without the side panel. */
export const SupportHub: React.FC<ISupportHubProps> = props => {
  const hub = useHub(props.service, props.userEmail, true);
  return (
    <ThemeProvider theme={hub.theme.fluent} applyTo="none">
      <HubContent {...props} hub={hub} />
    </ThemeProvider>
  );
};

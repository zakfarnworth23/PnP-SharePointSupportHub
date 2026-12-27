import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import { HubContent, type ISupportHubProps } from './SupportHub';
import { useHub } from './useHub';
import { OPEN_PANEL_EVENT, type IOpenPanel } from '../services/IKnowledgeService';
import { OPEN_REQUEST, type TeamKey } from '../services/ISupportHubService';

export interface ISidePanelProps extends ISupportHubProps {
  defaultOpen?: boolean;
}

/** A tab on the right-hand edge of the screen that slides the Support Hub out. */
export const SidePanel: React.FC<ISidePanelProps> = ({ defaultOpen = false, ...props }) => {
  // From the button in an email. Closing the panel forgets it.
  const [openRequest, setOpenRequest] = React.useState(() => new URLSearchParams(window.location.search).get(OPEN_REQUEST) || undefined);
  const [open, setOpen] = React.useState(defaultOpen || !!openRequest);
  const [openTeam, setOpenTeam] = React.useState<{ team: TeamKey; times: number }>();
  const close = (): void => { setOpen(false); setOpenRequest(undefined); setOpenTeam(undefined); };
  // From the contact button in the Knowledge Base.
  React.useEffect(() => {
    const onOpen = (event: Event): void => {
      const detail: IOpenPanel = (event as CustomEvent<IOpenPanel>).detail;
      if (detail?.team === 'it' || detail?.team === 'siteTeam') {
        detail.handled = true;
        setOpenRequest(undefined);
        setOpenTeam(previous => ({ team: detail.team, times: (previous?.times || 0) + 1 }));
        setOpen(true);
      }
    };
    window.addEventListener(OPEN_PANEL_EVENT, onOpen);
    return () => window.removeEventListener(OPEN_PANEL_EVENT, onOpen);
  }, []);
  const hub = useHub(props.service, props.userEmail, open);
  const count: number = hub.unread.length;

  return (
    <ThemeProvider theme={hub.theme.fluent} applyTo="none">
      {/* Wait for the settings, so the tab doesn't change colour as the page loads. */}
      {!open && hub.settings && (
        <button type="button" className={styles.edgeTab} style={hub.theme.vars} aria-haspopup="dialog" onClick={() => setOpen(true)}>
          <Icon name="headset" size={20} />
          <span>{hub.settings.tabText}</span>
          {count > 0 && <span className={styles.tabCount} aria-label={`${count} new`}>{count}</span>}
        </button>
      )}
      <Panel
        isOpen={open}
        onDismiss={close}
        type={PanelType.custom}
        customWidth="380px"
        isBlocking={false}
        hasCloseButton={false}
        onRenderNavigation={() => null}
        popupProps={{ ariaLabel: 'Support Hub' }}
        styles={{
          main: { maxWidth: '100vw', border: 0 },
          contentInner: { height: '100%' },
          scrollableContent: { height: '100%' },
          content: { height: '100%', padding: 0 }
        }}
      >
        <HubContent key={openTeam?.times || 0} {...props} hub={hub} openRequest={openRequest} openTeam={openTeam?.team} onClose={close} />
      </Panel>
    </ThemeProvider>
  );
};

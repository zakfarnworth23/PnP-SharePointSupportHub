import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import { HubContent, type ISupportHubProps } from './SupportHub';
import { useHub } from './useHub';
import { OPEN_PANEL_EVENT, type IOpenPanel } from '../services/IKnowledgeService';
import { OPEN_REQUEST, OPEN_TEAM, type TeamKey } from '../services/ISupportHubService';

export interface ISidePanelProps extends ISupportHubProps {
  defaultOpen?: boolean;
}

interface ITarget {
  team?: TeamKey;
  request?: string;
  /** Goes up each time, so that asking for the same thing again starts afresh. */
  times: number;
}

const toTeam = (value: unknown): TeamKey | undefined => value === 'it' || value === 'siteTeam' ? value : undefined;

function readAddress(): ITarget {
  const query: URLSearchParams = new URLSearchParams(window.location.search);
  return { request: query.get(OPEN_REQUEST) || undefined, team: toTeam(query.get(OPEN_TEAM)), times: 0 };
}

/** A tab on the right-hand edge of the screen that slides the Support Hub out. */
export const SidePanel: React.FC<ISidePanelProps> = ({ defaultOpen = false, ...props }) => {
  // From the button in an email, the Knowledge Base or a card on the intranet. Closing the panel forgets it.
  const [target, setTarget] = React.useState<ITarget>(readAddress);
  const [open, setOpen] = React.useState(defaultOpen || !!target.request || !!target.team);
  const close = (): void => { setOpen(false); setTarget(previous => ({ times: previous.times })); };
  React.useEffect(() => {
    const onOpen = (event: Event): void => {
      const detail: IOpenPanel = (event as CustomEvent<IOpenPanel>).detail || {};
      const team: TeamKey | undefined = toTeam(detail.team);
      const request: string | undefined = typeof detail.request === 'string' && detail.request ? detail.request : undefined;
      if (team || request || detail.home) {
        detail.handled = true;
        setTarget(previous => ({ team, request, times: previous.times + 1 }));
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
        <HubContent key={target.times} {...props} hub={hub} openRequest={target.request} openTeam={target.team} onClose={close} />
      </Panel>
    </ThemeProvider>
  );
};

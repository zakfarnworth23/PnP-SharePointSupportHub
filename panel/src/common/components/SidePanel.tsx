import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import { HubContent, type ISupportHubProps } from './SupportHub';
import { useHub } from './useHub';

export interface ISidePanelProps extends ISupportHubProps {
  defaultOpen?: boolean;
}

/** A tab on the right-hand edge of the screen that slides the Support Hub out. */
export const SidePanel: React.FC<ISidePanelProps> = ({ defaultOpen = false, ...props }) => {
  const [open, setOpen] = React.useState(defaultOpen);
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
        onDismiss={() => setOpen(false)}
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
        <HubContent {...props} hub={hub} onClose={() => setOpen(false)} />
      </Panel>
    </ThemeProvider>
  );
};

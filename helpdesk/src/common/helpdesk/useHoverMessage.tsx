import * as React from 'react';
import { Callout, DirectionalHint } from '@fluentui/react/lib/Callout';
import styles from './Helpdesk.module.scss';
import type { IHubTheme } from '../theme';
import { readStored, store } from '../services/unread';

const SETTING_KEY: string = 'support-hub-helpdesk-hover';
const DELAY_MS: number = 500;
const CALLOUT_ID: string = 'support-hub-hover-message';

interface IHoverHandlers {
  onPointerEnter: (event: React.PointerEvent<HTMLElement>) => void;
  onPointerLeave: () => void;
  onFocus: (event: React.FocusEvent<HTMLElement>) => void;
  onBlur: () => void;
}

export interface IHoverMessage {
  /** This person's own choice, remembered in their browser. */
  enabled: boolean;
  setEnabled: (enabled: boolean) => void;
  /** For the row of a request. The bubble points at the element marked data-hover-target inside it. */
  handlers: (id: string, message: string) => Partial<IHoverHandlers>;
  /** The ID of the bubble if it is showing for this request, so that screen readers can read it out. */
  describedBy: (id: string) => string | undefined;
  hide: () => void;
  bubble: React.ReactElement | undefined;
}

/** A speech bubble with the message someone sent, when the mouse rests on a request or the keyboard reaches it. */
export function useHoverMessage(theme: IHubTheme): IHoverMessage {
  const [enabled, setEnabled] = React.useState(() => readStored<string>(() => localStorage, SETTING_KEY) !== 'off');
  const [shown, setShown] = React.useState<{ id: string; message: string; target: HTMLElement }>();
  const timer = React.useRef<number>();

  const hide = React.useCallback((): void => {
    window.clearTimeout(timer.current);
    setShown(undefined);
  }, []);
  React.useEffect(() => hide, [hide]);

  React.useEffect(() => {
    if (!shown) {
      return undefined;
    }
    const onKeyDown = (event: KeyboardEvent): void => { if (event.key === 'Escape') { hide(); } };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [shown, hide]);

  const show = (id: string, message: string, row: HTMLElement, delay: number): void => {
    const target: HTMLElement | null = row.querySelector('[data-hover-target]');
    if (target && message.trim()) {
      window.clearTimeout(timer.current);
      timer.current = window.setTimeout(() => setShown({ id, message: message.trim(), target }), delay);
    }
  };

  return {
    enabled,
    setEnabled: value => {
      store(() => localStorage, SETTING_KEY, value ? 'on' : 'off');
      setEnabled(value);
      hide();
    },
    handlers: (id, message) => enabled ? {
      // Tapping a touchscreen also counts as entering, but there a tap should just open the request.
      onPointerEnter: event => { if (event.pointerType === 'mouse') { show(id, message, event.currentTarget, DELAY_MS); } },
      onPointerLeave: hide,
      onFocus: event => { if (event.target.matches(':focus-visible')) { show(id, message, event.currentTarget, 0); } },
      onBlur: hide
    } : {},
    describedBy: id => shown?.id === id ? CALLOUT_ID : undefined,
    hide,
    bubble: shown && (
      <Callout id={CALLOUT_ID} role="tooltip" target={shown.target} directionalHint={DirectionalHint.bottomLeftEdge} gapSpace={20} beakWidth={14}
        setInitialFocus={false} preventDismissOnLostFocus onDismiss={hide} className={styles.hoverCallout}
        styles={{
          root: { border: `1px solid ${theme.fluent.palette.neutralSecondary}`, borderRadius: 6, boxShadow: '0 6px 20px rgba(10, 16, 30, 0.25)' },
          beak: { border: `1px solid ${theme.fluent.palette.neutralSecondary}` },
          beakCurtain: { borderRadius: 5 },
          calloutMain: { borderRadius: 5 }
        }}>
        <div className={styles.hoverMessage} style={theme.vars}>{shown.message}</div>
      </Callout>
    )
  };
}

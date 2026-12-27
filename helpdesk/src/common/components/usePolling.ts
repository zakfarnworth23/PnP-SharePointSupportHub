import * as React from 'react';

/**
 * Runs something regularly while the page is being looked at, and when the person comes back to it if it hasn't run for
 * minGapMs. It never runs twice at once, so a slow connection can't pile up requests.
 */
export function usePolling(action: () => Promise<void>, everyMs: number, enabled: boolean = true, minGapMs: number = 10000): void {
  const latest = React.useRef(action);
  latest.current = action;

  React.useEffect(() => {
    if (!enabled) {
      return undefined;
    }
    let running: boolean = false;
    let last: number = Date.now();
    const run = (): void => {
      if (document.hidden || running) {
        return;
      }
      running = true;
      last = Date.now();
      latest.current().catch(() => undefined).then(() => { running = false; }, () => undefined);
    };
    const onReturn = (): void => { if (Date.now() - last >= minGapMs) { run(); } };
    const timer: number = window.setInterval(run, everyMs);
    document.addEventListener('visibilitychange', onReturn);
    return () => {
      window.clearInterval(timer);
      document.removeEventListener('visibilitychange', onReturn);
    };
  }, [everyMs, enabled, minGapMs]);
}

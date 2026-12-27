import * as React from 'react';
import { DEFAULT_SETTINGS, type IHubSettings, type ISupportHubService, type ITrackedRequest } from '../services/ISupportHubService';
import { cacheUnread, findUnread, getCachedUnread, markSeen, readStored, requestKey, store } from '../services/unread';
import { usePolling } from './usePolling';
import { createHubTheme, isDark, type Appearance, type IHubTheme } from '../theme';

const APPEARANCE_KEY: string = 'support-hub-appearance';
const CLOSED_REFRESH_MS: number = 5 * 60 * 1000;
const OPEN_REFRESH_MS: number = 60 * 1000;

export interface IHubState {
  settings: IHubSettings | undefined;
  settingsFailed: boolean;
  theme: IHubTheme;
  toggleDark: () => void;
  /** Keys of requests with something new from a team. */
  unread: string[];
  onSeen: (request: ITrackedRequest, at: string) => void;
  /** Shows settings that haven't been saved yet, for the Customise page. */
  preview: (settings: IHubSettings | undefined) => void;
  reload: () => Promise<void>;
}

/** Settings, colours and unread requests, shared by the tab on the edge of the page and the panel. */
export function useHub(service: ISupportHubService, email: string, open: boolean, checkUnread: boolean = true): IHubState {
  const [settings, setSettings] = React.useState<IHubSettings>();
  const [draft, setDraft] = React.useState<IHubSettings>();
  const [settingsFailed, setSettingsFailed] = React.useState(false);
  const [unread, setUnread] = React.useState<string[]>([]);
  const [choice, setChoice] = React.useState<Appearance | undefined>(() => readStored<Appearance>(() => localStorage, APPEARANCE_KEY));
  const alive = React.useRef(true);
  React.useEffect(() => { alive.current = true; return () => { alive.current = false; }; }, []);

  const loadSettings = React.useCallback(async (useCache: boolean): Promise<void> => {
    try {
      const loaded: IHubSettings = await service.getSettings(useCache);
      if (alive.current) { setSettings(loaded); setSettingsFailed(false); }
    } catch {
      if (alive.current) { setSettings(previous => previous || DEFAULT_SETTINGS); setSettingsFailed(true); }
    }
  }, [service]);

  // A closed panel only needs the tab's colour and text, so it can use a recent copy.
  React.useEffect(() => { loadSettings(!open).catch(() => undefined); }, [loadSettings, open]);

  const track: boolean = checkUnread && !!settings?.trackRequests && !settingsFailed;
  const checkUnreadNow = React.useCallback(async (): Promise<void> => {
    const keys: string[] = await findUnread(service, email);
    cacheUnread(email, keys);
    if (alive.current) { setUnread(keys); }
  }, [service, email]);
  React.useEffect(() => {
    if (!track) {
      return;
    }
    const cached: string[] | undefined = open ? undefined : getCachedUnread(email);
    if (cached) {
      setUnread(cached);
    } else {
      checkUnreadNow().catch(() => undefined);
    }
  }, [email, track, open, checkUnreadNow]);
  // The closed tab is on every page for everyone, so it checks less often.
  const every: number = open ? OPEN_REFRESH_MS : CLOSED_REFRESH_MS;
  usePolling(checkUnreadNow, every, track, open ? undefined : CLOSED_REFRESH_MS);

  const onSeen = React.useCallback((request: ITrackedRequest, at: string): void => {
    markSeen(email, request, at);
    setUnread(previous => {
      const next: string[] = previous.filter(key => key !== requestKey(request));
      cacheUnread(email, next);
      return next;
    });
  }, [email]);

  const shown: IHubSettings | undefined = draft || settings;
  // While customising, show what everyone else will get rather than this user's own choice.
  const appearance: Appearance = (draft ? undefined : choice) || shown?.appearance || 'Auto';
  const dark: boolean = isDark(appearance);
  const accent: string = shown?.accentColour || '';
  const theme: IHubTheme = React.useMemo(() => createHubTheme(accent, dark), [accent, dark, open]);

  return {
    settings: shown,
    settingsFailed,
    theme,
    toggleDark: () => {
      const next: Appearance = dark ? 'Light' : 'Dark';
      store(() => localStorage, APPEARANCE_KEY, next);
      setChoice(next);
    },
    unread,
    onSeen,
    preview: setDraft,
    reload: () => loadSettings(false)
  };
}

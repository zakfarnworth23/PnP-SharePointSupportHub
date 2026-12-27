import type { IRequestRef, ISupportHubService, ITrackedRequest, TeamKey } from './ISupportHubService';

const CACHE_MS: number = 5 * 60 * 1000;

export const requestKey = (request: IRequestRef): string => `${request.team}-${request.site && `${request.site}-`}${request.id}`;

export const isAfter = (a: string, b: string): boolean => new Date(a).getTime() > new Date(b).getTime();

/** Browser storage can be full or blocked; the panel works without it. */
export function readStored<T>(storage: () => Storage, key: string): T | undefined {
  try {
    return JSON.parse(storage().getItem(key) || 'null') || undefined;
  } catch {
    return undefined;
  }
}

export function store(storage: () => Storage, key: string, value: unknown): void {
  try {
    storage().setItem(key, JSON.stringify(value));
  } catch {
    // Not essential.
  }
}

const seenKey = (email: string): string => `support-hub-seen:${email}`;
const cacheKey = (email: string): string => `support-hub-unread:${email}`;

/** When the user last looked at a request on this device, or when it was sent if they haven't yet. */
export function lastSeen(email: string, request: ITrackedRequest): string {
  const all: Record<string, string> = readStored<Record<string, string>>(() => localStorage, seenKey(email)) || {};
  const seen: string | undefined = all[requestKey(request)];
  if (seen && new Date(seen).getTime() > Date.now() + 60000) {
    // Saved by an earlier version, which had these times hours ahead and so would hide new replies until then.
    const now: string = new Date().toISOString();
    store(() => localStorage, seenKey(email), { ...all, [requestKey(request)]: now });
    return now;
  }
  return seen || request.created;
}

export function markSeen(email: string, request: ITrackedRequest, at: string): void {
  const seen: Record<string, string> = readStored<Record<string, string>>(() => localStorage, seenKey(email)) || {};
  if (isAfter(at, lastSeen(email, request))) {
    store(() => localStorage, seenKey(email), { ...seen, [requestKey(request)]: at });
  }
}

/** Keys of the requests that a team has replied to, or changed the status of, since the user last looked. */
export async function findUnread(service: ISupportHubService, email: string): Promise<string[]> {
  const teams: TeamKey[] = ['it', 'siteTeam'];
  const lists: ITrackedRequest[][] = await Promise.all(teams.map(team => service.getMyRequests(team).catch(() => [])));
  const unread: string[] = [];
  for (const request of lists[0].concat(lists[1])) {
    if (request.newForUser) {
      unread.push(requestKey(request));
      continue;
    }
    const seen: string = lastSeen(email, request);
    if (request.lastChangedByMe || !isAfter(request.modified, seen)) {
      continue;
    }
    try {
      const latest: string | undefined = await service.getLatestTeamActivity(request);
      if (latest && isAfter(latest, seen)) {
        unread.push(requestKey(request));
      } else {
        // Something else changed, such as the flow's own note of what it has sent. Don't check it again.
        markSeen(email, request, request.modified);
      }
    } catch {
      // Try again next time.
    }
  }
  return unread;
}

export function getCachedUnread(email: string): string[] | undefined {
  const cached = readStored<{ at: number; keys: string[] }>(() => sessionStorage, cacheKey(email));
  return cached && Date.now() - cached.at < CACHE_MS ? cached.keys : undefined;
}

export function cacheUnread(email: string, keys: string[]): void {
  store(() => sessionStorage, cacheKey(email), { at: Date.now(), keys });
}

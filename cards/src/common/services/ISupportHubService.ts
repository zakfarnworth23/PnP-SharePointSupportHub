import type { IAttachment } from './attachments';
import type { Appearance } from '../theme';
import type { IKnowledgeService } from './IKnowledgeService';

export type TeamKey = 'it' | 'siteTeam';

/** A place, such as a school or an office, with its own lists for each team. */
export interface ISite {
  /** Empty for the first site, whose lists are the original ones. The others have it at the end of their lists' addresses. */
  key: string;
  name: string;
  /** What it was called when its lists and groups were made, which their names still use. */
  setUpAs: string;
  teamEmails: Record<TeamKey, string>;
  /** Whether the team's emails come from the team's address, instead of from whoever sent them. */
  sendFromTeam: boolean;
}

export interface IHubSettings {
  /** There is always at least one. With only one, sites aren't mentioned anywhere. */
  sites: ISite[];
  logoUrl: string;
  organisationName: string;
  teamEmails: Record<TeamKey, string>;
  /** Optional link to the Site Team website, shown on the Site Team form. */
  siteTeamUrl: string;
  /** On unless the setting is No. When on, requests are also saved to a SharePoint list so users can follow them. */
  trackRequests: boolean;
  /** A colour such as #0f6cbd, or empty to use the SharePoint site's own. */
  accentColour: string;
  appearance: Appearance;
  tabText: string;
  welcomeTitle: string;
  requestsLabel: string;
  teams: Record<TeamKey, ITeam>;
}

export const AUDIO_VISUAL: string = 'Audio Visual';

export interface ITeam {
  key: TeamKey;
  name: string;
  /** Shown under the name on the home page. */
  description: string;
  /** How the team is referred to in a sentence. */
  sentenceName: string;
  listTitle: string;
  listPath: string;
  /** Private notes, which people who send requests can't open. */
  notesTitle: string;
  notesPath: string;
  staffGroup: string;
  /** Used only if the choices can't be read from the list's Category column. */
  defaultCategories: string[];
}

export const TEAMS: Record<TeamKey, ITeam> = {
  it: {
    key: 'it',
    name: 'IT Support',
    description: 'Report a problem with IT',
    sentenceName: 'IT',
    listTitle: 'IT Support Requests',
    listPath: 'Lists/SupportHubRequests',
    notesTitle: 'IT Support Notes',
    notesPath: 'Lists/ITSupportNotes',
    staffGroup: 'IT Support Staff',
    defaultCategories: ['PC', 'Laptop', 'Internet connectivity', 'Blocked website', AUDIO_VISUAL, 'Other']
  },
  siteTeam: {
    key: 'siteTeam',
    name: 'Site Team',
    description: 'Report a problem with the building or site',
    sentenceName: 'the Site Team',
    listTitle: 'Site Team Requests',
    listPath: 'Lists/SiteTeamRequests',
    notesTitle: 'Site Team Notes',
    notesPath: 'Lists/SiteTeamNotes',
    staffGroup: 'Site Team Staff',
    defaultCategories: ['Repairs', 'Heating or lighting', 'Cleaning', 'Furniture or room set-up', 'Health and safety', 'Other']
  }
};

export const ONLY_SITE: ISite = { key: '', name: '', setUpAs: '', teamEmails: { it: '', siteTeam: '' }, sendFromTeam: true };

export const DEFAULT_SETTINGS: IHubSettings = {
  sites: [ONLY_SITE],
  logoUrl: '',
  organisationName: 'Support Hub',
  teamEmails: { it: '', siteTeam: '' },
  siteTeamUrl: '',
  trackRequests: true,
  accentColour: '',
  appearance: 'Auto',
  tabText: 'Support',
  welcomeTitle: 'How can we help?',
  requestsLabel: 'My Incidents & Requests',
  teams: TEAMS
};

/** Used only if the choices can't be read from the list's Equipment column. */
export const DEFAULT_EQUIPMENT: string[] = ['Projector', 'Interactive screen', 'Speakers / sound system'];
export const PRIORITIES: string[] = ['Low', 'Normal', 'High'];

export interface ISupportRequest {
  name: string;
  email: string;
  /** The key of the site it's for. */
  site: string;
  location: string;
  category: string;
  /** Only used when the category is Audio Visual. */
  equipment: string;
  priority: string;
  subject: string;
  description: string;
  attachments: IAttachment[];
  /** Email addresses of people to copy in. */
  cc: string[];
  /** If it's for someone else. They become its owner, and whoever raised it should be in cc. */
  onBehalfOf?: IPerson;
}

export interface IPerson {
  name: string;
  email: string;
  /** The person's SharePoint sign-in, such as i:0#.f|membership|alex@contoso.com */
  key: string;
}

/** Request numbers start again in each list, so all three are needed. */
export interface IRequestRef {
  team: TeamKey;
  /** The key of its site. */
  site: string;
  id: number;
}

export interface ITrackedRequest extends IRequestRef {
  subject: string;
  status: string;
  created: string;
  modified: string;
  location: string;
  category: string;
  equipment: string;
  description: string;
  /** Email addresses of people who are copied in. They get the emails, but can't open the request. */
  cc: string[];
  /** The name of whoever raised it, if that was for someone else. */
  raisedBy: string;
  /** True if the user made the most recent change themselves. */
  lastChangedByMe: boolean;
  /** Set by the Helpdesk when it replies or changes the status, until the person opens the request. */
  newForUser?: boolean;
}

/** One entry in the list's append-only Updates column. */
export interface IUpdate {
  id: string;
  author: string;
  text: string;
  created: string;
  /** True if the person who sent the request wrote it. */
  mine: boolean;
  byEmail: boolean;
}

export interface ISavedRequest {
  id: number;
  /** False if any attachment couldn't be added to the list item. */
  attachmentsSaved: boolean;
}

/** The options on a team's form, taken from the choice columns on its list. */
export interface IFormChoices {
  categories: string[];
  equipment: string[];
}

/** The name of a request's site, or nothing if there is only one. */
export function siteName(settings: { sites: ISite[] }, key: string): string {
  return settings.sites.length > 1 ? settings.sites.filter(site => site.key === key)[0]?.name || '' : '';
}

/** Why something couldn't be loaded, in words that help. */
export function explainLoadError(error: unknown): string {
  const message: string = (error as Error)?.message || String(error);
  if (/returned 401\b/.test(message)) {
    return 'Your sign-in has run out. Refresh the page to sign in again.';
  }
  return /failed to fetch|networkerror|load failed/i.test(message) ? 'The connection to SharePoint dropped.' : message;
}

export function isAudioVisual(category: string): boolean {
  return category.trim().toLowerCase() === AUDIO_VISUAL.toLowerCase();
}

export interface ISupportHubService {
  /** With useCache, settings read in the last few minutes are used again. */
  getSettings(useCache?: boolean): Promise<IHubSettings>;
  /** True if the user can change the settings, which site owners can. */
  canCustomise(): Promise<boolean>;
  saveSettings(settings: IHubSettings): Promise<void>;
  /** Uploads a logo to the Support Hub site and returns its address. */
  uploadLogo(file: File): Promise<string>;
  /** The Knowledge Base, if it's installed. Read the settings first. */
  getKnowledge(): IKnowledgeService | undefined;
  /** The Support Hub site, where the side panel opens at a request or a team's form. For when it isn't on this page. */
  getPanelUrl(target: { team?: TeamKey; request?: string }): string;
  getListUrl(team: TeamKey): string;
  /** The lists that owners edit to change the sites and the emails. */
  getHubListUrl(list: 'sites' | 'emails'): string;
  /** The sites that this user can send requests to. SharePoint decides, from the permissions on each list. */
  getMySites(team: TeamKey): Promise<ISite[]>;
  getFormChoices(team: TeamKey, site?: string): Promise<IFormChoices>;
  /** Emails the team from the signed-in user's own mailbox. Returns false if that email has been turned off. */
  sendSupportRequest(team: TeamKey, request: ISupportRequest, savedId?: number): Promise<boolean>;
  /** Saves the request to the team's own list. */
  saveRequest(team: TeamKey, request: ISupportRequest): Promise<ISavedRequest>;
  getMyRequests(team: TeamKey): Promise<ITrackedRequest[]>;
  /** When the team last replied or changed the status, if they have. */
  getLatestTeamActivity(request: ITrackedRequest): Promise<string | undefined>;
  /** Newest first. */
  getUpdates(request: ITrackedRequest): Promise<IUpdate[]>;
  addUpdate(request: ITrackedRequest, text: string): Promise<void>;
  setCc(request: ITrackedRequest, cc: string[]): Promise<void>;
  /** People in the organisation, by the start of their name or address. */
  searchPeople(text: string): Promise<IPerson[]>;
  /** Marks that the person has seen what the Helpdesk sent. */
  clearNew(request: ITrackedRequest): Promise<void>;
  /** Lets the person who sent a request close it, with an optional reason. */
  closeRequest(request: ITrackedRequest, reason: string): Promise<void>;
  /** Emails the team, from the signed-in user's mailbox, about an update they have added. */
  emailUpdate(request: ITrackedRequest, text: string, closed?: boolean): Promise<void>;
}

/** In an address, opens the side panel at one of the user's requests. */
export const OPEN_REQUEST: string = 'supportrequest';
/** The same, at a team's form. */
export const OPEN_TEAM: string = 'supportteam';
export const IN_PROGRESS: string = 'In progress';
export const WAITING: string = 'Waiting for reply';
export const RESOLVED: string = 'Resolved';
export type RequestFilter = 'Open' | 'Resolved' | 'All';
export const FILTERS: RequestFilter[] = ['Open', 'Resolved', 'All'];

export function matchesFilter(request: ITrackedRequest, filter: RequestFilter): boolean {
  return filter === 'All' || (request.status === RESOLVED) === (filter === 'Resolved');
}

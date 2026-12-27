import type { IAttachment } from './attachments';
import type { Appearance } from '../theme';

export type TeamKey = 'it' | 'siteTeam';

export interface IHubSettings {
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
    staffGroup: 'Site Team Staff',
    defaultCategories: ['Repairs', 'Heating or lighting', 'Cleaning', 'Furniture or room set-up', 'Health and safety', 'Other']
  }
};

export const DEFAULT_SETTINGS: IHubSettings = {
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
  location: string;
  category: string;
  /** Only used when the category is Audio Visual. */
  equipment: string;
  priority: string;
  subject: string;
  description: string;
  attachments: IAttachment[];
}

export interface ITrackedRequest {
  team: TeamKey;
  id: number;
  subject: string;
  status: string;
  created: string;
  modified: string;
  location: string;
  category: string;
  equipment: string;
  description: string;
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
  getListUrl(team: TeamKey): string;
  getFormChoices(team: TeamKey): Promise<IFormChoices>;
  /** Emails the team from the signed-in user's own mailbox. */
  sendSupportRequest(team: TeamKey, request: ISupportRequest, to: string, savedId?: number): Promise<void>;
  /** Saves the request to the team's own list. */
  saveRequest(team: TeamKey, request: ISupportRequest): Promise<ISavedRequest>;
  getMyRequests(team: TeamKey): Promise<ITrackedRequest[]>;
  /** When the team last replied or changed the status, if they have. */
  getLatestTeamActivity(request: ITrackedRequest): Promise<string | undefined>;
  /** Newest first. */
  getUpdates(request: ITrackedRequest): Promise<IUpdate[]>;
  addUpdate(request: ITrackedRequest, text: string): Promise<void>;
  /** Marks that the person has seen what the Helpdesk sent. */
  clearNew(request: ITrackedRequest): Promise<void>;
  /** Lets the person who sent a request close it, with an optional reason. */
  closeRequest(request: ITrackedRequest, reason: string): Promise<void>;
  /** Emails the team, from the signed-in user's mailbox, about an update they have added. */
  emailUpdate(request: ITrackedRequest, text: string, to: string, closed?: boolean): Promise<void>;
}

export const IN_PROGRESS: string = 'In progress';
export const WAITING: string = 'Waiting for reply';
export const RESOLVED: string = 'Resolved';
export type RequestFilter = 'Open' | 'Resolved' | 'All';
export const FILTERS: RequestFilter[] = ['Open', 'Resolved', 'All'];

export function matchesFilter(request: ITrackedRequest, filter: RequestFilter): boolean {
  return filter === 'All' || (request.status === RESOLVED) === (filter === 'Resolved');
}

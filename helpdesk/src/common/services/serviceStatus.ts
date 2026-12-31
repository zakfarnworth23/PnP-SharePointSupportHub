import type { TeamKey } from './ISupportHubService';

export type ServiceState = 'Working' | 'Problem' | 'Planned';
export const SERVICE_STATES: ServiceState[] = ['Working', 'Problem', 'Planned'];

/** Something people rely on, such as Wi-Fi, and whether it's working. */
export interface IService {
  id: number;
  name: string;
  state: ServiceState;
  /** What's wrong, in a few words. */
  headline: string;
  /** Anything else, such as when there will be more news. */
  message: string;
  changed: string;
}

/** How soon a team usually answers. */
export interface ITypicalTime {
  hours: number;
  /** How many requests it comes from. */
  count: number;
}

export interface IStatusService {
  /** Problems first, then planned work. Empty if the cards haven't been installed. */
  getServices(): Promise<IService[]>;
  canEdit(): Promise<boolean>;
  save(service: IService): Promise<void>;
  add(name: string): Promise<void>;
  remove(service: IService): Promise<void>;
  getTypicalTimes(): Promise<Partial<Record<TeamKey, ITypicalTime>>>;
  saveTypicalTime(team: TeamKey, time: ITypicalTime): Promise<void>;
}

/** Fewer than this isn't enough to say what usually happens. */
export const ENOUGH_REQUESTS: number = 10;

/** The time within which three out of four were answered, so that "usually" is true. */
export function typicalTime(requests: { created: string; answered: string }[]): ITypicalTime | undefined {
  const hours: number[] = requests.map(r => (new Date(r.answered).getTime() - new Date(r.created).getTime()) / 3600000).filter(h => h >= 0).sort((a, b) => a - b);
  return hours.length < ENOUGH_REQUESTS ? undefined : { hours: Math.round(hours[Math.ceil(hours.length * 0.75) - 1] * 10) / 10, count: hours.length };
}

/** For example: within 3 hours. Nothing if it's so slow that saying so would put people off. */
export function describeTime(time: ITypicalTime | undefined): string {
  if (!time || time.count < ENOUGH_REQUESTS || time.hours > 24 * 7) {
    return '';
  }
  const hours: number = Math.ceil(time.hours);
  return hours <= 1 ? 'within an hour' : hours <= 12 ? `within ${hours} hours` : hours <= 24 ? 'within a day' : `within ${Math.ceil(hours / 24)} days`;
}

export const sortServices = (services: IService[]): IService[] => {
  const order: ServiceState[] = ['Problem', 'Planned', 'Working'];
  return services.map((service, index) => ({ service, index }))
    .sort((a, b) => order.indexOf(a.service.state) - order.indexOf(b.service.state) || a.index - b.index).map(({ service }) => service);
};

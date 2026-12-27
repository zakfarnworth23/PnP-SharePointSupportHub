import * as React from 'react';
import styles from './Helpdesk.module.scss';
import { Icon } from '../components/Icons';
import { RESOLVED, WAITING } from '../services/ISupportHubService';

export const renderCaret = (): React.ReactElement => <Icon name="down" size={16} />;
export const toOptions = (values: string[]): { key: string; text: string }[] => values.map(v => ({ key: v, text: v }));

export function formatDate(value: string): string {
  const date: Date = new Date(value);
  const time: string = date.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  return date.toDateString() === new Date().toDateString()
    ? `Today, ${time}`
    : `${date.toLocaleDateString(undefined, { day: 'numeric', month: 'short' })}, ${time}`;
}

export function timeAgo(value: string, now: number = Date.now()): string {
  const minutes: number = Math.max(0, Math.round((now - new Date(value).getTime()) / 60000));
  if (minutes < 60) {
    return minutes < 1 ? 'Just now' : `${minutes} min ago`;
  }
  const hours: number = Math.round(minutes / 60);
  if (hours < 24) {
    return hours === 1 ? '1 hour ago' : `${hours} hours ago`;
  }
  const days: number = Math.round(hours / 24);
  return days === 1 ? 'Yesterday' : `${days} days ago`;
}

export const Avatar: React.FC<{ name: string; small?: boolean }> = ({ name, small }) => (
  <span className={small ? styles.avatarSmall : styles.avatar} aria-hidden="true">
    {name.split(/\s+/).filter(Boolean).map(part => part[0]).slice(0, 2).join('').toUpperCase()}
  </span>
);

export const Status: React.FC<{ value: string }> = ({ value }) => (
  <span className={`${styles.status} ${value === 'New' ? styles.statusNew : value === WAITING ? styles.statusWaiting : value === RESOLVED ? styles.statusResolved : ''}`}>
    {value}
  </span>
);

import * as React from 'react';
import styles from './Cards.module.scss';
import { Icon, type IconName } from '../components/Icons';
import type { CardSize } from '../services/cards';

export type Tone = 'accent' | 'new' | 'go' | 'wait';

export interface ICardProps {
  icon: IconName;
  /** What kind of card it is, at the top. */
  label: string;
  title: string;
  size: CardSize;
  /** What to do next. Clicking anywhere on the card does it. */
  action: string;
  href?: string;
  /** Opens the link in a new tab. */
  newTab?: boolean;
  onClick?: () => void;
  pill?: { text: string; tone: Tone };
  /** A line of colour along the top. */
  edge?: 'problem' | 'working';
  /** A second line for the small size. */
  brief?: string;
  /** For the wide size. An icon is shown if it's empty, and nothing if it's left out. */
  picture?: string;
  /** Someone's name, for their initials. */
  person?: string;
  children?: React.ReactNode;
}

const TONES: Record<Tone, string> = { accent: styles.accent, new: styles.new, go: styles.go, wait: styles.wait };

export const Card: React.FC<ICardProps> = ({ icon, label, title, size, action, href, newTab, onClick, pill, edge, brief, picture, person, children }) => {
  const [broken, setBroken] = React.useState(false);
  const badge: React.ReactNode = pill && <span className={`${styles.pill} ${TONES[pill.tone]}`}>{pill.text}</span>;
  const initials: string = (person || '').split(/\s+/).filter(Boolean).map(part => part[0]).slice(0, 2).join('').toUpperCase();
  // It covers the whole card, so there's one thing to click and one thing for a screen reader to find.
  const go = (content: React.ReactNode, name?: string): React.ReactElement => href
    ? <a className={styles.go2} href={href} aria-label={name} data-interception="off" {...(newTab && { target: '_blank', rel: 'noopener noreferrer' })}>{content}</a>
    : <button type="button" className={styles.go2} aria-label={name} onClick={onClick}>{content}</button>;

  if (size === 'small') {
    return (
      <section className={`${styles.card} ${styles.small}`} aria-label={label}>
        <span className={styles.icon}><Icon name={icon} size={24} /></span>
        <div className={styles.smallText}><strong>{title}</strong>{brief && <span>{brief}</span>}</div>
        {badge}
        {go(<Icon name="chevron" size={16} />, action)}
      </section>
    );
  }
  return (
    <section className={`${styles.card} ${edge === 'problem' ? styles.problem : edge === 'working' ? styles.working : ''} ${size === 'wide' ? styles.wide : ''}`} aria-label={label}>
      {size === 'wide' && picture !== undefined && (
        <div className={styles.picture}>
          {picture && !broken ? <img src={picture} alt="" loading="lazy" onError={() => setBroken(true)} /> : <Icon name={icon} size={72} />}
        </div>
      )}
      <div className={styles.inside}>
        <div className={styles.label}><Icon name={icon} size={18} />{label}{badge}</div>
        <div className={styles.titleRow}>
          {initials && <span className={styles.avatar} aria-hidden="true">{initials}</span>}
          <div><h3>{title}</h3>{person && brief && <span className={styles.muted}>{brief}</span>}</div>
        </div>
        {children}
        {go(<>{action}<Icon name="chevron" size={16} /></>)}
      </div>
    </section>
  );
};

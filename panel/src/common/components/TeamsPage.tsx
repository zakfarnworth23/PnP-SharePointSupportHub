import * as React from 'react';
import styles from './SupportHub.module.scss';
import { SidePanel } from './SidePanel';
import type { ISupportHubProps } from './SupportHub';

/** Teams tab: the side panel opens straight away, over a simple page. */
export const TeamsPage: React.FC<ISupportHubProps> = props => (
  <div className={styles.teamsPage}>
    <h1 className={styles.teamsTitle}>Support Hub</h1>
    <p>Use the panel on the right to contact IT or the Site Team, and to follow your requests.</p>
    <SidePanel {...props} defaultOpen />
  </div>
);

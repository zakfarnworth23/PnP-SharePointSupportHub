import * as React from 'react';
import { Spinner } from '@fluentui/react/lib/Spinner';
import styles from './Helpdesk.module.scss';
import type { TeamKey } from '../services/ISupportHubService';
import type { IHelpdeskService, IReport } from '../services/HelpdeskService';

export function formatHours(hours: number): string {
  const [value, unit] = hours < 1 ? [Math.max(1, Math.round(hours * 60)), 'minute'] : hours < 48 ? [Math.round(hours), 'hour'] : [Math.round(hours / 24), 'day'];
  return `${value} ${unit}${value === 1 ? '' : 's'}`;
}

/** The last six months for one team. Every bar carries its number, so no separate table is needed. */
export const Reports: React.FC<{ service: IHelpdeskService; team: TeamKey; site?: string; siteFilter?: React.ReactNode }> = ({ service, team, site, siteFilter }) => {
  const [report, setReport] = React.useState<IReport>();
  const [failed, setFailed] = React.useState(false);
  React.useEffect(() => {
    let current: boolean = true;
    service.getReport(team, site).then(loaded => { if (current) { setReport(loaded); } }, () => { if (current) { setFailed(true); } });
    return () => { current = false; };
  }, [service, team, site]);

  if (!report) {
    return failed ? <p className={styles.empty}>The report couldn’t be loaded.</p> : <Spinner label="Loading…" />;
  }
  const topMonth: number = Math.max(1, ...report.months.map(m => Math.max(m.opened, m.resolved)));
  const topCategory: number = Math.max(1, ...report.categories.map(c => c.count));
  const column = (count: number, kind: string, className: string): React.ReactElement => (
    <span className={styles.column} title={`${count} ${kind}`}>
      <span className={styles.columnValue}>{count}</span>
      <span className={className} style={{ height: `${(count / topMonth) * 150}px` }} />
    </span>
  );

  return (
    <div className={styles.reports}>
      <div className={styles.heading}><h2>Reports</h2><div className={styles.filters}>{siteFilter}</div></div>
      <p className={styles.muted}>The last six months</p>

      <section>
        <h3>Opened and resolved each month</h3>
        <div className={styles.legend}><span className={styles.keyOpened} />Opened<span className={styles.keyResolved} />Resolved</div>
        <div className={styles.months}>
          {report.months.map((month, index) => (
            <div key={index} className={styles.month}>
              <div className={styles.columnPair}>{column(month.opened, 'opened', styles.barOpened)}{column(month.resolved, 'resolved', styles.barResolved)}</div>
              <div className={styles.monthLabel}>{month.label}</div>
            </div>
          ))}
        </div>
      </section>

      <section>
        <h3>Average time to resolve</h3>
        <p className={styles.figure}>{report.averageHours === undefined ? 'Nothing resolved yet' : formatHours(report.averageHours)}</p>
      </section>

      <section>
        <h3>Requests by category</h3>
        {report.categories.length === 0 && <p className={styles.muted}>No requests yet.</p>}
        <table className={styles.categories}>
          <tbody>
            {report.categories.map(c => (
              <tr key={c.name}>
                <th scope="row">{c.name}</th>
                <td><span className={styles.categoryBar} style={{ width: `${(c.count / topCategory) * 85}%` }} />{c.count}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </section>
    </div>
  );
};

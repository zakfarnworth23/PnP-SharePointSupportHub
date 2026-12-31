import * as React from 'react';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './Knowledge.module.scss';
import { Icon } from '../components/Icons';
import { mix, readable } from '../theme';
import { openPanel, type IArea, type IArticle } from '../services/IKnowledgeService';
import { explainLoadError, type IHubSettings } from '../services/ISupportHubService';
import type { IKnowledgeAdminService } from '../services/KnowledgeAdminService';

export const renderCaret = (): React.ReactElement => <Icon name="down" size={16} />;

export function formatDay(value: string): string {
  const date: Date = new Date(value);
  const days: number = Math.round((new Date().setHours(0, 0, 0, 0) - new Date(value).setHours(0, 0, 0, 0)) / 86400000);
  return days === 0 ? 'today' : days === 1 ? 'yesterday'
    : date.toLocaleDateString(undefined, { day: 'numeric', month: 'long', ...(date.getFullYear() !== new Date().getFullYear() && { year: 'numeric' }) });
}

/** White text is always easy to read on it. */
export const heroColour = (area: IArea, accent: string): string => mix(readable(area.colour || accent, '#ffffff'), '#000000', 0.2);

export const contactName = (area: IArea, settings: IHubSettings): string => area.team ? settings.teams[area.team].name : area.name;

/** Opens the side panel at the team's form, or else the area's own contact. */
export const ContactButton: React.FC<{ area: IArea; settings: IHubSettings; text?: string; primary?: boolean }> = ({ area, settings, text, primary }) => {
  const [missing, setMissing] = React.useState(false);
  if (!area.team && !area.contact) {
    return null;
  }
  const contact = (): void => {
    if (area.team && openPanel({ team: area.team })) {
      return;
    }
    if (/^https:\/\//i.test(area.contact)) {
      window.open(area.contact, '_blank', 'noopener');
    } else if (/^[^\s@]+@[^\s@]+$/.test(area.contact)) {
      window.location.href = `mailto:${area.contact}`;
    } else {
      setMissing(true);
    }
  };
  const label: string = text || `Contact ${contactName(area, settings)}`;
  return (
    <span>
      {primary ? <PrimaryButton text={label} onClick={contact} /> : <DefaultButton text={label} onClick={contact} />}
      {missing && <span className={styles.small} role="alert">Use the {settings.tabText} tab at the side of the page.</span>}
    </span>
  );
};

/** Approve or send back, used in the portal and at the bottom of the article itself. */
export const Decision: React.FC<{ service: IKnowledgeAdminService; area: IArea; article: IArticle; onDone: (message: string) => void }> = ({ service, area, article, onDone }) => {
  const [comment, setComment] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const decide = async (approve: boolean): Promise<void> => {
    if (!approve && !comment.trim()) {
      setError('Say what needs changing before you send it back.');
      return;
    }
    setBusy(true);
    setError('');
    try {
      const note: string | undefined = await (approve ? service.approve(area, article, comment.trim()) : service.sendBack(area, article, comment.trim()));
      onDone(note || `“${article.title}” has been ${approve ? 'approved and published' : 'sent back'}.`);
    } catch (reason) {
      setError(explainLoadError(reason));
      setBusy(false);
    }
  };
  return (
    <>
      <TextField label="Comment" multiline rows={2} resizable={false} maxLength={500} value={comment} disabled={busy} placeholder="Needed if you send it back"
        onChange={(_, value) => setComment(value || '')} />
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <div className={styles.actions}>
        <PrimaryButton text={busy ? 'Saving…' : 'Approve and publish'} disabled={busy} onClick={() => { decide(true).catch(() => undefined); }} />
        <DefaultButton text="Send back" disabled={busy} onClick={() => { decide(false).catch(() => undefined); }} />
      </div>
    </>
  );
};

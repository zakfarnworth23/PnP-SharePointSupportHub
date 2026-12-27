import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { TextField } from '@fluentui/react/lib/TextField';
import { Toggle } from '@fluentui/react/lib/Toggle';
import styles from './Knowledge.module.scss';
import { PeopleField } from '../components/PeopleField';
import type { IArea } from '../services/IKnowledgeService';
import { explainLoadError, type IPerson, type ISupportHubService } from '../services/ISupportHubService';
import type { AreaLook, AreaRole, IKnowledgeAdminService } from '../services/KnowledgeAdminService';

export interface ISettingsProps {
  service: IKnowledgeAdminService;
  hub: ISupportHubService;
  area: IArea;
  /** How many articles are waiting for approval. */
  waiting: number;
  accent: string;
  onChanged: () => Promise<void>;
}

/** The people in one of the area's SharePoint groups. Changes are saved straight away. */
const Members: React.FC<{ service: IKnowledgeAdminService; hub: ISupportHubService; area: IArea; role: AreaRole; label: string; empty: string }> = ({ service, hub, area, role, label, empty }) => {
  const [members, setMembers] = React.useState<IPerson[]>();
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const load = React.useCallback(async (): Promise<void> => setMembers(await service.getMembers(area, role)), [service, area, role]);
  React.useEffect(() => { load().catch(reason => { setError(explainLoadError(reason)); }); }, [load]);

  const people: IPerson[] = (members || []).filter(person => person.email);
  const change = async (addresses: string[], chosen: IPerson[]): Promise<void> => {
    setBusy(true);
    setError('');
    const has = (list: string[], address: string): boolean => list.some(a => a.toLowerCase() === address.toLowerCase());
    try {
      for (const person of chosen.filter(p => !has(people.map(m => m.email), p.email))) { await service.addMember(area, role, person); }
      for (const person of people.filter(p => !has(addresses, p.email))) { await service.removeMember(area, role, person); }
    } catch (reason) {
      setError(`That couldn’t be changed. ${explainLoadError(reason)}`);
    }
    await load().catch(() => undefined);
    setBusy(false);
  };
  if (!members && !error) {
    return <Spinner label="Loading…" />;
  }
  // Such as a group, or everyone. They can't be shown in the box, which goes by email address.
  const others: IPerson[] = (members || []).filter(person => !person.email);
  return (
    <div>
      <PeopleField service={hub} label={label} value={people.map(p => p.email.toLowerCase())} disabled={busy || !members}
        onChange={(addresses, chosen) => { change(addresses, chosen).catch(() => undefined); }} />
      {others.length > 0 && <p className={styles.small}>Also {others.map(p => p.name).join(', ')}. Change this in the site’s permissions.</p>}
      {members?.length === 0 && <p className={styles.small}>{empty}</p>}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    </div>
  );
};

export const Settings: React.FC<ISettingsProps> = ({ service, hub, area, waiting, accent, onChanged }) => {
  const [look, setLook] = React.useState<AreaLook>(area);
  const [canChangeLook, setCanChangeLook] = React.useState(true);
  const [needsApproval, setNeedsApproval] = React.useState(area.needsApproval);
  const [busy, setBusy] = React.useState(false);
  const [message, setMessage] = React.useState('');
  const [error, setError] = React.useState('');
  React.useEffect(() => { service.canChangeLook().then(setCanChangeLook, () => setCanChangeLook(false)); }, [service]);
  const change = (next: Partial<AreaLook>): void => { setLook({ ...look, ...next }); setMessage(''); };

  const save = async (action: () => Promise<void>, done: string): Promise<boolean> => {
    setBusy(true);
    setError('');
    setMessage('');
    try {
      await action();
      await onChanged();
      setMessage(done);
      return true;
    } catch (reason) {
      setError(`That couldn’t be saved. ${explainLoadError(reason)}`);
      return false;
    } finally {
      setBusy(false);
    }
  };
  const switchApproval = async (on: boolean): Promise<void> => {
    if (!on && waiting) {
      setError(`${waiting === 1 ? 'An article is' : `${waiting} articles are`} waiting for approval. Approve ${waiting === 1 ? 'it' : 'them'}, or send ${waiting === 1 ? 'it' : 'them'} back, before you turn this off.`);
      return;
    }
    setNeedsApproval(on);
    if (!await save(() => service.setNeedsApproval(area, on), on ? 'Articles now need approval.' : 'Articles are now published without approval.')) {
      setNeedsApproval(!on);
    }
  };
  const lookOff: boolean = busy || !canChangeLook;

  return (
    <div className={styles.settings}>
      <h2>Settings for {area.name}</h2>
      {message && <MessageBar messageBarType={MessageBarType.success}>{message}</MessageBar>}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      <section>
        <h3>Approvals</h3>
        <Toggle label="Articles need approval before people can read them" inlineLabel checked={needsApproval} disabled={busy} onChange={(_, on) => { switchApproval(!!on).catch(() => undefined); }} />
        <Members service={service} hub={hub} area={area} role="Approvers" label="Who can approve" empty="Nobody yet, so only owners of the site can approve." />
        <Toggle label="Email them when an article is waiting" inlineLabel checked={look.emailApprovers} disabled={lookOff || !needsApproval}
          onChange={(_, on) => {
            const next: AreaLook = { ...area, emailApprovers: !!on };
            setLook({ ...look, emailApprovers: !!on });
            save(() => service.saveLook(area, next), on ? 'Approvers will be emailed.' : 'Approvers won’t be emailed.').catch(() => undefined);
          }} />
      </section>

      <section>
        <h3>People</h3>
        <Members service={service} hub={hub} area={area} role="Writers" label="Who can write articles" empty="Nobody yet, so only owners of the site can write." />
        {area.internal
          ? <Members service={service} hub={hub} area={area} role="Readers" label="Who else can read them" empty="Nobody else yet. Writers and approvers can already read them." />
          : <p className={styles.muted}>Everyone in your organisation can read published articles here.</p>}
      </section>

      <section>
        <h3>Look</h3>
        {!canChangeLook && <p className={styles.muted}>Only owners of the Knowledge Base site can change these.</p>}
        <TextField label="Name" maxLength={40} value={look.name} disabled={lookOff} onChange={(_, value) => change({ name: value || '' })} />
        <TextField label="Welcome" maxLength={100} value={look.welcome} disabled={lookOff} description="{first name} is replaced with the person’s name"
          onChange={(_, value) => change({ welcome: value || '' })} />
        <TextField label="Text under the welcome (optional)" maxLength={150} value={look.intro} disabled={lookOff} onChange={(_, value) => change({ intro: value || '' })} />
        <TextField label={area.team ? 'Contact without the side panel (optional)' : 'Contact (optional)'} maxLength={250} value={look.contact} disabled={lookOff}
          description="An email address, or a web page starting with https://" onChange={(_, value) => change({ contact: value || '' })} />
        <div className={styles.actions}>
          <label htmlFor="knowledge-colour">Colour at the top</label>
          <input id="knowledge-colour" type="color" className={styles.colour} disabled={lookOff} value={look.colour || accent} onChange={event => change({ colour: event.target.value })} />
          {look.colour && <button type="button" className={styles.linkButton} disabled={lookOff} onClick={() => change({ colour: '' })}>Use the usual colour</button>}
        </div>
        <div><PrimaryButton text={busy ? 'Saving…' : 'Save'} disabled={lookOff || !look.name.trim()} onClick={() => { save(() => service.saveLook(area, look), 'Saved.').catch(() => undefined); }} /></div>
      </section>

      <section>
        <h3>In SharePoint</h3>
        <p className={styles.muted}>To make a template, open any article and choose Save as page template.</p>
        <div className={styles.actions}>
          <DefaultButton text="Topics" href={service.getSharePointUrl(area, 'topics')} target="_blank" />
          <DefaultButton text="Templates" href={service.getSharePointUrl(area, 'templates')} target="_blank" />
          <DefaultButton text="All pages" href={service.getSharePointUrl(area, 'articles')} target="_blank" />
          <DefaultButton text="Areas" href={service.getSharePointUrl(area, 'areas')} target="_blank" />
        </div>
      </section>
    </div>
  );
};

import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { TextField } from '@fluentui/react/lib/TextField';
import styles from './Helpdesk.module.scss';
import { explainLoadError } from '../services/ISupportHubService';
import { SERVICE_STATES, type IService, type IStatusService, type ServiceState } from '../services/serviceStatus';
import { renderCaret, toOptions } from './shared';

/** Where IT says what's working, for the Service status card on the intranet. */
export const ServiceStatus: React.FC<{ status: IStatusService }> = ({ status }) => {
  const [saved, setSaved] = React.useState<IService[]>();
  const [services, setServices] = React.useState<IService[]>([]);
  const [name, setName] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [message, setMessage] = React.useState('');
  const [error, setError] = React.useState('');
  const load = React.useCallback(async (): Promise<void> => {
    const loaded: IService[] = await status.getServices();
    setSaved(loaded);
    setServices(loaded);
  }, [status]);
  React.useEffect(() => { load().catch(reason => setError(explainLoadError(reason))); }, [load]);

  const change = (id: number, changes: Partial<IService>): void => {
    setMessage('');
    setServices(services.map(service => service.id === id ? { ...service, ...changes } : service));
  };
  const changed: IService[] = services.filter(service => (saved || []).some(s => s.id === service.id && (s.state !== service.state || s.headline !== service.headline || s.message !== service.message)));
  const missing = (service: IService): boolean => service.state !== 'Working' && !service.headline.trim();
  const run = async (action: () => Promise<void>, done: string): Promise<void> => {
    setBusy(true);
    setError('');
    setMessage('');
    try {
      await action();
      await load();
      setMessage(done);
    } catch (reason) {
      setError(`That couldn’t be saved. ${explainLoadError(reason)}`);
    }
    setBusy(false);
  };

  if (!saved) {
    return error ? <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar> : <Spinner label="Loading…" />;
  }
  return (
    <div className={styles.serviceStatus}>
      <h2>Service status</h2>
      <p className={styles.muted}>Everyone sees this on the Service status card on your intranet.</p>
      {message && <MessageBar messageBarType={MessageBarType.success}>{message}</MessageBar>}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {services.map(service => (
        <section key={service.id} aria-label={service.name}>
          <strong>{service.name}</strong>
          <Dropdown ariaLabel={`Status of ${service.name}`} options={toOptions(SERVICE_STATES)} selectedKey={service.state} disabled={busy} onRenderCaretDown={renderCaret}
            onChange={(_, option) => option && change(service.id, { state: option.text as ServiceState })} />
          {service.state === 'Working'
            ? <span />
            : <div className={styles.serviceWords}>
                <TextField label="What’s happening" required maxLength={80} value={service.headline} disabled={busy}
                  placeholder={service.state === 'Planned' ? 'For example: Wi-Fi off on Friday, 16:00' : 'For example: Scan to email is slow'}
                  onChange={(_, value) => change(service.id, { headline: value || '' })} />
                <TextField label="More (optional)" multiline autoAdjustHeight rows={2} resizable={false} maxLength={500} value={service.message} disabled={busy}
                  placeholder="For example: We’re working on it. Next update at 11:00" onChange={(_, value) => change(service.id, { message: value || '' })} />
              </div>}
          <button type="button" className={styles.linkButton} disabled={busy} aria-label={`Remove ${service.name}`}
            onClick={() => { run(() => status.remove(service), `${service.name} has been removed. It’s in the site’s recycle bin.`).catch(() => undefined); }}>Remove</button>
        </section>
      ))}
      <div className={styles.serviceButtons}>
        <PrimaryButton text={busy ? 'Saving…' : 'Save'} disabled={busy || !changed.length || changed.some(missing)}
          onClick={() => { run(async () => { for (const service of changed) { await status.save(service); } }, 'Saved. The card shows it within a few minutes.').catch(() => undefined); }} />
        {changed.some(missing) && <span className={styles.muted}>Say what’s happening before you save.</span>}
      </div>
      <div className={styles.serviceAdd}>
        <TextField label="Add a service" maxLength={60} value={name} disabled={busy} placeholder="For example: Phones" onChange={(_, value) => setName(value || '')} />
        <DefaultButton text="Add" disabled={busy || !name.trim() || changed.length > 0} onClick={() => { run(() => status.add(name), `${name.trim()} has been added.`).then(() => setName(''), () => undefined); }} />
      </div>
    </div>
  );
};

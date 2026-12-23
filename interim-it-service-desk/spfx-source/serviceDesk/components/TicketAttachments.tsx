import * as React from 'react';
import useActionReceipt from './useActionReceipt';
import styles from './ServiceDesk.module.scss';
import { DefaultButton, MessageBar, MessageBarType, Shimmer } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { AssignmentReceipt, TicketService } from '../domain/tickets';
import { AttachmentPolicy, StagedAttachment, TicketAttachment, validateAttachment } from '../domain/attachments';

export default function TicketAttachments({ service, ticketId, allowUpload, onPending, onAccepted }: {
  service: TicketService; ticketId: number; allowUpload: boolean;
  onPending?: (id: number, pending: boolean) => void;
  onAccepted?: () => Promise<void>;
}): React.ReactElement {
  const [files, setFiles] = React.useState<TicketAttachment[]>([]);
  const [policy, setPolicy] = React.useState<AttachmentPolicy>();
  const [file, setFile] = React.useState<File>();
  const [operationId, setOperationId] = React.useState(() => Guid.newGuid().toString());
  const [stage, setStage] = React.useState<StagedAttachment>();
  const [receipt, setReceipt] = React.useState<AssignmentReceipt>();
  const [busy, setBusy] = React.useState(false);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState('');
  const input = React.useRef<HTMLInputElement>();
  const pendingUpload = React.useRef<{ operationId: string }>();
  const pending = receipt?.state === 'Pending';
  const refresh = React.useCallback(async (): Promise<void> => {
    setBusy(true); setError('');
    try {
      const [latest, rules] = await Promise.all([service.getAttachments(ticketId), service.getAttachmentPolicy()]);
      setFiles(latest); setPolicy(rules);
      const checking = pendingUpload.current;
      if (checking) {
        const result = await service.getAssignment(checking.operationId);
        const confirmed = result?.state === 'Applied' ? await service.getAttachments(ticketId) : undefined;
        if (result && pendingUpload.current === checking) {
          setReceipt(result);
          if (result.state === 'Applied') {
            if (confirmed) setFiles(confirmed);
            setFile(undefined); setStage(undefined); pendingUpload.current = undefined;
            if (input.current) input.current.value = '';
            await onAccepted?.();
          }
          if (result.state !== 'Pending') onPending?.(ticketId, false);
        }
      }
    } catch (e) { setError(e instanceof Error ? e.message : 'Could not load attachments. Retry refresh.'); }
    finally { setBusy(false); setLoading(false); }
  }, [service, ticketId, onAccepted, onPending]);
  useActionReceipt(service, onAccepted ? receipt : undefined, refresh);
  React.useEffect(() => () => onPending?.(ticketId, false), [onPending, ticketId]);
  React.useEffect(() => { refresh().catch(() => undefined); }, [refresh]);
  const upload = async (): Promise<void> => {
    if (!file || !policy) return;
    const validation = validateAttachment(file, policy, files.length);
    if (validation) { setError(validation); return; }
    setBusy(true); setError('');
    try {
      onPending?.(ticketId, true);
      const uploaded = stage || await service.stageAttachment(file, operationId);
      setStage(uploaded); pendingUpload.current = { operationId };
      const result = await service.registerAttachment(ticketId, uploaded);
      setReceipt(result);
      if (result.state === 'Applied') await refresh();
      else if (result.state !== 'Pending') onPending?.(ticketId, false);
    } catch (e) { onPending?.(ticketId, false); setError(e instanceof Error ? e.message : 'Upload failed. Retry the same file.'); }
    finally { setBusy(false); }
  };
  return <section className={styles.attachments} aria-label="Ticket attachments">
    <h4>Attachments</h4>
    <p>Visible to everyone who can read this request, including the requester.</p>
    <DefaultButton text="Refresh attachments" disabled={busy} onClick={() => { refresh().catch(() => undefined); }} />
    {loading ? <div aria-busy="true" aria-label="Loading attachments"><Shimmer /></div> : <>
      {files.length ? <ul className={styles.attachmentList}>{files.map(item => <li key={item.url}><a href={item.url} target="_blank" rel="noopener noreferrer">{item.name}</a></li>)}</ul> : !error && <p>No attachments yet.</p>}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {receipt && <MessageBar messageBarType={receipt.state === 'Applied' ? MessageBarType.success : receipt.state === 'Pending' ? MessageBarType.info : MessageBarType.warning}>
        {receipt.message}{pending && ' Refresh after processing. The file stays private until accepted.'}
      </MessageBar>}
      {allowUpload && policy?.enabled && <div className={styles.attachmentUpload}>
        <label htmlFor={`attachment-${ticketId}`}>Choose a file</label>
        <p id={`attachment-help-${ticketId}`}>Up to five files per request, 10 MB each. Allowed: {policy.extensions.join(', ')}. Upload one file at a time; a failed upload does not affect your ticket.</p>
        <input ref={node => { input.current = node || undefined; }} id={`attachment-${ticketId}`} type="file" accept={policy.extensions.map(ext => `.${ext}`).join(',')}
          aria-describedby={`attachment-help-${ticketId}`} disabled={busy || pending || files.length >= 5}
          onChange={event => {
            const next = event.currentTarget.files?.[0];
            const issue = next ? validateAttachment(next, policy, files.length) : undefined;
            setFile(issue ? undefined : next); setError(issue || ''); setStage(undefined); pendingUpload.current = undefined; setReceipt(undefined); setOperationId(Guid.newGuid().toString());
          }} />
        <DefaultButton text={busy ? 'Uploading…' : error && file ? 'Retry upload' : 'Upload file'}
          disabled={busy || !file || pending || (!!receipt && receipt.state !== 'Pending')}
          onClick={() => { upload().catch(() => undefined); }} />
        {receipt && !pending && receipt.state !== 'Applied' && <p>Choose a new file to try again, or contact the service desk about the rejected upload.</p>}
      </div>}
      {allowUpload && policy && !policy.enabled && <p>File uploads are not enabled yet.</p>}
    </>}
  </section>;
}

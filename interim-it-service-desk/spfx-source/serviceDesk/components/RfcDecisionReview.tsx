import * as React from 'react';
import { Checkbox, MessageBar, MessageBarType, PrimaryButton, Stack } from '@fluentui/react';
import { ApprovalItem, TicketService } from '../domain/tickets';
import { TicketAttachment, reviewFilesReady } from '../domain/attachments';
import ChangeRequestSummary from './ChangeRequestSummary';

export default function RfcDecisionReview({service, email}: {service: TicketService; email: string}): React.ReactElement {
  const [params] = React.useState(() => new URLSearchParams(window.location.search));
  const id = Number(params.get('ticket'));
  const role = params.get('role') || '';
  const code = params.get('code') || '';
  const round = params.get('round') || '';
  const [ticket, setTicket] = React.useState<ApprovalItem>();
  const [files, setFiles] = React.useState<TicketAttachment[]>([]);
  const [error, setError] = React.useState('');
  const [checked, setChecked] = React.useState(false);
  const [saving, setSaving] = React.useState(false);
  const [done, setDone] = React.useState(false);

  const load = React.useCallback(async () => {
    const [item] = await service.getApprovals('pending', 1, id);
    const d = item?.changeRequest;
    if (!email || !round || !role || !item || item.id !== id || d?.roundId !== round ||
      ['ConcurrenceInProgress','AuthorizationInProgress'].indexOf(item.changeWorkflowStage || '') < 0 ||
      !d.pendingRoles?.some(r => r.email === email.toLowerCase() && r.role === role && (r.code || '') === code) ||
      d.decisions?.some(r => r.roundId === round && r.roleTitle === role && (r.code || '') === code))
      throw new Error('This review is no longer pending for this account. Open the latest invitation with the assigned account.');
    const attachments = await service.getAttachments(id);
    const ready = reviewFilesReady(d.attachedDocuments, attachments);
    return {item, attachments, ready};
  }, [service, id, email, round, role, code]);

  const [waiting, setWaiting] = React.useState(false);
  React.useEffect(() => {
    let cancelled = false;
    let timer: number | undefined;
    let attempts = 0;
    const refresh = (): void => {
      load().then(({item, attachments, ready}) => {
        if (cancelled) return;
        setWaiting(!ready);
        if (ready) { setTicket(item); setFiles(attachments); }
        else if (++attempts < 40) timer = window.setTimeout(refresh, 15000);
        else setError('Supporting files are still missing. Ask the requester to check the uploads, then reload.');
      }).catch(e => { if (!cancelled) setError(e.message); });
    };
    refresh();
    return () => { cancelled = true; window.clearTimeout(timer); };
  }, [load]);

  const confirm = async (): Promise<void> => {
    setSaving(true);
    try {
      const latest = await load();
      if (!latest.ready || !ticket || latest.item.changeRequestRef !== ticket.changeRequestRef ||
        JSON.stringify(files) !== JSON.stringify(latest.attachments) || !service.confirmRfcReview)
        throw new Error('The record changed. Reload and review it again.');
      await service.confirmRfcReview([id, round, role, code].join('|'));
      setDone(true);
    } catch (e) { setError(e instanceof Error ? e.message : 'Review could not be saved.'); }
    finally { setSaving(false); }
  };
  return <Stack tokens={{childrenGap:16}} styles={{root:{maxWidth:960, margin:'24px auto', padding:20}}}>
    <h2>Change request review · {role}</h2>
    {error ? <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar> :
      waiting ? <MessageBar>Waiting for all supporting documents. This page checks again every 15 seconds.</MessageBar> :
      !ticket ? <p>Loading the assigned request and supporting documents…</p> : <>
        <MessageBar>Review the request and supporting documents. Your approval or rejection is a separate step.</MessageBar>
        <ChangeRequestSummary {...ticket} attachments={files} />
        <h3>Supporting documents</h3>
        {files.map(file => <a key={file.url} href={file.url} target="_blank" rel="noopener noreferrer">{file.name}</a>)}
        {done ? <MessageBar messageBarType={MessageBarType.success}>Review recorded. Check your inbox for the separate decision card.</MessageBar> :
          <><Checkbox label="I have reviewed this change request and the supporting documents." checked={checked}
            onChange={(_, value) => setChecked(!!value)} />
          <PrimaryButton disabled={!checked || saving} text={saving ? 'Saving…' : 'Confirm review'} onClick={() => { confirm().catch(() => setError('Review failed.')); }} /></>}
      </>}
  </Stack>;
}

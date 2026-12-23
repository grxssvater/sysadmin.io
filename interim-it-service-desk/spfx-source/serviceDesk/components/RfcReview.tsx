import * as React from 'react';
import { DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, TextField } from '@fluentui/react';
import RfcSubsidiaries from './RfcSubsidiaries';
import { Guid } from '@microsoft/sp-core-library';
import { TicketService } from '../domain/tickets';
import { readReview, reviewPeriod, waitForReviewResult } from '../domain/rfcReview';

interface ReviewProps {
  service: TicketService;
  id: number;
  version?: string;
  raw?: string;
  refresh: () => Promise<void>;
  governance?: boolean;
  checked?: boolean;
  awaitingAttachment?: boolean;
  primary?: string;
  canCorrect?: boolean;
  others?: string[];
  proposedType?: string;
  proposedRisk?: string;
}

export default function RfcReview(props: ReviewProps): React.ReactElement {
  const { raw, version, service, governance } = props;
  const review = readReview(raw);
  const [kind, setKind] = React.useState(props.proposedType);
  const [replacement, setReplacement] = React.useState('');
  const [replacementReason, setReplacementReason] = React.useState('');
  const [primary, setPrimary] = React.useState('');
  const [others, setOthers] = React.useState(props.others || []);
  const [risk, setRisk] = React.useState(props.proposedRisk);
  const [reason, setReason] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [feedback, setFeedback] = React.useState('');
  const [error, setError] = React.useState(false);
  const returned = review?.state === 'ReturnRfc';
  const conflict = kind === 'Standard' && risk !== 'Low';
  const disabled = busy || !version || !service.reviewRfc;
  const submit = async (action: 'VerifyRfc' | 'ReturnRfc' | 'ResubmitRfc' | 'CorrectRfcReference'): Promise<void> => {
    if (disabled || !version || !service.reviewRfc) return;
    const op = Guid.newGuid().toString();
    setBusy(true);
    setError(false);
    setFeedback('Saving review…');
    try {
      const text = action === 'CorrectRfcReference' ? [replacement, others.join(','), replacementReason.trim()].join('|') :
        action === 'VerifyRfc' ? [kind, risk, 'EvidenceChecked', ...(primary ? [primary, others.join(',')] : [])].join('|') :
        action === 'ReturnRfc' ? reason.trim() : 'Corrected evidence submitted';
      const saved = await service.reviewRfc(props.id, version, action, text, op);
      const receipt = await waitForReviewResult(service, saved);
      setError(receipt.state === 'Rejected' || receipt.state === 'Stale');
      setFeedback(receipt.state === 'Pending' ? 'Saved for processing. Refresh to confirm the result.' : receipt.message);
      if (receipt.state === 'Applied') setReason('');
      await props.refresh();
    } catch (e) {
      setError(true);
      setFeedback(e instanceof Error ? e.message : 'Refresh to confirm the review status.');
    } finally { setBusy(false); }
  };
  if (raw && !review) return <MessageBar messageBarType={MessageBarType.error}>Review unavailable. Contact Governance.</MessageBar>;
  return <section aria-label="Change completeness review" style={{ marginBottom: 16 }}>
    <h3>Governance review</h3>
    {feedback && <MessageBar messageBarType={error ? MessageBarType.error : MessageBarType.info}>{feedback}</MessageBar>}
    {returned && <MessageBar messageBarType={MessageBarType.warning}>Returned for correction. {review?.correction}</MessageBar>}
    {review?.state === 'ResubmitRfc' && <p>Corrections submitted for a fresh completeness review.</p>}
    {review?.state === 'VerifyRfc' && <p>Completeness confirmed {new Date(review.recordedAt).toLocaleString()}.
      {' '}{review.classification} change · {review.risk} risk. {reviewPeriod(review)} Implementation still requires authorisation.</p>}
    {governance && props.primary && props.canCorrect && <details>
      <summary>Correct the primary subsidiary</summary>
      <p>This issues a replacement reference and restarts concurrence. The previous number remains in the register.</p>
      <RfcSubsidiaries service={service} primary={replacement} others={others}
        onChange={(code, affected) => { setReplacement(code); setOthers(affected); }} />
      <TextField label="Reason for correction (visible to requester)" required maxLength={500}
        value={replacementReason} onChange={(_,text) => setReplacementReason(text || '')} />
      <DefaultButton text="Issue replacement and restart review"
        disabled={disabled || !replacement || replacement === props.primary || !replacementReason.trim() || replacementReason.indexOf('|') >= 0}
        onClick={() => { submit('CorrectRfcReference').catch(() => setError(true)); }} />
    </details>}
    {governance && !returned && <>
      {review?.state !== 'VerifyRfc' && <>
        {!props.primary && <RfcSubsidiaries service={service} primary={primary} others={others}
          onChange={(code, affected) => { setPrimary(code); setOthers(affected); }} />}
        <Dropdown label="Confirm change classification" selectedKey={kind}
          options={['Standard', 'Normal', 'Emergency'].map(key => ({ key, text: key }))}
          onChange={(_, option) => setKind(option?.text)} />
        <Dropdown label="Confirm risk rating" selectedKey={risk}
          options={['Low', 'Medium', 'High', 'Critical'].map(key => ({ key, text: key }))}
          onChange={(_, option) => setRisk(option?.text)} />
        {conflict && <MessageBar>Standard changes must be low risk. Check the classification and catalogue.</MessageBar>}
        <p>Confirm all four checks above and ensure all applicable evidence is available to reviewers. This starts review only.</p>
        <PrimaryButton disabled={disabled || !props.checked || !kind || !risk || conflict}
          onClick={() => { submit('VerifyRfc').catch(() => setError(true)); }}>Confirm completeness</PrimaryButton>
      </>}
      <TextField label="Corrections needed (visible to the requester)" multiline maxLength={1000}
        value={reason} onChange={(_, value) => setReason(value || '')} />
      <DefaultButton disabled={disabled || !reason.trim()} onClick={() => { submit('ReturnRfc').catch(() => setError(true)); }}>Return for correction</DefaultButton>
    </>}
    {!governance && returned && <>
      <p>Attach the corrected documents below. Wait for the uploads to finish before resubmitting.</p>
      <PrimaryButton disabled={disabled || props.awaitingAttachment} onClick={() => { submit('ResubmitRfc').catch(() => setError(true)); }}>Resubmit for review</PrimaryButton>
    </>}
  </section>;
}

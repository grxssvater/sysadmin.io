import * as React from 'react';
import { DefaultButton, MessageBar, PrimaryButton } from '@fluentui/react';
import { ChangeRequestDetails } from '../domain/changeRequest';
import { readWordDraft } from '../domain/rfcWord';

export default function RfcWordImport({apply}: {apply: (draft: Partial<ChangeRequestDetails>) => void}): React.ReactElement {
  const [draft,setDraft] = React.useState<Partial<ChangeRequestDetails>>();
  const [busy,setBusy] = React.useState(false);
  const [error,setError] = React.useState('');
  const load = async (file: File): Promise<void> => {
    setBusy(true);
    setError('');
    setDraft(undefined);
    try { setDraft(await readWordDraft(file)); }
    catch (e) { setError(e instanceof Error ? e.message : 'Could not read this Word document.'); }
    finally { setBusy(false); }
  };
  return <details style={{marginBottom:16}}>
    <summary>Import details from a Word change form</summary>
    <p>Review the fields below before replacing their current values. Select people and subsidiaries separately and attach supporting files before submitting.</p>
    <input type="file" accept=".docx" aria-label="Word change form" disabled={busy}
      onChange={event => {
        const file = event.target.files?.[0];
        event.target.value = '';
        if (file) load(file).catch(() => setError('Import failed.'));
      }} />
    {error && <MessageBar>{error}</MessageBar>}
    {draft && <>
      <dl>{Object.keys(draft).map(key => <div key={key}>
        <dt><strong>{key.replace(/([A-Z])/g,' $1')}</strong></dt>
        <dd style={{whiteSpace:'pre-wrap'}}>{String(draft[key as keyof ChangeRequestDetails])}</dd>
      </div>)}</dl>
      <PrimaryButton text="Apply reviewed details" onClick={() => { apply(draft); setDraft(undefined); }} />
      <DefaultButton text="Discard" onClick={() => setDraft(undefined)} />
    </>}
  </details>;
}

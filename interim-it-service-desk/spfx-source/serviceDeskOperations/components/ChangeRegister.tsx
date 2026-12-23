import * as React from 'react';
import { Guid } from '@microsoft/sp-core-library';
import { TextField, DefaultButton, Dropdown, MessageBar, SearchBox, Spinner } from '@fluentui/react';
import { AgentTicket, TicketService } from '../../serviceDesk/domain/tickets';
import { waitForReviewResult } from '../../serviceDesk/domain/rfcReview';
import { registerCsv, registerRow } from '../../serviceDesk/domain/changeRegister';
import { downloadBinaryFile } from '../../serviceDesk/domain/changeRequestExport';
import { utf8ToBytes } from '../../serviceDesk/domain/zipBuilder';
import ChangeRequestSummary from '../../serviceDesk/components/ChangeRequestSummary';

function PostReview({service, item, refresh}: {service: TicketService; item: AgentTicket; refresh: () => void}): React.ReactElement {
  const [summary, setSummary] = React.useState('');
  const [message, setMessage] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const save = async (): Promise<void> => {
    if (!service.reviewRfc || busy || !summary.trim()) return;
    setBusy(true);
    try {
      const op = Guid.newGuid().toString();
      setMessage('Saving review. Wait for confirmation before continuing.');
      const saved = await service.reviewRfc(item.id,item.version,'RecordRfcPir',summary.trim(),op);
      const receipt = await waitForReviewResult(service, saved);
      if (receipt.state === 'Applied') refresh();
      else setMessage(receipt.message || 'Refresh to verify the result.');
    } catch { setMessage('Unable to verify this review. Refresh before retrying.'); }
    finally { setBusy(false); }
  };
  return <section>
    <p><strong>Implementation notes</strong> {item.resolutionNotes}</p>
    <TextField label="Post-implementation review" required multiline maxLength={2000} value={summary}
      description="Confirm independent validation and record the outcome, rollback or emergency justification and lessons learned. The requester can read this."
      onChange={(_,value) => setSummary(value || '')} />
    <DefaultButton text="Confirm review" disabled={busy || !summary.trim() || !item.version || item.isOwnRequest || item.isAssignedToMe}
      onClick={() => { save().catch(() => setMessage('Refresh to check the review.')); }} />
    {message && <MessageBar>{message}</MessageBar>}
  </section>;
}

export default function ChangeRegister({ service }: { service: TicketService }): React.ReactElement {
  const [items, setItems] = React.useState<AgentTicket[]>();
  const [error, setError] = React.useState(false);
  const [revision, setRevision] = React.useState(0);
  const [selected, setSelected] = React.useState<number>();
  const [filters, setFilters] = React.useState<Record<string,string>>({});
  const [query, setQuery] = React.useState('');
  React.useEffect(() => {
    let live = true;
    setItems(undefined);
    setError(false);
    const load = service.getChangeRegister?.() || Promise.reject(new Error('Register unavailable'));
    load.then(rows => { if (live) setItems(rows); }).catch(() => { if (live) setError(true); });
    return () => { live = false; };
  }, [service, revision]);
  const rows = React.useMemo(() => (items || []).map(item => ({ item, row: registerRow(item) })), [items]);
  const values = (row: Record<string,string>, key: string): string[] => key === 'Affected' ? row[key].split(', ') : [row[key]];
  const filtered = rows.filter(({row}) =>
    Object.keys(filters).every(key => !filters[key] || values(row,key).indexOf(filters[key]) >= 0) &&
    Object.keys(row).some(key => row[key].toLowerCase().indexOf(query.trim().toLowerCase()) >= 0));
  const active = filtered.find(entry => entry.item.id === selected);
  const cell = { padding: '10px 12px', borderBottom: '1px solid #d3d3d3', textAlign: 'left' as const };
  return <section aria-label="Change Register" style={{padding:16}}>
    <h2>Change Register</h2>
    <div style={{display:'flex',gap:10,flexWrap:'wrap',alignItems:'end'}}>
      <SearchBox placeholder="Search changes" ariaLabel="Search changes" value={query} onChange={(_, value) => setQuery(value || '')} />
      {['Primary','Affected','Year','Type','Risk','Stage','Status','Outcome'].map(key => {
        const options = new Set<string>();
        rows.forEach(({row}) => values(row,key).forEach(value => { if (value) options.add(value); }));
        return <Dropdown key={key} label={key} selectedKey={filters[key] || ''} styles={{root:{minWidth:110}}}
          options={['', ...Array.from(options).sort()].map(value => ({key:value,text:value || 'All'}))}
          onChange={(_, option) => setFilters({...filters,[key]:String(option?.key || '')})} />;
      })}
      <DefaultButton text="Refresh" onClick={() => setRevision(revision+1)} />
      <DefaultButton text="Export CSV" disabled={!filtered.length} onClick={() =>
        downloadBinaryFile('Change-Register.csv',utf8ToBytes(registerCsv(filtered.map(entry => entry.row))),'text/csv;charset=utf-8')} />
    </div>
    {error ? <MessageBar>Unable to load the register. Check permissions and refresh.</MessageBar> : !items ? <Spinner /> : <>
      <p>{filtered.length} changes</p>
      {active?.row.ReviewDue && <MessageBar>
        Emergency targets (WAT) · Documentation {active.row.DocumentationDue} · Retrospective {active.row.RetrospectiveDue} · Formal review {active.row.ReviewDue}
      </MessageBar>}
      {active && <><DefaultButton text="Close record" onClick={() => setSelected(undefined)} /><ChangeRequestSummary {...active.item} />
        {active.item.changeWorkflowStage === 'PIRPending' && <PostReview key={active.item.id} item={active.item} service={service} refresh={() => setRevision(revision+1)} />}</>}
      <div style={{overflowX:'auto'}}>
        <table style={{borderCollapse:'collapse',width:'100%'}}>
          <thead><tr>{['Reference','Primary','Change','Risk','Stage','Status','Outstanding'].map(key => <th key={key} style={cell}>{key}</th>)}</tr></thead>
          <tbody>{filtered.map(({item,row}) => <tr key={item.id}><td style={cell}>
            <DefaultButton text={row.Reference === 'Pending' ? row.Ticket : row.Reference} onClick={() => setSelected(item.id)} />
          </td>{['Primary','Change','Risk','Stage','Status','Outstanding'].map(key => <td key={key} style={cell}>{row[key] || '—'}</td>)}</tr>)}</tbody>
        </table>
      </div>
    </>}
  </section>;
}

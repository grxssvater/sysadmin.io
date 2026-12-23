import * as React from 'react';
import { Dropdown, MessageBar } from '@fluentui/react';
import { TicketService } from '../domain/tickets';

export default function RfcSubsidiaries(props: {
  service: TicketService;
  primary?: string;
  others?: string[];
  onChange: (code: string, others: string[]) => void;
}): React.ReactElement {
  const [entries, setEntries] = React.useState<{key: string; text: string}[]>();
  React.useEffect(() => {
    let live = true;
    const list = props.service.getRfcSubsidiaries?.() || Promise.resolve([]);
    list.then(rows => { if (live) setEntries(rows); }).catch(() => { if (live) setEntries([]); });
    return () => { live = false; };
  }, [props.service]);
  const primary = props.primary || '';
  const others = props.others || [];
  return <div>
    {entries && !entries.length && <MessageBar>No active subsidiaries available. Governance must confirm the subsidiary before approval.</MessageBar>}
    <Dropdown label="Primary subsidiary" selectedKey={primary} disabled={!entries}
      options={[{key: '', text: 'To be confirmed by Governance'}, ...(entries || [])]}
      onChange={(_, option) => {
        if (option) props.onChange(String(option.key), others.filter(code => code !== option.key));
      }} />
    <Dropdown label="Other affected subsidiaries" multiSelect selectedKeys={others}
      options={(entries || []).filter(row => row.key !== primary)}
      onChange={(_, option) => {
        if (option) props.onChange(primary, option.selected ? [...others, String(option.key)] : others.filter(code => code !== option.key));
      }} />
  </div>;
}

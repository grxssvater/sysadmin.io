import * as React from 'react';
import { Label, NormalPeoplePicker } from '@fluentui/react';
import { DirectoryUser, TicketService } from '../domain/tickets';

export default function RfcPeople(props: {
  label: string;
  service: TicketService;
  people?: DirectoryUser[];
  onChange: (users: DirectoryUser[]) => void;
  multiple?: boolean;
  error?: string;
  optional?: boolean;
}): React.ReactElement {
  const persona = (user: DirectoryUser): { key: string; text: string; secondaryText: string; user: DirectoryUser } =>
    ({ key: user.key, text: user.name, secondaryText: user.email, user });
  return <div>
    <Label required={!props.optional}>{props.label}</Label>
    <NormalPeoplePicker
      inputProps={{ 'aria-label': props.label, placeholder: 'Search by name or email' }}
      itemLimit={props.multiple ? undefined : 1}
      selectedItems={(props.people || []).map(persona)}
      resolveDelay={300}
      onResolveSuggestions={async query => {
        if (query.trim().length < 2) return [];
        const users = await props.service.searchUsers(query.trim());
        return users.filter(u => u.key && u.email && !(props.people || []).some(p =>
          p.email.toLowerCase() === u.email.toLowerCase())).map(persona);
      }}
      onChange={items => props.onChange((items || []).map(item => (item as ReturnType<typeof persona>).user).filter(Boolean))}
    />
    {props.error && <span role="alert">{props.error}</span>}
  </div>;
}

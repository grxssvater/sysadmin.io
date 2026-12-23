import * as React from 'react';
import { useState, useEffect, useRef } from 'react';
import {
  NormalPeoplePicker,
  IBasePickerSuggestionsProps,
  IPersonaProps,
  Label
} from '@fluentui/react';
import { DirectoryUser, TicketService } from '../domain/tickets';
import styles from './ServiceDesk.module.scss';

export interface IDirectoryPersona extends IPersonaProps {
  directoryUser?: DirectoryUser;
}

export interface PeoplePickerFieldProps {
  label: string;
  required?: boolean;
  description?: string;
  placeholder?: string;
  errorMessage?: string;
  disabled?: boolean;
  value?: string;
  service: Pick<TicketService, 'searchUsers'>;
  onChange: (user?: DirectoryUser) => void;
  ariaLabel?: string;
  allowCustomEmail?: boolean;
}

function parseInitialValue(val: string): IDirectoryPersona | undefined {
  const clean = (val || '').trim().slice(0, 300);
  if (!clean) return undefined;
  // Bounded safe regex pattern preventing polynomial ReDoS (CWE-1333)
  const match = clean.match(/^([^<]{1,160})\s*<([^\s@>]+@[^\s@>]+\.[^\s@>]+)>$/);
  if (match) {
    const name = match[1].trim();
    const email = match[2].trim().toLowerCase();
    return {
      key: email,
      text: name,
      secondaryText: email,
      directoryUser: { key: email, name, email }
    };
  }
  return {
    key: clean.toLowerCase(),
    text: clean,
    secondaryText: clean.includes('@') ? clean.toLowerCase() : undefined,
    directoryUser: { key: clean.toLowerCase(), name: clean, email: clean.toLowerCase() }
  };
}

export const PeoplePickerField: React.FC<PeoplePickerFieldProps> = ({
  label,
  required,
  description,
  placeholder,
  errorMessage,
  disabled,
  value,
  service,
  onChange,
  ariaLabel,
  allowCustomEmail = true
}) => {
  const [selectedItems, setSelectedItems] = useState<IDirectoryPersona[]>(() => {
    const initial = parseInitialValue(value || '');
    return initial ? [initial] : [];
  });

  const timerRef = useRef<number | undefined>(undefined);

  useEffect(() => {
    if (!value) {
      setSelectedItems([]);
      return;
    }
    if (selectedItems.length > 0) {
      const current = selectedItems[0];
      const email = current.directoryUser?.email || current.secondaryText || current.text;
      const formatted = `${current.text} <${email}>`;
      if (value === email || value === formatted || value === current.text) {
        return;
      }
    }
    const parsed = parseInitialValue(value);
    setSelectedItems(parsed ? [parsed] : []);
  }, [value]);

  useEffect(() => {
    return () => {
      if (timerRef.current) {
        window.clearTimeout(timerRef.current);
      }
    };
  }, []);

  const onResolveSuggestions = (filterText: string): Promise<IDirectoryPersona[]> => {
    const query = (filterText || '').trim();
    if (query.length < 2) {
      return Promise.resolve([]);
    }

    return new Promise<IDirectoryPersona[]>((resolve) => {
      if (timerRef.current) {
        window.clearTimeout(timerRef.current);
      }
      timerRef.current = window.setTimeout(async () => {
        try {
          const users = await service.searchUsers(query);
          const personas: IDirectoryPersona[] = users.map(u => ({
            key: u.key || u.email,
            text: u.name,
            secondaryText: u.email,
            tertiaryText: [u.title, u.department].filter(Boolean).join(' · '),
            directoryUser: u
          }));

          if (allowCustomEmail && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(query)) {
            const email = query.toLowerCase();
            if (!personas.some(p => (p.secondaryText || p.text || '').toLowerCase() === email)) {
              personas.push({
                key: email,
                text: email,
                secondaryText: 'Custom email address',
                directoryUser: { key: email, name: email, email }
              });
            }
          }

          resolve(personas);
        } catch {
          resolve([]);
        }
      }, 250);
    });
  };

  const onItemsChange = (items?: IPersonaProps[]): void => {
    const current = (items || []) as IDirectoryPersona[];
    setSelectedItems(current);
    if (current.length === 0) {
      onChange(undefined);
    } else {
      const item = current[0];
      if (item.directoryUser && item.directoryUser.email) {
        onChange(item.directoryUser);
      } else {
        const email = (item.secondaryText || item.text || '').trim().toLowerCase();
        onChange({
          key: String(item.key || email),
          name: (item.text || email).trim(),
          email
        });
      }
    }
  };

  const suggestionProps: IBasePickerSuggestionsProps = {
    suggestionsHeaderText: 'Suggested directory contacts',
    noResultsFoundText: 'No matching people found in directory',
    loadingText: 'Searching directory…'
  };

  return (
    <div className={styles.peoplePickerFieldContainer}>
      <Label required={required}>{label}</Label>
      <div className={errorMessage ? styles.peoplePickerErrorWrapper : undefined}>
        <NormalPeoplePicker
          onResolveSuggestions={onResolveSuggestions}
          getTextFromItem={(persona: IPersonaProps) => persona.text || ''}
          pickerSuggestionsProps={suggestionProps}
          selectedItems={selectedItems}
          onChange={onItemsChange}
          itemLimit={1}
          disabled={disabled}
          inputProps={{
            placeholder: selectedItems.length > 0 ? '' : (placeholder || 'Type name or email…'),
            'aria-label': ariaLabel || label
          }}
        />
      </div>
      {description && !errorMessage && (
        <span style={{ display: 'block', fontSize: 12, color: 'var(--desk-secondary, #5a6a85)', marginTop: 4 }}>
          {description}
        </span>
      )}
      {errorMessage && (
        <span style={{ display: 'block', fontSize: 12, color: '#a4262c', fontWeight: 600, marginTop: 4 }}>
          {errorMessage}
        </span>
      )}
    </div>
  );
};

export default PeoplePickerField;

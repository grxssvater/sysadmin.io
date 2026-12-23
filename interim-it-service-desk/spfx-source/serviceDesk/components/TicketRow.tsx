import * as React from 'react';
import { DefaultButton } from '@fluentui/react';
import styles from './ServiceDesk.module.scss';

interface TicketRowProps {
  title: string;
  expanded: boolean;
  onToggle: () => void;
  summary: React.ReactNode;
  closeDisabled?: boolean;
  children?: React.ReactNode;
}

export default function TicketRow({ title, expanded, onToggle, summary, closeDisabled, children }: TicketRowProps): React.ReactElement {
  const id = React.useId();
  const trigger = React.useRef<HTMLButtonElement>();
  return <li className={`${styles.ticketRow} ${expanded ? styles.ticketRowExpanded : ''}`}>
    <div className={styles.ticketCardHeader}>
      <button ref={node => { trigger.current = node || undefined; }} id={id} type="button" className={styles.requestLink}
        aria-expanded={expanded} aria-controls={expanded ? `${id}-details` : undefined} onClick={onToggle}>
        {title}
      </button>
      <div className={styles.ticketMetaSummary}>{summary}</div>
    </div>
    {expanded && <section id={`${id}-details`} className={styles.requestDetail} aria-labelledby={id}>
      {children}
      <div className={styles.closeDetailsBar}>
        <DefaultButton text="Close details" disabled={closeDisabled} onClick={() => { trigger.current?.focus(); onToggle(); }} />
      </div>
    </section>}
  </li>;
}

import * as React from 'react';
import { DefaultButton, Icon, PrimaryButton } from '@fluentui/react';
import { IDeflectionItem, findMatchingDeflection } from '../domain/ticketDeflection';

export { IDeflectionItem, DEFLECTION_KNOWLEDGE_BASE, findMatchingDeflection } from '../domain/ticketDeflection';

export interface ITicketDeflectionProps {
  subject: string;
  description: string;
  onDeflect: (item: IDeflectionItem) => void;
}

export default function TicketDeflection({
  subject,
  description,
  onDeflect
}: ITicketDeflectionProps): React.ReactElement | null {
  const matched = React.useMemo(() => {
    return findMatchingDeflection(subject, description);
  }, [subject, description]);

  if (!matched) return null;

  return (
    <div
      style={{
        margin: '12px 0 16px',
        padding: '16px 20px',
        background: 'linear-gradient(135deg, #f0f4f9 0%, #ffffff 100%)',
        border: '1.5px solid #003893',
        borderRadius: 12,
        boxShadow: '0 4px 14px rgba(0, 56, 147, 0.08)',
        animation: 'fadeIn 0.25s ease-in-out'
      }}
      role="region"
      aria-label="Suggested Instant Solution"
    >
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 10 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <div style={{
            width: 32,
            height: 32,
            borderRadius: '50%',
            backgroundColor: '#003893',
            color: '#ffffff',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            fontSize: 16
          }}>
            <Icon iconName={matched.iconName} />
          </div>
          <div>
            <span style={{
              display: 'inline-block',
              fontSize: 11,
              fontWeight: 700,
              textTransform: 'uppercase',
              letterSpacing: '0.5px',
              color: '#f05a00',
              marginBottom: 2
            }}>
              💡 Instant Solution Available · {matched.category}
            </span>
            <h4 style={{ margin: 0, fontSize: 15, fontWeight: 700, color: '#003893', lineHeight: 1.3 }}>
              {matched.title}
            </h4>
          </div>
        </div>
      </div>

      <p style={{ margin: '0 0 10px', fontSize: 13, color: '#323130', lineHeight: 1.5 }}>
        {matched.summary}
      </p>

      <div style={{
        padding: '10px 14px',
        backgroundColor: '#ffffff',
        border: '1px solid #e1dfdd',
        borderRadius: 8,
        marginBottom: 12
      }}>
        <strong style={{ fontSize: 12, color: '#605e5c', textTransform: 'uppercase', letterSpacing: '0.4px', display: 'block', marginBottom: 6 }}>
          Recommended Steps:
        </strong>
        <ol style={{ margin: 0, paddingLeft: 18, fontSize: 13, color: '#323130', lineHeight: 1.6 }}>
          {matched.steps.map((step, idx) => (
            <li key={idx} style={{ marginBottom: 4 }}>{step}</li>
          ))}
        </ol>
      </div>

      <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between', gap: 10 }}>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10 }}>
          {matched.actionLink && (
            <DefaultButton
              text={matched.actionLink.text}
              href={matched.actionLink.url}
              target="_blank"
              rel="noopener noreferrer"
              styles={{
                root: {
                  borderColor: '#003893',
                  color: '#003893',
                  fontWeight: 600,
                  borderRadius: '9999px'
                },
                rootHovered: {
                  backgroundColor: '#eff6fc',
                  color: '#002868',
                  borderColor: '#002868'
                }
              }}
            />
          )}
          <PrimaryButton
            text="✓ This Solved My Issue! (No Ticket Needed)"
            onClick={() => onDeflect(matched)}
            styles={{
              root: {
                backgroundColor: '#107c10',
                borderColor: '#107c10',
                color: '#ffffff',
                fontWeight: 600,
                borderRadius: '9999px'
              },
              rootHovered: {
                backgroundColor: '#0b5a0b',
                borderColor: '#0b5a0b',
                color: '#ffffff'
              }
            }}
          />
        </div>
        <span style={{ fontSize: 12, color: '#605e5c', fontStyle: 'italic' }}>
          Still need help? Continue filling your request below.
        </span>
      </div>
    </div>
  );
}

import * as React from 'react';
import { M365Details } from '../domain/tickets';

export default function M365Summary({ m365ServiceAffected, otherM365Service, m365WhenStarted, m365ErrorMessage }: M365Details): React.ReactElement | undefined {
  if (!m365ServiceAffected) return undefined;
  const serviceDisplay = m365ServiceAffected === 'Other' && otherM365Service ? `Other: ${otherM365Service}` : m365ServiceAffected;
  return (
    <dl aria-label="Email and Microsoft 365 details">
      <dt>Service affected</dt><dd>{serviceDisplay}</dd>
      {m365WhenStarted && <><dt>When it started</dt><dd>{m365WhenStarted}</dd></>}
      {m365ErrorMessage && <><dt>Error message / code</dt><dd>{m365ErrorMessage}</dd></>}
    </dl>
  );
}

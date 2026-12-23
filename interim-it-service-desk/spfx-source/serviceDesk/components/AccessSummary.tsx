import * as React from 'react';
import { AccessDetails } from '../domain/tickets';

export default function AccessSummary({ accessSystem, accessLevel, accessDuration, accessEndDate, accessJustification, accessSystemOwner }: AccessDetails): React.ReactElement | undefined {
  if (!accessSystem) return undefined;
  const durationDisplay = accessDuration === 'Temporary' && accessEndDate ? `Temporary (until ${accessEndDate})` : accessDuration;
  return (
    <dl aria-label="Access request details">
      <dt>Target system</dt><dd>{accessSystem}</dd>
      {accessLevel && <><dt>Access level</dt><dd>{accessLevel}</dd></>}
      {durationDisplay && <><dt>Duration</dt><dd>{durationDisplay}</dd></>}
      {accessJustification && <><dt>Business justification</dt><dd>{accessJustification}</dd></>}
      {accessSystemOwner && <><dt>System owner</dt><dd>{accessSystemOwner}</dd></>}
    </dl>
  );
}

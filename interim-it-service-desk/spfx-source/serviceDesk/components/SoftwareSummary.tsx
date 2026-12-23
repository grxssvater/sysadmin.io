import * as React from 'react';
import { SoftwareDetails } from '../domain/tickets';

export default function SoftwareSummary({ softwareApplication, otherSoftware, softwareVersion, softwareError, licenceNeeded }: SoftwareDetails): React.ReactElement | undefined {
  if (!softwareApplication) return undefined;
  const appDisplay = softwareApplication === 'Other' && otherSoftware ? `Other: ${otherSoftware}` : softwareApplication;
  return (
    <dl aria-label="Software details">
      <dt>Application</dt><dd>{appDisplay}</dd>
      {softwareVersion && <><dt>Version</dt><dd>{softwareVersion}</dd></>}
      {licenceNeeded && <><dt>Commercial licence needed</dt><dd>{licenceNeeded}</dd></>}
      {softwareError && <><dt>Error message</dt><dd>{softwareError}</dd></>}
    </dl>
  );
}

import * as React from 'react';
import { NetworkDetails } from '../domain/tickets';

export default function NetworkSummary({ networkLocation, networkDevice, networkError, networkUsersAffected }: NetworkDetails): React.ReactElement | undefined {
  if (!networkLocation) return undefined;
  return (
    <dl aria-label="Network and connectivity details">
      <dt>Location</dt><dd>{networkLocation}</dd>
      {networkDevice && <><dt>Device / service</dt><dd>{networkDevice}</dd></>}
      {networkUsersAffected && <><dt>Users affected</dt><dd>{networkUsersAffected}</dd></>}
      {networkError && <><dt>Error message</dt><dd>{networkError}</dd></>}
    </dl>
  );
}

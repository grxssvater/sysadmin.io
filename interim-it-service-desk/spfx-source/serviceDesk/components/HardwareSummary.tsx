import * as React from 'react';
import { HardwareDetails } from '../domain/tickets';

export default function HardwareSummary({ deviceType, assetTag, hardwareError, hardwareRequestType }: HardwareDetails): React.ReactElement | null {
  if (!deviceType) return null;
  const detailLabel = hardwareRequestType === 'Procurement' || (hardwareError || '').trim() === 'Asset Procurement Request'
    ? 'Request type' : 'Error message';
  return <dl aria-label="Hardware details">
    <dt>Device type</dt><dd>{deviceType}</dd>
    {assetTag && <><dt>Asset tag</dt><dd>{assetTag}</dd></>}
    {hardwareError && <><dt>{detailLabel}</dt><dd>{hardwareError}</dd></>}
  </dl>;
}

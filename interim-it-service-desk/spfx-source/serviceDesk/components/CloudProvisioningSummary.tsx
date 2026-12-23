import * as React from 'react';
import {
  CloudProvisioningDetails,
  parseCloudProvisioningFromDescription,
  cloudProviders,
  getResourceTypesForProvider,
  infrastructureDisciplines,
  getDisciplineForResourceType,
  CLOUD_INFRASTRUCTURE_APPROVER_EMAIL,
  WORKLOAD_ENGINEERS_BY_DISCIPLINE
} from '../domain/cloudProvisioning';

export interface ICloudProvisioningSummaryProps extends CloudProvisioningDetails {
  description?: string;
}

export default function CloudProvisioningSummary(props: ICloudProvisioningSummaryProps): React.ReactElement | undefined {
  const details = props.cloudProvider
    ? props
    : parseCloudProvisioningFromDescription(props.description || '');

  if (!details || (!details.cloudProvider && !details.cloudResourceType)) return undefined;

  const providerOpt = cloudProviders.find(p => p.key === details.cloudProvider);
  const providerLabel = providerOpt ? providerOpt.text : details.cloudProvider;

  const resourceTypes = getResourceTypesForProvider(details.cloudProvider);
  const resourceOpt = resourceTypes.find(r => r.key === details.cloudResourceType);
  const resourceLabel = resourceOpt ? resourceOpt.text : details.cloudResourceType;

  const disciplineKey = details.discipline || getDisciplineForResourceType(details.cloudProvider, details.cloudResourceType, details.cloudResourceAction);
  const disciplineOpt = infrastructureDisciplines.find(d => d.key === disciplineKey);

  return (
    <dl aria-label="Cloud provisioning details">
      {details.cloudResourceAction && (
        <>
          <dt>Request Type / Resource Action</dt>
          <dd>
            <span
              style={{
                display: 'inline-block',
                padding: '2px 8px',
                borderRadius: '4px',
                fontSize: '12px',
                fontWeight: 600,
                backgroundColor: details.cloudResourceAction === 'DecommissionResource' ? '#ffe4e6' : details.cloudResourceAction === 'ModifyResource' ? '#fef3c7' : (details.cloudResourceAction === 'DatabaseQuery' ? '#fef3e6' : '#ecfdf5'),
                color: details.cloudResourceAction === 'DecommissionResource' ? '#9f1239' : details.cloudResourceAction === 'ModifyResource' ? '#92400e' : (details.cloudResourceAction === 'DatabaseQuery' ? '#b45309' : '#065f46'),
                border: details.cloudResourceAction === 'DecommissionResource' ? '1px solid #f43f5e40' : details.cloudResourceAction === 'ModifyResource' ? '1px solid #f59e0b40' : (details.cloudResourceAction === 'DatabaseQuery' ? '1px solid #b4530940' : '1px solid #10b98140')
              }}
            >
              {details.cloudResourceAction === 'DecommissionResource'
                ? 'Decommission / Terminate Resource'
                : details.cloudResourceAction === 'ModifyResource'
                ? 'Modify Existing Resource'
                : details.cloudResourceAction === 'DatabaseQuery'
                ? 'Database Query / Data Extraction (DBA)'
                : 'New Resource (Spin Up)'}
            </span>
          </dd>
        </>
      )}
      {details.existingResourceName && (
        <>
          <dt>Existing Resource Identifier</dt>
          <dd><code>{details.existingResourceName}</code></dd>
        </>
      )}
      {details.priorTicketRef && (
        <>
          <dt>Prior Ticket Reference (Lineage)</dt>
          <dd><code>{details.priorTicketRef}</code></dd>
        </>
      )}
      {details.sourceResourceId && (
        <>
          <dt>Source Resource ID</dt>
          <dd><code>{details.sourceResourceId}</code></dd>
        </>
      )}
      {disciplineOpt && (
        <>
          <dt>Owning Discipline</dt>
          <dd>
            <span
              style={{
                display: 'inline-block',
                padding: '2px 8px',
                borderRadius: '4px',
                fontSize: '12px',
                fontWeight: 600,
                backgroundColor: disciplineOpt.badgeBg,
                color: disciplineOpt.badgeColor,
                border: `1px solid ${disciplineOpt.badgeColor}40`
              }}
            >
              {disciplineOpt.text}
            </span>
          </dd>
        </>
      )}
      {providerLabel && <><dt>Cloud Provider</dt><dd>{providerLabel}</dd></>}
      {resourceLabel && <><dt>Resource Type</dt><dd>{resourceLabel}</dd></>}
      {details.cloudOtherResource && <><dt>Other Resource Details</dt><dd>{details.cloudOtherResource}</dd></>}
      {details.cloudEnvironment && <><dt>Environment</dt><dd>{details.cloudEnvironment}</dd></>}
      {details.cloudSpecs && <><dt>Specifications</dt><dd>{details.cloudSpecs}</dd></>}
      {details.cloudProjectCostCenter && <><dt>Project / Cost Center</dt><dd>{details.cloudProjectCostCenter}</dd></>}
      {details.cloudDuration && (
        <>
          <dt>Workload Duration</dt>
          <dd>
            {details.cloudDuration}
            {details.cloudDurationNotes ? ` (${details.cloudDurationNotes})` : ''}
          </dd>
        </>
      )}
      <dt>Authorizing Approver</dt>
      <dd>{details.cloudApproverEmail || CLOUD_INFRASTRUCTURE_APPROVER_EMAIL}</dd>
      {disciplineKey && WORKLOAD_ENGINEERS_BY_DISCIPLINE[disciplineKey] && (
        <>
          <dt>Workload Engineer</dt>
          <dd>{WORKLOAD_ENGINEERS_BY_DISCIPLINE[disciplineKey].leadName} ({WORKLOAD_ENGINEERS_BY_DISCIPLINE[disciplineKey].leadEmail})</dd>
        </>
      )}
      {details.cloudJustification && <><dt>Technical Justification</dt><dd>{details.cloudJustification}</dd></>}
    </dl>
  );
}

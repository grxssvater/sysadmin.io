import * as React from 'react';
import { DataHandlingDetails } from '../domain/dataHandling';

export default function DataHandlingSummary({ details }: { details: DataHandlingDetails }): React.ReactElement {
  return (
    <div style={{ display: 'grid', gap: 10, padding: 12, background: '#f8fafc', border: '1px solid #cbd5e1', borderRadius: 6, fontSize: 13 }}>
      <div style={{ fontWeight: 700, color: '#003366' }}>Production Data Handling Authorisation (CSTL-IT GOV-FRM v1.0)</div>
      <div><strong>Business Unit:</strong> {details.businessUnit}</div>
      <div><strong>System / App Owner:</strong> {details.systemOwnerName || details.systemOwnerEmail} ({details.systemOwnerEmail})</div>
      <div><strong>Data Owner / Custodian:</strong> {details.dataOwnerName || details.dataOwnerEmail} ({details.dataOwnerEmail})</div>
      <div><strong>Purpose:</strong> {details.purpose}</div>
      <div><strong>Justification:</strong> {details.businessJustification}</div>
      <div><strong>Activity:</strong> {details.activities.join(', ')}{details.otherActivity ? ` (${details.otherActivity})` : ''}</div>
      <div><strong>Source → Destination:</strong> {details.sourceSystem} → {details.destinationSystem || 'N/A'}</div>
      <div><strong>Database / Dataset:</strong> {details.databaseDataset} | <strong>Classification:</strong> {details.dataClassification}</div>
      <div><strong>Nature of Data:</strong> {details.dataNatures.join(', ')}{details.otherDataNature ? ` (${details.otherDataNature})` : ''}</div>
      <div><strong>Third-Party Involvement:</strong> {details.thirdPartyInvolved}{details.thirdPartyDetails ? ` (${details.thirdPartyDetails})` : ''}</div>
      <div><strong>Intended Recipients:</strong> {details.intendedRecipients}</div>
      <div><strong>Duration / Retention:</strong> {details.expectedDuration} / {details.expectedRetention}</div>
      <div><strong>Security Controls:</strong> Prod Necessary: {details.prodDataNecessary} · Masked Usable: {details.maskedDataUsable} · Restricted Access: {details.accessRestricted} · Encryption: {details.encryptionApplied} · Monitoring: {details.monitoringEstablished} · Disposal Defined: {details.disposalDefined}</div>
      {details.prodDataJustification && <div><strong>Prod Data Justification:</strong> {details.prodDataJustification}</div>}
      {details.maskedDataExplanation && <div><strong>Why Masked Data Cannot Be Used:</strong> {details.maskedDataExplanation}</div>}
      <div><strong>Risks &amp; Safeguards:</strong> {details.identifiedRisks}</div>
      {details.approvals && details.approvals.length > 0 && (
        <div style={{ marginTop: 4, borderTop: '1px solid #e2e8f0', paddingTop: 8 }}>
          <strong>4. Review &amp; Authorisation:</strong>
          {details.approvals.map(a => (
            <div key={a.role} style={{ fontSize: 12, marginTop: 4 }}>
              <strong>{a.role}</strong> ({a.approverName} / {a.approverEmail}): <span>{a.decision}</span>
              {a.conditions ? ` — Conditions: ${a.conditions}` : ''}
              {a.decidedAt ? ` (${new Date(a.decidedAt).toLocaleString()})` : ''}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

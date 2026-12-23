import * as React from 'react';
import { Checkbox, Dropdown, IDropdownOption, MessageBar, MessageBarType, TextField } from '@fluentui/react';
import PeoplePickerField from './PeoplePickerField';
import { TicketService } from '../domain/tickets';
import {
  DATA_CLASSIFICATIONS,
  DATA_HANDLING_ACTIVITIES,
  DATA_HANDLING_CISO,
  DATA_HANDLING_GCIO,
  DATA_NATURES,
  DataHandlingDetails
} from '../domain/dataHandling';

interface Props {
  service: Pick<TicketService, 'searchUsers'>;
  value: DataHandlingDetails;
  errors: Record<string, string>;
  onChange: (next: DataHandlingDetails) => void;
}

const YES_NO: IDropdownOption[] = [
  { key: 'Yes', text: 'Yes' },
  { key: 'No', text: 'No' }
];

export default function DataHandlingForm({ service, value, errors, onChange }: Props): React.ReactElement {
  const patch = (partial: Partial<DataHandlingDetails>): void => onChange({ ...value, ...partial });
  const toggleList = (field: 'activities' | 'dataNatures', item: string, checked?: boolean): void => {
    const current = value[field] || [];
    const next = checked
      ? (current.indexOf(item) >= 0 ? current : [...current, item])
      : current.filter(x => x !== item);
    patch({ [field]: next } as Partial<DataHandlingDetails>);
  };

  return (
    <div style={{ display: 'grid', gap: 16 }}>
      <MessageBar messageBarType={MessageBarType.info}>
        <strong>CSTL-IT GOV-FRM Production Data Handling Authorisation Form (v1.0):</strong> Requests require parallel concurrence from the System Owner and Data Owner, followed by CISO ({DATA_HANDLING_CISO.name}) and GCIO ({DATA_HANDLING_GCIO.name}) authorisation before DBA execution.
      </MessageBar>

      <section style={{ padding: 12, border: '1px solid #cbd5e1', borderRadius: 6, display: 'grid', gap: 10 }}>
        <h3 style={{ margin: 0, color: '#003366' }}>1. Request Details</h3>
        <TextField label="Requesting Business Unit / Department" required value={value.businessUnit} errorMessage={errors.businessUnit} onChange={(_, v) => patch({ businessUnit: v || '' })} />
        <PeoplePickerField
          label="Responsible System / Application Owner"
          required
          service={service}
          placeholder="Search directory by name or email..."
          value={value.systemOwnerEmail ? `${value.systemOwnerName || value.systemOwnerEmail} <${value.systemOwnerEmail}>` : ''}
          errorMessage={errors.systemOwnerEmail}
          onChange={user => patch({ systemOwnerName: user?.name || '', systemOwnerEmail: user?.email || '' })}
        />
        <PeoplePickerField
          label="Data Owner / Authorised Data Custodian"
          required
          service={service}
          placeholder="Search directory by name or email..."
          value={value.dataOwnerEmail ? `${value.dataOwnerName || value.dataOwnerEmail} <${value.dataOwnerEmail}>` : ''}
          errorMessage={errors.dataOwnerEmail}
          onChange={user => patch({ dataOwnerName: user?.name || '', dataOwnerEmail: user?.email || '' })}
        />
        <TextField label="Purpose of Request" required multiline rows={2} value={value.purpose} errorMessage={errors.purpose} onChange={(_, v) => patch({ purpose: v || '' })} />
        <TextField label="Business Justification" required multiline rows={2} value={value.businessJustification} errorMessage={errors.businessJustification} onChange={(_, v) => patch({ businessJustification: v || '' })} />
      </section>

      <section style={{ padding: 12, border: '1px solid #cbd5e1', borderRadius: 6, display: 'grid', gap: 10 }}>
        <h3 style={{ margin: 0, color: '#003366' }}>2. Data Handling Details</h3>
        <div>
          <div style={{ fontWeight: 600, marginBottom: 6 }}>Nature of Activity *</div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(190px, 1fr))', gap: 6 }}>
            {DATA_HANDLING_ACTIVITIES.map(act => (
              <Checkbox key={act} label={act} checked={value.activities.indexOf(act) >= 0} onChange={(_, c) => toggleList('activities', act, c)} />
            ))}
          </div>
          {errors.activities && <div style={{ color: '#a4262c', fontSize: 12, marginTop: 4 }}>{errors.activities}</div>}
          {value.activities.indexOf('Other') >= 0 && (
            <TextField label="Specify Other Activity" required value={value.otherActivity || ''} errorMessage={errors.otherActivity} onChange={(_, v) => patch({ otherActivity: v || '' })} />
          )}
        </div>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
          <TextField label="Source System / Environment" required value={value.sourceSystem} errorMessage={errors.sourceSystem} onChange={(_, v) => patch({ sourceSystem: v || '' })} />
          <TextField label="Destination System / Environment (if applicable)" value={value.destinationSystem} onChange={(_, v) => patch({ destinationSystem: v || '' })} />
        </div>
        <TextField label="Database / Dataset / Information Involved" required value={value.databaseDataset} errorMessage={errors.databaseDataset} onChange={(_, v) => patch({ databaseDataset: v || '' })} />
        <Dropdown label="Data Classification" required selectedKey={value.dataClassification} errorMessage={errors.dataClassification}
          options={DATA_CLASSIFICATIONS.map(c => ({ key: c, text: c }))}
          onChange={(_, opt) => patch({ dataClassification: String(opt?.key || '') })} />
        <div>
          <div style={{ fontWeight: 600, marginBottom: 6 }}>Nature of Data *</div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 12 }}>
            {DATA_NATURES.map(nat => (
              <Checkbox key={nat} label={nat} checked={value.dataNatures.indexOf(nat) >= 0} onChange={(_, c) => toggleList('dataNatures', nat, c)} />
            ))}
          </div>
          {errors.dataNatures && <div style={{ color: '#a4262c', fontSize: 12, marginTop: 4 }}>{errors.dataNatures}</div>}
          {value.dataNatures.indexOf('Other') >= 0 && (
            <TextField label="Specify Other Nature of Data" required value={value.otherDataNature || ''} errorMessage={errors.otherDataNature} onChange={(_, v) => patch({ otherDataNature: v || '' })} />
          )}
        </div>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 2fr', gap: 10 }}>
          <Dropdown label="Third-Party Involvement" selectedKey={value.thirdPartyInvolved} options={YES_NO}
            onChange={(_, opt) => patch({ thirdPartyInvolved: (opt?.key as 'Yes' | 'No') || 'No' })} />
          {value.thirdPartyInvolved === 'Yes' && (
            <TextField label="Specify External Service Provider / Third Party" required value={value.thirdPartyDetails || ''} errorMessage={errors.thirdPartyDetails} onChange={(_, v) => patch({ thirdPartyDetails: v || '' })} />
          )}
        </div>
        <TextField label="Intended Users / Recipients" required value={value.intendedRecipients} errorMessage={errors.intendedRecipients} onChange={(_, v) => patch({ intendedRecipients: v || '' })} />
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
          <TextField label="Expected Duration of Use (Date / Period)" required value={value.expectedDuration} errorMessage={errors.expectedDuration} onChange={(_, v) => patch({ expectedDuration: v || '' })} />
          <TextField label="Expected Retention Period (Date / Period)" required value={value.expectedRetention} errorMessage={errors.expectedRetention} onChange={(_, v) => patch({ expectedRetention: v || '' })} />
        </div>
      </section>

      <section style={{ padding: 12, border: '1px solid #cbd5e1', borderRadius: 6, display: 'grid', gap: 10 }}>
        <h3 style={{ margin: 0, color: '#003366' }}>3. Security and Data Protection Assessment</h3>
        <Dropdown label="Is the use of Production data necessary for the stated purpose?" selectedKey={value.prodDataNecessary} options={YES_NO}
          onChange={(_, opt) => patch({ prodDataNecessary: (opt?.key as 'Yes' | 'No') || 'Yes' })} />
        {value.prodDataNecessary === 'Yes' && (
          <TextField label="Justification for Production Data Use" required multiline rows={2} value={value.prodDataJustification || ''} errorMessage={errors.prodDataJustification} onChange={(_, v) => patch({ prodDataJustification: v || '' })} />
        )}
        <Dropdown label="Can masked, anonymised, or synthetic data be used instead?" selectedKey={value.maskedDataUsable} options={YES_NO}
          onChange={(_, opt) => patch({ maskedDataUsable: (opt?.key as 'Yes' | 'No') || 'No' })} />
        {value.maskedDataUsable === 'No' && (
          <TextField label="Explain why masked, anonymised, or synthetic data cannot be used" required multiline rows={2} value={value.maskedDataExplanation || ''} errorMessage={errors.maskedDataExplanation} onChange={(_, v) => patch({ maskedDataExplanation: v || '' })} />
        )}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
          <Dropdown label="Will access be restricted to authorised personnel?" selectedKey={value.accessRestricted} options={YES_NO} onChange={(_, opt) => patch({ accessRestricted: (opt?.key as 'Yes' | 'No') || 'Yes' })} />
          <Dropdown label="Is appropriate encryption applied during transfer and storage?" selectedKey={value.encryptionApplied} options={YES_NO} onChange={(_, opt) => patch({ encryptionApplied: (opt?.key as 'Yes' | 'No') || 'Yes' })} />
          <Dropdown label="Are monitoring and activity logging arrangements established?" selectedKey={value.monitoringEstablished} options={YES_NO} onChange={(_, opt) => patch({ monitoringEstablished: (opt?.key as 'Yes' | 'No') || 'Yes' })} />
          <Dropdown label="Is a retention and secure disposal arrangement defined?" selectedKey={value.disposalDefined} options={YES_NO} onChange={(_, opt) => patch({ disposalDefined: (opt?.key as 'Yes' | 'No') || 'Yes' })} />
        </div>
        <TextField label="Identified Risks and Additional Safeguards (attach risk assessment below if applicable)" required multiline rows={3}
          value={value.identifiedRisks} errorMessage={errors.identifiedRisks} onChange={(_, v) => patch({ identifiedRisks: v || '' })} />
      </section>
    </div>
  );
}

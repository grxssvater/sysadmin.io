import * as React from 'react';
import {
  Checkbox,
  ChoiceGroup,
  DefaultButton,
  Dropdown,
  IconButton,
  MessageBar,
  MessageBarType,
  TextField
} from '@fluentui/react';
import {
  ChangeCategoryOption,
  ChangeExecutionDiscipline,
  ChangeRequestDetails,
  ChangeSeverityLevel,
  ChangeTargetEnvironment,
  ChangeType,
  changeCategoryOptions,
  changeExecutionQueues,
  changePlatformOptions,
  changeSeverityLevels,
  changeTargetEnvironments,
  changeTypes,
  evaluateChangeSchedule,
  requiresProductManagerSignoff
} from '../domain/changeRequest';
import RfcWordImport from './RfcWordImport';
import RfcSubsidiaries from './RfcSubsidiaries';
import RfcPeople from './RfcPeople';
import { TicketService, MaintenanceWindow } from '../domain/tickets';

export interface IChangeRequestFormProps {
  service: TicketService;
  value: ChangeRequestDetails;
  errors: Record<string, string>;
  calendarEvents?: MaintenanceWindow[];
  onChange: (next: ChangeRequestDetails) => void;
}

const sectionHeaderStyle: React.CSSProperties = {
  background: '#003366',
  color: '#ffffff',
  padding: '8px 12px',
  borderRadius: '6px 6px 0 0',
  fontWeight: 700,
  fontSize: 13,
  letterSpacing: '0.03em'
};

const sectionCardStyle: React.CSSProperties = {
  border: '1px solid #d3d3d3',
  borderRadius: 6,
  marginBottom: 16,
  background: '#ffffff'
};

const sectionBodyStyle: React.CSSProperties = {
  padding: 14,
  display: 'grid',
  gap: 12
};

const grid2Style: React.CSSProperties = {
  display: 'grid',
  gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))',
  gap: 12
};

export default function ChangeRequestForm({
  service,
  value,
  errors,
  calendarEvents = [],
  onChange
}: IChangeRequestFormProps): React.ReactElement {
  const update = <K extends keyof ChangeRequestDetails>(key: K, val: ChangeRequestDetails[K]): void => {
    onChange({ ...value, [key]: val });
  };

  const picker = (key: keyof NonNullable<ChangeRequestDetails['people']>, label: string): React.ReactElement =>
    <RfcPeople service={service} label={label} people={value.people?.[key]} error={errors[key]}
      multiple={key === 'assignedImplementers' || key === 'stakeholders'} optional={key === 'stakeholders'}
      onChange={users => onChange({
        ...value,
        ...(key === 'stakeholders' ? {} : { [key]: users.map(u => u.name).join(', ') }),
        people: { ...value.people, [key]: users }
      })} />;

  const toggleCategory = (cat: ChangeCategoryOption, checked?: boolean): void => {
    const current = value.changeCategories || [];
    const next = checked
      ? (current.indexOf(cat) >= 0 ? current : [...current, cat])
      : current.filter(c => c !== cat);
    onChange({ ...value, changeCategories: next });
  };

  const updateStepList = (key: 'executionSteps' | 'postDeploymentSmokeTests' | 'rollbackSteps', idx: number, text: string): void => {
    const list = [...(value[key] || [''])];
    list[idx] = text;
    onChange({ ...value, [key]: list });
  };

  const addStepItem = (key: 'executionSteps' | 'postDeploymentSmokeTests' | 'rollbackSteps', prefix: string): void => {
    const list = [...(value[key] || [])];
    list.push(`${prefix} ${list.length + 1}: `);
    onChange({ ...value, [key]: list });
  };

  const removeStepItem = (key: 'executionSteps' | 'postDeploymentSmokeTests' | 'rollbackSteps', idx: number): void => {
    const list = (value[key] || []).filter((_, i) => i !== idx);
    onChange({ ...value, [key]: list.length ? list : [''] });
  };

  const showProductManager = requiresProductManagerSignoff(value);
  const showCloudPlatform = (value.changeCategories || []).some(c =>
    c === 'Infrastructure / Config' || c === 'Database Schema' || c === 'Security Update'
  ) || ['CLOUDINFRA', 'DEVOPS', 'DEVSECOPS', 'DBA'].indexOf(value.suggestedDiscipline || '') >= 0;

  const scheduleAdvisory = React.useMemo(
    () => evaluateChangeSchedule(value, calendarEvents),
    [value, calendarEvents]
  );

  const execSteps = value.executionSteps?.length ? value.executionSteps : ['Step 1: '];
  const smokeSteps = value.postDeploymentSmokeTests?.length ? value.postDeploymentSmokeTests : ['Verification 1: '];
  const rbSteps = value.rollbackSteps?.length ? value.rollbackSteps : ['Step 1: '];

  return (
    <div>
      <MessageBar messageBarType={MessageBarType.info} style={{ marginBottom: 14 }}>
        <strong>ExampleOrg Change Request (RFC) Governance:</strong> All production, infrastructure, DevOps, DevSecOps, database, and application changes must be submitted with completed risk, test, and rollback plans. Governance verifies completeness before authorization. Select the responsible owners and implementers below.
      </MessageBar>

      {scheduleAdvisory.warnings.length > 0 && (
        <MessageBar
          messageBarType={scheduleAdvisory.activeFreezeWindows.length > 0 && value.changeType !== 'Emergency' ? MessageBarType.severeWarning : MessageBarType.warning}
          style={{ marginBottom: 14 }}
        >
          {scheduleAdvisory.warnings.map((w, i) => <div key={i}>{w}</div>)}
        </MessageBar>
      )}

      <RfcWordImport apply={fields => onChange({ ...value, ...fields })} />
      {/* 1. GENERAL INFORMATION */}
      <div style={sectionCardStyle}>
        <div style={sectionHeaderStyle}>1. GENERAL INFORMATION</div>
        <div style={sectionBodyStyle}>
          <RfcSubsidiaries service={service} primary={value.primarySubsidiary} others={value.affectedSubsidiaries}
            onChange={(primarySubsidiary, affectedSubsidiaries) => onChange({ ...value, primarySubsidiary, affectedSubsidiaries })} />
          <Checkbox label="Application-related change" checked={!!value.applicationRelated || !!value.changeCategories?.some(category => category === 'Application Deployment/Update')}
            disabled={!!value.changeCategories?.some(category => category === 'Application Deployment/Update')}
            onChange={(_, checked) => update('applicationRelated', !!checked)} />
          <div style={grid2Style}>
            {picker('requestorNameRole', 'Requester')}
            <TextField label="Requester role" value={value.requesterRole || ''} onChange={(_, role) => update('requesterRole', role)} />
            <TextField
              label="Business Unit / Department"
              required
              placeholder="e.g. Application Engineering / DevOps / Cloud Infra"
              value={value.businessUnit || ''}
              onChange={(_, v) => update('businessUnit', v || '')}
              errorMessage={errors.businessUnit}
            />
            <TextField
              label="Application or Infrastructure Service Name & Version"
              required
              placeholder="e.g. ExampleOrg Business Banking v2.4.1 / FusionCube DB"
              value={value.applicationOrServiceName || ''}
              onChange={(_, v) => update('applicationOrServiceName', v || '')}
              errorMessage={errors.applicationOrServiceName}
            />
            <ChoiceGroup
              label="Target Environment"
              required
              selectedKey={value.targetEnvironment || 'Production'}
              options={changeTargetEnvironments.map(o => ({ key: o.key, text: o.text }))}
              onChange={(_, opt) => opt && update('targetEnvironment', opt.key as ChangeTargetEnvironment)}
            />
          </div>
          <div style={grid2Style}>
            <Dropdown
              label="Target Execution Queue / Primary Discipline"
              required
              selectedKey={value.suggestedDiscipline || ''}
              options={changeExecutionQueues.map(q => ({ key: q.code, text: `${q.label} (Lead: ${q.defaultLead})` }))}
              onChange={(_, opt) => opt && update('suggestedDiscipline', String(opt.key) as ChangeExecutionDiscipline)}
              errorMessage={errors.suggestedDiscipline}
            />
            {showCloudPlatform && (
              <Dropdown
                label="Hosting Platform / Infrastructure Target"
                selectedKey={value.targetCloudPlatform || ''}
                options={changePlatformOptions.map(p => ({ key: p, text: p }))}
                onChange={(_, opt) => opt && update('targetCloudPlatform', String(opt.key))}
              />
            )}
          </div>
          <div style={grid2Style}>
            <TextField
              label="Prior Ticket Reference (Dev / Staging Promotion)"
              placeholder="e.g. ITSR-2026-000012"
              maxLength={64}
              value={value.priorTicketRef || ''}
              onChange={(_, v) => update('priorTicketRef', (v || '').trim().toUpperCase())}
              errorMessage={errors.priorTicketRef}
            />
            <TextField
              label="Source / Existing Resource ID (Lineage)"
              placeholder="e.g. rds-staging-01 or i-0abc1234"
              maxLength={160}
              value={value.sourceResourceId || ''}
              onChange={(_, v) => update('sourceResourceId', v || '')}
              errorMessage={errors.sourceResourceId}
            />
          </div>
        </div>
      </div>

      {/* 2. CHANGE OVERVIEW & JUSTIFICATION */}
      <div style={sectionCardStyle}>
        <div style={sectionHeaderStyle}>2. CHANGE OVERVIEW &amp; JUSTIFICATION</div>
        <div style={sectionBodyStyle}>
          <TextField
            label="Change Title"
            required
            placeholder="Brief title of the proposed change"
            value={value.changeTitle || ''}
            onChange={(_, v) => update('changeTitle', v || '')}
            errorMessage={errors.changeTitle}
          />
          <TextField
            label="Change Description"
            required
            multiline
            rows={3}
            placeholder="Concise description of what is changing and what components are involved"
            value={value.changeDescription || ''}
            onChange={(_, v) => update('changeDescription', v || '')}
            errorMessage={errors.changeDescription}
          />
          <div>
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 6 }}>Category (Select all that apply) *</div>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 14 }}>
              {changeCategoryOptions.map(cat => (
                <Checkbox
                  key={cat}
                  label={cat}
                  checked={(value.changeCategories || []).indexOf(cat) >= 0}
                  onChange={(_, checked) => toggleCategory(cat, checked)}
                />
              ))}
            </div>
            {errors.changeCategories && <div style={{ color: '#a4262c', fontSize: 12, marginTop: 4 }}>{errors.changeCategories}</div>}
          </div>
          <div style={grid2Style}>
            <Dropdown
              label="Type of Change"
              required
              selectedKey={value.changeType || 'Normal'}
              options={changeTypes.filter(t => t.key !== 'Major').map(t => ({ key: t.key, text: t.templateLabel }))}
              onChange={(_, opt) => opt && onChange({ ...value, changeType: opt.key as ChangeType,
                retrospectiveOnly: false, interventionAt: undefined, interventionReason: undefined,
                interventionScope: undefined, managementNotified: undefined })}
              errorMessage={errors.changeType}
            />
            <Dropdown
              label="Priority"
              required
              selectedKey={value.crPriority || 'Medium'}
              options={changeSeverityLevels.map(l => ({ key: l, text: l }))}
              onChange={(_, opt) => opt && update('crPriority', opt.key as ChangeSeverityLevel)}
              errorMessage={errors.crPriority}
            />
          </div>
          {value.changeType === 'Emergency' && <>
            <Checkbox label="Record an emergency intervention already performed" checked={!!value.retrospectiveOnly}
              onChange={(_, checked) => update('retrospectiveOnly', !!checked)} />
            {value.retrospectiveOnly && <>
              <MessageBar>Use only for urgent containment or restoration when the designated authority was unreachable.
                This record requires retrospective review and cannot authorize another deployment.</MessageBar>
              <TextField type="datetime-local" required label="Actual intervention time (WAT)"
                value={value.interventionAt || ''} onChange={(_,v) => update('interventionAt',v)} errorMessage={errors.interventionAt} />
              <TextField multiline required label="Emergency and attempts to obtain prior authorization"
                value={value.interventionReason || ''} onChange={(_,v) => update('interventionReason',v)} errorMessage={errors.interventionReason} />
              <TextField multiline required label="Minimum action taken and outcome"
                value={value.interventionScope || ''} onChange={(_,v) => update('interventionScope',v)} errorMessage={errors.interventionScope} />
              <TextField multiline required label="Management and authority notification record"
                value={value.managementNotified || ''} onChange={(_,v) => update('managementNotified',v)} errorMessage={errors.managementNotified} />
            </>}
          </>}
          {value.changeType === 'Standard' && <TextField label="Approved catalogue ID" required
            value={value.catalogueId || ''} errorMessage={errors.catalogueId}
            onChange={(_, id) => update('catalogueId', id)} />}
          <TextField
            label="Classification Rationale"
            required
            multiline
            rows={2}
            placeholder="Record why this change qualifies as Standard, Normal or Emergency"
            value={value.classificationRationale || ''}
            onChange={(_, v) => update('classificationRationale', v || '')}
            errorMessage={errors.classificationRationale}
          />
          <TextField
            label="Business Justification"
            required
            multiline
            rows={3}
            placeholder="Explain why this change is necessary, what business value or fix it delivers, and operational impact of not implementing it"
            value={value.businessJustification || ''}
            onChange={(_, v) => update('businessJustification', v || '')}
            errorMessage={errors.businessJustification}
          />
          <TextField
            label="Scope of Work (Detailed technical description; also attach TDD document below if applicable)"
            required
            multiline
            rows={4}
            placeholder="Specific code, configuration files, microservices, cloud VMs, firewall rules, or database scripts to be modified"
            value={value.scopeOfWork || ''}
            onChange={(_, v) => update('scopeOfWork', v || '')}
            errorMessage={errors.scopeOfWork}
          />
        </div>
      </div>

      {/* 3. IMPACT & RISK ASSESSMENT */}
      <div style={sectionCardStyle}>
        <div style={sectionHeaderStyle}>3. IMPACT &amp; RISK ASSESSMENT</div>
        <div style={sectionBodyStyle}>
          <div style={grid2Style}>
            <Dropdown
              label="Impact Level"
              required
              selectedKey={value.impactLevel || 'Medium'}
              options={changeSeverityLevels.map(l => ({ key: l, text: l }))}
              onChange={(_, opt) => opt && update('impactLevel', opt.key as ChangeSeverityLevel)}
              errorMessage={errors.impactLevel}
            />
            <Dropdown
              label="Risk Level"
              required
              selectedKey={value.riskLevel || 'Medium'}
              options={changeSeverityLevels.map(l => ({ key: l, text: l }))}
              onChange={(_, opt) => opt && update('riskLevel', opt.key as ChangeSeverityLevel)}
              errorMessage={errors.riskLevel}
            />
          </div>
          <TextField
            label="Technology and Business Risk Assessment Summary (Attach supporting Risk Assessment file below)"
            multiline
            rows={2}
            placeholder="Key identified risks, mitigations, and reference to attached risk assessment document"
            value={value.riskAssessmentSummary || ''}
            onChange={(_, v) => update('riskAssessmentSummary', v || '')}
          />
          <div style={grid2Style}>
            <ChoiceGroup
              label="Scheduled Downtime Required?"
              required
              selectedKey={value.scheduledDowntime || 'No'}
              options={[{ key: 'Yes', text: 'Yes' }, { key: 'No', text: 'No' }]}
              onChange={(_, opt) => opt && update('scheduledDowntime', opt.key as 'Yes' | 'No')}
            />
            {value.scheduledDowntime === 'Yes' && (
              <TextField
                label="Expected Downtime Duration"
                required
                placeholder="e.g. 30 Minutes"
                value={value.expectedDowntimeDuration || ''}
                onChange={(_, v) => update('expectedDowntimeDuration', v || '')}
                errorMessage={errors.expectedDowntimeDuration}
              />
            )}
          </div>
          <TextField
            label="Business / Technical / Operational Impact"
            required
            multiline
            rows={3}
            placeholder="Specify service interruptions, degraded performance, interface changes, or temporary unavailability"
            value={value.businessTechnicalImpact || ''}
            onChange={(_, v) => update('businessTechnicalImpact', v || '')}
            errorMessage={errors.businessTechnicalImpact}
          />
          <TextField
            label="Dependencies"
            required
            multiline
            rows={2}
            placeholder="List all upstream/downstream service dependencies, third-party APIs, DB migrations, or prerequisites"
            value={value.dependencies || ''}
            onChange={(_, v) => update('dependencies', v || '')}
            errorMessage={errors.dependencies}
          />
        </div>
      </div>

      {/* 4. IMPLEMENTATION & DEPLOYMENT PLAN */}
      <div style={sectionCardStyle}>
        <div style={sectionHeaderStyle}>4. IMPLEMENTATION &amp; DEPLOYMENT PLAN</div>
        <div style={sectionBodyStyle}>
          <div style={grid2Style}>
            <TextField
              label="Scheduled Date"
              required
              type="date"
              value={value.scheduledDate || ''}
              onChange={(_, v) => update('scheduledDate', v || '')}
              errorMessage={errors.scheduledDate}
            />
            <TextField
              label="Estimated Duration"
              required
              placeholder="e.g. 2 Hours"
              value={value.estimatedDuration || ''}
              onChange={(_, v) => update('estimatedDuration', v || '')}
              errorMessage={errors.estimatedDuration}
            />
            <TextField
              label="Planned Start Time (WAT / UTC)"
              required
              placeholder="e.g. 23:00 WAT"
              value={value.plannedStartTime || ''}
              onChange={(_, v) => update('plannedStartTime', v || '')}
              errorMessage={errors.plannedStartTime}
            />
            <TextField
              label="Planned End Time (WAT / UTC)"
              required
              placeholder="e.g. 01:00 WAT"
              value={value.plannedEndTime || ''}
              onChange={(_, v) => update('plannedEndTime', v || '')}
              errorMessage={errors.plannedEndTime}
            />
          </div>
          {picker('assignedImplementers', 'Assigned Implementers')}
          {picker('stakeholders', 'Additional stakeholders')}
          <div>
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 4 }}>Step-by-Step Execution Plan *</div>
            <div style={{ fontSize: 12, color: '#605e5c', marginBottom: 8 }}>
              List every step in sequential order (commands, scripts, services, and verification checks).
            </div>
            {execSteps.map((step, idx) => (
              <div key={idx} style={{ display: 'flex', gap: 6, marginBottom: 6, alignItems: 'center' }}>
                <div style={{ flex: 1 }}>
                  <TextField
                    value={step}
                    placeholder={`Step ${idx + 1}: ...`}
                    onChange={(_, v) => updateStepList('executionSteps', idx, v || '')}
                  />
                </div>
                {execSteps.length > 1 && (
                  <IconButton iconProps={{ iconName: 'Delete' }} ariaLabel="Remove step" onClick={() => removeStepItem('executionSteps', idx)} />
                )}
              </div>
            ))}
            <DefaultButton text="Add Execution Step" iconProps={{ iconName: 'Add' }} onClick={() => addStepItem('executionSteps', 'Step')} />
            {errors.executionSteps && <div style={{ color: '#a4262c', fontSize: 12, marginTop: 4 }}>{errors.executionSteps}</div>}
          </div>
        </div>
      </div>

      {/* 5. TESTING & VERIFICATION PLAN */}
      <div style={sectionCardStyle}>
        <div style={sectionHeaderStyle}>5. TESTING &amp; VERIFICATION PLAN</div>
        <div style={sectionBodyStyle}>
          <TextField
            label="Pre-Deployment Testing (Unit, Integration, Regression, Security Review, QAT/UAT)"
            required
            multiline
            rows={3}
            placeholder="Confirm UAT/QAT/Security review sign-off or pre-change infrastructure checks (attach reports below)"
            value={value.preDeploymentTestingSummary || ''}
            onChange={(_, v) => update('preDeploymentTestingSummary', v || '')}
            errorMessage={errors.preDeploymentTestingSummary}
          />
          <div>
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 4 }}>Post-Deployment Smoke Tests &amp; Validation *</div>
            {smokeSteps.map((item, idx) => (
              <div key={idx} style={{ display: 'flex', gap: 6, marginBottom: 6, alignItems: 'center' }}>
                <div style={{ flex: 1 }}>
                  <TextField
                    value={item}
                    placeholder={`Verification ${idx + 1}: ...`}
                    onChange={(_, v) => updateStepList('postDeploymentSmokeTests', idx, v || '')}
                  />
                </div>
                {smokeSteps.length > 1 && (
                  <IconButton iconProps={{ iconName: 'Delete' }} ariaLabel="Remove verification" onClick={() => removeStepItem('postDeploymentSmokeTests', idx)} />
                )}
              </div>
            ))}
            <DefaultButton text="Add Verification Step" iconProps={{ iconName: 'Add' }} onClick={() => addStepItem('postDeploymentSmokeTests', 'Verification')} />
            {errors.postDeploymentSmokeTests && <div style={{ color: '#a4262c', fontSize: 12, marginTop: 4 }}>{errors.postDeploymentSmokeTests}</div>}
          </div>
        </div>
      </div>

      {/* 6. ROLLBACK & RECOVERY PLAN */}
      <div style={sectionCardStyle}>
        <div style={sectionHeaderStyle}>6. ROLLBACK &amp; RECOVERY PLAN</div>
        <div style={sectionBodyStyle}>
          <TextField
            label="Rollback Triggers"
            required
            multiline
            rows={2}
            placeholder="e.g. Error rates > 2%, core smoke test failure, latency > 500ms"
            value={value.rollbackTriggers || ''}
            onChange={(_, v) => update('rollbackTriggers', v || '')}
            errorMessage={errors.rollbackTriggers}
          />
          <div style={grid2Style}>
            <TextField
              label="Estimated Time to Rollback (TTR)"
              required
              placeholder="e.g. 15 Minutes"
              value={value.estimatedTtr || ''}
              onChange={(_, v) => update('estimatedTtr', v || '')}
              errorMessage={errors.estimatedTtr}
            />
            {picker('rollbackOwner', 'Rollback Owner')}
          </div>
          <div>
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 4 }}>Step-by-Step Rollback Execution *</div>
            {rbSteps.map((item, idx) => (
              <div key={idx} style={{ display: 'flex', gap: 6, marginBottom: 6, alignItems: 'center' }}>
                <div style={{ flex: 1 }}>
                  <TextField
                    value={item}
                    placeholder={`Step ${idx + 1}: ...`}
                    onChange={(_, v) => updateStepList('rollbackSteps', idx, v || '')}
                  />
                </div>
                {rbSteps.length > 1 && (
                  <IconButton iconProps={{ iconName: 'Delete' }} ariaLabel="Remove rollback step" onClick={() => removeStepItem('rollbackSteps', idx)} />
                )}
              </div>
            ))}
            <DefaultButton text="Add Rollback Step" iconProps={{ iconName: 'Add' }} onClick={() => addStepItem('rollbackSteps', 'Step')} />
            {errors.rollbackSteps && <div style={{ color: '#a4262c', fontSize: 12, marginTop: 4 }}>{errors.rollbackSteps}</div>}
          </div>
          <div style={grid2Style}>
            {picker('changeOwnerName', 'Change Owner')}
            {showProductManager && (
              picker('productManagerName', 'Product Manager / Product Owner')
            )}
          </div>
        </div>
      </div>

      <MessageBar messageBarType={MessageBarType.warning}>
        <strong>Required Supporting Documents:</strong> Attach your Technical Deployment Document (TDD), Technology &amp; Business Risk Assessment, and Pre-Deployment Test / QAT / Security Report using the Attachments section below before clicking Submit.
      </MessageBar>
    </div>
  );
}

import { newApplicationRequestTypes } from './applicationRequestOptions';
import * as React from 'react';
import { Dropdown, DropdownMenuItemType, Icon, IDropdownOption, TextField } from '@fluentui/react';
import {
  ApplicationSubcategory,
  ApplicationSupportDetails,
  applicationFieldsFor,
  clearApplicationDetails,
  findSubcategory,
  getSubcategoriesForRequestType
} from '../domain/applicationSupport';
import styles from './ServiceDesk.module.scss';

export interface IApplicationSupportFormProps {
  value: ApplicationSupportDetails;
  errors: Record<string, string>;
  onChange: (next: ApplicationSupportDetails) => void;
  onSubcategorySelect?: (sub: ApplicationSubcategory) => void;
}

export default function ApplicationSupportForm({
  value,
  errors,
  onChange,
  onSubcategorySelect
}: IApplicationSupportFormProps): React.ReactElement {
  const [showOther, setShowOther] = React.useState(false);
  const subcategories = getSubcategoriesForRequestType(value.appRequestType);
  const matchingSub = findSubcategory(value.appRequestType, value.appFeature);
  const isKnownSub = Boolean(matchingSub);
  const isOther = !isKnownSub && Boolean((value.appFeature || '').trim());

  React.useEffect(() => {
    if (!value.appFeature) {
      setShowOther(false);
    }
  }, [value.appRequestType]);

  const handleSubcategoryChange = (_: React.FormEvent<HTMLDivElement>, option?: IDropdownOption): void => {
    if (!option) return;
    if (option.key === '__OTHER__') {
      setShowOther(true);
      onChange({ ...value, appFeature: '' });
      return;
    }
    setShowOther(false);
    const subLabel = String(option.key);
    const picked = findSubcategory(value.appRequestType, subLabel);
    onChange({ ...value, appFeature: subLabel });
    if (picked && onSubcategorySelect) {
      onSubcategorySelect(picked);
    }
  };

  const selectedDropdownKey = isKnownSub ? matchingSub?.label : (showOther || isOther ? '__OTHER__' : undefined);

  return (
    <>
      {applicationFieldsFor(value.appRequestType).map(field => {
        if (field.key === 'appFeature' && subcategories.length > 0) {
          const dropdownOptions: IDropdownOption[] = [
            ...Array.from(new Set(subcategories.map(s => s.categoryGroup || 'Other issues'))).reduce<IDropdownOption[]>((options, group) => [
              ...options,
              { key: `__GROUP_${group}`, text: group, itemType: DropdownMenuItemType.Header },
              ...subcategories.filter(s => (s.categoryGroup || 'Other issues') === group).map(s => ({
                key: s.label, text: s.label
              }))
            ], []),
            { key: '__OTHER__', text: 'Other (Specify custom issue)...' }
          ];

          return (
            <React.Fragment key={field.key}>
              <Dropdown
                label="Issue subcategory"
                required
                selectedKey={selectedDropdownKey}
                placeholder="Choose the specific issue subcategory"
                errorMessage={errors[field.key]}
                options={dropdownOptions}
                onChange={handleSubcategoryChange}
              />
              {(showOther || isOther) && (
                <TextField
                  label="Custom issue details"
                  required
                  maxLength={field.max}
                  placeholder="Specify the affected feature or function"
                  value={isKnownSub ? '' : (value.appFeature || '')}
                  errorMessage={errors[field.key]}
                  onChange={(_, text) => onChange({ ...value, appFeature: text || '' })}
                />
              )}
              {matchingSub && (
                <div className={styles.appSupportSlaInfo} role="region" aria-label="SLA and routing details">
                  <div className={styles.appSupportSlaHeader}>
                    <span
                      className={
                        matchingSub.targetHours === 4
                          ? styles.badgeSuccess
                          : matchingSub.targetHours === 24
                          ? styles.badgePending
                          : styles.badgeWarning
                      }
                    >
                      <Icon iconName="Clock" style={{ marginRight: 4 }} />
                      Target SLA: {matchingSub.targetHours} Hours ({matchingSub.suggestedPriority})
                    </span>
                    <span className={styles.badgeSuccess}>
                      <Icon iconName="CheckMark" style={{ marginRight: 4 }} />
                      10-Minute Response / Triage SLA
                    </span>
                    {matchingSub.requiresApproval && (
                      <span className={styles.badgeWarning}>
                        <Icon iconName="ShieldAlert" style={{ marginRight: 4 }} />
                        Requires {matchingSub.approvalRole || 'Supervisor'} Approval
                      </span>
                    )}
                    {matchingSub.isEngineeringDependent && (
                      <span className={styles.badgePending}>
                        <Icon iconName="DeveloperTools" style={{ marginRight: 4 }} />
                        Engineering Dependent
                      </span>
                    )}
                    {matchingSub.isNibssDependent && (
                      <span className={styles.badgePending}>
                        <Icon iconName="Bank" style={{ marginRight: 4 }} />
                        NIBSS Timeline Dependent
                      </span>
                    )}
                    {matchingSub.isTelcoDependent && (
                      <span className={styles.badgePending}>
                        <Icon iconName="CellPhone" style={{ marginRight: 4 }} />
                        Telco / Gateway Dependent
                      </span>
                    )}
                  </div>
                  {matchingSub.comment && (
                    <div className={styles.appSupportComment}>
                      <strong>Operational note:</strong> {matchingSub.comment}
                    </div>
                  )}
                </div>
              )}
            </React.Fragment>
          );
        }

        if (field.kind === 'choice') {
          return (
            <Dropdown
              key={field.key}
              label={field.label}
              required={field.required}
              selectedKey={value[field.key] || undefined}
              placeholder="Choose an option"
              errorMessage={errors[field.key]}
              options={
                field.key === 'appRequestType'
                  ? newApplicationRequestTypes
                  : [
                      ...(!field.required ? [{ key: '', text: 'None / Not applicable' }] : []),
                      ...field.choices.map(option => ({ key: option, text: option }))
                    ]
              }
              onChange={(_, option) => {
                if (field.key === 'appRequestType') {
                  onChange({ ...clearApplicationDetails(), appRequestType: String(option?.key || '') });
                } else {
                  onChange({ ...value, [field.key]: String(option?.key || '') });
                }
              }}
            />
          );
        }

        return (
          <TextField
            key={field.key}
            label={field.label}
            required={field.required}
            maxLength={field.max}
            type={field.kind === 'date' ? 'date' : 'text'}
            multiline={field.kind === 'note'}
            rows={field.kind === 'note' ? 3 : undefined}
            description={
              field.key === 'appReportFilters'
                ? 'Optional: specify merchant, channel, status or other filters. Use references only; do not paste transaction or customer data.'
                : !field.required
                ? 'Optional: provide this if known or available.'
                : undefined
            }
            value={value[field.key] || ''}
            errorMessage={errors[field.key]}
            onChange={(_, text) => onChange({ ...value, [field.key]: text || '' })}
          />
        );
      })}
    </>
  );
}

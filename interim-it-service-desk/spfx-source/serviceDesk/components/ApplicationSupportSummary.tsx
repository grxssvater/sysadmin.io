import * as React from 'react';
import {
  ApplicationSupportDetails,
  applicationFieldsFor,
  applicationRequestTypes,
  findSubcategory
} from '../domain/applicationSupport';

export default function ApplicationSupportSummary(details: ApplicationSupportDetails): React.ReactElement | undefined {
  if (!details.appRequestType) return undefined;
  return (
    <dl aria-label="Application Support details">
      {applicationFieldsFor(details.appRequestType).filter(field => details[field.key]).map(field => {
        let displayValue = details[field.key];
        if (field.key === 'appRequestType') {
          displayValue = applicationRequestTypes.find(type => type.key === details.appRequestType)?.text || details.appRequestType;
        } else if (field.key === 'appFeature') {
          const sub = findSubcategory(details.appRequestType, details.appFeature);
          if (sub) {
            displayValue = `${details.appFeature} (${sub.targetHours}h Target SLA)`;
          }
        }
        return (
          <React.Fragment key={field.key}>
            <dt>{field.label}</dt>
            <dd>{displayValue}</dd>
          </React.Fragment>
        );
      })}
    </dl>
  );
}

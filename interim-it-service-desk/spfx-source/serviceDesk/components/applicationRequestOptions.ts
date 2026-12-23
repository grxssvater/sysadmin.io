import { applicationRequestTypes } from '../domain/applicationSupport';

// Keep retired types in the full catalogue for existing ticket summaries.
export const newApplicationRequestTypes = applicationRequestTypes.filter(
  type => type.key !== 'POS_MANAGEMENT' && type.key !== 'POS_SOFTWARE'
);

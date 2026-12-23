import { partitionCohortRoster, serializeHROnboardingToDescription } from './hrOnboarding';
import { Receipt, TicketDraft, TicketService, validateDraft } from './tickets';

export interface CohortSubmissionPart {
  label: string;
  operationId: string;
  receipt?: Receipt;
  error?: string;
}

export interface CohortSubmissionResult {
  batchId: string;
  parts: CohortSubmissionPart[];
  complete: boolean;
}

/** Owns one cohort attempt, including confirmed saves and ambiguous-save retries. */
export class CohortSubmission {
  private readonly batchId: string;
  private parts: Array<CohortSubmissionPart & { draft: TicketDraft }>;
  private inFlight?: Promise<CohortSubmissionResult>;

  public constructor(draft: TicketDraft, operationId: string, newOperationId: () => string, currentUserEmail?: string) {
    if (draft.categoryCode !== 'HRONBOARDING' || draft.onboardingMode !== 'Cohort') {
      throw new Error('A cohort submission requires an HR cohort roster.');
    }
    const errors = validateDraft(draft, undefined, currentUserEmail);
    if (Object.keys(errors).length) throw new Error(errors[Object.keys(errors)[0]]);
    const snapshot = { ...draft, cohortMembers: draft.cohortMembers?.map(member => ({ ...member })) };
    const partitions = partitionCohortRoster(snapshot);
    this.batchId = `COHORT-${new Date().toISOString().slice(0, 10).replace(/-/g, '')}-${operationId.toUpperCase()}`;
    const operations = new Set<string>();
    this.parts = partitions.map((part, index) => {
      const id = index === 0 ? operationId : newOperationId();
      if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(id) || operations.has(id.toLowerCase())) {
        throw new Error('Could not prepare unique cohort operations. Retry before submitting.');
      }
      operations.add(id.toLowerCase());
      const hiresLabel = part.members.length === 1 ? '1 Hire' : `${part.members.length} Hires`;
      const managerLabel = part.managerEmail ? `Manager: ${part.managerEmail}` : 'IT Account Fulfilment';
      const label = partitions.length > 1 ? ` [${part.partLabel}]` : '';
      const prepared: TicketDraft = {
        ...snapshot,
        subject: `HR Onboarding: ${snapshot.cohortName || 'Cohort'} (${hiresLabel})${label} - ${managerLabel}`.slice(0, 160),
        changeRequestRef: this.batchId,
        managerEmail: part.managerEmail,
        employeeManager: part.managerEmail,
        employeeSubsidiary: part.subsidiary,
        employeeDepartment: part.department,
        deviceType: part.deviceType,
        onboardingType: part.onboardingType,
        cohortBatchId: this.batchId,
        cohortPart: part.partLabel,
        cohortMembers: part.members
      };
      prepared.description = serializeHROnboardingToDescription(prepared, snapshot.description);
      const issues = validateDraft(prepared, undefined, currentUserEmail);
      if (Object.keys(issues).length) throw new Error(`${part.partLabel}: ${issues[Object.keys(issues)[0]]}`);
      return { label: part.partLabel, operationId: id, draft: prepared };
    });
  }

  public submit(adapter: Pick<TicketService, 'submit'>): Promise<CohortSubmissionResult> {
    // Repeated clicks share the running attempt, rather than issuing another save.
    if (this.inFlight) return this.inFlight;
    const pending = this.saveUnconfirmed(adapter).then(result => {
      this.inFlight = undefined;
      return result;
    }, error => {
      this.inFlight = undefined;
      throw error;
    });
    this.inFlight = pending;
    return pending;
  }

  private saveUnconfirmed(adapter: Pick<TicketService, 'submit'>): Promise<CohortSubmissionResult> {
    return Promise.all(this.parts.map(async part => {
      if (part.receipt) return part;
      try {
        const receipt = await adapter.submit(part.draft, part.operationId);
        return { ...part, receipt, error: undefined };
      } catch (error) {
        // The same operation reconciles a save whose response was lost.
        return { ...part, error: error instanceof Error ? error.message : 'Save could not be confirmed. Retry this cohort.' };
      }
    })).then(parts => {
      this.parts = parts;
      return {
        batchId: this.batchId,
        complete: parts.every(part => Boolean(part.receipt)),
        parts: parts.map(part => ({
          label: part.label,
          operationId: part.operationId,
          receipt: part.receipt ? { ...part.receipt } : undefined,
          error: part.error
        }))
      };
    });
  }
}

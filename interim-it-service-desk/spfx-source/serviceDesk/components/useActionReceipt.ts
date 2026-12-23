import * as React from 'react';
import { AssignmentReceipt, TicketService } from '../domain/tickets';

const delays = [800, 1500, 2500, 4000, 6000, 8000, 12000, 15000];

export default function useActionReceipt(
  service: TicketService,
  receipt: AssignmentReceipt | undefined,
  onResult: (result: AssignmentReceipt) => Promise<void>
): boolean {
  const operationId = receipt?.state === 'Pending' ? receipt.operationId : undefined;
  const [checkedOperation, setCheckedOperation] = React.useState<string>();
  React.useEffect(() => {
    if (!operationId) return;
    let cancelled = false;
    let timer: number | undefined;
    const check = async (attempt: number): Promise<void> => {
      try {
        const result = await service.getAssignment(operationId);
        if (cancelled) return;
        if (result && result.state !== 'Pending') {
          await onResult(result);
          return;
        }
      } catch {
        // A read failure does not invalidate the saved command. Continue the bounded checks.
      }
      if (cancelled) return;
      const next = delays[attempt + 1];
      if (next !== undefined) timer = window.setTimeout(() => { check(attempt + 1).catch(() => undefined); }, next);
      else setCheckedOperation(operationId);
    };
    timer = window.setTimeout(() => { check(0).catch(() => undefined); }, delays[0]);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [service, operationId, onResult]);
  return Boolean(operationId && operationId === checkedOperation);
}

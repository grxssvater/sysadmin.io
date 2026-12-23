import * as React from 'react';
import { Guid } from '@microsoft/sp-core-library';
import { AssignmentReceipt, HandoffReceipt, TicketService } from '../../serviceDesk/domain/tickets';
import useActionReceipt from '../../serviceDesk/components/useActionReceipt';

interface Scope { active: boolean; }
interface Command {
  scope: Scope;
  operationId: string;
  save: (operationId: string) => Promise<HandoffReceipt>;
  onApplied: () => void;
  receipt?: HandoffReceipt;
  busy: boolean;
  task?: Promise<void>;
  notified: boolean;
}
interface View { scope: Scope; receipt?: HandoffReceipt; busy: boolean; error?: string; }

/** Owns a handoff's immutable save, confirmation and same-operation recovery. */
export default function useHandoffAction(service: TicketService, ticketId: number, refreshQueue: () => void): {
  receipt?: HandoffReceipt;
  busy: boolean;
  locked: boolean;
  error?: string;
  checksFinished: boolean;
  canCheck: boolean;
  submit: (save: Command['save'], onApplied: () => void) => Promise<void>;
  check: () => Promise<void>;
} {
  const scope = React.useMemo<Scope>(() => ({ active: true }), [service, ticketId]);
  const currentScope = React.useRef(scope);
  currentScope.current = scope;
  const command = React.useRef<Command>();
  const [view, setView] = React.useState<View>({ scope, busy: false });
  React.useEffect(() => {
    scope.active = true;
    return () => { scope.active = false; };
  }, [scope]);

  const current = React.useCallback((next: Command): boolean =>
    next.scope.active && currentScope.current === next.scope && command.current === next, []);
  const update = React.useCallback((next: Command, patch: Partial<View>): void => {
    if (current(next)) setView(previous => ({ ...(previous.scope === next.scope ? previous : { scope: next.scope, busy: false }), ...patch }));
  }, [current]);
  const record = React.useCallback((next: Command, result: HandoffReceipt): void => {
    if (!current(next)) return;
    next.receipt = result;
    update(next, { receipt: result });
    if (result.state === 'Applied' && !next.notified) {
      next.notified = true;
      next.onApplied();
    }
  }, [current, update]);
  const finish = React.useCallback((next: Command): void => {
    next.busy = false;
    next.task = undefined;
    update(next, { busy: false });
  }, [update]);

  const execute = React.useCallback(function run(next: Command, observed?: AssignmentReceipt): Promise<void> {
    if (!current(next)) return Promise.resolve();
    if (next.task) {
      // A terminal automatic read must survive an overlapping manual check.
      return observed ? next.task.then(() => {
        if (current(next) && (!next.receipt || next.receipt.state === 'Pending')) return run(next, observed);
      }) : next.task;
    }
    next.busy = true;
    update(next, { busy: true, error: undefined });
    const work = async (): Promise<void> => {
      try {
        const checking = Boolean(observed || next.receipt);
        let result = observed || (checking ? await service.getAssignment(next.operationId) : await next.save(next.operationId));
        if (!current(next)) return;
        if (!result) throw new Error('The saved handoff could not be read. Check again without starting another action.');
        // Reconcile related details using their original operations after confirmation.
        if (checking && result.state === 'Applied') result = await next.save(next.operationId);
        if (!current(next)) return;
        record(next, result);
        if (result.state !== 'Pending') {
          try { await refreshQueue(); }
          catch { update(next, { error: 'The action result is confirmed. Refresh the queue to load the latest ticket.' }); }
        }
      } catch (error) {
        update(next, { error: error instanceof Error ? error.message : 'Save not confirmed. Retry the same handoff before starting another action.' });
      }
    };
    const task = work().then(() => { finish(next); }, error => { finish(next); throw error; });
    next.task = task;
    return task;
  }, [service, current, record, update, finish, refreshQueue]);

  const receive = React.useCallback(async (result: AssignmentReceipt): Promise<void> => {
    const next = command.current;
    if (next && next.operationId === result.operationId) await execute(next, result);
  }, [execute]);
  const visible = view.scope === scope ? view : { scope, busy: false } as View;
  const checksFinished = useActionReceipt(service, visible.receipt, receive);
  const active = command.current?.scope === scope ? command.current : undefined;
  const terminal = Boolean(active?.receipt && active.receipt.state !== 'Pending');
  return {
    ...visible,
    checksFinished,
    locked: visible.busy || Boolean(active && !terminal),
    canCheck: Boolean(active && (!terminal || (active.receipt?.state === 'Applied' && active.receipt.relatedUpdates?.state !== 'Applied') || visible.error)),
    check: async () => { if (active) await execute(active); },
    submit: async (save, onApplied) => {
      const previous = command.current;
      if (previous?.scope === scope && (previous.busy || !previous.receipt || previous.receipt.state === 'Pending')) {
        await execute(previous);
        return;
      }
      const next: Command = { scope, operationId: Guid.newGuid().toString(), save, onApplied, busy: false, notified: false };
      command.current = next;
      await execute(next);
    }
  };
}

export const maxAttachmentBytes = 10 * 1024 * 1024;
export const maxAttachments = 5;
export interface AttachmentPolicy { enabled: boolean; extensions: string[]; }
export interface TicketAttachment { name: string; url: string; }
export interface StagedAttachment { itemId: number; operationId: string; storedName: string; }
export function validateAttachment(file: { name: string; size: number }, policy: AttachmentPolicy, existing: number): string | undefined {
  if (!policy.enabled) return 'Attachments are not enabled. Contact the service desk.';
  if (existing >= maxAttachments) return 'This request already has five attachments.';
  if (!Number.isInteger(file.size) || file.size < 1 || file.size > maxAttachmentBytes) return 'Choose a non-empty file of up to 10 MB.';
  if (!/^[A-Za-z0-9][A-Za-z0-9 ._-]{0,119}$/.test(file.name) || /[. ]$/.test(file.name)) return 'Use a filename of up to 120 characters with letters, numbers, spaces, dots, hyphens or underscores.';
  const extension = file.name.includes('.') ? file.name.split('.').pop()?.toLowerCase() : '';
  if (!extension || policy.extensions.indexOf(extension) < 0) return `Allowed file types: ${policy.extensions.join(', ')}.`;
  return undefined;
}
export function attachmentDisplayName(stored: string): string {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}_/i.test(stored) ? stored.slice(37) : stored;
}

export function reviewFilesReady(expected: string[] | undefined, files: TicketAttachment[]): boolean {
  if (!files.length) return false;
  // Older records may predate the submission manifest.
  if (expected === undefined) return true;
  return Array.isArray(expected) && expected.every(name => files.some(file => file.name === name));
}

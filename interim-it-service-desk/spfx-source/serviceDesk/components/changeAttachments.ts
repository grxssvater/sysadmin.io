import type { StagedAttachment } from '../domain/attachments';

interface SupportingDocument {
  file: File;
  operationId: string;
  staged?: StagedAttachment;
}

export async function stageChangeDocuments<T extends SupportingDocument>(
  documents: T[], stage: (file: File, id: string) => Promise<StagedAttachment>
): Promise<T[]> {
  if (!documents.length) throw new Error('Attach at least one supporting document before submitting a change request.');
  const ready: T[] = [];
  for (const document of documents) {
    const staged = document.staged || await stage(document.file, document.operationId);
    ready.push({ ...document, staged });
  }
  return ready;
}

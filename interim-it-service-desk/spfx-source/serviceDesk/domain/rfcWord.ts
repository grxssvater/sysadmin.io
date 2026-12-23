import { ChangeRequestDetails } from './changeRequest';

const labels: Record<string, keyof ChangeRequestDetails> = {
  'change title': 'changeTitle',
  'application name': 'applicationOrServiceName',
  'change description': 'changeDescription',
  'classification rationale': 'classificationRationale',
  'business justification': 'businessJustification',
  'scope of work': 'scopeOfWork',
  'technology and business risk assessed (attached assessment)': 'riskAssessmentSummary',
  'business / technical / operational impact': 'businessTechnicalImpact',
  'dependencies': 'dependencies',
  'scheduled date': 'scheduledDate',
  'estimated duration': 'estimatedDuration',
  'planned start time': 'plannedStartTime',
  'planned end time': 'plannedEndTime',
  'pre-deployment testing': 'preDeploymentTestingSummary',
  'rollback triggers': 'rollbackTriggers',
  'estimated ttr': 'estimatedTtr'
};

export function wordDraft(rows: string[][]): Partial<ChangeRequestDetails> {
  const draft: Record<string, string> = {};
  for (const row of rows) {
    for (let i = 0; i + 1 < row.length; i += 2) {
      const label = row[i].trim().replace(/:$/, '').trim().toLowerCase();
      if (!Object.prototype.hasOwnProperty.call(labels, label)) continue;
      const field = labels[label];
      const text = row[i + 1].split(/\n(?:Attached files|Target Platform|Prior Ticket Lineage|Source Resource ID):/)[0].trim();
      if (!text || text === '-' || text === 'Pre-deployment checks confirmed.' ||
          text === 'Supported risk assessment uploaded in Service Desk attachments.') continue;
      if (field === 'scheduledDate' && !/^\d{4}-\d{2}-\d{2}$/.test(text)) continue;
      if (draft[field] || text.length > 8000) throw new Error('Duplicate or oversized field. Check the Word form.');
      draft[field] = text;
    }
  }
  if (!draft.changeTitle && !draft.changeDescription) throw new Error('Use a completed ServiceDesk Word change form.');
  return draft;
}

// Read only the main Word part. Never extract relationships, embedded files or macros.
export async function documentXml(buffer: ArrayBuffer): Promise<string> {
  const view = new DataView(buffer);
  const u16 = (offset: number): number => view.getUint16(offset,true);
  const u32 = (offset: number): number => view.getUint32(offset,true);
  const decoder = new TextDecoder();
  const limit = 2 * 1024 * 1024;
  for (let end = buffer.byteLength - 22; end >= Math.max(0,buffer.byteLength-65557); end--) {
    if (u32(end) !== 0x06054b50 || end + 22 + u16(end+20) !== buffer.byteLength) continue;
    let p = u32(end+16);
    for (let n = 0; n < Math.min(u16(end+10),1000); n++) {
      if (u32(p) !== 0x02014b50) break;
      const name = decoder.decode(new Uint8Array(buffer,p+46,u16(p+28)));
      if (name === 'word/document.xml') {
        const local = u32(p+42);
        const method = u16(p+10);
        if (u32(local) !== 0x04034b50 || u16(p+8) & 1 || u32(p+24) > limit || (method !== 8 && method !== 0)) break;
        const offset = local+30+u16(local+26)+u16(local+28);
        const data = new Uint8Array(buffer,offset,u32(p+20));
        const stream = new Blob([data]).stream();
        const reader = (method === 8 ? stream.pipeThrough(new DecompressionStream('deflate-raw')) : stream).getReader();
        let size = 0;
        let xml = '';
        for (;;) {
          const chunk = await reader.read();
          if (chunk.done) break;
          size += chunk.value.length;
          if (size > limit) {
            await reader.cancel();
            throw new Error('Word content exceeds 2 MB.');
          }
          xml += decoder.decode(chunk.value, {stream:true});
        }
        if (size !== u32(p+24)) break;
        return xml + decoder.decode();
      }
      p += 46+u16(p+28)+u16(p+30)+u16(p+32);
    }
    break;
  }
  throw new Error('Use a valid, unencrypted .docx file.');
}

export async function readWordDraft(file: File): Promise<Partial<ChangeRequestDetails>> {
  if (!/\.docx$/i.test(file.name) || file.size > 10*1024*1024) throw new Error('Choose a .docx file of up to 10 MB.');
  const xml = await documentXml(await file.arrayBuffer());
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error('Unsupported Word document.');
  const doc = new DOMParser().parseFromString(xml,'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('Invalid Word document.');
  const ns = 'https://tenant.example.invalid/wordprocessingml/2006/main';
  const tableRows = Array.from(doc.getElementsByTagNameNS(ns,'tr'));
  return wordDraft(tableRows.map(row => Array.from(row.children).filter(cell => cell.localName === 'tc')
    .map(cell => Array.from(cell.getElementsByTagNameNS(ns,'p')).map(p => p.textContent || '').join('\n'))));
}

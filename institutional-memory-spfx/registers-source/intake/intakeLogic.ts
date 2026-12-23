import { IntakeRoute, IntakeSelection, INTAKE_LIBRARY, INTAKE_ROOT, LEGACY_RECEIPT_LIST, LIMITS, SelectedFile } from './contracts';

export function literal(value:string):string { return encodeURIComponent(value.replace(/'/g,"''")).replace(/'/g,'%27'); }
export function guid():string {
 const bytes=new Uint8Array(16);window.crypto.getRandomValues(bytes);bytes[6]=(bytes[6]&15)|64;bytes[8]=(bytes[8]&63)|128;
 const s=Array.from(bytes,b=>b.toString(16).padStart(2,'0')).join('');return s.slice(0,8)+'-'+s.slice(8,12)+'-'+s.slice(12,16)+'-'+s.slice(16,20)+'-'+s.slice(20);
}
export function batchFolderName(at:Date,uploader:string,userId:number,maxLength=128):string {
 if(!Number.isFinite(at.getTime())||!Number.isInteger(userId)||userId<1)throw new Error('The upload time or signed-in user could not be verified. Refresh before uploading.');
 const wat=new Date(at.getTime()+60*60*1000),pad=(value:number,length=2):string=>String(value).padStart(length,'0');
 const stamp=wat.getUTCFullYear()+'-'+pad(wat.getUTCMonth()+1)+'-'+pad(wat.getUTCDate())+' '+pad(wat.getUTCHours())+'-'+pad(wat.getUTCMinutes())+'-'+pad(wat.getUTCSeconds())+'-'+pad(wat.getUTCMilliseconds(),3)+' WAT - ';
 const available=Math.min(128,Math.floor(maxLength))-stamp.length;
 if(available<1)throw new Error('The destination path exceeds 400 characters. Shorten the selected file or folder path.');
 const clean=(uploader||'').normalize('NFKC').replace(/["*:<>?\/\\\x00-\x1f\x7f\u200e\u200f\u202a-\u202e\u2066-\u2069]/g,' ').replace(/\s+/g,' ').replace(/^[ .]+|[ .]+$/g,'');
 const name=(clean||'User '+userId).slice(0,available).replace(/[\uD800-\uDBFF]$/,'').replace(/[ .]+$/g,'')||String(userId).slice(0,available);
 const result=stamp+name;validatePath(result);return result;
}
export function batchFolderBudget(selection:IntakeSelection,root:string):number {
 const longest=selection.files.map(row=>row.path.length).concat(selection.folders.map(path=>path.length)).reduce((length,next)=>Math.max(length,next),0);
 return LIMITS.pathCharacters-root.length-longest-2;
}
export function validRoute(route:IntakeRoute):boolean {
 return typeof route.IMIntakeLibraryId==='string' && route.IMIntakeLibraryId.toLowerCase()===INTAKE_LIBRARY && /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(route.IMReceiptListId) && route.IMReceiptListId.toLowerCase()!==LEGACY_RECEIPT_LIST && route.IMFolderRoot===INTAKE_ROOT+'/'+route.Title && route.Title.length>0 && route.Title.indexOf('/')<0 && route.Title.indexOf('\\')<0 && Number.isInteger(route.IMFolderItemId) && route.IMFolderItemId>0;
}
export function writable(mask:{High?:string;Low?:string}):boolean {
 if(!mask||mask.Low===undefined||mask.High===undefined)return false;
 const low=Number(mask.Low);return Number.isFinite(low) && (low&7)===7;
}
export function validatePath(path:string):void {
 if(!path||path.startsWith('/')||path.indexOf('\\')>=0)throw new Error('Use a relative file or folder path.');
 for(const segment of path.split('/')){
  if(!segment||segment==='.'||segment==='..'||/["*:<>?\x00-\x1f|]/.test(segment)||/[ .]$/.test(segment)||segment.length>255||/^(_vti_|\.lock$|desktop\.ini$|con(?:\.|$)|prn(?:\.|$)|aux(?:\.|$)|nul(?:\.|$)|com[0-9](?:\.|$)|lpt[0-9](?:\.|$))/i.test(segment))throw new Error('Rename the unsupported file or folder: '+segment);
 }
}
export function parentPaths(path:string):string[] {const parts=path.split('/');parts.pop();return parts.map((_,i)=>parts.slice(0,i+1).join('/'));}
export function validateSelection(selection:IntakeSelection,root:string):void {
 if(!selection.files.length&&!selection.folders.length)throw new Error('Add files or folders first.');
 if(selection.files.length>LIMITS.files||selection.folders.length>LIMITS.folders)throw new Error('Use up to 500 files and 1,000 folders in one batch.');
 const filePaths=new Set<string>(),folderPaths=new Set<string>();let bytes=0;
 for(const folder of selection.folders){validatePath(folder);folderPaths.add(folder.toLocaleLowerCase());}
 for(const row of selection.files){
  validatePath(row.path);const key=row.path.toLocaleLowerCase();
  if(filePaths.has(key))throw new Error('Two files have the same relative path: '+row.path);
  filePaths.add(key);for(const parent of parentPaths(row.path))folderPaths.add(parent.toLocaleLowerCase());
  if(row.file.size>LIMITS.fileBytes)throw new Error('A file exceeds the 250 MiB limit: '+row.path);
  bytes+=row.file.size;
 }
 for(const path of Array.from(filePaths))if(folderPaths.has(path))throw new Error('A file and folder share the same path: '+path);
 for(const path of Array.from(filePaths).concat(Array.from(folderPaths)))if((root+'/'+path).length>LIMITS.pathCharacters)throw new Error('The destination path exceeds 400 characters: '+path);
 if(bytes>LIMITS.batchBytes)throw new Error('The batch exceeds 2 GiB. Split it into smaller batches.');
}
export function pickedFiles(files:FileList|File[]):IntakeSelection {
 const rows:SelectedFile[]=Array.from(files).map(file=>({file,path:file.webkitRelativePath||file.name}));
 return {files:rows,folders:Array.from(new Set(rows.reduce((all:string[],row)=>all.concat(parentPaths(row.path)),[])))};
}
interface Entry {isFile:boolean;isDirectory:boolean;name:string;file?(ok:(file:File)=>void,fail:(e:Error)=>void):void;createReader?():{readEntries(ok:(entries:Entry[])=>void,fail:(e:Error)=>void):void};}
export async function droppedFiles(transfer:DataTransfer):Promise<IntakeSelection> {
 const result:IntakeSelection={files:[],folders:[]};
 async function walk(entry:Entry,prefix:string):Promise<void>{
  const path=prefix+entry.name;validatePath(path);
  if(entry.isFile&&entry.file){const file=await new Promise<File>((resolve,reject)=>entry.file!(resolve,reject));result.files.push({file,path});}
  else if(entry.isDirectory&&entry.createReader){result.folders.push(path);const reader=entry.createReader();let children:Entry[];do{children=await new Promise<Entry[]>((resolve,reject)=>reader.readEntries(resolve,reject));for(const child of children)await walk(child,path+'/');}while(children.length);}
  else throw new Error('This folder could not be read. Use Add files or Add folder.');
  if(result.files.length>LIMITS.files||result.folders.length>LIMITS.folders)throw new Error('The selection exceeds the batch limits. Split it into smaller batches.');
 }
 const items=Array.from(transfer.items||[]).filter(item=>item.kind==='file');
 if(items.length){for(const item of items){const withEntry=item as DataTransferItem&{webkitGetAsEntry?:()=>Entry|null};const entry=withEntry.webkitGetAsEntry&&withEntry.webkitGetAsEntry();if(entry)await walk(entry,'');else{const file=item.getAsFile();if(file)result.files.push({file,path:file.name});}}}
 else return pickedFiles(transfer.files);
 return result;
}
export function formatBytes(value:number):string {return value>=1024*1024?(value/(1024*1024)).toFixed(1)+' MiB':value>=1024?(value/1024).toFixed(1)+' KiB':value+' bytes';}
export function receiptLink(value:string,route:IntakeRoute):string|undefined {
 try{const url=new URL(value);const path=decodeURIComponent(url.pathname);return url.origin==='https://tenant.example.invalid'&&path.startsWith(route.IMFolderRoot+'/')?url.href:undefined;}
 catch{return undefined;}
}
export function receiptPathLink(relativePath:string|undefined,route:IntakeRoute):string|undefined {
 if(!relativePath)return undefined;
 return receiptLink('https://tenant.example.invalid'+route.IMFolderRoot+'/'+relativePath.split('/').map(encodeURIComponent).join('/'),route);
}
export function currentReceiptLink(path:string|undefined,route:IntakeRoute):string|undefined {
 if(!path)return undefined;
 const root=route.IMTargetLibraryRoot;
 if(path.startsWith(route.IMFolderRoot+'/')||root&&root.startsWith('/sites/CSH-InstitutionalMemory/')&&!root.includes('/../')&&path.startsWith(root+'/')){
  try{validatePath(path.slice(1));return 'https://tenant.example.invalid'+path.split('/').map(encodeURIComponent).join('/');}catch{return undefined;}
 }
 return undefined;
}

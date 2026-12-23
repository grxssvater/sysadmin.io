import * as React from 'react';
import { DefaultButton, Dropdown, ITheme, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Shimmer, TextField, ThemeProvider, Dialog, DialogType, DialogFooter } from '@fluentui/react';
import { IntakeApi, IntakeMetadata, IntakeReceipt, IntakeResult, IntakeRoute, IntakeSchema, IntakeSelection, UploadRow } from '../../../intake/contracts';
import { currentReceiptLink, droppedFiles, formatBytes, pickedFiles, receiptLink, receiptPathLink, validateSelection } from '../../../intake/intakeLogic';
import styles from './IntakeSubmission.module.scss';

interface Props {service:IntakeApi;theme?:ITheme;}
const blank=():IntakeSelection=>({files:[],folders:[]});
const initialMetadata: IntakeMetadata={reason:'',documentType:'',classification:'',processName:''};
export default function IntakeSubmission({service,theme}:Props):React.ReactElement {
 const api=React.useRef(service).current;
 const [routes,setRoutes]=React.useState<IntakeRoute[]>([]),[routeId,setRouteId]=React.useState<number>(),[schema,setSchema]=React.useState<IntakeSchema>();
 const [selection,setSelection]=React.useState<IntakeSelection>(blank),[metadata,setMetadata]=React.useState(initialMetadata),[rows,setRows]=React.useState<UploadRow[]>([]),[receipts,setReceipts]=React.useState<IntakeReceipt[]>([]);
 const [loading,setLoading]=React.useState(true),[busy,setBusy]=React.useState(false),[reading,setReading]=React.useState(false),[error,setError]=React.useState(''),[receiptError,setReceiptError]=React.useState(''),[result,setResult]=React.useState<IntakeResult>(),[pendingRoute,setPendingRoute]=React.useState<number>();
 const fileInput=React.useRef<HTMLInputElement>(null),folderInput=React.useRef<HTMLInputElement>(null),cancel=React.useRef(false),lock=React.useRef(false),mounted=React.useRef(true),receiptGeneration=React.useRef(0);
 const route=routes.find(r=>r.Id===routeId);
 const dirty=selection.files.length>0||selection.folders.length>0||busy;
 async function refresh():Promise<void>{
  setLoading(true);setError('');
  try{const destinations=await api.routes();const contract=destinations.length?await api.schema():undefined;if(!mounted.current)return;setRoutes(destinations);setSchema(contract);setRouteId(current=>destinations.some(r=>r.Id===current)?current:destinations.length===1?destinations[0].Id:undefined);}
  catch(e){if(mounted.current)setError(e instanceof Error?e.message:'Cannot load your intake destinations.');}
  finally{if(mounted.current)setLoading(false);}
 }
 async function readReceipts():Promise<void>{
  const generation=++receiptGeneration.current;if(!route){setReceipts([]);return;}
  setReceiptError('');
  try{const data=await api.receipts(route);if(mounted.current&&generation===receiptGeneration.current)setReceipts(data.slice(0,50));}
  catch(e){if(mounted.current&&generation===receiptGeneration.current)setReceiptError(e instanceof Error?e.message:'Receipts could not be loaded.');}
 }
 React.useEffect(()=>{mounted.current=true;void refresh();return()=>{mounted.current=false;cancel.current=true;receiptGeneration.current++;};},[api]);
 React.useEffect(()=>{void readReceipts();},[routeId]);
 React.useEffect(()=>{const warn=(event:BeforeUnloadEvent):void=>{if(dirty&&!result){event.preventDefault();event.returnValue='';}};window.addEventListener('beforeunload',warn);return()=>window.removeEventListener('beforeunload',warn);},[dirty,result]);
 function reset():void{setSelection(blank());setRows([]);setResult(undefined);setError('');setMetadata(initialMetadata);}
 function merge(incoming:IntakeSelection):void{
  if(lock.current||result)return;
  try{
   const candidate={files:selection.files.concat(incoming.files),folders:Array.from(new Set(selection.folders.concat(incoming.folders)))};
   // The service reserves space for the actual timestamp/uploader name before any write.
   validateSelection(candidate,route?route.IMFolderRoot:'/intake');
   setSelection(candidate);setError('');
  }catch(e){setError(e instanceof Error?e.message:'The selection could not be added.');}
 }
 async function drop(event:React.DragEvent):Promise<void>{
  event.preventDefault();if(lock.current||result||reading)return;setReading(true);setError('');
  try{const selection=await droppedFiles(event.dataTransfer);if(mounted.current)merge(selection);}
  catch(e){if(mounted.current)setError(e instanceof Error?e.message:'These files could not be read.');}
  finally{if(mounted.current)setReading(false);}
 }
 async function upload():Promise<void>{
  if(lock.current||!route||result)return;lock.current=true;cancel.current=false;setBusy(true);setError('');
  try{const outcome=await api.upload(route,selection,metadata,next=>{if(mounted.current)setRows(next);},()=>cancel.current);if(mounted.current){setResult(outcome);if(outcome.error)setError(outcome.error);void readReceipts();}}
  catch(e){if(mounted.current)setError(e instanceof Error?e.message:'Upload could not start.');}
  finally{lock.current=false;if(mounted.current)setBusy(false);}
 }
 const uploaded=rows.filter(r=>r.state==='Uploaded').length;
 const routeOptions=routes.map(r=>({key:r.Id,text:r.Title}));
 return <ThemeProvider theme={theme}><section className={styles.intake} aria-label="Intake submissions">
  <header><span className={styles.eyebrow}>Institutional Memory</span><h2>Submit documents</h2><p>Choose your subsidiary, add files or folders, then review the upload.</p></header>
  {loading?<div aria-label="Loading intake destinations"><Shimmer/><Shimmer/><Shimmer/></div>:<>
   {error&&<MessageBar messageBarType={MessageBarType.error} role="alert">{error}</MessageBar>}
   {!routes.length?<div className={styles.empty}><h3>No authorised intake folder</h3><p>Your account has no available upload destination. Contact your site owner to check onboarding.</p><DefaultButton text="Refresh destinations" onClick={()=>void refresh()} disabled={busy}/></div>:<div className={styles.workspace}>
    <div><h3>Upload to intake</h3>
     <Dropdown label="Subsidiary" required options={routeOptions} selectedKey={routeId===undefined?null:routeId} placeholder="Select subsidiary" disabled={busy||reading||!!result} onChange={(_,option)=>{const id=Number(option!.key);if(id===routeId)return;if(dirty)setPendingRoute(id);else{setRouteId(id);setReceipts([]);}}}/>
     <p className={styles.helper}>{routes.length===1?'Only your authorised subsidiary is available.':'Only folders where SharePoint permits you to upload are shown.'}</p>
     <div className={styles.destination}><span>Destination</span><strong>{route?'Intake / '+route.Title:'Select a subsidiary'}</strong></div>
     <div className={styles.dropzone} onDragOver={event=>event.preventDefault()} onDrop={event=>void drop(event)} aria-busy={reading}>
      <h4>Keep your folder structure</h4><p>Drop files or folders here, or add them using the buttons. You can add several folders to the same queue.</p>
      <div className={styles.actions}><DefaultButton text="Add files" disabled={!route||busy||reading||!!result} onClick={()=>fileInput.current!.click()}/><DefaultButton text="Add folder" disabled={!route||busy||reading||!!result} onClick={()=>folderInput.current!.click()}/></div>
      <input ref={fileInput} type="file" multiple hidden aria-label="Select files" onChange={event=>{if(event.target.files)merge(pickedFiles(event.target.files));event.target.value='';}}/>
      <input ref={element=>{(folderInput as React.MutableRefObject<HTMLInputElement|null>).current=element;if(element)element.setAttribute('webkitdirectory','');}} type="file" multiple hidden aria-label="Select folder" onChange={event=>{if(event.target.files)merge(pickedFiles(event.target.files));event.target.value='';}}/>
      <p className={styles.helper}>Up to 500 files, 250 MiB per file and 2 GiB per batch. Folder pickers include folders containing files. Drag-and-drop also preserves empty folders where your browser supports it.</p>
      {reading&&<ProgressIndicator label="Reading selected folders"/>}
     </div>
     <div className={styles.metadata}>
      <Dropdown label="Document type" options={[{key:'',text:'Choose later'},...(schema?.documentTypes||[]).map(text=>({key:text,text}))]} selectedKey={metadata.documentType} disabled={busy||!!result} onChange={(_,option)=>setMetadata({...metadata,documentType:String(option!.key)})}/>
      <Dropdown label="Classification" options={[{key:'',text:'Choose later'},...(schema?.classifications||[]).map(text=>({key:text,text}))]} selectedKey={metadata.classification} disabled={busy||!!result} onChange={(_,option)=>setMetadata({...metadata,classification:String(option!.key)})}/>
      <TextField label="Process name" value={metadata.processName} maxLength={255} disabled={busy||!!result} onChange={(_,value)=>setMetadata({...metadata,processName:value||''})}/>
     </div>
     <TextField label="Reason for submission" multiline rows={2} value={metadata.reason} maxLength={10000} disabled={busy||!!result} description="Optional context for the documentation champion." onChange={(_,value)=>setMetadata({...metadata,reason:value||''})}/>
     <div className={styles.queueHeader}><h4>Upload queue</h4><span>{selection.files.length} files · {selection.folders.length} folders · {formatBytes(selection.files.reduce((sum,row)=>sum+row.file.size,0))}</span></div>
     {!selection.files.length&&!selection.folders.length?<p className={styles.empty}>No files added yet. Your files stay on this device until you start the upload.</p>:<ul className={styles.queue} aria-label="Selected uploads">{(rows.length?rows:selection.files.map(row=>({...row,state:'Ready',progress:0} as UploadRow))).map(row=><li key={row.path}><div className={styles.row}><strong>{row.path}</strong><span>{row.state}</span></div>{row.state==='Uploading'&&<ProgressIndicator percentComplete={row.progress} ariaValueText={Math.round(row.progress*100)+' percent uploaded'}/ >}{row.error&&<p role="alert" className={styles.fieldError}>{row.error}</p>}{!busy&&!result&&<DefaultButton text="Remove" ariaLabel={'Remove '+row.path} onClick={()=>setSelection({...selection,files:selection.files.filter(file=>file.path!==row.path)})}/>}</li>)}{selection.folders.length>0&&<li className={styles.helper}>Folder paths are retained, including empty folders. <DefaultButton text="Clear queue" disabled={busy||!!result} onClick={()=>setSelection(blank())}/></li>}</ul>}
     {result&&<MessageBar messageBarType={result.finalised&&uploaded===selection.files.length?MessageBarType.success:MessageBarType.warning}>
      {uploaded} of {selection.files.length} files verified uploaded. {result.finalised?'The batch is finalised. Receipts and notification processing may take a moment.':'The batch needs verification before receipt processing. Successful files remain saved.'} {result.batch.itemId>0&&<Link href={result.batch.path} target="_blank" rel="noopener noreferrer">Open this intake batch</Link>} {rows.some(row=>row.state==='Needs verification')&&'Inspect interrupted files before retrying; files are never overwritten automatically.'}
     </MessageBar>}
     <div className={styles.footer}><span aria-live="polite">{busy?uploaded+' files verified uploaded':'Review the destination before uploading.'}</span><div className={styles.actions}>{busy&&<DefaultButton text="Cancel remaining" onClick={()=>{cancel.current=true;}}/>}{result&&rows.some(row=>row.state==='Not uploaded')&&<DefaultButton text="Queue unattempted files" onClick={()=>{const files=rows.filter(row=>row.state==='Not uploaded').map(row=>({file:row.file,path:row.path}));setSelection({files,folders:[]});setRows([]);setResult(undefined);setError('');}}/>}{result&&<DefaultButton text="Start another batch" onClick={reset}/>}<PrimaryButton text={busy?'Uploading…':'Upload to intake'} disabled={!route||!schema||busy||reading||!!result||(!selection.files.length&&!selection.folders.length)} onClick={()=>void upload()}/></div></div>
    </div>
    <aside><h3>What happens next</h3><ol><li><strong>Files go to your intake</strong><p>Your existing SharePoint permissions apply to every folder and file.</p></li><li><strong>Each file gets a receipt</strong><p>Verified uploads appear in your subsidiary’s submission records.</p></li><li><strong>One batch alert</strong><p>Your business head receives one summary after verification. Sustainability alerts remain off.</p></li></ol><p className={styles.helper}>Existing files are never silently overwritten. Closing this page stops browser uploads.</p>{route&&<Link href={route.IMFolderRoot} target="_blank" rel="noopener noreferrer">Open your intake folder</Link>}</aside>
   </div>}
   {route&&<section className={styles.receipts} aria-label="Recent submission receipts"><div className={styles.queueHeader}><h3>Recent submissions</h3><DefaultButton text="Refresh receipts" onClick={()=>void readReceipts()}/></div>{receiptError?<MessageBar messageBarType={MessageBarType.warning}>{receiptError} Saved files are not affected.</MessageBar>:!receipts.length?<p>No receipt is available yet. New uploads appear after verification.</p>:<ul>{receipts.map(receipt=>{const href=currentReceiptLink(receipt.IMCurrentFilePath,route)||(receipt.IMFileUrl&&receiptLink(receipt.IMFileUrl.Url,route))||receiptPathLink(receipt.IMRelativePath,route);return <li key={receipt.Id}><strong>{href?<Link href={href} target="_blank" rel="noopener noreferrer">{receipt.IMRelativePath||receipt.Title}</Link>:receipt.IMRelativePath||receipt.Title}</strong><span>{receipt.IMReviewState||receipt.IMUploadOutcome||receipt.IMNotificationState||'Pending verification'} · {new Intl.DateTimeFormat('en-GB',{timeZone:'Africa/Lagos',year:'numeric',month:'short',day:'numeric',hour:'2-digit',minute:'2-digit',hour12:false}).format(new Date(receipt.IMUploadedAt||receipt.Created))} WAT</span>{Number.isSafeInteger(receipt.IMReviewRecordId)&&receipt.IMReviewRecordId!>0&&<Link href={'/sites/CSH-InstitutionalMemory/SitePages/Metadata-Filing-Register.aspx?recordId='+receipt.IMReviewRecordId}>View review</Link>}</li>;})}</ul>}</section>}
  </>}
  <Dialog hidden={pendingRoute===undefined} onDismiss={()=>setPendingRoute(undefined)} dialogContentProps={{type:DialogType.normal,title:'Change subsidiary?',subText:'This clears the files and folders in your current queue. No queued files have been uploaded.'}} modalProps={{isBlocking:true}}><DialogFooter><PrimaryButton text="Clear queue and change" onClick={()=>{reset();setRouteId(pendingRoute);setPendingRoute(undefined);setReceipts([]);}}/><DefaultButton text="Keep current queue" onClick={()=>setPendingRoute(undefined)}/></DialogFooter></Dialog>
 </section></ThemeProvider>;
}

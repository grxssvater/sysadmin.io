import * as React from 'react';
import { DefaultButton, PrimaryButton, DetailsList, SelectionMode, IColumn, SearchBox, Dropdown, IDropdownOption, Panel, PanelType, TextField, DatePicker, Checkbox, MessageBar, MessageBarType, Shimmer, Link, Dialog, DialogFooter, DialogType, ThemeProvider, ITheme } from '@fluentui/react';
import { Attachment, FieldSchema, FieldValue, RegisterSchema, RegisterService, VersionRecord } from '../../../shared/contracts';
import { draftValues, errorText, fromWatInput, toWatInput, permissions, readableField, validate, watLabel } from '../../../shared/registerLogic';
import { filterAccess, AccessFilters, recordedRoles, sortAccess, SiteAccessRecord } from '../../../shared/siteAccessRegister';
import styles from './SiteAccessRegister.module.scss';

interface Props { service: RegisterService<SiteAccessRecord>; theme?: ITheme; }
const emptyFilters:AccessFilters={search:'',subsidiary:'',role:'',scope:'',audit:''};
const groups=[
  {title:'Identity and responsibility',fields:['Title','IMUserEmail','IMSubsidiary','IMIsBusinessHead','IMSiteRole']},
  {title:'Recorded access',fields:['IMAccessScope','IMAccessibleLibraries','IMAccessibleFolders']},
  {title:'Group memberships and audit',fields:['IMSharePointGroups','IMAudienceGroups','IMLastAuditDate']}
];

function AuditDateField(props:{field:FieldSchema;value:FieldValue;disabled:boolean;error?:string;onChange(value:FieldValue):void}):React.ReactElement {
  const [date,setDate]=React.useState<Date>();
  const [time,setTime]=React.useState('09:00');
  const format=(value?:Date):string=>value ? value.getFullYear()+'-'+String(value.getMonth()+1).padStart(2,'0')+'-'+String(value.getDate()).padStart(2,'0') : '';
  React.useEffect(()=>{
    const input=toWatInput(props.value?String(props.value):undefined);
    if(input){const parts=input.slice(0,10).split('-').map(Number);setDate(new Date(parts[0],parts[1]-1,parts[2]));setTime(input.slice(11,16));}
    else if(!props.value){setDate(undefined);setTime('09:00');}
  },[props.value]);
  const commit=(next:Date|undefined,clock:string):void=>{
    if(!next){props.onChange(clock && clock!=='09:00'?'invalid audit date':null);return;}
    if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(clock)){props.onChange('invalid audit time');return;}
    props.onChange(fromWatInput(format(next)+'T'+clock));
  };
  return <div><DatePicker label={props.field.Title} isRequired={props.field.Required} disabled={props.disabled} value={date} placeholder="Choose a date" formatDate={format}
    onSelectDate={next=>{const chosen=next||undefined;setDate(chosen);commit(chosen,time);}}/>
    <TextField label="Audit time (WAT)" disabled={props.disabled} value={time} placeholder="HH:mm" description="24-hour time in WAT (UTC+1)" onChange={(_,clock)=>{setTime(clock||'');commit(date,clock||'');}}/>
    {props.error&&<p role="alert" className={styles.fieldError}>{props.error}</p>}
    {date&&!props.field.Required&&<DefaultButton text="Clear audit date" disabled={props.disabled} onClick={()=>{setDate(undefined);props.onChange(null);}}/>}
  </div>;
}

export default function SiteAccessRegister({service,theme}:Props): React.ReactElement {
  const [schema,setSchema] = React.useState<RegisterSchema>();
  const [records,setRecords] = React.useState<SiteAccessRecord[]>([]);
  const [loading,setLoading] = React.useState(true);
  const [error,setError] = React.useState('');
  const [notice,setNotice] = React.useState('');
  const [filters,setFilters] = React.useState<AccessFilters>(emptyFilters);
  const [sort,setSort] = React.useState({key:'Title',descending:false});
  const [open,setOpen] = React.useState(false);
  const [editing,setEditing] = React.useState(false);
  const [original,setOriginal] = React.useState<SiteAccessRecord>();
  const [values,setValues] = React.useState<Record<string,FieldValue>>({});
  const [errors,setErrors] = React.useState<Record<string,string>>({});
  const [panelError,setPanelError] = React.useState('');
  const [panelLoading,setPanelLoading] = React.useState(false);
  const [saving,setSaving] = React.useState(false);
  const [files,setFiles] = React.useState<File[]>([]);
  const [removed,setRemoved] = React.useState<Attachment[]>([]);
  const [history,setHistory] = React.useState<VersionRecord[] | undefined>();
  const [dialog,setDialog] = React.useState<'discard'|'recycle'|undefined>();
  const loadSequence = React.useRef(0);
  const openingSequence = React.useRef(0);
  const saveLock = React.useRef(false);
  // Keep the initial service instance stable across host theme changes.
  const api = React.useRef(service).current;
  const dirty = editing && (JSON.stringify(values) !== JSON.stringify(draftValues(schema ? schema.fields : [],original)) || files.length > 0 || removed.length > 0);
  const itemPermissions = permissions(original && original.EffectiveBasePermissions);

  async function refresh():Promise<void> {
    const generation = ++loadSequence.current; setLoading(true);setError('');
    try {const contract = await api.schema();const items = await api.records();if(generation===loadSequence.current){setSchema(contract);setRecords(items);}}
    catch(e){if(generation===loadSequence.current)setError(errorText(e));}
    finally {if(generation===loadSequence.current)setLoading(false);}
  }
  React.useEffect(()=>{void refresh();return ()=>{loadSequence.current++;openingSequence.current++;};},[api]);
  React.useEffect(()=>{
    const warn = (event:BeforeUnloadEvent):void=>{if(dirty){event.preventDefault();event.returnValue='';}};
    window.addEventListener('beforeunload',warn);return ()=>window.removeEventListener('beforeunload',warn);
  },[dirty]);

  function setValue(key:string,value:FieldValue):void {setValues(previous=>({...previous,[key]:value}));setErrors(previous=>({...previous,[key]:''}));}
  function close():void {openingSequence.current++;setOpen(false);setDialog(undefined);setPanelError('');setFiles([]);setRemoved([]);setHistory(undefined);}
  function dismiss():void {if(saving || dialog)return;if(dirty)setDialog('discard');else close();}
  async function show(item?:SiteAccessRecord):Promise<void> {
    const generation=++openingSequence.current;
    setOpen(true);setEditing(!item);setOriginal(undefined);setErrors({});setPanelError('');setFiles([]);setRemoved([]);setHistory(undefined);
    if(!item){setValues(draftValues(schema!.fields));return;}
    setPanelLoading(true);
    try {const fresh=await api.record(item.Id);if(generation===openingSequence.current){setOriginal(fresh);setValues(draftValues(schema!.fields,fresh));}}
    catch(e){if(generation===openingSequence.current)setPanelError(errorText(e));}
    finally{if(generation===openingSequence.current)setPanelLoading(false);}
  }
  async function refreshVersion():Promise<void> {
    if(!original)return;setPanelLoading(true);setPanelError('');
    try {
      const fresh=await api.record(original.Id);
      const old=draftValues(schema!.fields,original),next=draftValues(schema!.fields,fresh);
      Object.keys(values).forEach(key=>{if(JSON.stringify(values[key])!==JSON.stringify(old[key]))next[key]=values[key];});
      setOriginal(fresh);setValues(next);setHistory(undefined);
      setNotice('The latest record version is loaded. Your changed fields were kept. Review them before saving.');
    }catch(e){setPanelError(errorText(e));}finally{setPanelLoading(false);}
  }
  async function save():Promise<void> {
    if(saveLock.current || !schema)return;
    const invalid=validate(schema.fields,values);setErrors(invalid);
    if(Object.keys(invalid).length){setPanelError('Complete the highlighted fields before saving.');return;}
    saveLock.current=true;setSaving(true);setPanelError('');
    try {
      const result=await api.save(values,original,files,removed);
      setOriginal(result.record);setValues(draftValues(schema.fields,result.record));
      setFiles(files.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='add'&&failure.name===f.name)));
      setRemoved(removed.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='remove'&&failure.name===f.FileName)));
      if(result.attachmentFailures.length){setPanelError('Record saved. These attachment changes did not complete: '+result.attachmentFailures.map(f=>f.operation+' '+f.name).join(', ')+'. Refresh the record version, review its attachments, then retry only the remaining changes.');}
      else {setEditing(false);setNotice('Access record saved.');}
      if(!result.record.EffectiveBasePermissions)setPanelError('Record saved. Refresh its version to verify permissions and view the latest attachments before editing again.');
      await refresh();
    }catch(e){setPanelError(errorText(e));}finally{setSaving(false);saveLock.current=false;}
  }
  async function recycle():Promise<void> {
    if(!original || saveLock.current)return;saveLock.current=true;setSaving(true);setDialog(undefined);
    try{await api.recycle(original);close();setNotice('Access record moved to the SharePoint recycle bin.');await refresh();}
    catch(e){setPanelError(errorText(e));}finally{setSaving(false);saveLock.current=false;}
  }
  function addFiles(event:React.ChangeEvent<HTMLInputElement>):void {
    const incoming=Array.from(event.target.files || []);
    const existing=(original && original.AttachmentFiles || []).filter(a=>!removed.some(r=>r.FileName===a.FileName)).map(a=>a.FileName.toLocaleLowerCase());
    const chosen=files.slice();let duplicate=false;
    incoming.forEach(file=>{if(existing.indexOf(file.name.toLocaleLowerCase())>=0 || chosen.some(f=>f.name.toLocaleLowerCase()===file.name.toLocaleLowerCase()))duplicate=true;else chosen.push(file);});
    setFiles(chosen);if(duplicate)setPanelError('An attachment with this name already exists or is queued. Rename the new file, or remove the existing attachment first.');
    event.target.value='';
  }
  const options=(field:string,label:string):IDropdownOption[]=>[{key:'',text:'All '+label},...(schema?.fields.find(f=>f.InternalName===field)?.Choices || []).map(value=>({key:value,text:value}))];
  const filtered=sortAccess(filterAccess(records,filters),sort.key,sort.descending);
  const columns:IColumn[]=[
    {key:'Title',name:'Person',minWidth:180,isResizable:true,onRender:(item:SiteAccessRecord)=><div><Link onClick={()=>void show(item)}>{item.Title}</Link><div className={styles.secondary}>{item.IMUserEmail||'Email not recorded'}</div></div>},
    {key:'IMSubsidiary',name:'Subsidiary',minWidth:150,isResizable:true},
    {key:'IMSiteRole',name:'Role and responsibility',minWidth:210,isResizable:true,onRender:(item:SiteAccessRecord)=>recordedRoles(item)},
    {key:'IMAccessScope',name:'Scope',minWidth:155,onRender:(item:SiteAccessRecord)=><span className={styles.status}>{item.IMAccessScope||'Not recorded'}</span>},
    {key:'IMLastAuditDate',name:'Last audit (WAT)',minWidth:190,onRender:(item:SiteAccessRecord)=>watLabel(item.IMLastAuditDate)}
  ].map(column=>({...column,fieldName:column.key,isSorted:sort.key===column.key,isSortedDescending:sort.descending,onColumnClick:()=>setSort({key:column.key,descending:sort.key===column.key?!sort.descending:false})}));

  function fieldControl(field:FieldSchema):React.ReactElement {
    const value=values[field.InternalName];const disabled=saving || panelLoading;
    const common={label:field.Title,required:field.Required,disabled,errorMessage:errors[field.InternalName]};
    if(field.TypeAsString==='Choice')return <Dropdown {...common} selectedKey={value===null?undefined:String(value)} placeholder="Choose an option" options={[
      ...(!field.Required?[{key:'',text:'Not set'}]:[]),...(field.Choices||[]).map(choice=>({key:choice,text:choice}))
    ]} onChange={(_,option)=>setValue(field.InternalName,option?.key ? String(option.key) : null)} />;
    if(field.TypeAsString==='Boolean')return <Checkbox label={field.Title} checked={value===true} disabled={disabled} onChange={(_,checked)=>setValue(field.InternalName,checked===true)} />;
    if(field.TypeAsString==='DateTime')return <AuditDateField field={field} value={value} disabled={disabled} error={errors[field.InternalName]} onChange={next=>setValue(field.InternalName,next)}/>;
    if(field.TypeAsString==='Note')return <TextField {...common} multiline rows={6} value={value===null||value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
    return <TextField {...common} maxLength={field.MaxLength} value={value===null || value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
  }
  function displayValue(field:FieldSchema,value:unknown):React.ReactNode {
    if(field.TypeAsString==='Boolean')return value===true?'Yes':'No';
    const display=readableField(field,value);
    return display.url?<Link href={display.url} target="_blank" rel="noopener noreferrer">{display.text}</Link>:display.text;
  }
  const canSave=!!schema && (original?itemPermissions.edit && !!(original['@odata.etag']||original['odata.etag']):schema.permissions.add);
  return <ThemeProvider theme={theme}><section className={styles.register} aria-label="Site Access Control Register">
    <header className={styles.header}><div><div className={styles.eyebrow}>Institutional Memory</div><h2>Site Access Control Register</h2><p>Find recorded access, understand its scope, and keep the audit trail current.</p></div>
      {schema?.permissions.add && <PrimaryButton text="New access record" iconProps={{iconName:'Add'}} onClick={()=>void show()} disabled={loading}/>}</header>
    <div className={styles.inventoryNote}><strong>Recorded access inventory</strong><span>These records describe access. Saving a record does not grant or remove permissions, and an audit date is the date recorded by an administrator.</span></div>
    {notice && <MessageBar onDismiss={()=>setNotice('')} aria-live="polite">{notice}</MessageBar>}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}<DefaultButton text="Refresh" onClick={()=>void refresh()}/></MessageBar>}
    <div className={styles.toolbar}><SearchBox ariaLabel="Search access records" placeholder="Search names, emails, groups or recorded access" value={filters.search} onChange={(_,search)=>setFilters({...filters,search:search||''})}/>
      <DefaultButton text="Refresh" iconProps={{iconName:'Refresh'}} onClick={()=>void refresh()} disabled={loading}/></div>
    <div className={styles.queues} aria-label="Access views">
      <DefaultButton text="All records" aria-pressed={!filters.scope&&!filters.audit} onClick={()=>setFilters({...filters,scope:'',audit:''})}/>
      <DefaultButton text="Subsidiary isolated" aria-pressed={filters.scope==='Subsidiary Isolated'} onClick={()=>setFilters({...filters,scope:'Subsidiary Isolated',audit:''})}/>
      <DefaultButton text="Global scope" aria-pressed={filters.scope==='Global Tenant'} onClick={()=>setFilters({...filters,scope:'Global Tenant',audit:''})}/>
      <DefaultButton text="No audit recorded" aria-pressed={filters.audit==='missing'} onClick={()=>setFilters({...filters,scope:'',audit:'missing'})}/>
    </div>
    <div className={styles.filters}>
      {([{key:'subsidiary',field:'IMSubsidiary',label:'Subsidiary',all:'subsidiaries'},{key:'role',field:'IMSiteRole',label:'Role or responsibility',all:'roles'},{key:'scope',field:'IMAccessScope',label:'Access scope',all:'scopes'}] as const).map(filter=><Dropdown key={filter.key} label={filter.label} selectedKey={filters[filter.key]} options={filter.key==='role'?[...options(filter.field,filter.all).slice(0,1),{key:'Business Head',text:'Business Head'},...options(filter.field,filter.all).slice(1)]:options(filter.field,filter.all)} onChange={(_,option)=>setFilters({...filters,[filter.key]:String(option!.key)})}/>)}
      <Dropdown label="Audit date" selectedKey={filters.audit} options={[{key:'',text:'All records'},{key:'missing',text:'No audit recorded'},{key:'recorded',text:'Audit date recorded'}]} onChange={(_,option)=>setFilters({...filters,audit:String(option!.key)})}/>
      {Object.values(filters).some(Boolean)&&<DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>}
    </div>
    {loading?<div className={styles.loading} role="status" aria-label="Loading access records"><Shimmer/><Shimmer/><Shimmer/></div>:!error && <>
      <div className={styles.resultCount} aria-live="polite">{filtered.length} {filtered.length===1?'access record':'access records'}{filtered.length!==records.length?' matching filters':''}</div>
      {!filtered.length?<div className={styles.empty}><div className={styles.emptyMark} aria-hidden="true">R</div><h3>{records.length?'No matching access records':'Start the access inventory'}</h3><p>{records.length?'Try another search or clear the filters.':'Record a person and their approved access details. Changing this inventory does not change actual access.'}</p>
        {records.length?<DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>:schema?.permissions.add?<PrimaryButton text="Create the first access record" onClick={()=>void show()}/>:<p>Your access allows you to read access records when they are added.</p>}</div>:<>
        <div className={styles.desktop}><DetailsList items={filtered} columns={columns} selectionMode={SelectionMode.none} onItemInvoked={item=>void show(item)} ariaLabelForGrid="Recorded site access"/></div>
        <div className={styles.mobile}><Dropdown label="Sort access records" selectedKey={sort.key} options={columns.map(column=>({key:column.key,text:column.name}))} onChange={(_,option)=>setSort({key:String(option!.key),descending:false})}/><DefaultButton text={sort.descending?'Descending':'Ascending'} onClick={()=>setSort({...sort,descending:!sort.descending})}/>
          {filtered.map(item=><article key={item.Id} className={styles.mobileRecord}><Link onClick={()=>void show(item)}>{item.Title}</Link><p>{item.IMUserEmail||'Email not recorded'}</p><dl><dt>Subsidiary</dt><dd>{item.IMSubsidiary||'Not recorded'}</dd><dt>Role and responsibility</dt><dd>{recordedRoles(item)}</dd><dt>Scope</dt><dd>{item.IMAccessScope||'Not recorded'}</dd><dt>Last audit</dt><dd>{watLabel(item.IMLastAuditDate)}</dd></dl></article>)}</div>
      </>}
    </>}
    <footer className={styles.footer}>SharePoint permissions govern access. Recorded roles and groups are inventory data; use the approved administration process to change actual access. <Link href={schema?schema.rootUrl+'/AllItems.aspx':'./../Lists/Site%20Access%20Control%20Register/AllItems.aspx'}>Open original register</Link></footer>
    <Panel isOpen={open} type={PanelType.medium} headerText={editing?(original?'Edit access record':'New access record'):(original?.Title||'Access record details')} onDismiss={dismiss} closeButtonAriaLabel="Close access record" isBlocking isFooterAtBottom
      onRenderFooterContent={()=>panelLoading?null:<div className={styles.actions}>
        {editing?<><PrimaryButton text={saving?'Saving…':'Save access record'} onClick={()=>void save()} disabled={saving || !canSave}/><DefaultButton text="Cancel" onClick={dismiss} disabled={saving}/></>:<>
          {itemPermissions.edit && <PrimaryButton text="Edit access record" onClick={()=>{setEditing(true);setHistory(undefined);}}/>}
          {schema?.versions && itemPermissions.versions && <DefaultButton text="Version history" onClick={()=>{setPanelLoading(true);api.versions(original!.Id).then(setHistory).catch(e=>setPanelError(errorText(e))).finally(()=>setPanelLoading(false));}}/>}
          {itemPermissions.remove && <DefaultButton text="Recycle access record" onClick={()=>setDialog('recycle')}/>}</>}
      </div>}>
      {panelError && <MessageBar messageBarType={MessageBarType.error} isMultiline>{panelError}{original&&<DefaultButton text="Refresh record version" disabled={saving} onClick={()=>void refreshVersion()}/>}</MessageBar>}
      {panelLoading?<div className={styles.loading} role="status" aria-label="Loading access record"><Shimmer/><Shimmer/><Shimmer/></div>:<>
        {schema && (editing || original) && groups.map(group=><section key={group.title} className={styles.formGroup}><h3>{group.title}</h3><div className={styles.formFields}>{group.fields.map(name=>schema.fields.find(f=>f.InternalName===name)).filter((f):f is FieldSchema=>!!f).map(field=><div key={field.InternalName}>{editing?fieldControl(field):<dl><dt>{field.Title}</dt><dd>{displayValue(field,values[field.InternalName])}</dd></dl>}</div>)}</div></section>)}
        {schema?.attachments && (editing || original) && <section className={styles.formGroup}><h3>Attachments</h3><ul className={styles.attachments}>
          {(original?.AttachmentFiles||[]).filter(a=>!removed.some(r=>r.FileName===a.FileName)).map(attachment=><li key={attachment.FileName}><Link href={attachment.ServerRelativeUrl} target="_blank" rel="noopener noreferrer">{attachment.FileName}</Link>{editing&&<DefaultButton text="Remove" ariaLabel={'Remove '+attachment.FileName} disabled={saving} onClick={()=>setRemoved([...removed,attachment])}/>}</li>)}
          {files.map(file=><li key={file.name}><span>{file.name} <span className={styles.secondary}>(ready to upload)</span></span><DefaultButton text="Remove" ariaLabel={'Remove queued '+file.name} disabled={saving} onClick={()=>setFiles(files.filter(f=>f!==file))}/></li>)}
        </ul>{removed.length>0&&<p>{removed.length} attachment removal(s) pending. <Link onClick={()=>setRemoved([])}>Undo removals</Link></p>}
          {editing?<><label className={styles.fileLabel} htmlFor="site-access-attachments">Add attachments</label><input id="site-access-attachments" type="file" multiple onChange={addFiles} disabled={saving}/><p className={styles.secondary}>Attachments upload after the record saves. SharePoint applies its file restrictions.</p></>:!original?.AttachmentFiles?.length&&<p>No attachments.</p>}</section>}
        {history && <section className={styles.formGroup}><h3>Version history</h3>{history.length?history.map(version=><details key={version.VersionLabel}><summary>Version {version.VersionLabel} · {watLabel(version.Created)} · {version.CreatedBy?.Title||'SharePoint'}</summary><dl>{schema!.fields.map(field=><React.Fragment key={field.InternalName}><dt>{field.Title}</dt><dd>{displayValue(field,version[field.InternalName])}</dd></React.Fragment>)}</dl></details>):<p>No previous versions.</p>}</section>}
      </>}
    </Panel>
    <Dialog hidden={!dialog} onDismiss={()=>!saving&&setDialog(undefined)} dialogContentProps={{type:DialogType.normal,title:dialog==='recycle'?'Recycle this access record?':'Discard unsaved changes?',subText:dialog==='recycle'?'The record and its attachments will move to the SharePoint recycle bin.':'Your unsaved field and attachment changes will be discarded.'}} modalProps={{isBlocking:true}}><DialogFooter><PrimaryButton text={dialog==='recycle'?'Recycle access record':'Discard changes'} disabled={saving} onClick={()=>dialog==='recycle'?void recycle():close()}/><DefaultButton text="Keep working" onClick={()=>setDialog(undefined)}/></DialogFooter></Dialog>
  </section></ThemeProvider>;
}

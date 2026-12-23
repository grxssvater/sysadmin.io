import * as React from 'react';
import PersonField from '../../../shared/components/PersonField';
import { DefaultButton, PrimaryButton, DetailsList, SelectionMode, IColumn, SearchBox, Dropdown, IDropdownOption, Panel, PanelType, TextField, MessageBar, MessageBarType, Shimmer, Link, Dialog, DialogFooter, DialogType, ThemeProvider, ITheme } from '@fluentui/react';
import { Attachment, FieldSchema, FieldValue, Person, KeyManRiskRecord, RegisterSchema, RegisterService, VersionRecord } from '../../../shared/contracts';
import { draftValues, errorText, permissions, readableField, validate, watLabel } from '../../../shared/registerLogic';
import { filterRisks, RiskFilters } from '../../../shared/keyManRisk';
import styles from './KeyManRisk.module.scss';

interface Props { service: RegisterService<KeyManRiskRecord>; theme?: ITheme; }
const emptyFilters: RiskFilters = {search:'',team:'',dependency:'',rating:'',status:'',owner:''};
const groups = [
  {title:'Dependency information',fields:['Title','IMCriticalRolePerson','IMPilotTeam','IMRelatedProcess','IMDependencyLevel']},
  {title:'Impact and mitigation',fields:['IMImpactIfUnavailable','IMBackupOwner','IMMitigationPlan','IMRiskRating']},
  {title:'Classification',fields:['IMStatus','IMBusinessUnit']}
];

export default function KeyManRisk({service,theme}:Props): React.ReactElement {
  const [schema,setSchema] = React.useState<RegisterSchema>();
  const [records,setRecords] = React.useState<KeyManRiskRecord[]>([]);
  const [loading,setLoading] = React.useState(true);
  const [error,setError] = React.useState('');
  const [notice,setNotice] = React.useState('');
  const [filters,setFilters] = React.useState<RiskFilters>(emptyFilters);
  const [sort,setSort] = React.useState({key:'IMCriticalRolePerson',descending:false});
  const [open,setOpen] = React.useState(false);
  const [editing,setEditing] = React.useState(false);
  const [original,setOriginal] = React.useState<KeyManRiskRecord>();
  const [values,setValues] = React.useState<Record<string,FieldValue>>({});
  const [errors,setErrors] = React.useState<Record<string,string>>({});
  const [panelError,setPanelError] = React.useState('');
  const [panelLoading,setPanelLoading] = React.useState(false);
  const [saving,setSaving] = React.useState(false);
  const [resolving,setResolving] = React.useState(0);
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
  function dismiss():void {if(saving || resolving || dialog)return;if(dirty)setDialog('discard');else close();}
  async function show(item?:KeyManRiskRecord):Promise<void> {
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
    if(saveLock.current || !schema || resolving)return;
    const invalid=validate(schema.fields,values);setErrors(invalid);
    if(Object.keys(invalid).length){setPanelError('Complete the highlighted fields before saving.');return;}
    saveLock.current=true;setSaving(true);setPanelError('');
    try {
      const result=await api.save(values,original,files,removed);
      setOriginal(result.record);setValues(draftValues(schema.fields,result.record));
      setFiles(files.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='add'&&failure.name===f.name)));
      setRemoved(removed.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='remove'&&failure.name===f.FileName)));
      if(result.attachmentFailures.length){setPanelError('Record saved. These attachment changes did not complete: '+result.attachmentFailures.map(f=>f.operation+' '+f.name).join(', ')+'. Refresh the record version, review its attachments, then retry only the remaining changes.');}
      else {setEditing(false);setNotice('Risk saved.');}
      if(!result.record.EffectiveBasePermissions)setPanelError('Record saved. Refresh its version to verify permissions and view the latest attachments before editing again.');
      await refresh();
    }catch(e){setPanelError(errorText(e));}finally{setSaving(false);saveLock.current=false;}
  }
  async function recycle():Promise<void> {
    if(!original || saveLock.current)return;saveLock.current=true;setSaving(true);setDialog(undefined);
    try{await api.recycle(original);close();setNotice('Risk moved to the SharePoint recycle bin.');await refresh();}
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
  const filtered=filterRisks(records,filters).sort((a,b)=>{
    const value=(item:KeyManRiskRecord):string=>sort.key==='IMBackupOwner' ? String(item.IMBackupOwner?.Title||'') : String(item[sort.key]||'');
    return value(a).localeCompare(value(b),undefined,{numeric:true})*(sort.descending?-1:1);
  });
  const columns:IColumn[]=[
    {key:'IMCriticalRolePerson',name:'Critical role / person',minWidth:190,isResizable:true,onRender:(item:KeyManRiskRecord)=><div><Link onClick={()=>void show(item)}>{item.IMCriticalRolePerson}</Link><div className={styles.secondary}>{item.Title}</div></div>},
    {key:'IMPilotTeam',name:'Team',minWidth:140,isResizable:true},
    {key:'IMDependencyLevel',name:'Dependency',minWidth:100},
    {key:'IMRiskRating',name:'Risk rating',minWidth:100,onRender:(item:KeyManRiskRecord)=><span className={styles.status}>{item.IMRiskRating||'Not set'}</span>},
    {key:'IMBackupOwner',name:'Backup owner',minWidth:130,onRender:(item:KeyManRiskRecord)=>item.IMBackupOwner?.Title||'Unassigned'},
    {key:'IMStatus',name:'Status',minWidth:110}
  ].map(column=>({...column,fieldName:column.key,isSorted:sort.key===column.key,isSortedDescending:sort.descending,onColumnClick:()=>setSort({key:column.key,descending:sort.key===column.key?!sort.descending:false})}));

  function fieldControl(field:FieldSchema):React.ReactElement {
    const value=values[field.InternalName];const disabled=saving || panelLoading;
    const common={label:field.Title,required:field.Required,disabled,errorMessage:errors[field.InternalName]};
    if(field.TypeAsString==='Choice')return <Dropdown {...common} selectedKey={value===null?undefined:String(value)} placeholder="Choose an option" options={[
      ...(!field.Required?[{key:'',text:'Not set'}]:[]),...(field.Choices||[]).map(choice=>({key:choice,text:choice}))
    ]} onChange={(_,option)=>setValue(field.InternalName,option?.key ? String(option.key) : null)} />;
    if(field.TypeAsString==='User')return <PersonField field={field} value={value as Person|null} service={api} disabled={disabled} error={errors[field.InternalName]} onChange={person=>setValue(field.InternalName,person)} onPending={pending=>setResolving(count=>count+(pending?1:-1))}/>;
    if(field.TypeAsString==='URL')return <div><TextField {...common} type="url" value={value ? String((value as {Url:string}).Url) : ''} placeholder="https://" onChange={(_,url)=>setValue(field.InternalName,url?{Url:url,Description:value?String((value as {Description:string}).Description||''):''}:null)}/>
      <TextField label="Link description" disabled={disabled || !value} value={value?String((value as {Description:string}).Description||''):''} onChange={(_,description)=>value&&setValue(field.InternalName,{Url:(value as {Url:string}).Url,Description:description||''})}/></div>;
    if(field.TypeAsString==='Note')return <TextField {...common} multiline rows={6} value={value===null||value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
    return <TextField {...common} maxLength={field.MaxLength} value={value===null || value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
  }
  function displayValue(field:FieldSchema,value:unknown):React.ReactNode {
    const display=readableField(field,value);
    return display.url?<Link href={display.url} target="_blank" rel="noopener noreferrer">{display.text}</Link>:display.text;
  }
  const canSave=!!schema && (original?itemPermissions.edit && !!(original['@odata.etag']||original['odata.etag']):schema.permissions.add);
  return <ThemeProvider theme={theme}><section className={styles.register} aria-label="Key-Man Risk Register">
    <header className={styles.header}><div><div className={styles.eyebrow}>Institutional Memory</div><h2>Key-Man Risk Register</h2><p>Identify critical dependencies and keep backup arrangements and mitigation current.</p></div>
      {schema?.permissions.add && <PrimaryButton text="New risk" iconProps={{iconName:'Add'}} onClick={()=>void show()} disabled={loading}/>}</header>
    {notice && <MessageBar onDismiss={()=>setNotice('')} aria-live="polite">{notice}</MessageBar>}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}<DefaultButton text="Refresh" onClick={()=>void refresh()}/></MessageBar>}
    <div className={styles.toolbar}><SearchBox ariaLabel="Search risks" placeholder="Search roles, people, related processes or mitigation" value={filters.search} onChange={(_,search)=>setFilters({...filters,search:search||''})}/>
      <DefaultButton text="Refresh" iconProps={{iconName:'Refresh'}} onClick={()=>void refresh()} disabled={loading}/></div>
    <div className={styles.filters}>
      {([{key:'team',field:'IMPilotTeam',label:'Team',all:'teams'},{key:'rating',field:'IMRiskRating',label:'Risk rating',all:'risk ratings'},{key:'dependency',field:'IMDependencyLevel',label:'Dependency',all:'dependency levels'},{key:'status',field:'IMStatus',label:'Status',all:'statuses'}] as const).map(filter=><Dropdown key={filter.key} label={filter.label} selectedKey={filters[filter.key]} options={options(filter.field,filter.all)} onChange={(_,option)=>setFilters({...filters,[filter.key]:String(option!.key)})}/>)}
      <Dropdown label="Backup owner" selectedKey={filters.owner} options={[{key:'',text:'All backup owners'},...Array.from(new Map(records.filter(r=>r.IMBackupOwner).map(r=>[r.IMBackupOwner!.Id,r.IMBackupOwner!])).values()).map(person=>({key:String(person.Id),text:person.Title}))]} onChange={(_,option)=>setFilters({...filters,owner:String(option!.key)})}/>
      {Object.values(filters).some(Boolean) && <DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>}</div>
    {loading?<div className={styles.loading} role="status" aria-label="Loading risks"><Shimmer/><Shimmer/><Shimmer/></div>:!error && <>
      <div className={styles.resultCount} aria-live="polite">{filtered.length} {filtered.length===1?'risk':'risks'}{filtered.length!==records.length?' matching filters':''}</div>
      {!filtered.length?<div className={styles.empty}><div className={styles.emptyMark} aria-hidden="true">R</div><h3>{records.length?'No matching risks':'Start with one risk'}</h3><p>{records.length?'Try another search or clear the filters.':'Record a critical role or person, its impact, and a practical mitigation plan.'}</p>
        {records.length?<DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>:schema?.permissions.add?<PrimaryButton text="Create the first risk" onClick={()=>void show()}/>:<p>Your access allows you to read risks when they are added.</p>}</div>:<>
        <div className={styles.desktop}><DetailsList items={filtered} columns={columns} selectionMode={SelectionMode.none} onItemInvoked={item=>void show(item)} ariaLabelForGrid="Key-man risks"/></div>
        <div className={styles.mobile}><Dropdown label="Sort risks" selectedKey={sort.key} options={columns.map(column=>({key:column.key,text:column.name}))} onChange={(_,option)=>setSort({key:String(option!.key),descending:false})}/><DefaultButton text={sort.descending?'Descending':'Ascending'} onClick={()=>setSort({...sort,descending:!sort.descending})}/>
          {filtered.map(item=><article key={item.Id} className={styles.mobileRecord}><Link onClick={()=>void show(item)}>{item.IMCriticalRolePerson}</Link><p>{item.IMPilotTeam} · {item.IMDependencyLevel}</p><dl><dt>Owner</dt><dd>{item.IMBackupOwner?.Title||'Unassigned'}</dd><dt>Status</dt><dd>{item.IMStatus||'Not set'}</dd><dt>Risk rating</dt><dd>{item.IMRiskRating||'Not set'}</dd></dl></article>)}</div>
      </>}
    </>}
    <footer className={styles.footer}>SharePoint permissions govern access. Ratings and status are maintained manually.</footer>
    <Panel isOpen={open} type={PanelType.medium} headerText={editing?(original?'Edit risk':'New risk'):(original?.IMCriticalRolePerson||'Risk details')} onDismiss={dismiss} closeButtonAriaLabel="Close risk" isBlocking isFooterAtBottom
      onRenderFooterContent={()=>panelLoading?null:<div className={styles.actions}>
        {editing?<><PrimaryButton text={saving?'Saving…':'Save risk'} onClick={()=>void save()} disabled={saving || resolving>0 || !canSave}/><DefaultButton text="Cancel" onClick={dismiss} disabled={saving || resolving>0}/></>:<>
          {itemPermissions.edit && <PrimaryButton text="Edit risk" onClick={()=>{setEditing(true);setHistory(undefined);}}/>}
          {schema?.versions && itemPermissions.versions && <DefaultButton text="Version history" onClick={()=>{setPanelLoading(true);api.versions(original!.Id).then(setHistory).catch(e=>setPanelError(errorText(e))).finally(()=>setPanelLoading(false));}}/>}
          {itemPermissions.remove && <DefaultButton text="Recycle risk" onClick={()=>setDialog('recycle')}/>}</>}
      </div>}>
      {panelError && <MessageBar messageBarType={MessageBarType.error} isMultiline>{panelError}{original&&<DefaultButton text="Refresh record version" disabled={saving || resolving>0} onClick={()=>void refreshVersion()}/>}</MessageBar>}
      {panelLoading?<div className={styles.loading} role="status" aria-label="Loading risk"><Shimmer/><Shimmer/><Shimmer/></div>:<>
        {schema && (editing || original) && groups.map(group=><section key={group.title} className={styles.formGroup}><h3>{group.title}</h3><div className={styles.formFields}>{group.fields.map(name=>schema.fields.find(f=>f.InternalName===name)).filter((f):f is FieldSchema=>!!f).map(field=><div key={field.InternalName}>{editing?fieldControl(field):<dl><dt>{field.Title}</dt><dd>{displayValue(field,values[field.InternalName])}</dd></dl>}</div>)}</div></section>)}
        {schema?.attachments && (editing || original) && <section className={styles.formGroup}><h3>Attachments</h3><ul className={styles.attachments}>
          {(original?.AttachmentFiles||[]).filter(a=>!removed.some(r=>r.FileName===a.FileName)).map(attachment=><li key={attachment.FileName}><Link href={attachment.ServerRelativeUrl} target="_blank" rel="noopener noreferrer">{attachment.FileName}</Link>{editing&&<DefaultButton text="Remove" ariaLabel={'Remove '+attachment.FileName} disabled={saving} onClick={()=>setRemoved([...removed,attachment])}/>}</li>)}
          {files.map(file=><li key={file.name}><span>{file.name} <span className={styles.secondary}>(ready to upload)</span></span><DefaultButton text="Remove" ariaLabel={'Remove queued '+file.name} disabled={saving} onClick={()=>setFiles(files.filter(f=>f!==file))}/></li>)}
        </ul>{removed.length>0&&<p>{removed.length} attachment removal(s) pending. <Link onClick={()=>setRemoved([])}>Undo removals</Link></p>}
          {editing?<><label className={styles.fileLabel} htmlFor="risk-attachments">Add attachments</label><input id="risk-attachments" type="file" multiple onChange={addFiles} disabled={saving}/><p className={styles.secondary}>Attachments upload after the record saves. SharePoint applies its file restrictions.</p></>:!original?.AttachmentFiles?.length&&<p>No attachments.</p>}</section>}
        {history && <section className={styles.formGroup}><h3>Version history</h3>{history.length?history.map(version=><details key={version.VersionLabel}><summary>Version {version.VersionLabel} · {watLabel(version.Created)} · {version.CreatedBy?.Title||'SharePoint'}</summary><dl>{schema!.fields.map(field=><React.Fragment key={field.InternalName}><dt>{field.Title}</dt><dd>{displayValue(field,version[field.InternalName])}</dd></React.Fragment>)}</dl></details>):<p>No previous versions.</p>}</section>}
      </>}
    </Panel>
    <Dialog hidden={!dialog} onDismiss={()=>!saving&&setDialog(undefined)} dialogContentProps={{type:DialogType.normal,title:dialog==='recycle'?'Recycle this risk?':'Discard unsaved changes?',subText:dialog==='recycle'?'The record and its attachments will move to the SharePoint recycle bin.':'Your unsaved field and attachment changes will be discarded.'}} modalProps={{isBlocking:true}}><DialogFooter><PrimaryButton text={dialog==='recycle'?'Recycle risk':'Discard changes'} disabled={saving} onClick={()=>dialog==='recycle'?void recycle():close()}/><DefaultButton text="Keep working" onClick={()=>setDialog(undefined)}/></DialogFooter></Dialog>
  </section></ThemeProvider>;
}

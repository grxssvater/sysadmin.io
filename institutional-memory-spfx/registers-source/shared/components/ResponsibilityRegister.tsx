import * as React from 'react';
import PersonField from './PersonField';
import { DefaultButton, PrimaryButton, DetailsList, SelectionMode, IColumn, SearchBox, Dropdown, IDropdownOption, Panel, PanelType, TextField, DatePicker, MessageBar, MessageBarType, Shimmer, Link, Dialog, DialogFooter, DialogType, ThemeProvider, ITheme } from '@fluentui/react';
import { Attachment, FieldSchema, FieldValue, Person, RegisterRecord, RegisterSchema, RegisterService, VersionRecord } from '../contracts';
import { errorText, fromWatInput, toWatInput, permissions, readableField, watLabel } from '../registerLogic';
import { ResponsibilityDefinition, ResponsibilityFilters, EMPTY_RESPONSIBILITY_FILTERS, responsibilityDraft, validateResponsibility, responsibilityText, confirmation, filterResponsibilities, sortResponsibilities } from '../responsibilityRegisters';
import styles from './ResponsibilityRegister.module.scss';

interface Props { service:RegisterService<RegisterRecord>; definition:ResponsibilityDefinition; theme?:ITheme; }
const emptyFilters=EMPTY_RESPONSIBILITY_FILTERS;

function CompletionDateField(props:{field:FieldSchema;value:FieldValue;disabled:boolean;error?:string;onChange(value:FieldValue):void}):React.ReactElement {
  const [date,setDate]=React.useState<Date>();
  const [time,setTime]=React.useState('09:00');
  const format=(value?:Date):string=>value ? value.getFullYear()+'-'+String(value.getMonth()+1).padStart(2,'0')+'-'+String(value.getDate()).padStart(2,'0') : '';
  React.useEffect(()=>{
    const input=toWatInput(props.value?String(props.value):undefined);
    if(input){const parts=input.slice(0,10).split('-').map(Number);setDate(new Date(parts[0],parts[1]-1,parts[2]));setTime(input.slice(11,16));}
    else if(!props.value){setDate(undefined);setTime('09:00');}
  },[props.value]);
  const commit=(next:Date|undefined,clock:string):void=>{
    if(!next){props.onChange(clock && clock!=='09:00'?'invalid completion date':null);return;}
    if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(clock)){props.onChange('invalid completion time');return;}
    props.onChange(fromWatInput(format(next)+'T'+clock));
  };
  return <div><DatePicker label={props.field.Title} isRequired={props.field.Required} disabled={props.disabled} value={date} placeholder="Choose a date" formatDate={format}
    onSelectDate={next=>{const chosen=next||undefined;setDate(chosen);commit(chosen,time);}}/>
    <TextField label="Completion time (WAT)" disabled={props.disabled} value={time} placeholder="HH:mm" description="24-hour time in WAT (UTC+1)" onChange={(_,clock)=>{setTime(clock||'');commit(date,clock||'');}}/>
    {props.error&&<p role="alert" className={styles.fieldError}>{props.error}</p>}
    {date&&!props.field.Required&&<DefaultButton text="Clear completion date" disabled={props.disabled} onClick={()=>{setDate(undefined);props.onChange(null);}}/>}
  </div>;
}

export default function ResponsibilityRegister({service,definition,theme}:Props): React.ReactElement {
  const [schema,setSchema] = React.useState<RegisterSchema>();
  const [records,setRecords] = React.useState<RegisterRecord[]>([]);
  const [loading,setLoading] = React.useState(true);
  const [error,setError] = React.useState('');
  const [notice,setNotice] = React.useState('');
  const [filters,setFilters] = React.useState<ResponsibilityFilters>(emptyFilters);
  const [sort,setSort] = React.useState({key:definition.subject,descending:false});
  const [open,setOpen] = React.useState(false);
  const [editing,setEditing] = React.useState(false);
  const [original,setOriginal] = React.useState<RegisterRecord>();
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
  const dirty = editing && (JSON.stringify(values) !== JSON.stringify(responsibilityDraft(schema ? schema.fields : [],original)) || files.length > 0 || removed.length > 0);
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
  async function show(item?:RegisterRecord):Promise<void> {
    const generation=++openingSequence.current;
    setOpen(true);setEditing(!item);setOriginal(undefined);setErrors({});setPanelError('');setFiles([]);setRemoved([]);setHistory(undefined);
    if(!item){setValues(responsibilityDraft(schema!.fields));return;}
    setPanelLoading(true);
    try {const fresh=await api.record(item.Id);if(generation===openingSequence.current){setOriginal(fresh);setValues(responsibilityDraft(schema!.fields,fresh));}}
    catch(e){if(generation===openingSequence.current)setPanelError(errorText(e));}
    finally{if(generation===openingSequence.current)setPanelLoading(false);}
  }
  async function refreshVersion():Promise<void> {
    if(!original)return;setPanelLoading(true);setPanelError('');
    try {
      const fresh=await api.record(original.Id);
      const old=responsibilityDraft(schema!.fields,original),next=responsibilityDraft(schema!.fields,fresh);
      Object.keys(values).forEach(key=>{if(JSON.stringify(values[key])!==JSON.stringify(old[key]))next[key]=values[key];});
      setOriginal(fresh);setValues(next);setHistory(undefined);
      setNotice('The latest record version is loaded. Your changed fields were kept. Review them before saving.');
    }catch(e){setPanelError(errorText(e));}finally{setPanelLoading(false);}
  }
  async function save():Promise<void> {
    if(saveLock.current || !schema || resolving)return;
    const invalid=validateResponsibility(schema.fields,values);setErrors(invalid);
    if(Object.keys(invalid).length){setPanelError('Complete the highlighted fields before saving.');return;}
    saveLock.current=true;setSaving(true);setPanelError('');
    try {
      const result=await api.save(values,original,files,removed);
      setOriginal(result.record);setValues(responsibilityDraft(schema.fields,result.record));
      setFiles(files.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='add'&&failure.name===f.name)));
      setRemoved(removed.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='remove'&&failure.name===f.FileName)));
      if(result.attachmentFailures.length){setPanelError('Record saved. These attachment changes did not complete: '+result.attachmentFailures.map(f=>f.operation+' '+f.name).join(', ')+'. Refresh the record version, review its attachments, then retry only the remaining changes.');}
      else {setEditing(false);setNotice('Record saved.');}
      if(!result.record.EffectiveBasePermissions)setPanelError('Record saved. Refresh its version to verify permissions and view the latest attachments before editing again.');
      await refresh();
    }catch(e){setPanelError(errorText(e));}finally{setSaving(false);saveLock.current=false;}
  }
  async function recycle():Promise<void> {
    if(!original || saveLock.current)return;saveLock.current=true;setSaving(true);setDialog(undefined);
    try{await api.recycle(original);close();setNotice('Record moved to the SharePoint recycle bin.');await refresh();}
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
  const options=(field:string,label:string):IDropdownOption[]=>[{key:'',text:'All '+label},...(schema?.fields.find(f=>f.InternalName===field)?.Choices||[]).map(value=>({key:value,text:value}))];
  const filtered=sortResponsibilities(filterResponsibilities(records,filters,definition),sort.key,sort.descending,schema?.fields||[]);
  const columns:IColumn[]=definition.columns.map(key=>{
    const field=schema?.fields.find(f=>f.InternalName===key);
    return {key,fieldName:key,name:field?.Title||key,minWidth:key===definition.subject?180:125,isResizable:true,isSorted:sort.key===key,isSortedDescending:sort.descending,
      onColumnClick:()=>setSort({key,descending:sort.key===key?!sort.descending:false}),
      onRender:(item:RegisterRecord)=>key===definition.subject?<div><Link onClick={()=>void show(item)}>{String(item[key]||item.Title)}</Link>{definition.subject!=='Title'&&<div className={styles.secondary}>{item.Title}</div>}</div>:field?responsibilityText(field,item[key]):'Not set'};
  });

  function fieldControl(field:FieldSchema):React.ReactElement {
    const value=values[field.InternalName];const disabled=saving || panelLoading;
    const common={label:field.Title,required:field.Required,disabled,errorMessage:errors[field.InternalName]};
    if(field.TypeAsString==='Choice')return <Dropdown {...common} selectedKey={value===null?undefined:String(value)} placeholder="Choose an option" options={[
      ...(!field.Required?[{key:'',text:'Not set'}]:[]),...(field.Choices||[]).map(choice=>({key:choice,text:choice}))
    ]} onChange={(_,option)=>setValue(field.InternalName,option?.key ? String(option.key) : null)} />;
    if(field.TypeAsString==='User')return <PersonField field={field} value={value as Person|null} service={api} disabled={disabled} error={errors[field.InternalName]} onChange={person=>setValue(field.InternalName,person)} onPending={pending=>setResolving(count=>count+(pending?1:-1))}/>;
    if(field.TypeAsString==='Boolean')return <Dropdown {...common} selectedKey={confirmation(value)===null?'unset':confirmation(value)?'true':'false'} options={[{key:'unset',text:'Not recorded'},{key:'false',text:'Not confirmed'},{key:'true',text:'Confirmed'}]} onChange={(_,option)=>setValue(field.InternalName,option?.key==='unset'?null:option?.key==='true')}/>;
    if(field.TypeAsString==='URL')return <div><TextField {...common} type="url" value={value?String((value as {Url:string}).Url):''} placeholder="https://" onChange={(_,url)=>setValue(field.InternalName,url?{Url:url,Description:value?String((value as {Description:string}).Description||''):''}:null)}/>
      <TextField label={field.Title+' description'} disabled={disabled||!value} value={value?String((value as {Description:string}).Description||''):''} onChange={(_,description)=>value&&setValue(field.InternalName,{Url:(value as {Url:string}).Url,Description:description||''})}/></div>;
    if(field.TypeAsString==='DateTime')return <CompletionDateField field={field} value={value} disabled={disabled} error={errors[field.InternalName]} onChange={next=>setValue(field.InternalName,next)}/>;
    if(field.TypeAsString==='Note')return <TextField {...common} multiline rows={6} value={value===null||value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
    return <TextField {...common} maxLength={field.MaxLength} value={value===null || value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
  }
  function displayValue(field:FieldSchema,value:unknown):React.ReactNode {
    if(field.TypeAsString==='Boolean')return responsibilityText(field,value);
    const display=readableField(field,value);
    return display.url?<Link href={display.url} target="_blank" rel="noopener noreferrer">{display.text}</Link>:display.text;
  }
  const canSave=!!schema && (original?itemPermissions.edit && !!(original['@odata.etag']||original['odata.etag']):schema.permissions.add);
  return <ThemeProvider theme={theme}><section className={styles.register} aria-label={definition.title}>
    <header className={styles.header}><div><div className={styles.eyebrow}>Institutional Memory</div><h2>{definition.title}</h2><p>{definition.description}</p></div>
      {schema?.permissions.add&&<PrimaryButton text={'New '+definition.singular} iconProps={{iconName:'Add'}} onClick={()=>void show()} disabled={loading}/>}</header>
    <div className={styles.inventoryNote}><strong>{definition.key==='ownership'?'Clear responsibilities':'Recorded confirmations'}</strong><span>{definition.note}</span></div>
    {notice&&<MessageBar onDismiss={()=>setNotice('')} aria-live="polite">{notice}</MessageBar>}
    {error&&<MessageBar messageBarType={MessageBarType.error}>{error}<DefaultButton text="Refresh" onClick={()=>void refresh()}/></MessageBar>}
    <div className={styles.toolbar}><SearchBox ariaLabel={'Search '+definition.title} placeholder={definition.key==='ownership'?'Search processes, documents or people':'Search employees, roles or transitions'} value={filters.search} onChange={(_,search)=>setFilters({...filters,search:search||''})}/><DefaultButton text="Refresh" iconProps={{iconName:'Refresh'}} onClick={()=>void refresh()} disabled={loading}/></div>
    {definition.key==='ownership'&&<div className={styles.queues} aria-label="Ownership coverage views">
      {[{key:'',text:'All responsibilities'},{key:'primary',text:'No primary owner'},{key:'backup',text:'No backup owner'}].map(view=><DefaultButton key={view.key} text={view.text} aria-pressed={filters.coverage===view.key} onClick={()=>setFilters({...filters,coverage:view.key})}/>)}</div>}
    <div className={styles.filters}>
      <Dropdown label="Team" selectedKey={filters.team} options={options('IMPilotTeam','teams')} onChange={(_,option)=>setFilters({...filters,team:String(option!.key)})}/>
      <Dropdown label="Status" selectedKey={filters.status} options={options(definition.status,'statuses')} onChange={(_,option)=>setFilters({...filters,status:String(option!.key)})}/>
      {definition.key==='ownership'?<>
        <Dropdown label="Responsibility" selectedKey={filters.personField} options={definition.configuration.people.map(key=>({key,text:schema?.fields.find(f=>f.InternalName===key)?.Title||key}))} onChange={(_,option)=>setFilters({...filters,personField:String(option!.key),person:''})}/>
        <Dropdown label="Person" selectedKey={filters.person} options={[{key:'',text:'All people'},...Array.from(new Map(records.filter(r=>r[filters.personField]).map(r=>{const person=r[filters.personField] as Person;return [person.Id,person] as [number,Person];})).values()).sort((a,b)=>a.Title.localeCompare(b.Title)).map(person=>({key:String(person.Id),text:person.Title}))]} onChange={(_,option)=>setFilters({...filters,person:String(option!.key)})}/>
      </>:<>
        <Dropdown label="Transition type" selectedKey={filters.transition} options={options('IMTransitionType','transition types')} onChange={(_,option)=>setFilters({...filters,transition:String(option!.key)})}/>
        <Dropdown label="Sign-offs" selectedKey={filters.signoff} options={[{key:'',text:'All confirmations'},{key:'manager',text:'Manager not confirmed'},{key:'hr',text:'HR not confirmed'},{key:'both',text:'Both confirmed'}]} onChange={(_,option)=>setFilters({...filters,signoff:String(option!.key)})}/>
      </>}
      {Object.entries(filters).some(([key,value])=>key!=='personField'&&!!value)&&<DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>}
    </div>
    {loading?<div className={styles.loading} role="status" aria-label={'Loading '+definition.title}><Shimmer/><Shimmer/><Shimmer/></div>:!error&&<>
      <div className={styles.resultCount} aria-live="polite">{filtered.length} {filtered.length===1?'record':'records'}{filtered.length!==records.length?' matching filters':''}</div>
      {!filtered.length?<div className={styles.empty}><div className={styles.emptyMark} aria-hidden="true">{definition.key==='ownership'?'O':'H'}</div><h3>{records.length?'No matching records':definition.key==='ownership'?'Make responsibility clear':'Track the next handover'}</h3><p>{records.length?'Try another search or clear the filters.':definition.key==='ownership'?'Start with a process or document and record its primary owner, backup and supporting responsibilities.':'Record the transition and supporting document, then keep confirmations and completion details current.'}</p>
        {records.length?<DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>:schema?.permissions.add?<PrimaryButton text={'Create the first '+definition.singular} onClick={()=>void show()}/>:<p>Your access allows you to read records when they are added.</p>}</div>:<>
        <div className={styles.desktop}><DetailsList items={filtered} columns={columns} selectionMode={SelectionMode.none} onItemInvoked={item=>void show(item)} ariaLabelForGrid={definition.title}/></div>
        <div className={styles.mobile}><Dropdown label="Sort records" selectedKey={sort.key} options={columns.map(column=>({key:column.key,text:column.name}))} onChange={(_,option)=>setSort({key:String(option!.key),descending:false})}/><DefaultButton text={sort.descending?'Descending':'Ascending'} onClick={()=>setSort({...sort,descending:!sort.descending})}/>
          {filtered.map(item=><article key={item.Id} className={styles.mobileRecord}><Link onClick={()=>void show(item)}>{String(item[definition.subject]||item.Title)}</Link>{definition.subject!=='Title'&&<p>{item.Title}</p>}<dl>{definition.columns.filter(key=>key!==definition.subject).map(key=>{const field=schema!.fields.find(f=>f.InternalName===key)!;return <React.Fragment key={key}><dt>{field.Title}</dt><dd>{responsibilityText(field,item[key])}</dd></React.Fragment>;})}</dl></article>)}</div>
      </>}
    </>}
    <footer className={styles.footer}>SharePoint list and item permissions govern access. Team filters organize visible records. Date/time values are shown in WAT. <Link href={schema?schema.rootUrl+'/AllItems.aspx':'../Lists/'+encodeURIComponent(definition.title)+'/AllItems.aspx'}>Open original register</Link></footer>
    <Panel isOpen={open} type={PanelType.medium} headerText={editing?(original?'Edit '+definition.singular:'New '+definition.singular):(original?String(original[definition.subject]||original.Title):'Record details')} onDismiss={dismiss} closeButtonAriaLabel="Close record" isBlocking isFooterAtBottom
      onRenderFooterContent={()=>panelLoading?null:<div className={styles.actions}>
        {editing?<><PrimaryButton text={saving?'Saving…':'Save '+definition.singular} onClick={()=>void save()} disabled={saving || resolving>0 || !canSave}/><DefaultButton text="Cancel" onClick={dismiss} disabled={saving || resolving>0}/></>:<>
          {itemPermissions.edit && <PrimaryButton text={'Edit '+definition.singular} onClick={()=>{setEditing(true);setHistory(undefined);}}/>}
          {schema?.versions && itemPermissions.versions && <DefaultButton text="Version history" onClick={()=>{setPanelLoading(true);api.versions(original!.Id).then(setHistory).catch(e=>setPanelError(errorText(e))).finally(()=>setPanelLoading(false));}}/>}
          {itemPermissions.remove && <DefaultButton text={'Recycle '+definition.singular} onClick={()=>setDialog('recycle')}/>}</>}
      </div>}>
      {panelError && <MessageBar messageBarType={MessageBarType.error} isMultiline>{panelError}{original&&<DefaultButton text="Refresh record version" disabled={saving} onClick={()=>void refreshVersion()}/>}</MessageBar>}
      {panelLoading?<div className={styles.loading} role="status" aria-label="Loading access record"><Shimmer/><Shimmer/><Shimmer/></div>:<>
        {schema && (editing || original) && definition.groups.map(group=><section key={group.title} className={styles.formGroup}><h3>{group.title}</h3><div className={styles.formFields}>{group.fields.map(name=>schema.fields.find(f=>f.InternalName===name)).filter((f):f is FieldSchema=>!!f).map(field=><div key={field.InternalName}>{editing?fieldControl(field):<dl><dt>{field.Title}</dt><dd>{displayValue(field,values[field.InternalName])}</dd></dl>}</div>)}</div></section>)}
        {schema?.attachments && (editing || original) && <section className={styles.formGroup}><h3>Attachments</h3><ul className={styles.attachments}>
          {(original?.AttachmentFiles||[]).filter(a=>!removed.some(r=>r.FileName===a.FileName)).map(attachment=><li key={attachment.FileName}><Link href={attachment.ServerRelativeUrl} target="_blank" rel="noopener noreferrer">{attachment.FileName}</Link>{editing&&<DefaultButton text="Remove" ariaLabel={'Remove '+attachment.FileName} disabled={saving} onClick={()=>setRemoved([...removed,attachment])}/>}</li>)}
          {files.map(file=><li key={file.name}><span>{file.name} <span className={styles.secondary}>(ready to upload)</span></span><DefaultButton text="Remove" ariaLabel={'Remove queued '+file.name} disabled={saving} onClick={()=>setFiles(files.filter(f=>f!==file))}/></li>)}
        </ul>{removed.length>0&&<p>{removed.length} attachment removal(s) pending. <Link onClick={()=>setRemoved([])}>Undo removals</Link></p>}
          {editing?<><label className={styles.fileLabel} htmlFor={definition.key+'-attachments'}>Add attachments</label><input id={definition.key+'-attachments'} type="file" multiple onChange={addFiles} disabled={saving}/><p className={styles.secondary}>Attachments upload after the record saves. SharePoint applies its file restrictions.</p></>:!original?.AttachmentFiles?.length&&<p>No attachments.</p>}</section>}
        {history && <section className={styles.formGroup}><h3>Version history</h3>{history.length?history.map(version=><details key={version.VersionLabel}><summary>Version {version.VersionLabel} · {watLabel(version.Created)} · {version.CreatedBy?.Title||'SharePoint'}</summary><dl>{schema!.fields.map(field=><React.Fragment key={field.InternalName}><dt>{field.Title}</dt><dd>{displayValue(field,version[field.InternalName])}</dd></React.Fragment>)}</dl></details>):<p>No previous versions.</p>}</section>}
      </>}
    </Panel>
    <Dialog hidden={!dialog} onDismiss={()=>!saving&&setDialog(undefined)} dialogContentProps={{type:DialogType.normal,title:dialog==='recycle'?'Recycle this record?':'Discard unsaved changes?',subText:dialog==='recycle'?'The record and its attachments will move to the SharePoint recycle bin.':'Your unsaved field and attachment changes will be discarded.'}} modalProps={{isBlocking:true}}><DialogFooter><PrimaryButton text={dialog==='recycle'?'Recycle record':'Discard changes'} disabled={saving} onClick={()=>dialog==='recycle'?void recycle():close()}/><DefaultButton text="Keep working" onClick={()=>setDialog(undefined)}/></DialogFooter></Dialog>
  </section></ThemeProvider>;
}

import * as React from 'react';
import PersonField from '../../../shared/components/PersonField';
import { DefaultButton, PrimaryButton, DetailsList, SelectionMode, IColumn, SearchBox, Dropdown, IDropdownOption, Panel, PanelType, TextField, DatePicker, MessageBar, MessageBarType, Shimmer, Link, Dialog, DialogFooter, DialogType, ThemeProvider, ITheme } from '@fluentui/react';
import { Attachment, FieldSchema, FieldValue, Person, RegisterSchema, RegisterService, VersionRecord } from '../../../shared/contracts';
import { draftValues, errorText, fromWatInput, toWatInput, permissions, readableField, validate, watLabel } from '../../../shared/registerLogic';
import { MetadataRecord, MetadataFilters, filterMetadata, sortMetadata, METADATA_GROUPS, METADATA_QUEUES, EMPTY_METADATA_FILTERS, validFileItemId } from '../../../shared/metadataFiling';
import styles from './MetadataFiling.module.scss';
import { CATEGORY_BY_TYPE, DocumentContext, IntegratedMetadataApi, INTEGRATED_READ_ONLY_FIELDS, destinationPath } from '../../../shared/metadataIntegration';

interface Props { service: RegisterService<MetadataRecord> & Partial<IntegratedMetadataApi>; theme?: ITheme; }
const emptyFilters: MetadataFilters = EMPTY_METADATA_FILTERS;
const groups = METADATA_GROUPS;

function MetadataDateField(props:{field:FieldSchema;value:FieldValue;disabled:boolean;error?:string;onChange(value:FieldValue):void}):React.ReactElement {
  const [date,setDate]=React.useState<Date>();
  const [time,setTime]=React.useState('09:00');
  const format=(value?:Date):string=>value ? value.getFullYear()+'-'+String(value.getMonth()+1).padStart(2,'0')+'-'+String(value.getDate()).padStart(2,'0') : '';
  React.useEffect(()=>{
    const input=toWatInput(props.value?String(props.value):undefined);
    if(input){const parts=input.slice(0,10).split('-').map(Number);setDate(new Date(parts[0],parts[1]-1,parts[2]));setTime(input.slice(11,16));}
    else if(!props.value){setDate(undefined);setTime('09:00');}
  },[props.value]);
  const commit=(next:Date|undefined,clock:string):void=>{
    if(!next){props.onChange(clock && clock!=='09:00'?'invalid review date':null);return;}
    if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(clock)){props.onChange('invalid review time');return;}
    props.onChange(fromWatInput(format(next)+'T'+clock));
  };
  return <div><DatePicker label={props.field.Title} isRequired={props.field.Required} disabled={props.disabled} value={date} placeholder="Choose a date" formatDate={format}
    onSelectDate={next=>{const chosen=next||undefined;setDate(chosen);commit(chosen,time);}}/>
    <TextField label={'Time for '+props.field.Title+' (WAT)'} disabled={props.disabled} value={time} placeholder="HH:mm" description="24-hour time in WAT (UTC+1)" onChange={(_,clock)=>{setTime(clock||'');commit(date,clock||'');}}/>
    {props.error&&<p role="alert" className={styles.fieldError}>{props.error}</p>}
    {date&&!props.field.Required&&<DefaultButton text={'Clear '+props.field.Title.toLocaleLowerCase()} disabled={props.disabled} onClick={()=>{setDate(undefined);props.onChange(null);}}/>}
  </div>;
}

export default function MetadataFiling({service,theme}:Props): React.ReactElement {
  const [schema,setSchema] = React.useState<RegisterSchema>();
  const [records,setRecords] = React.useState<MetadataRecord[]>([]);
  const [loading,setLoading] = React.useState(true);
  const [error,setError] = React.useState('');
  const [notice,setNotice] = React.useState('');
  const [filters,setFilters] = React.useState<MetadataFilters>(emptyFilters);
  const [showFilters,setShowFilters] = React.useState(false);
  const filterId=React.useRef('metadata-filters-'+Math.random().toString(36).slice(2)).current;
  const [sort,setSort] = React.useState({key:'IMReviewDueDate',descending:false});
  const [open,setOpen] = React.useState(false);
  const [editing,setEditing] = React.useState(false);
  const [original,setOriginal] = React.useState<MetadataRecord>();
  const [values,setValues] = React.useState<Record<string,FieldValue>>({});
  const [errors,setErrors] = React.useState<Record<string,string>>({});
  const [panelError,setPanelError] = React.useState('');
  const [panelLoading,setPanelLoading] = React.useState(false);
  const [saving,setSaving] = React.useState(false);
  const [resolving,setResolving] = React.useState(0);
  const [files,setFiles] = React.useState<File[]>([]);
  const [removed,setRemoved] = React.useState<Attachment[]>([]);
  const [history,setHistory] = React.useState<VersionRecord[] | undefined>();
  const [dialog,setDialog] = React.useState<'discard'|'recycle'|'file'|undefined>();
  const [document,setDocument]=React.useState<DocumentContext>();
  const [documentError,setDocumentError]=React.useState('');
  const [documentLoading,setDocumentLoading]=React.useState(false);
  const [category,setCategory]=React.useState('');
  const [preserveFolders,setPreserveFolders]=React.useState(true);
  const deepOpened=React.useRef(false);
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
  React.useEffect(()=>{if(!schema||deepOpened.current)return;deepOpened.current=true;const id=new URLSearchParams(window.location.search).get('recordId');if(id&&/^[1-9]\d*$/.test(id)&&Number.isSafeInteger(Number(id)))void show({Id:Number(id)} as MetadataRecord);},[schema]);
  React.useEffect(()=>{
    const warn = (event:BeforeUnloadEvent):void=>{if(dirty){event.preventDefault();event.returnValue='';}};
    window.addEventListener('beforeunload',warn);return ()=>window.removeEventListener('beforeunload',warn);
  },[dirty]);

  function setValue(key:string,value:FieldValue):void {setValues(previous=>({...previous,[key]:value}));setErrors(previous=>({...previous,[key]:''}));}
  function close():void {openingSequence.current++;setOpen(false);setDialog(undefined);setPanelError('');setFiles([]);setRemoved([]);setHistory(undefined);}
  function dismiss():void {if(saving || resolving || dialog)return;if(dirty)setDialog('discard');else close();}
  async function show(item?:MetadataRecord):Promise<void> {
    const generation=++openingSequence.current;
    setOpen(true);setEditing(!item);setOriginal(undefined);setErrors({});setPanelError('');setFiles([]);setRemoved([]);setHistory(undefined);setDocument(undefined);setDocumentError('');setCategory('');setPreserveFolders(true);
    if(!item){setValues(draftValues(schema!.fields));return;}
    setPanelLoading(true);
    try {const fresh=await api.record(item.Id);if(generation===openingSequence.current){setOriginal(fresh);setValues(draftValues(schema!.fields,fresh));await inspect(fresh,generation);}}
    catch(e){if(generation===openingSequence.current)setPanelError(errorText(e));}
    finally{if(generation===openingSequence.current)setPanelLoading(false);}
  }
  async function inspect(record:MetadataRecord,generation=openingSequence.current):Promise<void>{
    setDocument(undefined);setDocumentError('');if(!record.IMIntegrationKey||!api.inspectDocument)return;setDocumentLoading(true);
    try{const next=await api.inspectDocument(record);if(generation===openingSequence.current){setDocument(next);setCategory(previous=>previous||CATEGORY_BY_TYPE[String(next.record.IMDocumentType)]||'');}}
    catch(e){if(generation===openingSequence.current)setDocumentError(errorText(e));}finally{if(generation===openingSequence.current)setDocumentLoading(false);}
  }
  async function documentAction(action:'apply'|'file'|'reconcile'):Promise<void>{
    if(!original||saveLock.current||!api.applyMetadata||!api.fileDocument||!api.reconcileFiling||action!=='reconcile'&&!document)return;
    saveLock.current=true;setSaving(true);setPanelError('');setDialog(undefined);
    try{const next=action==='apply'?await api.applyMetadata(original,document!):action==='file'?await api.fileDocument(original,document!,category,preserveFolders):await api.reconcileFiling(original);setOriginal(next);setValues(draftValues(schema!.fields,next));setNotice(action==='apply'?'Reviewed metadata applied and verified on the file.':action==='file'?'Document filed and verified in its subsidiary library.':'Review reconciled with the current file.');await inspect(next);await refresh();}
    catch(e){setPanelError(errorText(e));setDocument(undefined);setDocumentError('Refresh the record and inspect the file before another action.');}finally{setSaving(false);saveLock.current=false;}
  }
  async function refreshVersion():Promise<void> {
    if(!original)return;setPanelLoading(true);setPanelError('');
    try {
      const fresh=await api.record(original.Id);
      const old=draftValues(schema!.fields,original),next=draftValues(schema!.fields,fresh);
      Object.keys(values).forEach(key=>{if(JSON.stringify(values[key])!==JSON.stringify(old[key]))next[key]=values[key];});
      setOriginal(fresh);setValues(next);setHistory(undefined);
      await inspect(fresh);
      setNotice('The latest record version is loaded. Your changed fields were kept. Review them before saving.');
    }catch(e){setPanelError(errorText(e));}finally{setPanelLoading(false);}
  }
  async function save():Promise<void> {
    if(saveLock.current || !schema || resolving)return;
    const invalid=validate(schema.fields,values);if(!validFileItemId(values.IMFileItemID))invalid.IMFileItemID='Enter a positive whole number, or leave blank.';setErrors(invalid);
    if(Object.keys(invalid).length){setPanelError('Complete the highlighted fields before saving.');return;}
    saveLock.current=true;setSaving(true);setPanelError('');
    try {
      const result=await api.save(values,original,files,removed);
      setOriginal(result.record);setValues(draftValues(schema.fields,result.record));
      setFiles(files.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='add'&&failure.name===f.name)));
      setRemoved(removed.filter(f=>result.attachmentFailures.some(failure=>failure.operation==='remove'&&failure.name===f.FileName)));
      if(result.attachmentFailures.length){setPanelError('Record saved. These attachment changes did not complete: '+result.attachmentFailures.map(f=>f.operation+' '+f.name).join(', ')+'. Refresh the record version, review its attachments, then retry only the remaining changes.');}
      else {setEditing(false);setNotice('Review record saved.');await inspect(result.record);}
      if(!result.record.EffectiveBasePermissions)setPanelError('Record saved. Refresh its version to verify permissions and view the latest attachments before editing again.');
      await refresh();
    }catch(e){setPanelError(errorText(e));}finally{setSaving(false);saveLock.current=false;}
  }
  async function recycle():Promise<void> {
    if(!original || saveLock.current)return;saveLock.current=true;setSaving(true);setDialog(undefined);
    try{await api.recycle(original);close();setNotice('Review record moved to the SharePoint recycle bin.');await refresh();}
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
  const filtered=sortMetadata(filterMetadata(records,filters),sort.key,sort.descending);
  const columns:IColumn[]=[
    {key:'IMFileName',name:'File',minWidth:190,isResizable:true,onRender:(item:MetadataRecord)=><div><Link onClick={()=>void show(item)}>{item.IMFileName}</Link><div className={styles.secondary}>{item.Title}</div></div>},
    {key:'IMBusinessUnit',name:'Subsidiary',minWidth:130,isResizable:true},
    {key:'IMDocumentType',name:'Document type',minWidth:100},
    {key:'IMReviewDueDate',name:'Review due',minWidth:170,onRender:(item:MetadataRecord)=>watLabel(item.IMReviewDueDate)},
    {key:'IMDocumentationChampion',name:'Champion',minWidth:130,onRender:(item:MetadataRecord)=>item.IMDocumentationChampion?.Title||'Unassigned'},
    {key:'IMMetadataReviewStatus',name:'Review status',minWidth:110,onRender:(item:MetadataRecord)=><span className={styles.status}>{item.IMMetadataReviewStatus||'Not set'}</span>}
  ].map(column=>({...column,fieldName:column.key,isSorted:sort.key===column.key,isSortedDescending:sort.descending,onColumnClick:()=>setSort({key:column.key,descending:sort.key===column.key?!sort.descending:false})}));

  function fieldControl(field:FieldSchema):React.ReactElement {
    if(original?.IMIntegrationKey&&INTEGRATED_READ_ONLY_FIELDS.includes(field.InternalName))return <dl><dt>{field.Title}</dt><dd>{displayValue(field,values[field.InternalName])}</dd></dl>;
    const value=values[field.InternalName];const disabled=saving || panelLoading;
    const common={label:field.Title,required:field.Required,disabled,errorMessage:errors[field.InternalName]};
    if(field.TypeAsString==='Choice')return <Dropdown {...common} selectedKey={value===null?undefined:String(value)} placeholder="Choose an option" options={[
      ...(!field.Required?[{key:'',text:'Not set'}]:[]),...(field.Choices||[]).map(choice=>({key:choice,text:choice}))
    ]} onChange={(_,option)=>setValue(field.InternalName,option?.key ? String(option.key) : null)} />;
    if(field.TypeAsString==='DateTime')return <MetadataDateField field={field} value={value} disabled={disabled} error={errors[field.InternalName]} onChange={next=>setValue(field.InternalName,next)}/>;
    if(field.TypeAsString==='User')return <PersonField field={field} value={value as Person|null} service={api} disabled={disabled} error={errors[field.InternalName]} onChange={person=>setValue(field.InternalName,person)} onPending={pending=>setResolving(count=>count+(pending?1:-1))}/>;
    if(field.TypeAsString==='URL')return <div><TextField {...common} type="url" value={value ? String((value as {Url:string}).Url) : ''} placeholder="https://" onChange={(_,url)=>setValue(field.InternalName,url?{Url:url,Description:value?String((value as {Description:string}).Description||''):''}:null)}/>
      <TextField label="Link description" disabled={disabled || !value} value={value?String((value as {Description:string}).Description||''):''} onChange={(_,description)=>value&&setValue(field.InternalName,{Url:(value as {Url:string}).Url,Description:description||''})}/></div>;
    if(field.TypeAsString==='Number')return <TextField {...common} type="number" min="1" step="1" value={value===null||value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text?Number(text):null)}/>;
    if(field.TypeAsString==='Note')return <TextField {...common} multiline rows={6} value={value===null||value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
    return <TextField {...common} maxLength={field.MaxLength} value={value===null || value===undefined?'':String(value)} onChange={(_,text)=>setValue(field.InternalName,text||null)}/>;
  }
  function displayValue(field:FieldSchema,value:unknown):React.ReactNode {
    const display=readableField(field,value);
    return display.url?<Link href={display.url} target="_blank" rel="noopener noreferrer">{display.text}</Link>:display.text;
  }
  const canSave=!!schema && (original?itemPermissions.edit && !!(original['@odata.etag']||original['odata.etag']):schema.permissions.add);
  return <ThemeProvider theme={theme}><section className={styles.register} aria-label="Metadata & Filing Register">
    <header className={styles.header}><div><div className={styles.eyebrow}>Institutional Memory</div><h2>Metadata & Filing Register</h2><p>Review intake documents, apply their metadata, and file them in the right library.</p></div>
      {schema?.permissions.add && <PrimaryButton text="New review record" iconProps={{iconName:'Add'}} onClick={()=>void show()} disabled={loading}/>}</header>
    {notice && <MessageBar onDismiss={()=>setNotice('')} aria-live="polite">{notice}</MessageBar>}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}<DefaultButton text="Refresh" onClick={()=>void refresh()}/></MessageBar>}
    <div className={styles.toolbar}><SearchBox ariaLabel="Search review records" placeholder="Search files, processes, subsidiaries or people" value={filters.search} onChange={(_,search)=>setFilters({...filters,search:search||''})}/>
      <DefaultButton text="Refresh" iconProps={{iconName:'Refresh'}} onClick={()=>void refresh()} disabled={loading}/></div>
    <nav className={styles.queues} aria-label="Review queues">{METADATA_QUEUES.map(queue=><DefaultButton key={queue.key} text={queue.text} checked={filters.queue===queue.key} onClick={()=>setFilters({...emptyFilters,queue:queue.key})}/>)}</nav>
    <DefaultButton className={styles.filterToggle} text={'Filters'+(Object.entries(filters).filter(([key,value])=>key!=='queue'&&key!=='search'&&value).length?' ('+Object.entries(filters).filter(([key,value])=>key!=='queue'&&key!=='search'&&value).length+')':'')} iconProps={{iconName:'Filter'}} aria-expanded={showFilters} aria-controls={filterId} onClick={()=>setShowFilters(!showFilters)}/>
    <div id={filterId} className={styles.filters+(showFilters?' '+styles.expanded:'')}>
      {([{key:'team',field:'IMBusinessUnit',label:'Subsidiary',all:'subsidiaries'},{key:'category',field:'IMDocumentType',label:'Document type',all:'document types'},{key:'status',field:'IMMetadataReviewStatus',label:'Review status',all:'review statuses'},{key:'classification',field:'IMClassification',label:'Classification',all:'classifications'}] as const).map(filter=><Dropdown key={filter.key} label={filter.label} selectedKey={filters[filter.key]} options={options(filter.field,filter.all)} onChange={(_,option)=>setFilters({...filters,[filter.key]:String(option!.key)})}/>)}
      {([{key:'owner',field:'IMDocumentationChampion',label:'Champion',all:'champions'},{key:'approver',field:'IMProcessOwner',label:'Process owner',all:'process owners'}] as const).map(filter=><Dropdown key={filter.key} label={filter.label} selectedKey={filters[filter.key]} options={[{key:'',text:'All '+filter.all},...Array.from(new Map(records.filter(r=>r[filter.field]).map(r=>{const person=r[filter.field] as Person;return [person.Id,person] as const;})).values()).map(person=>({key:String(person.Id),text:person.Title}))]} onChange={(_,option)=>setFilters({...filters,[filter.key]:String(option!.key)})}/>)}
      <Dropdown label="Processing status" selectedKey={filters.processing} options={options('IMFlowProcessingStatus','processing statuses')} onChange={(_,option)=>setFilters({...filters,processing:String(option!.key)})}/>
      {Object.values(filters).some(Boolean) && <DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>}</div>
    {loading?<div className={styles.loading} role="status" aria-label="Loading review records"><Shimmer/><Shimmer/><Shimmer/></div>:!error && <>
      <div className={styles.resultCount} aria-live="polite">{filtered.length} {filtered.length===1?'review record':'review records'}{filtered.length!==records.length?' matching filters':''}</div>
      {!filtered.length?<div className={styles.empty}><div className={styles.emptyMark} aria-hidden="true">R</div><h3>{records.length?'No matching review records':'Start a metadata review'}</h3><p>{records.length?'Try another search or clear the filters.':'Add a file reference and record its metadata, reviewer and filing details.'}</p>
        {records.length?<DefaultButton text="Clear filters" onClick={()=>setFilters(emptyFilters)}/>:schema?.permissions.add?<PrimaryButton text="Create the first review record" onClick={()=>void show()}/>:<p>Your access allows you to read permitted review records.</p>}</div>:<>
        <div className={styles.desktop}><DetailsList items={filtered} columns={columns} selectionMode={SelectionMode.none} onItemInvoked={item=>void show(item)} ariaLabelForGrid="Metadata review records"/></div>
        <div className={styles.mobile}><Dropdown label="Sort review records" selectedKey={sort.key} options={columns.map(column=>({key:column.key,text:column.name}))} onChange={(_,option)=>setSort({key:String(option!.key),descending:false})}/><DefaultButton text={sort.descending?'Descending':'Ascending'} onClick={()=>setSort({...sort,descending:!sort.descending})}/>
          {filtered.map(item=><article key={item.Id} className={styles.mobileRecord}><Link onClick={()=>void show(item)}>{item.IMFileName}</Link><p>{item.IMBusinessUnit} · {item.IMDocumentType}</p><dl><dt>Champion</dt><dd>{item.IMDocumentationChampion?.Title||'Unassigned'}</dd><dt>Status</dt><dd>{item.IMMetadataReviewStatus||'Not set'}</dd><dt>Review due</dt><dd>{watLabel(item.IMReviewDueDate)}</dd></dl></article>)}</div>
      </>}
    </>}
    <footer className={styles.footer}>SharePoint controls access to every record and file. Save the review first, then apply metadata and file the document using the verified actions. {schema&&<Link href={schema.rootUrl+'/AllItems.aspx'} target="_blank" rel="noopener noreferrer">Open original register</Link>}</footer>
    <Panel isOpen={open} type={PanelType.medium} headerText={editing?(original?'Edit review record':'New review record'):(original?.IMFileName||'Review record')} onDismiss={dismiss} closeButtonAriaLabel="Close review record" isBlocking isFooterAtBottom
      onRenderFooterContent={()=>panelLoading?null:<div className={styles.actions}>
        {editing?<><PrimaryButton text={saving?'Saving…':'Save review record'} onClick={()=>void save()} disabled={saving || resolving>0 || !canSave}/><DefaultButton text="Cancel" onClick={dismiss} disabled={saving || resolving>0}/></>:<>
          {itemPermissions.edit && <PrimaryButton text="Edit review record" disabled={saving||documentLoading||!!original?.IMIntegrationKey&&['Applying Metadata','Filing'].includes(String(original.IMFilingState))} onClick={()=>{setEditing(true);setHistory(undefined);}}/>}
          {schema?.versions && itemPermissions.versions && <DefaultButton text="Version history" onClick={()=>{setPanelLoading(true);api.versions(original!.Id).then(setHistory).catch(e=>setPanelError(errorText(e))).finally(()=>setPanelLoading(false));}}/>}
          {itemPermissions.remove && !original?.IMIntegrationKey && <DefaultButton text="Recycle review record" onClick={()=>setDialog('recycle')}/>}</>}
      </div>}>
      {panelError && <MessageBar messageBarType={MessageBarType.error} isMultiline>{panelError}{original&&<DefaultButton text="Refresh record version" disabled={saving || resolving>0} onClick={()=>void refreshVersion()}/>}</MessageBar>}
      {panelLoading?<div className={styles.loading} role="status" aria-label="Loading review record"><Shimmer/><Shimmer/><Shimmer/></div>:<>
        {schema && (editing || original) && <MessageBar>{original?.IMIntegrationKey?'Saving updates the review. Apply reviewed metadata writes those values to the linked file. Filing is a separate confirmed action.':'This historical or manual record has no verified intake link. Its fields remain available; file actions require a linked intake receipt.'}</MessageBar>}
        {original?.IMIntegrationKey&&<section className={styles.formGroup} aria-label="Linked intake document"><h3>Linked intake document</h3><p>Status: <strong>{String(original.IMFilingState||'Awaiting Review')}</strong></p>{documentLoading&&<p role="status">Checking the file, route and current permissions…</p>}{documentError&&<MessageBar messageBarType={MessageBarType.warning}>{documentError}</MessageBar>}{original.IMIntegrationError&&<MessageBar messageBarType={MessageBarType.warning}>{String(original.IMIntegrationError)}</MessageBar>}{document&&<><p><Link href={'https://tenant.example.invalid'+document.file.ServerRelativeUrl.split('/').map(encodeURIComponent).join('/')} target="_blank" rel="noopener noreferrer">Open current file</Link> · Version {document.file.UIVersionLabel}</p><p className={styles.secondary}>{document.file.ServerRelativeUrl}</p>{!editing&&<><PrimaryButton text={saving?'Working…':'Apply reviewed metadata'} disabled={saving||!document.canApply} onClick={()=>void documentAction('apply')}/><p>Applies document type, classification, ownership, review date and the other reviewed fields to this file.</p>{document.canFile&&<><Dropdown label="Filing category" selectedKey={category||undefined} placeholder="Choose an existing category" options={document.targetCategories.filter(c=>c.canAdd).map(c=>({key:c.name,text:c.name}))} disabled={saving} onChange={(_,option)=>setCategory(String(option?.key||''))}/><Dropdown label="Folder structure" selectedKey={preserveFolders?'preserve':'direct'} options={[{key:'preserve',text:'Keep batch and uploaded folders'},{key:'direct',text:'Place file directly in the category'}]} disabled={saving} onChange={(_,option)=>setPreserveFolders(option?.key==='preserve')}/><DefaultButton text="File document" disabled={saving||!category||original.IMFilingState!=='Metadata Applied'||!document.metadataMatches} onClick={()=>setDialog('file')}/></>}</>}</>}{!editing&&itemPermissions.edit&&<DefaultButton text="Reconcile with current file" disabled={saving||documentLoading} onClick={()=>void documentAction('reconcile')}/>}</section>}
        {schema && (editing || original) && groups.map(group=><section key={group.title} className={styles.formGroup}><h3>{group.title}</h3><div className={styles.formFields}>{group.fields.map(name=>schema.fields.find(f=>f.InternalName===name)).filter((f):f is FieldSchema=>!!f).map(field=><div key={field.InternalName}>{editing?fieldControl(field):<dl><dt>{field.Title}</dt><dd>{displayValue(field,values[field.InternalName])}</dd></dl>}</div>)}</div></section>)}
        {schema?.attachments && (editing || original) && <section className={styles.formGroup}><h3>Attachments</h3><ul className={styles.attachments}>
          {(original?.AttachmentFiles||[]).filter(a=>!removed.some(r=>r.FileName===a.FileName)).map(attachment=><li key={attachment.FileName}><Link href={attachment.ServerRelativeUrl} target="_blank" rel="noopener noreferrer">{attachment.FileName}</Link>{editing&&<DefaultButton text="Remove" ariaLabel={'Remove '+attachment.FileName} disabled={saving} onClick={()=>setRemoved([...removed,attachment])}/>}</li>)}
          {files.map(file=><li key={file.name}><span>{file.name} <span className={styles.secondary}>(ready to upload)</span></span><DefaultButton text="Remove" ariaLabel={'Remove queued '+file.name} disabled={saving} onClick={()=>setFiles(files.filter(f=>f!==file))}/></li>)}
        </ul>{removed.length>0&&<p>{removed.length} attachment removal(s) pending. <Link onClick={()=>setRemoved([])}>Undo removals</Link></p>}
          {editing?<><label className={styles.fileLabel} htmlFor="metadata-attachments">Add attachments</label><input id="metadata-attachments" type="file" multiple onChange={addFiles} disabled={saving}/><p className={styles.secondary}>Attachments upload after the record saves. SharePoint applies its file restrictions.</p></>:!original?.AttachmentFiles?.length&&<p>No attachments.</p>}</section>}
        {history && <section className={styles.formGroup}><h3>Version history</h3>{history.length?history.map(version=><details key={version.VersionLabel}><summary>Version {version.VersionLabel} · {watLabel(version.Created)} · {version.CreatedBy?.Title||'SharePoint'}</summary><dl>{schema!.fields.map(field=><React.Fragment key={field.InternalName}><dt>{field.Title}</dt><dd>{displayValue(field,version[field.InternalName])}</dd></React.Fragment>)}</dl></details>):<p>No previous versions.</p>}</section>}
      </>}
    </Panel>
    <Dialog hidden={!dialog} onDismiss={()=>!saving&&setDialog(undefined)} dialogContentProps={{type:DialogType.normal,title:dialog==='file'?'File this document?':dialog==='recycle'?'Recycle this review record?':'Discard unsaved changes?',subText:dialog==='file'?'Move the verified file into its subsidiary library. Existing files will not be overwritten.':dialog==='recycle'?'The record and its attachments will move to the SharePoint recycle bin.':'Your unsaved field and attachment changes will be discarded.'}} modalProps={{isBlocking:true}}>{dialog==='file'&&document&&category&&<p>{(()=>{try{return destinationPath(document.route,document.receipt,category,preserveFolders);}catch(e){return errorText(e);}})()}</p>}<DialogFooter><PrimaryButton text={dialog==='file'?'File document':dialog==='recycle'?'Recycle review record':'Discard changes'} disabled={saving} onClick={()=>dialog==='file'?void documentAction('file'):dialog==='recycle'?void recycle():close()}/><DefaultButton text="Keep working" onClick={()=>setDialog(undefined)}/></DialogFooter></Dialog>
  </section></ThemeProvider>;
}

import * as React from 'react';
import { DefaultButton, PrimaryButton, DetailsList, SelectionMode, IColumn, SearchBox, Dropdown, Panel, PanelType, TextField, MessageBar, MessageBarType, Shimmer, Link, Dialog, DialogFooter, DialogType, ThemeProvider, ITheme } from '@fluentui/react';
import { VersionRecord } from '../../../shared/contracts';
import { errorText, permissions, watLabel } from '../../../shared/registerLogic';
import { ReportingRoute, ReportingRouteDraft, REPORTING_MODES, validateRouteDraft } from '../../../shared/reportingConfiguration';
import { ReportingConfigurationService } from '../../../shared/reportingConfigurationService';
import styles from './ReportingConfiguration.module.scss';

interface Props { service:ReportingConfigurationService; theme?:ITheme; }
const modeOptions=[{key:'',text:'All modes'},...REPORTING_MODES.map(mode=>({key:mode,text:mode}))];
const editModeOptions=REPORTING_MODES.map(mode=>({key:mode,text:mode}));
const draftOf=(route:ReportingRoute):ReportingRouteDraft=>({recipient:route.IMBusinessHeadEmail || '',mode:route.IMReportingMode || ''});

export default function ReportingConfiguration({service,theme}:Props):React.ReactElement {
  const api=React.useRef(service).current;
  const [routes,setRoutes]=React.useState<ReportingRoute[]>([]);
  const [loading,setLoading]=React.useState(true);
  const [error,setError]=React.useState('');
  const [notice,setNotice]=React.useState('');
  const [search,setSearch]=React.useState('');
  const [mode,setMode]=React.useState('');
  const [selected,setSelected]=React.useState<ReportingRoute>();
  const [draft,setDraft]=React.useState<ReportingRouteDraft>({recipient:'',mode:''});
  const [editing,setEditing]=React.useState(false);
  const [saving,setSaving]=React.useState(false);
  const [panelLoading,setPanelLoading]=React.useState(false);
  const [panelError,setPanelError]=React.useState('');
  const [confirm,setConfirm]=React.useState(false);
  const [history,setHistory]=React.useState<VersionRecord[]>();
  const [sort,setSort]=React.useState({key:'Title',descending:false});
  const loadSequence=React.useRef(0);
  const openSequence=React.useRef(0);
  const saveLock=React.useRef(false);
  const dirty=!!selected && editing && (draft.recipient!==selected.IMBusinessHeadEmail || draft.mode!==selected.IMReportingMode);
  async function refresh():Promise<void> {
    const sequence=++loadSequence.current;setLoading(true);setError('');
    try {
      const schema=await api.schema();
      if(!schema.canRead)throw new Error('You do not have access to this configuration.');
      const next=await api.routes();
      if(sequence===loadSequence.current)setRoutes(next);
    }catch(e){if(sequence===loadSequence.current)setError(errorText(e));}
    finally{if(sequence===loadSequence.current)setLoading(false);}
  }
  React.useEffect(()=>{void refresh();return()=>{loadSequence.current++;openSequence.current++;};},[api]);
  React.useEffect(()=>{const warn=(event:BeforeUnloadEvent):void=>{if(dirty){event.preventDefault();event.returnValue='';}};window.addEventListener('beforeunload',warn);return()=>window.removeEventListener('beforeunload',warn);},[dirty]);
  async function open(route:ReportingRoute):Promise<void> {
    const sequence=++openSequence.current;setSelected(route);setDraft(draftOf(route));setEditing(false);setPanelError('');setHistory(undefined);setPanelLoading(true);
    try{const fresh=await api.route(route.Id);if(sequence===openSequence.current){setSelected(fresh);setDraft(draftOf(fresh));}}
    catch(e){if(sequence===openSequence.current)setPanelError(errorText(e));}
    finally{if(sequence===openSequence.current)setPanelLoading(false);}
  }
  function close():void {openSequence.current++;setSelected(undefined);setEditing(false);setConfirm(false);setHistory(undefined);setPanelError('');}
  function dismiss():void {if(saving)return;if(dirty){setPanelError('You have unsaved changes. Select Cancel editing to discard them.');return;}close();}
  async function reloadRoute():Promise<void> {
    if(!selected)return;setPanelLoading(true);setPanelError('');
    try {
      const fresh=await api.route(selected.Id);
      setSelected(fresh);setHistory(undefined);
      setNotice('Latest route loaded. Your entries were kept; review them before saving.');
    }catch(e){setPanelError(errorText(e));}
    finally{setPanelLoading(false);}
  }
  async function loadHistory():Promise<void> {
    if(!selected)return;setPanelLoading(true);setPanelError('');
    try{setHistory(await api.versions(selected.Id));}
    catch(e){setPanelError(errorText(e));}
    finally{setPanelLoading(false);}
  }
  async function save():Promise<void> {
    if(!selected || saveLock.current)return;
    saveLock.current=true;setSaving(true);setConfirm(false);setPanelError('');
    try {
      const saved=await api.save(selected,draft);
      setSelected(saved);setDraft(draftOf(saved));setEditing(false);setHistory(undefined);setNotice(saved.Title+' reporting route saved and verified.');
      await refresh();
    }catch(e){setPanelError(errorText(e));}
    finally{setSaving(false);saveLock.current=false;}
  }
  const term=search.trim().toLowerCase();
  const filtered=routes.filter(route=>(!mode || route.IMReportingMode===mode) && (!term || [route.Title,route.IMSubsidiary,route.IMBusinessHeadEmail,route.IMBusinessHeadName].some(value=>(value||'').toLowerCase().indexOf(term)>=0)));
  filtered.sort((a,b)=>String(a[sort.key as keyof ReportingRoute]||'').localeCompare(String(b[sort.key as keyof ReportingRoute]||''))*(sort.descending?-1:1));
  const columns:IColumn[]=[
    {key:'Title',name:'Subsidiary',minWidth:160,isResizable:true,onRender:(route:ReportingRoute)=><Link onClick={()=>void open(route)}>{route.Title}</Link>},
    {key:'IMBusinessHeadEmail',name:'Business head recipient',minWidth:230,isResizable:true,onRender:(route:ReportingRoute)=><div>{route.IMBusinessHeadEmail}<div className={styles.secondary}>{route.IMBusinessHeadName||''}</div></div>},
    {key:'IMReportingMode',name:'Reporting mode',minWidth:125,onRender:(route:ReportingRoute)=><span className={styles.mode}>{route.IMReportingMode||'Not set'}</span>},
    {key:'Modified',name:'Last changed (WAT)',minWidth:175,onRender:(route:ReportingRoute)=>watLabel(route.Modified)}
  ].map(column=>({...column,isSorted:sort.key===column.key,isSortedDescending:sort.descending,onColumnClick:()=>setSort({key:column.key,descending:sort.key===column.key?!sort.descending:false})}));
  const canEdit=!!selected && permissions(selected.EffectiveBasePermissions).edit && !!(selected['@odata.etag']||selected['odata.etag']);
  const validation=selected?validateRouteDraft(selected,draft):[];
  return <ThemeProvider theme={theme}><section className={styles.root} aria-label="Reporting Configuration">
    <header className={styles.header}><div className={styles.eyebrow}>Institutional Memory</div><h2>Reporting Configuration</h2><p>Review where each subsidiary's reports are sent and whether its reporting route is active. Only site owners and governance editors can change these settings.</p></header>
    {notice&&<MessageBar onDismiss={()=>setNotice('')} aria-live="polite">{notice}</MessageBar>}
    {error&&<MessageBar messageBarType={MessageBarType.error}>{error}<DefaultButton text="Refresh" onClick={()=>void refresh()}/></MessageBar>}
    <div className={styles.toolbar}><SearchBox ariaLabel="Search subsidiary reporting routes" placeholder="Search subsidiary or recipient" value={search} onChange={(_,value)=>setSearch(value||'')}/><Dropdown label="Reporting mode" selectedKey={mode} options={modeOptions} onChange={(_,option)=>setMode(String(option!.key))}/><DefaultButton text="Refresh" iconProps={{iconName:'Refresh'}} disabled={loading} onClick={()=>void refresh()}/></div>
    {loading?<div role="status" aria-label="Loading reporting routes"><Shimmer/><Shimmer/><Shimmer/></div>:!error&&<><div className={styles.count} aria-live="polite">{filtered.length} of {routes.length} subsidiary routes</div>{!filtered.length?<div className={styles.empty}><h3>{routes.length?'No matching routes':'No routes configured'}</h3><p>{routes.length?'Try another search or mode.':'Contact a site owner before scheduled reporting.'}</p><DefaultButton text="Clear filters" onClick={()=>{setSearch('');setMode('');}}/></div>:<><div className={styles.table}><DetailsList items={filtered} columns={columns} selectionMode={SelectionMode.none} onItemInvoked={route=>void open(route)} ariaLabelForGrid="Subsidiary reporting routes"/></div><div className={styles.cards}>{filtered.map(route=><div className={styles.card} key={route.Id}><h3><Link onClick={()=>void open(route)}>{route.Title}</Link></h3><dl><dt>Recipient</dt><dd>{route.IMBusinessHeadEmail}</dd><dt>Mode</dt><dd>{route.IMReportingMode||'Not set'}</dd><dt>Changed</dt><dd>{watLabel(route.Modified)}</dd></dl></div>)}</div></>}</>}
    <Panel isOpen={!!selected} onDismiss={dismiss} type={PanelType.medium} headerText={selected?.Title||'Reporting route'} closeButtonAriaLabel="Close reporting route" isLightDismiss={!dirty&&!saving}>
      {selected&&<div className={styles.panel}>
        {panelError&&<MessageBar messageBarType={MessageBarType.error} isMultiline>{panelError}</MessageBar>}
        <p>These settings control scheduled reporting. Intake business head alerts use a separate rule; Sustainability intake alerts remain excluded.</p>
        <h3>Route identity and destination</h3><dl><dt>Subsidiary</dt><dd>{selected.IMSubsidiary}</dd><dt>Route ID</dt><dd>{selected.Id}</dd><dt>Library ID</dt><dd>{selected.IMLibraryId||'Not set'}</dd><dt>Intake folder</dt><dd>{selected.IMIntakeFolderPath||'Not set'}</dd></dl>
        <p className={styles.secondary}>These values are fixed here because reporting and intake receipts depend on them.</p>
        <h3>Reporting settings</h3>
        {editing?<><TextField label="Business head email" required value={draft.recipient} onChange={(_,value)=>setDraft({...draft,recipient:value||''})} disabled={saving||panelLoading} maxLength={255}/><Dropdown label="Reporting mode" required selectedKey={draft.mode} options={editModeOptions} onChange={(_,option)=>setDraft({...draft,mode:String(option!.key)})} disabled={saving||panelLoading}/>
          {validation.length>0&&<MessageBar messageBarType={MessageBarType.error}>{validation.join(' ')}</MessageBar>}
          <div className={styles.review}><strong>Before saving</strong><p>Production includes this subsidiary in scheduled reporting and dashboard counts. Test only and Disabled remove it from Production reporting. The business head email receives subsidiary reports when that route runs. This change does not grant site access or change intake alert exclusions.</p></div>
          <div className={styles.actions}><PrimaryButton text="Review change" disabled={saving||panelLoading||!dirty||!!validation.length} onClick={()=>setConfirm(true)}/><DefaultButton text="Cancel editing" disabled={saving} onClick={()=>{setDraft(draftOf(selected));setEditing(false);setPanelError('');}}/><DefaultButton text="Refresh route version" disabled={saving||panelLoading} onClick={()=>void reloadRoute()}/></div></>
        :<><dl><dt>Business head email</dt><dd>{selected.IMBusinessHeadEmail}</dd><dt>Reporting mode</dt><dd>{selected.IMReportingMode||'Not set'}</dd><dt>Last changed</dt><dd>{watLabel(selected.Modified)}</dd></dl><div className={styles.actions}>{canEdit&&<PrimaryButton text="Edit reporting settings" onClick={()=>setEditing(true)} disabled={panelLoading}/>}<DefaultButton text="View version history" onClick={()=>void loadHistory()} disabled={panelLoading}/></div></>}
        {history&&<div><h3>Version history</h3>{history.length?<ul className={styles.history}>{history.map((version,index)=><li key={index}>Version {version.VersionLabel} · {watLabel(version.Created)} · {version.CreatedBy?.Title||'SharePoint user'}</li>)}</ul>:<p>No versions available.</p>}</div>}
      </div>}
    </Panel>
    <Dialog hidden={!confirm} onDismiss={()=>setConfirm(false)} dialogContentProps={{type:DialogType.normal,title:'Confirm reporting change',subText:selected?'Save '+selected.Title+' with recipient '+draft.recipient.trim()+' and mode '+draft.mode+'? This may affect scheduled report delivery and dashboard inclusion.':''}}><DialogFooter><PrimaryButton text="Save change" disabled={saving} onClick={()=>void save()}/><DefaultButton text="Keep editing" onClick={()=>setConfirm(false)}/></DialogFooter></Dialog>
  </section></ThemeProvider>;
}

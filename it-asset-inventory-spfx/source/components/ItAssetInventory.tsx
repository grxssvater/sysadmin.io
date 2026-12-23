import * as React from 'react';
import { DefaultButton, DetailsList, DetailsListLayoutMode, Dropdown, IColumn, IconButton, ISearchBox, MessageBar, MessageBarButton, MessageBarType, Panel, PanelType, PrimaryButton, SearchBox, SelectionMode, TextField, ThemeProvider } from '@fluentui/react';
import * as XLSX from 'xlsx';
import styles from './ItAssetInventory.module.scss';
import { createExampleOrgFluentTheme, getExampleOrgCssVariables } from '../../designSystem';
import { IItAssetInventoryProps } from './IItAssetInventoryProps';
import { AssetService } from '../services/AssetService';
import { IDirectoryUser, UserDirectoryService } from '../services/UserDirectoryService';
import { AssetStatus, assetTypes, IAsset, IAssetFilters, IAuditEntry, IReferenceData, locations, macProcessors, macRam, macStorage, platforms, statuses, subsidiaries, userAssignedTypes, vendors, windowsProcessors, windowsRam, windowsStorage } from './AssetTypes';

interface IUserPickerState { query: string; users: IDirectoryUser[]; isSearching: boolean; message: string; }
interface IState {
  assets: IAsset[];
  filters: IAssetFilters;
  selected?: IAsset;
  draft?: IAsset;
  audit: IAuditEntry[];
  isPanelOpen: boolean;
  isBulkPanelOpen: boolean;
  bulkDrafts: IAsset[];
  directoryPickers: { [key: string]: IUserPickerState };
  isFiltersExpanded: boolean;
  isLoading: boolean;
  isSaving: boolean;
  saveError?: string;
  error?: string;
  notice?: string;
  referenceData: IReferenceData;
}

const ASSET_WORKBENCH_THEME = createExampleOrgFluentTheme('holdings', 'workbench');
const ASSET_WORKBENCH_CSS_VARS = getExampleOrgCssVariables('holdings', 'workbench');
const CAPITAL_SAGE_FONTS_HREF = 'https://tenant.example.invalid/css2?family=JetBrains+Mono:wght@400;500;600&family=Poppins:wght@400;500;600;700&display=swap';

const ensureExampleOrgFonts = (): void => {
  if (typeof document === 'undefined' || document.querySelector('link[data-cs-fonts="poppins"]')) {
    return;
  }
  const link = document.createElement('link');
  link.rel = 'stylesheet';
  link.href = CAPITAL_SAGE_FONTS_HREF;
  link.setAttribute('data-cs-fonts', 'poppins');
  document.head.appendChild(link);
};

const defaultReferenceData: IReferenceData = {
  subsidiaries: [...subsidiaries],
  locations: [...locations],
  assetTypes: [...assetTypes],
  platforms: [...platforms],
  statuses: [...statuses],
  vendors: [...vendors]
};

const timestampAssetId = (): string => { const d = new Date(); const p = (n: number, w: number) => (`000${n}`).slice(-w); return `AST-${d.getFullYear()}${p(d.getMonth() + 1, 2)}${p(d.getDate(), 2)}-${p(d.getHours(), 2)}${p(d.getMinutes(), 2)}${p(d.getSeconds(), 2)}${p(d.getMilliseconds(), 3)}-${Math.floor(Math.random() * 900 + 100)}`; };
const assetIdFor = (serial: string): string => { const clean = String(serial || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); return clean ? `AST-${clean}` : timestampAssetId(); };
const blank = (): IAsset => ({ assetId: timestampAssetId(), assetType: 'Laptop', manufacturer: '', model: '', serialNumber: '', deviceId: '', platform: 'Windows', specifications: '', assignedTo: '', assignedEmail: '', subsidiary: '', location: '', department: '', lifecycleStatus: 'Active', receivedDate: '', purchaseDate: '', returnDate: '', vendor: '', remarks: '', sourceWorkbook: '', sourceSheet: '', sourceRow: '' });
const initialFilters: IAssetFilters = { query: '', subsidiary: '', location: '', assignedTo: '', assetType: '', platform: '', status: '', model: '' };
const clone = <T extends {}>(value: T): T => { const result: any = {}; Object.keys(value).forEach(key => result[key] = (value as any)[key]); return result as T; };

export default class ItAssetInventory extends React.Component<IItAssetInventoryProps, IState> {
  private service: AssetService;
  private directory: UserDirectoryService;
  private userSearchTimers: { [key: string]: number } = {};
  private directorySearchSequences: { [key: string]: number } = {};
  private isSaveInFlight: boolean = false;
  private searchBoxRef = React.createRef<ISearchBox>();

  public constructor(props: IItAssetInventoryProps) {
    super(props);
    this.service = new AssetService(props.spHttpClient, props.webUrl, props.assetsListName, props.auditListName, props.referenceListName);
    this.directory = new UserDirectoryService(props.msGraphClientFactory, props.spHttpClient, props.webUrl, props.directoryCacheListName);
    this.state = {
      assets: [],
      filters: initialFilters,
      audit: [],
      isPanelOpen: false,
      isBulkPanelOpen: false,
      bulkDrafts: [],
      directoryPickers: {},
      isFiltersExpanded: false,
      isLoading: true,
      isSaving: false,
      referenceData: defaultReferenceData
    };
  }

  public componentDidMount(): void {
    ensureExampleOrgFonts();
    document.addEventListener('keydown', this.handleKeyDown);
    this.load();
  }

  public componentWillUnmount(): void {
    document.removeEventListener('keydown', this.handleKeyDown);
    Object.keys(this.userSearchTimers).forEach(key => window.clearTimeout(this.userSearchTimers[key]));
  }

  private handleKeyDown = (e: KeyboardEvent): void => {
    const target = e.target as HTMLElement;
    const isInput = target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable);
    if (e.key === '/' && !isInput) {
      e.preventDefault();
      if (this.searchBoxRef.current) this.searchBoxRef.current.focus();
    } else if (e.key === 'Escape') {
      if (this.state.isPanelOpen) this.setState({ isPanelOpen: false });
      else if (this.state.isBulkPanelOpen) this.setState({ isBulkPanelOpen: false });
      else if (this.state.filters.query) this.setFilter('query', '');
    }
  };

  public render(): React.ReactElement<IItAssetInventoryProps> {
    const filtered = this.filtered();
    const counts = this.counts();
    const hasFilters = this.hasActiveFilters();
    const ref = this.state.referenceData;

    return (
      <ThemeProvider theme={ASSET_WORKBENCH_THEME}>
      <section className={styles.itAssetInventory} style={ASSET_WORKBENCH_CSS_VARS} aria-label="IT Asset Inventory">
        <header className={styles.header}>
          <div className={styles.brandBlock}>
            <span>IT Asset Inventory</span>
            <div>
              <p className={styles.eyebrow}>IT OPERATIONS · ASSET GOVERNANCE</p>
              <h1>IT Asset Inventory</h1>
              <p className={styles.intro}>A governed enterprise register of hardware, infrastructure, and custodian assignments.</p>
            </div>
          </div>
          <div className={styles.headerActions}>
            <DefaultButton iconProps={{ iconName: 'AddTo' }} text="Add multiple assets" onClick={() => this.openBulk()} />
            <PrimaryButton iconProps={{ iconName: 'Add' }} text="Add asset" onClick={() => this.openEditor(blank())} />
          </div>
        </header>

        {this.state.error && (
          <MessageBar messageBarType={MessageBarType.error} actions={<MessageBarButton onClick={() => this.load()}>Try again</MessageBarButton>} onDismiss={() => this.setState({ error: undefined })}>
            {this.state.error}
          </MessageBar>
        )}
        {this.state.notice && (
          <MessageBar messageBarType={MessageBarType.success} onDismiss={() => this.setState({ notice: undefined })}>
            {this.state.notice}
          </MessageBar>
        )}

        <section className={styles.summaryBar} aria-label="Inventory summary">
          <div className={styles.summaryPrimary}>
            <button
              type="button"
              className={`${styles.kpi} ${!this.state.filters.status ? styles.kpiActive : ''}`}
              onClick={() => this.setFilter('status', '')}
              title="Click to view all assets"
            >
              <span>Total assets</span>
              <strong>{counts.total}</strong>
              <small>Registered inventory</small>
            </button>
            <button
              type="button"
              className={`${styles.kpi} ${this.state.filters.status === 'Active' ? styles.kpiActive : ''}`}
              onClick={() => this.setFilter('status', 'Active')}
              title="Click to filter by active assigned assets"
            >
              <span>Assigned</span>
              <strong>{counts.assigned}</strong>
              <small>Named custodian</small>
            </button>
            <button
              type="button"
              className={`${styles.kpi} ${this.state.filters.status === 'Needs review' ? styles.kpiActive : ''}`}
              onClick={() => this.setFilter('status', 'Needs review')}
              title="Click to filter by assets needing review"
            >
              <span>Needs review</span>
              <strong className={counts.review > 0 ? styles.kpiWarningValue : undefined}>{counts.review}</strong>
              <small>Requires a decision</small>
            </button>
          </div>
          <div className={styles.summarySecondary}>
            <button
              type="button"
              className={`${styles.summaryPill} ${this.state.filters.status === 'Active' ? styles.summaryPillActive : ''}`}
              onClick={() => this.setFilter('status', 'Active')}
            >
              <strong>{counts.active}</strong> active
            </button>
            <button
              type="button"
              className={`${styles.summaryPill} ${this.state.filters.status === 'Unassigned' ? styles.summaryPillActive : ''}`}
              onClick={() => this.setFilter('status', 'Unassigned')}
            >
              <strong>{counts.unassigned}</strong> unassigned
            </button>
            <button
              type="button"
              className={`${styles.summaryPill} ${this.state.filters.status === 'Returned' ? styles.summaryPillActive : ''}`}
              onClick={() => this.setFilter('status', 'Returned')}
            >
              <strong>{counts.closed}</strong> returned or retired
            </button>
          </div>
        </section>

        <section className={styles.workspace} aria-label="Asset register">
          <div className={styles.toolbar}>
            <div className={styles.searchWrapper}>
              <SearchBox
                componentRef={this.searchBoxRef}
                placeholder="Search serial, user, model, or asset ID"
                value={this.state.filters.query}
                onChange={(_, value) => this.setFilter('query', value || '')}
              />
              <span className={styles.keyboardShortcut} title="Press / to quickly search">/</span>
            </div>
            <div className={styles.toolbarActions}>
              <DefaultButton
                text={this.state.isFiltersExpanded ? 'Fewer filters' : 'More filters'}
                aria-expanded={this.state.isFiltersExpanded}
                onClick={() => this.setState({ isFiltersExpanded: !this.state.isFiltersExpanded })}
              />
              <DefaultButton text="Export current view" iconProps={{ iconName: 'ExcelDocument' }} onClick={() => this.export(filtered)} />
              {hasFilters && <DefaultButton text="Clear filters" onClick={() => this.setState({ filters: initialFilters })} />}
            </div>
          </div>

          {hasFilters && (
            <div className={styles.activeFiltersBar}>
              <span className={styles.activeFiltersLabel}>Active filters:</span>
              {Object.keys(this.state.filters).map(key => {
                const val = (this.state.filters as any)[key];
                if (!val) return null;
                return (
                  <span className={styles.filterChip} key={key}>
                    <span>{key}: {val}</span>
                    <button type="button" onClick={() => this.setFilter(key as keyof IAssetFilters, '')} title={`Remove ${key} filter`}>×</button>
                  </span>
                );
              })}
              <DefaultButton className={styles.clearChip} text="Reset all" onClick={() => this.setState({ filters: initialFilters })} />
            </div>
          )}

          <div className={styles.filters}>
            {this.filter('assetType', 'Asset type', ref.assetTypes)}
            {this.filter('status', 'Lifecycle status', ref.statuses)}
            {this.filter('subsidiary', 'Subsidiary', ref.subsidiaries)}
            {this.filter('location', 'Location', ref.locations)}
            {this.state.isFiltersExpanded && (
              <React.Fragment>
                {this.filter('assignedTo', 'Assigned user', this.options('assignedTo'))}
                {this.filter('platform', 'Platform', ref.platforms)}
                {this.filter('model', 'Model', this.options('model'))}
              </React.Fragment>
            )}
          </div>

          {this.state.isLoading ? (
            <div className={styles.skeletonContainer} aria-label="Loading asset register…">
              {[1, 2, 3, 4, 5, 6].map(i => (
                <div className={styles.skeletonRow} key={i}>
                  <div className={styles.skeletonCell} style={{ width: '130px' }} />
                  <div className={styles.skeletonCell} style={{ width: '90px' }} />
                  <div className={styles.skeletonCell} style={{ width: '160px' }} />
                  <div className={styles.skeletonCell} style={{ width: '120px' }} />
                  <div className={styles.skeletonCell} style={{ width: '150px' }} />
                  <div className={styles.skeletonCell} style={{ width: '110px' }} />
                  <div className={styles.skeletonCell} style={{ width: '84px', borderRadius: '9999px' }} />
                </div>
              ))}
            </div>
          ) : (
            <div className={styles.tableScroller} role="region" aria-label="Asset register table. Scroll horizontally to see all columns.">
              <DetailsList
                items={filtered}
                columns={this.columns()}
                setKey="asset-register"
                layoutMode={DetailsListLayoutMode.justified}
                selectionMode={SelectionMode.none}
                compact={false}
                onItemInvoked={(item: IAsset) => this.openDetail(item)}
                ariaLabelForGrid="IT asset register"
              />
            </div>
          )}

          {!this.state.isLoading && !filtered.length && (
            <div className={styles.empty}>
              <h2>No assets match this view</h2>
              <p>Clear or adjust filters to return to the register.</p>
              <DefaultButton text="Clear filters" onClick={() => this.setState({ filters: initialFilters })} />
            </div>
          )}
        </section>

        {this.panel()}
        {this.bulkPanel()}
      </section>
      </ThemeProvider>
    );
  }

  private hasActiveFilters(): boolean {
    const f = this.state.filters;
    return !!(f.query || f.subsidiary || f.location || f.assignedTo || f.assetType || f.platform || f.status || f.model);
  }

  private columns(): IColumn[] {
    const optional: any = { className: styles.hideNarrow, headerClassName: styles.hideNarrow };
    return [
      {
        key: 'assetId',
        name: 'Asset ID',
        fieldName: 'assetId',
        minWidth: 118,
        maxWidth: 150,
        isResizable: true,
        onRender: (asset: IAsset) => <span className={styles.monoId}>{asset.assetId}</span>
      },
      { key: 'type', name: 'Type', fieldName: 'assetType', minWidth: 105, maxWidth: 150, isResizable: true },
      { key: 'model', name: 'Model', fieldName: 'model', minWidth: 130, maxWidth: 180, isResizable: true, ...optional },
      {
        key: 'serial',
        name: 'Serial number',
        fieldName: 'serialNumber',
        minWidth: 125,
        maxWidth: 170,
        isResizable: true,
        onRender: (asset: IAsset) => (
          asset.serialNumber
            ? <span className={styles.monoSerial}>{asset.serialNumber}</span>
            : <span className={styles.mutedCell}>-</span>
        )
      },
      { key: 'user', name: 'Assigned to', fieldName: 'assignedTo', minWidth: 130, maxWidth: 180, isResizable: true, ...optional },
      { key: 'location', name: 'Location', fieldName: 'location', minWidth: 110, maxWidth: 150, isResizable: true, ...optional },
      {
        key: 'status',
        name: 'Status',
        minWidth: 108,
        maxWidth: 130,
        onRender: (asset: IAsset) => (
          <span className={(styles as any)['status' + asset.lifecycleStatus.replace(/[^A-Za-z]/g, '')]}>
            {asset.lifecycleStatus}
          </span>
        )
      },
      {
        key: 'actions',
        name: '',
        minWidth: 44,
        maxWidth: 44,
        onRender: (asset: IAsset) => (
          <IconButton
            className={styles.editButton}
            iconProps={{ iconName: 'Edit' }}
            title="Edit asset"
            ariaLabel="Edit asset"
            onClick={() => this.openEditor(asset)}
          />
        )
      }
    ];
  }

  private panel(): React.ReactElement<any> {
    const d = this.state.draft;
    const isUnassigned = !!d && d.lifecycleStatus === 'Unassigned';
    const showUser = !!d && !isUnassigned && userAssignedTypes.indexOf(d.assetType) >= 0;
    const ref = this.state.referenceData;

    return (
      <Panel
        className={styles.panelRoot}
        isOpen={this.state.isPanelOpen}
        onDismiss={() => this.setState({ isPanelOpen: false })}
        type={PanelType.medium}
        headerText={d && d.id ? 'Edit asset' : 'Add asset'}
        closeButtonAriaLabel="Close panel"
      >
        {d && (
          <div className={styles.panelContent}>
            {this.state.saveError && (
              <MessageBar className={styles.saveError} messageBarType={MessageBarType.error} onDismiss={() => this.setState({ saveError: undefined })}>
                {this.state.saveError}
              </MessageBar>
            )}
            <div className={styles.formGrid}>
              {this.text('assetId', 'Asset ID')}
              {this.dropdown('assetType', 'Asset type', ref.assetTypes, true)}
              {this.text('manufacturer', 'Manufacturer')}
              {this.text('model', 'Model')}
              {this.text('serialNumber', 'Serial number')}
              {this.text('deviceId', 'Device ID')}
              {this.dropdown('platform', 'Platform', ref.platforms)}
              {this.specificationsField(d, value => this.change('specifications', value))}
              {!isUnassigned && this.controlledDropdown('subsidiary', 'Subsidiary', ref.subsidiaries, true)}
              {!isUnassigned && this.controlledDropdown('location', 'Location', ref.locations, true)}
              {this.text('department', 'Department')}
              {this.dropdown('lifecycleStatus', 'Lifecycle status', ref.statuses, true)}
              {showUser && this.assignedUserPicker(d, (name, email) => this.changeAssignedUser(name, email))}
              {this.text('receivedDate', 'Received date', false, false, 'date')}
              {this.text('purchaseDate', 'Purchase date', false, false, 'date')}
              {this.text('returnDate', 'Return date', false, false, 'date')}
              {this.controlledDropdown('vendor', 'Vendor / Supplier', ref.vendors)}
              {this.text('remarks', 'Remarks', true)}
            </div>
            {isUnassigned && <p className={styles.unassignedNote}>Unassigned devices are intentionally saved without a subsidiary, location, or named user.</p>}
            {d.id && (
              <div className={styles.provenance}>
                <h3>Source record</h3>
                <p>{d.sourceWorkbook || 'Manually added'} {d.sourceSheet ? '· ' + d.sourceSheet : ''} {d.sourceRow ? '· row ' + d.sourceRow : ''}</p>
              </div>
            )}
            <div className={styles.actions}>
              <PrimaryButton text={this.state.isSaving ? 'Saving — please wait…' : 'Save changes'} disabled={this.state.isSaving} onClick={() => this.save()} />
              {d.id && <DefaultButton text="Retire asset" disabled={this.state.isSaving} onClick={() => this.retire()} />}
            </div>
            {d.id && (
              <div className={styles.audit}>
                <h3>Audit timeline</h3>
                {this.state.audit.length ? (
                  this.state.audit.map(a => (
                    <div className={styles.auditEntry} key={a.id}>
                      <strong>{a.action}</strong>
                      <span>{a.actor} · {new Date(a.created).toLocaleString()}</span>
                      <p>{a.summary}</p>
                    </div>
                  ))
                ) : (
                  <p>No app audit entries yet.</p>
                )}
              </div>
            )}
          </div>
        )}
      </Panel>
    );
  }

  private bulkPanel(): React.ReactElement<any> {
    const items = this.state.bulkDrafts;
    const ref = this.state.referenceData;

    return (
      <Panel
        className={styles.panelRoot}
        isOpen={this.state.isBulkPanelOpen}
        onDismiss={() => this.setState({ isBulkPanelOpen: false })}
        type={PanelType.large}
        headerText="Add multiple assets"
        closeButtonAriaLabel="Close bulk asset entry"
      >
        {this.state.saveError && (
          <MessageBar className={styles.saveError} messageBarType={MessageBarType.error} onDismiss={() => this.setState({ saveError: undefined })}>
            {this.state.saveError}
          </MessageBar>
        )}
        <div className={styles.bulkIntro}>
          <p>Create several assets in one controlled entry session. Each row is validated and audited separately.</p>
          <DefaultButton iconProps={{ iconName: 'Add' }} text="Add row" onClick={() => this.setState({ bulkDrafts: items.concat([blank()]) })} disabled={this.state.isSaving} />
        </div>
        <div className={styles.bulkRows}>
          {items.map((item, index) => {
            const isUnassigned = item.lifecycleStatus === 'Unassigned';
            const showUser = !isUnassigned && userAssignedTypes.indexOf(item.assetType) >= 0;
            return (
              <section className={styles.bulkRow} key={index} aria-label={'Asset row ' + (index + 1)}>
                <div className={styles.bulkRowHeader}>
                  <strong>Asset {index + 1}</strong>
                  <IconButton
                    iconProps={{ iconName: 'Remove' }}
                    title="Remove row"
                    ariaLabel={'Remove asset row ' + (index + 1)}
                    disabled={items.length === 1 || this.state.isSaving}
                    onClick={() => this.setState({ bulkDrafts: items.filter((_, i) => i !== index) })}
                  />
                </div>
                <div className={styles.bulkGrid}>
                  {this.bulkText(index, 'assetId', 'Asset ID')}
                  {this.bulkDropdown(index, 'assetType', 'Asset type', ref.assetTypes)}
                  {this.bulkText(index, 'manufacturer', 'Manufacturer')}
                  {this.bulkText(index, 'model', 'Model')}
                  {this.bulkText(index, 'serialNumber', 'Serial number')}
                  {this.bulkDropdown(index, 'platform', 'Platform', ref.platforms)}
                  {this.specificationsField(item, value => this.changeBulk(index, 'specifications', value), 'bulk-specs-' + index)}
                  {showUser && this.assignedUserPicker(item, (name, email) => this.changeBulkAssignedUser(index, name, email), 'bulk-user-' + index)}
                  {!isUnassigned && this.bulkControlledDropdown(index, 'subsidiary', 'Subsidiary', ref.subsidiaries)}
                  {!isUnassigned && this.bulkControlledDropdown(index, 'location', 'Location', ref.locations)}
                  {this.bulkDropdown(index, 'lifecycleStatus', 'Status', ref.statuses)}
                  {this.bulkControlledDropdown(index, 'vendor', 'Vendor / Supplier', ref.vendors)}
                  {this.bulkText(index, 'remarks', 'Remarks')}
                </div>
              </section>
            );
          })}
        </div>
        <div className={styles.actions}>
          <PrimaryButton text={this.state.isSaving ? 'Saving assets — please wait…' : 'Save ' + items.length + ' asset' + (items.length === 1 ? '' : 's')} disabled={this.state.isSaving} onClick={() => this.saveBulk()} />
          <DefaultButton text="Cancel" disabled={this.state.isSaving} onClick={() => this.setState({ isBulkPanelOpen: false })} />
        </div>
      </Panel>
    );
  }

  private text(key: keyof IAsset, label: string, multiline: boolean = false, required: boolean = false, type: string = 'text'): React.ReactElement<any> {
    const d: any = this.state.draft;
    return <TextField key={key} label={label} value={d[key] || ''} multiline={multiline} required={required} type={type} disabled={key === 'assetId'} onChange={(_, value) => this.change(key, value || '')} />;
  }

  private dropdown(key: keyof IAsset, label: string, values: string[], required: boolean = false): React.ReactElement<any> {
    const d: any = this.state.draft;
    return <Dropdown key={key} label={label} required={required} selectedKey={d[key] || undefined} options={values.map(value => ({ key: value, text: value }))} onChange={(_, option) => this.change(key, option ? String(option.key) : '')} />;
  }

  private controlledDropdown(key: keyof IAsset, label: string, values: string[], required: boolean = false): React.ReactElement<any> {
    const d: any = this.state.draft;
    const selected = d[key] || '';
    const options = selected && values.indexOf(selected) < 0 ? [selected].concat(values) : values;
    return <Dropdown key={key} label={label} required={required} selectedKey={selected || undefined} options={options.map(value => ({ key: value, text: value }))} onChange={(_, option) => this.change(key, option ? String(option.key) : '')} />;
  }

  private bulkText(index: number, key: keyof IAsset, label: string): React.ReactElement<any> {
    const item: any = this.state.bulkDrafts[index];
    return <TextField key={key} label={label} value={item[key] || ''} disabled={key === 'assetId'} onChange={(_, value) => this.changeBulk(index, key, value || '')} />;
  }

  private bulkDropdown(index: number, key: keyof IAsset, label: string, values: string[]): React.ReactElement<any> {
    const item: any = this.state.bulkDrafts[index];
    return <Dropdown key={key} label={label} selectedKey={item[key] || undefined} options={values.map(value => ({ key: value, text: value }))} onChange={(_, option) => this.changeBulk(index, key, option ? String(option.key) : '')} />;
  }

  private bulkControlledDropdown(index: number, key: keyof IAsset, label: string, values: string[]): React.ReactElement<any> {
    const item: any = this.state.bulkDrafts[index];
    const selected = item[key] || '';
    const options = selected && values.indexOf(selected) < 0 ? [selected].concat(values) : values;
    return <Dropdown key={key} label={label} selectedKey={selected || undefined} options={options.map(value => ({ key: value, text: value }))} onChange={(_, option) => this.changeBulk(index, key, option ? String(option.key) : '')} />;
  }

  private assignedUserPicker(asset: IAsset, onSelect: (name: string, email: string) => void, key: string = 'assigned-user'): React.ReactElement<any> {
    const picker = this.state.directoryPickers[key] || { query: '', users: [], isSearching: false, message: 'Type at least two characters to search SharePoint people.' };
    const selected = asset.assignedTo && asset.assignedEmail;
    return (
      <div className={styles.userPicker} key={key}>
        <label className={styles.peoplePickerLabel}>Assigned user{asset.lifecycleStatus === 'Active' ? <span aria-hidden="true"> *</span> : ''}</label>
        {selected ? (
          <div className={styles.selectedPerson} aria-live="polite">
            <div>
              <strong>{asset.assignedTo}</strong>
              <span>{asset.assignedEmail}</span>
            </div>
            <DefaultButton className={styles.clearPerson} text="Change" onClick={() => this.clearUserPicker(key, onSelect)} />
          </div>
        ) : (
          <React.Fragment>
            <TextField ariaLabel="Search SharePoint people" placeholder="Type a name or email address" value={picker.query} autoComplete="off" onChange={(_, value) => this.searchDirectory(key, value || '')} />
            <div className={styles.peopleResults} role="listbox" aria-label="SharePoint people search results">
              {picker.users.map(user => (
                <button type="button" key={user.email} className={styles.personOption} role="option" aria-selected="false" onClick={() => this.selectDirectoryUser(key, user, onSelect)}>
                  <strong>{user.displayName}</strong>
                  <span>{user.email}</span>
                </button>
              ))}
            </div>
            <span className={styles.fieldHint} aria-live="polite">
              {picker.isSearching ? 'Searching SharePoint people…' : picker.message}
              {!picker.isSearching && picker.query.length >= 2 && picker.message === 'Directory lookup is temporarily unavailable.' && (
                <DefaultButton className={styles.retryDirectory} text="Try again" onClick={() => this.searchDirectory(key, picker.query, true)} />
              )}
            </span>
          </React.Fragment>
        )}
      </div>
    );
  }

  private clearUserPicker(key: string, onSelect: (name: string, email: string) => void): void {
    onSelect('', '');
    this.setPickerState(key, { query: '', users: [], isSearching: false, message: 'Type at least two characters to search SharePoint people.' });
  }

  private selectDirectoryUser(key: string, user: IDirectoryUser, onSelect: (name: string, email: string) => void): void {
    onSelect(user.displayName, user.email);
    this.setPickerState(key, { query: '', users: [], isSearching: false, message: 'Verified SharePoint person selected.' });
  }

  private setPickerState(key: string, picker: IUserPickerState): void {
    this.setState({ directoryPickers: { ...this.state.directoryPickers, [key]: picker } });
  }

  private searchDirectory(key: string, value: string, immediate: boolean = false): void {
    if (this.userSearchTimers[key]) window.clearTimeout(this.userSearchTimers[key]);
    const term = value.trim();
    if (term.length < 2) {
      this.setPickerState(key, { query: value, users: [], isSearching: false, message: 'Type at least two characters to search SharePoint people.' });
      return;
    }
    const sequence = (this.directorySearchSequences[key] || 0) + 1;
    this.directorySearchSequences[key] = sequence;
    this.setPickerState(key, { query: value, users: [], isSearching: true, message: 'Searching SharePoint people…' });
    const run = () => {
      this.directory.search(term).then(users => {
        if (sequence !== this.directorySearchSequences[key]) return;
        this.setPickerState(key, { query: value, users, isSearching: false, message: users.length ? 'Choose a verified SharePoint person from the results.' : 'No matching SharePoint person found.' });
      }).catch(() => {
        if (sequence !== this.directorySearchSequences[key]) return;
        this.setPickerState(key, { query: value, users: [], isSearching: false, message: 'Directory lookup is temporarily unavailable.' });
      });
    };
    if (immediate) run();
    else this.userSearchTimers[key] = window.setTimeout(run, 250);
  }

  private specificationsField(asset: IAsset, onChange: (value: string) => void, key: string = 'specifications'): React.ReactElement<any> {
    const options = asset.platform === 'macOS' ? { processor: macProcessors, ram: macRam, storage: macStorage } : asset.platform === 'Windows' ? { processor: windowsProcessors, ram: windowsRam, storage: windowsStorage } : undefined;
    if (!options) return <TextField key={key} label="Specifications" value={asset.specifications || ''} multiline={true} onChange={(_, value) => onChange(value || '')} />;
    const parts = this.specificationParts(asset.specifications);
    return (
      <React.Fragment key={key}>
        <Dropdown label="Processor" selectedKey={parts.processor || undefined} options={options.processor.map(value => ({ key: value, text: value }))} onChange={(_, option) => onChange(this.composeSpecifications(parts, 'processor', option ? String(option.key) : ''))} />
        <Dropdown label="RAM" selectedKey={parts.ram || undefined} options={options.ram.map(value => ({ key: value, text: value }))} onChange={(_, option) => onChange(this.composeSpecifications(parts, 'ram', option ? String(option.key) : ''))} />
        <Dropdown label="Storage" selectedKey={parts.storage || undefined} options={options.storage.map(value => ({ key: value, text: value }))} onChange={(_, option) => onChange(this.composeSpecifications(parts, 'storage', option ? String(option.key) : ''))} />
      </React.Fragment>
    );
  }

  private specificationParts(value: string): { processor: string; ram: string; storage: string } {
    const parts: any = { processor: '', ram: '', storage: '' };
    String(value || '').split('|').forEach(part => {
      const match = part.match(/^\s*(Processor|RAM|Storage)\s*:\s*(.*?)\s*$/i);
      if (match) parts[match[1].toLowerCase()] = match[2];
    });
    return parts;
  }

  private composeSpecifications(parts: { processor: string; ram: string; storage: string }, key: string, value: string): string {
    const next: any = { processor: parts.processor, ram: parts.ram, storage: parts.storage };
    next[key] = value;
    return [['Processor', next.processor], ['RAM', next.ram], ['Storage', next.storage]].filter(pair => pair[1]).map(pair => pair[0] + ': ' + pair[1]).join(' | ');
  }

  private filter(key: keyof IAssetFilters, label: string, values: string[]): React.ReactElement<any> {
    const all = '__all__';
    const selected = (this.state.filters as any)[key] || all;
    return (
      <Dropdown
        key={key}
        label={label}
        selectedKey={selected}
        options={[{ key: all, text: 'All' }].concat(values.map(value => ({ key: value, text: value })))}
        onChange={(_, option) => this.setFilter(key, option && String(option.key) !== all ? String(option.key) : '')}
      />
    );
  }

  private options(key: keyof IAsset): string[] {
    return this.state.assets.map(a => String((a as any)[key] || '')).filter(Boolean).filter((v, i, all) => all.indexOf(v) === i).sort();
  }

  private filtered(): IAsset[] {
    const f = this.state.filters;
    const q = f.query.toLowerCase();
    return this.state.assets.filter(a =>
      (!q || [a.assetId, a.serialNumber, a.assignedTo, a.model, a.manufacturer, a.vendor].join(' ').toLowerCase().indexOf(q) >= 0) &&
      (!f.subsidiary || a.subsidiary === f.subsidiary) &&
      (!f.location || a.location === f.location) &&
      (!f.assignedTo || a.assignedTo === f.assignedTo) &&
      (!f.assetType || a.assetType === f.assetType) &&
      (!f.platform || a.platform === f.platform) &&
      (!f.status || a.lifecycleStatus === f.status) &&
      (!f.model || a.model === f.model)
    );
  }

  private counts(): any {
    const a = this.state.assets;
    return {
      total: a.length,
      active: a.filter(x => x.lifecycleStatus === 'Active').length,
      assigned: a.filter(x => !!x.assignedTo && x.lifecycleStatus === 'Active').length,
      unassigned: a.filter(x => x.lifecycleStatus === 'Unassigned' || (!x.assignedTo && x.lifecycleStatus === 'Active')).length,
      closed: a.filter(x => x.lifecycleStatus === 'Returned' || x.lifecycleStatus === 'Retired').length,
      review: a.filter(x => x.lifecycleStatus === 'Needs review').length
    };
  }

  private async load(): Promise<void> {
    try {
      this.setState({ isLoading: true, error: undefined });
      const [assets, referenceData] = await Promise.all([
        this.service.getAssets(),
        this.service.getReferenceData()
      ]);
      this.setState({ assets, referenceData, isLoading: false });
    } catch (e) {
      this.setState({ error: (e as Error).message, isLoading: false });
    }
  }

  private async openDetail(asset: IAsset): Promise<void> {
    this.setState({ selected: asset, draft: clone(asset), isPanelOpen: true, audit: [] });
    try {
      this.setState({ audit: await this.service.getAudit(asset.assetId) });
    } catch (_) {
      /* audit remains empty */
    }
  }

  private openEditor(asset: IAsset): void {
    this.setState({ selected: asset.id ? asset : undefined, draft: clone(asset), isPanelOpen: true, audit: [], saveError: undefined });
    if (asset.id) {
      this.service.getAudit(asset.assetId).then(audit => this.setState({ audit }));
    }
  }

  private change(key: keyof IAsset, value: string): void {
    const draft: any = clone(this.state.draft as IAsset);
    draft[key] = value;
    if (key === 'serialNumber' && !draft.id) draft.assetId = assetIdFor(value);
    if (key === 'platform') draft.specifications = '';
    if ((key === 'assetType' && userAssignedTypes.indexOf(value) < 0) || (key === 'lifecycleStatus' && value === 'Unassigned')) {
      draft.assignedTo = '';
      draft.assignedEmail = '';
    }
    if (key === 'lifecycleStatus' && value === 'Unassigned') {
      draft.subsidiary = '';
      draft.location = '';
    }
    this.setState({ draft });
  }

  private changeBulk(index: number, key: keyof IAsset, value: string): void {
    const drafts = this.state.bulkDrafts.map(clone);
    const draft: any = drafts[index];
    draft[key] = value;
    if (key === 'serialNumber') draft.assetId = assetIdFor(value);
    if (key === 'platform') draft.specifications = '';
    if ((key === 'assetType' && userAssignedTypes.indexOf(value) < 0) || (key === 'lifecycleStatus' && value === 'Unassigned')) {
      draft.assignedTo = '';
      draft.assignedEmail = '';
    }
    if (key === 'lifecycleStatus' && value === 'Unassigned') {
      draft.subsidiary = '';
      draft.location = '';
    }
    this.setState({ bulkDrafts: drafts });
  }

  private changeAssignedUser(name: string, email: string): void {
    const draft: any = clone(this.state.draft as IAsset);
    draft.assignedTo = name;
    draft.assignedEmail = email;
    this.setState({ draft });
  }

  private changeBulkAssignedUser(index: number, name: string, email: string): void {
    const bulkDrafts = this.state.bulkDrafts.map(clone);
    bulkDrafts[index].assignedTo = name;
    bulkDrafts[index].assignedEmail = email;
    this.setState({ bulkDrafts });
  }

  private setFilter(key: keyof IAssetFilters, value: string): void {
    const filters: any = clone(this.state.filters);
    filters[key] = value;
    this.setState({ filters });
  }

  private openBulk(): void {
    this.setState({ bulkDrafts: [blank()], isBulkPanelOpen: true, error: undefined, saveError: undefined });
  }

  private async save(): Promise<void> {
    if (this.isSaveInFlight) return;
    this.isSaveInFlight = true;
    try {
      this.setState({ isSaving: true, saveError: undefined });
      await this.service.saveAsset(this.state.draft as IAsset, this.state.selected, this.state.assets);
      this.setState({ isPanelOpen: false, notice: 'Asset saved and audit event recorded.', isSaving: false });
      await this.load();
    } catch (e) {
      this.setState({ saveError: this.saveFailureMessage(e), isSaving: false });
    } finally {
      this.isSaveInFlight = false;
    }
  }

  private async retire(): Promise<void> {
    if (!this.state.draft || !window.confirm('Retire this asset? It will remain in the audit trail and can be restored from SharePoint version history.')) return;
    try {
      await this.service.retireAsset(this.state.draft, this.state.assets);
      this.setState({ isPanelOpen: false, notice: 'Asset retired and audit event recorded.' });
      await this.load();
    } catch (e) {
      this.setState({ error: (e as Error).message });
    }
  }

  private async saveBulk(): Promise<void> {
    if (this.isSaveInFlight) return;
    this.isSaveInFlight = true;
    try {
      this.setState({ isSaving: true, saveError: undefined });
      const knownAssets = this.state.assets.map(clone);
      for (const item of this.state.bulkDrafts) {
        const saved = await this.service.saveAsset(item, undefined, knownAssets);
        knownAssets.push(saved);
      }
      this.setState({ isSaving: false, isBulkPanelOpen: false, notice: this.state.bulkDrafts.length + ' assets saved and individually audited.' });
      await this.load();
    } catch (e) {
      this.setState({ isSaving: false, saveError: this.saveFailureMessage(e) });
    } finally {
      this.isSaveInFlight = false;
    }
  }

  private saveFailureMessage(error: unknown): string {
    const message = error instanceof Error ? error.message : 'The asset could not be saved.';
    if (message.indexOf('HTTP 403') >= 0 || message.indexOf('Access denied') >= 0) {
      return 'You do not have permission to add or update IT Assets. Ask a site owner to grant you Edit access to the IT Assets and IT Asset Audit Log lists.';
    }
    if (message.indexOf('HTTP 401') >= 0) {
      return 'Your SharePoint session has expired. Refresh the page, sign in again, and retry; your entered values are still shown here.';
    }
    if (message.indexOf('HTTP 412') >= 0 || message.indexOf('Concurrency conflict') >= 0) {
      return 'Concurrency conflict detected: Another administrator has modified this asset record. Please reload the asset before saving your changes.';
    }
    return message + ' Your entered values have not been cleared.';
  }

  private export(items: IAsset[]): void {
    const rows = items.map(a => ({
      'Asset ID': a.assetId,
      Type: a.assetType,
      Manufacturer: a.manufacturer,
      Model: a.model,
      'Serial Number': a.serialNumber,
      'Device ID': a.deviceId,
      Platform: a.platform,
      'Assigned To': a.assignedTo,
      'Assigned Email': a.assignedEmail,
      Subsidiary: a.subsidiary,
      Location: a.location,
      Department: a.department,
      Status: a.lifecycleStatus,
      'Vendor / Supplier': a.vendor,
      Specifications: a.specifications,
      Remarks: a.remarks
    }));
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.json_to_sheet(rows), 'IT Assets');
    XLSX.writeFile(book, 'IT-Asset-Inventory-' + new Date().toISOString().slice(0, 10) + '.xlsx');
  }
}

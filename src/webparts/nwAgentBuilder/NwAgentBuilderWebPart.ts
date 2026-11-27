import { Version } from '@microsoft/sp-core-library';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { BRIDGE_HTML as bridgeHtml, REPORT_HTML as reportHtml } from './generated/embeddedHtml';
import {
  ACTIONS_LIST_SPEC,
  ColumnSpec,
  LIST_SPECS,
  ListKey,
  ListSpec,
  REGISTER_LIST_SPEC
} from './listSchema';

/* ------------------------------------------------------------------------ */
/* Types                                                                     */
/* ------------------------------------------------------------------------ */

export interface INwAgentBuilderWebPartProps {
  /** Folder (relative to the site) holding the AgentExport, ActiveUsers and Franchise subfolders. */
  sourceFolder: string;
  registerList: string;
  actionsList: string;
  historyList: string;
  readinessList: string;
  /** Keep only rows whose Platform is Agent Builder when the export has a Platform column. */
  agentBuilderOnly: boolean;
  /** Sync automatically when an editor opens the page and a newer agent export is found. */
  autoSync: boolean;
  folderLoading: boolean;
  /** Optional: only allow syncing from this site URL. */
  allowedSiteUrl: string;
  /** Height of the dashboard area in pixels (0 = fill the window). */
  frameHeight: string;
}

type SourceKind = 'agents' | 'users' | 'franchise';
type FieldValue = string | number | boolean | null;

interface SourceContent {
  kind: SourceKind;
  name: string;
  modifiedAt: string;
  text: string;
  version: string;
}

interface DashboardSnapshot {
  schemaVersion: 1;
  generatedAt: string;
  savedAt?: string;
  agentBuilderOnly: boolean;
  sources: SourceContent[];
  agentSourceOverridden?: boolean;
}

interface SharePointFile {
  Name: string;
  TimeLastModified: string;
  ServerRelativeUrl: string;
}

interface RegisterRecord {
  AgentId: string;
  Agent: string;
  [field: string]: FieldValue;
}

interface ActionRecord {
  ActionKey: string;
  AgentId: string;
  AgentName: string;
  Finding: string;
  [field: string]: FieldValue;
}

interface SyncPayload {
  records: RegisterRecord[];
  actions: ActionRecord[];
  snapshot: Record<string, FieldValue>;
  skippedNoId: number;
  duplicateIds: number;
  platformNote: string;
}

interface ResolvedField {
  internalName: string;
  entityName: string;
  type: string;
  maxLength: number;
  choices: string[];
  indexed: boolean;
}

interface ResolvedList {
  title: string;
  spec: ListSpec;
  fields: Record<string, ResolvedField>;
  missing: string[];
  indexedFieldNames?: string[];
}

interface ListItem {
  Id: number;
  [field: string]: unknown;
}

type GovernanceListKey = 'register' | 'actions';

interface SyncCounters {
  agentsAdded: number;
  agentsUpdated: number;
  agentsUnchanged: number;
  agentsAbsent: number;
  actionsOpened: number;
  actionsReopened: number;
  actionsResolved: number;
  actionsUpdated: number;
}

interface ReadinessCheckSpec {
  key: string;
  title: string;
  priority: 'High' | 'Medium' | 'Low';
  why: string;
  action: string;
}

interface ReleaseCriterion {
  key: string;
  title: string;
  prompt: string;
}

interface ReleaseCriterionAnswer {
  key: string;
  status: string;
  evidence: string;
}

const CHANNEL = 'nw-agent-builder';
const SOURCE_SUBFOLDERS: Record<SourceKind, string> = {
  agents: 'AgentExport',
  users: 'ActiveUsers',
  franchise: 'Franchise'
};
const SOURCE_LABELS: Record<SourceKind, string> = {
  agents: 'Agent export',
  users: 'Active users',
  franchise: 'Franchise data (CEO-1)'
};
const STATUS_OPEN = 'Open';
const STATUS_IN_PROGRESS = 'In progress';
const STATUS_RESOLVED = 'Resolved – awaiting verification';
const STATUS_CLOSED = 'Closed';
const WRITE_CONCURRENCY = 4;
const MAX_RETRIES = 5;
const DASHBOARD_SNAPSHOT_FILE = 'NWAgentBuilderDashboardSnapshot.json';
const LEGACY_PER_CHECK_FIELDS = ['IsDormant', 'IsNeverUsed', 'IsGenericName', 'IsDuplicateName', 'IsMissingOwner', 'HasNoKnowledgeSource'];

const BUTTON = 'border-radius:20px;padding:9px 16px;font:700 13px "Segoe UI",Segoe,Arial,sans-serif;cursor:pointer;';
const PRIMARY_BUTTON = `${BUTTON}background:#5A287D!important;background-color:#5A287D!important;color:#fff!important;border:1px solid #5A287D!important;font-weight:700!important;`;
const SECONDARY_BUTTON = `${BUTTON}background:#fff;color:#5A287D;border:1px solid #C9BBD4;`;
const GOVERNANCE_PAGE_SIZE = 100;
const GOVERNANCE_FILTER_OPTIONS_PAGE_SIZE = 5000;
const READINESS_PAGE_SIZE = 100;
const AGENT_STATUS_FILTER_OPTIONS = ['Available', 'Blocked', 'Not available', 'Draft', 'Not activated'];
const RELEASE_CRITERION_STATUSES = ['Not assessed', 'Met', 'Not met', 'Not applicable', 'Unknown'];
const RELEASE_CRITERIA: ReleaseCriterion[] = [
  { key: 'purposeScope', title: 'Purpose and scope', prompt: 'Is the intended purpose, scope, user group, and prohibited use documented?' },
  { key: 'aiDisclosure', title: 'AI disclosure', prompt: 'Are users told when they are interacting with an AI agent?' },
  { key: 'contentLabelling', title: 'Generated-content labelling', prompt: 'Is AI-generated content clearly identified where required?' },
  { key: 'humanOversight', title: 'Human oversight', prompt: 'Is meaningful human oversight and escalation available for consequential outcomes?' },
  { key: 'knowledgeSources', title: 'Approved knowledge sources', prompt: 'Are knowledge sources approved, current, and permissioned appropriately?' },
  { key: 'accessPermissions', title: 'Access and permissions', prompt: 'Are access controls and source permissions appropriate for intended users?' },
  { key: 'privacy', title: 'Privacy', prompt: 'Have privacy, data minimisation, retention, and personal-data handling been assessed?' },
  { key: 'fairnessAccessibility', title: 'Fairness and accessibility', prompt: 'Have relevant fairness, accessibility, and user impact risks been assessed?' },
  { key: 'limitations', title: 'User-facing limitations', prompt: 'Are limitations, accuracy risks, and appropriate use expectations communicated?' },
  { key: 'accountableOwner', title: 'Accountable owner and review date', prompt: 'Is an accountable owner assigned with a scheduled review date?' }
];
const READINESS_CHECKS: ReadinessCheckSpec[] = [
  { key: 'dormant', title: 'Dormant', priority: 'High', why: 'Never used or never modified; confirm whether it remains needed.', action: 'Confirm business purpose with the owner and retire it if it is no longer needed.' },
  { key: 'neverused', title: 'Never used', priority: 'High', why: 'No usage was recorded in the available export.', action: 'Ask the owner to share, promote or retire the agent and confirm its purpose.' },
  { key: 'generic', title: 'Generic name', priority: 'High', why: 'A generic name can make the agent difficult to identify and govern.', action: 'Give the agent a clear, business-specific name and meaningful description.' },
  { key: 'duplicate', title: 'Duplicate name', priority: 'Medium', why: 'Other agents have the same name, which can confuse users and reviewers.', action: 'Review the similarly named agents; consolidate or rename them.' },
  { key: 'missingowner', title: 'Missing owner', priority: 'Medium', why: 'No accountable owner was identified in the export.', action: 'Assign an accountable owner or retire the agent.' },
  { key: 'noknowledge', title: 'No knowledge source', priority: 'Low', why: 'No knowledge source was identified in the available metadata.', action: 'Confirm whether a source is needed and use approved knowledge sources where appropriate.' }
];

interface GovernanceFilterOptions {
  franchises: string[];
  agentNames: string[];
  publisherTypes: string[];
  agentStatuses: string[];
}

function sortNewestFirst(files: SharePointFile[]): SharePointFile[] {
  const parseFileDate = (name: string): number => {
    const source = String(name || '');
    const ymd = source.match(/(?:^|[^0-9])((?:19|20)\d{2})[-_]?([01]\d)[-_]?([0-3]\d)(?:[^0-9]|$)/);
    if (!ymd) {
      return Number.NaN;
    }
    const year = Number(ymd[1]);
    const month = Number(ymd[2]);
    const day = Number(ymd[3]);
    const date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) {
      return Number.NaN;
    }
    return date.getTime();
  };
  return files.slice().sort((a, b) => {
    const dateA = parseFileDate(a.Name);
    const dateB = parseFileDate(b.Name);
    if (!Number.isNaN(dateA) && !Number.isNaN(dateB) && dateA !== dateB) {
      return dateB - dateA;
    }
    if (!Number.isNaN(dateA) && Number.isNaN(dateB)) {
      return -1;
    }
    if (Number.isNaN(dateA) && !Number.isNaN(dateB)) {
      return 1;
    }
    return Date.parse(b.TimeLastModified) - Date.parse(a.TimeLastModified);
  });
}

function hashText(text: string): string {
  // FNV-1a 32-bit: enough to detect a change in an item's sync-owned values.
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index++) {
    hash ^= text.charCodeAt(index);
    hash = Math.imul ? Math.imul(hash, 0x01000193) : (hash * 0x01000193) | 0;
  }
  return ('00000000' + (hash >>> 0).toString(16)).slice(-8);
}

function decodeCsv(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  let encoding = 'utf-8';
  if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
    encoding = 'utf-16le';
  } else if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
    encoding = 'utf-16be';
  }
  return new TextDecoder(encoding).decode(buffer).replace(/^\uFEFF/, '');
}

function escapeXml(value: string): string {
  return value.replace(/[&<>"']/g, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\'': '&apos;'
  } as Record<string, string>)[character]);
}

function wait(milliseconds: number): Promise<void> {
  return new Promise<void>(resolve => window.setTimeout(resolve, milliseconds));
}

/* ------------------------------------------------------------------------ */
/* Web part                                                                  */
/* ------------------------------------------------------------------------ */

export default class NwAgentBuilderWebPart extends BaseClientSideWebPart<INwAgentBuilderWebPartProps> {
  private frame?: HTMLIFrameElement;
  private statusElement?: HTMLElement;
  private sources: Partial<Record<SourceKind, SourceContent>> = {};
  private agentSourceOverridden = false;
  private reportGeneratedAt?: string;
  private reportSavedAt?: string;
  private savedReportGeneratedAt?: string;
  private reportFilterOverride?: boolean;
  private busy = false;
  private autoSyncChecked = false;
  private readonly messageHandlers: Array<(event: MessageEvent) => void> = [];
  private governanceList?: ResolvedList;
  private governanceListKey: GovernanceListKey = 'register';
  private governancePageUrls: string[] = [];
  private governancePageNumber = 0;
  private governanceItems: ListItem[] = [];
  private governanceTotalCount = 0;
  private governanceCountLoaded = false;
  private readonly governanceFilterOptions: Partial<Record<GovernanceListKey, GovernanceFilterOptions>> = {};
  private governanceSearchQuery = '';
  private governanceSearchTimer?: number;
  private governanceLoadVersion = 0;
  private selectedGovernanceItem?: ListItem;
  private readinessPayload?: SyncPayload;
  private readinessPageNumber = 0;
  private readinessPublisherType = '';
  private selectedReadinessRecord?: RegisterRecord;
  private readinessHistory: ListItem[] = [];
  private readinessList?: ResolvedList;
  private readinessGateGovernanceBlocks: string[] = [];
  private aiActRecords: RegisterRecord[] = [];
  private aiActItems = new Map<string, ListItem>();
  private aiActQueuePageNumber = 0;
  private aiActRegisterList?: ResolvedList;
  private selectedAiActRecord?: RegisterRecord;
  private selectedAiActList?: ResolvedList;
  private selectedAiActItemId?: number;
  private aiActReviewWindow?: Window;
  private restoreAiActReview?: () => void;
  private aiActSaving = false;
  private aiActLoadVersion = 0;

  /* ---------------- Lifecycle ---------------- */

  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  private installTopToolbarStyles(): void {
    const styleId = 'nw-agent-builder-top-toolbar-styles';
    if (document.getElementById(styleId)) {
      return;
    }
    const style = document.createElement('style');
    style.id = styleId;
    const nonce = (document.querySelector('script[nonce]') as HTMLScriptElement | null)?.nonce;
    if (nonce) {
      style.nonce = nonce;
    }
    style.textContent = `
      #nwTopToolbar button.nwTopPurpleButton,
      #nwTopToolbar button.nwTopPurpleButton:hover,
      #nwTopToolbar button.nwTopPurpleButton:focus,
      #nwTopToolbar button.nwTopPurpleButton:active {
        appearance:none!important;
        -webkit-appearance:none!important;
        background:#5A287D!important;
        background-color:#5A287D!important;
        background-image:none!important;
        border:1px solid #5A287D!important;
        border-radius:20px!important;
        color:#FFFFFF!important;
        font-family:"Segoe UI",Segoe,Arial,sans-serif!important;
        font-size:13px!important;
        font-weight:700!important;
        line-height:normal!important;
        padding:9px 16px!important;
        text-decoration:none!important;
        box-shadow:none!important;
      }
      #nwTopToolbar button.nwTopPurpleButton:hover,
      #nwTopToolbar button.nwTopPurpleButton:focus,
      #nwTopToolbar button.nwTopPurpleButton:active {
        background:#3C1053!important;
        background-color:#3C1053!important;
        border-color:#3C1053!important;
        color:#FFFFFF!important;
      }
      #nwTopToolbar button.nwTopPurpleButton:focus-visible {
        outline:2px solid #3C1053!important;
        outline-offset:2px!important;
      }`;
    document.head.appendChild(style);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onDispose(): void {
    this.closeAiActReviewWindow();
    this.messageHandlers.forEach(handler => window.removeEventListener('message', handler));
    this.messageHandlers.length = 0;
    super.onDispose();
  }

  public render(): void {
    this.closeAiActReviewWindow();
    this.messageHandlers.forEach(handler => window.removeEventListener('message', handler));
    this.messageHandlers.length = 0;
    this.sources = {};
    this.reportGeneratedAt = undefined;
    this.reportSavedAt = undefined;
    this.savedReportGeneratedAt = undefined;
    this.agentSourceOverridden = false;
    this.autoSyncChecked = false;

    const height = parseInt(this.properties.frameHeight || '0', 10);
    const frameHeight = height > 0 ? `${height}px` : 'calc(100vh - 120px)';

    this.domElement.innerHTML = `
      <div class="nw-ab" style="width:100%;font:13px 'Segoe UI',Segoe,Arial,sans-serif;color:#3C1053">
        <div id="nwTopToolbar" style="display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:10px 12px;background:#F7F3FB;border:1px solid #E7DEF0;border-radius:10px 10px 0 0">
          <button id="nwRefresh" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Refresh data from SharePoint Documents/Agent Builder Dashboard source folders (AgentExport, ActiveUsers, Franchise).">Refresh data</button>
          <button id="nwSaveReport" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Save the uploaded datasets and report snapshot in this SharePoint site for other viewers. This does not sync the lists.">Save shared report</button>
          <button id="nwSync" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Save the dashboard results to the SharePoint register, action and history lists. Nothing is deleted and people's review fields are never overwritten.">Sync to SharePoint lists</button>
          <button id="nwViewEditGovernance" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="View every field and edit human-owned governance fields in the SharePoint lists.">View/Edit Governance Register/Action Tracker</button>
          <button id="nwReadinessChecks" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}">Agent Release Readiness Check</button>
          <button id="nwAiSuggestions" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}">EU AI Act Suggestions</button>
          <button id="nwOpenRegister" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}">Open Governance Register</button>
          <button id="nwOpenActions" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}">Open Action Tracker</button>
          <button id="nwOpenReadiness" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}">Open Agent Readiness checks list</button>
          <button id="nwOpenHistory" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}">Open Sync History</button>
          <button id="nwSetup" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Create any missing lists, columns and source folders on this site. Needs Manage Lists permission.">Set up lists &amp; folders</button>
          <span style="flex:1 1 auto"></span>
          <button id="nwChangeAgents" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Choose a local agent export. Use Save shared report to retain the dataset in SharePoint.">Upload Agent Export data</button>
          <button id="nwChangeUsers" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Choose a local active users export. Use Save shared report to retain it.">Upload Active Users data</button>
          <button id="nwChangeFranchise" class="nwTopPurpleButton" type="button" style="${PRIMARY_BUTTON}" title="Choose a CEO-3 mapping, or CEO-1 for an older export. Use Save shared report to retain it.">Change Franchise data</button>
          <input id="nwFileAgents" type="file" accept=".csv,text/csv" hidden>
          <input id="nwFileUsers" type="file" accept=".csv,text/csv" hidden>
          <input id="nwFileFranchise" type="file" accept=".csv,text/csv" hidden>
        </div>
        <div id="nwStatus" role="status" aria-live="polite" style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;overflow-wrap:anywhere;padding:8px 12px;border:1px solid #E7DEF0;border-top:0;background:#fff;color:#6B5C78;min-height:18px">
          <span id="nwLoadingIndicator" hidden aria-hidden="true" style="width:13px;height:13px;border:2px solid #D9CBE2;border-top-color:#5A287D;border-radius:50%;animation:nw-spin .8s linear infinite"></span>
          <span id="nwStatusText">Loading the last saved report…</span>
        </div>
        <div style="padding:6px 12px;background:#F7F3FB;border:1px solid #E7DEF0">
          <span id="nwReportSavedState">Shared report: not loaded</span> · <span id="nwLastSyncState">Last successful list sync: checking…</span>
          <span> · Uploads remain unsaved until you select Save shared report. Sync to lists is separate.</span>
        </div>
        <style>@keyframes nw-spin{to{transform:rotate(360deg)}}@media(max-width:700px){#nwGovernanceModal,#nwGovernanceEditorModal,#nwReadinessModal,#nwAiActModal{padding:0!important}#nwGovernanceModal>section,#nwGovernanceEditorModal>section,#nwReadinessModal>section,#nwAiActModal>section{width:100%!important;height:100%!important;border-radius:0!important}}</style>
        <div id="nwGovernanceModal" style="display:none;position:fixed;inset:0;z-index:100000;background:rgba(35,18,44,.62);align-items:center;justify-content:center;padding:16px">
          <section role="dialog" aria-modal="true" aria-labelledby="nwGovernanceTitle" style="display:flex;flex-direction:column;width:min(1500px,100%);height:min(920px,94vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.35);overflow:hidden;color:#3C1053">
            <header style="display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff">
              <h2 id="nwGovernanceTitle" style="font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0">Governance Register / Action Tracker</h2>
              <span style="flex:1"></span>
              <button id="nwGovernanceClose" type="button" aria-label="Close register and action tracker" style="${BUTTON}background:#fff;color:#5A287D;border:1px solid #fff">Close</button>
            </header>
            <div style="display:flex;gap:8px;padding:12px 16px 0;background:#F7F3FB;border-bottom:1px solid #E7DEF0">
              <button id="nwGovernanceRegisterTab" type="button" role="tab" aria-selected="true" style="${PRIMARY_BUTTON}border-radius:8px 8px 0 0">Governance Register</button>
              <button id="nwGovernanceActionsTab" type="button" role="tab" aria-selected="false" style="${SECONDARY_BUTTON}border-radius:8px 8px 0 0">Action Tracker</button>
            </div>
            <div style="padding:12px 16px 8px">
              <form id="nwGovernanceSearchForm" style="display:flex;align-items:end;gap:8px;flex-wrap:wrap">
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Search Agent ID or owner UPN
                  <input id="nwGovernanceAgentSearch" type="search" maxlength="255" autocomplete="off" placeholder="Type 2+ characters…" style="min-width:250px;max-width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053">
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Agent name
                  <input id="nwGovernanceAgentName" type="search" list="nwGovernanceAgentNameOptions" autocomplete="off" placeholder="Choose or type an agent name" style="width:230px;max-width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053">
                  <datalist id="nwGovernanceAgentNameOptions"></datalist>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Franchise
                  <select id="nwGovernanceFranchise" style="min-width:190px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">All franchises</option></select>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Publisher type <span title="LOB (Line of Business) means published by the organisation." aria-label="LOB (Line of Business) means published by the organisation." style="display:inline-flex;align-items:center;justify-content:center;width:15px;height:15px;border:1px solid #7B6688;border-radius:50%;font-size:10px;color:#5A287D;cursor:help">i</span>
                  <select id="nwGovernancePublisherType" style="min-width:190px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">All publisher types</option></select>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Agent status
                  <select id="nwGovernanceAgentStatus" style="min-width:190px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">All statuses</option></select>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Date type
                  <select id="nwGovernanceDateField" aria-label="Choose a date column to filter" style="box-sizing:border-box;width:190px;min-width:190px;min-height:38px;padding:8px 30px 8px 10px;border:1px solid #B9A8C6;border-radius:6px;background:#fff;color:#3C1053;font:14px 'Segoe UI',Arial,sans-serif;white-space:nowrap;appearance:auto;-webkit-appearance:menulist"></select>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">From
                  <input id="nwGovernanceDateFrom" type="date" style="padding:7px 8px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053">
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">To
                  <input id="nwGovernanceDateTo" type="date" style="padding:7px 8px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053">
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Governance decision
                  <select id="nwGovernanceDecision" style="padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053">
                    <option value="">All decisions</option><option>Not reviewed</option><option>Keep</option><option>Improve</option><option>Retire</option><option>Retired</option>
                  </select>
                </label>
                <label data-governance-filter="issues" style="display:flex;flex-direction:column;gap:4px;font-weight:600">Issues
                  <select id="nwGovernanceIssuesFilter" style="padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">All issues</option><option value="positive">Has issues</option><option value="zero">No issues</option></select>
                </label>
                <label data-governance-filter="checks" style="display:none;flex-direction:column;gap:4px;font-weight:600">Checks
                  <select id="nwGovernanceChecksFilter" style="padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053">
                    <option value="">All checks</option><option value="dormant">Dormant</option><option value="neverused">Never used</option><option value="generic">Generic name</option><option value="duplicate">Duplicate name</option><option value="missingowner">Missing owner</option><option value="noknowledge">No knowledge source</option>
                  </select>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Needs action
                  <select id="nwGovernanceNeedsAction" style="padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">All</option><option value="true">Yes</option><option value="false">No</option></select>
                </label>
                <label style="display:flex;flex-direction:column;gap:4px;font-weight:600">Highest priority
                  <select id="nwGovernanceHighestPriority" style="padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">All priorities</option><option>High</option><option>Medium</option><option>Low</option><option>None</option></select>
                </label>
                <button id="nwGovernanceClearSearch" type="button" style="${SECONDARY_BUTTON}">Clear filters</button>
              </form>
            </div>
            <div id="nwGovernanceStatus" role="status" aria-live="polite" style="padding:4px 16px 10px;color:#6B5C78;min-height:28px"></div>
            <div id="nwGovernanceTableWrap" style="flex:1 1 auto;min-height:130px;overflow:auto;margin:0 16px;border:1px solid #E7DEF0;border-radius:6px"></div>
            <div style="display:flex;align-items:center;gap:8px;padding:10px 16px">
              <button id="nwGovernancePrevious" type="button" style="${SECONDARY_BUTTON}">Previous</button>
              <button id="nwGovernanceNext" type="button" style="${SECONDARY_BUTTON}">Next</button>
              <span id="nwGovernancePage" style="color:#6B5C78"></span>
            </div>
          </section>
        </div>
        <div id="nwGovernanceEditorModal" style="display:none;position:fixed;inset:0;z-index:100001;background:rgba(35,18,44,.72);align-items:center;justify-content:center;padding:16px">
          <section role="dialog" aria-modal="true" aria-labelledby="nwGovernanceEditorTitle" style="display:flex;flex-direction:column;width:min(1280px,100%);height:min(900px,94vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.4);overflow:hidden;color:#3C1053">
            <header style="display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff">
              <h2 id="nwGovernanceEditorTitle" style="font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0">Edit record</h2>
              <span style="flex:1"></span>
              <button id="nwGovernanceEditorClose" type="button" style="${BUTTON}background:#fff;color:#5A287D;border:1px solid #fff">Back to list</button>
            </header>
            <div id="nwGovernanceEditor" aria-label="Selected record details and editing" style="flex:1;overflow:auto;padding:20px 24px;background:#FBF9FC"></div>
          </section>
        </div>
        <div id="nwReadinessModal" style="display:none;position:fixed;inset:0;z-index:100002;background:rgba(35,18,44,.66);align-items:center;justify-content:center;padding:16px">
          <section role="dialog" aria-modal="true" aria-labelledby="nwReadinessTitle" style="display:flex;flex-direction:column;width:min(1180px,100%);height:min(820px,92vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.35);overflow:hidden;color:#3C1053">
            <header style="display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff">
              <h2 id="nwReadinessTitle" style="font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0">Agent Release Readiness Check</h2>
              <span style="flex:1"></span>
              <button id="nwReadinessClose" type="button" aria-label="Close Agent Release Readiness Check" style="${BUTTON}background:#fff;color:#5A287D;border:1px solid #fff">Close</button>
            </header>
            <p style="margin:0;padding:14px 18px;background:#FFF8E1;border-bottom:1px solid #E7DEF0;color:#69520B;line-height:1.5">Automated metadata, ownership, lifecycle and estate-hygiene checks with prioritized next steps. These results are a screening aid and require human review; they are not an audit or readiness certification.</p>
            <div id="nwReadinessStatus" role="status" aria-live="polite" style="padding:10px 18px;color:#6B5C78"></div>
            <div id="nwReadinessContent" style="flex:1;overflow:auto;padding:0 18px 18px"></div>
          </section>
        </div>
        <div id="nwAiActModal" style="display:none;position:fixed;inset:0;z-index:100003;background:rgba(35,18,44,.72);align-items:center;justify-content:center;padding:16px">
          <section role="dialog" aria-modal="true" aria-labelledby="nwAiActTitle" style="display:flex;flex-direction:column;width:min(980px,100%);height:min(900px,94vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.4);overflow:hidden;color:#3C1053">
            <header style="display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff">
              <div><h2 id="nwAiActTitle" style="font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0">EU AI Act Suggestions</h2><p style="margin:4px 0 0;color:#F4ECF8;font-size:12px">Rules-based prompts, separate human assessment</p></div>
              <span style="flex:1"></span>
              <button id="nwAiActClose" type="button" aria-label="Close EU AI Act screen" style="${BUTTON}background:#fff;color:#5A287D;border:1px solid #fff">Close</button>
            </header>
            <div id="nwAiActStatus" role="status" aria-live="polite" style="padding:10px 20px;color:#6B5C78"></div>
            <div style="flex:1;overflow:auto;padding:0 20px 20px">
              <p style="margin:4px 0 14px;padding:12px 14px;border:1px solid #EAD89B;border-radius:7px;background:#FFF8E1;color:#69520B;line-height:1.5">Rules v2 uses only available metadata and static policy guidance; no AI service is configured, and no owner email is sent to an AI service. Suggestions are prompts for qualified human review, not a legal determination or an EU AI Act classification. Assess intended use and evidence, not the agent name alone.</p>
              <section aria-label="Official policy sources" style="padding:12px 14px;border:1px solid #E7DEF0;border-radius:7px;background:#FBF9FC;line-height:1.5">
                <h3 style="margin:0 0 6px;color:#3C1053;font-size:15px">Official policy sources for human review</h3>
                <ul style="margin:0;padding-left:22px">
                  <li><a href="https://eur-lex.europa.eu/eli/reg/2024/1689/oj/eng" target="_blank" rel="noopener noreferrer">EU Artificial Intelligence Act — Regulation (EU) 2024/1689</a>: the official EU regulation text, including risk categories, prohibited practices, and transparency obligations.</li>
                  <li><a href="https://www.gov.uk/government/publications/ai-regulation-a-pro-innovation-approach" target="_blank" rel="noopener noreferrer">UK AI regulation: a pro-innovation approach</a>: UK government policy paper describing the UK’s principles-led regulatory approach; it is not a standalone UK AI Act.</li>
                </ul>
                <p style="margin:8px 0 0;color:#6B5C78">Rules v2 is a keyword-based prompt with policy category explanations, not live policy retrieval. Verify current law and applicability with a qualified reviewer; these sources do not constitute legal advice.</p>
              </section>
              <section aria-label="Suggestion queue" style="padding:12px;border:1px solid #E7DEF0;border-radius:8px;margin:12px 0;background:#FBF9FC">
                <h3 style="margin:0 0 8px;color:#3C1053">Organisation-built agent suggestion queue</h3>
                <div id="nwAiActQueueCounts" style="display:flex;flex-wrap:wrap;gap:8px;margin:8px 0;color:#3C1053"></div>
                <div style="display:flex;align-items:end;gap:8px;flex-wrap:wrap">
                  <label style="display:flex;flex-direction:column;gap:5px;font-weight:600">Filter queue
                    <select id="nwAiActQueueFilter" style="min-height:38px;padding:8px;border:1px solid #C9BBD4;border-radius:6px"><option>All</option><option>No suggestion</option><option>Suggested – awaiting review</option><option>Confirmed by a person</option><option>Rejected</option><option>Not enough information</option><option>Re-suggest needed</option></select>
                  </label>
                  <button id="nwAiActGenerateBatch" type="button" style="${PRIMARY_BUTTON}">Generate next 100 suggestions</button>
                </div>
                <div id="nwAiActQueue" style="overflow:auto;margin-top:10px"></div>
              </section>
              <div id="nwAiActForm" hidden>
                <h3 id="nwAiActAgentName" style="margin:16px 0 8px;color:#3C1053"></h3>
                <div id="nwAiActSuggestions" style="padding:12px 14px;border:1px solid #E7DEF0;border-radius:7px;background:#F7F3FB;line-height:1.5"></div>
                <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:10px 14px;margin-top:14px">
                  <label style="display:flex;flex-direction:column;gap:5px;font-weight:600">Suggested category
                    <select id="nwAiActSuggestedCategory" disabled style="box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053"><option>Prohibited (unacceptable risk)</option><option>High-risk</option><option>Limited risk (transparency)</option><option>Minimal or no risk</option><option>Not enough information</option></select>
                  </label>
                  <label style="display:flex;flex-direction:column;gap:5px;font-weight:600">Suggestion confidence
                    <select id="nwAiActSuggestionConfidence" disabled style="box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053"><option>Low</option><option>Medium</option><option>High</option></select>
                  </label>
                  <label style="grid-column:1/-1;display:flex;flex-direction:column;gap:5px;font-weight:600">Suggestion rationale (separate from official assessment)
                    <textarea id="nwAiActSuggestionRationale" rows="15" readonly style="box-sizing:border-box;width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053;background:#F7F3FB"></textarea>
                  </label>
                  <label style="display:flex;flex-direction:column;gap:5px;font-weight:600">Official EU AI Act category (human-reviewed)
                    <select id="nwAiActOfficialCategory" style="box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053"><option>Not assessed</option><option>Not classified</option><option>Prohibited (unacceptable risk)</option><option>High-risk</option><option>Transparency obligations</option><option>Minimal or no risk</option><option>Other / needs review</option><option>Not in scope</option></select>
                  </label>
                </div>
                <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:10px 14px;margin-top:14px">
                  <label style="display:flex;flex-direction:column;gap:5px;font-weight:600">Deployment jurisdictions
                    <select id="nwAiActJurisdictions" style="box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053"><option value="">Choose jurisdiction</option><option>UK</option><option>EU/EEA</option><option>Other</option></select>
                  </label>
                </div>
                <p id="nwAiActLastReview"></p>
                <label style="display:block;margin:14px 0;padding:12px;background:#F7F3FB"><input id="nwAiActReviewerAttestation" type="checkbox"> I confirm I have reviewed the available agent information and policy guidance, and take responsibility for this review decision. This is not a certification of legal compliance.</label>
              </div>
            </div>
            <div style="display:flex;justify-content:flex-end;gap:8px;padding:12px 20px;border-top:1px solid #E7DEF0">
              <button id="nwAiActCancel" type="button" style="${SECONDARY_BUTTON}">Cancel</button>
              <button id="nwAiActSave" type="button" style="${PRIMARY_BUTTON}" disabled>Save jurisdiction</button>
              <button id="nwAiActReject" type="button" style="${SECONDARY_BUTTON}" disabled>Reject suggestion</button>
              <button id="nwAiActConfirm" type="button" style="${PRIMARY_BUTTON}" disabled>Accept reviewed category</button>
            </div>
          </section>
        </div>
        <iframe
          title="NatWest Agent Builder Dashboard"
          style="display:block;width:100%;height:${frameHeight};min-height:720px;border:1px solid #E7DEF0;border-top:0;border-radius:0 0 10px 10px;background:#FBF9FC"
          sandbox="allow-scripts allow-forms allow-modals allow-downloads"
          referrerpolicy="no-referrer"></iframe>
      </div>`;

    const frame = this.domElement.querySelector<HTMLIFrameElement>('iframe');
    const status = this.domElement.querySelector<HTMLElement>('#nwStatus');
    if (!frame || !status) {
      throw new Error('The dashboard frame could not be created.');
    }
    this.frame = frame;
    this.statusElement = status;
    this.installTopToolbarStyles();
    this.domElement.querySelectorAll<HTMLButtonElement>(
      '#nwTopToolbar .nwTopPurpleButton'
    ).forEach(button => {
      button.style.setProperty('background', '#5A287D', 'important');
      button.style.setProperty('background-color', '#5A287D', 'important');
      button.style.setProperty('background-image', 'none', 'important');
      button.style.setProperty('border-color', '#5A287D', 'important');
      button.style.setProperty('color', '#FFFFFF', 'important');
      button.style.setProperty('font-weight', '700', 'important');
      button.style.setProperty('border-radius', '20px', 'important');
      button.style.setProperty('padding', '9px 16px', 'important');
      button.style.setProperty('font-size', '13px', 'important');
      button.style.setProperty('font-family', '"Segoe UI",Segoe,Arial,sans-serif', 'important');
      button.style.setProperty('-webkit-appearance', 'none', 'important');
      button.style.setProperty('appearance', 'none', 'important');
    });

    this.wireButton('#nwRefresh', () => this.refreshData());
    this.wireButton('#nwSaveReport', async () => {
      if (this.busy) { return; }
      this.busy = true;
      this.setButtonsDisabled(true);
      try {
        await this.saveDashboardSnapshot();
        this.setStatus('Shared report saved in SharePoint. Viewers will see this report on their next visit. List sync has not been run.');
      } finally {
        this.busy = false;
        this.setButtonsDisabled(false);
      }
    });
    this.wireButton('#nwSync', () => this.syncToLists(false));
    this.domElement.querySelector<HTMLButtonElement>('#nwViewEditGovernance')?.addEventListener('click', () => {
      this.openGovernanceModal().catch(error => this.showGovernanceError(error));
    });
    this.wireButton('#nwOpenRegister', () => this.openList(this.listTitle('register')));
    this.wireButton('#nwOpenActions', () => this.openList(this.listTitle('actions')));
    this.wireButton('#nwOpenReadiness', () => this.openList(this.listTitle('readiness')));
    this.wireButton('#nwOpenHistory', () => this.openList(this.listTitle('history')));
    this.wireButton('#nwSetup', () => this.setUpLists());
    this.wireButton('#nwReadinessChecks', () => this.openAgentReadinessChecks());
    this.wireButton('#nwAiSuggestions', () => this.openAiActSuggestions());
    this.domElement.querySelector<HTMLButtonElement>('#nwReadinessClose')?.addEventListener('click', () => {
      this.closeFeatureModal('#nwReadinessModal');
    });
    const readinessContent = this.domElement.querySelector<HTMLElement>('#nwReadinessContent');
    readinessContent?.addEventListener('click', event => {
      const target = event.target as HTMLElement;
      const openButton = target.closest<HTMLButtonElement>('[data-readiness-open]');
      if (openButton) {
        const agentId = openButton.dataset.readinessOpen;
        if (agentId) {
          this.renderReadinessDetail(agentId).catch(error =>
            this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error), true));
        }
        return;
      }
      if (target.closest('[data-readiness-open-selected]')) {
        const select = readinessContent.querySelector<HTMLSelectElement>('#nwReadinessAgentSelect');
        if (select?.value) {
          this.renderReadinessDetail(select.value).catch(error =>
            this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error), true));
        }
        return;
      }
      if (target.closest('[data-readiness-back]')) {
        if (this.readinessPayload) {
          this.renderReadinessChecks(this.readinessPayload);
        }
        return;
      }
      const pageButton = target.closest<HTMLButtonElement>('[data-readiness-page]');
      if (pageButton && this.readinessPayload) {
        this.readinessPageNumber = Math.max(0, this.readinessPageNumber + Number(pageButton.dataset.readinessPage));
        this.renderReadinessChecks(this.readinessPayload);
      }
      const readinessSave = target.closest<HTMLButtonElement>('[data-readiness-save]');
      if (readinessSave) {
        this.saveReadinessAssessment(readinessSave.dataset.readinessSave === 'submit').catch(error =>
          this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error), true));
      }
    });
    readinessContent?.addEventListener('input', () => this.updateReadinessGate());
    readinessContent?.addEventListener('change', event => {
      if ((event.target as HTMLElement).id === 'nwReadinessPublisherType' && this.readinessPayload) {
        this.readinessPublisherType = (event.target as HTMLSelectElement).value;
        this.readinessPageNumber = 0;
        this.renderReadinessChecks(this.readinessPayload);
      }
      this.updateReadinessGate();
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActClose')?.addEventListener('click', () => this.closeAiActModal());
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActCancel')?.addEventListener('click', () => {
      if (this.aiActReviewWindow) { this.closeAiActReviewWindow(); } else { this.closeAiActModal(); }
    });
    this.domElement.querySelector<HTMLSelectElement>('#nwAiActQueueFilter')?.addEventListener('change', () => {
      this.aiActQueuePageNumber = 0;
      this.renderAiActQueue();
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActGenerateBatch')?.addEventListener('click', () => {
      this.generateAiActSuggestionBatch().catch(error =>
        this.setFeatureModalStatus('#nwAiActStatus', this.errorMessage(error), true));
    });
    this.domElement.querySelector<HTMLElement>('#nwAiActQueue')?.addEventListener('click', event => {
      const target = event.target as HTMLElement;
      const open = target.closest<HTMLButtonElement>('[data-ai-act-open]');
      if (open) {
        if (this.aiActSaving) {
          this.setFeatureModalStatus('#nwAiActStatus', 'Wait for the current review to finish saving.', true);
          return;
        }
        try {
          this.openAiActReviewWindow();
        } catch (error) {
          this.setFeatureModalStatus('#nwAiActStatus', this.errorMessage(error), true);
          return;
        }
        this.loadAiActAgent(Number(open.dataset.aiActOpen)).catch(error =>
          this.setFeatureModalStatus('#nwAiActStatus', this.errorMessage(error), true));
        return;
      }
      const page = target.closest<HTMLButtonElement>('[data-ai-act-page]');
      if (page) {
        this.aiActQueuePageNumber = Math.max(0, this.aiActQueuePageNumber + Number(page.dataset.aiActPage));
        this.renderAiActQueue();
      }
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActSave')?.addEventListener('click', () => {
      this.saveAiActChecklist().catch(error => this.setFeatureModalStatus('#nwAiActStatus', this.errorMessage(error), true));
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActConfirm')?.addEventListener('click', () => {
      this.saveAiActReviewDecision(true).catch(error => this.setFeatureModalStatus('#nwAiActStatus', this.errorMessage(error), true));
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActReject')?.addEventListener('click', () => {
      this.saveAiActReviewDecision(false).catch(error => this.setFeatureModalStatus('#nwAiActStatus', this.errorMessage(error), true));
    });
    this.wireGovernanceModal();
    this.wireFileOverride('agents', '#nwChangeAgents', '#nwFileAgents');
    this.wireFileOverride('users', '#nwChangeUsers', '#nwFileUsers');
    this.wireFileOverride('franchise', '#nwChangeFranchise', '#nwFileFranchise');

    const onBridgeReady = (event: MessageEvent): void => {
      if (event.source === frame.contentWindow && event.data && event.data.channel === CHANNEL &&
          event.data.type === 'bridge-ready') {
        this.initializeDashboard().catch(error => {
          console.error('NW Agent Builder: dashboard startup or update check failed.', error);
          this.setStatus(`Could not complete the dashboard startup/update check: ${this.errorMessage(error)}. The last displayed report has been kept where available.`, true);
        });
      }
    };
    window.addEventListener('message', onBridgeReady);
    this.messageHandlers.push(onBridgeReady);

    frame.srcdoc = this.buildFrameDocument();
    this.checkListsReady().catch(error => {
      console.error('NW Agent Builder: unexpected error checking SharePoint lists.', error);
      this.setStatus(`Could not check the SharePoint lists: ${this.errorMessage(error)}`, true);
    });
  }

  /* ---------------- Dashboard document ---------------- */

  private buildFrameDocument(): string {
    const nonce = (document.querySelector('script[nonce]') as HTMLScriptElement | null)?.nonce || '';
    if (!nonce) {
      console.warn('NW Agent Builder: no page script nonce found; loading the dashboard without one.');
    }
    // Guard against a build that bundled the HTML as code instead of text.
    if (!/^\s*<(!doctype|html)/i.test(reportHtml) || !/^\s*<script/i.test(bridgeHtml)) {
      throw new Error('The dashboard HTML was not packaged as plain text. Rebuild with "npm run build", which embeds it first.');
    }
    const closingBody = reportHtml.lastIndexOf('</body>');
    if (closingBody < 0) {
      throw new Error('The dashboard HTML has no closing body tag.');
    }
    const withBridge = reportHtml.slice(0, closingBody) + bridgeHtml + reportHtml.slice(closingBody);
    return withBridge
      // Inline handlers are blocked by a nonce-based Content Security Policy;
      // the bridge runs them through delegated listeners instead.
      .replace(/\son(click|change)="/g, ' data-nw-on$1="')
      .replace(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi, (_match: string, attributes: string, contents: string) => {
        const nonceAttribute = nonce && !/\bnonce\s*=/i.test(attributes) ? ` nonce="${nonce}"` : '';
        return `<script${attributes}${nonceAttribute}>${contents}</script>`;
      });
  }

  private postToFrame<T>(message: Record<string, unknown>, replyTypes: string[], timeoutMs: number): Promise<T> {
    const frame = this.frame;
    if (!frame || !frame.contentWindow) {
      return Promise.reject(new Error('The dashboard is not ready yet.'));
    }
    const contentWindow = frame.contentWindow;
    const requestId = `${Date.now()}-${Math.random().toString(36).slice(2)}`;
    return new Promise<T>((resolve, reject) => {
      const timer = window.setTimeout(() => {
        window.removeEventListener('message', onMessage);
        reject(new Error('The dashboard did not respond. Refresh the data and try again.'));
      }, timeoutMs);
      function onMessage(event: MessageEvent): void {
        const data = event.data || {};
        if (event.source !== contentWindow || data.channel !== CHANNEL || data.requestId !== requestId ||
            replyTypes.indexOf(data.type) < 0) {
          return;
        }
        window.clearTimeout(timer);
        window.removeEventListener('message', onMessage);
        if (/error$/.test(data.type)) {
          reject(new Error(String(data.message || 'The dashboard reported an error.')));
        } else {
          resolve(data as T);
        }
      }
      window.addEventListener('message', onMessage);
      contentWindow.postMessage({ ...message, channel: CHANNEL, requestId }, '*');
    });
  }

  /* ---------------- Loading data ---------------- */

  private async refreshData(): Promise<void> {
    if (this.busy) {
      return;
    }
    this.busy = true;
    this.setButtonsDisabled(true);
    this.setStatus('Refreshing dashboard data from SharePoint…');
    try {
      const kinds: SourceKind[] = ['agents', 'users', 'franchise'];
      const results = await Promise.all(kinds.map(kind => this.getLatestCsv(kind, kind !== 'agents')));
      this.sources = {};
      results.forEach(source => {
        if (source) {
          this.sources[source.kind] = source;
        }
      });
      this.agentSourceOverridden = false;
      this.reportFilterOverride = undefined;
      this.reportGeneratedAt = new Date().toISOString();
      this.setStatus('Exports downloaded. Recalculating the dashboard report; the current report remains visible…');
      const reply = await this.sendSourcesToFrame();
      this.reportGeneratedAt = new Date().toISOString();
      await this.postToFrame(
        { type: 'report-timestamp', generatedAt: this.reportGeneratedAt },
        ['timestamp-updated'],
        10000
      );
      let snapshotMessage = '';
      try {
        await this.saveDashboardSnapshot();
      } catch (error) {
        snapshotMessage = ` The report is updated here, but the shared snapshot could not be saved: ${this.errorMessage(error)}`;
      }
      const used = kinds.filter(kind => this.sources[kind])
        .map(kind => `${SOURCE_LABELS[kind]}: ${this.sources[kind]!.name}`);
      const sourceDates = kinds.filter(kind => this.sources[kind])
        .map(kind => `${SOURCE_LABELS[kind]} updated ${new Date(this.sources[kind]!.modifiedAt).toLocaleString('en-GB')}`);
      this.setStatus(`Report generated ${new Date(this.reportGeneratedAt).toLocaleString('en-GB')} · ` +
        `${reply.agents.toLocaleString('en-GB')} Agent Builder agents · ` +
        (reply.note ? `${reply.note} · ` : '') + `Sources: ${used.join(' · ')}. ` + sourceDates.join(' · ') +
        (snapshotMessage ? ` ·${snapshotMessage}` : ' · Shared report snapshot saved.'));
      await this.maybeAutoSync();
    } catch (error) {
      console.error('NW Agent Builder: could not load SharePoint data.', error);
      this.setStatus(`Could not refresh the SharePoint exports: ${this.errorMessage(error)}. The previously displayed report remains available.`, true);
    } finally {
      this.busy = false;
      this.setButtonsDisabled(false);
    }
  }

  private sendSourcesToFrame(): Promise<{ agents: number; note: string }> {
    const sources = (['agents', 'users', 'franchise'] as SourceKind[])
      .filter(kind => this.sources[kind])
      .map(kind => ({
        kind,
        name: this.sources[kind]!.name,
        modifiedAt: this.sources[kind]!.modifiedAt,
        text: this.sources[kind]!.text
      }));
    return this.postToFrame<{ agents: number; note: string }>(
      {
        type: 'load-sharepoint',
        sources,
        agentBuilderOnly: this.reportFilterOverride ?? this.properties.agentBuilderOnly !== false,
        generatedAt: this.reportGeneratedAt || new Date().toISOString()
      },
      ['load-complete', 'load-error'],
      600000
    );
  }

  private async initializeDashboard(): Promise<void> {
    await this.loadLastSuccessfulSync();
    const snapshotLoaded = await this.loadDashboardSnapshot();
    if (!snapshotLoaded) {
      if (this.properties.folderLoading) {
        await this.refreshData();
      } else {
        await this.postToFrame({ type: 'show-loading', message: 'No shared report yet. Choose an Agent export using the toolbar, optionally add Active users and Franchise data, then Save shared report.' }, ['status-shown'], 10000);
        this.setStatus('No saved report yet. Upload the datasets, then select Save shared report. A site owner can run Set up lists & folders first.');
      }
      return;
    }
    if (this.properties.folderLoading) {
      await this.refreshIfExportsChanged();
    }
  }

  private async loadDashboardSnapshot(): Promise<boolean> {
    if (this.busy) {
      return false;
    }
    this.busy = true;
    this.setButtonsDisabled(true);
    this.setStatus('Checking for the latest saved report…');
    try {
      const snapshotPath = this.dashboardSnapshotPath();
      const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/GetFileByServerRelativePath(decodedUrl=@f)/$value` +
        `?@f='${encodeURIComponent(snapshotPath.replace(/'/g, '\'\''))}'&snapshot=${Date.now()}`;
      const response = await this.spGet(url, 'application/json,*/*');
      if (response.status === 404) {
        return false;
      }
      if (!response.ok) {
        throw new Error(`SharePoint returned ${response.status} while reading "${DASHBOARD_SNAPSHOT_FILE}".`);
      }
      let snapshot: DashboardSnapshot;
      try {
        snapshot = JSON.parse(decodeCsv(await response.arrayBuffer())) as DashboardSnapshot;
      } catch (error) {
        throw new Error(`The saved report snapshot is invalid JSON: ${this.errorMessage(error)}.`);
      }
      if (snapshot.schemaVersion !== 1 || !Array.isArray(snapshot.sources) ||
          !snapshot.sources.some(source => source && source.kind === 'agents' && typeof source.text === 'string')) {
        throw new Error('The saved report snapshot has an unsupported format or no agent export. Click Refresh data to replace it.');
      }
      this.sources = {};
      snapshot.sources.forEach(source => {
        if (source && ['agents', 'users', 'franchise'].indexOf(source.kind) >= 0 &&
            typeof source.text === 'string' && typeof source.name === 'string') {
          this.sources[source.kind] = {
            ...source,
            modifiedAt: typeof source.modifiedAt === 'string' ? source.modifiedAt : '',
            version: typeof source.version === 'string' ? source.version : 'snapshot'
          };
        }
      });
      if (!this.sources.agents) {
        throw new Error('The saved report snapshot contains no agent export. Click Refresh data to replace it.');
      }
      this.reportGeneratedAt = snapshot.generatedAt;
      this.agentSourceOverridden = snapshot.agentSourceOverridden === true ||
        String(this.sources.agents.version).indexOf('local|') === 0;
      this.reportFilterOverride = snapshot.agentBuilderOnly;
      const reply = await this.sendSourcesToFrame();
      const generated = snapshot.generatedAt && !isNaN(Date.parse(snapshot.generatedAt))
        ? new Date(snapshot.generatedAt).toLocaleString('en-GB')
        : 'an unknown time';
      const files = (['agents', 'users', 'franchise'] as SourceKind[])
        .filter(kind => this.sources[kind] !== undefined)
        .map(kind => this.sources[kind]!)
        .map(source =>
        `${source.name} (source updated ${source.modifiedAt && !isNaN(Date.parse(source.modifiedAt))
          ? new Date(source.modifiedAt).toLocaleString('en-GB') : 'unknown'})`);
      this.setStatus(`Showing saved report generated ${generated} · ${reply.agents.toLocaleString('en-GB')} Agent Builder agents · ` +
        `${files.join(' · ')}. Upload new datasets to change this report.`);
      this.reportSavedAt = snapshot.savedAt || snapshot.generatedAt;
      this.savedReportGeneratedAt = snapshot.generatedAt;
      this.updateReportSavedState();
      return true;
    } finally {
      this.busy = false;
      this.setButtonsDisabled(false);
    }
  }

  private async refreshIfExportsChanged(): Promise<void> {
    this.setStatus('Showing the last report. Checking SharePoint export timestamps…');
    const kinds: SourceKind[] = ['agents', 'users', 'franchise'];
    const versions = await Promise.all(kinds.map(kind => this.getLatestCsvVersion(kind, kind !== 'agents')));
    const changed = kinds.some((kind, index) => {
      const latestVersion = versions[index];
      return !!latestVersion && latestVersion !== this.sources[kind]?.version;
    });
    if (!changed) {
      this.setStatus('Showing the latest saved report. No newer export files were found.');
      return;
    }
    this.setStatus('A newer export was detected. Updating the report in the background; the previous report remains visible…');
    await this.refreshData();
  }

  private async saveDashboardSnapshot(): Promise<void> {
    if (!this.sources.agents || !this.reportGeneratedAt) {
      throw new Error('There is no completed report to save.');
    }
    const snapshot: DashboardSnapshot = {
      schemaVersion: 1,
      generatedAt: this.reportGeneratedAt,
      savedAt: new Date().toISOString(),
      agentBuilderOnly: this.reportFilterOverride ?? this.properties.agentBuilderOnly !== false,
      agentSourceOverridden: this.agentSourceOverridden,
      sources: (['agents', 'users', 'franchise'] as SourceKind[])
        .filter(kind => this.sources[kind] !== undefined)
        .map(kind => this.sources[kind]!)
    };
    const folderPath = this.dashboardSnapshotFolderPath();
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/GetFolderByServerRelativePath(decodedUrl=@p)` +
      `/Files/AddUsingPath(DecodedUrl=@f,overwrite=true)?@p='${encodeURIComponent(folderPath.replace(/'/g, '\'\''))}'` +
      `&@f='${encodeURIComponent(DASHBOARD_SNAPSHOT_FILE)}'`;
    const response = await this.spPost(url, {
      headers: {
        Accept: 'application/json;odata=nometadata',
        'Content-Type': 'application/octet-stream'
      },
      body: new Blob([JSON.stringify(snapshot)], { type: 'application/json' })
    });
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(`SharePoint returned ${response.status} while saving "${DASHBOARD_SNAPSHOT_FILE}". ` +
        `Users who refresh need permission to add or replace files in "${folderPath}". ${detail.slice(0, 250)}`);
    }
    this.reportSavedAt = snapshot.savedAt;
    this.savedReportGeneratedAt = this.reportGeneratedAt;
    this.updateReportSavedState();
  }

  private updateReportSavedState(): void {
    const element = this.domElement.querySelector<HTMLElement>('#nwReportSavedState');
    if (element) {
      element.textContent = this.reportSavedAt
        ? `Shared report saved: ${new Date(this.reportSavedAt).toLocaleString('en-GB')}` +
          (this.savedReportGeneratedAt !== this.reportGeneratedAt ? ' (current uploads not saved)' : '')
        : 'Shared report: not saved';
    }
  }

  private async loadLastSuccessfulSync(): Promise<void> {
    const element = this.domElement.querySelector<HTMLElement>('#nwLastSyncState');
    try {
      const history = await this.resolveList('history');
      if (!history.fields.SyncedOn) {
        if (element) { element.textContent = 'Last successful list sync: none (set up lists first)'; }
        return;
      }
      const field = history.fields.SyncedOn.entityName;
      const response = await this.spGet(`${this.listEndpoint(history.title)}/items?$select=${field}&$orderby=Id desc&$top=1`);
      if (!response.ok) { throw new Error(`SharePoint returned ${response.status}`); }
      const result = await response.json() as { value?: ListItem[] };
      const timestamp = String(result.value?.[0]?.[field] || '');
      if (element) {
        element.textContent = `Last successful list sync: ${timestamp ? new Date(timestamp).toLocaleString('en-GB') : 'never'}`;
      }
    } catch (error) {
      console.error('NW Agent Builder: could not read sync history.', error);
      if (element) { element.textContent = `Last successful list sync: unavailable (${this.errorMessage(error)})`; }
    }
  }

  private dashboardSnapshotPath(): string {
    return `${this.dashboardSnapshotFolderPath()}/${DASHBOARD_SNAPSHOT_FILE}`;
  }

  private dashboardSnapshotFolderPath(): string {
    const web = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
    const root = (this.properties.sourceFolder || 'Shared Documents/Agent Builder Dashboard')
      .replace(/^\/+|\/+$/g, '');
    return `${web}/${root}`;
  }

  private sourceFolderPath(kind: SourceKind): string {
    const web = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
    const root = (this.properties.sourceFolder || 'Shared Documents/Agent Builder Dashboard')
      .replace(/^\/+|\/+$/g, '');
    return `${web}/${root}/${SOURCE_SUBFOLDERS[kind]}`;
  }

  private async getLatestCsv(kind: SourceKind, optional: boolean): Promise<SourceContent | undefined> {
    const web = this.context.pageContext.web.absoluteUrl;
    const folderPath = this.sourceFolderPath(kind);
    const listUrl = `${web}/_api/web/GetFolderByServerRelativePath(decodedUrl=@f)/Files` +
      `?@f='${encodeURIComponent(folderPath.replace(/'/g, '\'\''))}'&$select=Name,TimeLastModified,ServerRelativeUrl`;
    const listing = await this.spGet(listUrl);
    if (!listing.ok) {
      if (optional && listing.status === 404) {
        return undefined;
      }
      throw new Error(`SharePoint returned ${listing.status} while listing "${folderPath}".` +
        (listing.status === 404 ? ' Create the folder or use "Set up lists & folders".' : ''));
    }
    const files = ((await listing.json()).value || []) as SharePointFile[];
    const latest = sortNewestFirst(files.filter(file => /\.csv$/i.test(file.Name)))[0];
    if (!latest) {
      if (optional) {
        return undefined;
      }
      throw new Error(`No CSV file was found in "${folderPath}". Save the Agent 365 export (filtered to Agent Builder) there.`);
    }
    const fileUrl = `${web}/_api/web/GetFileByServerRelativePath(decodedUrl=@f)/$value` +
      `?@f='${encodeURIComponent(latest.ServerRelativeUrl.replace(/'/g, '\'\''))}'`;
    const content = await this.spGet(fileUrl, 'text/csv,*/*');
    if (!content.ok) {
      throw new Error(`SharePoint returned ${content.status} while reading "${latest.Name}".`);
    }
    return {
      kind,
      name: latest.Name,
      modifiedAt: latest.TimeLastModified,
      text: decodeCsv(await content.arrayBuffer()),
      version: `${latest.ServerRelativeUrl}|${latest.TimeLastModified}`
    };
  }

  private async getLatestCsvVersion(kind: SourceKind, optional: boolean): Promise<string | undefined> {
    const web = this.context.pageContext.web.absoluteUrl;
    const folderPath = this.sourceFolderPath(kind);
    const listUrl = `${web}/_api/web/GetFolderByServerRelativePath(decodedUrl=@f)/Files` +
      `?@f='${encodeURIComponent(folderPath.replace(/'/g, '\'\''))}'&$select=Name,TimeLastModified,ServerRelativeUrl`;
    const listing = await this.spGet(listUrl);
    if (!listing.ok) {
      if (optional && listing.status === 404) {
        return undefined;
      }
      throw new Error(`SharePoint returned ${listing.status} while checking "${folderPath}".` +
        (listing.status === 404 ? ' Create the folder or use "Set up lists & folders".' : ''));
    }
    const files = ((await listing.json()).value || []) as SharePointFile[];
    const latest = sortNewestFirst(files.filter(file => /\.csv$/i.test(file.Name)))[0];
    if (!latest) {
      if (optional) {
        return undefined;
      }
      throw new Error(`No CSV file was found in "${folderPath}".`);
    }
    return `${latest.ServerRelativeUrl}|${latest.TimeLastModified}`;
  }

  private wireFileOverride(kind: SourceKind, buttonSelector: string, inputSelector: string): void {
    const button = this.domElement.querySelector<HTMLButtonElement>(buttonSelector);
    const input = this.domElement.querySelector<HTMLInputElement>(inputSelector);
    if (!button || !input) {
      return;
    }
    button.addEventListener('click', () => {
      input.value = '';
      input.click();
    });
    input.addEventListener('change', () => {
      const file = input.files && input.files[0];
      if (!file) {
        return;
      }
      (async () => {
        if (this.busy) { throw new Error('Wait for the current operation before choosing another file.'); }
        this.busy = true;
        this.setButtonsDisabled(true);
        const previousSources = { ...this.sources };
        const previousGeneratedAt = this.reportGeneratedAt;
        const previousOverride = this.agentSourceOverridden;
        const previousFilterOverride = this.reportFilterOverride;
        this.setStatus(`Reading ${file.name}…`);
        try {
          const text = decodeCsv(await file.arrayBuffer());
          this.sources[kind] = {
            kind,
            name: `${file.name} (local)`,
            modifiedAt: new Date(file.lastModified).toISOString(),
            text,
            version: `local|${file.name}|${file.lastModified}`
          };
          if (kind === 'agents') {
            this.agentSourceOverridden = true;
          }
          if (!this.sources.agents) {
            this.setStatus(`${file.name} selected. Upload an Agent export to generate the report, then Save shared report.`);
            return;
          }
          this.reportFilterOverride = undefined;
          this.reportGeneratedAt = new Date().toISOString();
          const reply = await this.sendSourcesToFrame();
          this.updateReportSavedState();
          this.setStatus(`Using ${file.name} for ${SOURCE_LABELS[kind].toLowerCase()} ` +
            `(${reply.agents.toLocaleString('en-GB')} agents). Select Save shared report to retain these datasets in SharePoint.` + (reply.note ? ` ${reply.note}` : ''));
        } catch (error) {
          this.sources = previousSources;
          this.reportGeneratedAt = previousGeneratedAt;
          this.agentSourceOverridden = previousOverride;
          this.reportFilterOverride = previousFilterOverride;
          this.setStatus(`Could not use ${file.name}: ${this.errorMessage(error)}`, true);
        } finally {
          this.busy = false;
          this.setButtonsDisabled(false);
        }
      })().catch(error => {
        console.error(`NW Agent Builder: unexpected error reading ${file.name}.`, error);
        this.setStatus(`Could not use ${file.name}: ${this.errorMessage(error)}`, true);
      });
    });
  }

  /* ---------------- Sync to SharePoint lists ---------------- */

  private async maybeAutoSync(): Promise<void> {
    if (!this.properties.autoSync || this.autoSyncChecked || this.agentSourceOverridden || !this.sources.agents) {
      return;
    }
    this.autoSyncChecked = true;
    try {
      if (!this.isSyncAllowedHere() || !(await this.canEditLists())) {
        return;
      }
      const history = await this.resolveList('history');
      if (history.missing.length) {
        return;
      }
      const field = history.fields.AgentExportVersion;
      const synced = history.fields.SyncedOn;
      const url = `${this.listEndpoint(history.title)}/items?$select=${field.internalName}` +
        `&$orderby=${synced.internalName} desc&$top=1`;
      const response = await this.spGet(url);
      const last = response.ok ? ((await response.json()).value || [])[0] : undefined;
      if (last && last[field.internalName] === this.sources.agents.version) {
        return;
      }
      await this.syncToLists(true);
    } catch (error) {
      console.warn('NW Agent Builder: automatic sync check failed.', error);
    }
  }

  private isSyncAllowedHere(): boolean {
    const allowed = (this.properties.allowedSiteUrl || '').trim().replace(/\/+$/, '').toLowerCase();
    const current = this.context.pageContext.web.absoluteUrl.replace(/\/+$/, '').toLowerCase();
    return !allowed || allowed === current;
  }

  private async canEditLists(): Promise<boolean> {
    const title = this.listTitle('register');
    const response = await this.spGet(`${this.listEndpoint(title)}?$select=EffectiveBasePermissions`);
    if (!response.ok) {
      return false;
    }
    const permissions = (await response.json()).EffectiveBasePermissions || {};
    const low = Number(permissions.Low || 0);
    // AddListItems (0x2) and EditListItems (0x4).
    return (low & 0x2) === 0x2 && (low & 0x4) === 0x4;
  }

  private async syncToLists(automatic: boolean): Promise<void> {
    if (!automatic && this.busy) {
      return;
    }
    if (!this.isSyncAllowedHere()) {
      this.setStatus(`Syncing is restricted to ${this.properties.allowedSiteUrl}.`, true);
      return;
    }
    this.busy = true;
    this.setButtonsDisabled(true);
    const started = new Date();
    const counters: SyncCounters = {
      agentsAdded: 0, agentsUpdated: 0, agentsUnchanged: 0, agentsAbsent: 0,
      actionsOpened: 0, actionsReopened: 0, actionsResolved: 0, actionsUpdated: 0
    };
    const notes: string[] = [];
    try {
      this.setStatus(`${automatic ? 'A newer agent export was found. ' : ''}Preparing the dashboard results…`);
      let reply: { payload: SyncPayload };
      try {
        reply = await this.postToFrame<{ payload: SyncPayload }>({ type: 'publish-request' },
          ['publish-data', 'publish-error'], 60000);
      } catch (error) {
        this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error), true);
        throw error;
      }
      const payload = reply.payload;
      if (!payload || !Array.isArray(payload.records) || !payload.records.length) {
        throw new Error('The dashboard returned no agents with an Agent ID (Title ID). Nothing was synced.');
      }
      if (payload.skippedNoId) {
        notes.push(`${payload.skippedNoId} agents without a Title ID were skipped`);
      }
      if (payload.duplicateIds) {
        notes.push(`${payload.duplicateIds} duplicate Title ID rows were merged (newest kept)`);
      }
      if (payload.platformNote) {
        notes.push(payload.platformNote.replace(/\.+$/, ''));
      }
      const completeExport = !this.agentSourceOverridden;
      if (!completeExport) {
        notes.push('a local agent file was used, so agents missing from it were not marked as removed and fixed actions were not resolved');
      }

      this.setStatus('Checking the SharePoint lists and columns…');
      const [register, actions, history] = await Promise.all([
        this.resolveList('register'), this.resolveList('actions'), this.resolveList('history')
      ]);
      const missing = [register, actions, history].filter(list => list.missing.length);
      if (missing.length) {
        this.showSetupButton(true);
        throw new Error(missing.map(list => `"${list.title}" is missing ${list.missing.join(', ')}`).join('; ') +
          '. Use "Set up lists & folders" (site owner) or run the provisioning script, then sync again.');
      }

      const now = started.toISOString();
      const sourceFile = this.sources.agents ? this.sources.agents.name : '';

      /* Register */
      this.setStatus('Reading the current register…');
      const registerColumns = ['AgentId', 'SyncHash', 'InLatestExport'];
      if (register.fields.GovernanceDecision) {
        registerColumns.push('GovernanceDecision');
      }
      const registerItems = await this.getAllItems(register, registerColumns);
      const registerById: Record<string, ListItem> = {};
      registerItems.forEach(item => {
        const key = String(item.AgentId || '').trim().toLowerCase();
        if (key && !registerById[key]) {
          registerById[key] = item;
        }
      });
      const syncColumns = REGISTER_LIST_SPEC.columns.filter(column => column.owner === 'sync' &&
        ['SyncHash', 'InLatestExport', 'LastUpdatedBySync', 'SourceFile'].indexOf(column.name) < 0);
      const seen: Record<string, boolean> = {};
      await this.runPool(payload.records, async record => {
        const key = record.AgentId.trim().toLowerCase();
        seen[key] = true;
        const values: Record<string, FieldValue> = { Title: record.Agent };
        syncColumns.forEach(column => {
          values[column.name] = record[column.name] === undefined ? null : record[column.name];
        });
        const hash = hashText(JSON.stringify(values));
        const existing = registerById[key];
        if (existing && existing.SyncHash === hash && existing.InLatestExport === true) {
          counters.agentsUnchanged++;
          return;
        }
        values.SyncHash = hash;
        values.InLatestExport = true;
        values.LastUpdatedBySync = now;
        values.SourceFile = sourceFile;
        if (existing) {
          await this.saveItem(register, values, existing.Id);
          counters.agentsUpdated++;
        } else {
          values.FirstSeenOn = now;
          await this.saveItem(register, values);
          counters.agentsAdded++;
        }
      }, done => this.setStatus(`Syncing the register… ${done} of ${payload.records.length} agents`));

      if (completeExport) {
        const absent = registerItems.filter(item => item.InLatestExport === true &&
          !seen[String(item.AgentId || '').trim().toLowerCase()]);
        await this.runPool(absent, async item => {
          await this.saveItem(register, { InLatestExport: false, LastUpdatedBySync: now }, item.Id);
          counters.agentsAbsent++;
        }, done => this.setStatus(`Marking agents no longer in the export… ${done} of ${absent.length}`));
      }

      /* Actions */
      this.setStatus('Reading the current actions…');
      const actionItems = await this.getAllItems(actions, ['ActionKey', 'ActionStatus', 'SyncHash']);
      const actionsByKey: Record<string, ListItem> = {};
      actionItems.forEach(item => {
        const key = String(item.ActionKey || '').trim().toLowerCase();
        if (key && !actionsByKey[key]) {
          actionsByKey[key] = item;
        }
      });
      const actionColumns = ACTIONS_LIST_SPEC.columns.filter(column => column.owner === 'sync' &&
        ['SyncHash', 'ActionStatus', 'ResolvedDetectedOn', 'ReopenedOn'].indexOf(column.name) < 0);
      const openKeys: Record<string, boolean> = {};
      await this.runPool(payload.actions, async action => {
        const key = action.ActionKey.trim().toLowerCase();
        openKeys[key] = true;
        const values: Record<string, FieldValue> = { Title: `${action.AgentName} – ${action.Finding}` };
        actionColumns.forEach(column => {
          values[column.name] = action[column.name] === undefined ? null : action[column.name];
        });
        const linkedRegisterItem = registerById[action.AgentId.trim().toLowerCase()];
        values.GovernanceDecision = String(linkedRegisterItem?.GovernanceDecision || 'Not reviewed');
        const hash = hashText(JSON.stringify(values));
        const existing = actionsByKey[key];
        if (!existing) {
          values.SyncHash = hash;
          values.ActionStatus = STATUS_OPEN;
          values.Priority = action.Priority;
          values.FirstDetected = now;
          await this.saveItem(actions, values);
          counters.actionsOpened++;
          return;
        }
        const status = String(existing.ActionStatus || '');
        const reopen = status === STATUS_RESOLVED || status === STATUS_CLOSED;
        if (existing.SyncHash === hash && !reopen) {
          return;
        }
        values.SyncHash = hash;
        if (reopen) {
          values.ActionStatus = STATUS_OPEN;
          values.ReopenedOn = now;
          counters.actionsReopened++;
        } else {
          counters.actionsUpdated++;
        }
        await this.saveItem(actions, values, existing.Id);
      }, done => this.setStatus(`Syncing the action tracker… ${done} of ${payload.actions.length} findings`));

      if (completeExport) {
        const fixed = actionItems.filter(item => {
          const status = String(item.ActionStatus || '');
          return (status === STATUS_OPEN || status === STATUS_IN_PROGRESS) &&
            !openKeys[String(item.ActionKey || '').trim().toLowerCase()];
        });
        await this.runPool(fixed, async item => {
          await this.saveItem(actions, { ActionStatus: STATUS_RESOLVED, ResolvedDetectedOn: now }, item.Id);
          counters.actionsResolved++;
        }, done => this.setStatus(`Marking fixed findings… ${done} of ${fixed.length}`));
      }

      /* History */
      const user = this.context.pageContext.user;
      const snapshot: Record<string, FieldValue> = {
        ...payload.snapshot,
        Title: `Sync ${started.toLocaleString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' })}`,
        SyncedOn: new Date().toISOString(),
        SyncedBy: `${user.displayName} (${user.loginName || user.email})`,
        CompleteExport: completeExport,
        AgentsAdded: counters.agentsAdded,
        AgentsUpdated: counters.agentsUpdated,
        AgentsUnchanged: counters.agentsUnchanged,
        AgentsNoLongerInExport: counters.agentsAbsent,
        ActionsOpened: counters.actionsOpened,
        ActionsReopened: counters.actionsReopened,
        ActionsResolved: counters.actionsResolved,
        AgentExportVersion: this.sources.agents ? this.sources.agents.version : '',
        SyncNotes: notes.join('; ')
      };
      await this.saveItem(history, snapshot);
      await this.loadLastSuccessfulSync();

      delete this.governanceFilterOptions.register;
      delete this.governanceFilterOptions.actions;
      const seconds = Math.round((Date.now() - started.getTime()) / 1000);
      this.setStatus(
        `${automatic ? 'Automatic sync complete' : 'Sync complete'} in ${seconds}s: ` +
        `${payload.records.length.toLocaleString('en-GB')} agents (${counters.agentsAdded} new, ` +
        `${counters.agentsUpdated} updated, ${counters.agentsUnchanged} unchanged` +
        (completeExport ? `, ${counters.agentsAbsent} no longer in the export` : '') + '); ' +
        `actions: ${counters.actionsOpened} opened, ${counters.actionsReopened} reopened, ` +
        `${counters.actionsResolved} marked "${STATUS_RESOLVED}".` +
        (notes.length ? ` Notes: ${notes.join('; ')}.` : '')
      );
    } catch (error) {
      console.error('NW Agent Builder: sync stopped.', error);
      this.setStatus(`Sync stopped: ${this.errorMessage(error)} (${counters.agentsAdded + counters.agentsUpdated} ` +
        `register items and ${counters.actionsOpened + counters.actionsReopened + counters.actionsResolved + counters.actionsUpdated} ` +
        'actions were written before it stopped; running the sync again is safe).', true);
    } finally {
      this.busy = false;
      this.setButtonsDisabled(false);
    }
  }

  /* ---------------- Governance register and action tracker ---------------- */

  private wireGovernanceModal(): void {
    const modal = this.domElement.querySelector<HTMLElement>('#nwGovernanceModal');
    const close = this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceClose');
    const searchForm = this.domElement.querySelector<HTMLFormElement>('#nwGovernanceSearchForm');
    const searchInput = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceAgentSearch');
    const table = this.domElement.querySelector<HTMLElement>('#nwGovernanceTableWrap');
    if (!modal || !close || !searchForm || !searchInput || !table) {
      return;
    }

    close.addEventListener('click', () => this.closeGovernanceModal());
    searchForm.addEventListener('submit', event => {
      event.preventDefault();
      this.applyGovernanceSearch(searchInput.value);
    });
    modal.addEventListener('click', event => {
      if (event.target === modal) {
        this.closeGovernanceModal();
      }
    });
    modal.addEventListener('keydown', event => {
      if (event.key === 'Escape') {
        this.closeGovernanceModal();
      }
    });
    searchInput.addEventListener('input', () => {
      if (this.governanceSearchTimer !== undefined) {
        window.clearTimeout(this.governanceSearchTimer);
      }
      const query = searchInput.value.trim();
      this.setGovernanceStatus(query.length >= 2 ? 'Searching live SharePoint records…' : 'Showing all records…');
      this.governanceSearchTimer = window.setTimeout(() => {
        this.applyGovernanceSearch(query);
      }, 300);
    });
    searchInput.addEventListener('keydown', event => {
      if (event.key === 'Enter') {
        event.preventDefault();
        if (this.governanceSearchTimer !== undefined) {
          window.clearTimeout(this.governanceSearchTimer);
          this.governanceSearchTimer = undefined;
        }
        this.applyGovernanceSearch(searchInput.value);
      }
    });
    searchForm.addEventListener('change', event => {
      if (event.target !== searchInput) {
        if (event.target instanceof HTMLInputElement && event.target.id === 'nwGovernanceAgentName') {
          const value = event.target.value.trim();
          const choices = this.governanceFilterOptions[this.governanceListKey]?.agentNames || [];
          if (value && !choices.some(choice => choice.toLocaleLowerCase() === value.toLocaleLowerCase())) {
            this.setGovernanceStatus('Choose an agent name from the suggestions list, or clear the field.');
            return;
          }
        }
        this.applyGovernanceSearch(searchInput.value);
      }
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceClearSearch')?.addEventListener('click', () => {
      searchInput.value = '';
      const franchise = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceFranchise');
      const dateFrom = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceDateFrom');
      const dateTo = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceDateTo');
      const decision = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDecision');
      const publisherType = this.domElement.querySelector<HTMLSelectElement>('#nwGovernancePublisherType');
      const agentStatus = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceAgentStatus');
      const dateField = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDateField');
      const issuesFilter = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceIssuesFilter');
      const checksFilter = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceChecksFilter');
      const needsAction = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceNeedsAction');
      const priority = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceHighestPriority');
      const agentName = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceAgentName');
      if (franchise) { franchise.value = ''; }
      if (agentName) { agentName.value = ''; }
      if (dateFrom) { dateFrom.value = ''; }
      if (dateTo) { dateTo.value = ''; }
      if (decision) { decision.value = ''; }
      if (publisherType) { publisherType.value = ''; }
      if (agentStatus) { agentStatus.value = ''; }
      if (dateField) { dateField.value = ''; }
      if (issuesFilter) { issuesFilter.value = ''; }
      if (checksFilter) { checksFilter.value = ''; }
      if (needsAction) { needsAction.value = ''; }
      if (priority) { priority.value = ''; }
      if (this.governanceSearchTimer !== undefined) {
        window.clearTimeout(this.governanceSearchTimer);
        this.governanceSearchTimer = undefined;
      }
      this.applyGovernanceSearch('');
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceEditorClose')?.addEventListener('click', () => {
      this.closeGovernanceEditor();
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceRegisterTab')?.addEventListener('click', () => {
      this.loadGovernanceList('register').catch(error => this.showGovernanceError(error));
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceActionsTab')?.addEventListener('click', () => {
      this.loadGovernanceList('actions').catch(error => this.showGovernanceError(error));
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernancePrevious')?.addEventListener('click', () => {
      if (this.governancePageNumber > 0) {
        this.governancePageNumber--;
        this.loadGovernancePage().catch(error => this.showGovernanceError(error));
      }
    });
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceNext')?.addEventListener('click', () => {
      if (this.governancePageUrls[this.governancePageNumber + 1]) {
        this.governancePageNumber++;
        this.loadGovernancePage().catch(error => this.showGovernanceError(error));
      }
    });
    table.addEventListener('click', event => {
      const target = event.target as HTMLElement;
      const button = target.closest<HTMLButtonElement>('[data-governance-item]');
      if (!button) {
        return;
      }
      const itemId = Number(button.dataset.governanceItem);
      this.selectedGovernanceItem = this.governanceItems.filter(item => item.Id === itemId)[0];
      if (this.selectedGovernanceItem) {
        this.renderGovernanceEditor();
      }
    });
  }

  private async openGovernanceModal(): Promise<void> {
    const modal = this.domElement.querySelector<HTMLElement>('#nwGovernanceModal');
    if (!modal) {
      throw new Error('The governance register window could not be opened.');
    }
    modal.style.display = 'flex';
    await this.loadGovernanceList('register');
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceClose')?.focus();
  }

  private closeGovernanceModal(): void {
    const modal = this.domElement.querySelector<HTMLElement>('#nwGovernanceModal');
    if (modal) {
      modal.style.display = 'none';
    }
    this.selectedGovernanceItem = undefined;
    this.closeGovernanceEditor();
    this.domElement.querySelector<HTMLElement>('#nwGovernanceEditor')?.replaceChildren();
    this.domElement.querySelector<HTMLButtonElement>('#nwViewEditGovernance')?.focus();
  }

  private closeGovernanceEditor(): void {
    const editorModal = this.domElement.querySelector<HTMLElement>('#nwGovernanceEditorModal');
    const editor = this.domElement.querySelector<HTMLElement>('#nwGovernanceEditor');
    if (editorModal) {
      editorModal.style.display = 'none';
    }
    editor?.replaceChildren();
    this.selectedGovernanceItem = undefined;
    this.domElement.querySelector<HTMLButtonElement>('[data-governance-item]')?.focus();
  }

  private async openAgentReadinessChecks(): Promise<void> {
    const modal = this.domElement.querySelector<HTMLElement>('#nwReadinessModal');
    const content = this.domElement.querySelector<HTMLElement>('#nwReadinessContent');
    if (!modal || !content) {
      throw new Error('The Agent Release Readiness Check window could not be opened.');
    }
    modal.style.display = 'flex';
    content.textContent = '';
    this.readinessPageNumber = 0;
    this.setFeatureModalStatus('#nwReadinessStatus', 'Preparing checks from the current dashboard report…');
    let reply: { payload: SyncPayload };
    try {
      reply = await this.postToFrame<{ payload: SyncPayload }>({ type: 'publish-request' },
        ['publish-data', 'publish-error'], 60000);
    } catch (error) {
      this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error), true);
      throw error;
    }
    if (!reply.payload || !Array.isArray(reply.payload.records) || !Array.isArray(reply.payload.actions)) {
      throw new Error('The dashboard did not return agent readiness data. Refresh the report and try again.');
    }
    this.readinessPayload = reply.payload;
    this.renderReadinessChecks(reply.payload);
    this.domElement.querySelector<HTMLButtonElement>('#nwReadinessClose')?.focus();
  }

  private renderReadinessChecks(payload: SyncPayload): void {
    const content = this.domElement.querySelector<HTMLElement>('#nwReadinessContent');
    if (!content) {
      return;
    }
    const publisherTypes = Array.from(new Set(payload.records
      .map(record => String(record.PublisherType || '').trim()).filter(Boolean)))
      .sort((left, right) => left.localeCompare(right));
    const records = payload.records
      .filter(record => !this.readinessPublisherType || String(record.PublisherType || '') === this.readinessPublisherType)
      .slice().sort((left, right) => left.Agent.localeCompare(right.Agent));
    const recordIds = new Set(records.map(record => record.AgentId));
    const filteredActions = payload.actions.filter(action => recordIds.has(action.AgentId));
    const agentsByCheck = READINESS_CHECKS.map(check => {
      const actions = filteredActions.filter(action => action.CheckKey === check.key);
      return { check, actions, agents: new Set(actions.map(action => action.AgentId)).size };
    });
    const summary = document.createElement('p');
    summary.textContent = `${records.length.toLocaleString()} agents screened · ${filteredActions.length.toLocaleString()} open findings across the six governance checks. Counts may overlap when an agent has more than one finding.`;
    summary.style.cssText = 'margin:4px 0 12px;color:#6B5C78;line-height:1.5';
    const checkTable = this.createReadinessTable(
      ['Check', 'Affected agents', 'Share of estate', 'Priority', 'Why it matters', 'Recommended next step'],
      agentsByCheck.map(({ check, actions, agents }) => [
        check.title,
        agents.toLocaleString(),
        records.length ? `${(agents * 100 / records.length).toFixed(1)}%` : '0%',
        check.priority,
        check.why,
        String(actions[0]?.RecommendedAction || check.action)
      ])
    );
    const checkHeading = document.createElement('h3');
    checkHeading.textContent = 'Governance check summary';
    checkHeading.style.cssText = 'margin:18px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';

    const agentHeading = document.createElement('h3');
    agentHeading.textContent = 'Open an agent release readiness check';
    agentHeading.style.cssText = 'margin:20px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
    const chooser = document.createElement('div');
    chooser.style.cssText = 'display:flex;align-items:end;gap:8px;flex-wrap:wrap;margin:10px 0 14px;padding:12px;background:#F7F3FB;border:1px solid #E7DEF0;border-radius:8px';
    const publisherLabel = document.createElement('label');
    publisherLabel.style.cssText = 'display:flex;flex-direction:column;gap:5px;font-weight:600;color:#3C1053';
    const publisherLabelText = document.createElement('span');
    publisherLabelText.textContent = 'Publisher type ';
    const publisherInfo = document.createElement('span');
    publisherInfo.textContent = 'i';
    publisherInfo.title = 'LOB (Line of Business) means published by the organisation.';
    publisherInfo.setAttribute('aria-label', publisherInfo.title);
    publisherInfo.style.cssText = 'display:inline-flex;align-items:center;justify-content:center;width:15px;height:15px;border:1px solid #7B6688;border-radius:50%;font-size:10px;color:#5A287D;cursor:help';
    publisherLabelText.appendChild(publisherInfo);
    const publisherSelect = document.createElement('select');
    publisherSelect.id = 'nwReadinessPublisherType';
    publisherSelect.style.cssText = 'min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053';
    publisherSelect.add(new Option('All publisher types', ''));
    publisherTypes.forEach(value => publisherSelect.add(new Option(value, value)));
    publisherSelect.value = this.readinessPublisherType;
    publisherLabel.append(publisherLabelText, publisherSelect);
    const agentLabel = document.createElement('label');
    agentLabel.textContent = 'Select an agent';
    agentLabel.style.cssText = 'display:flex;flex-direction:column;gap:5px;min-width:min(420px,100%);font-weight:600;color:#3C1053';
    const agentSelect = document.createElement('select');
    agentSelect.id = 'nwReadinessAgentSelect';
    agentSelect.disabled = records.length === 0;
    agentSelect.style.cssText = 'box-sizing:border-box;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053;font:14px "Segoe UI",Arial,sans-serif';
    records.forEach(record => {
      const option = document.createElement('option');
      option.value = record.AgentId;
      option.textContent = `${record.Agent} — ${record.AgentId}`;
      agentSelect.appendChild(option);
    });
    agentLabel.appendChild(agentSelect);
    const openSelected = document.createElement('button');
    openSelected.type = 'button';
    openSelected.dataset.readinessOpenSelected = 'true';
    openSelected.textContent = 'Open selected agent';
    openSelected.disabled = records.length === 0;
    openSelected.style.cssText = PRIMARY_BUTTON;
    chooser.append(publisherLabel, agentLabel, openSelected);

    const agentTableHeading = document.createElement('p');
    agentTableHeading.textContent = 'Or open an agent from the rows below.';
    agentTableHeading.style.cssText = 'margin:8px 0;color:#6B5C78';
    const tableWrap = document.createElement('div');
    tableWrap.style.cssText = 'overflow:auto;border:1px solid #E7DEF0;border-radius:7px';
    const start = this.readinessPageNumber * READINESS_PAGE_SIZE;
    const visibleRecords = records.slice(start, start + READINESS_PAGE_SIZE);
    const agentRows = visibleRecords.map(record => [
      record.Agent,
      record.AgentId,
      String(record.OwnerUPN || '—'),
      String(record.Franchise || '—'),
      String(record.IssueCount ?? 0),
      String(record.HighestPriority || 'None')
    ]);
    const agentTable = this.createReadinessTable(
      ['Agent', 'Agent ID', 'Owner', 'Franchise', 'Findings', 'Priority', ''],
      agentRows,
      visibleRecords.map(record => record.AgentId)
    );
    tableWrap.appendChild(agentTable);
    const pageControls = document.createElement('div');
    pageControls.style.cssText = 'display:flex;align-items:center;gap:8px;margin:10px 0';
    const previous = document.createElement('button');
    previous.type = 'button';
    previous.dataset.readinessPage = '-1';
    previous.textContent = 'Previous';
    previous.disabled = this.readinessPageNumber === 0;
    previous.style.cssText = SECONDARY_BUTTON;
    const next = document.createElement('button');
    next.type = 'button';
    next.dataset.readinessPage = '1';
    next.textContent = 'Next';
    next.disabled = start + READINESS_PAGE_SIZE >= records.length;
    next.style.cssText = SECONDARY_BUTTON;
    const pageLabel = document.createElement('span');
    pageLabel.textContent = records.length
      ? `Showing ${start + 1}–${Math.min(start + READINESS_PAGE_SIZE, records.length)} of ${records.length.toLocaleString()} agents`
      : 'No agents are available.';
    pageLabel.style.cssText = 'color:#6B5C78';
    pageControls.append(previous, next, pageLabel);
    const footer = document.createElement('p');
    footer.textContent = 'A check with no affected agents has no current findings in this report. Confirm evidence with each agent owner before taking action.';
    footer.style.cssText = 'margin:12px 0 0;color:#6B5C78;line-height:1.5';
    content.replaceChildren(summary, checkHeading, checkTable, agentHeading, chooser, agentTableHeading, tableWrap, pageControls, footer);
    this.setFeatureModalStatus('#nwReadinessStatus', 'Readiness summary is based on the latest report currently displayed.');
  }

  private createReadinessTable(headers: string[], rows: string[][], agentIds?: string[]): HTMLTableElement {
    const table = document.createElement('table');
    table.style.cssText = 'border-collapse:collapse;width:100%;min-width:900px;font:13px "Segoe UI",Arial,sans-serif';
    const head = document.createElement('thead');
    const headerRow = document.createElement('tr');
    headers.forEach(label => {
      const cell = document.createElement('th');
      cell.textContent = label;
      cell.style.cssText = 'position:sticky;top:0;padding:10px;text-align:left;background:#F7F3FB;color:#3C1053;border-bottom:1px solid #D9CBE2';
      headerRow.appendChild(cell);
    });
    head.appendChild(headerRow);
    table.appendChild(head);
    const body = document.createElement('tbody');
    rows.forEach((values, rowIndex) => {
      const row = document.createElement('tr');
      values.forEach((value, index) => {
        const cell = document.createElement('td');
        cell.textContent = value;
        cell.style.cssText = 'padding:9px 10px;border-bottom:1px solid #E7DEF0;vertical-align:top;white-space:normal;line-height:1.45';
        if (index === 0) {
          cell.style.fontWeight = '700';
        }
        row.appendChild(cell);
      });
      if (agentIds) {
        const buttonCell = document.createElement('td');
        buttonCell.style.cssText = 'padding:6px 10px;border-bottom:1px solid #E7DEF0;white-space:nowrap';
        const button = document.createElement('button');
        button.type = 'button';
        button.dataset.readinessOpen = agentIds[rowIndex];
        button.textContent = 'Open';
        button.style.cssText = `${PRIMARY_BUTTON}padding:6px 12px`;
        buttonCell.appendChild(button);
        row.appendChild(buttonCell);
      }
      body.appendChild(row);
    });
    table.appendChild(body);
    return table;
  }

  private async renderReadinessDetail(agentId: string): Promise<void> {
    const payload = this.readinessPayload;
    const content = this.domElement.querySelector<HTMLElement>('#nwReadinessContent');
    const record = payload?.records.find(candidate => candidate.AgentId === agentId);
    if (!payload || !content || !record) {
      this.setFeatureModalStatus('#nwReadinessStatus', 'The selected agent is not present in the current readiness results.', true);
      return;
    }
    this.selectedReadinessRecord = record;
    this.setFeatureModalStatus('#nwReadinessStatus', `Loading release-readiness evidence for ${record.Agent}…`);
    const list = await this.resolveList('readiness');
    if (list.missing.length) {
      throw new Error(`The release-readiness list is missing required fields (${list.missing.join(', ')}). A site owner must run Set up lists & folders first.`);
    }
    this.readinessList = list;
    const agentIdField = list.fields.AgentId;
    if (!agentIdField) {
      throw new Error('The Agent ID field is not available in the release-readiness list.');
    }
    const columns = list.spec.columns.map(column => list.fields[column.name]?.entityName).filter((value): value is string => !!value);
    const params = new URLSearchParams({
      '$select': `Id,Created,${columns.join(',')}`,
      '$filter': `${agentIdField.entityName} eq '${agentId.replace(/'/g, "''")}'`,
      '$orderby': 'Id desc',
      '$top': '100'
    });
    const response = await this.spGet(`${this.listEndpoint(list.title)}/items?${params.toString()}`);
    if (!response.ok) {
      throw new Error(`Could not load release-readiness history (${response.status}).`);
    }
    const result = await response.json() as { value?: Array<Record<string, unknown>> };
    const items = (result.value || []).map(raw => {
      const item: ListItem = { Id: Number(raw.Id), Created: raw.Created };
      list.spec.columns.forEach(column => {
        const field = list.fields[column.name];
        if (field) {
          item[column.name] = raw[field.entityName];
        }
      });
      return item;
    });
    this.readinessHistory = items;
    const saved = items[0];
    let answers: ReleaseCriterionAnswer[] = [];
    if (saved?.ChecklistJson) {
      try {
        const parsed = JSON.parse(String(saved.ChecklistJson));
        if (Array.isArray(parsed)) {
          answers = parsed as ReleaseCriterionAnswer[];
        }
      } catch {
        throw new Error(`The saved checklist for ${record.Agent} is invalid JSON. A site owner must repair or remove the damaged entry.`);
      }
    }
    const savedAnswer = new Map(answers.map(answer => [answer.key, answer]));
    const actions = payload.actions.filter(action => action.AgentId === agentId);
    const actionByCheck = new Map(actions.map(action => [action.CheckKey, action]));
    this.readinessGateGovernanceBlocks = READINESS_CHECKS
      .filter(check => actionByCheck.has(check.key))
      .map(check => `${check.title}: ${String(actionByCheck.get(check.key)?.Finding || 'Needs review')}`);
    const heading = document.createElement('h3');
    heading.textContent = record.Agent;
    heading.style.cssText = 'margin:0 0 8px;padding-bottom:8px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 19px "Segoe UI",Arial,sans-serif';
    const metadata = document.createElement('p');
    metadata.textContent = `Agent ID: ${record.AgentId} · Owner: ${String(record.OwnerUPN || 'Not identified')} · Franchise: ${String(record.Franchise || 'Not mapped')} · Governance decision: ${String(record.GovernanceDecision || 'Not reviewed')}`;
    metadata.style.cssText = 'margin:8px 0 16px;color:#6B5C78;line-height:1.5';
    const governanceHeading = document.createElement('h4');
    governanceHeading.textContent = 'Governance checks';
    governanceHeading.style.cssText = 'margin:18px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
    const governanceTable = this.createReadinessTable(
      ['Check', 'Result', 'Finding'],
      READINESS_CHECKS.map(check => {
        const finding = actionByCheck.get(check.key);
        return [check.title, finding ? 'Needs review' : 'No finding', finding ? finding.Finding : 'No finding identified in the current report.'];
      })
    );
    const releaseHeading = document.createElement('h4');
    releaseHeading.textContent = 'Agent release readiness criteria';
    releaseHeading.style.cssText = 'margin:20px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
    const intro = document.createElement('p');
    intro.textContent = 'Assess each item using available evidence. “Not applicable” requires a reason. The gate is Ready only when every criterion is Met or justified as Not applicable.';
    intro.style.cssText = 'margin:8px 0 14px;color:#6B5C78;line-height:1.5';
    const form = document.createElement('div');
    form.id = 'nwReadinessAssessment';
    form.dataset.savedId = saved ? String(saved.Id) : '';
    form.style.cssText = 'display:grid;gap:12px';
    RELEASE_CRITERIA.forEach(criterion => {
      const current = savedAnswer.get(criterion.key);
      const card = document.createElement('section');
      card.style.cssText = 'padding:14px;border:1px solid #E7DEF0;border-radius:8px;background:#fff';
      const title = document.createElement('h5');
      title.textContent = criterion.title;
      title.style.cssText = 'margin:0 0 6px;color:#3C1053;font:600 15px "Segoe UI",Arial,sans-serif';
      const prompt = document.createElement('p');
      prompt.textContent = criterion.prompt;
      prompt.style.cssText = 'margin:0 0 10px;color:#6B5C78;line-height:1.45';
      const label = document.createElement('label');
      label.textContent = 'Assessment';
      label.style.cssText = 'display:flex;flex-direction:column;gap:5px;font-weight:600';
      const select = document.createElement('select');
      select.id = `nwReadinessStatus_${criterion.key}`;
      select.dataset.readinessCriterion = criterion.key;
      select.style.cssText = 'box-sizing:border-box;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053';
      RELEASE_CRITERION_STATUSES.forEach(status => {
        const option = document.createElement('option');
        option.value = status;
        option.textContent = status;
        select.appendChild(option);
      });
      select.value = current?.status || 'Not assessed';
      label.appendChild(select);
      const evidenceLabel = document.createElement('label');
      evidenceLabel.textContent = 'Evidence / reason';
      evidenceLabel.style.cssText = 'display:flex;flex-direction:column;gap:5px;margin-top:10px;font-weight:600';
      const evidence = document.createElement('textarea');
      evidence.id = `nwReadinessEvidence_${criterion.key}`;
      evidence.dataset.readinessEvidence = criterion.key;
      evidence.rows = 3;
      evidence.value = current?.evidence || '';
      evidence.placeholder = 'Record the evidence, rationale, or reason this item is not applicable.';
      evidence.style.cssText = 'box-sizing:border-box;width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053;font:14px "Segoe UI",Arial,sans-serif';
      evidenceLabel.appendChild(evidence);
      card.append(title, prompt, label, evidenceLabel);
      form.appendChild(card);
    });
    const gate = document.createElement('div');
    gate.id = 'nwReadinessGate';
    gate.setAttribute('role', 'status');
    gate.style.cssText = 'padding:12px 14px;border:1px solid #E7DEF0;border-radius:7px';
    const additional = document.createElement('div');
    additional.style.cssText = 'display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:10px 14px;margin:12px 0';
    const addInput = (id: string, labelText: string, value: string, type: string = 'text'): void => {
      const label = document.createElement('label');
      label.textContent = labelText;
      label.style.cssText = 'display:flex;flex-direction:column;gap:5px;font-weight:600';
      const input = document.createElement(type === 'select' ? 'select' : 'input') as HTMLInputElement | HTMLSelectElement;
      input.id = id;
      if (type !== 'select') {
        (input as HTMLInputElement).type = type;
      }
      input.value = value;
      input.style.cssText = 'box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053';
      if (id === 'nwReadinessScope') {
        ['Pilot group', 'Department', 'Organisation-wide', 'External users'].forEach(choice => {
          const option = document.createElement('option');
          option.value = choice;
          option.textContent = choice;
          input.appendChild(option);
        });
        input.value = value || 'Pilot group';
      }
      label.appendChild(input);
      additional.appendChild(label);
    };
    addInput('nwReadinessScope', 'Release scope', String(saved?.ReleaseScope || ''), 'select');
    addInput('nwReadinessApprover', 'Release approver work email', String(saved?.ReleaseApprover || ''));
    addInput('nwReadinessNextCheck', 'Next check date', String(saved?.NextCheckDate || '').slice(0, 10), 'date');
    const attestationHeading = document.createElement('h4');
    attestationHeading.textContent = 'Corporate attestation (for approver review)';
    attestationHeading.style.cssText = 'margin:22px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
    const attestation = document.createElement('pre');
    attestation.id = 'nwReadinessAttestationPreview';
    attestation.style.cssText = 'margin:0 0 14px;padding:12px;border:1px solid #E7DEF0;border-radius:7px;background:#FBF9FC;color:#3C1053;font:12px "Consolas","Courier New",monospace;white-space:pre-wrap;overflow-wrap:anywhere';
    const historyHeading = document.createElement('h4');
    historyHeading.textContent = 'Corporate attestation history';
    historyHeading.style.cssText = 'margin:22px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
    const historyTable = this.createReadinessTable(
      ['Date', 'Status', 'Gate', 'Checked by', 'Gate-block details'],
      items.map(item => [
        String(item.SubmittedOn || item.Created || '—'),
        String(item.AssessmentStatus || '—'),
        String(item.GateResult || '—'),
        String(item.CheckedBy || '—'),
        String(item.GateReasons || '—')
      ])
    );
    const historyWrap = document.createElement('div');
    historyWrap.style.cssText = 'overflow:auto;border:1px solid #E7DEF0;border-radius:7px';
    historyWrap.appendChild(historyTable);
    const governanceWrap = document.createElement('div');
    governanceWrap.style.cssText = 'overflow:auto;border:1px solid #E7DEF0;border-radius:7px';
    governanceWrap.appendChild(governanceTable);
    const back = document.createElement('button');
    back.type = 'button';
    back.dataset.readinessBack = 'true';
    back.textContent = 'Back to readiness checks';
    back.style.cssText = SECONDARY_BUTTON;
    const actionsRow = document.createElement('div');
    actionsRow.style.cssText = 'display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;margin:14px 0';
    const draft = document.createElement('button');
    draft.type = 'button';
    draft.dataset.readinessSave = 'draft';
    draft.textContent = 'Save draft';
    draft.style.cssText = SECONDARY_BUTTON;
    const submit = document.createElement('button');
    submit.type = 'button';
    submit.dataset.readinessSave = 'submit';
    submit.textContent = 'Submit for approval';
    submit.style.cssText = PRIMARY_BUTTON;
    actionsRow.append(draft, submit);
    content.replaceChildren(back, heading, metadata, governanceHeading, governanceTable, releaseHeading, intro, form, gate, additional, actionsRow, attestationHeading, attestation, historyHeading, historyWrap);
    content.scrollTop = 0;
    this.updateReadinessGate();
    this.setFeatureModalStatus('#nwReadinessStatus', saved
      ? `Loaded the latest saved assessment (${String(saved.AssessmentStatus || 'Draft')}). Each save is retained in corporate attestation history.`
      : 'New assessment. Complete the evidence, then save a draft or submit for approval.');
  }

  private updateReadinessGate(): void {
    const gate = this.domElement.querySelector<HTMLElement>('#nwReadinessGate');
    if (!gate) {
      return;
    }
    const reasons = this.getReadinessGateReasons();
    const blocked = reasons.length > 0;
    const title = document.createElement('p');
    title.style.cssText = 'margin:0 0 8px;font-weight:700';
    title.textContent = blocked
      ? 'Gate: Blocked — resolve all items below before submission.'
      : 'Gate: Ready — all criteria are met or justified as not applicable.';
    gate.replaceChildren(title);
    if (blocked) {
      const list = document.createElement('ul');
      list.style.cssText = 'margin:0;padding-left:22px;line-height:1.5';
      reasons.forEach(reason => {
        const item = document.createElement('li');
        item.textContent = reason;
        list.appendChild(item);
      });
      gate.appendChild(list);
    }
    gate.style.background = blocked ? '#FFF8E1' : '#E8F4EA';
    gate.style.color = blocked ? '#69520B' : '#245B32';
    gate.dataset.gateResult = blocked ? 'Blocked' : 'Ready';
    gate.dataset.gateReasons = reasons.join('; ');
    const submit = this.domElement.querySelector<HTMLButtonElement>('[data-readiness-save="submit"]');
    if (submit) {
      submit.disabled = blocked;
      submit.title = blocked ? 'Resolve all blocked criteria before submission.' : '';
    }
    this.updateReadinessAttestationPreview();
  }

  private getReadinessGateReasons(): string[] {
    const reasons: string[] = [];
    RELEASE_CRITERIA.forEach(criterion => {
      const status = this.domElement.querySelector<HTMLSelectElement>(`#nwReadinessStatus_${criterion.key}`)?.value || 'Not assessed';
      const evidence = this.domElement.querySelector<HTMLTextAreaElement>(`#nwReadinessEvidence_${criterion.key}`)?.value.trim() || '';
      if (status === 'Not assessed' || status === 'Unknown' || status === 'Not met') {
        reasons.push(`${criterion.title}: ${status}`);
      } else if ((status === 'Met' || status === 'Not applicable') && !evidence) {
        reasons.push(`${criterion.title}: evidence/reason is required`);
      }
    });
    this.readinessGateGovernanceBlocks.forEach(block => {
      reasons.push(`Governance check: ${block}`);
    });
    const euAiActCategory = String(this.selectedReadinessRecord?.EUAIActCategory || '').trim();
    if (!euAiActCategory || euAiActCategory === 'Not assessed' || euAiActCategory === 'Not classified') {
      reasons.push('EU AI Act official category: not selected. Complete EU AI Act human review and choose an official category.');
    }
    return reasons;
  }

  private buildCorporateAttestationPayload(
    gateResult: 'Ready' | 'Blocked',
    checkedByUpn: string,
    gateReasons: string
  ): {
    status: string;
    standard: string;
    attestedBy: string;
    version: string;
    dateIso: string;
    details: string;
  } {
    const todayIso = new Date().toISOString().slice(0, 10);
    const standard = 'Corporate Copilot Agent Terms and Conditions';
    const version = '3.0';
    const status = gateResult === 'Ready' ? 'Declared attestation' : 'Incomplete-invalid';
    const complianceStatus = gateResult === 'Ready' ? 'attested' : 'blocked';
    const blockedLines = gateReasons
      ? gateReasons.split(';').map(value => value.trim()).filter(Boolean)
      : [];
    const governanceLines = this.readinessGateGovernanceBlocks.length
      ? this.readinessGateGovernanceBlocks.join('; ')
      : 'None';
    const details = [
      '[CORPORATE_ATTESTATION]',
      `standard=${standard}`,
      `compliance_status=${complianceStatus}`,
      `attested_by=${checkedByUpn || 'unknown'}`,
      `standard_version=${version}`,
      `attestation_date=${todayIso}`,
      `gate_result=${gateResult}`,
      `governance_checks=${governanceLines}`,
      `gate_block_reasons=${blockedLines.length ? blockedLines.join(' | ') : 'None'}`,
      '[/CORPORATE_ATTESTATION]'
    ].join('\n');
    return { status, standard, attestedBy: checkedByUpn, version, dateIso: todayIso, details };
  }

  private updateReadinessAttestationPreview(): void {
    const preview = this.domElement.querySelector<HTMLElement>('#nwReadinessAttestationPreview');
    const gate = this.domElement.querySelector<HTMLElement>('#nwReadinessGate');
    if (!preview || !gate) {
      return;
    }
    const currentUser = this.context.pageContext.user;
    const checkedByUpn = currentUser.email || currentUser.loginName || 'unknown';
    const gateResult = gate.dataset.gateResult === 'Ready' ? 'Ready' : 'Blocked';
    const attestation = this.buildCorporateAttestationPayload(
      gateResult,
      checkedByUpn,
      gate.dataset.gateReasons || ''
    );
    preview.textContent = attestation.details;
  }

  private async saveReadinessAssessment(submitForApproval: boolean): Promise<void> {
    const record = this.selectedReadinessRecord;
    const list = this.readinessList;
    const gate = this.domElement.querySelector<HTMLElement>('#nwReadinessGate');
    if (!record || !list || !gate) {
      throw new Error('Select an agent and load its release-readiness form before saving.');
    }
    this.updateReadinessGate();
    if (submitForApproval && gate.dataset.gateResult !== 'Ready') {
      throw new Error('The readiness gate is blocked. Resolve every criterion and provide evidence before submitting.');
    }
    const scope = this.domElement.querySelector<HTMLSelectElement>('#nwReadinessScope')?.value || '';
    const approver = this.domElement.querySelector<HTMLInputElement>('#nwReadinessApprover')?.value.trim() || '';
    const nextCheckDate = this.domElement.querySelector<HTMLInputElement>('#nwReadinessNextCheck')?.value || '';
    if (submitForApproval && (!scope || !approver || !nextCheckDate || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(approver))) {
      throw new Error('For submission, provide the release scope, a valid approver email, and the next check date.');
    }
    const answers: ReleaseCriterionAnswer[] = RELEASE_CRITERIA.map(criterion => ({
      key: criterion.key,
      status: this.domElement.querySelector<HTMLSelectElement>(`#nwReadinessStatus_${criterion.key}`)?.value || 'Not assessed',
      evidence: this.domElement.querySelector<HTMLTextAreaElement>(`#nwReadinessEvidence_${criterion.key}`)?.value.trim() || ''
    }));
    const currentUser = this.context.pageContext.user;
    const checkedBy = currentUser.displayName || currentUser.loginName || currentUser.email || 'Unknown';
    const checkedByUpn = currentUser.email || currentUser.loginName || '';
    const submitted = submitForApproval ? new Date().toISOString() : '';
    const gateResult = gate.dataset.gateResult === 'Ready' ? 'Ready' : 'Blocked';
    const gateReasons = gate.dataset.gateReasons || '';
    const corporateAttestation = this.buildCorporateAttestationPayload(gateResult, checkedByUpn, gateReasons);
    const euAiActCategory = String(record.EUAIActCategory || '').trim() || 'Not assessed';
    const rating = gate.dataset.gateResult === 'Ready' ? 'Green'
      : answers.some(answer => answer.status === 'Not met') ? 'Red' : 'Amber';
    const checklistJson = JSON.stringify(answers);
    if (checklistJson.length > 60000) {
      throw new Error('The evidence exceeds the SharePoint checklist size limit. Shorten the evidence notes and try again.');
    }
    const saveButtons = this.domElement.querySelectorAll<HTMLButtonElement>('[data-readiness-save]');
    saveButtons.forEach(button => { button.disabled = true; });
    this.setFeatureModalStatus('#nwReadinessStatus', submitForApproval
      ? 'Saving the submitted assessment…'
      : 'Saving the draft…');
    try {
      await this.saveItem(list, {
        Title: `${record.Agent} — ${new Date().toLocaleDateString()}`,
        AgentId: record.AgentId,
        AgentName: record.Agent,
        AccountableOwner: String(record.OwnerUPN || ''),
        GovernanceRating: rating,
        EUAIActCategory: euAiActCategory,
        ReleaseScope: scope,
        ReleaseApprover: approver,
        NextCheckDate: nextCheckDate,
        CheckedBy: checkedBy,
        CheckedByUPN: checkedByUpn,
        ChecklistJson: checklistJson,
        GateResult: gateResult,
        GateReasons: gateReasons,
        AssessmentStatus: submitForApproval ? 'Submitted for approval' : 'Draft',
        SubmittedOn: submitted || null,
        SubmittedByUPN: submitForApproval ? checkedByUpn : null,
        ApproverComments: ''
      });
      await this.updateRegisterCorporateAttestation(record.AgentId, corporateAttestation);
      await this.renderReadinessDetail(record.AgentId);
      this.setFeatureModalStatus('#nwReadinessStatus', submitForApproval
        ? 'Assessment submitted and saved to SharePoint. No approval flow or notification has been configured.'
        : 'Draft saved to SharePoint. This version is retained in past checks.');
    } finally {
      saveButtons.forEach(button => { button.disabled = false; });
      this.updateReadinessGate();
    }
  }

  private async updateRegisterCorporateAttestation(
    agentId: string,
    attestation: { status: string; standard: string; attestedBy: string; version: string; dateIso: string; details: string }
  ): Promise<void> {
    const register = await this.resolveList('register');
    const requiredFields = [
      'AgentId',
      'CorporateAttestationStatus',
      'CorporateAttestationStandard',
      'CorporateAttestationBy',
      'CorporateAttestationVersion',
      'CorporateAttestationDate',
      'CorporateAttestationDetails'
    ];
    const missing = requiredFields.filter(fieldName => !register.fields[fieldName]);
    if (missing.length) {
      throw new Error(`The Governance Register is missing corporate attestation fields (${missing.join(', ')}). Run Set up lists & folders first.`);
    }
    const agentField = register.fields.AgentId;
    const escapedAgentId = agentId.replace(/'/g, "''");
    const params = new URLSearchParams({
      '$select': 'Id',
      '$filter': `${agentField.entityName} eq '${escapedAgentId}'`,
      '$top': '1'
    });
    const response = await this.spGet(`${this.listEndpoint(register.title)}/items?${params.toString()}`);
    if (!response.ok) {
      throw new Error(`Could not load the Governance Register record for Agent ID "${agentId}" (${response.status}).`);
    }
    const page = await response.json() as { value?: Array<{ Id?: number }> };
    const itemId = Number(page.value?.[0]?.Id || 0);
    if (!itemId) {
      throw new Error(`No Governance Register item exists for Agent ID "${agentId}". Run Sync to SharePoint lists and try again.`);
    }
    await this.saveItem(register, {
      CorporateAttestationStatus: attestation.status,
      CorporateAttestationStandard: attestation.standard,
      CorporateAttestationBy: attestation.attestedBy,
      CorporateAttestationVersion: attestation.version,
      CorporateAttestationDate: `${attestation.dateIso}T00:00:00Z`,
      CorporateAttestationDetails: attestation.details
    }, itemId);
  }

  private async openAiActSuggestions(): Promise<void> {
    if (this.aiActSaving) { throw new Error('Wait for the current review to finish saving.'); }
    this.closeAiActReviewWindow();
    const modal = this.domElement.querySelector<HTMLElement>('#nwAiActModal');
    const form = this.domElement.querySelector<HTMLElement>('#nwAiActForm');
    const save = this.domElement.querySelector<HTMLButtonElement>('#nwAiActSave');
    if (!modal || !form || !save) {
      throw new Error('The EU AI Act screening window could not be opened.');
    }
    modal.style.display = 'flex';
    form.hidden = true;
    save.disabled = true;
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActConfirm')?.setAttribute('disabled', 'true');
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActReject')?.setAttribute('disabled', 'true');
    this.aiActRecords = [];
    this.selectedAiActRecord = undefined;
    this.selectedAiActList = undefined;
    this.selectedAiActItemId = undefined;
    this.aiActQueuePageNumber = 0;
    this.setFeatureModalStatus('#nwAiActStatus', 'Preparing the suggestion queue from the current dashboard report…');
    const reply = await this.postToFrame<{ payload: SyncPayload }>({ type: 'publish-request' },
      ['publish-data', 'publish-error'], 60000);
    if (!reply.payload || !Array.isArray(reply.payload.records)) {
      throw new Error('The dashboard did not return agent records. Refresh the report and try again.');
    }
    const list = await this.resolveList('register');
    const suggestionFields = [
      'AgentId', 'AISuggestedCategory', 'AISuggestionConfidence',
      'AISuggestionStatus', 'AISuggestionMethod',
      'AISuggestionGeneratedOn', 'AISuggestionSourceHash'
    ];
    const missing = suggestionFields.filter(name => !list.fields[name]);
    if (missing.length) {
      throw new Error(`The Governance Register is missing suggestion fields (${missing.join(', ')}). A site owner must run Set up lists & folders first.`);
    }
    this.aiActRegisterList = list;
    this.aiActItems.clear();
    const savedItems = await this.getAllItems(list, suggestionFields);
    savedItems.forEach(item => this.aiActItems.set(String(item.AgentId || ''), item));
    this.aiActRecords = reply.payload.records.filter(record => {
      const platform = String(record.Platform || '').toLocaleLowerCase();
      const publisherType = String(record.PublisherType || '').toLocaleLowerCase();
      return (!platform || platform.includes('agent builder')) &&
        !/microsoft|partner|third.party/.test(publisherType);
    });
    this.renderAiActQueue();
    this.setFeatureModalStatus('#nwAiActStatus',
      `${this.aiActRecords.length.toLocaleString()} organisation-built agents available. Suggestions use Rules v2; review each result before recording an official assessment.`);
    this.domElement.querySelector<HTMLButtonElement>('#nwAiActGenerateBatch')?.focus();
  }

  private getAiSuggestionStatus(record: RegisterRecord): string {
    const saved = this.aiActItems.get(record.AgentId);
    const status = String(saved?.AISuggestionStatus || 'No suggestion');
    const currentHash = hashText(`Rules v2 policy guidance\n${this.aiSuggestionInputs(record)}`);
    const savedHash = String(saved?.AISuggestionSourceHash || '');
    if (savedHash && savedHash !== currentHash && status !== 'No suggestion') {
      return 'Re-suggest needed';
    }
    return status;
  }

  private aiSuggestionInputs(record: RegisterRecord): string {
    return [
      `Agent: ${record.Agent || ''}`,
      `Description: ${record.AgentDescription || ''}`,
      `Purpose/theme: ${record.Theme || ''}`,
      `Knowledge sources: ${record.KnowledgeSources || ''}`,
      `Connectors: ${record.Connectors || ''}`,
      `Platform: ${record.Platform || ''}`
    ].join('\n');
  }

  private aiSuggestionForRecord(record: RegisterRecord): {
    category: string;
    confidence: string;
    rationale: string;
    inputs: string;
    sourceHash: string;
    status: string;
  } {
    const inputs = this.aiSuggestionInputs(record);
    const sourceHash = hashText(`Rules v2 policy guidance\n${inputs}`);
    const text = inputs.toLocaleLowerCase();
    let category = 'Not enough information';
    let rationale = 'Rules v2 found no specific cue in the available metadata. This is not evidence that the agent is out of scope or low risk; a human must review intended use and supporting documentation.';
    let status = 'Not enough information';
    if (/\b(social scoring|subliminal|exploit(?:ing)? (?:the )?vulnerabilit|real[- ]time remote biometric identification|emotion recognition (?:in|at) (?:the )?workplace)\b/i.test(text)) {
      category = 'Prohibited (unacceptable risk)';
      rationale = 'Suggested category: Prohibited (unacceptable risk). Reason: the metadata contains cues linked to practices that Article 5 of the EU AI Act can prohibit (for example social scoring or certain workplace emotion-recognition use). Article 5 is the section that lists AI practices that are banned in the EU, subject to specific legal conditions and exceptions. This is a metadata cue only; a qualified human reviewer must confirm the real intended use, context, and legal applicability.';
      status = 'Suggested – awaiting review';
    } else if (/\b(recruit(?:ment|ing)?|hiring|employment decision|worker management|education admission|student assessment|creditworthiness|credit scoring|essential services|law enforcement|migration|border control|administration of justice|critical infrastructure|biometric identification)\b/i.test(text)) {
      category = 'High-risk';
      rationale = 'Suggested category: High-risk. Reason: the metadata contains cues linked to domains listed in Annex III of the EU AI Act (for example employment, education, creditworthiness, essential services, or law enforcement). This does not automatically classify the agent as high-risk; a qualified human reviewer must validate the exact use case, deployment context, and whether Article 6/Annex conditions are met.';
      status = 'Suggested – awaiting review';
    } else if (/\b(chatbot|conversational agent|generative ai|ai.generated|synthetic content|emotion recognition|biometric categorisation)\b/i.test(text)) {
      category = 'Limited risk (transparency)';
      rationale = 'Suggested category: Limited risk (transparency). Reason: the metadata suggests user-facing AI interaction or AI-generated/synthetic content, which can trigger transparency duties under Article 50 (for example informing users that they are interacting with AI). A qualified human reviewer must confirm the real interaction flow, disclosure controls, and whether additional obligations apply.';
      status = 'Suggested – awaiting review';
    }
    rationale += '\n\n' + this.aiActPolicyGuidance();
    return { category, confidence: 'Low', rationale, inputs, sourceHash, status };
  }

  private aiActPolicyGuidance(): string {
    return [
      'Category guide for qualified human reviewers (categories can overlap; this is not legal advice):',
      'Prohibited (unacceptable risk): Article 5 bans specified practices, subject to precise conditions and exceptions. A keyword alone cannot establish a prohibition.',
      'High-risk: assess Article 6, Annex I product-safety routes and Annex III listed uses (for example employment or creditworthiness), including relevant conditions and exceptions. A sector label alone is insufficient.',
      'Transparency obligations: Article 50 addresses specified AI interactions and synthetic content, including relevant disclosure or marking duties. These duties can also apply to high-risk systems.',
      'Minimal or no risk: no prohibited/high-risk use or specific transparency duty identified after an evidence-based assessment; this does not remove other legal or governance obligations.',
      'Not enough information / Other / needs review: metadata cannot establish actual intended use or legal scope; obtain evidence or legal advice rather than assume low risk.',
      'Not assessed / Not classified: workflow states, not legal risk categories. Not in scope requires a human assessment of Article 2 scope and applicable exclusions; UK-only deployment does not by itself rule out EU scope.',
      'EU source: Regulation (EU) 2024/1689, Articles 2, 5, 6 and 50 and Annexes I/III. Check current applicability dates and any amendments: https://eur-lex.europa.eu/eli/reg/2024/1689/oj/eng',
      'UK source: AI regulation: a pro-innovation approach (2023 policy paper), covering safety, security and robustness; transparency and explainability; fairness; accountability and governance; contestability and redress. It does not assign EU risk categories and is not a UK AI Act: https://www.gov.uk/government/publications/ai-regulation-a-pro-innovation-approach',
      'Rules v2 is a local metadata heuristic with static policy guidance, not a live legal-policy feed or an AI assessment. Confirm intended use, affected people, human oversight and jurisdiction independently.'
    ].join('\n\n');
  }

  private renderAiActQueue(): void {
    const counts = this.domElement.querySelector<HTMLElement>('#nwAiActQueueCounts');
    const queue = this.domElement.querySelector<HTMLElement>('#nwAiActQueue');
    const filter = this.domElement.querySelector<HTMLSelectElement>('#nwAiActQueueFilter');
    const batchButton = this.domElement.querySelector<HTMLButtonElement>('#nwAiActGenerateBatch');
    if (!counts || !queue || !filter || !batchButton) {
      return;
    }
    const statuses = this.aiActRecords.map(record => this.getAiSuggestionStatus(record));
    const countBy = (status: string): number => statuses.filter(candidate => candidate === status).length;
    const chips = ['No suggestion', 'Suggested – awaiting review', 'Confirmed by a person', 'Rejected', 'Not enough information', 'Re-suggest needed']
      .map(status => `${status}: ${countBy(status).toLocaleString()}`);
    counts.textContent = `${this.aiActRecords.length.toLocaleString()} agents · ${chips.join(' · ')}`;
    const available = this.aiActRecords.filter(record => {
      const status = this.getAiSuggestionStatus(record);
      return status === 'No suggestion' || status === 'Re-suggest needed';
    }).length;
    batchButton.disabled = available === 0;
    batchButton.title = available
      ? `${Math.min(100, available)} eligible agent(s) in the next batch`
      : 'There are no new or changed agents awaiting a suggestion.';
    const filterValue = filter.value;
    const records = this.aiActRecords
      .map((record, index) => ({ record, index, status: this.getAiSuggestionStatus(record) }))
      .filter(entry => filterValue === 'All' || entry.status === filterValue);
    const start = this.aiActQueuePageNumber * 100;
    const visible = records.slice(start, start + 100);
    const table = document.createElement('table');
    table.style.cssText = 'border-collapse:collapse;width:100%;min-width:780px;font:13px "Segoe UI",Arial,sans-serif';
    const header = document.createElement('tr');
    ['Agent', 'Agent ID', 'Suggested category', 'Confidence', 'Status', ''].forEach(text => {
      const cell = document.createElement('th');
      cell.textContent = text;
      cell.style.cssText = 'padding:9px;text-align:left;background:#F7F3FB;color:#3C1053;border-bottom:1px solid #D9CBE2';
      header.appendChild(cell);
    });
    const thead = document.createElement('thead');
    thead.appendChild(header);
    table.appendChild(thead);
    const body = document.createElement('tbody');
    visible.forEach(({ record, index, status }) => {
      const item = this.aiActItems.get(record.AgentId);
      const row = document.createElement('tr');
      [
        record.Agent,
        record.AgentId,
        String(item?.AISuggestedCategory || '—'),
        String(item?.AISuggestionConfidence || '—'),
        status
      ].forEach(text => {
        const cell = document.createElement('td');
        cell.textContent = text;
        cell.style.cssText = 'padding:8px;border-bottom:1px solid #E7DEF0;vertical-align:top';
        row.appendChild(cell);
      });
      const actionCell = document.createElement('td');
      const open = document.createElement('button');
      open.type = 'button';
      open.dataset.aiActOpen = String(index);
      open.textContent = 'Review';
      open.title = 'Open a separate review window. Suggestions are metadata prompts, not legal classifications. A person chooses the official category and attests to the decision.';
      open.style.cssText = `${SECONDARY_BUTTON}padding:6px 12px`;
      actionCell.appendChild(open);
      const info = document.createElement('span');
      info.textContent = ' i ';
      info.tabIndex = 0;
      info.setAttribute('role', 'note');
      info.setAttribute('aria-label', open.title);
      info.title = open.title;
      info.style.cssText = 'display:inline-block;margin-left:6px;border:1px solid #5A287D;border-radius:50%;padding:0 5px;cursor:help;color:#5A287D';
      actionCell.appendChild(info);
      row.appendChild(actionCell);
      body.appendChild(row);
    });
    table.appendChild(body);
    const controls = document.createElement('div');
    controls.style.cssText = 'display:flex;align-items:center;gap:8px;margin-top:8px';
    const previous = document.createElement('button');
    previous.type = 'button';
    previous.dataset.aiActPage = '-1';
    previous.textContent = 'Previous';
    previous.disabled = this.aiActQueuePageNumber === 0;
    previous.style.cssText = SECONDARY_BUTTON;
    const next = document.createElement('button');
    next.type = 'button';
    next.dataset.aiActPage = '1';
    next.textContent = 'Next';
    next.disabled = start + 100 >= records.length;
    next.style.cssText = SECONDARY_BUTTON;
    const pageLabel = document.createElement('span');
    pageLabel.textContent = records.length
      ? `Showing ${start + 1}–${Math.min(start + 100, records.length)} of ${records.length.toLocaleString()}`
      : 'No agents match this queue filter.';
    controls.append(previous, next, pageLabel);
    queue.replaceChildren(table, controls);
  }

  private async generateAiActSuggestionBatch(): Promise<void> {
    const list = this.aiActRegisterList;
    if (!list) {
      throw new Error('The Governance Register is not loaded.');
    }
    const candidates = this.aiActRecords.filter(record => {
      const status = this.getAiSuggestionStatus(record);
      return status === 'No suggestion' || status === 'Re-suggest needed';
    }).slice(0, 100);
    if (!candidates.length) {
      this.renderAiActQueue();
      return;
    }
    const button = this.domElement.querySelector<HTMLButtonElement>('#nwAiActGenerateBatch');
    if (button) {
      button.disabled = true;
      button.textContent = 'Generating…';
    }
    try {
      let completed = 0;
      await this.runPool(candidates, async record => {
        const item = this.aiActItems.get(record.AgentId);
        if (!item) {
          throw new Error(`No Governance Register item was found for "${record.Agent}". Sync the dashboard before generating suggestions.`);
        }
        const suggestion = this.aiSuggestionForRecord(record);
        await this.saveItem(list, {
          AISuggestedCategory: suggestion.category,
          AISuggestionConfidence: suggestion.confidence,
          AISuggestionStatus: suggestion.status,
          AISuggestionRationale: suggestion.rationale,
          AISuggestionInputs: suggestion.inputs,
          AISuggestionMethod: 'Rules v2 — metadata cues plus EU regulation / UK policy category guidance; no AI service.',
          AISuggestionGeneratedOn: new Date().toISOString(),
          AISuggestionSourceHash: suggestion.sourceHash
        }, item.Id);
        Object.assign(item, {
          AISuggestedCategory: suggestion.category,
          AISuggestionConfidence: suggestion.confidence,
          AISuggestionStatus: suggestion.status,
          AISuggestionRationale: suggestion.rationale,
          AISuggestionInputs: suggestion.inputs,
          AISuggestionMethod: 'Rules v2 — metadata cues plus EU regulation / UK policy category guidance; no AI service.',
          AISuggestionGeneratedOn: new Date().toISOString(),
          AISuggestionSourceHash: suggestion.sourceHash
        });
        completed++;
        if (completed % 10 === 0 || completed === candidates.length) {
          this.setFeatureModalStatus('#nwAiActStatus', `Generated ${completed} of ${candidates.length} suggestions…`);
        }
      }, () => undefined);
      this.renderAiActQueue();
      this.setFeatureModalStatus('#nwAiActStatus', `${completed} suggestion(s) saved to the queue. Review them before confirming or rejecting any result.`);
    } finally {
      if (button) {
        button.textContent = 'Generate next 100 suggestions';
      }
      this.renderAiActQueue();
    }
  }

  private async loadAiActAgent(index: number): Promise<void> {
    const loadVersion = ++this.aiActLoadVersion;
    const record = this.aiActRecords[index];
    if (!record) {
      throw new Error('Select an agent from the matching results.');
    }
    this.setFeatureModalStatus('#nwAiActStatus', `Loading the saved checklist for ${record.Agent}…`);
    const list = await this.resolveList('register');
    const requiredFields = [
      'AgentId', 'DeploymentJurisdictions',
      'AgentDescription', 'Platform', 'AISuggestedCategory', 'AISuggestionConfidence', 'AISuggestionStatus',
      'AISuggestionRationale', 'AISuggestionInputs', 'AISuggestionMethod', 'AISuggestionGeneratedOn',
      'AISuggestionSourceHash', 'EUAIActCategory', 'EUAIActRationale', 'EUAIActReviewStatus',
      'EUAIActReviewedBy', 'EUAIActReviewedOn', 'EUAIActCategoryConfirmedBy', 'EUAIActCategoryConfirmedOn',
      'EUAIActReviewerAttested', 'EUAIActReviewDecision'
    ];
    const missing = requiredFields.filter(name => !list.fields[name]);
    if (missing.length) {
      throw new Error(`The Governance Register is missing screening fields (${missing.join(', ')}). A site owner must run Set up lists & folders first.`);
    }
    const agentId = list.fields.AgentId;
    if (!agentId) {
      throw new Error('The Agent ID field is not available in the Governance Register.');
    }
    const selectFields = requiredFields.map(name => list.fields[name].entityName);
    const params = new URLSearchParams({
      '$select': `Id,${selectFields.join(',')}`,
      '$filter': `${agentId.entityName} eq '${record.AgentId.replace(/'/g, "''")}'`,
      '$top': '2'
    });
    const response = await this.spGet(`${this.listEndpoint(list.title)}/items?${params.toString()}`);
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(`Could not load this agent's saved review (${response.status}): ${detail.slice(0, 400)}`);
    }
    const result = await response.json() as { value?: ListItem[] };
    const items = result.value || [];
    if (loadVersion !== this.aiActLoadVersion || !this.aiActReviewWindow || this.aiActReviewWindow.closed) {
      return;
    }
    if (items.length !== 1) {
      throw new Error(items.length
        ? `More than one register record uses Agent ID "${record.AgentId}". Resolve the duplicate before screening.`
        : `No register item was found for "${record.Agent}". Sync the dashboard to the Governance Register first.`);
    }
    this.selectedAiActRecord = record;
    this.selectedAiActList = list;
    this.selectedAiActItemId = items[0].Id;
    const saved: ListItem = { Id: items[0].Id };
    requiredFields.forEach(name => { saved[name] = items[0][list.fields[name].entityName]; });
    this.aiActItems.set(record.AgentId, saved);
    this.populateAiActForm(record, list, items[0]);
  }

  private populateAiActForm(record: RegisterRecord, list: ResolvedList, item: ListItem): void {
    const value = (name: string): string => {
      const field = list.fields[name];
      const raw = field ? item[field.entityName] : '';
      return raw === null || raw === undefined ? '' : String(raw);
    };
    const savedSuggestion = this.aiActItems.get(record.AgentId);
    const generatedSuggestion = this.aiSuggestionForRecord(record);
    const inputValues: Record<string, string> = {
      '#nwAiActJurisdictions': value('DeploymentJurisdictions'),
      '#nwAiActSuggestedCategory': String(savedSuggestion?.AISuggestedCategory || generatedSuggestion.category),
      '#nwAiActSuggestionConfidence': String(savedSuggestion?.AISuggestionConfidence || generatedSuggestion.confidence),
      '#nwAiActSuggestionRationale': String(savedSuggestion?.AISuggestionRationale || generatedSuggestion.rationale) +
        (savedSuggestion?.AISuggestionRationale && String(savedSuggestion.AISuggestionMethod || '').indexOf('Rules v2') !== 0
          ? '\n\n' + this.aiActPolicyGuidance() : ''),
      '#nwAiActOfficialCategory': value('EUAIActCategory') || 'Not assessed'
    };
    const jurisdictionInput = this.aiActRoot.querySelector<HTMLSelectElement>('#nwAiActJurisdictions');
    if (jurisdictionInput) {
      Array.from(jurisdictionInput.options).filter(option => option.dataset.savedJurisdiction === 'true').forEach(option => option.remove());
      const savedJurisdiction = value('DeploymentJurisdictions');
      if (savedJurisdiction && !Array.from(jurisdictionInput.options).some(option => option.value === savedJurisdiction)) {
        const option = jurisdictionInput.ownerDocument.createElement('option');
        option.value = savedJurisdiction;
        option.textContent = `${savedJurisdiction} (saved value)`;
        option.dataset.savedJurisdiction = 'true';
        jurisdictionInput.appendChild(option);
      }
    }
    Object.keys(inputValues).forEach(selector => {
      const element = this.aiActRoot.querySelector<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement>(selector);
      if (element) {
        element.value = inputValues[selector];
      }
    });
    const title = this.aiActRoot.querySelector<HTMLElement>('#nwAiActAgentName');
    const form = this.aiActRoot.querySelector<HTMLElement>('#nwAiActForm');
    const save = this.aiActRoot.querySelector<HTMLButtonElement>('#nwAiActSave');
    if (title) {
      title.textContent = `${record.Agent} · ${record.AgentId}`;
    }
    if (form) {
      form.hidden = false;
    }
    if (save) {
      save.disabled = false;
    }
    const suggestionStatus = this.getAiSuggestionStatus(record);
    const hasPendingSuggestion = suggestionStatus === 'Suggested – awaiting review' || suggestionStatus === 'Not enough information';
    const confirmButton = this.aiActRoot.querySelector<HTMLButtonElement>('#nwAiActConfirm');
    const rejectButton = this.aiActRoot.querySelector<HTMLButtonElement>('#nwAiActReject');
    if (confirmButton) {
      confirmButton.disabled = !hasPendingSuggestion;
    }
    if (rejectButton) {
      rejectButton.disabled = !hasPendingSuggestion;
    }
    const attestation = this.aiActRoot.querySelector<HTMLInputElement>('#nwAiActReviewerAttestation');
    if (attestation) { attestation.checked = false; }
    this.showAiActLastReview(
      value('EUAIActReviewedBy'),
      value('EUAIActReviewedOn'),
      value('EUAIActReviewDecision'),
      value('EUAIActReviewerAttested') === 'true',
      value('EUAIActCategoryConfirmedBy'),
      value('EUAIActCategoryConfirmedOn')
    );
    this.updateAiActSuggestions();
    this.setFeatureModalStatus('#nwAiActStatus', suggestionStatus === 'Re-suggest needed'
      ? 'This suggestion is stale. Close this window and regenerate it before accepting or rejecting.'
      : 'Review the policy guidance, choose the official category, and confirm the reviewer attestation before accepting or rejecting.');
  }

  private updateAiActSuggestions(): void {
    const record = this.selectedAiActRecord;
    const container = this.aiActRoot.querySelector<HTMLElement>('#nwAiActSuggestions');
    if (!record || !container) {
      return;
    }
    container.textContent = `Agent description: ${record.AgentDescription || 'Not exported'}. ` +
      'Confirm actual intended use and supporting evidence with the owner. The guidance below is advisory; your official category selection is saved only when you accept the reviewed category.';
  }

  private async saveAiActChecklist(): Promise<void> {
    const record = this.selectedAiActRecord;
    const list = this.selectedAiActList;
    const itemId = this.selectedAiActItemId;
    const save = this.aiActRoot.querySelector<HTMLButtonElement>('#nwAiActSave');
    if (!record || !list || !itemId || !save) {
      throw new Error('Select an agent and load its register record before saving.');
    }
    if (this.aiActSaving) { throw new Error('A review save is already in progress.'); }
    const jurisdictions = this.aiActRoot.querySelector<HTMLSelectElement>('#nwAiActJurisdictions')?.value || '';
    if (!jurisdictions) { throw new Error('Choose a deployment jurisdiction first.'); }
    this.aiActSaving = true;
    save.disabled = true;
    save.textContent = 'Saving…';
    this.setFeatureModalStatus('#nwAiActStatus', `Saving jurisdiction for ${record.Agent}…`);
    try {
      await this.saveItem(list, { DeploymentJurisdictions: jurisdictions }, itemId);
      this.setFeatureModalStatus('#nwAiActStatus', `Jurisdiction saved for ${record.Agent}. This does not attest or complete the EU AI Act review.`);
    } finally {
      this.aiActSaving = false;
      save.disabled = false;
      save.textContent = 'Save jurisdiction';
    }
  }

  private async saveAiActReviewDecision(confirm: boolean): Promise<void> {
    const record = this.selectedAiActRecord;
    const list = this.selectedAiActList;
    const itemId = this.selectedAiActItemId;
    if (!record || !list || !itemId) {
      throw new Error('Select an agent and load its register record before reviewing a suggestion.');
    }
    if (this.aiActSaving) { throw new Error('A review save is already in progress.'); }
    if (!this.aiActRoot.querySelector<HTMLInputElement>('#nwAiActReviewerAttestation')?.checked) {
      throw new Error('Confirm the reviewer attestation before accepting or rejecting.');
    }
    const status = this.getAiSuggestionStatus(record);
    if (status !== 'Suggested – awaiting review' && status !== 'Not enough information') {
      throw new Error('Generate a current suggestion before reviewing it.');
    }
    const reviewer = this.context.pageContext.user.email || this.context.pageContext.user.loginName;
    if (!reviewer) { throw new Error('The signed-in account has no email or login name to record as reviewer.'); }
    const reviewedOn = new Date().toISOString();
    const jurisdictions = this.aiActRoot.querySelector<HTMLSelectElement>('#nwAiActJurisdictions')?.value || '';
    if (!jurisdictions) { throw new Error('Choose a deployment jurisdiction first.'); }
    const values: Record<string, FieldValue> = {
      AISuggestionStatus: confirm ? 'Confirmed by a person' : 'Rejected',
      DeploymentJurisdictions: jurisdictions,
      EUAIActReviewerAttested: true,
      EUAIActReviewDecision: confirm ? 'Accepted reviewed category' : 'Rejected suggestion',
      EUAIActReviewedBy: reviewer,
      EUAIActReviewedOn: reviewedOn
    };
    if (confirm) {
      const officialCategory = this.aiActRoot.querySelector<HTMLSelectElement>('#nwAiActOfficialCategory')?.value || '';
      if (!officialCategory || ['Not assessed', 'Not classified'].indexOf(officialCategory) >= 0) {
        throw new Error('Choose an official human-reviewed category, or Other / needs review if evidence is insufficient.');
      }
      values.EUAIActCategory = officialCategory;
      values.EUAIActReviewStatus = 'In progress';
      values.EUAIActCategoryConfirmedBy = reviewer;
      values.EUAIActCategoryConfirmedOn = reviewedOn;
    }
    const action = confirm ? 'Confirming suggestion and updating the official assessment…' : 'Rejecting suggestion…';
    this.setFeatureModalStatus('#nwAiActStatus', action);
    this.aiActSaving = true;
    try {
      await this.saveItem(list, values, itemId);
      const item = this.aiActItems.get(record.AgentId);
      if (item) { Object.assign(item, values); }
    } finally {
      this.aiActSaving = false;
    }
    this.renderAiActQueue();
    this.aiActRoot.querySelector<HTMLButtonElement>('#nwAiActConfirm')?.setAttribute('disabled', 'true');
    this.aiActRoot.querySelector<HTMLButtonElement>('#nwAiActReject')?.setAttribute('disabled', 'true');
    this.showAiActLastReview(
      reviewer,
      reviewedOn,
      String(values.EUAIActReviewDecision),
      true,
      confirm ? reviewer : '',
      confirm ? reviewedOn : ''
    );
    this.setFeatureModalStatus('#nwAiActStatus', confirm
      ? `Human-reviewed category saved for ${record.Agent}, with reviewer attestation and date/time. Existing official rationale was preserved.`
      : `Suggestion rejected for ${record.Agent}. Reviewer attestation and date/time saved; the existing official category and rationale were preserved.`);
  }

  private closeFeatureModal(selector: string): void {
    const modal = this.domElement.querySelector<HTMLElement>(selector);
    if (modal) {
      modal.style.display = 'none';
    }
  }

  private get aiActRoot(): Document | HTMLElement {
    return this.aiActReviewWindow && !this.aiActReviewWindow.closed
      ? this.aiActReviewWindow.document : this.domElement;
  }

  private openAiActReviewWindow(): void {
    this.closeAiActReviewWindow();
    const form = this.domElement.querySelector<HTMLElement>('#nwAiActForm');
    const footer = this.domElement.querySelector<HTMLElement>('#nwAiActCancel')?.parentElement;
    const status = this.domElement.querySelector<HTMLElement>('#nwAiActStatus');
    if (!form || !footer || !status) { throw new Error('The review form could not be opened. Reload the page.'); }
    const popup = window.open('', '_blank', 'popup,width=1100,height=900,resizable=yes,scrollbars=yes');
    if (!popup) { throw new Error('The browser blocked the review window. Allow pop-ups for this SharePoint site and click Review again.'); }
    this.aiActReviewWindow = popup;
    const nodes = [form, footer, status];
    const anchors = nodes.map(node => {
      const anchor = document.createComment('EU AI Act review window');
      node.parentNode?.insertBefore(anchor, node);
      return anchor;
    });
    let restored = false;
    const restore = (): void => {
      if (restored) { return; }
      restored = true;
      nodes.forEach((node, index) => {
        anchors[index].parentNode?.replaceChild(node, anchors[index]);
      });
      form.hidden = true;
      this.restoreAiActReview = undefined;
      this.aiActReviewWindow = undefined;
      this.selectedAiActRecord = undefined;
      this.selectedAiActList = undefined;
      this.selectedAiActItemId = undefined;
      this.aiActLoadVersion++;
    };
    this.restoreAiActReview = restore;
    popup.addEventListener('beforeunload', restore, { once: true });
    const doc = popup.document;
    doc.title = 'NatWest - EU AI Act human review';
    const main = doc.createElement('main');
    main.style.cssText = 'max-width:1040px;margin:0 auto;padding:24px;color:#3C1053;font:14px "Segoe UI",Arial,sans-serif;line-height:1.5';
    const heading = doc.createElement('h1');
    heading.textContent = 'EU AI Act suggestion - human review';
    heading.style.cssText = 'font-size:23px;border-bottom:3px solid #5A287D;padding-bottom:10px';
    main.appendChild(heading);
    const sources = this.domElement.querySelector<HTMLElement>('[aria-label="Official policy sources"]');
    if (sources) { main.appendChild(sources.cloneNode(true)); }
    main.appendChild(status);
    main.appendChild(form);
    main.appendChild(footer);
    doc.body.replaceChildren(main);
    doc.body.style.margin = '0';
    form.hidden = true;
    ['#nwAiActSave', '#nwAiActConfirm', '#nwAiActReject'].forEach(selector =>
      doc.querySelector<HTMLButtonElement>(selector)?.setAttribute('disabled', 'true'));
    popup.focus();
  }

  private closeAiActReviewWindow(): void {
    const popup = this.aiActReviewWindow;
    if (popup) {
      this.restoreAiActReview?.();
      if (!popup.closed) { popup.close(); }
    }
  }

  private showAiActLastReview(
    reviewer: string,
    reviewedOn: string,
    decision: string,
    attested: boolean,
    confirmedBy: string,
    confirmedOn: string
  ): void {
    const element = this.aiActRoot.querySelector<HTMLElement>('#nwAiActLastReview');
    if (element) {
      if (!reviewer) {
        element.textContent = 'No human review recorded yet.';
        return;
      }
      const reviewedText = reviewedOn ? new Date(reviewedOn).toLocaleString('en-GB') : 'date not recorded';
      const confirmedText = confirmedBy
        ? ` · Category confirmed by: ${confirmedBy}${confirmedOn ? ` · ${new Date(confirmedOn).toLocaleString('en-GB')}` : ''}`
        : '';
      element.textContent = `Latest review: ${decision || 'Previously recorded'} · ${reviewer} · ${reviewedText} · EU AI Act reviewer attestation: ${attested ? 'recorded' : 'not recorded'}${confirmedText}`;
    }
  }

  private async clearLegacyPerCheckIndexes(spec: ListSpec, list: ResolvedList): Promise<ResolvedList | undefined> {
    if (spec.key !== 'register' && spec.key !== 'actions') {
      return undefined;
    }
    let changed = false;
    const title = list.title;
    for (const name of LEGACY_PER_CHECK_FIELDS) {
      const field = list.fields[name];
      if (!field || !field.indexed) {
        continue;
      }
      const response = await this.spPost(
        `${this.listEndpoint(title)}/fields/getbyinternalnameortitle('${field.internalName}')`,
        {
          headers: {
            Accept: 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'X-HTTP-Method': 'MERGE',
            'IF-MATCH': '*'
          },
          body: JSON.stringify({ Indexed: false })
        }
      );
      if (!response.ok) {
        const detail = await response.text();
        throw new Error(`Could not remove the legacy index on "${name}" in "${title}" (${response.status}): ${detail.slice(0, 300)}`);
      }
      changed = true;
    }
    if (!changed) {
      return undefined;
    }
    return this.resolveList(spec.key);
  }

  private closeAiActModal(): void {
    this.closeAiActReviewWindow();
    this.closeFeatureModal('#nwAiActModal');
    this.selectedAiActRecord = undefined;
    this.selectedAiActList = undefined;
    this.selectedAiActItemId = undefined;
    this.domElement.querySelector<HTMLButtonElement>('#nwAiSuggestions')?.focus();
  }

  private setFeatureModalStatus(selector: string, message: string, isError: boolean = false): void {
    const status = (selector === '#nwAiActStatus' ? this.aiActRoot : this.domElement).querySelector<HTMLElement>(selector);
    if (status) {
      status.textContent = message;
      status.style.color = isError ? '#A8362A' : '#6B5C78';
    }
  }

  private async loadGovernanceList(key: GovernanceListKey): Promise<void> {
    this.governanceListKey = key;
    this.governanceList = undefined;
    this.governanceItems = [];
    this.governanceCountLoaded = false;
    this.selectedGovernanceItem = undefined;
    this.governanceSearchQuery = '';
    const searchInput = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceAgentSearch');
    if (searchInput) { searchInput.value = ''; }
    if (this.governanceSearchTimer !== undefined) {
      window.clearTimeout(this.governanceSearchTimer);
      this.governanceSearchTimer = undefined;
    }
    this.resetGovernancePaging();
    this.updateGovernanceTabs();
    const status = this.domElement.querySelector<HTMLElement>('#nwGovernanceStatus');
    if (status) {
      status.textContent = `Loading the ${key === 'register' ? 'governance register' : 'action tracker'} from SharePoint…`;
    }
    this.closeGovernanceEditor();

    const list = await this.resolveList(key);
    if (list.missing.some(missing => missing === 'the whole list')) {
      this.showSetupButton(true);
      throw new Error(`The SharePoint list "${list.title}" was not found. Use "Set up lists & folders" first.`);
    }
    this.governanceList = list;
    this.updateGovernanceDateFields();
    this.resetGovernancePaging();
    const missingFields = list.spec.columns.filter(column => !list.fields[column.name]).map(column => column.title);
    if (missingFields.length) {
      this.setGovernanceStatus(`Some schema fields are not present in "${list.title}" and will be shown as unavailable: ${missingFields.join(', ')}.`);
    }
    await this.loadGovernancePage();
    try {
      await this.loadGovernanceFilterOptions(list);
    } catch (error) {
      console.error('NW Agent Builder: could not load governance filter choices.', error);
      this.setGovernanceStatus(`Filter choices could not be loaded: ${this.errorMessage(error)}. The list is still available.`);
    }
  }

  private resetGovernancePaging(): void {
    this.governancePageNumber = 0;
    this.governancePageUrls = [this.buildGovernancePageUrl()];
  }

  private applyGovernanceSearch(query: string): void {
    if (this.governanceSearchTimer !== undefined) {
      window.clearTimeout(this.governanceSearchTimer);
      this.governanceSearchTimer = undefined;
    }
    const normalized = query.trim();
    this.governanceSearchQuery = normalized.length >= 2 ? normalized : '';
    this.governanceCountLoaded = false;
    this.governanceTotalCount = 0;
    this.resetGovernancePaging();
    this.loadGovernancePage().catch(error => this.showGovernanceError(error));
  }

  private updateGovernanceDateFields(): void {
    const select = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDateField');
    const list = this.governanceList;
    if (!select || !list) {
      return;
    }
    const previousValue = select.value;
    const dateColumns: Array<[string, string]> = this.governanceListKey === 'register'
      ? [['DateCreated', 'Created on'], ['LastModifiedOn', 'Last modified'], ['LastUsedOn', 'Last used']]
      : [['FirstDetected', 'First detected'], ['DueDate', 'Due date']];
    select.replaceChildren(new Option('Select a date type', ''));
    dateColumns.forEach(([name, label]) => {
      const schemaColumn = list.spec.columns.find(column => column.name === name);
      if (schemaColumn && list.fields[name]) {
        select.add(new Option(label, name));
      }
    });
    select.value = dateColumns.some(([name]) => name === previousValue && !!list.fields[name]) ? previousValue : '';
    select.disabled = dateColumns.every(([name]) => !list.fields[name]);
    select.title = select.disabled ? 'No date fields are available in this list.' : 'Choose the date column to filter.';
  }

  private async loadGovernanceFilterOptions(list: ResolvedList): Promise<void> {
    const cached = this.governanceFilterOptions[this.governanceListKey];
    if (cached) {
      this.populateGovernanceFilterOptions(cached);
      return;
    }

    const franchiseField = list.fields.Franchise;
    const agentNameField = list.fields.AgentName || list.fields.Title;
    const publisherTypeField = list.fields.PublisherType;
    const agentStatusField = list.fields.AgentStatus;
    const franchiseValues = new Map<string, string>();
    const agentNameValues = new Map<string, string>();
    const publisherTypeValues = new Map<string, string>();
    const agentStatusValues = new Map<string, string>();
    const fields = [franchiseField?.entityName, agentNameField?.entityName, publisherTypeField?.entityName, agentStatusField?.entityName]
      .filter((name): name is string => !!name);
    if (!fields.length) {
      throw new Error(`Neither franchise nor agent name fields are available in "${list.title}".`);
    }

    let url = `${this.listEndpoint(list.title)}/items?${new URLSearchParams({
      '$select': ['Id', ...fields].join(','),
      '$orderby': 'Id',
      '$top': String(GOVERNANCE_FILTER_OPTIONS_PAGE_SIZE)
    }).toString()}`;
    while (url) {
      const response = await this.spGet(url);
      if (!response.ok) {
        const detail = await response.text();
        throw new Error(`Could not read franchise and agent-name choices from "${list.title}" (${response.status}): ${detail.slice(0, 250)}`);
      }
      const page = await response.json();
      const items = (page.value || []) as Array<Record<string, unknown>>;
      items.forEach(item => {
        if (franchiseField) {
          const value = String(item[franchiseField.entityName] || '').trim();
          if (value) {
            franchiseValues.set(value.toLocaleLowerCase(), value);
          }
        }
        if (agentNameField) {
          const value = String(item[agentNameField.entityName] || '').trim();
          if (value) {
            agentNameValues.set(value.toLocaleLowerCase(), value);
          }
        }
        if (publisherTypeField) {
          const value = String(item[publisherTypeField.entityName] || '').trim();
          if (value) {
            publisherTypeValues.set(value.toLocaleLowerCase(), value);
          }
        }
        if (agentStatusField) {
          const value = String(item[agentStatusField.entityName] || '').trim();
          if (value) {
            agentStatusValues.set(value.toLocaleLowerCase(), value);
          }
        }
      });
      const next = page['@odata.nextLink'] || page['odata.nextLink'];
      url = typeof next === 'string' ? next : '';
    }

    const options: GovernanceFilterOptions = {
      franchises: Array.from(franchiseValues.values()).sort((a, b) => a.localeCompare(b)),
      agentNames: Array.from(agentNameValues.values()).sort((a, b) => a.localeCompare(b)),
      publisherTypes: Array.from(publisherTypeValues.values()).sort((a, b) => a.localeCompare(b)),
      agentStatuses: Array.from(agentStatusValues.values()).sort((a, b) => a.localeCompare(b))
    };
    this.governanceFilterOptions[this.governanceListKey] = options;
    this.populateGovernanceFilterOptions(options);
  }

  private populateGovernanceFilterOptions(options: GovernanceFilterOptions): void {
    const franchise = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceFranchise');
    const publisherType = this.domElement.querySelector<HTMLSelectElement>('#nwGovernancePublisherType');
    const agentStatus = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceAgentStatus');
    const agentNameOptions = this.domElement.querySelector<HTMLDataListElement>('#nwGovernanceAgentNameOptions');
    const agentName = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceAgentName');
    if (franchise) {
      const selected = franchise.value;
      franchise.replaceChildren(new Option('All franchises', ''));
      options.franchises.forEach(value => franchise.add(new Option(value, value)));
      franchise.value = options.franchises.indexOf(selected) >= 0 ? selected : '';
      franchise.disabled = options.franchises.length === 0;
      franchise.title = franchise.disabled ? 'No franchise values are available in this list.' : '';
    }
    if (publisherType) {
      const selected = publisherType.value;
      publisherType.replaceChildren(new Option('All publisher types', ''));
      options.publisherTypes.forEach(value => publisherType.add(new Option(value, value)));
      publisherType.value = options.publisherTypes.indexOf(selected) >= 0 ? selected : '';
      publisherType.disabled = options.publisherTypes.length === 0;
      publisherType.title = publisherType.disabled ? 'No publisher type values are available in this list.' : '';
    }
    if (agentStatus) {
      const selected = agentStatus.value;
      agentStatus.replaceChildren(new Option('All statuses', ''));
      const mergedStatuses = AGENT_STATUS_FILTER_OPTIONS
        .concat(options.agentStatuses.filter(value => AGENT_STATUS_FILTER_OPTIONS.indexOf(value) < 0));
      mergedStatuses.forEach(value => agentStatus.add(new Option(value, value)));
      agentStatus.value = mergedStatuses.indexOf(selected) >= 0 ? selected : '';
      agentStatus.disabled = mergedStatuses.length === 0;
      agentStatus.title = agentStatus.disabled ? 'No agent status values are available in this list.' : '';
    }
    if (agentNameOptions) {
      agentNameOptions.replaceChildren(...options.agentNames.map(value => new Option(value, value)));
    }
    if (agentName) {
      agentName.disabled = options.agentNames.length === 0;
      agentName.title = agentName.disabled ? 'No agent names are available in this list.' : '';
    }
  }

  private buildGovernancePageUrl(): string {
    const list = this.governanceList;
    if (!list) {
      return '';
    }
    const select: string[] = ['Id'];
    const expand: string[] = [];
    if (list.fields.Title) {
      select.push(list.fields.Title.entityName);
    }
    list.spec.columns.forEach(column => {
      const field = list.fields[column.name];
      if (!field) {
        return;
      }
      if (field.type === 'User') {
        select.push(`${field.entityName}/Id`, `${field.entityName}/Title`, `${field.entityName}/EMail`);
        expand.push(field.entityName);
      } else {
        select.push(field.entityName);
      }
    });
    const params = new URLSearchParams();
    params.set('$select', select.join(','));
    params.set('$orderby', 'Id');
    params.set('$top', String(GOVERNANCE_PAGE_SIZE));
    if (expand.length) {
      params.set('$expand', Array.from(new Set(expand)).join(','));
    }
    const filters: string[] = [];
    if (this.governanceSearchQuery) {
      const searchableFields = ['AgentId', 'OwnerUPN']
        .map(name => list.fields[name]?.entityName)
        .filter((name): name is string => !!name);
      if (!searchableFields.length) {
        throw new Error(`No searchable Agent ID or owner fields were found in "${list.title}".`);
      }
      const escapedQuery = this.governanceSearchQuery.replace(/'/g, "''");
      filters.push(`(${searchableFields.map(name => `startswith(${name},'${escapedQuery}')`).join(' or ')})`);
    }
    const franchise = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceFranchise')?.value.trim();
    if (franchise) {
      const field = list.fields.Franchise;
      if (!field) {
        throw new Error(`Franchise filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
      }
      filters.push(`${field.entityName} eq '${franchise.replace(/'/g, "''")}'`);
    }
    const publisherType = this.domElement.querySelector<HTMLSelectElement>('#nwGovernancePublisherType')?.value.trim();
    if (publisherType) {
      const field = list.fields.PublisherType;
      if (!field) {
        throw new Error(`Publisher type filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
      }
      filters.push(`${field.entityName} eq '${publisherType.replace(/'/g, "''")}'`);
    }
    const agentStatus = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceAgentStatus')?.value.trim();
    if (agentStatus) {
      const field = list.fields.AgentStatus;
      if (!field) {
        throw new Error(`Agent status filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
      }
      filters.push(`${field.entityName} eq '${agentStatus.replace(/'/g, "''")}'`);
    }
    const agentName = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceAgentName')?.value.trim();
    if (agentName) {
      const field = list.fields.AgentName || list.fields.Title;
      if (!field) {
        throw new Error(`Agent name filtering is not available in "${list.title}".`);
      }
      filters.push(`${field.entityName} eq '${agentName.replace(/'/g, "''")}'`);
    }
    const decision = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDecision')?.value;
    if (decision) {
      const field = list.fields.GovernanceDecision;
      if (!field) {
        throw new Error(`Governance decision filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
      }
      filters.push(`${field.entityName} eq '${decision.replace(/'/g, "''")}'`);
    }
    if (this.governanceListKey === 'register') {
      const issuesFilter = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceIssuesFilter')?.value;
      if (issuesFilter) {
        const field = list.fields.IssueCount;
        if (!field) {
          throw new Error(`Issues filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
        }
        filters.push(`${field.entityName} ${issuesFilter === 'positive' ? 'gt 0' : 'eq 0'}`);
      }
    } else {
      const check = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceChecksFilter')?.value;
      if (check) {
        const field = list.fields.CheckKey;
        if (!field) {
          throw new Error(`Checks filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
        }
        filters.push(`${field.entityName} eq '${check.replace(/'/g, "''")}'`);
      }
    }
    const needsAction = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceNeedsAction')?.value;
    if (needsAction) {
      const field = list.fields.NeedsAction;
      if (!field) {
        throw new Error(`Needs action filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
      }
      filters.push(`${field.entityName} eq ${needsAction}`);
    }
    const priority = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceHighestPriority')?.value;
    if (priority) {
      const field = list.fields.HighestPriority;
      if (!field) {
        throw new Error(`Priority filtering is not available in "${list.title}". Run Set up lists & folders to add the missing column.`);
      }
      filters.push(`${field.entityName} eq '${priority.replace(/'/g, "''")}'`);
    }
    const dateFieldKey = this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDateField')?.value;
    const dateFrom = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceDateFrom')?.value;
    const dateTo = this.domElement.querySelector<HTMLInputElement>('#nwGovernanceDateTo')?.value;
    if (dateFieldKey && (dateFrom || dateTo)) {
      const field = list.fields[dateFieldKey];
      if (!field) {
        throw new Error(`The selected date field is not available in "${list.title}".`);
      }
      if (dateFrom && dateTo && dateFrom > dateTo) {
        throw new Error('The date range is invalid: the From date must be on or before the To date.');
      }
      if (dateFrom) {
        filters.push(`${field.entityName} ge datetime'${dateFrom}T00:00:00Z'`);
      }
      if (dateTo) {
        const endDate = new Date(`${dateTo}T00:00:00Z`);
        endDate.setUTCDate(endDate.getUTCDate() + 1);
        filters.push(`${field.entityName} lt datetime'${endDate.toISOString().slice(0, 19)}Z'`);
      }
    }
    if (filters.length) {
      params.set('$filter', filters.join(' and '));
    }
    return `${this.listEndpoint(list.title)}/items?${params.toString()}`;
  }

  private async loadGovernancePage(): Promise<void> {
    const list = this.governanceList;
    if (!list) {
      return;
    }
    const loadVersion = ++this.governanceLoadVersion;
    const status = this.domElement.querySelector<HTMLElement>('#nwGovernanceStatus');
    const table = this.domElement.querySelector<HTMLElement>('#nwGovernanceTableWrap');
    if (status) {
      status.textContent = 'Loading SharePoint items…';
    }
    if (table) {
      table.textContent = 'Loading…';
    }

    if (!this.hasGovernanceFilters() && !this.governanceCountLoaded) {
      const countResponse = await this.spGet(`${this.listEndpoint(list.title)}?$select=ItemCount`);
      if (loadVersion !== this.governanceLoadVersion) {
        return;
      }
      if (!countResponse.ok) {
        throw new Error(`Could not read the item count for "${list.title}" (${countResponse.status}).`);
      }
      const countData = await countResponse.json();
      this.governanceTotalCount = Number(countData.ItemCount) || 0;
      this.governanceCountLoaded = true;
    }
    if (this.hasGovernanceFilters()) {
      this.governanceTotalCount = 0;
    }

    const url = this.governancePageUrls[this.governancePageNumber] || this.buildGovernancePageUrl();
    const response = await this.spGet(url);
    if (loadVersion !== this.governanceLoadVersion) {
      return;
    }
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(`Could not read "${list.title}" (${response.status}): ${detail.slice(0, 300)}`);
    }
    const page = await response.json();
    const rawItems = (page.value || []) as Array<Record<string, unknown>>;
    this.governanceItems = rawItems.map(raw => {
      const item: ListItem = { Id: Number(raw.Id) };
      if (list.fields.Title) {
        item.Title = raw[list.fields.Title.entityName];
      }
      list.spec.columns.forEach(column => {
        const field = list.fields[column.name];
        if (field) {
          item[column.name] = raw[field.entityName];
        }
      });
      return item;
    });
    const next = page['@odata.nextLink'] || page['odata.nextLink'];
    if (typeof next === 'string') {
      this.governancePageUrls[this.governancePageNumber + 1] = next;
    } else {
      this.governancePageUrls.length = this.governancePageNumber + 1;
    }

    this.renderGovernanceTable();
    const pageLabel = this.domElement.querySelector<HTMLElement>('#nwGovernancePage');
    if (pageLabel) {
      pageLabel.textContent = `Page ${this.governancePageNumber + 1} · ${this.governanceItems.length} shown · ` +
        (this.hasGovernanceFilters() ? ' matching filter results' : `${this.governanceTotalCount.toLocaleString()} total list items`);
    }
    const previous = this.domElement.querySelector<HTMLButtonElement>('#nwGovernancePrevious');
    const nextButton = this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceNext');
    if (previous) {
      previous.disabled = this.governancePageNumber === 0;
      previous.style.opacity = previous.disabled ? '0.55' : '1';
    }
    if (nextButton) {
      nextButton.disabled = !this.governancePageUrls[this.governancePageNumber + 1];
      nextButton.style.opacity = nextButton.disabled ? '0.55' : '1';
    }
    const searchNote = this.hasGovernanceFilters() ? ' Filters applied.' : '';
    this.setGovernanceStatus(`${list.title}: ${this.governanceItems.length ? 'items loaded.' : 'no items on this page.'}${searchNote}`);
  }

  private hasGovernanceFilters(): boolean {
    return !!(
      this.governanceSearchQuery ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceFranchise')?.value ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernancePublisherType')?.value ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceAgentStatus')?.value ||
      this.domElement.querySelector<HTMLInputElement>('#nwGovernanceAgentName')?.value.trim() ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDecision')?.value ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceDateField')?.value &&
        (this.domElement.querySelector<HTMLInputElement>('#nwGovernanceDateFrom')?.value ||
          this.domElement.querySelector<HTMLInputElement>('#nwGovernanceDateTo')?.value) ||
      this.governanceListKey === 'register' && this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceIssuesFilter')?.value ||
      this.governanceListKey === 'actions' && this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceChecksFilter')?.value ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceNeedsAction')?.value ||
      this.domElement.querySelector<HTMLSelectElement>('#nwGovernanceHighestPriority')?.value
    );
  }

  private updateGovernanceTabs(): void {
    const register = this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceRegisterTab');
    const actions = this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceActionsTab');
    const registerActive = this.governanceListKey === 'register';
    if (register) {
      register.setAttribute('aria-selected', String(registerActive));
      register.style.cssText = `${registerActive ? PRIMARY_BUTTON : SECONDARY_BUTTON}border-radius:8px 8px 0 0`;
    }
    if (actions) {
      actions.setAttribute('aria-selected', String(!registerActive));
      actions.style.cssText = `${!registerActive ? PRIMARY_BUTTON : SECONDARY_BUTTON}border-radius:8px 8px 0 0`;
    }
    const issuesFilter = this.domElement.querySelector<HTMLElement>('[data-governance-filter="issues"]');
    const checksFilter = this.domElement.querySelector<HTMLElement>('[data-governance-filter="checks"]');
    if (issuesFilter) {
      issuesFilter.style.display = registerActive ? 'flex' : 'none';
    }
    if (checksFilter) {
      checksFilter.style.display = registerActive ? 'none' : 'flex';
    }
  }

  private renderGovernanceTable(): void {
    const list = this.governanceList;
    const container = this.domElement.querySelector<HTMLElement>('#nwGovernanceTableWrap');
    if (!list || !container) {
      return;
    }
    const table = document.createElement('table');
    table.style.cssText = 'border-collapse:separate;border-spacing:0;min-width:100%;width:max-content;font:12px Arial,Helvetica,sans-serif;color:#3C1053';
    const head = document.createElement('thead');
    const headerRow = document.createElement('tr');
    const actionHeader = document.createElement('th');
    actionHeader.textContent = 'Record';
    this.styleGovernanceHeader(actionHeader);
    headerRow.appendChild(actionHeader);
    const titleHeader = document.createElement('th');
    titleHeader.textContent = list.spec.titleLabel;
    this.styleGovernanceHeader(titleHeader);
    headerRow.appendChild(titleHeader);
    list.spec.columns.filter(column => column.governanceVisible !== false).forEach(column => {
      const cell = document.createElement('th');
      cell.textContent = column.title;
      this.styleGovernanceHeader(cell);
      headerRow.appendChild(cell);
    });
    head.appendChild(headerRow);
    table.appendChild(head);

    const body = document.createElement('tbody');
    this.governanceItems.forEach(item => {
      const row = document.createElement('tr');
      const actionCell = document.createElement('td');
      actionCell.style.cssText = 'padding:6px;border-bottom:1px solid #E7DEF0;white-space:nowrap';
      const edit = document.createElement('button');
      edit.type = 'button';
      edit.dataset.governanceItem = String(item.Id);
      edit.textContent = 'View/Edit Register';
      edit.style.cssText = `${BUTTON}padding:5px 9px;background:#5A287D;color:#fff;border:1px solid #5A287D`;
      actionCell.appendChild(edit);
      row.appendChild(actionCell);
      const titleCell = document.createElement('td');
      this.setGovernanceCell(titleCell, item.Title, 'Title');
      row.appendChild(titleCell);
      list.spec.columns.filter(column => column.governanceVisible !== false).forEach(column => {
        const cell = document.createElement('td');
        this.setGovernanceCell(cell, item[column.name], column.name);
        row.appendChild(cell);
      });
      body.appendChild(row);
    });
    table.appendChild(body);
    container.replaceChildren(table);
  }

  private styleGovernanceHeader(cell: HTMLTableCellElement): void {
    cell.style.cssText = 'position:sticky;top:0;z-index:1;padding:9px 10px;text-align:left;white-space:nowrap;background:#F7F3FB;border-bottom:1px solid #D9CBE2;color:#3C1053;font-weight:700';
  }

  private setGovernanceCell(cell: HTMLTableCellElement, value: unknown, fieldName: string): void {
    const text = this.governanceDisplayValue(value, fieldName);
    cell.textContent = text;
    cell.title = text;
    cell.style.cssText = 'max-width:260px;min-width:115px;padding:7px 10px;border-bottom:1px solid #E7DEF0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis';
  }

  private governanceDisplayValue(value: unknown, fieldName: string): string {
    if (value === null || value === undefined || value === '') {
      return '—';
    }
    if (typeof value === 'object') {
      const person = value as { Title?: string; EMail?: string; Email?: string };
      if (person.Title || person.EMail || person.Email) {
        return [person.Title, person.EMail || person.Email].filter(Boolean).join(' · ');
      }
      return String((value as { results?: unknown[] }).results || '');
    }
    const column = this.governanceList?.spec.columns.filter(candidate => candidate.name === fieldName)[0];
    if (column?.type === 'Boolean') {
      return value === true || value === 1 || value === 'true' ? 'Yes' : 'No';
    }
    if (column?.type === 'DateTime' && typeof value === 'string') {
      const date = new Date(value);
      return isNaN(date.getTime()) ? value : date.toLocaleString();
    }
    return String(value);
  }

  private renderGovernanceEditor(): void {
    const list = this.governanceList;
    const item = this.selectedGovernanceItem;
    const editor = this.domElement.querySelector<HTMLElement>('#nwGovernanceEditor');
    const editorModal = this.domElement.querySelector<HTMLElement>('#nwGovernanceEditorModal');
    const editorTitle = this.domElement.querySelector<HTMLElement>('#nwGovernanceEditorTitle');
    if (!list || !item || !editor || !editorModal || !editorTitle) {
      return;
    }
    editor.replaceChildren();
    editor.style.display = 'block';
    editorModal.style.display = 'flex';
    editorTitle.textContent = `${list.spec.titleLabel}: ${this.governanceDisplayValue(item.Title, 'Title')}`;
    this.domElement.querySelector<HTMLButtonElement>('#nwGovernanceEditorClose')?.focus();
    const heading = document.createElement('h3');
    heading.textContent = `${list.spec.titleLabel}: ${this.governanceDisplayValue(item.Title, 'Title')}`;
    heading.style.cssText = 'margin:0 0 4px;color:#3C1053;font:600 16px Arial,Helvetica,sans-serif';
    editor.appendChild(heading);
    const note = document.createElement('p');
    note.textContent = `SharePoint item ${item.Id}. Update the available fields below and save your changes to SharePoint.`;
    note.style.cssText = 'margin:0 0 12px;color:#6B5C78';
    editor.appendChild(note);
    const form = document.createElement('form');
    form.style.cssText = 'display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:10px 14px';
    const titleWrap = document.createElement('label');
    titleWrap.style.cssText = 'display:flex;flex-direction:column;gap:4px;font-weight:600';
    titleWrap.textContent = list.spec.titleLabel;
    const titleValue = document.createElement('input');
    titleValue.type = 'text';
    titleValue.value = this.governanceDisplayValue(item.Title, 'Title');
    titleValue.readOnly = true;
    titleValue.style.cssText = 'box-sizing:border-box;width:100%;min-height:34px;padding:7px 8px;border:1px solid #E7DEF0;border-radius:4px;background:#F7F3FB;color:#3C1053;font:13px Arial,Helvetica,sans-serif';
    titleWrap.appendChild(titleValue);
    form.appendChild(titleWrap);

    let activeSection = '';
    list.spec.columns.filter(column => column.governanceVisible !== false).forEach(column => {
      if (column.section && column.section !== activeSection) {
        activeSection = column.section;
        const sectionHeading = document.createElement('h3');
        sectionHeading.textContent = column.section;
        sectionHeading.style.cssText = 'grid-column:1/-1;margin:16px 0 0;padding-bottom:7px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
        form.appendChild(sectionHeading);
      }
      const field = list.fields[column.name];
      const wrapper = document.createElement('label');
      wrapper.style.cssText = 'display:flex;flex-direction:column;gap:4px;font-weight:600';
      wrapper.textContent = column.title;
      if (field) {
        const input = this.createGovernanceInput(column, item[column.name]);
        const editable = column.owner === 'human';
        if (editable) {
          input.dataset.governanceField = column.name;
          if (column.name === 'Reviewer' || column.name === 'SignedOffBy') {
            (input as HTMLInputElement).placeholder = "Enter the person's email or UPN";
          }
          if (column.name === 'ReviewStatus' && input instanceof HTMLSelectElement) {
            input.addEventListener('change', () => {
              const status = input.value;
              const currentUser = this.context.pageContext.user;
              const currentUpn = currentUser.email || currentUser.loginName || '';
              const today = new Date();
              const pad = (part: number): string => part < 10 ? `0${part}` : String(part);
              const dateValue = `${today.getFullYear()}-${pad(today.getMonth() + 1)}-${pad(today.getDate())}`;
              const fillIfEmpty = (fieldName: string, value: string): void => {
                const target = form.querySelector<HTMLInputElement>(`[data-governance-field="${fieldName}"]`);
                if (target && !target.value && value) {
                  target.value = value;
                }
              };
              if (status === 'Reviewed') {
                fillIfEmpty('Reviewer', currentUpn);
                fillIfEmpty('ReviewDate', dateValue);
              }
              if (status === 'Signed off') {
                fillIfEmpty('SignedOffBy', currentUpn);
                fillIfEmpty('SignOffDate', dateValue);
              }
            });
          }
        } else if (input instanceof HTMLSelectElement || input instanceof HTMLInputElement && (input.type === 'date' || input.type === 'datetime-local')) {
          input.disabled = true;
        } else {
          input.readOnly = true;
        }
        input.style.backgroundColor = editable ? '#fff' : '#F7F3FB';
        input.style.borderColor = editable ? '#C9BBD4' : '#E7DEF0';
        wrapper.appendChild(input);
      } else {
        const value = document.createElement('span');
        value.textContent = 'Column not found in this list';
        value.style.cssText = 'font-weight:400;padding:7px 8px;min-height:34px;background:#F7F3FB;border:1px solid #E7DEF0;border-radius:4px;overflow-wrap:anywhere';
        wrapper.appendChild(value);
      }
      form.appendChild(wrapper);
    });

    const actions = document.createElement('div');
    actions.style.cssText = 'grid-column:1/-1;display:flex;align-items:center;gap:8px;margin-top:8px;padding:12px 0;position:sticky;bottom:-20px;background:#FBF9FC;border-top:1px solid #E7DEF0';
    const save = document.createElement('button');
    save.type = 'submit';
    save.textContent = 'Save changes to SharePoint';
    save.style.cssText = PRIMARY_BUTTON;
    const cancel = document.createElement('button');
    cancel.type = 'button';
    cancel.textContent = 'Back to list';
    cancel.style.cssText = SECONDARY_BUTTON;
    cancel.addEventListener('click', () => this.closeGovernanceEditor());
    actions.append(save, cancel);
    form.appendChild(actions);
    form.addEventListener('submit', event => {
      event.preventDefault();
      this.saveGovernanceEditor(form, save).catch(error => {
        this.showGovernanceError(error);
        save.disabled = false;
        save.textContent = 'Save changes to SharePoint';
      });
    });
    editor.appendChild(form);
  }

  private createGovernanceInput(column: ColumnSpec, rawValue: unknown): HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement {
    const value = column.type === 'User' && rawValue && typeof rawValue === 'object'
      ? String((rawValue as { EMail?: string; Email?: string }).EMail || (rawValue as { Email?: string }).Email || '')
      : rawValue === null || rawValue === undefined ? '' : String(rawValue);
    let input: HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement;
    if (column.type === 'Choice' || column.type === 'Boolean' || column.editorChoices?.length) {
      const select = document.createElement('select');
      const choices = column.type === 'Boolean' ? ['true', 'false'] : column.editorChoices || column.choices || [];
      if (column.type !== 'Boolean') {
        const empty = document.createElement('option');
        empty.value = '';
        empty.textContent = 'Select…';
        select.appendChild(empty);
      }
      if (value && choices.indexOf(value) < 0) {
        select.add(new Option(`Current value: ${value}`, value));
      }
      choices.forEach(choice => {
        const option = document.createElement('option');
        option.value = choice;
        option.textContent = column.type === 'Boolean' ? (choice === 'true' ? 'Yes' : 'No') : choice;
        select.appendChild(option);
      });
      const booleanValue = rawValue === true || rawValue === 1 || rawValue === 'true';
      select.value = column.type === 'Boolean' && rawValue !== null && rawValue !== undefined
        ? String(booleanValue)
        : value || column.default || '';
      input = select;
    } else if (column.type === 'Note') {
      const textarea = document.createElement('textarea');
      textarea.rows = 3;
      textarea.value = value;
      input = textarea;
    } else {
      const element = document.createElement('input');
      if (column.type === 'DateTime') {
        element.type = column.dateOnly ? 'date' : 'datetime-local';
        const date = new Date(value);
        if (value && !isNaN(date.getTime())) {
          if (column.dateOnly) {
            element.value = value.slice(0, 10);
          } else {
            const pad = (part: number): string => part < 10 ? `0${part}` : String(part);
            element.value = `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}`;
          }
        }
      } else if (column.type === 'Number') {
        element.type = 'number';
        element.step = 'any';
        element.value = value;
      } else {
        element.type = column.type === 'User' ? 'email' : 'text';
        element.value = value;
      }
      input = element;
    }
    input.style.cssText = 'box-sizing:border-box;width:100%;min-height:34px;padding:7px 8px;border:1px solid #C9BBD4;border-radius:4px;color:#3C1053;font:13px Arial,Helvetica,sans-serif';
    return input;
  }

  private async saveGovernanceEditor(form: HTMLFormElement, button: HTMLButtonElement): Promise<void> {
    const list = this.governanceList;
    const item = this.selectedGovernanceItem;
    if (!list || !item) {
      throw new Error('Select a SharePoint item before saving.');
    }
    const status = this.domElement.querySelector<HTMLElement>('#nwGovernanceStatus');
    const values: Record<string, string> = {};
    form.querySelectorAll<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement>('[data-governance-field]').forEach(input => {
      if (input.dataset.governanceField) {
        values[input.dataset.governanceField] = input.value;
      }
    });
    const reviewStatus = values.ReviewStatus || '';
    const reviewer = (values.Reviewer || '').trim();
    const signedOffBy = (values.SignedOffBy || '').trim();
    const looksLikeUpn = (value: string): boolean => /^[^\s@]+@[^\s@]+$/.test(value) || /^[^\\\s]+\\[^\\\s]+$/.test(value);
    if (reviewStatus === 'Reviewed' || reviewStatus === 'Signed off') {
      if (!reviewer || !looksLikeUpn(reviewer)) {
        throw new Error('Enter the reviewer’s email address or UPN before marking the record Reviewed or Signed off.');
      }
      if (!values.ReviewDate) {
        throw new Error('Enter a review date before marking the record Reviewed or Signed off.');
      }
    }
    if (reviewStatus === 'Signed off') {
      if (!signedOffBy || !looksLikeUpn(signedOffBy)) {
        throw new Error('Enter the signatory’s email address or UPN before signing off.');
      }
      if (!values.SignOffDate) {
        throw new Error('Enter a sign-off date before signing off.');
      }
      if (reviewer.toLocaleLowerCase() === signedOffBy.toLocaleLowerCase()) {
        throw new Error('The signatory must be a different person from the reviewer.');
      }
    }
    button.disabled = true;
    button.textContent = 'Saving…';
    if (status) {
      status.textContent = 'Saving the human-owned fields to SharePoint…';
    }
    const body: Record<string, unknown> = {};
    for (const column of list.spec.columns.filter(candidate => candidate.owner === 'human')) {
      const field = list.fields[column.name];
      if (!field || !Object.prototype.hasOwnProperty.call(values, column.name)) {
        continue;
      }
      const value = values[column.name];
      if (column.type === 'User') {
        body[`${field.internalName}Id`] = value ? await this.ensureGovernanceUser(value) : null;
      } else if (column.type === 'DateTime' && value && column.dateOnly) {
        body[field.entityName] = `${value}T00:00:00Z`;
      } else if (column.type === 'DateTime' && value) {
        const date = new Date(value);
        if (isNaN(date.getTime())) {
          throw new Error(`Enter a valid date for "${column.title}".`);
        }
        body[field.entityName] = date.toISOString();
      } else {
        body[field.entityName] = this.convertValue(field, value);
      }
    }
    const headers: Record<string, string> = {
      Accept: 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'X-HTTP-Method': 'MERGE',
      'IF-MATCH': '*'
    };
    const response = await this.spPost(`${this.listEndpoint(list.title)}/items(${item.Id})`, {
      headers,
      body: JSON.stringify(body)
    });
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(`SharePoint could not save changes to "${list.title}" (${response.status}): ${detail.slice(0, 400)}`);
    }
    if (status) {
      status.textContent = 'Changes saved successfully.';
    }
    await this.loadGovernancePage();
    this.closeGovernanceEditor();
    if (status) {
      status.textContent = `Changes saved successfully to "${list.title}".`;
    }
  }

  private async ensureGovernanceUser(upn: string): Promise<number> {
    const response = await this.spPost(`${this.context.pageContext.web.absoluteUrl}/_api/web/ensureuser`, {
      headers: {
        Accept: 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata'
      },
      body: JSON.stringify({ logonName: upn })
    });
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(`SharePoint could not resolve "${upn}" as a user (${response.status}): ${detail.slice(0, 300)}`);
    }
    const result = await response.json();
    const id = Number(result.Id);
    if (!id) {
      throw new Error(`SharePoint did not return a user ID for "${upn}".`);
    }
    return id;
  }

  private setGovernanceStatus(message: string): void {
    const status = this.domElement.querySelector<HTMLElement>('#nwGovernanceStatus');
    if (status) {
      status.textContent = message;
      status.style.color = '#6B5C78';
    }
  }

  private showGovernanceError(error: unknown): void {
    const message = this.errorMessage(error);
    console.error('NW Agent Builder: governance register operation failed.', error);
    const status = this.domElement.querySelector<HTMLElement>('#nwGovernanceStatus');
    if (status) {
      status.textContent = `Could not complete the SharePoint operation: ${message}`;
      status.style.color = '#A8362A';
    }
  }

  /* ---------------- List helpers ---------------- */

  private listTitle(key: ListKey): string {
    const configured = key === 'register' ? this.properties.registerList
      : key === 'actions' ? this.properties.actionsList
        : key === 'history' ? this.properties.historyList : this.properties.readinessList;
    const spec = LIST_SPECS.filter(candidate => candidate.key === key)[0];
    return (configured || '').trim() || spec.defaultTitle;
  }

  private listEndpoint(title: string): string {
    return `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/GetByTitle('${encodeURIComponent(title.replace(/'/g, '\'\''))}')`;
  }

  private async resolveList(key: ListKey): Promise<ResolvedList> {
    const spec = LIST_SPECS.filter(candidate => candidate.key === key)[0];
    const title = this.listTitle(key);
    const response = await this.spGet(`${this.listEndpoint(title)}/fields?$select=InternalName,EntityPropertyName,Title,TypeAsString,MaxLength,Choices,Hidden,ReadOnlyField,Indexed`);
    if (!response.ok) {
      return { title, spec, fields: {}, missing: [response.status === 404 ? 'the whole list' : `columns (HTTP ${response.status})`] };
    }
    const raw = ((await response.json()).value || []) as Array<{
      InternalName: string; EntityPropertyName: string; Title: string; TypeAsString: string;
      MaxLength?: number; Choices?: string[] | { results?: string[] }; Hidden?: boolean; ReadOnlyField?: boolean; Indexed?: boolean;
    }>;
    const normalize = (value: string): string => (value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const fields: Record<string, ResolvedField> = {};
    const toResolved = (field: typeof raw[number]): ResolvedField => ({
      internalName: field.InternalName,
      entityName: field.EntityPropertyName || field.InternalName,
      type: field.TypeAsString || '',
      maxLength: field.MaxLength && field.MaxLength > 0 ? field.MaxLength : 255,
      choices: Array.isArray(field.Choices) ? field.Choices : (field.Choices && field.Choices.results) || [],
      indexed: field.Indexed === true
    });
    const titleField = raw.filter(field => field.InternalName === 'Title')[0];
    if (titleField) {
      fields.Title = toResolved(titleField);
    }
    spec.columns.forEach(column => {
      const match = raw.filter(field => field.InternalName === column.name)[0] ||
        raw.filter(field => !field.ReadOnlyField && normalize(field.InternalName) === normalize(column.name))[0] ||
        raw.filter(field => !field.ReadOnlyField && normalize(field.Title) === normalize(column.title))[0];
      if (match) {
        fields[column.name] = toResolved(match);
      }
    });
    const missing = spec.columns.filter(column => (column.owner !== 'human' || column.required) && !fields[column.name])
      .map(column => column.title);
    return { title, spec, fields, missing,
      indexedFieldNames: raw.filter(field => field.Indexed && field.InternalName !== 'ID').map(field => field.InternalName) };
  }

  private async getAllItems(list: ResolvedList, columns: string[]): Promise<ListItem[]> {
    const internal = columns.map(column => list.fields[column].internalName);
    let url: string | undefined = `${this.listEndpoint(list.title)}/items?$select=Id,${internal.join(',')}&$orderby=Id&$top=5000`;
    const items: ListItem[] = [];
    while (url) {
      const response = await this.spGet(url);
      if (!response.ok) {
        throw new Error(`Could not read "${list.title}" (${response.status}).`);
      }
      const page = await response.json();
      ((page.value || []) as Array<Record<string, unknown>>).forEach(raw => {
        const item: ListItem = { Id: Number(raw.Id) };
        columns.forEach((column, index) => {
          item[column] = raw[internal[index]];
        });
        items.push(item);
      });
      url = page['@odata.nextLink'] || page['odata.nextLink'];
    }
    return items;
  }

  private convertValue(field: ResolvedField, value: FieldValue): FieldValue {
    const type = field.type;
    if (value === undefined || value === null || value === '') {
      return /^(Text|Note|Choice)$/.test(type) ? (value === '' ? '' : null) : null;
    }
    if (/^(Number|Currency|Integer)$/.test(type)) {
      const parsed = typeof value === 'number' ? value : Number(String(value).replace(/[,\s]/g, ''));
      return isNaN(parsed) ? null : parsed;
    }
    if (type === 'Boolean') {
      return typeof value === 'boolean' ? value : /^(true|yes|1)$/i.test(String(value).trim());
    }
    if (type === 'DateTime') {
      return isNaN(Date.parse(String(value))) ? null : String(value);
    }
    let text = typeof value === 'boolean' ? (value ? 'Yes' : 'No') : String(value);
    if (type === 'Text' && text.length > field.maxLength) {
      text = text.slice(0, field.maxLength - 1) + '…';
    }
    return text;
  }

  private async saveItem(list: ResolvedList, values: Record<string, FieldValue>, itemId?: number): Promise<void> {
    const body: Record<string, FieldValue> = {};
    Object.keys(values).forEach(name => {
      const field = list.fields[name];
      if (field) {
        body[field.entityName] = this.convertValue(field, values[name]);
      }
    });
    const headers: Record<string, string> = {
      Accept: 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata'
    };
    if (itemId !== undefined) {
      headers['X-HTTP-Method'] = 'MERGE';
      headers['IF-MATCH'] = '*';
    }
    const url = itemId === undefined ? `${this.listEndpoint(list.title)}/items` : `${this.listEndpoint(list.title)}/items(${itemId})`;
    const response = await this.spPost(url, { headers, body: JSON.stringify(body) });
    if (!response.ok) {
      const detail = await response.text();
      throw new Error(`SharePoint could not save an item in "${list.title}" (${response.status}): ${detail.slice(0, 400)}`);
    }
  }

  private async runPool<T>(items: T[], worker: (item: T) => Promise<void>, progress: (done: number) => void): Promise<void> {
    let next = 0;
    let done = 0;
    let failure: unknown;
    const run = async (): Promise<void> => {
      while (next < items.length && !failure) {
        const item = items[next++];
        try {
          await worker(item);
        } catch (error) {
          failure = failure || error;
          return;
        }
        done++;
        if (done % 10 === 0 || done === items.length) {
          progress(done);
        }
      }
    };
    const runners: Array<Promise<void>> = [];
    for (let index = 0; index < Math.min(WRITE_CONCURRENCY, items.length); index++) {
      runners.push(run());
    }
    await Promise.all(runners);
    if (failure) {
      throw failure;
    }
  }

  /* ---------------- Set up lists and folders ---------------- */

  private async checkListsReady(): Promise<void> {
    try {
      const lists = await Promise.all(LIST_SPECS.map(spec => this.resolveList(spec.key)));
      this.showSetupButton(lists.some(list =>
        list.missing.length > 0 ||
        list.spec.columns.some(column => column.indexed && list.fields[column.name] && !list.fields[column.name].indexed) ||
        (list.spec.key === 'register' && list.fields.Title && !list.fields.Title.indexed)
      ));
    } catch {
      this.showSetupButton(true);
    }
  }

  private showSetupButton(show: boolean): void {
    const button = this.domElement.querySelector<HTMLButtonElement>('#nwSetup');
    if (button) {
      button.hidden = false;
      button.title = show ? 'Set up missing lists, columns or indexes. Needs Manage Lists permission.'
        : 'Check or extend the list schema safely. Existing columns and data are preserved.';
    }
  }

  private fieldSchemaXml(column: ColumnSpec): string {
    const name = escapeXml(column.name);
    const common = `Name="${name}" StaticName="${name}" DisplayName="${escapeXml(column.title)}"` +
      (column.indexed ? ' Indexed="TRUE"' : '') + (column.unique ? ' EnforceUniqueValues="TRUE"' : '');
    switch (column.type) {
      case 'Text':
        return `<Field Type="Text" ${common} MaxLength="255" />`;
      case 'Note':
        return `<Field Type="Note" ${common} NumLines="6" RichText="FALSE" AppendOnly="FALSE" />`;
      case 'Number':
        return `<Field Type="Number" ${common} Decimals="0" />`;
      case 'DateTime':
        return `<Field Type="DateTime" ${common} Format="${column.dateOnly ? 'DateOnly' : 'DateTime'}" />`;
      case 'Boolean':
        return `<Field Type="Boolean" ${common}><Default>0</Default></Field>`;
      case 'User':
        return `<Field Type="User" ${common} UserSelectionMode="PeopleOnly" List="UserInfo" ShowField="ImnName" />`;
      case 'Choice':
      default:
        return `<Field Type="Choice" ${common} Format="Dropdown" FillInChoice="FALSE">` +
          (column.default ? `<Default>${escapeXml(column.default)}</Default>` : '') +
          `<CHOICES>${(column.choices || []).map(choice => `<CHOICE>${escapeXml(choice)}</CHOICE>`).join('')}</CHOICES></Field>`;
    }
  }

  private async setUpLists(): Promise<void> {
    if (this.busy) {
      return;
    }
    this.busy = true;
    this.setButtonsDisabled(true);
    const done: string[] = [];
    try {
      const verbose = {
        Accept: 'application/json;odata=verbose',
        'Content-Type': 'application/json;odata=verbose',
        'OData-Version': '3.0'
      };
      const listCreateHeaders = {
        Accept: 'application/json;odata=verbose',
        'Content-Type': 'application/json'
      };
      const noMetadata = {
        Accept: 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata'
      };
      for (const spec of LIST_SPECS) {
        const title = this.listTitle(spec.key);
        this.setStatus(`Setting up "${title}"…`);
        const initial = await this.resolveList(spec.key);
        const needsCreation = initial.missing.length === 1 && initial.missing[0] === 'the whole list';
        if (needsCreation) {
          const created = await this.spPost(`${this.context.pageContext.web.absoluteUrl}/_api/web/lists`, {
            headers: listCreateHeaders,
            body: JSON.stringify({
              __metadata: { type: 'SP.List' }, Title: title, Description: spec.description,
              BaseTemplate: 100, AllowContentTypes: false, ContentTypesEnabled: false
            })
          });
          if (!created.ok) {
            const detail = await created.text();
            const permissionHint = created.status === 401 || created.status === 403
              ? ' Check that you have Manage Lists permission on this site.'
              : '';
            throw new Error(`Could not create "${title}" (${created.status}): ${detail.slice(0, 600)}${permissionHint}`);
          }
          done.push(`created "${title}"`);
          const rename = await this.spPost(`${this.listEndpoint(title)}/fields/getbyinternalnameortitle('Title')`, {
            headers: { ...noMetadata, 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
            body: JSON.stringify({ Title: spec.titleLabel })
          });
          if (!rename.ok) {
            console.warn(`NW Agent Builder: could not relabel the Title column in "${title}".`);
          }
        }
        const resolved = needsCreation ? await this.resolveList(spec.key) : initial;
        const normalized = await this.clearLegacyPerCheckIndexes(spec, resolved);
        const current = normalized || resolved;
        const existingIndexes = current.indexedFieldNames || [];
        const pendingIndexes = spec.columns.filter(column => column.indexed && !current.fields[column.name]?.indexed).map(column => column.name);
        if (spec.key === 'register' && !current.fields.Title?.indexed) { pendingIndexes.push('Title'); }
        if (existingIndexes.length + pendingIndexes.length > 20) {
          throw new Error(`"${title}" has ${existingIndexes.length} existing indexed columns and needs ${pendingIndexes.length} additional indexes, exceeding SharePoint's limit of 20. ` +
            'Legacy per-check indexes were already removed if present. In List settings > Indexed columns, remove other unused custom indexes (not columns), then rerun setup. ' +
            `Existing: ${existingIndexes.join(', ')}. Needed: ${pendingIndexes.join(', ')}.`);
        }
        if (spec.key === 'register' && current.fields.Title && !current.fields.Title.indexed) {
          const titleField = current.fields.Title;
          const indexed = await this.spPost(
            `${this.listEndpoint(title)}/fields/getbyinternalnameortitle('${titleField.internalName}')`,
            {
              headers: {
                Accept: 'application/json;odata=nometadata',
                'Content-Type': 'application/json;odata=nometadata',
                'X-HTTP-Method': 'MERGE',
                'IF-MATCH': '*'
              },
              body: JSON.stringify({ Indexed: true })
            }
          );
          if (!indexed.ok) {
            const detail = await indexed.text();
            throw new Error(`Could not index "Agent name" in "${title}" (${indexed.status}): ${detail.slice(0, 300)}`);
          }
          done.push(`indexed "Agent name" in "${title}"`);
        }
        let added = 0;
        for (const column of spec.columns) {
          const existingField = current.fields[column.name];
          if (existingField) {
            if (column.indexed && !existingField.indexed) {
              const indexed = await this.spPost(
                `${this.listEndpoint(title)}/fields/getbyinternalnameortitle('${existingField.internalName}')`,
                {
                  headers: {
                    Accept: 'application/json;odata=nometadata',
                    'Content-Type': 'application/json;odata=nometadata',
                    'X-HTTP-Method': 'MERGE',
                    'IF-MATCH': '*'
                  },
                  body: JSON.stringify({ Indexed: true })
                }
              );
              if (!indexed.ok) {
                const detail = await indexed.text();
                throw new Error(`Could not index "${column.title}" in "${title}" (${indexed.status}): ${detail.slice(0, 300)}`);
              }
              done.push(`indexed "${column.title}" in "${title}"`);
            }
            continue;
          }
          const response = await this.spPost(`${this.listEndpoint(title)}/fields/CreateFieldAsXml`, {
            headers: verbose,
            body: JSON.stringify({
              parameters: {
                SchemaXml: this.fieldSchemaXml(column),
                // 8 = use the Name attribute as the internal name; 16 = add to the default view.
                Options: column.view ? 24 : 8
              }
            })
          });
          if (!response.ok) {
            const detail = await response.text();
            throw new Error(`Could not add "${column.title}" to "${title}" (${response.status}): ${detail.slice(0, 300)}`);
          }
          added++;
        }
        if (added) {
          done.push(`${added} column${added === 1 ? '' : 's'} added to "${title}"`);
        }
      }

      this.setStatus('Creating the source folders…');
      const web = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
      const root = (this.properties.sourceFolder || 'Shared Documents/Agent Builder Dashboard').replace(/^\/+|\/+$/g, '');
      const segments = root.split('/');
      // Create each level in turn (the library itself must already exist).
      const folders: string[] = [];
      for (let depth = 2; depth <= segments.length; depth++) {
        folders.push(`${web}/${segments.slice(0, depth).join('/')}`);
      }
      (['agents', 'users', 'franchise'] as SourceKind[]).forEach(kind => folders.push(this.sourceFolderPath(kind)));
      for (const path of folders) {
        const created = await this.ensureFolder(path);
        if (created) {
          done.push(`folder created: ${path.slice(web.length + 1)}`);
        }
      }
      this.showSetupButton(false);
      delete this.governanceFilterOptions.register;
      delete this.governanceFilterOptions.actions;
      this.setStatus(`Set-up complete: ${done.join('; ') || 'everything was already in place'}.`);
    } catch (error) {
      this.setStatus(`Set-up stopped: ${this.errorMessage(error)}${done.length ? ` (done so far: ${done.join('; ')})` : ''}`, true);
    } finally {
      this.busy = false;
      this.setButtonsDisabled(false);
    }
  }

  private async ensureFolder(serverRelativePath: string): Promise<boolean> {
    const web = this.context.pageContext.web.absoluteUrl;
    const alias = `@a='${encodeURIComponent(serverRelativePath.replace(/'/g, '\'\''))}'`;
    const existing = await this.spGet(`${web}/_api/web/GetFolderByServerRelativePath(decodedUrl=@a)?$select=Exists&${alias}`);
    if (existing.ok && (await existing.json()).Exists) {
      return false;
    }
    const response = await this.spPost(`${web}/_api/web/folders/AddUsingPath(DecodedUrl=@a,overwrite=@o)?${alias}&@o=false`, {
      headers: { Accept: 'application/json;odata=nometadata' }
    });
    if (!response.ok) {
      throw new Error(`Could not create the folder "${serverRelativePath}" (${response.status}). ` +
        'Check that the document library in the source folder setting exists.');
    }
    return true;
  }

  private async openList(title: string): Promise<void> {
    const response = await this.spGet(`${this.listEndpoint(title)}/DefaultView?$select=ServerRelativeUrl`);
    if (!response.ok) {
      this.setStatus(`"${title}" was not found on this site. Use "Set up lists & folders" first.`, true);
      this.showSetupButton(true);
      return;
    }
    const view = await response.json();
    window.open(`${new URL(this.context.pageContext.web.absoluteUrl).origin}${view.ServerRelativeUrl}`, '_blank', 'noopener');
  }

  /* ---------------- HTTP with throttling retry ---------------- */

  private async spGet(url: string, accept: string = 'application/json;odata=nometadata'): Promise<SPHttpClientResponse> {
    return this.withRetry(() => this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: accept } }));
  }

  private async spPost(url: string, options: ISPHttpClientOptions): Promise<SPHttpClientResponse> {
    return this.withRetry(() => this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, options));
  }

  private async withRetry(request: () => Promise<SPHttpClientResponse>): Promise<SPHttpClientResponse> {
    let attempt = 0;
    for (;;) {
      const response = await request();
      if ((response.status !== 429 && response.status !== 503) || attempt >= MAX_RETRIES) {
        return response;
      }
      const retryAfter = Number(response.headers.get('Retry-After'));
      await wait((retryAfter > 0 ? retryAfter : Math.pow(2, attempt)) * 1000);
      attempt++;
    }
  }

  /* ---------------- UI helpers ---------------- */

  private wireButton(selector: string, handler: () => Promise<void>): void {
    const button = this.domElement.querySelector<HTMLButtonElement>(selector);
    if (button) {
      button.addEventListener('click', () => {
        handler().catch(error => {
          console.error(`NW Agent Builder: unexpected error handling ${selector}.`, error);
          this.setStatus(`The requested action failed: ${this.errorMessage(error)}`, true);
        });
      });
    }
  }

  private setButtonsDisabled(disabled: boolean): void {
    ['#nwRefresh', '#nwSaveReport', '#nwSync', '#nwSetup', '#nwOpenRegister', '#nwOpenActions', '#nwOpenReadiness', '#nwOpenHistory', '#nwChangeAgents', '#nwChangeUsers', '#nwChangeFranchise'].forEach(selector => {
      const button = this.domElement.querySelector<HTMLButtonElement>(selector);
      if (button) {
        button.disabled = disabled;
        button.style.opacity = disabled ? '0.6' : '1';
      }
    });
    const indicator = this.domElement.querySelector<HTMLElement>('#nwLoadingIndicator');
    if (indicator) {
      indicator.hidden = !disabled;
    }
  }

  private setStatus(text: string, isError: boolean = false): void {
    if (this.statusElement) {
      const statusText = this.statusElement.querySelector<HTMLElement>('#nwStatusText');
      if (statusText) {
        statusText.textContent = text;
      } else {
        this.statusElement.textContent = text;
      }
      this.statusElement.style.color = isError ? '#A8362A' : '#6B5C78';
    }
  }

  private errorMessage(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
  }

  /* ---------------- Property pane ---------------- */

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'NatWest Agent Builder Dashboard settings' },
        groups: [
          {
            groupName: 'Data source',
            groupFields: [
              PropertyPaneToggle('folderLoading', {
                label: 'Load and check SharePoint CSV folders automatically',
                onText: 'On (folder-based mode)',
                offText: 'Off (manual uploads and last saved report)'
              }),
              PropertyPaneTextField('sourceFolder', {
                label: 'Source folder (relative to this site)',
                description: 'Contains the AgentExport, ActiveUsers and Franchise subfolders. The newest CSV in each is used.'
              }),
              PropertyPaneToggle('agentBuilderOnly', {
                label: 'Only include Agent Builder agents',
                onText: 'On (rows from other platforms are excluded when the export has a Platform column)',
                offText: 'Off'
              }),
              PropertyPaneTextField('frameHeight', {
                label: 'Dashboard height in pixels (blank = fill the window)'
              })
            ]
          },
          {
            groupName: 'SharePoint lists',
            groupFields: [
              PropertyPaneTextField('registerList', { label: 'Register list' }),
              PropertyPaneTextField('actionsList', { label: 'Actions list' }),
              PropertyPaneTextField('historyList', { label: 'Sync history list' }),
              PropertyPaneTextField('readinessList', { label: 'Release readiness list' }),
              PropertyPaneToggle('autoSync', {
                label: 'Sync automatically when a newer export is found',
                onText: 'On (runs when someone who can edit the lists opens the page)',
                offText: 'Off (sync only with the button)'
              }),
              PropertyPaneTextField('allowedSiteUrl', {
                label: 'Only allow syncing on this site URL (optional)'
              })
            ]
          }
        ]
      }]
    };
  }
}

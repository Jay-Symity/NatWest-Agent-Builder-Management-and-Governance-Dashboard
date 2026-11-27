"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
var tslib_1 = require("tslib");
var sp_core_library_1 = require("@microsoft/sp-core-library");
var sp_http_1 = require("@microsoft/sp-http");
var sp_property_pane_1 = require("@microsoft/sp-property-pane");
var sp_webpart_base_1 = require("@microsoft/sp-webpart-base");
var embeddedHtml_1 = require("./generated/embeddedHtml");
var listSchema_1 = require("./listSchema");
var CHANNEL = 'nw-agent-builder';
var SOURCE_SUBFOLDERS = {
    agents: 'AgentExport',
    users: 'ActiveUsers',
    franchise: 'Franchise'
};
var SOURCE_LABELS = {
    agents: 'Agent export',
    users: 'Active users',
    franchise: 'Franchise data (CEO-1)'
};
var STATUS_OPEN = 'Open';
var STATUS_IN_PROGRESS = 'In progress';
var STATUS_RESOLVED = 'Resolved – awaiting verification';
var STATUS_CLOSED = 'Closed';
var WRITE_CONCURRENCY = 4;
var MAX_RETRIES = 5;
var DASHBOARD_SNAPSHOT_FILE = 'NWAgentBuilderDashboardSnapshot.json';
var LEGACY_PER_CHECK_FIELDS = ['IsDormant', 'IsNeverUsed', 'IsGenericName', 'IsDuplicateName', 'IsMissingOwner', 'HasNoKnowledgeSource'];
var BUTTON = 'border-radius:20px;padding:9px 16px;font:700 13px "Segoe UI",Segoe,Arial,sans-serif;cursor:pointer;';
var PRIMARY_BUTTON = "".concat(BUTTON, "background:#5A287D!important;background-color:#5A287D!important;color:#fff!important;border:1px solid #5A287D!important;font-weight:700!important;");
var SECONDARY_BUTTON = "".concat(BUTTON, "background:#fff;color:#5A287D;border:1px solid #C9BBD4;");
var GOVERNANCE_PAGE_SIZE = 100;
var GOVERNANCE_FILTER_OPTIONS_PAGE_SIZE = 5000;
var READINESS_PAGE_SIZE = 100;
var AGENT_STATUS_FILTER_OPTIONS = ['Available', 'Blocked', 'Not available', 'Draft', 'Not activated'];
var RELEASE_CRITERION_STATUSES = ['Not assessed', 'Met', 'Not met', 'Not applicable', 'Unknown'];
var RELEASE_CRITERIA = [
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
var READINESS_CHECKS = [
    { key: 'dormant', title: 'Dormant', priority: 'High', why: 'Never used or never modified; confirm whether it remains needed.', action: 'Confirm business purpose with the owner and retire it if it is no longer needed.' },
    { key: 'neverused', title: 'Never used', priority: 'High', why: 'No usage was recorded in the available export.', action: 'Ask the owner to share, promote or retire the agent and confirm its purpose.' },
    { key: 'generic', title: 'Generic name', priority: 'High', why: 'A generic name can make the agent difficult to identify and govern.', action: 'Give the agent a clear, business-specific name and meaningful description.' },
    { key: 'duplicate', title: 'Duplicate name', priority: 'Medium', why: 'Other agents have the same name, which can confuse users and reviewers.', action: 'Review the similarly named agents; consolidate or rename them.' },
    { key: 'missingowner', title: 'Missing owner', priority: 'Medium', why: 'No accountable owner was identified in the export.', action: 'Assign an accountable owner or retire the agent.' },
    { key: 'noknowledge', title: 'No knowledge source', priority: 'Low', why: 'No knowledge source was identified in the available metadata.', action: 'Confirm whether a source is needed and use approved knowledge sources where appropriate.' }
];
function sortNewestFirst(files) {
    var parseFileDate = function (name) {
        var source = String(name || '');
        var ymd = source.match(/(?:^|[^0-9])((?:19|20)\d{2})[-_]?([01]\d)[-_]?([0-3]\d)(?:[^0-9]|$)/);
        if (!ymd) {
            return Number.NaN;
        }
        var year = Number(ymd[1]);
        var month = Number(ymd[2]);
        var day = Number(ymd[3]);
        var date = new Date(Date.UTC(year, month - 1, day));
        if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) {
            return Number.NaN;
        }
        return date.getTime();
    };
    return files.slice().sort(function (a, b) {
        var dateA = parseFileDate(a.Name);
        var dateB = parseFileDate(b.Name);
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
function hashText(text) {
    // FNV-1a 32-bit: enough to detect a change in an item's sync-owned values.
    var hash = 0x811c9dc5;
    for (var index = 0; index < text.length; index++) {
        hash ^= text.charCodeAt(index);
        hash = Math.imul ? Math.imul(hash, 0x01000193) : (hash * 0x01000193) | 0;
    }
    return ('00000000' + (hash >>> 0).toString(16)).slice(-8);
}
function decodeCsv(buffer) {
    var bytes = new Uint8Array(buffer);
    var encoding = 'utf-8';
    if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
        encoding = 'utf-16le';
    }
    else if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
        encoding = 'utf-16be';
    }
    return new TextDecoder(encoding).decode(buffer).replace(/^\uFEFF/, '');
}
function escapeXml(value) {
    return value.replace(/[&<>"']/g, function (character) { return ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\'': '&apos;'
    }[character]); });
}
function wait(milliseconds) {
    return new Promise(function (resolve) { return window.setTimeout(resolve, milliseconds); });
}
/* ------------------------------------------------------------------------ */
/* Web part                                                                  */
/* ------------------------------------------------------------------------ */
var NwAgentBuilderWebPart = /** @class */ (function (_super) {
    tslib_1.__extends(NwAgentBuilderWebPart, _super);
    function NwAgentBuilderWebPart() {
        var _this = _super !== null && _super.apply(this, arguments) || this;
        _this.sources = {};
        _this.agentSourceOverridden = false;
        _this.busy = false;
        _this.autoSyncChecked = false;
        _this.messageHandlers = [];
        _this.governanceListKey = 'register';
        _this.governancePageUrls = [];
        _this.governancePageNumber = 0;
        _this.governanceItems = [];
        _this.governanceTotalCount = 0;
        _this.governanceCountLoaded = false;
        _this.governanceFilterOptions = {};
        _this.governanceSearchQuery = '';
        _this.governanceLoadVersion = 0;
        _this.readinessPageNumber = 0;
        _this.readinessPublisherType = '';
        _this.readinessHistory = [];
        _this.readinessGateGovernanceBlocks = [];
        _this.aiActRecords = [];
        _this.aiActItems = new Map();
        _this.aiActQueuePageNumber = 0;
        _this.aiActSaving = false;
        _this.aiActLoadVersion = 0;
        return _this;
    }
    Object.defineProperty(NwAgentBuilderWebPart.prototype, "disableReactivePropertyChanges", {
        /* ---------------- Lifecycle ---------------- */
        get: function () {
            return true;
        },
        enumerable: false,
        configurable: true
    });
    NwAgentBuilderWebPart.prototype.installTopToolbarStyles = function () {
        var _a;
        var styleId = 'nw-agent-builder-top-toolbar-styles';
        if (document.getElementById(styleId)) {
            return;
        }
        var style = document.createElement('style');
        style.id = styleId;
        var nonce = (_a = document.querySelector('script[nonce]')) === null || _a === void 0 ? void 0 : _a.nonce;
        if (nonce) {
            style.nonce = nonce;
        }
        style.textContent = "\n      #nwTopToolbar button.nwTopPurpleButton,\n      #nwTopToolbar button.nwTopPurpleButton:hover,\n      #nwTopToolbar button.nwTopPurpleButton:focus,\n      #nwTopToolbar button.nwTopPurpleButton:active {\n        appearance:none!important;\n        -webkit-appearance:none!important;\n        background:#5A287D!important;\n        background-color:#5A287D!important;\n        background-image:none!important;\n        border:1px solid #5A287D!important;\n        border-radius:20px!important;\n        color:#FFFFFF!important;\n        font-family:\"Segoe UI\",Segoe,Arial,sans-serif!important;\n        font-size:13px!important;\n        font-weight:700!important;\n        line-height:normal!important;\n        padding:9px 16px!important;\n        text-decoration:none!important;\n        box-shadow:none!important;\n      }\n      #nwTopToolbar button.nwTopPurpleButton:hover,\n      #nwTopToolbar button.nwTopPurpleButton:focus,\n      #nwTopToolbar button.nwTopPurpleButton:active {\n        background:#3C1053!important;\n        background-color:#3C1053!important;\n        border-color:#3C1053!important;\n        color:#FFFFFF!important;\n      }\n      #nwTopToolbar button.nwTopPurpleButton:focus-visible {\n        outline:2px solid #3C1053!important;\n        outline-offset:2px!important;\n      }";
        document.head.appendChild(style);
    };
    Object.defineProperty(NwAgentBuilderWebPart.prototype, "dataVersion", {
        get: function () {
            return sp_core_library_1.Version.parse('1.0');
        },
        enumerable: false,
        configurable: true
    });
    NwAgentBuilderWebPart.prototype.onDispose = function () {
        this.closeAiActReviewWindow();
        this.messageHandlers.forEach(function (handler) { return window.removeEventListener('message', handler); });
        this.messageHandlers.length = 0;
        _super.prototype.onDispose.call(this);
    };
    NwAgentBuilderWebPart.prototype.render = function () {
        var _this = this;
        var _a, _b, _c, _d, _e, _f, _g, _h, _j, _k;
        this.closeAiActReviewWindow();
        this.messageHandlers.forEach(function (handler) { return window.removeEventListener('message', handler); });
        this.messageHandlers.length = 0;
        this.sources = {};
        this.reportGeneratedAt = undefined;
        this.reportSavedAt = undefined;
        this.savedReportGeneratedAt = undefined;
        this.agentSourceOverridden = false;
        this.autoSyncChecked = false;
        var height = parseInt(this.properties.frameHeight || '0', 10);
        var frameHeight = height > 0 ? "".concat(height, "px") : 'calc(100vh - 120px)';
        this.domElement.innerHTML = "\n      <div class=\"nw-ab\" style=\"width:100%;font:13px 'Segoe UI',Segoe,Arial,sans-serif;color:#3C1053\">\n        <div id=\"nwTopToolbar\" style=\"display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:10px 12px;background:#F7F3FB;border:1px solid #E7DEF0;border-radius:10px 10px 0 0\">\n          <button id=\"nwRefresh\" class=\"nwTopPurpleButton\" type=\"button\" style=\"".concat(PRIMARY_BUTTON, "\" title=\"Refresh data from SharePoint Documents/Agent Builder Dashboard source folders (AgentExport, ActiveUsers, Franchise).\">Refresh data</button>\n          <button id=\"nwSaveReport\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"Save the uploaded datasets and report snapshot in this SharePoint site for other viewers. This does not sync the lists.\">Save shared report</button>\n          <button id=\"nwSync\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"Save the dashboard results to the SharePoint register, action and history lists. Nothing is deleted and people's review fields are never overwritten.\">Sync to SharePoint lists</button>\n          <button id=\"nwViewEditGovernance\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"View every field and edit human-owned governance fields in the SharePoint lists.\">View/Edit Governance Register/Action Tracker</button>\n          <button id=\"nwReadinessChecks\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">Agent Release Readiness Check</button>\n          <button id=\"nwAiSuggestions\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">EU AI Act Suggestions</button>\n          <button id=\"nwOpenRegister\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">Open Governance Register</button>\n          <button id=\"nwOpenActions\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">Open Action Tracker</button>\n          <button id=\"nwOpenReadiness\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">Open Agent Readiness checks list</button>\n          <button id=\"nwOpenHistory\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">Open Sync History</button>\n          <button id=\"nwSetup\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"Create any missing lists, columns and source folders on this site. Needs Manage Lists permission.\">Set up lists &amp; folders</button>\n          <span style=\"flex:1 1 auto\"></span>\n          <button id=\"nwChangeAgents\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"Choose a local agent export. Use Save shared report to retain the dataset in SharePoint.\">Upload Agent Export data</button>\n          <button id=\"nwChangeUsers\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"Choose a local active users export. Use Save shared report to retain it.\">Upload Active Users data</button>\n          <button id=\"nwChangeFranchise\" class=\"nwTopPurpleButton\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" title=\"Choose a CEO-3 mapping, or CEO-1 for an older export. Use Save shared report to retain it.\">Change Franchise data</button>\n          <input id=\"nwFileAgents\" type=\"file\" accept=\".csv,text/csv\" hidden>\n          <input id=\"nwFileUsers\" type=\"file\" accept=\".csv,text/csv\" hidden>\n          <input id=\"nwFileFranchise\" type=\"file\" accept=\".csv,text/csv\" hidden>\n        </div>\n        <div id=\"nwStatus\" role=\"status\" aria-live=\"polite\" style=\"display:flex;align-items:center;gap:8px;flex-wrap:wrap;overflow-wrap:anywhere;padding:8px 12px;border:1px solid #E7DEF0;border-top:0;background:#fff;color:#6B5C78;min-height:18px\">\n          <span id=\"nwLoadingIndicator\" hidden aria-hidden=\"true\" style=\"width:13px;height:13px;border:2px solid #D9CBE2;border-top-color:#5A287D;border-radius:50%;animation:nw-spin .8s linear infinite\"></span>\n          <span id=\"nwStatusText\">Loading the last saved report\u2026</span>\n        </div>\n        <div style=\"padding:6px 12px;background:#F7F3FB;border:1px solid #E7DEF0\">\n          <span id=\"nwReportSavedState\">Shared report: not loaded</span> \u00B7 <span id=\"nwLastSyncState\">Last successful list sync: checking\u2026</span>\n          <span> \u00B7 Uploads remain unsaved until you select Save shared report. Sync to lists is separate.</span>\n        </div>\n        <style>@keyframes nw-spin{to{transform:rotate(360deg)}}@media(max-width:700px){#nwGovernanceModal,#nwGovernanceEditorModal,#nwReadinessModal,#nwAiActModal{padding:0!important}#nwGovernanceModal>section,#nwGovernanceEditorModal>section,#nwReadinessModal>section,#nwAiActModal>section{width:100%!important;height:100%!important;border-radius:0!important}}</style>\n        <div id=\"nwGovernanceModal\" style=\"display:none;position:fixed;inset:0;z-index:100000;background:rgba(35,18,44,.62);align-items:center;justify-content:center;padding:16px\">\n          <section role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"nwGovernanceTitle\" style=\"display:flex;flex-direction:column;width:min(1500px,100%);height:min(920px,94vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.35);overflow:hidden;color:#3C1053\">\n            <header style=\"display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff\">\n              <h2 id=\"nwGovernanceTitle\" style=\"font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0\">Governance Register / Action Tracker</h2>\n              <span style=\"flex:1\"></span>\n              <button id=\"nwGovernanceClose\" type=\"button\" aria-label=\"Close register and action tracker\" style=\"").concat(BUTTON, "background:#fff;color:#5A287D;border:1px solid #fff\">Close</button>\n            </header>\n            <div style=\"display:flex;gap:8px;padding:12px 16px 0;background:#F7F3FB;border-bottom:1px solid #E7DEF0\">\n              <button id=\"nwGovernanceRegisterTab\" type=\"button\" role=\"tab\" aria-selected=\"true\" style=\"").concat(PRIMARY_BUTTON, "border-radius:8px 8px 0 0\">Governance Register</button>\n              <button id=\"nwGovernanceActionsTab\" type=\"button\" role=\"tab\" aria-selected=\"false\" style=\"").concat(SECONDARY_BUTTON, "border-radius:8px 8px 0 0\">Action Tracker</button>\n            </div>\n            <div style=\"padding:12px 16px 8px\">\n              <form id=\"nwGovernanceSearchForm\" style=\"display:flex;align-items:end;gap:8px;flex-wrap:wrap\">\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Search Agent ID or owner UPN\n                  <input id=\"nwGovernanceAgentSearch\" type=\"search\" maxlength=\"255\" autocomplete=\"off\" placeholder=\"Type 2+ characters\u2026\" style=\"min-width:250px;max-width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\">\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Agent name\n                  <input id=\"nwGovernanceAgentName\" type=\"search\" list=\"nwGovernanceAgentNameOptions\" autocomplete=\"off\" placeholder=\"Choose or type an agent name\" style=\"width:230px;max-width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\">\n                  <datalist id=\"nwGovernanceAgentNameOptions\"></datalist>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Franchise\n                  <select id=\"nwGovernanceFranchise\" style=\"min-width:190px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">All franchises</option></select>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Publisher type <span title=\"LOB (Line of Business) means published by the organisation.\" aria-label=\"LOB (Line of Business) means published by the organisation.\" style=\"display:inline-flex;align-items:center;justify-content:center;width:15px;height:15px;border:1px solid #7B6688;border-radius:50%;font-size:10px;color:#5A287D;cursor:help\">i</span>\n                  <select id=\"nwGovernancePublisherType\" style=\"min-width:190px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">All publisher types</option></select>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Agent status\n                  <select id=\"nwGovernanceAgentStatus\" style=\"min-width:190px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">All statuses</option></select>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Date type\n                  <select id=\"nwGovernanceDateField\" aria-label=\"Choose a date column to filter\" style=\"box-sizing:border-box;width:190px;min-width:190px;min-height:38px;padding:8px 30px 8px 10px;border:1px solid #B9A8C6;border-radius:6px;background:#fff;color:#3C1053;font:14px 'Segoe UI',Arial,sans-serif;white-space:nowrap;appearance:auto;-webkit-appearance:menulist\"></select>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">From\n                  <input id=\"nwGovernanceDateFrom\" type=\"date\" style=\"padding:7px 8px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\">\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">To\n                  <input id=\"nwGovernanceDateTo\" type=\"date\" style=\"padding:7px 8px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\">\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Governance decision\n                  <select id=\"nwGovernanceDecision\" style=\"padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\">\n                    <option value=\"\">All decisions</option><option>Not reviewed</option><option>Keep</option><option>Improve</option><option>Retire</option><option>Retired</option>\n                  </select>\n                </label>\n                <label data-governance-filter=\"issues\" style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Issues\n                  <select id=\"nwGovernanceIssuesFilter\" style=\"padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">All issues</option><option value=\"positive\">Has issues</option><option value=\"zero\">No issues</option></select>\n                </label>\n                <label data-governance-filter=\"checks\" style=\"display:none;flex-direction:column;gap:4px;font-weight:600\">Checks\n                  <select id=\"nwGovernanceChecksFilter\" style=\"padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\">\n                    <option value=\"\">All checks</option><option value=\"dormant\">Dormant</option><option value=\"neverused\">Never used</option><option value=\"generic\">Generic name</option><option value=\"duplicate\">Duplicate name</option><option value=\"missingowner\">Missing owner</option><option value=\"noknowledge\">No knowledge source</option>\n                  </select>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Needs action\n                  <select id=\"nwGovernanceNeedsAction\" style=\"padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">All</option><option value=\"true\">Yes</option><option value=\"false\">No</option></select>\n                </label>\n                <label style=\"display:flex;flex-direction:column;gap:4px;font-weight:600\">Highest priority\n                  <select id=\"nwGovernanceHighestPriority\" style=\"padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">All priorities</option><option>High</option><option>Medium</option><option>Low</option><option>None</option></select>\n                </label>\n                <button id=\"nwGovernanceClearSearch\" type=\"button\" style=\"").concat(SECONDARY_BUTTON, "\">Clear filters</button>\n              </form>\n            </div>\n            <div id=\"nwGovernanceStatus\" role=\"status\" aria-live=\"polite\" style=\"padding:4px 16px 10px;color:#6B5C78;min-height:28px\"></div>\n            <div id=\"nwGovernanceTableWrap\" style=\"flex:1 1 auto;min-height:130px;overflow:auto;margin:0 16px;border:1px solid #E7DEF0;border-radius:6px\"></div>\n            <div style=\"display:flex;align-items:center;gap:8px;padding:10px 16px\">\n              <button id=\"nwGovernancePrevious\" type=\"button\" style=\"").concat(SECONDARY_BUTTON, "\">Previous</button>\n              <button id=\"nwGovernanceNext\" type=\"button\" style=\"").concat(SECONDARY_BUTTON, "\">Next</button>\n              <span id=\"nwGovernancePage\" style=\"color:#6B5C78\"></span>\n            </div>\n          </section>\n        </div>\n        <div id=\"nwGovernanceEditorModal\" style=\"display:none;position:fixed;inset:0;z-index:100001;background:rgba(35,18,44,.72);align-items:center;justify-content:center;padding:16px\">\n          <section role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"nwGovernanceEditorTitle\" style=\"display:flex;flex-direction:column;width:min(1280px,100%);height:min(900px,94vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.4);overflow:hidden;color:#3C1053\">\n            <header style=\"display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff\">\n              <h2 id=\"nwGovernanceEditorTitle\" style=\"font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0\">Edit record</h2>\n              <span style=\"flex:1\"></span>\n              <button id=\"nwGovernanceEditorClose\" type=\"button\" style=\"").concat(BUTTON, "background:#fff;color:#5A287D;border:1px solid #fff\">Back to list</button>\n            </header>\n            <div id=\"nwGovernanceEditor\" aria-label=\"Selected record details and editing\" style=\"flex:1;overflow:auto;padding:20px 24px;background:#FBF9FC\"></div>\n          </section>\n        </div>\n        <div id=\"nwReadinessModal\" style=\"display:none;position:fixed;inset:0;z-index:100002;background:rgba(35,18,44,.66);align-items:center;justify-content:center;padding:16px\">\n          <section role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"nwReadinessTitle\" style=\"display:flex;flex-direction:column;width:min(1180px,100%);height:min(820px,92vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.35);overflow:hidden;color:#3C1053\">\n            <header style=\"display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff\">\n              <h2 id=\"nwReadinessTitle\" style=\"font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0\">Agent Release Readiness Check</h2>\n              <span style=\"flex:1\"></span>\n              <button id=\"nwReadinessClose\" type=\"button\" aria-label=\"Close Agent Release Readiness Check\" style=\"").concat(BUTTON, "background:#fff;color:#5A287D;border:1px solid #fff\">Close</button>\n            </header>\n            <p style=\"margin:0;padding:14px 18px;background:#FFF8E1;border-bottom:1px solid #E7DEF0;color:#69520B;line-height:1.5\">Automated metadata, ownership, lifecycle and estate-hygiene checks with prioritized next steps. These results are a screening aid and require human review; they are not an audit or readiness certification.</p>\n            <div id=\"nwReadinessStatus\" role=\"status\" aria-live=\"polite\" style=\"padding:10px 18px;color:#6B5C78\"></div>\n            <div id=\"nwReadinessContent\" style=\"flex:1;overflow:auto;padding:0 18px 18px\"></div>\n          </section>\n        </div>\n        <div id=\"nwAiActModal\" style=\"display:none;position:fixed;inset:0;z-index:100003;background:rgba(35,18,44,.72);align-items:center;justify-content:center;padding:16px\">\n          <section role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"nwAiActTitle\" style=\"display:flex;flex-direction:column;width:min(980px,100%);height:min(900px,94vh);background:#fff;border:1px solid #E7DEF0;border-radius:12px;box-shadow:0 18px 60px rgba(30,10,40,.4);overflow:hidden;color:#3C1053\">\n            <header style=\"display:flex;align-items:center;gap:12px;padding:14px 18px;background:linear-gradient(135deg,#3C1053,#5A287D);color:#fff\">\n              <div><h2 id=\"nwAiActTitle\" style=\"font:600 19px Arial,Helvetica,sans-serif;color:#fff;margin:0\">EU AI Act Suggestions</h2><p style=\"margin:4px 0 0;color:#F4ECF8;font-size:12px\">Rules-based prompts, separate human assessment</p></div>\n              <span style=\"flex:1\"></span>\n              <button id=\"nwAiActClose\" type=\"button\" aria-label=\"Close EU AI Act screen\" style=\"").concat(BUTTON, "background:#fff;color:#5A287D;border:1px solid #fff\">Close</button>\n            </header>\n            <div id=\"nwAiActStatus\" role=\"status\" aria-live=\"polite\" style=\"padding:10px 20px;color:#6B5C78\"></div>\n            <div style=\"flex:1;overflow:auto;padding:0 20px 20px\">\n              <p style=\"margin:4px 0 14px;padding:12px 14px;border:1px solid #EAD89B;border-radius:7px;background:#FFF8E1;color:#69520B;line-height:1.5\">Rules v2 uses only available metadata and static policy guidance; no AI service is configured, and no owner email is sent to an AI service. Suggestions are prompts for qualified human review, not a legal determination or an EU AI Act classification. Assess intended use and evidence, not the agent name alone.</p>\n              <section aria-label=\"Official policy sources\" style=\"padding:12px 14px;border:1px solid #E7DEF0;border-radius:7px;background:#FBF9FC;line-height:1.5\">\n                <h3 style=\"margin:0 0 6px;color:#3C1053;font-size:15px\">Official policy sources for human review</h3>\n                <ul style=\"margin:0;padding-left:22px\">\n                  <li><a href=\"https://eur-lex.europa.eu/eli/reg/2024/1689/oj/eng\" target=\"_blank\" rel=\"noopener noreferrer\">EU Artificial Intelligence Act \u2014 Regulation (EU) 2024/1689</a>: the official EU regulation text, including risk categories, prohibited practices, and transparency obligations.</li>\n                  <li><a href=\"https://www.gov.uk/government/publications/ai-regulation-a-pro-innovation-approach\" target=\"_blank\" rel=\"noopener noreferrer\">UK AI regulation: a pro-innovation approach</a>: UK government policy paper describing the UK\u2019s principles-led regulatory approach; it is not a standalone UK AI Act.</li>\n                </ul>\n                <p style=\"margin:8px 0 0;color:#6B5C78\">Rules v2 is a keyword-based prompt with policy category explanations, not live policy retrieval. Verify current law and applicability with a qualified reviewer; these sources do not constitute legal advice.</p>\n              </section>\n              <section aria-label=\"Suggestion queue\" style=\"padding:12px;border:1px solid #E7DEF0;border-radius:8px;margin:12px 0;background:#FBF9FC\">\n                <h3 style=\"margin:0 0 8px;color:#3C1053\">Organisation-built agent suggestion queue</h3>\n                <div id=\"nwAiActQueueCounts\" style=\"display:flex;flex-wrap:wrap;gap:8px;margin:8px 0;color:#3C1053\"></div>\n                <div style=\"display:flex;align-items:end;gap:8px;flex-wrap:wrap\">\n                  <label style=\"display:flex;flex-direction:column;gap:5px;font-weight:600\">Filter queue\n                    <select id=\"nwAiActQueueFilter\" style=\"min-height:38px;padding:8px;border:1px solid #C9BBD4;border-radius:6px\"><option>All</option><option>No suggestion</option><option>Suggested \u2013 awaiting review</option><option>Confirmed by a person</option><option>Rejected</option><option>Not enough information</option><option>Re-suggest needed</option></select>\n                  </label>\n                  <button id=\"nwAiActGenerateBatch\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\">Generate next 100 suggestions</button>\n                </div>\n                <div id=\"nwAiActQueue\" style=\"overflow:auto;margin-top:10px\"></div>\n              </section>\n              <div id=\"nwAiActForm\" hidden>\n                <h3 id=\"nwAiActAgentName\" style=\"margin:16px 0 8px;color:#3C1053\"></h3>\n                <div id=\"nwAiActSuggestions\" style=\"padding:12px 14px;border:1px solid #E7DEF0;border-radius:7px;background:#F7F3FB;line-height:1.5\"></div>\n                <div style=\"display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:10px 14px;margin-top:14px\">\n                  <label style=\"display:flex;flex-direction:column;gap:5px;font-weight:600\">Suggested category\n                    <select id=\"nwAiActSuggestedCategory\" disabled style=\"box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053\"><option>Prohibited (unacceptable risk)</option><option>High-risk</option><option>Limited risk (transparency)</option><option>Minimal or no risk</option><option>Not enough information</option></select>\n                  </label>\n                  <label style=\"display:flex;flex-direction:column;gap:5px;font-weight:600\">Suggestion confidence\n                    <select id=\"nwAiActSuggestionConfidence\" disabled style=\"box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053\"><option>Low</option><option>Medium</option><option>High</option></select>\n                  </label>\n                  <label style=\"grid-column:1/-1;display:flex;flex-direction:column;gap:5px;font-weight:600\">Suggestion rationale (separate from official assessment)\n                    <textarea id=\"nwAiActSuggestionRationale\" rows=\"15\" readonly style=\"box-sizing:border-box;width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053;background:#F7F3FB\"></textarea>\n                  </label>\n                  <label style=\"display:flex;flex-direction:column;gap:5px;font-weight:600\">Official EU AI Act category (human-reviewed)\n                    <select id=\"nwAiActOfficialCategory\" style=\"box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053\"><option>Not assessed</option><option>Not classified</option><option>Prohibited (unacceptable risk)</option><option>High-risk</option><option>Transparency obligations</option><option>Minimal or no risk</option><option>Other / needs review</option><option>Not in scope</option></select>\n                  </label>\n                </div>\n                <div style=\"display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:10px 14px;margin-top:14px\">\n                  <label style=\"display:flex;flex-direction:column;gap:5px;font-weight:600\">Deployment jurisdictions\n                    <select id=\"nwAiActJurisdictions\" style=\"box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053\"><option value=\"\">Choose jurisdiction</option><option>UK</option><option>EU/EEA</option><option>Other</option></select>\n                  </label>\n                </div>\n                <p id=\"nwAiActLastReview\"></p>\n                <label style=\"display:block;margin:14px 0;padding:12px;background:#F7F3FB\"><input id=\"nwAiActReviewerAttestation\" type=\"checkbox\"> I confirm I have reviewed the available agent information and policy guidance, and take responsibility for this review decision. This is not a certification of legal compliance.</label>\n              </div>\n            </div>\n            <div style=\"display:flex;justify-content:flex-end;gap:8px;padding:12px 20px;border-top:1px solid #E7DEF0\">\n              <button id=\"nwAiActCancel\" type=\"button\" style=\"").concat(SECONDARY_BUTTON, "\">Cancel</button>\n              <button id=\"nwAiActSave\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" disabled>Save jurisdiction</button>\n              <button id=\"nwAiActReject\" type=\"button\" style=\"").concat(SECONDARY_BUTTON, "\" disabled>Reject suggestion</button>\n              <button id=\"nwAiActConfirm\" type=\"button\" style=\"").concat(PRIMARY_BUTTON, "\" disabled>Accept reviewed category</button>\n            </div>\n          </section>\n        </div>\n        <iframe\n          title=\"NatWest Agent Builder Dashboard\"\n          style=\"display:block;width:100%;height:").concat(frameHeight, ";min-height:720px;border:1px solid #E7DEF0;border-top:0;border-radius:0 0 10px 10px;background:#FBF9FC\"\n          sandbox=\"allow-scripts allow-forms allow-modals allow-downloads\"\n          referrerpolicy=\"no-referrer\"></iframe>\n      </div>");
        var frame = this.domElement.querySelector('iframe');
        var status = this.domElement.querySelector('#nwStatus');
        if (!frame || !status) {
            throw new Error('The dashboard frame could not be created.');
        }
        this.frame = frame;
        this.statusElement = status;
        this.installTopToolbarStyles();
        this.domElement.querySelectorAll('#nwTopToolbar .nwTopPurpleButton').forEach(function (button) {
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
        this.wireButton('#nwRefresh', function () { return _this.refreshData(); });
        this.wireButton('#nwSaveReport', function () { return tslib_1.__awaiter(_this, void 0, void 0, function () {
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        if (this.busy) {
                            return [2 /*return*/];
                        }
                        this.busy = true;
                        this.setButtonsDisabled(true);
                        _a.label = 1;
                    case 1:
                        _a.trys.push([1, , 3, 4]);
                        return [4 /*yield*/, this.saveDashboardSnapshot()];
                    case 2:
                        _a.sent();
                        this.setStatus('Shared report saved in SharePoint. Viewers will see this report on their next visit. List sync has not been run.');
                        return [3 /*break*/, 4];
                    case 3:
                        this.busy = false;
                        this.setButtonsDisabled(false);
                        return [7 /*endfinally*/];
                    case 4: return [2 /*return*/];
                }
            });
        }); });
        this.wireButton('#nwSync', function () { return _this.syncToLists(false); });
        (_a = this.domElement.querySelector('#nwViewEditGovernance')) === null || _a === void 0 ? void 0 : _a.addEventListener('click', function () {
            _this.openGovernanceModal().catch(function (error) { return _this.showGovernanceError(error); });
        });
        this.wireButton('#nwOpenRegister', function () { return _this.openList(_this.listTitle('register')); });
        this.wireButton('#nwOpenActions', function () { return _this.openList(_this.listTitle('actions')); });
        this.wireButton('#nwOpenReadiness', function () { return _this.openList(_this.listTitle('readiness')); });
        this.wireButton('#nwOpenHistory', function () { return _this.openList(_this.listTitle('history')); });
        this.wireButton('#nwSetup', function () { return _this.setUpLists(); });
        this.wireButton('#nwReadinessChecks', function () { return _this.openAgentReadinessChecks(); });
        this.wireButton('#nwAiSuggestions', function () { return _this.openAiActSuggestions(); });
        (_b = this.domElement.querySelector('#nwReadinessClose')) === null || _b === void 0 ? void 0 : _b.addEventListener('click', function () {
            _this.closeFeatureModal('#nwReadinessModal');
        });
        var readinessContent = this.domElement.querySelector('#nwReadinessContent');
        readinessContent === null || readinessContent === void 0 ? void 0 : readinessContent.addEventListener('click', function (event) {
            var target = event.target;
            var openButton = target.closest('[data-readiness-open]');
            if (openButton) {
                var agentId = openButton.dataset.readinessOpen;
                if (agentId) {
                    _this.renderReadinessDetail(agentId).catch(function (error) {
                        return _this.setFeatureModalStatus('#nwReadinessStatus', _this.errorMessage(error), true);
                    });
                }
                return;
            }
            if (target.closest('[data-readiness-open-selected]')) {
                var select = readinessContent.querySelector('#nwReadinessAgentSelect');
                if (select === null || select === void 0 ? void 0 : select.value) {
                    _this.renderReadinessDetail(select.value).catch(function (error) {
                        return _this.setFeatureModalStatus('#nwReadinessStatus', _this.errorMessage(error), true);
                    });
                }
                return;
            }
            if (target.closest('[data-readiness-back]')) {
                if (_this.readinessPayload) {
                    _this.renderReadinessChecks(_this.readinessPayload);
                }
                return;
            }
            var pageButton = target.closest('[data-readiness-page]');
            if (pageButton && _this.readinessPayload) {
                _this.readinessPageNumber = Math.max(0, _this.readinessPageNumber + Number(pageButton.dataset.readinessPage));
                _this.renderReadinessChecks(_this.readinessPayload);
            }
            var readinessSave = target.closest('[data-readiness-save]');
            if (readinessSave) {
                _this.saveReadinessAssessment(readinessSave.dataset.readinessSave === 'submit').catch(function (error) {
                    return _this.setFeatureModalStatus('#nwReadinessStatus', _this.errorMessage(error), true);
                });
            }
        });
        readinessContent === null || readinessContent === void 0 ? void 0 : readinessContent.addEventListener('input', function () { return _this.updateReadinessGate(); });
        readinessContent === null || readinessContent === void 0 ? void 0 : readinessContent.addEventListener('change', function (event) {
            if (event.target.id === 'nwReadinessPublisherType' && _this.readinessPayload) {
                _this.readinessPublisherType = event.target.value;
                _this.readinessPageNumber = 0;
                _this.renderReadinessChecks(_this.readinessPayload);
            }
            _this.updateReadinessGate();
        });
        (_c = this.domElement.querySelector('#nwAiActClose')) === null || _c === void 0 ? void 0 : _c.addEventListener('click', function () { return _this.closeAiActModal(); });
        (_d = this.domElement.querySelector('#nwAiActCancel')) === null || _d === void 0 ? void 0 : _d.addEventListener('click', function () {
            if (_this.aiActReviewWindow) {
                _this.closeAiActReviewWindow();
            }
            else {
                _this.closeAiActModal();
            }
        });
        (_e = this.domElement.querySelector('#nwAiActQueueFilter')) === null || _e === void 0 ? void 0 : _e.addEventListener('change', function () {
            _this.aiActQueuePageNumber = 0;
            _this.renderAiActQueue();
        });
        (_f = this.domElement.querySelector('#nwAiActGenerateBatch')) === null || _f === void 0 ? void 0 : _f.addEventListener('click', function () {
            _this.generateAiActSuggestionBatch().catch(function (error) {
                return _this.setFeatureModalStatus('#nwAiActStatus', _this.errorMessage(error), true);
            });
        });
        (_g = this.domElement.querySelector('#nwAiActQueue')) === null || _g === void 0 ? void 0 : _g.addEventListener('click', function (event) {
            var target = event.target;
            var open = target.closest('[data-ai-act-open]');
            if (open) {
                if (_this.aiActSaving) {
                    _this.setFeatureModalStatus('#nwAiActStatus', 'Wait for the current review to finish saving.', true);
                    return;
                }
                try {
                    _this.openAiActReviewWindow();
                }
                catch (error) {
                    _this.setFeatureModalStatus('#nwAiActStatus', _this.errorMessage(error), true);
                    return;
                }
                _this.loadAiActAgent(Number(open.dataset.aiActOpen)).catch(function (error) {
                    return _this.setFeatureModalStatus('#nwAiActStatus', _this.errorMessage(error), true);
                });
                return;
            }
            var page = target.closest('[data-ai-act-page]');
            if (page) {
                _this.aiActQueuePageNumber = Math.max(0, _this.aiActQueuePageNumber + Number(page.dataset.aiActPage));
                _this.renderAiActQueue();
            }
        });
        (_h = this.domElement.querySelector('#nwAiActSave')) === null || _h === void 0 ? void 0 : _h.addEventListener('click', function () {
            _this.saveAiActChecklist().catch(function (error) { return _this.setFeatureModalStatus('#nwAiActStatus', _this.errorMessage(error), true); });
        });
        (_j = this.domElement.querySelector('#nwAiActConfirm')) === null || _j === void 0 ? void 0 : _j.addEventListener('click', function () {
            _this.saveAiActReviewDecision(true).catch(function (error) { return _this.setFeatureModalStatus('#nwAiActStatus', _this.errorMessage(error), true); });
        });
        (_k = this.domElement.querySelector('#nwAiActReject')) === null || _k === void 0 ? void 0 : _k.addEventListener('click', function () {
            _this.saveAiActReviewDecision(false).catch(function (error) { return _this.setFeatureModalStatus('#nwAiActStatus', _this.errorMessage(error), true); });
        });
        this.wireGovernanceModal();
        this.wireFileOverride('agents', '#nwChangeAgents', '#nwFileAgents');
        this.wireFileOverride('users', '#nwChangeUsers', '#nwFileUsers');
        this.wireFileOverride('franchise', '#nwChangeFranchise', '#nwFileFranchise');
        var onBridgeReady = function (event) {
            if (event.source === frame.contentWindow && event.data && event.data.channel === CHANNEL &&
                event.data.type === 'bridge-ready') {
                _this.initializeDashboard().catch(function (error) {
                    console.error('NW Agent Builder: dashboard startup or update check failed.', error);
                    _this.setStatus("Could not complete the dashboard startup/update check: ".concat(_this.errorMessage(error), ". The last displayed report has been kept where available."), true);
                });
            }
        };
        window.addEventListener('message', onBridgeReady);
        this.messageHandlers.push(onBridgeReady);
        frame.srcdoc = this.buildFrameDocument();
        this.checkListsReady().catch(function (error) {
            console.error('NW Agent Builder: unexpected error checking SharePoint lists.', error);
            _this.setStatus("Could not check the SharePoint lists: ".concat(_this.errorMessage(error)), true);
        });
    };
    /* ---------------- Dashboard document ---------------- */
    NwAgentBuilderWebPart.prototype.buildFrameDocument = function () {
        var _a;
        var nonce = ((_a = document.querySelector('script[nonce]')) === null || _a === void 0 ? void 0 : _a.nonce) || '';
        if (!nonce) {
            console.warn('NW Agent Builder: no page script nonce found; loading the dashboard without one.');
        }
        // Guard against a build that bundled the HTML as code instead of text.
        if (!/^\s*<(!doctype|html)/i.test(embeddedHtml_1.REPORT_HTML) || !/^\s*<script/i.test(embeddedHtml_1.BRIDGE_HTML)) {
            throw new Error('The dashboard HTML was not packaged as plain text. Rebuild with "npm run build", which embeds it first.');
        }
        var closingBody = embeddedHtml_1.REPORT_HTML.lastIndexOf('</body>');
        if (closingBody < 0) {
            throw new Error('The dashboard HTML has no closing body tag.');
        }
        var withBridge = embeddedHtml_1.REPORT_HTML.slice(0, closingBody) + embeddedHtml_1.BRIDGE_HTML + embeddedHtml_1.REPORT_HTML.slice(closingBody);
        return withBridge
            // Inline handlers are blocked by a nonce-based Content Security Policy;
            // the bridge runs them through delegated listeners instead.
            .replace(/\son(click|change)="/g, ' data-nw-on$1="')
            .replace(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi, function (_match, attributes, contents) {
            var nonceAttribute = nonce && !/\bnonce\s*=/i.test(attributes) ? " nonce=\"".concat(nonce, "\"") : '';
            return "<script".concat(attributes).concat(nonceAttribute, ">").concat(contents, "</script>");
        });
    };
    NwAgentBuilderWebPart.prototype.postToFrame = function (message, replyTypes, timeoutMs) {
        var frame = this.frame;
        if (!frame || !frame.contentWindow) {
            return Promise.reject(new Error('The dashboard is not ready yet.'));
        }
        var contentWindow = frame.contentWindow;
        var requestId = "".concat(Date.now(), "-").concat(Math.random().toString(36).slice(2));
        return new Promise(function (resolve, reject) {
            var timer = window.setTimeout(function () {
                window.removeEventListener('message', onMessage);
                reject(new Error('The dashboard did not respond. Refresh the data and try again.'));
            }, timeoutMs);
            function onMessage(event) {
                var data = event.data || {};
                if (event.source !== contentWindow || data.channel !== CHANNEL || data.requestId !== requestId ||
                    replyTypes.indexOf(data.type) < 0) {
                    return;
                }
                window.clearTimeout(timer);
                window.removeEventListener('message', onMessage);
                if (/error$/.test(data.type)) {
                    reject(new Error(String(data.message || 'The dashboard reported an error.')));
                }
                else {
                    resolve(data);
                }
            }
            window.addEventListener('message', onMessage);
            contentWindow.postMessage(tslib_1.__assign(tslib_1.__assign({}, message), { channel: CHANNEL, requestId: requestId }), '*');
        });
    };
    /* ---------------- Loading data ---------------- */
    NwAgentBuilderWebPart.prototype.refreshData = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var kinds, results, reply, snapshotMessage, error_1, used, sourceDates, error_2;
            var _this = this;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        if (this.busy) {
                            return [2 /*return*/];
                        }
                        this.busy = true;
                        this.setButtonsDisabled(true);
                        this.setStatus('Refreshing dashboard data from SharePoint…');
                        _a.label = 1;
                    case 1:
                        _a.trys.push([1, 10, 11, 12]);
                        kinds = ['agents', 'users', 'franchise'];
                        return [4 /*yield*/, Promise.all(kinds.map(function (kind) { return _this.getLatestCsv(kind, kind !== 'agents'); }))];
                    case 2:
                        results = _a.sent();
                        this.sources = {};
                        results.forEach(function (source) {
                            if (source) {
                                _this.sources[source.kind] = source;
                            }
                        });
                        this.agentSourceOverridden = false;
                        this.reportFilterOverride = undefined;
                        this.reportGeneratedAt = new Date().toISOString();
                        this.setStatus('Exports downloaded. Recalculating the dashboard report; the current report remains visible…');
                        return [4 /*yield*/, this.sendSourcesToFrame()];
                    case 3:
                        reply = _a.sent();
                        this.reportGeneratedAt = new Date().toISOString();
                        return [4 /*yield*/, this.postToFrame({ type: 'report-timestamp', generatedAt: this.reportGeneratedAt }, ['timestamp-updated'], 10000)];
                    case 4:
                        _a.sent();
                        snapshotMessage = '';
                        _a.label = 5;
                    case 5:
                        _a.trys.push([5, 7, , 8]);
                        return [4 /*yield*/, this.saveDashboardSnapshot()];
                    case 6:
                        _a.sent();
                        return [3 /*break*/, 8];
                    case 7:
                        error_1 = _a.sent();
                        snapshotMessage = " The report is updated here, but the shared snapshot could not be saved: ".concat(this.errorMessage(error_1));
                        return [3 /*break*/, 8];
                    case 8:
                        used = kinds.filter(function (kind) { return _this.sources[kind]; })
                            .map(function (kind) { return "".concat(SOURCE_LABELS[kind], ": ").concat(_this.sources[kind].name); });
                        sourceDates = kinds.filter(function (kind) { return _this.sources[kind]; })
                            .map(function (kind) { return "".concat(SOURCE_LABELS[kind], " updated ").concat(new Date(_this.sources[kind].modifiedAt).toLocaleString('en-GB')); });
                        this.setStatus("Report generated ".concat(new Date(this.reportGeneratedAt).toLocaleString('en-GB'), " \u00B7 ") +
                            "".concat(reply.agents.toLocaleString('en-GB'), " Agent Builder agents \u00B7 ") +
                            (reply.note ? "".concat(reply.note, " \u00B7 ") : '') + "Sources: ".concat(used.join(' · '), ". ") + sourceDates.join(' · ') +
                            (snapshotMessage ? " \u00B7".concat(snapshotMessage) : ' · Shared report snapshot saved.'));
                        return [4 /*yield*/, this.maybeAutoSync()];
                    case 9:
                        _a.sent();
                        return [3 /*break*/, 12];
                    case 10:
                        error_2 = _a.sent();
                        console.error('NW Agent Builder: could not load SharePoint data.', error_2);
                        this.setStatus("Could not refresh the SharePoint exports: ".concat(this.errorMessage(error_2), ". The previously displayed report remains available."), true);
                        return [3 /*break*/, 12];
                    case 11:
                        this.busy = false;
                        this.setButtonsDisabled(false);
                        return [7 /*endfinally*/];
                    case 12: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.sendSourcesToFrame = function () {
        var _this = this;
        var _a;
        var sources = ['agents', 'users', 'franchise']
            .filter(function (kind) { return _this.sources[kind]; })
            .map(function (kind) { return ({
            kind: kind,
            name: _this.sources[kind].name,
            modifiedAt: _this.sources[kind].modifiedAt,
            text: _this.sources[kind].text
        }); });
        return this.postToFrame({
            type: 'load-sharepoint',
            sources: sources,
            agentBuilderOnly: (_a = this.reportFilterOverride) !== null && _a !== void 0 ? _a : this.properties.agentBuilderOnly !== false,
            generatedAt: this.reportGeneratedAt || new Date().toISOString()
        }, ['load-complete', 'load-error'], 600000);
    };
    NwAgentBuilderWebPart.prototype.initializeDashboard = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var snapshotLoaded;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0: return [4 /*yield*/, this.loadLastSuccessfulSync()];
                    case 1:
                        _a.sent();
                        return [4 /*yield*/, this.loadDashboardSnapshot()];
                    case 2:
                        snapshotLoaded = _a.sent();
                        if (!!snapshotLoaded) return [3 /*break*/, 7];
                        if (!this.properties.folderLoading) return [3 /*break*/, 4];
                        return [4 /*yield*/, this.refreshData()];
                    case 3:
                        _a.sent();
                        return [3 /*break*/, 6];
                    case 4: return [4 /*yield*/, this.postToFrame({ type: 'show-loading', message: 'No shared report yet. Choose an Agent export using the toolbar, optionally add Active users and Franchise data, then Save shared report.' }, ['status-shown'], 10000)];
                    case 5:
                        _a.sent();
                        this.setStatus('No saved report yet. Upload the datasets, then select Save shared report. A site owner can run Set up lists & folders first.');
                        _a.label = 6;
                    case 6: return [2 /*return*/];
                    case 7:
                        if (!this.properties.folderLoading) return [3 /*break*/, 9];
                        return [4 /*yield*/, this.refreshIfExportsChanged()];
                    case 8:
                        _a.sent();
                        _a.label = 9;
                    case 9: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.loadDashboardSnapshot = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var snapshotPath, url, response, snapshot, _a, _b, _c, error_3, reply, generated, files;
            var _this = this;
            return tslib_1.__generator(this, function (_d) {
                switch (_d.label) {
                    case 0:
                        if (this.busy) {
                            return [2 /*return*/, false];
                        }
                        this.busy = true;
                        this.setButtonsDisabled(true);
                        this.setStatus('Checking for the latest saved report…');
                        _d.label = 1;
                    case 1:
                        _d.trys.push([1, , 8, 9]);
                        snapshotPath = this.dashboardSnapshotPath();
                        url = "".concat(this.context.pageContext.web.absoluteUrl, "/_api/web/GetFileByServerRelativePath(decodedUrl=@f)/$value") +
                            "?@f='".concat(encodeURIComponent(snapshotPath.replace(/'/g, '\'\'')), "'&snapshot=").concat(Date.now());
                        return [4 /*yield*/, this.spGet(url, 'application/json,*/*')];
                    case 2:
                        response = _d.sent();
                        if (response.status === 404) {
                            return [2 /*return*/, false];
                        }
                        if (!response.ok) {
                            throw new Error("SharePoint returned ".concat(response.status, " while reading \"").concat(DASHBOARD_SNAPSHOT_FILE, "\"."));
                        }
                        snapshot = void 0;
                        _d.label = 3;
                    case 3:
                        _d.trys.push([3, 5, , 6]);
                        _b = (_a = JSON).parse;
                        _c = decodeCsv;
                        return [4 /*yield*/, response.arrayBuffer()];
                    case 4:
                        snapshot = _b.apply(_a, [_c.apply(void 0, [_d.sent()])]);
                        return [3 /*break*/, 6];
                    case 5:
                        error_3 = _d.sent();
                        throw new Error("The saved report snapshot is invalid JSON: ".concat(this.errorMessage(error_3), "."));
                    case 6:
                        if (snapshot.schemaVersion !== 1 || !Array.isArray(snapshot.sources) ||
                            !snapshot.sources.some(function (source) { return source && source.kind === 'agents' && typeof source.text === 'string'; })) {
                            throw new Error('The saved report snapshot has an unsupported format or no agent export. Click Refresh data to replace it.');
                        }
                        this.sources = {};
                        snapshot.sources.forEach(function (source) {
                            if (source && ['agents', 'users', 'franchise'].indexOf(source.kind) >= 0 &&
                                typeof source.text === 'string' && typeof source.name === 'string') {
                                _this.sources[source.kind] = tslib_1.__assign(tslib_1.__assign({}, source), { modifiedAt: typeof source.modifiedAt === 'string' ? source.modifiedAt : '', version: typeof source.version === 'string' ? source.version : 'snapshot' });
                            }
                        });
                        if (!this.sources.agents) {
                            throw new Error('The saved report snapshot contains no agent export. Click Refresh data to replace it.');
                        }
                        this.reportGeneratedAt = snapshot.generatedAt;
                        this.agentSourceOverridden = snapshot.agentSourceOverridden === true ||
                            String(this.sources.agents.version).indexOf('local|') === 0;
                        this.reportFilterOverride = snapshot.agentBuilderOnly;
                        return [4 /*yield*/, this.sendSourcesToFrame()];
                    case 7:
                        reply = _d.sent();
                        generated = snapshot.generatedAt && !isNaN(Date.parse(snapshot.generatedAt))
                            ? new Date(snapshot.generatedAt).toLocaleString('en-GB')
                            : 'an unknown time';
                        files = ['agents', 'users', 'franchise']
                            .filter(function (kind) { return _this.sources[kind] !== undefined; })
                            .map(function (kind) { return _this.sources[kind]; })
                            .map(function (source) {
                            return "".concat(source.name, " (source updated ").concat(source.modifiedAt && !isNaN(Date.parse(source.modifiedAt))
                                ? new Date(source.modifiedAt).toLocaleString('en-GB') : 'unknown', ")");
                        });
                        this.setStatus("Showing saved report generated ".concat(generated, " \u00B7 ").concat(reply.agents.toLocaleString('en-GB'), " Agent Builder agents \u00B7 ") +
                            "".concat(files.join(' · '), ". Upload new datasets to change this report."));
                        this.reportSavedAt = snapshot.savedAt || snapshot.generatedAt;
                        this.savedReportGeneratedAt = snapshot.generatedAt;
                        this.updateReportSavedState();
                        return [2 /*return*/, true];
                    case 8:
                        this.busy = false;
                        this.setButtonsDisabled(false);
                        return [7 /*endfinally*/];
                    case 9: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.refreshIfExportsChanged = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var kinds, versions, changed;
            var _this = this;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        this.setStatus('Showing the last report. Checking SharePoint export timestamps…');
                        kinds = ['agents', 'users', 'franchise'];
                        return [4 /*yield*/, Promise.all(kinds.map(function (kind) { return _this.getLatestCsvVersion(kind, kind !== 'agents'); }))];
                    case 1:
                        versions = _a.sent();
                        changed = kinds.some(function (kind, index) {
                            var _a;
                            var latestVersion = versions[index];
                            return !!latestVersion && latestVersion !== ((_a = _this.sources[kind]) === null || _a === void 0 ? void 0 : _a.version);
                        });
                        if (!changed) {
                            this.setStatus('Showing the latest saved report. No newer export files were found.');
                            return [2 /*return*/];
                        }
                        this.setStatus('A newer export was detected. Updating the report in the background; the previous report remains visible…');
                        return [4 /*yield*/, this.refreshData()];
                    case 2:
                        _a.sent();
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.saveDashboardSnapshot = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var snapshot, folderPath, url, response, detail;
            var _this = this;
            var _a;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        if (!this.sources.agents || !this.reportGeneratedAt) {
                            throw new Error('There is no completed report to save.');
                        }
                        snapshot = {
                            schemaVersion: 1,
                            generatedAt: this.reportGeneratedAt,
                            savedAt: new Date().toISOString(),
                            agentBuilderOnly: (_a = this.reportFilterOverride) !== null && _a !== void 0 ? _a : this.properties.agentBuilderOnly !== false,
                            agentSourceOverridden: this.agentSourceOverridden,
                            sources: ['agents', 'users', 'franchise']
                                .filter(function (kind) { return _this.sources[kind] !== undefined; })
                                .map(function (kind) { return _this.sources[kind]; })
                        };
                        folderPath = this.dashboardSnapshotFolderPath();
                        url = "".concat(this.context.pageContext.web.absoluteUrl, "/_api/web/GetFolderByServerRelativePath(decodedUrl=@p)") +
                            "/Files/AddUsingPath(DecodedUrl=@f,overwrite=true)?@p='".concat(encodeURIComponent(folderPath.replace(/'/g, '\'\'')), "'") +
                            "&@f='".concat(encodeURIComponent(DASHBOARD_SNAPSHOT_FILE), "'");
                        return [4 /*yield*/, this.spPost(url, {
                                headers: {
                                    Accept: 'application/json;odata=nometadata',
                                    'Content-Type': 'application/octet-stream'
                                },
                                body: new Blob([JSON.stringify(snapshot)], { type: 'application/json' })
                            })];
                    case 1:
                        response = _b.sent();
                        if (!!response.ok) return [3 /*break*/, 3];
                        return [4 /*yield*/, response.text()];
                    case 2:
                        detail = _b.sent();
                        throw new Error("SharePoint returned ".concat(response.status, " while saving \"").concat(DASHBOARD_SNAPSHOT_FILE, "\". ") +
                            "Users who refresh need permission to add or replace files in \"".concat(folderPath, "\". ").concat(detail.slice(0, 250)));
                    case 3:
                        this.reportSavedAt = snapshot.savedAt;
                        this.savedReportGeneratedAt = this.reportGeneratedAt;
                        this.updateReportSavedState();
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.updateReportSavedState = function () {
        var element = this.domElement.querySelector('#nwReportSavedState');
        if (element) {
            element.textContent = this.reportSavedAt
                ? "Shared report saved: ".concat(new Date(this.reportSavedAt).toLocaleString('en-GB')) +
                    (this.savedReportGeneratedAt !== this.reportGeneratedAt ? ' (current uploads not saved)' : '')
                : 'Shared report: not saved';
        }
    };
    NwAgentBuilderWebPart.prototype.loadLastSuccessfulSync = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var element, history_1, field, response, result, timestamp, error_4;
            var _a, _b;
            return tslib_1.__generator(this, function (_c) {
                switch (_c.label) {
                    case 0:
                        element = this.domElement.querySelector('#nwLastSyncState');
                        _c.label = 1;
                    case 1:
                        _c.trys.push([1, 5, , 6]);
                        return [4 /*yield*/, this.resolveList('history')];
                    case 2:
                        history_1 = _c.sent();
                        if (!history_1.fields.SyncedOn) {
                            if (element) {
                                element.textContent = 'Last successful list sync: none (set up lists first)';
                            }
                            return [2 /*return*/];
                        }
                        field = history_1.fields.SyncedOn.entityName;
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(history_1.title), "/items?$select=").concat(field, "&$orderby=Id desc&$top=1"))];
                    case 3:
                        response = _c.sent();
                        if (!response.ok) {
                            throw new Error("SharePoint returned ".concat(response.status));
                        }
                        return [4 /*yield*/, response.json()];
                    case 4:
                        result = _c.sent();
                        timestamp = String(((_b = (_a = result.value) === null || _a === void 0 ? void 0 : _a[0]) === null || _b === void 0 ? void 0 : _b[field]) || '');
                        if (element) {
                            element.textContent = "Last successful list sync: ".concat(timestamp ? new Date(timestamp).toLocaleString('en-GB') : 'never');
                        }
                        return [3 /*break*/, 6];
                    case 5:
                        error_4 = _c.sent();
                        console.error('NW Agent Builder: could not read sync history.', error_4);
                        if (element) {
                            element.textContent = "Last successful list sync: unavailable (".concat(this.errorMessage(error_4), ")");
                        }
                        return [3 /*break*/, 6];
                    case 6: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.dashboardSnapshotPath = function () {
        return "".concat(this.dashboardSnapshotFolderPath(), "/").concat(DASHBOARD_SNAPSHOT_FILE);
    };
    NwAgentBuilderWebPart.prototype.dashboardSnapshotFolderPath = function () {
        var web = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
        var root = (this.properties.sourceFolder || 'Shared Documents/Agent Builder Dashboard')
            .replace(/^\/+|\/+$/g, '');
        return "".concat(web, "/").concat(root);
    };
    NwAgentBuilderWebPart.prototype.sourceFolderPath = function (kind) {
        var web = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
        var root = (this.properties.sourceFolder || 'Shared Documents/Agent Builder Dashboard')
            .replace(/^\/+|\/+$/g, '');
        return "".concat(web, "/").concat(root, "/").concat(SOURCE_SUBFOLDERS[kind]);
    };
    NwAgentBuilderWebPart.prototype.getLatestCsv = function (kind, optional) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var web, folderPath, listUrl, listing, files, latest, fileUrl, content, _a;
            var _b;
            return tslib_1.__generator(this, function (_c) {
                switch (_c.label) {
                    case 0:
                        web = this.context.pageContext.web.absoluteUrl;
                        folderPath = this.sourceFolderPath(kind);
                        listUrl = "".concat(web, "/_api/web/GetFolderByServerRelativePath(decodedUrl=@f)/Files") +
                            "?@f='".concat(encodeURIComponent(folderPath.replace(/'/g, '\'\'')), "'&$select=Name,TimeLastModified,ServerRelativeUrl");
                        return [4 /*yield*/, this.spGet(listUrl)];
                    case 1:
                        listing = _c.sent();
                        if (!listing.ok) {
                            if (optional && listing.status === 404) {
                                return [2 /*return*/, undefined];
                            }
                            throw new Error("SharePoint returned ".concat(listing.status, " while listing \"").concat(folderPath, "\".") +
                                (listing.status === 404 ? ' Create the folder or use "Set up lists & folders".' : ''));
                        }
                        return [4 /*yield*/, listing.json()];
                    case 2:
                        files = ((_c.sent()).value || []);
                        latest = sortNewestFirst(files.filter(function (file) { return /\.csv$/i.test(file.Name); }))[0];
                        if (!latest) {
                            if (optional) {
                                return [2 /*return*/, undefined];
                            }
                            throw new Error("No CSV file was found in \"".concat(folderPath, "\". Save the Agent 365 export (filtered to Agent Builder) there."));
                        }
                        fileUrl = "".concat(web, "/_api/web/GetFileByServerRelativePath(decodedUrl=@f)/$value") +
                            "?@f='".concat(encodeURIComponent(latest.ServerRelativeUrl.replace(/'/g, '\'\'')), "'");
                        return [4 /*yield*/, this.spGet(fileUrl, 'text/csv,*/*')];
                    case 3:
                        content = _c.sent();
                        if (!content.ok) {
                            throw new Error("SharePoint returned ".concat(content.status, " while reading \"").concat(latest.Name, "\"."));
                        }
                        _b = {
                            kind: kind,
                            name: latest.Name,
                            modifiedAt: latest.TimeLastModified
                        };
                        _a = decodeCsv;
                        return [4 /*yield*/, content.arrayBuffer()];
                    case 4: return [2 /*return*/, (_b.text = _a.apply(void 0, [_c.sent()]),
                            _b.version = "".concat(latest.ServerRelativeUrl, "|").concat(latest.TimeLastModified),
                            _b)];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.getLatestCsvVersion = function (kind, optional) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var web, folderPath, listUrl, listing, files, latest;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        web = this.context.pageContext.web.absoluteUrl;
                        folderPath = this.sourceFolderPath(kind);
                        listUrl = "".concat(web, "/_api/web/GetFolderByServerRelativePath(decodedUrl=@f)/Files") +
                            "?@f='".concat(encodeURIComponent(folderPath.replace(/'/g, '\'\'')), "'&$select=Name,TimeLastModified,ServerRelativeUrl");
                        return [4 /*yield*/, this.spGet(listUrl)];
                    case 1:
                        listing = _a.sent();
                        if (!listing.ok) {
                            if (optional && listing.status === 404) {
                                return [2 /*return*/, undefined];
                            }
                            throw new Error("SharePoint returned ".concat(listing.status, " while checking \"").concat(folderPath, "\".") +
                                (listing.status === 404 ? ' Create the folder or use "Set up lists & folders".' : ''));
                        }
                        return [4 /*yield*/, listing.json()];
                    case 2:
                        files = ((_a.sent()).value || []);
                        latest = sortNewestFirst(files.filter(function (file) { return /\.csv$/i.test(file.Name); }))[0];
                        if (!latest) {
                            if (optional) {
                                return [2 /*return*/, undefined];
                            }
                            throw new Error("No CSV file was found in \"".concat(folderPath, "\"."));
                        }
                        return [2 /*return*/, "".concat(latest.ServerRelativeUrl, "|").concat(latest.TimeLastModified)];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.wireFileOverride = function (kind, buttonSelector, inputSelector) {
        var _this = this;
        var button = this.domElement.querySelector(buttonSelector);
        var input = this.domElement.querySelector(inputSelector);
        if (!button || !input) {
            return;
        }
        button.addEventListener('click', function () {
            input.value = '';
            input.click();
        });
        input.addEventListener('change', function () {
            var file = input.files && input.files[0];
            if (!file) {
                return;
            }
            (function () { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                var previousSources, previousGeneratedAt, previousOverride, previousFilterOverride, text, _a, reply, error_5;
                return tslib_1.__generator(this, function (_b) {
                    switch (_b.label) {
                        case 0:
                            if (this.busy) {
                                throw new Error('Wait for the current operation before choosing another file.');
                            }
                            this.busy = true;
                            this.setButtonsDisabled(true);
                            previousSources = tslib_1.__assign({}, this.sources);
                            previousGeneratedAt = this.reportGeneratedAt;
                            previousOverride = this.agentSourceOverridden;
                            previousFilterOverride = this.reportFilterOverride;
                            this.setStatus("Reading ".concat(file.name, "\u2026"));
                            _b.label = 1;
                        case 1:
                            _b.trys.push([1, 4, 5, 6]);
                            _a = decodeCsv;
                            return [4 /*yield*/, file.arrayBuffer()];
                        case 2:
                            text = _a.apply(void 0, [_b.sent()]);
                            this.sources[kind] = {
                                kind: kind,
                                name: "".concat(file.name, " (local)"),
                                modifiedAt: new Date(file.lastModified).toISOString(),
                                text: text,
                                version: "local|".concat(file.name, "|").concat(file.lastModified)
                            };
                            if (kind === 'agents') {
                                this.agentSourceOverridden = true;
                            }
                            if (!this.sources.agents) {
                                this.setStatus("".concat(file.name, " selected. Upload an Agent export to generate the report, then Save shared report."));
                                return [2 /*return*/];
                            }
                            this.reportFilterOverride = undefined;
                            this.reportGeneratedAt = new Date().toISOString();
                            return [4 /*yield*/, this.sendSourcesToFrame()];
                        case 3:
                            reply = _b.sent();
                            this.updateReportSavedState();
                            this.setStatus("Using ".concat(file.name, " for ").concat(SOURCE_LABELS[kind].toLowerCase(), " ") +
                                "(".concat(reply.agents.toLocaleString('en-GB'), " agents). Select Save shared report to retain these datasets in SharePoint.") + (reply.note ? " ".concat(reply.note) : ''));
                            return [3 /*break*/, 6];
                        case 4:
                            error_5 = _b.sent();
                            this.sources = previousSources;
                            this.reportGeneratedAt = previousGeneratedAt;
                            this.agentSourceOverridden = previousOverride;
                            this.reportFilterOverride = previousFilterOverride;
                            this.setStatus("Could not use ".concat(file.name, ": ").concat(this.errorMessage(error_5)), true);
                            return [3 /*break*/, 6];
                        case 5:
                            this.busy = false;
                            this.setButtonsDisabled(false);
                            return [7 /*endfinally*/];
                        case 6: return [2 /*return*/];
                    }
                });
            }); })().catch(function (error) {
                console.error("NW Agent Builder: unexpected error reading ".concat(file.name, "."), error);
                _this.setStatus("Could not use ".concat(file.name, ": ").concat(_this.errorMessage(error)), true);
            });
        });
    };
    /* ---------------- Sync to SharePoint lists ---------------- */
    NwAgentBuilderWebPart.prototype.maybeAutoSync = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var _a, history_2, field, synced, url, response, last, _b, error_6;
            return tslib_1.__generator(this, function (_c) {
                switch (_c.label) {
                    case 0:
                        if (!this.properties.autoSync || this.autoSyncChecked || this.agentSourceOverridden || !this.sources.agents) {
                            return [2 /*return*/];
                        }
                        this.autoSyncChecked = true;
                        _c.label = 1;
                    case 1:
                        _c.trys.push([1, 10, , 11]);
                        _a = !this.isSyncAllowedHere();
                        if (_a) return [3 /*break*/, 3];
                        return [4 /*yield*/, this.canEditLists()];
                    case 2:
                        _a = !(_c.sent());
                        _c.label = 3;
                    case 3:
                        if (_a) {
                            return [2 /*return*/];
                        }
                        return [4 /*yield*/, this.resolveList('history')];
                    case 4:
                        history_2 = _c.sent();
                        if (history_2.missing.length) {
                            return [2 /*return*/];
                        }
                        field = history_2.fields.AgentExportVersion;
                        synced = history_2.fields.SyncedOn;
                        url = "".concat(this.listEndpoint(history_2.title), "/items?$select=").concat(field.internalName) +
                            "&$orderby=".concat(synced.internalName, " desc&$top=1");
                        return [4 /*yield*/, this.spGet(url)];
                    case 5:
                        response = _c.sent();
                        if (!response.ok) return [3 /*break*/, 7];
                        return [4 /*yield*/, response.json()];
                    case 6:
                        _b = ((_c.sent()).value || [])[0];
                        return [3 /*break*/, 8];
                    case 7:
                        _b = undefined;
                        _c.label = 8;
                    case 8:
                        last = _b;
                        if (last && last[field.internalName] === this.sources.agents.version) {
                            return [2 /*return*/];
                        }
                        return [4 /*yield*/, this.syncToLists(true)];
                    case 9:
                        _c.sent();
                        return [3 /*break*/, 11];
                    case 10:
                        error_6 = _c.sent();
                        console.warn('NW Agent Builder: automatic sync check failed.', error_6);
                        return [3 /*break*/, 11];
                    case 11: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.isSyncAllowedHere = function () {
        var allowed = (this.properties.allowedSiteUrl || '').trim().replace(/\/+$/, '').toLowerCase();
        var current = this.context.pageContext.web.absoluteUrl.replace(/\/+$/, '').toLowerCase();
        return !allowed || allowed === current;
    };
    NwAgentBuilderWebPart.prototype.canEditLists = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var title, response, permissions, low;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        title = this.listTitle('register');
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(title), "?$select=EffectiveBasePermissions"))];
                    case 1:
                        response = _a.sent();
                        if (!response.ok) {
                            return [2 /*return*/, false];
                        }
                        return [4 /*yield*/, response.json()];
                    case 2:
                        permissions = (_a.sent()).EffectiveBasePermissions || {};
                        low = Number(permissions.Low || 0);
                        // AddListItems (0x2) and EditListItems (0x4).
                        return [2 /*return*/, (low & 0x2) === 0x2 && (low & 0x4) === 0x4];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.syncToLists = function (automatic) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var started, counters, notes, reply, error_7, payload_1, completeExport, _a, register_1, actions_1, history_3, missing, now_1, sourceFile_1, registerColumns, registerItems, registerById_1, syncColumns_1, seen_1, absent_1, actionItems, actionsByKey_1, actionColumns_1, openKeys_1, fixed_1, user, snapshot, seconds, error_8;
            var _this = this;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        if (!automatic && this.busy) {
                            return [2 /*return*/];
                        }
                        if (!this.isSyncAllowedHere()) {
                            this.setStatus("Syncing is restricted to ".concat(this.properties.allowedSiteUrl, "."), true);
                            return [2 /*return*/];
                        }
                        this.busy = true;
                        this.setButtonsDisabled(true);
                        started = new Date();
                        counters = {
                            agentsAdded: 0, agentsUpdated: 0, agentsUnchanged: 0, agentsAbsent: 0,
                            actionsOpened: 0, actionsReopened: 0, actionsResolved: 0, actionsUpdated: 0
                        };
                        notes = [];
                        _b.label = 1;
                    case 1:
                        _b.trys.push([1, 17, 18, 19]);
                        this.setStatus("".concat(automatic ? 'A newer agent export was found. ' : '', "Preparing the dashboard results\u2026"));
                        reply = void 0;
                        _b.label = 2;
                    case 2:
                        _b.trys.push([2, 4, , 5]);
                        return [4 /*yield*/, this.postToFrame({ type: 'publish-request' }, ['publish-data', 'publish-error'], 60000)];
                    case 3:
                        reply = _b.sent();
                        return [3 /*break*/, 5];
                    case 4:
                        error_7 = _b.sent();
                        this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error_7), true);
                        throw error_7;
                    case 5:
                        payload_1 = reply.payload;
                        if (!payload_1 || !Array.isArray(payload_1.records) || !payload_1.records.length) {
                            throw new Error('The dashboard returned no agents with an Agent ID (Title ID). Nothing was synced.');
                        }
                        if (payload_1.skippedNoId) {
                            notes.push("".concat(payload_1.skippedNoId, " agents without a Title ID were skipped"));
                        }
                        if (payload_1.duplicateIds) {
                            notes.push("".concat(payload_1.duplicateIds, " duplicate Title ID rows were merged (newest kept)"));
                        }
                        if (payload_1.platformNote) {
                            notes.push(payload_1.platformNote.replace(/\.+$/, ''));
                        }
                        completeExport = !this.agentSourceOverridden;
                        if (!completeExport) {
                            notes.push('a local agent file was used, so agents missing from it were not marked as removed and fixed actions were not resolved');
                        }
                        this.setStatus('Checking the SharePoint lists and columns…');
                        return [4 /*yield*/, Promise.all([
                                this.resolveList('register'), this.resolveList('actions'), this.resolveList('history')
                            ])];
                    case 6:
                        _a = _b.sent(), register_1 = _a[0], actions_1 = _a[1], history_3 = _a[2];
                        missing = [register_1, actions_1, history_3].filter(function (list) { return list.missing.length; });
                        if (missing.length) {
                            this.showSetupButton(true);
                            throw new Error(missing.map(function (list) { return "\"".concat(list.title, "\" is missing ").concat(list.missing.join(', ')); }).join('; ') +
                                '. Use "Set up lists & folders" (site owner) or run the provisioning script, then sync again.');
                        }
                        now_1 = started.toISOString();
                        sourceFile_1 = this.sources.agents ? this.sources.agents.name : '';
                        /* Register */
                        this.setStatus('Reading the current register…');
                        registerColumns = ['AgentId', 'SyncHash', 'InLatestExport'];
                        if (register_1.fields.GovernanceDecision) {
                            registerColumns.push('GovernanceDecision');
                        }
                        return [4 /*yield*/, this.getAllItems(register_1, registerColumns)];
                    case 7:
                        registerItems = _b.sent();
                        registerById_1 = {};
                        registerItems.forEach(function (item) {
                            var key = String(item.AgentId || '').trim().toLowerCase();
                            if (key && !registerById_1[key]) {
                                registerById_1[key] = item;
                            }
                        });
                        syncColumns_1 = listSchema_1.REGISTER_LIST_SPEC.columns.filter(function (column) { return column.owner === 'sync' &&
                            ['SyncHash', 'InLatestExport', 'LastUpdatedBySync', 'SourceFile'].indexOf(column.name) < 0; });
                        seen_1 = {};
                        return [4 /*yield*/, this.runPool(payload_1.records, function (record) { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                                var key, values, hash, existing;
                                return tslib_1.__generator(this, function (_a) {
                                    switch (_a.label) {
                                        case 0:
                                            key = record.AgentId.trim().toLowerCase();
                                            seen_1[key] = true;
                                            values = { Title: record.Agent };
                                            syncColumns_1.forEach(function (column) {
                                                values[column.name] = record[column.name] === undefined ? null : record[column.name];
                                            });
                                            hash = hashText(JSON.stringify(values));
                                            existing = registerById_1[key];
                                            if (existing && existing.SyncHash === hash && existing.InLatestExport === true) {
                                                counters.agentsUnchanged++;
                                                return [2 /*return*/];
                                            }
                                            values.SyncHash = hash;
                                            values.InLatestExport = true;
                                            values.LastUpdatedBySync = now_1;
                                            values.SourceFile = sourceFile_1;
                                            if (!existing) return [3 /*break*/, 2];
                                            return [4 /*yield*/, this.saveItem(register_1, values, existing.Id)];
                                        case 1:
                                            _a.sent();
                                            counters.agentsUpdated++;
                                            return [3 /*break*/, 4];
                                        case 2:
                                            values.FirstSeenOn = now_1;
                                            return [4 /*yield*/, this.saveItem(register_1, values)];
                                        case 3:
                                            _a.sent();
                                            counters.agentsAdded++;
                                            _a.label = 4;
                                        case 4: return [2 /*return*/];
                                    }
                                });
                            }); }, function (done) { return _this.setStatus("Syncing the register\u2026 ".concat(done, " of ").concat(payload_1.records.length, " agents")); })];
                    case 8:
                        _b.sent();
                        if (!completeExport) return [3 /*break*/, 10];
                        absent_1 = registerItems.filter(function (item) { return item.InLatestExport === true &&
                            !seen_1[String(item.AgentId || '').trim().toLowerCase()]; });
                        return [4 /*yield*/, this.runPool(absent_1, function (item) { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                                return tslib_1.__generator(this, function (_a) {
                                    switch (_a.label) {
                                        case 0: return [4 /*yield*/, this.saveItem(register_1, { InLatestExport: false, LastUpdatedBySync: now_1 }, item.Id)];
                                        case 1:
                                            _a.sent();
                                            counters.agentsAbsent++;
                                            return [2 /*return*/];
                                    }
                                });
                            }); }, function (done) { return _this.setStatus("Marking agents no longer in the export\u2026 ".concat(done, " of ").concat(absent_1.length)); })];
                    case 9:
                        _b.sent();
                        _b.label = 10;
                    case 10:
                        /* Actions */
                        this.setStatus('Reading the current actions…');
                        return [4 /*yield*/, this.getAllItems(actions_1, ['ActionKey', 'ActionStatus', 'SyncHash'])];
                    case 11:
                        actionItems = _b.sent();
                        actionsByKey_1 = {};
                        actionItems.forEach(function (item) {
                            var key = String(item.ActionKey || '').trim().toLowerCase();
                            if (key && !actionsByKey_1[key]) {
                                actionsByKey_1[key] = item;
                            }
                        });
                        actionColumns_1 = listSchema_1.ACTIONS_LIST_SPEC.columns.filter(function (column) { return column.owner === 'sync' &&
                            ['SyncHash', 'ActionStatus', 'ResolvedDetectedOn', 'ReopenedOn'].indexOf(column.name) < 0; });
                        openKeys_1 = {};
                        return [4 /*yield*/, this.runPool(payload_1.actions, function (action) { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                                var key, values, linkedRegisterItem, hash, existing, status, reopen;
                                return tslib_1.__generator(this, function (_a) {
                                    switch (_a.label) {
                                        case 0:
                                            key = action.ActionKey.trim().toLowerCase();
                                            openKeys_1[key] = true;
                                            values = { Title: "".concat(action.AgentName, " \u2013 ").concat(action.Finding) };
                                            actionColumns_1.forEach(function (column) {
                                                values[column.name] = action[column.name] === undefined ? null : action[column.name];
                                            });
                                            linkedRegisterItem = registerById_1[action.AgentId.trim().toLowerCase()];
                                            values.GovernanceDecision = String((linkedRegisterItem === null || linkedRegisterItem === void 0 ? void 0 : linkedRegisterItem.GovernanceDecision) || 'Not reviewed');
                                            hash = hashText(JSON.stringify(values));
                                            existing = actionsByKey_1[key];
                                            if (!!existing) return [3 /*break*/, 2];
                                            values.SyncHash = hash;
                                            values.ActionStatus = STATUS_OPEN;
                                            values.Priority = action.Priority;
                                            values.FirstDetected = now_1;
                                            return [4 /*yield*/, this.saveItem(actions_1, values)];
                                        case 1:
                                            _a.sent();
                                            counters.actionsOpened++;
                                            return [2 /*return*/];
                                        case 2:
                                            status = String(existing.ActionStatus || '');
                                            reopen = status === STATUS_RESOLVED || status === STATUS_CLOSED;
                                            if (existing.SyncHash === hash && !reopen) {
                                                return [2 /*return*/];
                                            }
                                            values.SyncHash = hash;
                                            if (reopen) {
                                                values.ActionStatus = STATUS_OPEN;
                                                values.ReopenedOn = now_1;
                                                counters.actionsReopened++;
                                            }
                                            else {
                                                counters.actionsUpdated++;
                                            }
                                            return [4 /*yield*/, this.saveItem(actions_1, values, existing.Id)];
                                        case 3:
                                            _a.sent();
                                            return [2 /*return*/];
                                    }
                                });
                            }); }, function (done) { return _this.setStatus("Syncing the action tracker\u2026 ".concat(done, " of ").concat(payload_1.actions.length, " findings")); })];
                    case 12:
                        _b.sent();
                        if (!completeExport) return [3 /*break*/, 14];
                        fixed_1 = actionItems.filter(function (item) {
                            var status = String(item.ActionStatus || '');
                            return (status === STATUS_OPEN || status === STATUS_IN_PROGRESS) &&
                                !openKeys_1[String(item.ActionKey || '').trim().toLowerCase()];
                        });
                        return [4 /*yield*/, this.runPool(fixed_1, function (item) { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                                return tslib_1.__generator(this, function (_a) {
                                    switch (_a.label) {
                                        case 0: return [4 /*yield*/, this.saveItem(actions_1, { ActionStatus: STATUS_RESOLVED, ResolvedDetectedOn: now_1 }, item.Id)];
                                        case 1:
                                            _a.sent();
                                            counters.actionsResolved++;
                                            return [2 /*return*/];
                                    }
                                });
                            }); }, function (done) { return _this.setStatus("Marking fixed findings\u2026 ".concat(done, " of ").concat(fixed_1.length)); })];
                    case 13:
                        _b.sent();
                        _b.label = 14;
                    case 14:
                        user = this.context.pageContext.user;
                        snapshot = tslib_1.__assign(tslib_1.__assign({}, payload_1.snapshot), { Title: "Sync ".concat(started.toLocaleString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' })), SyncedOn: new Date().toISOString(), SyncedBy: "".concat(user.displayName, " (").concat(user.loginName || user.email, ")"), CompleteExport: completeExport, AgentsAdded: counters.agentsAdded, AgentsUpdated: counters.agentsUpdated, AgentsUnchanged: counters.agentsUnchanged, AgentsNoLongerInExport: counters.agentsAbsent, ActionsOpened: counters.actionsOpened, ActionsReopened: counters.actionsReopened, ActionsResolved: counters.actionsResolved, AgentExportVersion: this.sources.agents ? this.sources.agents.version : '', SyncNotes: notes.join('; ') });
                        return [4 /*yield*/, this.saveItem(history_3, snapshot)];
                    case 15:
                        _b.sent();
                        return [4 /*yield*/, this.loadLastSuccessfulSync()];
                    case 16:
                        _b.sent();
                        delete this.governanceFilterOptions.register;
                        delete this.governanceFilterOptions.actions;
                        seconds = Math.round((Date.now() - started.getTime()) / 1000);
                        this.setStatus("".concat(automatic ? 'Automatic sync complete' : 'Sync complete', " in ").concat(seconds, "s: ") +
                            "".concat(payload_1.records.length.toLocaleString('en-GB'), " agents (").concat(counters.agentsAdded, " new, ") +
                            "".concat(counters.agentsUpdated, " updated, ").concat(counters.agentsUnchanged, " unchanged") +
                            (completeExport ? ", ".concat(counters.agentsAbsent, " no longer in the export") : '') + '); ' +
                            "actions: ".concat(counters.actionsOpened, " opened, ").concat(counters.actionsReopened, " reopened, ") +
                            "".concat(counters.actionsResolved, " marked \"").concat(STATUS_RESOLVED, "\".") +
                            (notes.length ? " Notes: ".concat(notes.join('; '), ".") : ''));
                        return [3 /*break*/, 19];
                    case 17:
                        error_8 = _b.sent();
                        console.error('NW Agent Builder: sync stopped.', error_8);
                        this.setStatus("Sync stopped: ".concat(this.errorMessage(error_8), " (").concat(counters.agentsAdded + counters.agentsUpdated, " ") +
                            "register items and ".concat(counters.actionsOpened + counters.actionsReopened + counters.actionsResolved + counters.actionsUpdated, " ") +
                            'actions were written before it stopped; running the sync again is safe).', true);
                        return [3 /*break*/, 19];
                    case 18:
                        this.busy = false;
                        this.setButtonsDisabled(false);
                        return [7 /*endfinally*/];
                    case 19: return [2 /*return*/];
                }
            });
        });
    };
    /* ---------------- Governance register and action tracker ---------------- */
    NwAgentBuilderWebPart.prototype.wireGovernanceModal = function () {
        var _this = this;
        var _a, _b, _c, _d, _e, _f;
        var modal = this.domElement.querySelector('#nwGovernanceModal');
        var close = this.domElement.querySelector('#nwGovernanceClose');
        var searchForm = this.domElement.querySelector('#nwGovernanceSearchForm');
        var searchInput = this.domElement.querySelector('#nwGovernanceAgentSearch');
        var table = this.domElement.querySelector('#nwGovernanceTableWrap');
        if (!modal || !close || !searchForm || !searchInput || !table) {
            return;
        }
        close.addEventListener('click', function () { return _this.closeGovernanceModal(); });
        searchForm.addEventListener('submit', function (event) {
            event.preventDefault();
            _this.applyGovernanceSearch(searchInput.value);
        });
        modal.addEventListener('click', function (event) {
            if (event.target === modal) {
                _this.closeGovernanceModal();
            }
        });
        modal.addEventListener('keydown', function (event) {
            if (event.key === 'Escape') {
                _this.closeGovernanceModal();
            }
        });
        searchInput.addEventListener('input', function () {
            if (_this.governanceSearchTimer !== undefined) {
                window.clearTimeout(_this.governanceSearchTimer);
            }
            var query = searchInput.value.trim();
            _this.setGovernanceStatus(query.length >= 2 ? 'Searching live SharePoint records…' : 'Showing all records…');
            _this.governanceSearchTimer = window.setTimeout(function () {
                _this.applyGovernanceSearch(query);
            }, 300);
        });
        searchInput.addEventListener('keydown', function (event) {
            if (event.key === 'Enter') {
                event.preventDefault();
                if (_this.governanceSearchTimer !== undefined) {
                    window.clearTimeout(_this.governanceSearchTimer);
                    _this.governanceSearchTimer = undefined;
                }
                _this.applyGovernanceSearch(searchInput.value);
            }
        });
        searchForm.addEventListener('change', function (event) {
            var _a;
            if (event.target !== searchInput) {
                if (event.target instanceof HTMLInputElement && event.target.id === 'nwGovernanceAgentName') {
                    var value_1 = event.target.value.trim();
                    var choices = ((_a = _this.governanceFilterOptions[_this.governanceListKey]) === null || _a === void 0 ? void 0 : _a.agentNames) || [];
                    if (value_1 && !choices.some(function (choice) { return choice.toLocaleLowerCase() === value_1.toLocaleLowerCase(); })) {
                        _this.setGovernanceStatus('Choose an agent name from the suggestions list, or clear the field.');
                        return;
                    }
                }
                _this.applyGovernanceSearch(searchInput.value);
            }
        });
        (_a = this.domElement.querySelector('#nwGovernanceClearSearch')) === null || _a === void 0 ? void 0 : _a.addEventListener('click', function () {
            searchInput.value = '';
            var franchise = _this.domElement.querySelector('#nwGovernanceFranchise');
            var dateFrom = _this.domElement.querySelector('#nwGovernanceDateFrom');
            var dateTo = _this.domElement.querySelector('#nwGovernanceDateTo');
            var decision = _this.domElement.querySelector('#nwGovernanceDecision');
            var publisherType = _this.domElement.querySelector('#nwGovernancePublisherType');
            var agentStatus = _this.domElement.querySelector('#nwGovernanceAgentStatus');
            var dateField = _this.domElement.querySelector('#nwGovernanceDateField');
            var issuesFilter = _this.domElement.querySelector('#nwGovernanceIssuesFilter');
            var checksFilter = _this.domElement.querySelector('#nwGovernanceChecksFilter');
            var needsAction = _this.domElement.querySelector('#nwGovernanceNeedsAction');
            var priority = _this.domElement.querySelector('#nwGovernanceHighestPriority');
            var agentName = _this.domElement.querySelector('#nwGovernanceAgentName');
            if (franchise) {
                franchise.value = '';
            }
            if (agentName) {
                agentName.value = '';
            }
            if (dateFrom) {
                dateFrom.value = '';
            }
            if (dateTo) {
                dateTo.value = '';
            }
            if (decision) {
                decision.value = '';
            }
            if (publisherType) {
                publisherType.value = '';
            }
            if (agentStatus) {
                agentStatus.value = '';
            }
            if (dateField) {
                dateField.value = '';
            }
            if (issuesFilter) {
                issuesFilter.value = '';
            }
            if (checksFilter) {
                checksFilter.value = '';
            }
            if (needsAction) {
                needsAction.value = '';
            }
            if (priority) {
                priority.value = '';
            }
            if (_this.governanceSearchTimer !== undefined) {
                window.clearTimeout(_this.governanceSearchTimer);
                _this.governanceSearchTimer = undefined;
            }
            _this.applyGovernanceSearch('');
        });
        (_b = this.domElement.querySelector('#nwGovernanceEditorClose')) === null || _b === void 0 ? void 0 : _b.addEventListener('click', function () {
            _this.closeGovernanceEditor();
        });
        (_c = this.domElement.querySelector('#nwGovernanceRegisterTab')) === null || _c === void 0 ? void 0 : _c.addEventListener('click', function () {
            _this.loadGovernanceList('register').catch(function (error) { return _this.showGovernanceError(error); });
        });
        (_d = this.domElement.querySelector('#nwGovernanceActionsTab')) === null || _d === void 0 ? void 0 : _d.addEventListener('click', function () {
            _this.loadGovernanceList('actions').catch(function (error) { return _this.showGovernanceError(error); });
        });
        (_e = this.domElement.querySelector('#nwGovernancePrevious')) === null || _e === void 0 ? void 0 : _e.addEventListener('click', function () {
            if (_this.governancePageNumber > 0) {
                _this.governancePageNumber--;
                _this.loadGovernancePage().catch(function (error) { return _this.showGovernanceError(error); });
            }
        });
        (_f = this.domElement.querySelector('#nwGovernanceNext')) === null || _f === void 0 ? void 0 : _f.addEventListener('click', function () {
            if (_this.governancePageUrls[_this.governancePageNumber + 1]) {
                _this.governancePageNumber++;
                _this.loadGovernancePage().catch(function (error) { return _this.showGovernanceError(error); });
            }
        });
        table.addEventListener('click', function (event) {
            var target = event.target;
            var button = target.closest('[data-governance-item]');
            if (!button) {
                return;
            }
            var itemId = Number(button.dataset.governanceItem);
            _this.selectedGovernanceItem = _this.governanceItems.filter(function (item) { return item.Id === itemId; })[0];
            if (_this.selectedGovernanceItem) {
                _this.renderGovernanceEditor();
            }
        });
    };
    NwAgentBuilderWebPart.prototype.openGovernanceModal = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var modal;
            var _a;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        modal = this.domElement.querySelector('#nwGovernanceModal');
                        if (!modal) {
                            throw new Error('The governance register window could not be opened.');
                        }
                        modal.style.display = 'flex';
                        return [4 /*yield*/, this.loadGovernanceList('register')];
                    case 1:
                        _b.sent();
                        (_a = this.domElement.querySelector('#nwGovernanceClose')) === null || _a === void 0 ? void 0 : _a.focus();
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.closeGovernanceModal = function () {
        var _a, _b;
        var modal = this.domElement.querySelector('#nwGovernanceModal');
        if (modal) {
            modal.style.display = 'none';
        }
        this.selectedGovernanceItem = undefined;
        this.closeGovernanceEditor();
        (_a = this.domElement.querySelector('#nwGovernanceEditor')) === null || _a === void 0 ? void 0 : _a.replaceChildren();
        (_b = this.domElement.querySelector('#nwViewEditGovernance')) === null || _b === void 0 ? void 0 : _b.focus();
    };
    NwAgentBuilderWebPart.prototype.closeGovernanceEditor = function () {
        var _a;
        var editorModal = this.domElement.querySelector('#nwGovernanceEditorModal');
        var editor = this.domElement.querySelector('#nwGovernanceEditor');
        if (editorModal) {
            editorModal.style.display = 'none';
        }
        editor === null || editor === void 0 ? void 0 : editor.replaceChildren();
        this.selectedGovernanceItem = undefined;
        (_a = this.domElement.querySelector('[data-governance-item]')) === null || _a === void 0 ? void 0 : _a.focus();
    };
    NwAgentBuilderWebPart.prototype.openAgentReadinessChecks = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var modal, content, reply, error_9;
            var _a;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        modal = this.domElement.querySelector('#nwReadinessModal');
                        content = this.domElement.querySelector('#nwReadinessContent');
                        if (!modal || !content) {
                            throw new Error('The Agent Release Readiness Check window could not be opened.');
                        }
                        modal.style.display = 'flex';
                        content.textContent = '';
                        this.readinessPageNumber = 0;
                        this.setFeatureModalStatus('#nwReadinessStatus', 'Preparing checks from the current dashboard report…');
                        _b.label = 1;
                    case 1:
                        _b.trys.push([1, 3, , 4]);
                        return [4 /*yield*/, this.postToFrame({ type: 'publish-request' }, ['publish-data', 'publish-error'], 60000)];
                    case 2:
                        reply = _b.sent();
                        return [3 /*break*/, 4];
                    case 3:
                        error_9 = _b.sent();
                        this.setFeatureModalStatus('#nwReadinessStatus', this.errorMessage(error_9), true);
                        throw error_9;
                    case 4:
                        if (!reply.payload || !Array.isArray(reply.payload.records) || !Array.isArray(reply.payload.actions)) {
                            throw new Error('The dashboard did not return agent readiness data. Refresh the report and try again.');
                        }
                        this.readinessPayload = reply.payload;
                        this.renderReadinessChecks(reply.payload);
                        (_a = this.domElement.querySelector('#nwReadinessClose')) === null || _a === void 0 ? void 0 : _a.focus();
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.renderReadinessChecks = function (payload) {
        var _this = this;
        var content = this.domElement.querySelector('#nwReadinessContent');
        if (!content) {
            return;
        }
        var publisherTypes = Array.from(new Set(payload.records
            .map(function (record) { return String(record.PublisherType || '').trim(); }).filter(Boolean)))
            .sort(function (left, right) { return left.localeCompare(right); });
        var records = payload.records
            .filter(function (record) { return !_this.readinessPublisherType || String(record.PublisherType || '') === _this.readinessPublisherType; })
            .slice().sort(function (left, right) { return left.Agent.localeCompare(right.Agent); });
        var recordIds = new Set(records.map(function (record) { return record.AgentId; }));
        var filteredActions = payload.actions.filter(function (action) { return recordIds.has(action.AgentId); });
        var agentsByCheck = READINESS_CHECKS.map(function (check) {
            var actions = filteredActions.filter(function (action) { return action.CheckKey === check.key; });
            return { check: check, actions: actions, agents: new Set(actions.map(function (action) { return action.AgentId; })).size };
        });
        var summary = document.createElement('p');
        summary.textContent = "".concat(records.length.toLocaleString(), " agents screened \u00B7 ").concat(filteredActions.length.toLocaleString(), " open findings across the six governance checks. Counts may overlap when an agent has more than one finding.");
        summary.style.cssText = 'margin:4px 0 12px;color:#6B5C78;line-height:1.5';
        var checkTable = this.createReadinessTable(['Check', 'Affected agents', 'Share of estate', 'Priority', 'Why it matters', 'Recommended next step'], agentsByCheck.map(function (_a) {
            var _b;
            var check = _a.check, actions = _a.actions, agents = _a.agents;
            return [
                check.title,
                agents.toLocaleString(),
                records.length ? "".concat((agents * 100 / records.length).toFixed(1), "%") : '0%',
                check.priority,
                check.why,
                String(((_b = actions[0]) === null || _b === void 0 ? void 0 : _b.RecommendedAction) || check.action)
            ];
        }));
        var checkHeading = document.createElement('h3');
        checkHeading.textContent = 'Governance check summary';
        checkHeading.style.cssText = 'margin:18px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
        var agentHeading = document.createElement('h3');
        agentHeading.textContent = 'Open an agent release readiness check';
        agentHeading.style.cssText = 'margin:20px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
        var chooser = document.createElement('div');
        chooser.style.cssText = 'display:flex;align-items:end;gap:8px;flex-wrap:wrap;margin:10px 0 14px;padding:12px;background:#F7F3FB;border:1px solid #E7DEF0;border-radius:8px';
        var publisherLabel = document.createElement('label');
        publisherLabel.style.cssText = 'display:flex;flex-direction:column;gap:5px;font-weight:600;color:#3C1053';
        var publisherLabelText = document.createElement('span');
        publisherLabelText.textContent = 'Publisher type ';
        var publisherInfo = document.createElement('span');
        publisherInfo.textContent = 'i';
        publisherInfo.title = 'LOB (Line of Business) means published by the organisation.';
        publisherInfo.setAttribute('aria-label', publisherInfo.title);
        publisherInfo.style.cssText = 'display:inline-flex;align-items:center;justify-content:center;width:15px;height:15px;border:1px solid #7B6688;border-radius:50%;font-size:10px;color:#5A287D;cursor:help';
        publisherLabelText.appendChild(publisherInfo);
        var publisherSelect = document.createElement('select');
        publisherSelect.id = 'nwReadinessPublisherType';
        publisherSelect.style.cssText = 'min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053';
        publisherSelect.add(new Option('All publisher types', ''));
        publisherTypes.forEach(function (value) { return publisherSelect.add(new Option(value, value)); });
        publisherSelect.value = this.readinessPublisherType;
        publisherLabel.append(publisherLabelText, publisherSelect);
        var agentLabel = document.createElement('label');
        agentLabel.textContent = 'Select an agent';
        agentLabel.style.cssText = 'display:flex;flex-direction:column;gap:5px;min-width:min(420px,100%);font-weight:600;color:#3C1053';
        var agentSelect = document.createElement('select');
        agentSelect.id = 'nwReadinessAgentSelect';
        agentSelect.disabled = records.length === 0;
        agentSelect.style.cssText = 'box-sizing:border-box;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053;font:14px "Segoe UI",Arial,sans-serif';
        records.forEach(function (record) {
            var option = document.createElement('option');
            option.value = record.AgentId;
            option.textContent = "".concat(record.Agent, " \u2014 ").concat(record.AgentId);
            agentSelect.appendChild(option);
        });
        agentLabel.appendChild(agentSelect);
        var openSelected = document.createElement('button');
        openSelected.type = 'button';
        openSelected.dataset.readinessOpenSelected = 'true';
        openSelected.textContent = 'Open selected agent';
        openSelected.disabled = records.length === 0;
        openSelected.style.cssText = PRIMARY_BUTTON;
        chooser.append(publisherLabel, agentLabel, openSelected);
        var agentTableHeading = document.createElement('p');
        agentTableHeading.textContent = 'Or open an agent from the rows below.';
        agentTableHeading.style.cssText = 'margin:8px 0;color:#6B5C78';
        var tableWrap = document.createElement('div');
        tableWrap.style.cssText = 'overflow:auto;border:1px solid #E7DEF0;border-radius:7px';
        var start = this.readinessPageNumber * READINESS_PAGE_SIZE;
        var visibleRecords = records.slice(start, start + READINESS_PAGE_SIZE);
        var agentRows = visibleRecords.map(function (record) {
            var _a;
            return [
                record.Agent,
                record.AgentId,
                String(record.OwnerUPN || '—'),
                String(record.Franchise || '—'),
                String((_a = record.IssueCount) !== null && _a !== void 0 ? _a : 0),
                String(record.HighestPriority || 'None')
            ];
        });
        var agentTable = this.createReadinessTable(['Agent', 'Agent ID', 'Owner', 'Franchise', 'Findings', 'Priority', ''], agentRows, visibleRecords.map(function (record) { return record.AgentId; }));
        tableWrap.appendChild(agentTable);
        var pageControls = document.createElement('div');
        pageControls.style.cssText = 'display:flex;align-items:center;gap:8px;margin:10px 0';
        var previous = document.createElement('button');
        previous.type = 'button';
        previous.dataset.readinessPage = '-1';
        previous.textContent = 'Previous';
        previous.disabled = this.readinessPageNumber === 0;
        previous.style.cssText = SECONDARY_BUTTON;
        var next = document.createElement('button');
        next.type = 'button';
        next.dataset.readinessPage = '1';
        next.textContent = 'Next';
        next.disabled = start + READINESS_PAGE_SIZE >= records.length;
        next.style.cssText = SECONDARY_BUTTON;
        var pageLabel = document.createElement('span');
        pageLabel.textContent = records.length
            ? "Showing ".concat(start + 1, "\u2013").concat(Math.min(start + READINESS_PAGE_SIZE, records.length), " of ").concat(records.length.toLocaleString(), " agents")
            : 'No agents are available.';
        pageLabel.style.cssText = 'color:#6B5C78';
        pageControls.append(previous, next, pageLabel);
        var footer = document.createElement('p');
        footer.textContent = 'A check with no affected agents has no current findings in this report. Confirm evidence with each agent owner before taking action.';
        footer.style.cssText = 'margin:12px 0 0;color:#6B5C78;line-height:1.5';
        content.replaceChildren(summary, checkHeading, checkTable, agentHeading, chooser, agentTableHeading, tableWrap, pageControls, footer);
        this.setFeatureModalStatus('#nwReadinessStatus', 'Readiness summary is based on the latest report currently displayed.');
    };
    NwAgentBuilderWebPart.prototype.createReadinessTable = function (headers, rows, agentIds) {
        var table = document.createElement('table');
        table.style.cssText = 'border-collapse:collapse;width:100%;min-width:900px;font:13px "Segoe UI",Arial,sans-serif';
        var head = document.createElement('thead');
        var headerRow = document.createElement('tr');
        headers.forEach(function (label) {
            var cell = document.createElement('th');
            cell.textContent = label;
            cell.style.cssText = 'position:sticky;top:0;padding:10px;text-align:left;background:#F7F3FB;color:#3C1053;border-bottom:1px solid #D9CBE2';
            headerRow.appendChild(cell);
        });
        head.appendChild(headerRow);
        table.appendChild(head);
        var body = document.createElement('tbody');
        rows.forEach(function (values, rowIndex) {
            var row = document.createElement('tr');
            values.forEach(function (value, index) {
                var cell = document.createElement('td');
                cell.textContent = value;
                cell.style.cssText = 'padding:9px 10px;border-bottom:1px solid #E7DEF0;vertical-align:top;white-space:normal;line-height:1.45';
                if (index === 0) {
                    cell.style.fontWeight = '700';
                }
                row.appendChild(cell);
            });
            if (agentIds) {
                var buttonCell = document.createElement('td');
                buttonCell.style.cssText = 'padding:6px 10px;border-bottom:1px solid #E7DEF0;white-space:nowrap';
                var button = document.createElement('button');
                button.type = 'button';
                button.dataset.readinessOpen = agentIds[rowIndex];
                button.textContent = 'Open';
                button.style.cssText = "".concat(PRIMARY_BUTTON, "padding:6px 12px");
                buttonCell.appendChild(button);
                row.appendChild(buttonCell);
            }
            body.appendChild(row);
        });
        table.appendChild(body);
        return table;
    };
    NwAgentBuilderWebPart.prototype.renderReadinessDetail = function (agentId) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var payload, content, record, list, agentIdField, columns, params, response, result, items, saved, answers, parsed, savedAnswer, actions, actionByCheck, heading, metadata, governanceHeading, governanceTable, releaseHeading, intro, form, gate, additional, addInput, attestationHeading, attestation, historyHeading, historyTable, historyWrap, governanceWrap, back, actionsRow, draft, submit;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        payload = this.readinessPayload;
                        content = this.domElement.querySelector('#nwReadinessContent');
                        record = payload === null || payload === void 0 ? void 0 : payload.records.find(function (candidate) { return candidate.AgentId === agentId; });
                        if (!payload || !content || !record) {
                            this.setFeatureModalStatus('#nwReadinessStatus', 'The selected agent is not present in the current readiness results.', true);
                            return [2 /*return*/];
                        }
                        this.selectedReadinessRecord = record;
                        this.setFeatureModalStatus('#nwReadinessStatus', "Loading release-readiness evidence for ".concat(record.Agent, "\u2026"));
                        return [4 /*yield*/, this.resolveList('readiness')];
                    case 1:
                        list = _a.sent();
                        if (list.missing.length) {
                            throw new Error("The release-readiness list is missing required fields (".concat(list.missing.join(', '), "). A site owner must run Set up lists & folders first."));
                        }
                        this.readinessList = list;
                        agentIdField = list.fields.AgentId;
                        if (!agentIdField) {
                            throw new Error('The Agent ID field is not available in the release-readiness list.');
                        }
                        columns = list.spec.columns.map(function (column) { var _a; return (_a = list.fields[column.name]) === null || _a === void 0 ? void 0 : _a.entityName; }).filter(function (value) { return !!value; });
                        params = new URLSearchParams({
                            '$select': "Id,Created,".concat(columns.join(',')),
                            '$filter': "".concat(agentIdField.entityName, " eq '").concat(agentId.replace(/'/g, "''"), "'"),
                            '$orderby': 'Id desc',
                            '$top': '100'
                        });
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(list.title), "/items?").concat(params.toString()))];
                    case 2:
                        response = _a.sent();
                        if (!response.ok) {
                            throw new Error("Could not load release-readiness history (".concat(response.status, ")."));
                        }
                        return [4 /*yield*/, response.json()];
                    case 3:
                        result = _a.sent();
                        items = (result.value || []).map(function (raw) {
                            var item = { Id: Number(raw.Id), Created: raw.Created };
                            list.spec.columns.forEach(function (column) {
                                var field = list.fields[column.name];
                                if (field) {
                                    item[column.name] = raw[field.entityName];
                                }
                            });
                            return item;
                        });
                        this.readinessHistory = items;
                        saved = items[0];
                        answers = [];
                        if (saved === null || saved === void 0 ? void 0 : saved.ChecklistJson) {
                            try {
                                parsed = JSON.parse(String(saved.ChecklistJson));
                                if (Array.isArray(parsed)) {
                                    answers = parsed;
                                }
                            }
                            catch (_b) {
                                throw new Error("The saved checklist for ".concat(record.Agent, " is invalid JSON. A site owner must repair or remove the damaged entry."));
                            }
                        }
                        savedAnswer = new Map(answers.map(function (answer) { return [answer.key, answer]; }));
                        actions = payload.actions.filter(function (action) { return action.AgentId === agentId; });
                        actionByCheck = new Map(actions.map(function (action) { return [action.CheckKey, action]; }));
                        this.readinessGateGovernanceBlocks = READINESS_CHECKS
                            .filter(function (check) { return actionByCheck.has(check.key); })
                            .map(function (check) { var _a; return "".concat(check.title, ": ").concat(String(((_a = actionByCheck.get(check.key)) === null || _a === void 0 ? void 0 : _a.Finding) || 'Needs review')); });
                        heading = document.createElement('h3');
                        heading.textContent = record.Agent;
                        heading.style.cssText = 'margin:0 0 8px;padding-bottom:8px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 19px "Segoe UI",Arial,sans-serif';
                        metadata = document.createElement('p');
                        metadata.textContent = "Agent ID: ".concat(record.AgentId, " \u00B7 Owner: ").concat(String(record.OwnerUPN || 'Not identified'), " \u00B7 Franchise: ").concat(String(record.Franchise || 'Not mapped'), " \u00B7 Governance decision: ").concat(String(record.GovernanceDecision || 'Not reviewed'));
                        metadata.style.cssText = 'margin:8px 0 16px;color:#6B5C78;line-height:1.5';
                        governanceHeading = document.createElement('h4');
                        governanceHeading.textContent = 'Governance checks';
                        governanceHeading.style.cssText = 'margin:18px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
                        governanceTable = this.createReadinessTable(['Check', 'Result', 'Finding'], READINESS_CHECKS.map(function (check) {
                            var finding = actionByCheck.get(check.key);
                            return [check.title, finding ? 'Needs review' : 'No finding', finding ? finding.Finding : 'No finding identified in the current report.'];
                        }));
                        releaseHeading = document.createElement('h4');
                        releaseHeading.textContent = 'Agent release readiness criteria';
                        releaseHeading.style.cssText = 'margin:20px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
                        intro = document.createElement('p');
                        intro.textContent = 'Assess each item using available evidence. “Not applicable” requires a reason. The gate is Ready only when every criterion is Met or justified as Not applicable.';
                        intro.style.cssText = 'margin:8px 0 14px;color:#6B5C78;line-height:1.5';
                        form = document.createElement('div');
                        form.id = 'nwReadinessAssessment';
                        form.dataset.savedId = saved ? String(saved.Id) : '';
                        form.style.cssText = 'display:grid;gap:12px';
                        RELEASE_CRITERIA.forEach(function (criterion) {
                            var current = savedAnswer.get(criterion.key);
                            var card = document.createElement('section');
                            card.style.cssText = 'padding:14px;border:1px solid #E7DEF0;border-radius:8px;background:#fff';
                            var title = document.createElement('h5');
                            title.textContent = criterion.title;
                            title.style.cssText = 'margin:0 0 6px;color:#3C1053;font:600 15px "Segoe UI",Arial,sans-serif';
                            var prompt = document.createElement('p');
                            prompt.textContent = criterion.prompt;
                            prompt.style.cssText = 'margin:0 0 10px;color:#6B5C78;line-height:1.45';
                            var label = document.createElement('label');
                            label.textContent = 'Assessment';
                            label.style.cssText = 'display:flex;flex-direction:column;gap:5px;font-weight:600';
                            var select = document.createElement('select');
                            select.id = "nwReadinessStatus_".concat(criterion.key);
                            select.dataset.readinessCriterion = criterion.key;
                            select.style.cssText = 'box-sizing:border-box;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053';
                            RELEASE_CRITERION_STATUSES.forEach(function (status) {
                                var option = document.createElement('option');
                                option.value = status;
                                option.textContent = status;
                                select.appendChild(option);
                            });
                            select.value = (current === null || current === void 0 ? void 0 : current.status) || 'Not assessed';
                            label.appendChild(select);
                            var evidenceLabel = document.createElement('label');
                            evidenceLabel.textContent = 'Evidence / reason';
                            evidenceLabel.style.cssText = 'display:flex;flex-direction:column;gap:5px;margin-top:10px;font-weight:600';
                            var evidence = document.createElement('textarea');
                            evidence.id = "nwReadinessEvidence_".concat(criterion.key);
                            evidence.dataset.readinessEvidence = criterion.key;
                            evidence.rows = 3;
                            evidence.value = (current === null || current === void 0 ? void 0 : current.evidence) || '';
                            evidence.placeholder = 'Record the evidence, rationale, or reason this item is not applicable.';
                            evidence.style.cssText = 'box-sizing:border-box;width:100%;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;color:#3C1053;font:14px "Segoe UI",Arial,sans-serif';
                            evidenceLabel.appendChild(evidence);
                            card.append(title, prompt, label, evidenceLabel);
                            form.appendChild(card);
                        });
                        gate = document.createElement('div');
                        gate.id = 'nwReadinessGate';
                        gate.setAttribute('role', 'status');
                        gate.style.cssText = 'padding:12px 14px;border:1px solid #E7DEF0;border-radius:7px';
                        additional = document.createElement('div');
                        additional.style.cssText = 'display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:10px 14px;margin:12px 0';
                        addInput = function (id, labelText, value, type) {
                            if (type === void 0) { type = 'text'; }
                            var label = document.createElement('label');
                            label.textContent = labelText;
                            label.style.cssText = 'display:flex;flex-direction:column;gap:5px;font-weight:600';
                            var input = document.createElement(type === 'select' ? 'select' : 'input');
                            input.id = id;
                            if (type !== 'select') {
                                input.type = type;
                            }
                            input.value = value;
                            input.style.cssText = 'box-sizing:border-box;width:100%;min-height:38px;padding:8px 10px;border:1px solid #C9BBD4;border-radius:6px;background:#fff;color:#3C1053';
                            if (id === 'nwReadinessScope') {
                                ['Pilot group', 'Department', 'Organisation-wide', 'External users'].forEach(function (choice) {
                                    var option = document.createElement('option');
                                    option.value = choice;
                                    option.textContent = choice;
                                    input.appendChild(option);
                                });
                                input.value = value || 'Pilot group';
                            }
                            label.appendChild(input);
                            additional.appendChild(label);
                        };
                        addInput('nwReadinessScope', 'Release scope', String((saved === null || saved === void 0 ? void 0 : saved.ReleaseScope) || ''), 'select');
                        addInput('nwReadinessApprover', 'Release approver work email', String((saved === null || saved === void 0 ? void 0 : saved.ReleaseApprover) || ''));
                        addInput('nwReadinessNextCheck', 'Next check date', String((saved === null || saved === void 0 ? void 0 : saved.NextCheckDate) || '').slice(0, 10), 'date');
                        attestationHeading = document.createElement('h4');
                        attestationHeading.textContent = 'Corporate attestation (for approver review)';
                        attestationHeading.style.cssText = 'margin:22px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
                        attestation = document.createElement('pre');
                        attestation.id = 'nwReadinessAttestationPreview';
                        attestation.style.cssText = 'margin:0 0 14px;padding:12px;border:1px solid #E7DEF0;border-radius:7px;background:#FBF9FC;color:#3C1053;font:12px "Consolas","Courier New",monospace;white-space:pre-wrap;overflow-wrap:anywhere';
                        historyHeading = document.createElement('h4');
                        historyHeading.textContent = 'Corporate attestation history';
                        historyHeading.style.cssText = 'margin:22px 0 8px;padding-bottom:6px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
                        historyTable = this.createReadinessTable(['Date', 'Status', 'Gate', 'Checked by', 'Gate-block details'], items.map(function (item) { return [
                            String(item.SubmittedOn || item.Created || '—'),
                            String(item.AssessmentStatus || '—'),
                            String(item.GateResult || '—'),
                            String(item.CheckedBy || '—'),
                            String(item.GateReasons || '—')
                        ]; }));
                        historyWrap = document.createElement('div');
                        historyWrap.style.cssText = 'overflow:auto;border:1px solid #E7DEF0;border-radius:7px';
                        historyWrap.appendChild(historyTable);
                        governanceWrap = document.createElement('div');
                        governanceWrap.style.cssText = 'overflow:auto;border:1px solid #E7DEF0;border-radius:7px';
                        governanceWrap.appendChild(governanceTable);
                        back = document.createElement('button');
                        back.type = 'button';
                        back.dataset.readinessBack = 'true';
                        back.textContent = 'Back to readiness checks';
                        back.style.cssText = SECONDARY_BUTTON;
                        actionsRow = document.createElement('div');
                        actionsRow.style.cssText = 'display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;margin:14px 0';
                        draft = document.createElement('button');
                        draft.type = 'button';
                        draft.dataset.readinessSave = 'draft';
                        draft.textContent = 'Save draft';
                        draft.style.cssText = SECONDARY_BUTTON;
                        submit = document.createElement('button');
                        submit.type = 'button';
                        submit.dataset.readinessSave = 'submit';
                        submit.textContent = 'Submit for approval';
                        submit.style.cssText = PRIMARY_BUTTON;
                        actionsRow.append(draft, submit);
                        content.replaceChildren(back, heading, metadata, governanceHeading, governanceTable, releaseHeading, intro, form, gate, additional, actionsRow, attestationHeading, attestation, historyHeading, historyWrap);
                        content.scrollTop = 0;
                        this.updateReadinessGate();
                        this.setFeatureModalStatus('#nwReadinessStatus', saved
                            ? "Loaded the latest saved assessment (".concat(String(saved.AssessmentStatus || 'Draft'), "). Each save is retained in corporate attestation history.")
                            : 'New assessment. Complete the evidence, then save a draft or submit for approval.');
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.updateReadinessGate = function () {
        var gate = this.domElement.querySelector('#nwReadinessGate');
        if (!gate) {
            return;
        }
        var reasons = this.getReadinessGateReasons();
        var blocked = reasons.length > 0;
        var title = document.createElement('p');
        title.style.cssText = 'margin:0 0 8px;font-weight:700';
        title.textContent = blocked
            ? 'Gate: Blocked — resolve all items below before submission.'
            : 'Gate: Ready — all criteria are met or justified as not applicable.';
        gate.replaceChildren(title);
        if (blocked) {
            var list_1 = document.createElement('ul');
            list_1.style.cssText = 'margin:0;padding-left:22px;line-height:1.5';
            reasons.forEach(function (reason) {
                var item = document.createElement('li');
                item.textContent = reason;
                list_1.appendChild(item);
            });
            gate.appendChild(list_1);
        }
        gate.style.background = blocked ? '#FFF8E1' : '#E8F4EA';
        gate.style.color = blocked ? '#69520B' : '#245B32';
        gate.dataset.gateResult = blocked ? 'Blocked' : 'Ready';
        gate.dataset.gateReasons = reasons.join('; ');
        var submit = this.domElement.querySelector('[data-readiness-save="submit"]');
        if (submit) {
            submit.disabled = blocked;
            submit.title = blocked ? 'Resolve all blocked criteria before submission.' : '';
        }
        this.updateReadinessAttestationPreview();
    };
    NwAgentBuilderWebPart.prototype.getReadinessGateReasons = function () {
        var _this = this;
        var _a;
        var reasons = [];
        RELEASE_CRITERIA.forEach(function (criterion) {
            var _a, _b;
            var status = ((_a = _this.domElement.querySelector("#nwReadinessStatus_".concat(criterion.key))) === null || _a === void 0 ? void 0 : _a.value) || 'Not assessed';
            var evidence = ((_b = _this.domElement.querySelector("#nwReadinessEvidence_".concat(criterion.key))) === null || _b === void 0 ? void 0 : _b.value.trim()) || '';
            if (status === 'Not assessed' || status === 'Unknown' || status === 'Not met') {
                reasons.push("".concat(criterion.title, ": ").concat(status));
            }
            else if ((status === 'Met' || status === 'Not applicable') && !evidence) {
                reasons.push("".concat(criterion.title, ": evidence/reason is required"));
            }
        });
        this.readinessGateGovernanceBlocks.forEach(function (block) {
            reasons.push("Governance check: ".concat(block));
        });
        var euAiActCategory = String(((_a = this.selectedReadinessRecord) === null || _a === void 0 ? void 0 : _a.EUAIActCategory) || '').trim();
        if (!euAiActCategory || euAiActCategory === 'Not assessed' || euAiActCategory === 'Not classified') {
            reasons.push('EU AI Act official category: not selected. Complete EU AI Act human review and choose an official category.');
        }
        return reasons;
    };
    NwAgentBuilderWebPart.prototype.buildCorporateAttestationPayload = function (gateResult, checkedByUpn, gateReasons) {
        var todayIso = new Date().toISOString().slice(0, 10);
        var standard = 'Corporate Copilot Agent Terms and Conditions';
        var version = '3.0';
        var status = gateResult === 'Ready' ? 'Declared attestation' : 'Incomplete-invalid';
        var complianceStatus = gateResult === 'Ready' ? 'attested' : 'blocked';
        var blockedLines = gateReasons
            ? gateReasons.split(';').map(function (value) { return value.trim(); }).filter(Boolean)
            : [];
        var governanceLines = this.readinessGateGovernanceBlocks.length
            ? this.readinessGateGovernanceBlocks.join('; ')
            : 'None';
        var details = [
            '[CORPORATE_ATTESTATION]',
            "standard=".concat(standard),
            "compliance_status=".concat(complianceStatus),
            "attested_by=".concat(checkedByUpn || 'unknown'),
            "standard_version=".concat(version),
            "attestation_date=".concat(todayIso),
            "gate_result=".concat(gateResult),
            "governance_checks=".concat(governanceLines),
            "gate_block_reasons=".concat(blockedLines.length ? blockedLines.join(' | ') : 'None'),
            '[/CORPORATE_ATTESTATION]'
        ].join('\n');
        return { status: status, standard: standard, attestedBy: checkedByUpn, version: version, dateIso: todayIso, details: details };
    };
    NwAgentBuilderWebPart.prototype.updateReadinessAttestationPreview = function () {
        var preview = this.domElement.querySelector('#nwReadinessAttestationPreview');
        var gate = this.domElement.querySelector('#nwReadinessGate');
        if (!preview || !gate) {
            return;
        }
        var currentUser = this.context.pageContext.user;
        var checkedByUpn = currentUser.email || currentUser.loginName || 'unknown';
        var gateResult = gate.dataset.gateResult === 'Ready' ? 'Ready' : 'Blocked';
        var attestation = this.buildCorporateAttestationPayload(gateResult, checkedByUpn, gate.dataset.gateReasons || '');
        preview.textContent = attestation.details;
    };
    NwAgentBuilderWebPart.prototype.saveReadinessAssessment = function (submitForApproval) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var record, list, gate, scope, approver, nextCheckDate, answers, currentUser, checkedBy, checkedByUpn, submitted, gateResult, gateReasons, corporateAttestation, euAiActCategory, rating, checklistJson, saveButtons;
            var _this = this;
            var _a, _b, _c;
            return tslib_1.__generator(this, function (_d) {
                switch (_d.label) {
                    case 0:
                        record = this.selectedReadinessRecord;
                        list = this.readinessList;
                        gate = this.domElement.querySelector('#nwReadinessGate');
                        if (!record || !list || !gate) {
                            throw new Error('Select an agent and load its release-readiness form before saving.');
                        }
                        this.updateReadinessGate();
                        if (submitForApproval && gate.dataset.gateResult !== 'Ready') {
                            throw new Error('The readiness gate is blocked. Resolve every criterion and provide evidence before submitting.');
                        }
                        scope = ((_a = this.domElement.querySelector('#nwReadinessScope')) === null || _a === void 0 ? void 0 : _a.value) || '';
                        approver = ((_b = this.domElement.querySelector('#nwReadinessApprover')) === null || _b === void 0 ? void 0 : _b.value.trim()) || '';
                        nextCheckDate = ((_c = this.domElement.querySelector('#nwReadinessNextCheck')) === null || _c === void 0 ? void 0 : _c.value) || '';
                        if (submitForApproval && (!scope || !approver || !nextCheckDate || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(approver))) {
                            throw new Error('For submission, provide the release scope, a valid approver email, and the next check date.');
                        }
                        answers = RELEASE_CRITERIA.map(function (criterion) {
                            var _a, _b;
                            return ({
                                key: criterion.key,
                                status: ((_a = _this.domElement.querySelector("#nwReadinessStatus_".concat(criterion.key))) === null || _a === void 0 ? void 0 : _a.value) || 'Not assessed',
                                evidence: ((_b = _this.domElement.querySelector("#nwReadinessEvidence_".concat(criterion.key))) === null || _b === void 0 ? void 0 : _b.value.trim()) || ''
                            });
                        });
                        currentUser = this.context.pageContext.user;
                        checkedBy = currentUser.displayName || currentUser.loginName || currentUser.email || 'Unknown';
                        checkedByUpn = currentUser.email || currentUser.loginName || '';
                        submitted = submitForApproval ? new Date().toISOString() : '';
                        gateResult = gate.dataset.gateResult === 'Ready' ? 'Ready' : 'Blocked';
                        gateReasons = gate.dataset.gateReasons || '';
                        corporateAttestation = this.buildCorporateAttestationPayload(gateResult, checkedByUpn, gateReasons);
                        euAiActCategory = String(record.EUAIActCategory || '').trim() || 'Not assessed';
                        rating = gate.dataset.gateResult === 'Ready' ? 'Green'
                            : answers.some(function (answer) { return answer.status === 'Not met'; }) ? 'Red' : 'Amber';
                        checklistJson = JSON.stringify(answers);
                        if (checklistJson.length > 60000) {
                            throw new Error('The evidence exceeds the SharePoint checklist size limit. Shorten the evidence notes and try again.');
                        }
                        saveButtons = this.domElement.querySelectorAll('[data-readiness-save]');
                        saveButtons.forEach(function (button) { button.disabled = true; });
                        this.setFeatureModalStatus('#nwReadinessStatus', submitForApproval
                            ? 'Saving the submitted assessment…'
                            : 'Saving the draft…');
                        _d.label = 1;
                    case 1:
                        _d.trys.push([1, , 5, 6]);
                        return [4 /*yield*/, this.saveItem(list, {
                                Title: "".concat(record.Agent, " \u2014 ").concat(new Date().toLocaleDateString()),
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
                            })];
                    case 2:
                        _d.sent();
                        return [4 /*yield*/, this.updateRegisterCorporateAttestation(record.AgentId, corporateAttestation)];
                    case 3:
                        _d.sent();
                        return [4 /*yield*/, this.renderReadinessDetail(record.AgentId)];
                    case 4:
                        _d.sent();
                        this.setFeatureModalStatus('#nwReadinessStatus', submitForApproval
                            ? 'Assessment submitted and saved to SharePoint. No approval flow or notification has been configured.'
                            : 'Draft saved to SharePoint. This version is retained in past checks.');
                        return [3 /*break*/, 6];
                    case 5:
                        saveButtons.forEach(function (button) { button.disabled = false; });
                        this.updateReadinessGate();
                        return [7 /*endfinally*/];
                    case 6: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.updateRegisterCorporateAttestation = function (agentId, attestation) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var register, requiredFields, missing, agentField, escapedAgentId, params, response, page, itemId;
            var _a, _b;
            return tslib_1.__generator(this, function (_c) {
                switch (_c.label) {
                    case 0: return [4 /*yield*/, this.resolveList('register')];
                    case 1:
                        register = _c.sent();
                        requiredFields = [
                            'AgentId',
                            'CorporateAttestationStatus',
                            'CorporateAttestationStandard',
                            'CorporateAttestationBy',
                            'CorporateAttestationVersion',
                            'CorporateAttestationDate',
                            'CorporateAttestationDetails'
                        ];
                        missing = requiredFields.filter(function (fieldName) { return !register.fields[fieldName]; });
                        if (missing.length) {
                            throw new Error("The Governance Register is missing corporate attestation fields (".concat(missing.join(', '), "). Run Set up lists & folders first."));
                        }
                        agentField = register.fields.AgentId;
                        escapedAgentId = agentId.replace(/'/g, "''");
                        params = new URLSearchParams({
                            '$select': 'Id',
                            '$filter': "".concat(agentField.entityName, " eq '").concat(escapedAgentId, "'"),
                            '$top': '1'
                        });
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(register.title), "/items?").concat(params.toString()))];
                    case 2:
                        response = _c.sent();
                        if (!response.ok) {
                            throw new Error("Could not load the Governance Register record for Agent ID \"".concat(agentId, "\" (").concat(response.status, ")."));
                        }
                        return [4 /*yield*/, response.json()];
                    case 3:
                        page = _c.sent();
                        itemId = Number(((_b = (_a = page.value) === null || _a === void 0 ? void 0 : _a[0]) === null || _b === void 0 ? void 0 : _b.Id) || 0);
                        if (!itemId) {
                            throw new Error("No Governance Register item exists for Agent ID \"".concat(agentId, "\". Run Sync to SharePoint lists and try again."));
                        }
                        return [4 /*yield*/, this.saveItem(register, {
                                CorporateAttestationStatus: attestation.status,
                                CorporateAttestationStandard: attestation.standard,
                                CorporateAttestationBy: attestation.attestedBy,
                                CorporateAttestationVersion: attestation.version,
                                CorporateAttestationDate: "".concat(attestation.dateIso, "T00:00:00Z"),
                                CorporateAttestationDetails: attestation.details
                            }, itemId)];
                    case 4:
                        _c.sent();
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.openAiActSuggestions = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var modal, form, save, reply, list, suggestionFields, missing, savedItems;
            var _this = this;
            var _a, _b, _c;
            return tslib_1.__generator(this, function (_d) {
                switch (_d.label) {
                    case 0:
                        if (this.aiActSaving) {
                            throw new Error('Wait for the current review to finish saving.');
                        }
                        this.closeAiActReviewWindow();
                        modal = this.domElement.querySelector('#nwAiActModal');
                        form = this.domElement.querySelector('#nwAiActForm');
                        save = this.domElement.querySelector('#nwAiActSave');
                        if (!modal || !form || !save) {
                            throw new Error('The EU AI Act screening window could not be opened.');
                        }
                        modal.style.display = 'flex';
                        form.hidden = true;
                        save.disabled = true;
                        (_a = this.domElement.querySelector('#nwAiActConfirm')) === null || _a === void 0 ? void 0 : _a.setAttribute('disabled', 'true');
                        (_b = this.domElement.querySelector('#nwAiActReject')) === null || _b === void 0 ? void 0 : _b.setAttribute('disabled', 'true');
                        this.aiActRecords = [];
                        this.selectedAiActRecord = undefined;
                        this.selectedAiActList = undefined;
                        this.selectedAiActItemId = undefined;
                        this.aiActQueuePageNumber = 0;
                        this.setFeatureModalStatus('#nwAiActStatus', 'Preparing the suggestion queue from the current dashboard report…');
                        return [4 /*yield*/, this.postToFrame({ type: 'publish-request' }, ['publish-data', 'publish-error'], 60000)];
                    case 1:
                        reply = _d.sent();
                        if (!reply.payload || !Array.isArray(reply.payload.records)) {
                            throw new Error('The dashboard did not return agent records. Refresh the report and try again.');
                        }
                        return [4 /*yield*/, this.resolveList('register')];
                    case 2:
                        list = _d.sent();
                        suggestionFields = [
                            'AgentId', 'AISuggestedCategory', 'AISuggestionConfidence',
                            'AISuggestionStatus', 'AISuggestionMethod',
                            'AISuggestionGeneratedOn', 'AISuggestionSourceHash'
                        ];
                        missing = suggestionFields.filter(function (name) { return !list.fields[name]; });
                        if (missing.length) {
                            throw new Error("The Governance Register is missing suggestion fields (".concat(missing.join(', '), "). A site owner must run Set up lists & folders first."));
                        }
                        this.aiActRegisterList = list;
                        this.aiActItems.clear();
                        return [4 /*yield*/, this.getAllItems(list, suggestionFields)];
                    case 3:
                        savedItems = _d.sent();
                        savedItems.forEach(function (item) { return _this.aiActItems.set(String(item.AgentId || ''), item); });
                        this.aiActRecords = reply.payload.records.filter(function (record) {
                            var platform = String(record.Platform || '').toLocaleLowerCase();
                            var publisherType = String(record.PublisherType || '').toLocaleLowerCase();
                            return (!platform || platform.includes('agent builder')) &&
                                !/microsoft|partner|third.party/.test(publisherType);
                        });
                        this.renderAiActQueue();
                        this.setFeatureModalStatus('#nwAiActStatus', "".concat(this.aiActRecords.length.toLocaleString(), " organisation-built agents available. Suggestions use Rules v2; review each result before recording an official assessment."));
                        (_c = this.domElement.querySelector('#nwAiActGenerateBatch')) === null || _c === void 0 ? void 0 : _c.focus();
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.getAiSuggestionStatus = function (record) {
        var saved = this.aiActItems.get(record.AgentId);
        var status = String((saved === null || saved === void 0 ? void 0 : saved.AISuggestionStatus) || 'No suggestion');
        var currentHash = hashText("Rules v2 policy guidance\n".concat(this.aiSuggestionInputs(record)));
        var savedHash = String((saved === null || saved === void 0 ? void 0 : saved.AISuggestionSourceHash) || '');
        if (savedHash && savedHash !== currentHash && status !== 'No suggestion') {
            return 'Re-suggest needed';
        }
        return status;
    };
    NwAgentBuilderWebPart.prototype.aiSuggestionInputs = function (record) {
        return [
            "Agent: ".concat(record.Agent || ''),
            "Description: ".concat(record.AgentDescription || ''),
            "Purpose/theme: ".concat(record.Theme || ''),
            "Knowledge sources: ".concat(record.KnowledgeSources || ''),
            "Connectors: ".concat(record.Connectors || ''),
            "Platform: ".concat(record.Platform || '')
        ].join('\n');
    };
    NwAgentBuilderWebPart.prototype.aiSuggestionForRecord = function (record) {
        var inputs = this.aiSuggestionInputs(record);
        var sourceHash = hashText("Rules v2 policy guidance\n".concat(inputs));
        var text = inputs.toLocaleLowerCase();
        var category = 'Not enough information';
        var rationale = 'Rules v2 found no specific cue in the available metadata. This is not evidence that the agent is out of scope or low risk; a human must review intended use and supporting documentation.';
        var status = 'Not enough information';
        if (/\b(social scoring|subliminal|exploit(?:ing)? (?:the )?vulnerabilit|real[- ]time remote biometric identification|emotion recognition (?:in|at) (?:the )?workplace)\b/i.test(text)) {
            category = 'Prohibited (unacceptable risk)';
            rationale = 'Suggested category: Prohibited (unacceptable risk). Reason: the metadata contains cues linked to practices that Article 5 of the EU AI Act can prohibit (for example social scoring or certain workplace emotion-recognition use). Article 5 is the section that lists AI practices that are banned in the EU, subject to specific legal conditions and exceptions. This is a metadata cue only; a qualified human reviewer must confirm the real intended use, context, and legal applicability.';
            status = 'Suggested – awaiting review';
        }
        else if (/\b(recruit(?:ment|ing)?|hiring|employment decision|worker management|education admission|student assessment|creditworthiness|credit scoring|essential services|law enforcement|migration|border control|administration of justice|critical infrastructure|biometric identification)\b/i.test(text)) {
            category = 'High-risk';
            rationale = 'Suggested category: High-risk. Reason: the metadata contains cues linked to domains listed in Annex III of the EU AI Act (for example employment, education, creditworthiness, essential services, or law enforcement). This does not automatically classify the agent as high-risk; a qualified human reviewer must validate the exact use case, deployment context, and whether Article 6/Annex conditions are met.';
            status = 'Suggested – awaiting review';
        }
        else if (/\b(chatbot|conversational agent|generative ai|ai.generated|synthetic content|emotion recognition|biometric categorisation)\b/i.test(text)) {
            category = 'Limited risk (transparency)';
            rationale = 'Suggested category: Limited risk (transparency). Reason: the metadata suggests user-facing AI interaction or AI-generated/synthetic content, which can trigger transparency duties under Article 50 (for example informing users that they are interacting with AI). A qualified human reviewer must confirm the real interaction flow, disclosure controls, and whether additional obligations apply.';
            status = 'Suggested – awaiting review';
        }
        rationale += '\n\n' + this.aiActPolicyGuidance();
        return { category: category, confidence: 'Low', rationale: rationale, inputs: inputs, sourceHash: sourceHash, status: status };
    };
    NwAgentBuilderWebPart.prototype.aiActPolicyGuidance = function () {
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
    };
    NwAgentBuilderWebPart.prototype.renderAiActQueue = function () {
        var _this = this;
        var counts = this.domElement.querySelector('#nwAiActQueueCounts');
        var queue = this.domElement.querySelector('#nwAiActQueue');
        var filter = this.domElement.querySelector('#nwAiActQueueFilter');
        var batchButton = this.domElement.querySelector('#nwAiActGenerateBatch');
        if (!counts || !queue || !filter || !batchButton) {
            return;
        }
        var statuses = this.aiActRecords.map(function (record) { return _this.getAiSuggestionStatus(record); });
        var countBy = function (status) { return statuses.filter(function (candidate) { return candidate === status; }).length; };
        var chips = ['No suggestion', 'Suggested – awaiting review', 'Confirmed by a person', 'Rejected', 'Not enough information', 'Re-suggest needed']
            .map(function (status) { return "".concat(status, ": ").concat(countBy(status).toLocaleString()); });
        counts.textContent = "".concat(this.aiActRecords.length.toLocaleString(), " agents \u00B7 ").concat(chips.join(' · '));
        var available = this.aiActRecords.filter(function (record) {
            var status = _this.getAiSuggestionStatus(record);
            return status === 'No suggestion' || status === 'Re-suggest needed';
        }).length;
        batchButton.disabled = available === 0;
        batchButton.title = available
            ? "".concat(Math.min(100, available), " eligible agent(s) in the next batch")
            : 'There are no new or changed agents awaiting a suggestion.';
        var filterValue = filter.value;
        var records = this.aiActRecords
            .map(function (record, index) { return ({ record: record, index: index, status: _this.getAiSuggestionStatus(record) }); })
            .filter(function (entry) { return filterValue === 'All' || entry.status === filterValue; });
        var start = this.aiActQueuePageNumber * 100;
        var visible = records.slice(start, start + 100);
        var table = document.createElement('table');
        table.style.cssText = 'border-collapse:collapse;width:100%;min-width:780px;font:13px "Segoe UI",Arial,sans-serif';
        var header = document.createElement('tr');
        ['Agent', 'Agent ID', 'Suggested category', 'Confidence', 'Status', ''].forEach(function (text) {
            var cell = document.createElement('th');
            cell.textContent = text;
            cell.style.cssText = 'padding:9px;text-align:left;background:#F7F3FB;color:#3C1053;border-bottom:1px solid #D9CBE2';
            header.appendChild(cell);
        });
        var thead = document.createElement('thead');
        thead.appendChild(header);
        table.appendChild(thead);
        var body = document.createElement('tbody');
        visible.forEach(function (_a) {
            var record = _a.record, index = _a.index, status = _a.status;
            var item = _this.aiActItems.get(record.AgentId);
            var row = document.createElement('tr');
            [
                record.Agent,
                record.AgentId,
                String((item === null || item === void 0 ? void 0 : item.AISuggestedCategory) || '—'),
                String((item === null || item === void 0 ? void 0 : item.AISuggestionConfidence) || '—'),
                status
            ].forEach(function (text) {
                var cell = document.createElement('td');
                cell.textContent = text;
                cell.style.cssText = 'padding:8px;border-bottom:1px solid #E7DEF0;vertical-align:top';
                row.appendChild(cell);
            });
            var actionCell = document.createElement('td');
            var open = document.createElement('button');
            open.type = 'button';
            open.dataset.aiActOpen = String(index);
            open.textContent = 'Review';
            open.title = 'Open a separate review window. Suggestions are metadata prompts, not legal classifications. A person chooses the official category and attests to the decision.';
            open.style.cssText = "".concat(SECONDARY_BUTTON, "padding:6px 12px");
            actionCell.appendChild(open);
            var info = document.createElement('span');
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
        var controls = document.createElement('div');
        controls.style.cssText = 'display:flex;align-items:center;gap:8px;margin-top:8px';
        var previous = document.createElement('button');
        previous.type = 'button';
        previous.dataset.aiActPage = '-1';
        previous.textContent = 'Previous';
        previous.disabled = this.aiActQueuePageNumber === 0;
        previous.style.cssText = SECONDARY_BUTTON;
        var next = document.createElement('button');
        next.type = 'button';
        next.dataset.aiActPage = '1';
        next.textContent = 'Next';
        next.disabled = start + 100 >= records.length;
        next.style.cssText = SECONDARY_BUTTON;
        var pageLabel = document.createElement('span');
        pageLabel.textContent = records.length
            ? "Showing ".concat(start + 1, "\u2013").concat(Math.min(start + 100, records.length), " of ").concat(records.length.toLocaleString())
            : 'No agents match this queue filter.';
        controls.append(previous, next, pageLabel);
        queue.replaceChildren(table, controls);
    };
    NwAgentBuilderWebPart.prototype.generateAiActSuggestionBatch = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var list, candidates, button, completed_1;
            var _this = this;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        list = this.aiActRegisterList;
                        if (!list) {
                            throw new Error('The Governance Register is not loaded.');
                        }
                        candidates = this.aiActRecords.filter(function (record) {
                            var status = _this.getAiSuggestionStatus(record);
                            return status === 'No suggestion' || status === 'Re-suggest needed';
                        }).slice(0, 100);
                        if (!candidates.length) {
                            this.renderAiActQueue();
                            return [2 /*return*/];
                        }
                        button = this.domElement.querySelector('#nwAiActGenerateBatch');
                        if (button) {
                            button.disabled = true;
                            button.textContent = 'Generating…';
                        }
                        _a.label = 1;
                    case 1:
                        _a.trys.push([1, , 3, 4]);
                        completed_1 = 0;
                        return [4 /*yield*/, this.runPool(candidates, function (record) { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                                var item, suggestion;
                                return tslib_1.__generator(this, function (_a) {
                                    switch (_a.label) {
                                        case 0:
                                            item = this.aiActItems.get(record.AgentId);
                                            if (!item) {
                                                throw new Error("No Governance Register item was found for \"".concat(record.Agent, "\". Sync the dashboard before generating suggestions."));
                                            }
                                            suggestion = this.aiSuggestionForRecord(record);
                                            return [4 /*yield*/, this.saveItem(list, {
                                                    AISuggestedCategory: suggestion.category,
                                                    AISuggestionConfidence: suggestion.confidence,
                                                    AISuggestionStatus: suggestion.status,
                                                    AISuggestionRationale: suggestion.rationale,
                                                    AISuggestionInputs: suggestion.inputs,
                                                    AISuggestionMethod: 'Rules v2 — metadata cues plus EU regulation / UK policy category guidance; no AI service.',
                                                    AISuggestionGeneratedOn: new Date().toISOString(),
                                                    AISuggestionSourceHash: suggestion.sourceHash
                                                }, item.Id)];
                                        case 1:
                                            _a.sent();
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
                                            completed_1++;
                                            if (completed_1 % 10 === 0 || completed_1 === candidates.length) {
                                                this.setFeatureModalStatus('#nwAiActStatus', "Generated ".concat(completed_1, " of ").concat(candidates.length, " suggestions\u2026"));
                                            }
                                            return [2 /*return*/];
                                    }
                                });
                            }); }, function () { return undefined; })];
                    case 2:
                        _a.sent();
                        this.renderAiActQueue();
                        this.setFeatureModalStatus('#nwAiActStatus', "".concat(completed_1, " suggestion(s) saved to the queue. Review them before confirming or rejecting any result."));
                        return [3 /*break*/, 4];
                    case 3:
                        if (button) {
                            button.textContent = 'Generate next 100 suggestions';
                        }
                        this.renderAiActQueue();
                        return [7 /*endfinally*/];
                    case 4: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.loadAiActAgent = function (index) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var loadVersion, record, list, requiredFields, missing, agentId, selectFields, params, response, detail, result, items, saved;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        loadVersion = ++this.aiActLoadVersion;
                        record = this.aiActRecords[index];
                        if (!record) {
                            throw new Error('Select an agent from the matching results.');
                        }
                        this.setFeatureModalStatus('#nwAiActStatus', "Loading the saved checklist for ".concat(record.Agent, "\u2026"));
                        return [4 /*yield*/, this.resolveList('register')];
                    case 1:
                        list = _a.sent();
                        requiredFields = [
                            'AgentId', 'DeploymentJurisdictions',
                            'AgentDescription', 'Platform', 'AISuggestedCategory', 'AISuggestionConfidence', 'AISuggestionStatus',
                            'AISuggestionRationale', 'AISuggestionInputs', 'AISuggestionMethod', 'AISuggestionGeneratedOn',
                            'AISuggestionSourceHash', 'EUAIActCategory', 'EUAIActRationale', 'EUAIActReviewStatus',
                            'EUAIActReviewedBy', 'EUAIActReviewedOn', 'EUAIActCategoryConfirmedBy', 'EUAIActCategoryConfirmedOn',
                            'EUAIActReviewerAttested', 'EUAIActReviewDecision'
                        ];
                        missing = requiredFields.filter(function (name) { return !list.fields[name]; });
                        if (missing.length) {
                            throw new Error("The Governance Register is missing screening fields (".concat(missing.join(', '), "). A site owner must run Set up lists & folders first."));
                        }
                        agentId = list.fields.AgentId;
                        if (!agentId) {
                            throw new Error('The Agent ID field is not available in the Governance Register.');
                        }
                        selectFields = requiredFields.map(function (name) { return list.fields[name].entityName; });
                        params = new URLSearchParams({
                            '$select': "Id,".concat(selectFields.join(',')),
                            '$filter': "".concat(agentId.entityName, " eq '").concat(record.AgentId.replace(/'/g, "''"), "'"),
                            '$top': '2'
                        });
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(list.title), "/items?").concat(params.toString()))];
                    case 2:
                        response = _a.sent();
                        if (!!response.ok) return [3 /*break*/, 4];
                        return [4 /*yield*/, response.text()];
                    case 3:
                        detail = _a.sent();
                        throw new Error("Could not load this agent's saved review (".concat(response.status, "): ").concat(detail.slice(0, 400)));
                    case 4: return [4 /*yield*/, response.json()];
                    case 5:
                        result = _a.sent();
                        items = result.value || [];
                        if (loadVersion !== this.aiActLoadVersion || !this.aiActReviewWindow || this.aiActReviewWindow.closed) {
                            return [2 /*return*/];
                        }
                        if (items.length !== 1) {
                            throw new Error(items.length
                                ? "More than one register record uses Agent ID \"".concat(record.AgentId, "\". Resolve the duplicate before screening.")
                                : "No register item was found for \"".concat(record.Agent, "\". Sync the dashboard to the Governance Register first."));
                        }
                        this.selectedAiActRecord = record;
                        this.selectedAiActList = list;
                        this.selectedAiActItemId = items[0].Id;
                        saved = { Id: items[0].Id };
                        requiredFields.forEach(function (name) { saved[name] = items[0][list.fields[name].entityName]; });
                        this.aiActItems.set(record.AgentId, saved);
                        this.populateAiActForm(record, list, items[0]);
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.populateAiActForm = function (record, list, item) {
        var _this = this;
        var value = function (name) {
            var field = list.fields[name];
            var raw = field ? item[field.entityName] : '';
            return raw === null || raw === undefined ? '' : String(raw);
        };
        var savedSuggestion = this.aiActItems.get(record.AgentId);
        var generatedSuggestion = this.aiSuggestionForRecord(record);
        var inputValues = {
            '#nwAiActJurisdictions': value('DeploymentJurisdictions'),
            '#nwAiActSuggestedCategory': String((savedSuggestion === null || savedSuggestion === void 0 ? void 0 : savedSuggestion.AISuggestedCategory) || generatedSuggestion.category),
            '#nwAiActSuggestionConfidence': String((savedSuggestion === null || savedSuggestion === void 0 ? void 0 : savedSuggestion.AISuggestionConfidence) || generatedSuggestion.confidence),
            '#nwAiActSuggestionRationale': String((savedSuggestion === null || savedSuggestion === void 0 ? void 0 : savedSuggestion.AISuggestionRationale) || generatedSuggestion.rationale) +
                ((savedSuggestion === null || savedSuggestion === void 0 ? void 0 : savedSuggestion.AISuggestionRationale) && String(savedSuggestion.AISuggestionMethod || '').indexOf('Rules v2') !== 0
                    ? '\n\n' + this.aiActPolicyGuidance() : ''),
            '#nwAiActOfficialCategory': value('EUAIActCategory') || 'Not assessed'
        };
        var jurisdictionInput = this.aiActRoot.querySelector('#nwAiActJurisdictions');
        if (jurisdictionInput) {
            Array.from(jurisdictionInput.options).filter(function (option) { return option.dataset.savedJurisdiction === 'true'; }).forEach(function (option) { return option.remove(); });
            var savedJurisdiction_1 = value('DeploymentJurisdictions');
            if (savedJurisdiction_1 && !Array.from(jurisdictionInput.options).some(function (option) { return option.value === savedJurisdiction_1; })) {
                var option = jurisdictionInput.ownerDocument.createElement('option');
                option.value = savedJurisdiction_1;
                option.textContent = "".concat(savedJurisdiction_1, " (saved value)");
                option.dataset.savedJurisdiction = 'true';
                jurisdictionInput.appendChild(option);
            }
        }
        Object.keys(inputValues).forEach(function (selector) {
            var element = _this.aiActRoot.querySelector(selector);
            if (element) {
                element.value = inputValues[selector];
            }
        });
        var title = this.aiActRoot.querySelector('#nwAiActAgentName');
        var form = this.aiActRoot.querySelector('#nwAiActForm');
        var save = this.aiActRoot.querySelector('#nwAiActSave');
        if (title) {
            title.textContent = "".concat(record.Agent, " \u00B7 ").concat(record.AgentId);
        }
        if (form) {
            form.hidden = false;
        }
        if (save) {
            save.disabled = false;
        }
        var suggestionStatus = this.getAiSuggestionStatus(record);
        var hasPendingSuggestion = suggestionStatus === 'Suggested – awaiting review' || suggestionStatus === 'Not enough information';
        var confirmButton = this.aiActRoot.querySelector('#nwAiActConfirm');
        var rejectButton = this.aiActRoot.querySelector('#nwAiActReject');
        if (confirmButton) {
            confirmButton.disabled = !hasPendingSuggestion;
        }
        if (rejectButton) {
            rejectButton.disabled = !hasPendingSuggestion;
        }
        var attestation = this.aiActRoot.querySelector('#nwAiActReviewerAttestation');
        if (attestation) {
            attestation.checked = false;
        }
        this.showAiActLastReview(value('EUAIActReviewedBy'), value('EUAIActReviewedOn'), value('EUAIActReviewDecision'), value('EUAIActReviewerAttested') === 'true', value('EUAIActCategoryConfirmedBy'), value('EUAIActCategoryConfirmedOn'));
        this.updateAiActSuggestions();
        this.setFeatureModalStatus('#nwAiActStatus', suggestionStatus === 'Re-suggest needed'
            ? 'This suggestion is stale. Close this window and regenerate it before accepting or rejecting.'
            : 'Review the policy guidance, choose the official category, and confirm the reviewer attestation before accepting or rejecting.');
    };
    NwAgentBuilderWebPart.prototype.updateAiActSuggestions = function () {
        var record = this.selectedAiActRecord;
        var container = this.aiActRoot.querySelector('#nwAiActSuggestions');
        if (!record || !container) {
            return;
        }
        container.textContent = "Agent description: ".concat(record.AgentDescription || 'Not exported', ". ") +
            'Confirm actual intended use and supporting evidence with the owner. The guidance below is advisory; your official category selection is saved only when you accept the reviewed category.';
    };
    NwAgentBuilderWebPart.prototype.saveAiActChecklist = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var record, list, itemId, save, jurisdictions;
            var _a;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        record = this.selectedAiActRecord;
                        list = this.selectedAiActList;
                        itemId = this.selectedAiActItemId;
                        save = this.aiActRoot.querySelector('#nwAiActSave');
                        if (!record || !list || !itemId || !save) {
                            throw new Error('Select an agent and load its register record before saving.');
                        }
                        if (this.aiActSaving) {
                            throw new Error('A review save is already in progress.');
                        }
                        jurisdictions = ((_a = this.aiActRoot.querySelector('#nwAiActJurisdictions')) === null || _a === void 0 ? void 0 : _a.value) || '';
                        if (!jurisdictions) {
                            throw new Error('Choose a deployment jurisdiction first.');
                        }
                        this.aiActSaving = true;
                        save.disabled = true;
                        save.textContent = 'Saving…';
                        this.setFeatureModalStatus('#nwAiActStatus', "Saving jurisdiction for ".concat(record.Agent, "\u2026"));
                        _b.label = 1;
                    case 1:
                        _b.trys.push([1, , 3, 4]);
                        return [4 /*yield*/, this.saveItem(list, { DeploymentJurisdictions: jurisdictions }, itemId)];
                    case 2:
                        _b.sent();
                        this.setFeatureModalStatus('#nwAiActStatus', "Jurisdiction saved for ".concat(record.Agent, ". This does not attest or complete the EU AI Act review."));
                        return [3 /*break*/, 4];
                    case 3:
                        this.aiActSaving = false;
                        save.disabled = false;
                        save.textContent = 'Save jurisdiction';
                        return [7 /*endfinally*/];
                    case 4: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.saveAiActReviewDecision = function (confirm) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var record, list, itemId, status, reviewer, reviewedOn, jurisdictions, values, officialCategory, action, item;
            var _a, _b, _c, _d, _e;
            return tslib_1.__generator(this, function (_f) {
                switch (_f.label) {
                    case 0:
                        record = this.selectedAiActRecord;
                        list = this.selectedAiActList;
                        itemId = this.selectedAiActItemId;
                        if (!record || !list || !itemId) {
                            throw new Error('Select an agent and load its register record before reviewing a suggestion.');
                        }
                        if (this.aiActSaving) {
                            throw new Error('A review save is already in progress.');
                        }
                        if (!((_a = this.aiActRoot.querySelector('#nwAiActReviewerAttestation')) === null || _a === void 0 ? void 0 : _a.checked)) {
                            throw new Error('Confirm the reviewer attestation before accepting or rejecting.');
                        }
                        status = this.getAiSuggestionStatus(record);
                        if (status !== 'Suggested – awaiting review' && status !== 'Not enough information') {
                            throw new Error('Generate a current suggestion before reviewing it.');
                        }
                        reviewer = this.context.pageContext.user.email || this.context.pageContext.user.loginName;
                        if (!reviewer) {
                            throw new Error('The signed-in account has no email or login name to record as reviewer.');
                        }
                        reviewedOn = new Date().toISOString();
                        jurisdictions = ((_b = this.aiActRoot.querySelector('#nwAiActJurisdictions')) === null || _b === void 0 ? void 0 : _b.value) || '';
                        if (!jurisdictions) {
                            throw new Error('Choose a deployment jurisdiction first.');
                        }
                        values = {
                            AISuggestionStatus: confirm ? 'Confirmed by a person' : 'Rejected',
                            DeploymentJurisdictions: jurisdictions,
                            EUAIActReviewerAttested: true,
                            EUAIActReviewDecision: confirm ? 'Accepted reviewed category' : 'Rejected suggestion',
                            EUAIActReviewedBy: reviewer,
                            EUAIActReviewedOn: reviewedOn
                        };
                        if (confirm) {
                            officialCategory = ((_c = this.aiActRoot.querySelector('#nwAiActOfficialCategory')) === null || _c === void 0 ? void 0 : _c.value) || '';
                            if (!officialCategory || ['Not assessed', 'Not classified'].indexOf(officialCategory) >= 0) {
                                throw new Error('Choose an official human-reviewed category, or Other / needs review if evidence is insufficient.');
                            }
                            values.EUAIActCategory = officialCategory;
                            values.EUAIActReviewStatus = 'In progress';
                            values.EUAIActCategoryConfirmedBy = reviewer;
                            values.EUAIActCategoryConfirmedOn = reviewedOn;
                        }
                        action = confirm ? 'Confirming suggestion and updating the official assessment…' : 'Rejecting suggestion…';
                        this.setFeatureModalStatus('#nwAiActStatus', action);
                        this.aiActSaving = true;
                        _f.label = 1;
                    case 1:
                        _f.trys.push([1, , 3, 4]);
                        return [4 /*yield*/, this.saveItem(list, values, itemId)];
                    case 2:
                        _f.sent();
                        item = this.aiActItems.get(record.AgentId);
                        if (item) {
                            Object.assign(item, values);
                        }
                        return [3 /*break*/, 4];
                    case 3:
                        this.aiActSaving = false;
                        return [7 /*endfinally*/];
                    case 4:
                        this.renderAiActQueue();
                        (_d = this.aiActRoot.querySelector('#nwAiActConfirm')) === null || _d === void 0 ? void 0 : _d.setAttribute('disabled', 'true');
                        (_e = this.aiActRoot.querySelector('#nwAiActReject')) === null || _e === void 0 ? void 0 : _e.setAttribute('disabled', 'true');
                        this.showAiActLastReview(reviewer, reviewedOn, String(values.EUAIActReviewDecision), true, confirm ? reviewer : '', confirm ? reviewedOn : '');
                        this.setFeatureModalStatus('#nwAiActStatus', confirm
                            ? "Human-reviewed category saved for ".concat(record.Agent, ", with reviewer attestation and date/time. Existing official rationale was preserved.")
                            : "Suggestion rejected for ".concat(record.Agent, ". Reviewer attestation and date/time saved; the existing official category and rationale were preserved."));
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.closeFeatureModal = function (selector) {
        var modal = this.domElement.querySelector(selector);
        if (modal) {
            modal.style.display = 'none';
        }
    };
    Object.defineProperty(NwAgentBuilderWebPart.prototype, "aiActRoot", {
        get: function () {
            return this.aiActReviewWindow && !this.aiActReviewWindow.closed
                ? this.aiActReviewWindow.document : this.domElement;
        },
        enumerable: false,
        configurable: true
    });
    NwAgentBuilderWebPart.prototype.openAiActReviewWindow = function () {
        var _this = this;
        var _a;
        this.closeAiActReviewWindow();
        var form = this.domElement.querySelector('#nwAiActForm');
        var footer = (_a = this.domElement.querySelector('#nwAiActCancel')) === null || _a === void 0 ? void 0 : _a.parentElement;
        var status = this.domElement.querySelector('#nwAiActStatus');
        if (!form || !footer || !status) {
            throw new Error('The review form could not be opened. Reload the page.');
        }
        var popup = window.open('', '_blank', 'popup,width=1100,height=900,resizable=yes,scrollbars=yes');
        if (!popup) {
            throw new Error('The browser blocked the review window. Allow pop-ups for this SharePoint site and click Review again.');
        }
        this.aiActReviewWindow = popup;
        var nodes = [form, footer, status];
        var anchors = nodes.map(function (node) {
            var _a;
            var anchor = document.createComment('EU AI Act review window');
            (_a = node.parentNode) === null || _a === void 0 ? void 0 : _a.insertBefore(anchor, node);
            return anchor;
        });
        var restored = false;
        var restore = function () {
            if (restored) {
                return;
            }
            restored = true;
            nodes.forEach(function (node, index) {
                var _a;
                (_a = anchors[index].parentNode) === null || _a === void 0 ? void 0 : _a.replaceChild(node, anchors[index]);
            });
            form.hidden = true;
            _this.restoreAiActReview = undefined;
            _this.aiActReviewWindow = undefined;
            _this.selectedAiActRecord = undefined;
            _this.selectedAiActList = undefined;
            _this.selectedAiActItemId = undefined;
            _this.aiActLoadVersion++;
        };
        this.restoreAiActReview = restore;
        popup.addEventListener('beforeunload', restore, { once: true });
        var doc = popup.document;
        doc.title = 'NatWest - EU AI Act human review';
        var main = doc.createElement('main');
        main.style.cssText = 'max-width:1040px;margin:0 auto;padding:24px;color:#3C1053;font:14px "Segoe UI",Arial,sans-serif;line-height:1.5';
        var heading = doc.createElement('h1');
        heading.textContent = 'EU AI Act suggestion - human review';
        heading.style.cssText = 'font-size:23px;border-bottom:3px solid #5A287D;padding-bottom:10px';
        main.appendChild(heading);
        var sources = this.domElement.querySelector('[aria-label="Official policy sources"]');
        if (sources) {
            main.appendChild(sources.cloneNode(true));
        }
        main.appendChild(status);
        main.appendChild(form);
        main.appendChild(footer);
        doc.body.replaceChildren(main);
        doc.body.style.margin = '0';
        form.hidden = true;
        ['#nwAiActSave', '#nwAiActConfirm', '#nwAiActReject'].forEach(function (selector) { var _a; return (_a = doc.querySelector(selector)) === null || _a === void 0 ? void 0 : _a.setAttribute('disabled', 'true'); });
        popup.focus();
    };
    NwAgentBuilderWebPart.prototype.closeAiActReviewWindow = function () {
        var _a;
        var popup = this.aiActReviewWindow;
        if (popup) {
            (_a = this.restoreAiActReview) === null || _a === void 0 ? void 0 : _a.call(this);
            if (!popup.closed) {
                popup.close();
            }
        }
    };
    NwAgentBuilderWebPart.prototype.showAiActLastReview = function (reviewer, reviewedOn, decision, attested, confirmedBy, confirmedOn) {
        var element = this.aiActRoot.querySelector('#nwAiActLastReview');
        if (element) {
            if (!reviewer) {
                element.textContent = 'No human review recorded yet.';
                return;
            }
            var reviewedText = reviewedOn ? new Date(reviewedOn).toLocaleString('en-GB') : 'date not recorded';
            var confirmedText = confirmedBy
                ? " \u00B7 Category confirmed by: ".concat(confirmedBy).concat(confirmedOn ? " \u00B7 ".concat(new Date(confirmedOn).toLocaleString('en-GB')) : '')
                : '';
            element.textContent = "Latest review: ".concat(decision || 'Previously recorded', " \u00B7 ").concat(reviewer, " \u00B7 ").concat(reviewedText, " \u00B7 EU AI Act reviewer attestation: ").concat(attested ? 'recorded' : 'not recorded').concat(confirmedText);
        }
    };
    NwAgentBuilderWebPart.prototype.clearLegacyPerCheckIndexes = function (spec, list) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var changed, title, _i, LEGACY_PER_CHECK_FIELDS_1, name_1, field, response, detail;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        if (spec.key !== 'register' && spec.key !== 'actions') {
                            return [2 /*return*/, undefined];
                        }
                        changed = false;
                        title = list.title;
                        _i = 0, LEGACY_PER_CHECK_FIELDS_1 = LEGACY_PER_CHECK_FIELDS;
                        _a.label = 1;
                    case 1:
                        if (!(_i < LEGACY_PER_CHECK_FIELDS_1.length)) return [3 /*break*/, 6];
                        name_1 = LEGACY_PER_CHECK_FIELDS_1[_i];
                        field = list.fields[name_1];
                        if (!field || !field.indexed) {
                            return [3 /*break*/, 5];
                        }
                        return [4 /*yield*/, this.spPost("".concat(this.listEndpoint(title), "/fields/getbyinternalnameortitle('").concat(field.internalName, "')"), {
                                headers: {
                                    Accept: 'application/json;odata=nometadata',
                                    'Content-Type': 'application/json;odata=nometadata',
                                    'X-HTTP-Method': 'MERGE',
                                    'IF-MATCH': '*'
                                },
                                body: JSON.stringify({ Indexed: false })
                            })];
                    case 2:
                        response = _a.sent();
                        if (!!response.ok) return [3 /*break*/, 4];
                        return [4 /*yield*/, response.text()];
                    case 3:
                        detail = _a.sent();
                        throw new Error("Could not remove the legacy index on \"".concat(name_1, "\" in \"").concat(title, "\" (").concat(response.status, "): ").concat(detail.slice(0, 300)));
                    case 4:
                        changed = true;
                        _a.label = 5;
                    case 5:
                        _i++;
                        return [3 /*break*/, 1];
                    case 6:
                        if (!changed) {
                            return [2 /*return*/, undefined];
                        }
                        return [2 /*return*/, this.resolveList(spec.key)];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.closeAiActModal = function () {
        var _a;
        this.closeAiActReviewWindow();
        this.closeFeatureModal('#nwAiActModal');
        this.selectedAiActRecord = undefined;
        this.selectedAiActList = undefined;
        this.selectedAiActItemId = undefined;
        (_a = this.domElement.querySelector('#nwAiSuggestions')) === null || _a === void 0 ? void 0 : _a.focus();
    };
    NwAgentBuilderWebPart.prototype.setFeatureModalStatus = function (selector, message, isError) {
        if (isError === void 0) { isError = false; }
        var status = (selector === '#nwAiActStatus' ? this.aiActRoot : this.domElement).querySelector(selector);
        if (status) {
            status.textContent = message;
            status.style.color = isError ? '#A8362A' : '#6B5C78';
        }
    };
    NwAgentBuilderWebPart.prototype.loadGovernanceList = function (key) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var searchInput, status, list, missingFields, error_10;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        this.governanceListKey = key;
                        this.governanceList = undefined;
                        this.governanceItems = [];
                        this.governanceCountLoaded = false;
                        this.selectedGovernanceItem = undefined;
                        this.governanceSearchQuery = '';
                        searchInput = this.domElement.querySelector('#nwGovernanceAgentSearch');
                        if (searchInput) {
                            searchInput.value = '';
                        }
                        if (this.governanceSearchTimer !== undefined) {
                            window.clearTimeout(this.governanceSearchTimer);
                            this.governanceSearchTimer = undefined;
                        }
                        this.resetGovernancePaging();
                        this.updateGovernanceTabs();
                        status = this.domElement.querySelector('#nwGovernanceStatus');
                        if (status) {
                            status.textContent = "Loading the ".concat(key === 'register' ? 'governance register' : 'action tracker', " from SharePoint\u2026");
                        }
                        this.closeGovernanceEditor();
                        return [4 /*yield*/, this.resolveList(key)];
                    case 1:
                        list = _a.sent();
                        if (list.missing.some(function (missing) { return missing === 'the whole list'; })) {
                            this.showSetupButton(true);
                            throw new Error("The SharePoint list \"".concat(list.title, "\" was not found. Use \"Set up lists & folders\" first."));
                        }
                        this.governanceList = list;
                        this.updateGovernanceDateFields();
                        this.resetGovernancePaging();
                        missingFields = list.spec.columns.filter(function (column) { return !list.fields[column.name]; }).map(function (column) { return column.title; });
                        if (missingFields.length) {
                            this.setGovernanceStatus("Some schema fields are not present in \"".concat(list.title, "\" and will be shown as unavailable: ").concat(missingFields.join(', '), "."));
                        }
                        return [4 /*yield*/, this.loadGovernancePage()];
                    case 2:
                        _a.sent();
                        _a.label = 3;
                    case 3:
                        _a.trys.push([3, 5, , 6]);
                        return [4 /*yield*/, this.loadGovernanceFilterOptions(list)];
                    case 4:
                        _a.sent();
                        return [3 /*break*/, 6];
                    case 5:
                        error_10 = _a.sent();
                        console.error('NW Agent Builder: could not load governance filter choices.', error_10);
                        this.setGovernanceStatus("Filter choices could not be loaded: ".concat(this.errorMessage(error_10), ". The list is still available."));
                        return [3 /*break*/, 6];
                    case 6: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.resetGovernancePaging = function () {
        this.governancePageNumber = 0;
        this.governancePageUrls = [this.buildGovernancePageUrl()];
    };
    NwAgentBuilderWebPart.prototype.applyGovernanceSearch = function (query) {
        var _this = this;
        if (this.governanceSearchTimer !== undefined) {
            window.clearTimeout(this.governanceSearchTimer);
            this.governanceSearchTimer = undefined;
        }
        var normalized = query.trim();
        this.governanceSearchQuery = normalized.length >= 2 ? normalized : '';
        this.governanceCountLoaded = false;
        this.governanceTotalCount = 0;
        this.resetGovernancePaging();
        this.loadGovernancePage().catch(function (error) { return _this.showGovernanceError(error); });
    };
    NwAgentBuilderWebPart.prototype.updateGovernanceDateFields = function () {
        var select = this.domElement.querySelector('#nwGovernanceDateField');
        var list = this.governanceList;
        if (!select || !list) {
            return;
        }
        var previousValue = select.value;
        var dateColumns = this.governanceListKey === 'register'
            ? [['DateCreated', 'Created on'], ['LastModifiedOn', 'Last modified'], ['LastUsedOn', 'Last used']]
            : [['FirstDetected', 'First detected'], ['DueDate', 'Due date']];
        select.replaceChildren(new Option('Select a date type', ''));
        dateColumns.forEach(function (_a) {
            var name = _a[0], label = _a[1];
            var schemaColumn = list.spec.columns.find(function (column) { return column.name === name; });
            if (schemaColumn && list.fields[name]) {
                select.add(new Option(label, name));
            }
        });
        select.value = dateColumns.some(function (_a) {
            var name = _a[0];
            return name === previousValue && !!list.fields[name];
        }) ? previousValue : '';
        select.disabled = dateColumns.every(function (_a) {
            var name = _a[0];
            return !list.fields[name];
        });
        select.title = select.disabled ? 'No date fields are available in this list.' : 'Choose the date column to filter.';
    };
    NwAgentBuilderWebPart.prototype.loadGovernanceFilterOptions = function (list) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var cached, franchiseField, agentNameField, publisherTypeField, agentStatusField, franchiseValues, agentNameValues, publisherTypeValues, agentStatusValues, fields, url, response, detail, page, items, next, options;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        cached = this.governanceFilterOptions[this.governanceListKey];
                        if (cached) {
                            this.populateGovernanceFilterOptions(cached);
                            return [2 /*return*/];
                        }
                        franchiseField = list.fields.Franchise;
                        agentNameField = list.fields.AgentName || list.fields.Title;
                        publisherTypeField = list.fields.PublisherType;
                        agentStatusField = list.fields.AgentStatus;
                        franchiseValues = new Map();
                        agentNameValues = new Map();
                        publisherTypeValues = new Map();
                        agentStatusValues = new Map();
                        fields = [franchiseField === null || franchiseField === void 0 ? void 0 : franchiseField.entityName, agentNameField === null || agentNameField === void 0 ? void 0 : agentNameField.entityName, publisherTypeField === null || publisherTypeField === void 0 ? void 0 : publisherTypeField.entityName, agentStatusField === null || agentStatusField === void 0 ? void 0 : agentStatusField.entityName]
                            .filter(function (name) { return !!name; });
                        if (!fields.length) {
                            throw new Error("Neither franchise nor agent name fields are available in \"".concat(list.title, "\"."));
                        }
                        url = "".concat(this.listEndpoint(list.title), "/items?").concat(new URLSearchParams({
                            '$select': tslib_1.__spreadArray(['Id'], fields, true).join(','),
                            '$orderby': 'Id',
                            '$top': String(GOVERNANCE_FILTER_OPTIONS_PAGE_SIZE)
                        }).toString());
                        _a.label = 1;
                    case 1:
                        if (!url) return [3 /*break*/, 6];
                        return [4 /*yield*/, this.spGet(url)];
                    case 2:
                        response = _a.sent();
                        if (!!response.ok) return [3 /*break*/, 4];
                        return [4 /*yield*/, response.text()];
                    case 3:
                        detail = _a.sent();
                        throw new Error("Could not read franchise and agent-name choices from \"".concat(list.title, "\" (").concat(response.status, "): ").concat(detail.slice(0, 250)));
                    case 4: return [4 /*yield*/, response.json()];
                    case 5:
                        page = _a.sent();
                        items = (page.value || []);
                        items.forEach(function (item) {
                            if (franchiseField) {
                                var value = String(item[franchiseField.entityName] || '').trim();
                                if (value) {
                                    franchiseValues.set(value.toLocaleLowerCase(), value);
                                }
                            }
                            if (agentNameField) {
                                var value = String(item[agentNameField.entityName] || '').trim();
                                if (value) {
                                    agentNameValues.set(value.toLocaleLowerCase(), value);
                                }
                            }
                            if (publisherTypeField) {
                                var value = String(item[publisherTypeField.entityName] || '').trim();
                                if (value) {
                                    publisherTypeValues.set(value.toLocaleLowerCase(), value);
                                }
                            }
                            if (agentStatusField) {
                                var value = String(item[agentStatusField.entityName] || '').trim();
                                if (value) {
                                    agentStatusValues.set(value.toLocaleLowerCase(), value);
                                }
                            }
                        });
                        next = page['@odata.nextLink'] || page['odata.nextLink'];
                        url = typeof next === 'string' ? next : '';
                        return [3 /*break*/, 1];
                    case 6:
                        options = {
                            franchises: Array.from(franchiseValues.values()).sort(function (a, b) { return a.localeCompare(b); }),
                            agentNames: Array.from(agentNameValues.values()).sort(function (a, b) { return a.localeCompare(b); }),
                            publisherTypes: Array.from(publisherTypeValues.values()).sort(function (a, b) { return a.localeCompare(b); }),
                            agentStatuses: Array.from(agentStatusValues.values()).sort(function (a, b) { return a.localeCompare(b); })
                        };
                        this.governanceFilterOptions[this.governanceListKey] = options;
                        this.populateGovernanceFilterOptions(options);
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.populateGovernanceFilterOptions = function (options) {
        var franchise = this.domElement.querySelector('#nwGovernanceFranchise');
        var publisherType = this.domElement.querySelector('#nwGovernancePublisherType');
        var agentStatus = this.domElement.querySelector('#nwGovernanceAgentStatus');
        var agentNameOptions = this.domElement.querySelector('#nwGovernanceAgentNameOptions');
        var agentName = this.domElement.querySelector('#nwGovernanceAgentName');
        if (franchise) {
            var selected = franchise.value;
            franchise.replaceChildren(new Option('All franchises', ''));
            options.franchises.forEach(function (value) { return franchise.add(new Option(value, value)); });
            franchise.value = options.franchises.indexOf(selected) >= 0 ? selected : '';
            franchise.disabled = options.franchises.length === 0;
            franchise.title = franchise.disabled ? 'No franchise values are available in this list.' : '';
        }
        if (publisherType) {
            var selected = publisherType.value;
            publisherType.replaceChildren(new Option('All publisher types', ''));
            options.publisherTypes.forEach(function (value) { return publisherType.add(new Option(value, value)); });
            publisherType.value = options.publisherTypes.indexOf(selected) >= 0 ? selected : '';
            publisherType.disabled = options.publisherTypes.length === 0;
            publisherType.title = publisherType.disabled ? 'No publisher type values are available in this list.' : '';
        }
        if (agentStatus) {
            var selected = agentStatus.value;
            agentStatus.replaceChildren(new Option('All statuses', ''));
            var mergedStatuses = AGENT_STATUS_FILTER_OPTIONS
                .concat(options.agentStatuses.filter(function (value) { return AGENT_STATUS_FILTER_OPTIONS.indexOf(value) < 0; }));
            mergedStatuses.forEach(function (value) { return agentStatus.add(new Option(value, value)); });
            agentStatus.value = mergedStatuses.indexOf(selected) >= 0 ? selected : '';
            agentStatus.disabled = mergedStatuses.length === 0;
            agentStatus.title = agentStatus.disabled ? 'No agent status values are available in this list.' : '';
        }
        if (agentNameOptions) {
            agentNameOptions.replaceChildren.apply(agentNameOptions, options.agentNames.map(function (value) { return new Option(value, value); }));
        }
        if (agentName) {
            agentName.disabled = options.agentNames.length === 0;
            agentName.title = agentName.disabled ? 'No agent names are available in this list.' : '';
        }
    };
    NwAgentBuilderWebPart.prototype.buildGovernancePageUrl = function () {
        var _a, _b, _c, _d, _e, _f, _g, _h, _j, _k, _l, _m;
        var list = this.governanceList;
        if (!list) {
            return '';
        }
        var select = ['Id'];
        var expand = [];
        if (list.fields.Title) {
            select.push(list.fields.Title.entityName);
        }
        list.spec.columns.forEach(function (column) {
            var field = list.fields[column.name];
            if (!field) {
                return;
            }
            if (field.type === 'User') {
                select.push("".concat(field.entityName, "/Id"), "".concat(field.entityName, "/Title"), "".concat(field.entityName, "/EMail"));
                expand.push(field.entityName);
            }
            else {
                select.push(field.entityName);
            }
        });
        var params = new URLSearchParams();
        params.set('$select', select.join(','));
        params.set('$orderby', 'Id');
        params.set('$top', String(GOVERNANCE_PAGE_SIZE));
        if (expand.length) {
            params.set('$expand', Array.from(new Set(expand)).join(','));
        }
        var filters = [];
        if (this.governanceSearchQuery) {
            var searchableFields = ['AgentId', 'OwnerUPN']
                .map(function (name) { var _a; return (_a = list.fields[name]) === null || _a === void 0 ? void 0 : _a.entityName; })
                .filter(function (name) { return !!name; });
            if (!searchableFields.length) {
                throw new Error("No searchable Agent ID or owner fields were found in \"".concat(list.title, "\"."));
            }
            var escapedQuery_1 = this.governanceSearchQuery.replace(/'/g, "''");
            filters.push("(".concat(searchableFields.map(function (name) { return "startswith(".concat(name, ",'").concat(escapedQuery_1, "')"); }).join(' or '), ")"));
        }
        var franchise = (_a = this.domElement.querySelector('#nwGovernanceFranchise')) === null || _a === void 0 ? void 0 : _a.value.trim();
        if (franchise) {
            var field = list.fields.Franchise;
            if (!field) {
                throw new Error("Franchise filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
            }
            filters.push("".concat(field.entityName, " eq '").concat(franchise.replace(/'/g, "''"), "'"));
        }
        var publisherType = (_b = this.domElement.querySelector('#nwGovernancePublisherType')) === null || _b === void 0 ? void 0 : _b.value.trim();
        if (publisherType) {
            var field = list.fields.PublisherType;
            if (!field) {
                throw new Error("Publisher type filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
            }
            filters.push("".concat(field.entityName, " eq '").concat(publisherType.replace(/'/g, "''"), "'"));
        }
        var agentStatus = (_c = this.domElement.querySelector('#nwGovernanceAgentStatus')) === null || _c === void 0 ? void 0 : _c.value.trim();
        if (agentStatus) {
            var field = list.fields.AgentStatus;
            if (!field) {
                throw new Error("Agent status filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
            }
            filters.push("".concat(field.entityName, " eq '").concat(agentStatus.replace(/'/g, "''"), "'"));
        }
        var agentName = (_d = this.domElement.querySelector('#nwGovernanceAgentName')) === null || _d === void 0 ? void 0 : _d.value.trim();
        if (agentName) {
            var field = list.fields.AgentName || list.fields.Title;
            if (!field) {
                throw new Error("Agent name filtering is not available in \"".concat(list.title, "\"."));
            }
            filters.push("".concat(field.entityName, " eq '").concat(agentName.replace(/'/g, "''"), "'"));
        }
        var decision = (_e = this.domElement.querySelector('#nwGovernanceDecision')) === null || _e === void 0 ? void 0 : _e.value;
        if (decision) {
            var field = list.fields.GovernanceDecision;
            if (!field) {
                throw new Error("Governance decision filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
            }
            filters.push("".concat(field.entityName, " eq '").concat(decision.replace(/'/g, "''"), "'"));
        }
        if (this.governanceListKey === 'register') {
            var issuesFilter = (_f = this.domElement.querySelector('#nwGovernanceIssuesFilter')) === null || _f === void 0 ? void 0 : _f.value;
            if (issuesFilter) {
                var field = list.fields.IssueCount;
                if (!field) {
                    throw new Error("Issues filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
                }
                filters.push("".concat(field.entityName, " ").concat(issuesFilter === 'positive' ? 'gt 0' : 'eq 0'));
            }
        }
        else {
            var check = (_g = this.domElement.querySelector('#nwGovernanceChecksFilter')) === null || _g === void 0 ? void 0 : _g.value;
            if (check) {
                var field = list.fields.CheckKey;
                if (!field) {
                    throw new Error("Checks filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
                }
                filters.push("".concat(field.entityName, " eq '").concat(check.replace(/'/g, "''"), "'"));
            }
        }
        var needsAction = (_h = this.domElement.querySelector('#nwGovernanceNeedsAction')) === null || _h === void 0 ? void 0 : _h.value;
        if (needsAction) {
            var field = list.fields.NeedsAction;
            if (!field) {
                throw new Error("Needs action filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
            }
            filters.push("".concat(field.entityName, " eq ").concat(needsAction));
        }
        var priority = (_j = this.domElement.querySelector('#nwGovernanceHighestPriority')) === null || _j === void 0 ? void 0 : _j.value;
        if (priority) {
            var field = list.fields.HighestPriority;
            if (!field) {
                throw new Error("Priority filtering is not available in \"".concat(list.title, "\". Run Set up lists & folders to add the missing column."));
            }
            filters.push("".concat(field.entityName, " eq '").concat(priority.replace(/'/g, "''"), "'"));
        }
        var dateFieldKey = (_k = this.domElement.querySelector('#nwGovernanceDateField')) === null || _k === void 0 ? void 0 : _k.value;
        var dateFrom = (_l = this.domElement.querySelector('#nwGovernanceDateFrom')) === null || _l === void 0 ? void 0 : _l.value;
        var dateTo = (_m = this.domElement.querySelector('#nwGovernanceDateTo')) === null || _m === void 0 ? void 0 : _m.value;
        if (dateFieldKey && (dateFrom || dateTo)) {
            var field = list.fields[dateFieldKey];
            if (!field) {
                throw new Error("The selected date field is not available in \"".concat(list.title, "\"."));
            }
            if (dateFrom && dateTo && dateFrom > dateTo) {
                throw new Error('The date range is invalid: the From date must be on or before the To date.');
            }
            if (dateFrom) {
                filters.push("".concat(field.entityName, " ge datetime'").concat(dateFrom, "T00:00:00Z'"));
            }
            if (dateTo) {
                var endDate = new Date("".concat(dateTo, "T00:00:00Z"));
                endDate.setUTCDate(endDate.getUTCDate() + 1);
                filters.push("".concat(field.entityName, " lt datetime'").concat(endDate.toISOString().slice(0, 19), "Z'"));
            }
        }
        if (filters.length) {
            params.set('$filter', filters.join(' and '));
        }
        return "".concat(this.listEndpoint(list.title), "/items?").concat(params.toString());
    };
    NwAgentBuilderWebPart.prototype.loadGovernancePage = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var list, loadVersion, status, table, countResponse, countData, url, response, detail, page, rawItems, next, pageLabel, previous, nextButton, searchNote;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        list = this.governanceList;
                        if (!list) {
                            return [2 /*return*/];
                        }
                        loadVersion = ++this.governanceLoadVersion;
                        status = this.domElement.querySelector('#nwGovernanceStatus');
                        table = this.domElement.querySelector('#nwGovernanceTableWrap');
                        if (status) {
                            status.textContent = 'Loading SharePoint items…';
                        }
                        if (table) {
                            table.textContent = 'Loading…';
                        }
                        if (!(!this.hasGovernanceFilters() && !this.governanceCountLoaded)) return [3 /*break*/, 3];
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(list.title), "?$select=ItemCount"))];
                    case 1:
                        countResponse = _a.sent();
                        if (loadVersion !== this.governanceLoadVersion) {
                            return [2 /*return*/];
                        }
                        if (!countResponse.ok) {
                            throw new Error("Could not read the item count for \"".concat(list.title, "\" (").concat(countResponse.status, ")."));
                        }
                        return [4 /*yield*/, countResponse.json()];
                    case 2:
                        countData = _a.sent();
                        this.governanceTotalCount = Number(countData.ItemCount) || 0;
                        this.governanceCountLoaded = true;
                        _a.label = 3;
                    case 3:
                        if (this.hasGovernanceFilters()) {
                            this.governanceTotalCount = 0;
                        }
                        url = this.governancePageUrls[this.governancePageNumber] || this.buildGovernancePageUrl();
                        return [4 /*yield*/, this.spGet(url)];
                    case 4:
                        response = _a.sent();
                        if (loadVersion !== this.governanceLoadVersion) {
                            return [2 /*return*/];
                        }
                        if (!!response.ok) return [3 /*break*/, 6];
                        return [4 /*yield*/, response.text()];
                    case 5:
                        detail = _a.sent();
                        throw new Error("Could not read \"".concat(list.title, "\" (").concat(response.status, "): ").concat(detail.slice(0, 300)));
                    case 6: return [4 /*yield*/, response.json()];
                    case 7:
                        page = _a.sent();
                        rawItems = (page.value || []);
                        this.governanceItems = rawItems.map(function (raw) {
                            var item = { Id: Number(raw.Id) };
                            if (list.fields.Title) {
                                item.Title = raw[list.fields.Title.entityName];
                            }
                            list.spec.columns.forEach(function (column) {
                                var field = list.fields[column.name];
                                if (field) {
                                    item[column.name] = raw[field.entityName];
                                }
                            });
                            return item;
                        });
                        next = page['@odata.nextLink'] || page['odata.nextLink'];
                        if (typeof next === 'string') {
                            this.governancePageUrls[this.governancePageNumber + 1] = next;
                        }
                        else {
                            this.governancePageUrls.length = this.governancePageNumber + 1;
                        }
                        this.renderGovernanceTable();
                        pageLabel = this.domElement.querySelector('#nwGovernancePage');
                        if (pageLabel) {
                            pageLabel.textContent = "Page ".concat(this.governancePageNumber + 1, " \u00B7 ").concat(this.governanceItems.length, " shown \u00B7 ") +
                                (this.hasGovernanceFilters() ? ' matching filter results' : "".concat(this.governanceTotalCount.toLocaleString(), " total list items"));
                        }
                        previous = this.domElement.querySelector('#nwGovernancePrevious');
                        nextButton = this.domElement.querySelector('#nwGovernanceNext');
                        if (previous) {
                            previous.disabled = this.governancePageNumber === 0;
                            previous.style.opacity = previous.disabled ? '0.55' : '1';
                        }
                        if (nextButton) {
                            nextButton.disabled = !this.governancePageUrls[this.governancePageNumber + 1];
                            nextButton.style.opacity = nextButton.disabled ? '0.55' : '1';
                        }
                        searchNote = this.hasGovernanceFilters() ? ' Filters applied.' : '';
                        this.setGovernanceStatus("".concat(list.title, ": ").concat(this.governanceItems.length ? 'items loaded.' : 'no items on this page.').concat(searchNote));
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.hasGovernanceFilters = function () {
        var _a, _b, _c, _d, _e, _f, _g, _h, _j, _k, _l, _m;
        return !!(this.governanceSearchQuery ||
            ((_a = this.domElement.querySelector('#nwGovernanceFranchise')) === null || _a === void 0 ? void 0 : _a.value) ||
            ((_b = this.domElement.querySelector('#nwGovernancePublisherType')) === null || _b === void 0 ? void 0 : _b.value) ||
            ((_c = this.domElement.querySelector('#nwGovernanceAgentStatus')) === null || _c === void 0 ? void 0 : _c.value) ||
            ((_d = this.domElement.querySelector('#nwGovernanceAgentName')) === null || _d === void 0 ? void 0 : _d.value.trim()) ||
            ((_e = this.domElement.querySelector('#nwGovernanceDecision')) === null || _e === void 0 ? void 0 : _e.value) ||
            ((_f = this.domElement.querySelector('#nwGovernanceDateField')) === null || _f === void 0 ? void 0 : _f.value) &&
                (((_g = this.domElement.querySelector('#nwGovernanceDateFrom')) === null || _g === void 0 ? void 0 : _g.value) ||
                    ((_h = this.domElement.querySelector('#nwGovernanceDateTo')) === null || _h === void 0 ? void 0 : _h.value)) ||
            this.governanceListKey === 'register' && ((_j = this.domElement.querySelector('#nwGovernanceIssuesFilter')) === null || _j === void 0 ? void 0 : _j.value) ||
            this.governanceListKey === 'actions' && ((_k = this.domElement.querySelector('#nwGovernanceChecksFilter')) === null || _k === void 0 ? void 0 : _k.value) ||
            ((_l = this.domElement.querySelector('#nwGovernanceNeedsAction')) === null || _l === void 0 ? void 0 : _l.value) ||
            ((_m = this.domElement.querySelector('#nwGovernanceHighestPriority')) === null || _m === void 0 ? void 0 : _m.value));
    };
    NwAgentBuilderWebPart.prototype.updateGovernanceTabs = function () {
        var register = this.domElement.querySelector('#nwGovernanceRegisterTab');
        var actions = this.domElement.querySelector('#nwGovernanceActionsTab');
        var registerActive = this.governanceListKey === 'register';
        if (register) {
            register.setAttribute('aria-selected', String(registerActive));
            register.style.cssText = "".concat(registerActive ? PRIMARY_BUTTON : SECONDARY_BUTTON, "border-radius:8px 8px 0 0");
        }
        if (actions) {
            actions.setAttribute('aria-selected', String(!registerActive));
            actions.style.cssText = "".concat(!registerActive ? PRIMARY_BUTTON : SECONDARY_BUTTON, "border-radius:8px 8px 0 0");
        }
        var issuesFilter = this.domElement.querySelector('[data-governance-filter="issues"]');
        var checksFilter = this.domElement.querySelector('[data-governance-filter="checks"]');
        if (issuesFilter) {
            issuesFilter.style.display = registerActive ? 'flex' : 'none';
        }
        if (checksFilter) {
            checksFilter.style.display = registerActive ? 'none' : 'flex';
        }
    };
    NwAgentBuilderWebPart.prototype.renderGovernanceTable = function () {
        var _this = this;
        var list = this.governanceList;
        var container = this.domElement.querySelector('#nwGovernanceTableWrap');
        if (!list || !container) {
            return;
        }
        var table = document.createElement('table');
        table.style.cssText = 'border-collapse:separate;border-spacing:0;min-width:100%;width:max-content;font:12px Arial,Helvetica,sans-serif;color:#3C1053';
        var head = document.createElement('thead');
        var headerRow = document.createElement('tr');
        var actionHeader = document.createElement('th');
        actionHeader.textContent = 'Record';
        this.styleGovernanceHeader(actionHeader);
        headerRow.appendChild(actionHeader);
        var titleHeader = document.createElement('th');
        titleHeader.textContent = list.spec.titleLabel;
        this.styleGovernanceHeader(titleHeader);
        headerRow.appendChild(titleHeader);
        list.spec.columns.filter(function (column) { return column.governanceVisible !== false; }).forEach(function (column) {
            var cell = document.createElement('th');
            cell.textContent = column.title;
            _this.styleGovernanceHeader(cell);
            headerRow.appendChild(cell);
        });
        head.appendChild(headerRow);
        table.appendChild(head);
        var body = document.createElement('tbody');
        this.governanceItems.forEach(function (item) {
            var row = document.createElement('tr');
            var actionCell = document.createElement('td');
            actionCell.style.cssText = 'padding:6px;border-bottom:1px solid #E7DEF0;white-space:nowrap';
            var edit = document.createElement('button');
            edit.type = 'button';
            edit.dataset.governanceItem = String(item.Id);
            edit.textContent = 'View/Edit Register';
            edit.style.cssText = "".concat(BUTTON, "padding:5px 9px;background:#5A287D;color:#fff;border:1px solid #5A287D");
            actionCell.appendChild(edit);
            row.appendChild(actionCell);
            var titleCell = document.createElement('td');
            _this.setGovernanceCell(titleCell, item.Title, 'Title');
            row.appendChild(titleCell);
            list.spec.columns.filter(function (column) { return column.governanceVisible !== false; }).forEach(function (column) {
                var cell = document.createElement('td');
                _this.setGovernanceCell(cell, item[column.name], column.name);
                row.appendChild(cell);
            });
            body.appendChild(row);
        });
        table.appendChild(body);
        container.replaceChildren(table);
    };
    NwAgentBuilderWebPart.prototype.styleGovernanceHeader = function (cell) {
        cell.style.cssText = 'position:sticky;top:0;z-index:1;padding:9px 10px;text-align:left;white-space:nowrap;background:#F7F3FB;border-bottom:1px solid #D9CBE2;color:#3C1053;font-weight:700';
    };
    NwAgentBuilderWebPart.prototype.setGovernanceCell = function (cell, value, fieldName) {
        var text = this.governanceDisplayValue(value, fieldName);
        cell.textContent = text;
        cell.title = text;
        cell.style.cssText = 'max-width:260px;min-width:115px;padding:7px 10px;border-bottom:1px solid #E7DEF0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis';
    };
    NwAgentBuilderWebPart.prototype.governanceDisplayValue = function (value, fieldName) {
        var _a;
        if (value === null || value === undefined || value === '') {
            return '—';
        }
        if (typeof value === 'object') {
            var person = value;
            if (person.Title || person.EMail || person.Email) {
                return [person.Title, person.EMail || person.Email].filter(Boolean).join(' · ');
            }
            return String(value.results || '');
        }
        var column = (_a = this.governanceList) === null || _a === void 0 ? void 0 : _a.spec.columns.filter(function (candidate) { return candidate.name === fieldName; })[0];
        if ((column === null || column === void 0 ? void 0 : column.type) === 'Boolean') {
            return value === true || value === 1 || value === 'true' ? 'Yes' : 'No';
        }
        if ((column === null || column === void 0 ? void 0 : column.type) === 'DateTime' && typeof value === 'string') {
            var date = new Date(value);
            return isNaN(date.getTime()) ? value : date.toLocaleString();
        }
        return String(value);
    };
    NwAgentBuilderWebPart.prototype.renderGovernanceEditor = function () {
        var _this = this;
        var _a;
        var list = this.governanceList;
        var item = this.selectedGovernanceItem;
        var editor = this.domElement.querySelector('#nwGovernanceEditor');
        var editorModal = this.domElement.querySelector('#nwGovernanceEditorModal');
        var editorTitle = this.domElement.querySelector('#nwGovernanceEditorTitle');
        if (!list || !item || !editor || !editorModal || !editorTitle) {
            return;
        }
        editor.replaceChildren();
        editor.style.display = 'block';
        editorModal.style.display = 'flex';
        editorTitle.textContent = "".concat(list.spec.titleLabel, ": ").concat(this.governanceDisplayValue(item.Title, 'Title'));
        (_a = this.domElement.querySelector('#nwGovernanceEditorClose')) === null || _a === void 0 ? void 0 : _a.focus();
        var heading = document.createElement('h3');
        heading.textContent = "".concat(list.spec.titleLabel, ": ").concat(this.governanceDisplayValue(item.Title, 'Title'));
        heading.style.cssText = 'margin:0 0 4px;color:#3C1053;font:600 16px Arial,Helvetica,sans-serif';
        editor.appendChild(heading);
        var note = document.createElement('p');
        note.textContent = "SharePoint item ".concat(item.Id, ". Update the available fields below and save your changes to SharePoint.");
        note.style.cssText = 'margin:0 0 12px;color:#6B5C78';
        editor.appendChild(note);
        var form = document.createElement('form');
        form.style.cssText = 'display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:10px 14px';
        var titleWrap = document.createElement('label');
        titleWrap.style.cssText = 'display:flex;flex-direction:column;gap:4px;font-weight:600';
        titleWrap.textContent = list.spec.titleLabel;
        var titleValue = document.createElement('input');
        titleValue.type = 'text';
        titleValue.value = this.governanceDisplayValue(item.Title, 'Title');
        titleValue.readOnly = true;
        titleValue.style.cssText = 'box-sizing:border-box;width:100%;min-height:34px;padding:7px 8px;border:1px solid #E7DEF0;border-radius:4px;background:#F7F3FB;color:#3C1053;font:13px Arial,Helvetica,sans-serif';
        titleWrap.appendChild(titleValue);
        form.appendChild(titleWrap);
        var activeSection = '';
        list.spec.columns.filter(function (column) { return column.governanceVisible !== false; }).forEach(function (column) {
            if (column.section && column.section !== activeSection) {
                activeSection = column.section;
                var sectionHeading = document.createElement('h3');
                sectionHeading.textContent = column.section;
                sectionHeading.style.cssText = 'grid-column:1/-1;margin:16px 0 0;padding-bottom:7px;border-bottom:2px solid #5A287D;color:#3C1053;font:600 16px "Segoe UI",Arial,sans-serif';
                form.appendChild(sectionHeading);
            }
            var field = list.fields[column.name];
            var wrapper = document.createElement('label');
            wrapper.style.cssText = 'display:flex;flex-direction:column;gap:4px;font-weight:600';
            wrapper.textContent = column.title;
            if (field) {
                var input_1 = _this.createGovernanceInput(column, item[column.name]);
                var editable = column.owner === 'human';
                if (editable) {
                    input_1.dataset.governanceField = column.name;
                    if (column.name === 'Reviewer' || column.name === 'SignedOffBy') {
                        input_1.placeholder = "Enter the person's email or UPN";
                    }
                    if (column.name === 'ReviewStatus' && input_1 instanceof HTMLSelectElement) {
                        input_1.addEventListener('change', function () {
                            var status = input_1.value;
                            var currentUser = _this.context.pageContext.user;
                            var currentUpn = currentUser.email || currentUser.loginName || '';
                            var today = new Date();
                            var pad = function (part) { return part < 10 ? "0".concat(part) : String(part); };
                            var dateValue = "".concat(today.getFullYear(), "-").concat(pad(today.getMonth() + 1), "-").concat(pad(today.getDate()));
                            var fillIfEmpty = function (fieldName, value) {
                                var target = form.querySelector("[data-governance-field=\"".concat(fieldName, "\"]"));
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
                }
                else if (input_1 instanceof HTMLSelectElement || input_1 instanceof HTMLInputElement && (input_1.type === 'date' || input_1.type === 'datetime-local')) {
                    input_1.disabled = true;
                }
                else {
                    input_1.readOnly = true;
                }
                input_1.style.backgroundColor = editable ? '#fff' : '#F7F3FB';
                input_1.style.borderColor = editable ? '#C9BBD4' : '#E7DEF0';
                wrapper.appendChild(input_1);
            }
            else {
                var value = document.createElement('span');
                value.textContent = 'Column not found in this list';
                value.style.cssText = 'font-weight:400;padding:7px 8px;min-height:34px;background:#F7F3FB;border:1px solid #E7DEF0;border-radius:4px;overflow-wrap:anywhere';
                wrapper.appendChild(value);
            }
            form.appendChild(wrapper);
        });
        var actions = document.createElement('div');
        actions.style.cssText = 'grid-column:1/-1;display:flex;align-items:center;gap:8px;margin-top:8px;padding:12px 0;position:sticky;bottom:-20px;background:#FBF9FC;border-top:1px solid #E7DEF0';
        var save = document.createElement('button');
        save.type = 'submit';
        save.textContent = 'Save changes to SharePoint';
        save.style.cssText = PRIMARY_BUTTON;
        var cancel = document.createElement('button');
        cancel.type = 'button';
        cancel.textContent = 'Back to list';
        cancel.style.cssText = SECONDARY_BUTTON;
        cancel.addEventListener('click', function () { return _this.closeGovernanceEditor(); });
        actions.append(save, cancel);
        form.appendChild(actions);
        form.addEventListener('submit', function (event) {
            event.preventDefault();
            _this.saveGovernanceEditor(form, save).catch(function (error) {
                _this.showGovernanceError(error);
                save.disabled = false;
                save.textContent = 'Save changes to SharePoint';
            });
        });
        editor.appendChild(form);
    };
    NwAgentBuilderWebPart.prototype.createGovernanceInput = function (column, rawValue) {
        var _a;
        var value = column.type === 'User' && rawValue && typeof rawValue === 'object'
            ? String(rawValue.EMail || rawValue.Email || '')
            : rawValue === null || rawValue === undefined ? '' : String(rawValue);
        var input;
        if (column.type === 'Choice' || column.type === 'Boolean' || ((_a = column.editorChoices) === null || _a === void 0 ? void 0 : _a.length)) {
            var select_1 = document.createElement('select');
            var choices = column.type === 'Boolean' ? ['true', 'false'] : column.editorChoices || column.choices || [];
            if (column.type !== 'Boolean') {
                var empty = document.createElement('option');
                empty.value = '';
                empty.textContent = 'Select…';
                select_1.appendChild(empty);
            }
            if (value && choices.indexOf(value) < 0) {
                select_1.add(new Option("Current value: ".concat(value), value));
            }
            choices.forEach(function (choice) {
                var option = document.createElement('option');
                option.value = choice;
                option.textContent = column.type === 'Boolean' ? (choice === 'true' ? 'Yes' : 'No') : choice;
                select_1.appendChild(option);
            });
            var booleanValue = rawValue === true || rawValue === 1 || rawValue === 'true';
            select_1.value = column.type === 'Boolean' && rawValue !== null && rawValue !== undefined
                ? String(booleanValue)
                : value || column.default || '';
            input = select_1;
        }
        else if (column.type === 'Note') {
            var textarea = document.createElement('textarea');
            textarea.rows = 3;
            textarea.value = value;
            input = textarea;
        }
        else {
            var element = document.createElement('input');
            if (column.type === 'DateTime') {
                element.type = column.dateOnly ? 'date' : 'datetime-local';
                var date = new Date(value);
                if (value && !isNaN(date.getTime())) {
                    if (column.dateOnly) {
                        element.value = value.slice(0, 10);
                    }
                    else {
                        var pad = function (part) { return part < 10 ? "0".concat(part) : String(part); };
                        element.value = "".concat(date.getFullYear(), "-").concat(pad(date.getMonth() + 1), "-").concat(pad(date.getDate()), "T").concat(pad(date.getHours()), ":").concat(pad(date.getMinutes()));
                    }
                }
            }
            else if (column.type === 'Number') {
                element.type = 'number';
                element.step = 'any';
                element.value = value;
            }
            else {
                element.type = column.type === 'User' ? 'email' : 'text';
                element.value = value;
            }
            input = element;
        }
        input.style.cssText = 'box-sizing:border-box;width:100%;min-height:34px;padding:7px 8px;border:1px solid #C9BBD4;border-radius:4px;color:#3C1053;font:13px Arial,Helvetica,sans-serif';
        return input;
    };
    NwAgentBuilderWebPart.prototype.saveGovernanceEditor = function (form, button) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var list, item, status, values, reviewStatus, reviewer, signedOffBy, looksLikeUpn, body, _i, _a, column, field, value, _b, _c, _d, date, headers, response, detail;
            return tslib_1.__generator(this, function (_e) {
                switch (_e.label) {
                    case 0:
                        list = this.governanceList;
                        item = this.selectedGovernanceItem;
                        if (!list || !item) {
                            throw new Error('Select a SharePoint item before saving.');
                        }
                        status = this.domElement.querySelector('#nwGovernanceStatus');
                        values = {};
                        form.querySelectorAll('[data-governance-field]').forEach(function (input) {
                            if (input.dataset.governanceField) {
                                values[input.dataset.governanceField] = input.value;
                            }
                        });
                        reviewStatus = values.ReviewStatus || '';
                        reviewer = (values.Reviewer || '').trim();
                        signedOffBy = (values.SignedOffBy || '').trim();
                        looksLikeUpn = function (value) { return /^[^\s@]+@[^\s@]+$/.test(value) || /^[^\\\s]+\\[^\\\s]+$/.test(value); };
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
                        body = {};
                        _i = 0, _a = list.spec.columns.filter(function (candidate) { return candidate.owner === 'human'; });
                        _e.label = 1;
                    case 1:
                        if (!(_i < _a.length)) return [3 /*break*/, 7];
                        column = _a[_i];
                        field = list.fields[column.name];
                        if (!field || !Object.prototype.hasOwnProperty.call(values, column.name)) {
                            return [3 /*break*/, 6];
                        }
                        value = values[column.name];
                        if (!(column.type === 'User')) return [3 /*break*/, 5];
                        _b = body;
                        _c = "".concat(field.internalName, "Id");
                        if (!value) return [3 /*break*/, 3];
                        return [4 /*yield*/, this.ensureGovernanceUser(value)];
                    case 2:
                        _d = _e.sent();
                        return [3 /*break*/, 4];
                    case 3:
                        _d = null;
                        _e.label = 4;
                    case 4:
                        _b[_c] = _d;
                        return [3 /*break*/, 6];
                    case 5:
                        if (column.type === 'DateTime' && value && column.dateOnly) {
                            body[field.entityName] = "".concat(value, "T00:00:00Z");
                        }
                        else if (column.type === 'DateTime' && value) {
                            date = new Date(value);
                            if (isNaN(date.getTime())) {
                                throw new Error("Enter a valid date for \"".concat(column.title, "\"."));
                            }
                            body[field.entityName] = date.toISOString();
                        }
                        else {
                            body[field.entityName] = this.convertValue(field, value);
                        }
                        _e.label = 6;
                    case 6:
                        _i++;
                        return [3 /*break*/, 1];
                    case 7:
                        headers = {
                            Accept: 'application/json;odata=nometadata',
                            'Content-Type': 'application/json;odata=nometadata',
                            'X-HTTP-Method': 'MERGE',
                            'IF-MATCH': '*'
                        };
                        return [4 /*yield*/, this.spPost("".concat(this.listEndpoint(list.title), "/items(").concat(item.Id, ")"), {
                                headers: headers,
                                body: JSON.stringify(body)
                            })];
                    case 8:
                        response = _e.sent();
                        if (!!response.ok) return [3 /*break*/, 10];
                        return [4 /*yield*/, response.text()];
                    case 9:
                        detail = _e.sent();
                        throw new Error("SharePoint could not save changes to \"".concat(list.title, "\" (").concat(response.status, "): ").concat(detail.slice(0, 400)));
                    case 10:
                        if (status) {
                            status.textContent = 'Changes saved successfully.';
                        }
                        return [4 /*yield*/, this.loadGovernancePage()];
                    case 11:
                        _e.sent();
                        this.closeGovernanceEditor();
                        if (status) {
                            status.textContent = "Changes saved successfully to \"".concat(list.title, "\".");
                        }
                        return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.ensureGovernanceUser = function (upn) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var response, detail, result, id;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0: return [4 /*yield*/, this.spPost("".concat(this.context.pageContext.web.absoluteUrl, "/_api/web/ensureuser"), {
                            headers: {
                                Accept: 'application/json;odata=nometadata',
                                'Content-Type': 'application/json;odata=nometadata'
                            },
                            body: JSON.stringify({ logonName: upn })
                        })];
                    case 1:
                        response = _a.sent();
                        if (!!response.ok) return [3 /*break*/, 3];
                        return [4 /*yield*/, response.text()];
                    case 2:
                        detail = _a.sent();
                        throw new Error("SharePoint could not resolve \"".concat(upn, "\" as a user (").concat(response.status, "): ").concat(detail.slice(0, 300)));
                    case 3: return [4 /*yield*/, response.json()];
                    case 4:
                        result = _a.sent();
                        id = Number(result.Id);
                        if (!id) {
                            throw new Error("SharePoint did not return a user ID for \"".concat(upn, "\"."));
                        }
                        return [2 /*return*/, id];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.setGovernanceStatus = function (message) {
        var status = this.domElement.querySelector('#nwGovernanceStatus');
        if (status) {
            status.textContent = message;
            status.style.color = '#6B5C78';
        }
    };
    NwAgentBuilderWebPart.prototype.showGovernanceError = function (error) {
        var message = this.errorMessage(error);
        console.error('NW Agent Builder: governance register operation failed.', error);
        var status = this.domElement.querySelector('#nwGovernanceStatus');
        if (status) {
            status.textContent = "Could not complete the SharePoint operation: ".concat(message);
            status.style.color = '#A8362A';
        }
    };
    /* ---------------- List helpers ---------------- */
    NwAgentBuilderWebPart.prototype.listTitle = function (key) {
        var configured = key === 'register' ? this.properties.registerList
            : key === 'actions' ? this.properties.actionsList
                : key === 'history' ? this.properties.historyList : this.properties.readinessList;
        var spec = listSchema_1.LIST_SPECS.filter(function (candidate) { return candidate.key === key; })[0];
        return (configured || '').trim() || spec.defaultTitle;
    };
    NwAgentBuilderWebPart.prototype.listEndpoint = function (title) {
        return "".concat(this.context.pageContext.web.absoluteUrl, "/_api/web/lists/GetByTitle('").concat(encodeURIComponent(title.replace(/'/g, '\'\'')), "')");
    };
    NwAgentBuilderWebPart.prototype.resolveList = function (key) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var spec, title, response, raw, normalize, fields, toResolved, titleField, missing;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        spec = listSchema_1.LIST_SPECS.filter(function (candidate) { return candidate.key === key; })[0];
                        title = this.listTitle(key);
                        return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(title), "/fields?$select=InternalName,EntityPropertyName,Title,TypeAsString,MaxLength,Choices,Hidden,ReadOnlyField,Indexed"))];
                    case 1:
                        response = _a.sent();
                        if (!response.ok) {
                            return [2 /*return*/, { title: title, spec: spec, fields: {}, missing: [response.status === 404 ? 'the whole list' : "columns (HTTP ".concat(response.status, ")")] }];
                        }
                        return [4 /*yield*/, response.json()];
                    case 2:
                        raw = ((_a.sent()).value || []);
                        normalize = function (value) { return (value || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };
                        fields = {};
                        toResolved = function (field) { return ({
                            internalName: field.InternalName,
                            entityName: field.EntityPropertyName || field.InternalName,
                            type: field.TypeAsString || '',
                            maxLength: field.MaxLength && field.MaxLength > 0 ? field.MaxLength : 255,
                            choices: Array.isArray(field.Choices) ? field.Choices : (field.Choices && field.Choices.results) || [],
                            indexed: field.Indexed === true
                        }); };
                        titleField = raw.filter(function (field) { return field.InternalName === 'Title'; })[0];
                        if (titleField) {
                            fields.Title = toResolved(titleField);
                        }
                        spec.columns.forEach(function (column) {
                            var match = raw.filter(function (field) { return field.InternalName === column.name; })[0] ||
                                raw.filter(function (field) { return !field.ReadOnlyField && normalize(field.InternalName) === normalize(column.name); })[0] ||
                                raw.filter(function (field) { return !field.ReadOnlyField && normalize(field.Title) === normalize(column.title); })[0];
                            if (match) {
                                fields[column.name] = toResolved(match);
                            }
                        });
                        missing = spec.columns.filter(function (column) { return (column.owner !== 'human' || column.required) && !fields[column.name]; })
                            .map(function (column) { return column.title; });
                        return [2 /*return*/, { title: title, spec: spec, fields: fields, missing: missing, indexedFieldNames: raw.filter(function (field) { return field.Indexed && field.InternalName !== 'ID'; }).map(function (field) { return field.InternalName; }) }];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.getAllItems = function (list, columns) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var internal, url, items, response, page;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        internal = columns.map(function (column) { return list.fields[column].internalName; });
                        url = "".concat(this.listEndpoint(list.title), "/items?$select=Id,").concat(internal.join(','), "&$orderby=Id&$top=5000");
                        items = [];
                        _a.label = 1;
                    case 1:
                        if (!url) return [3 /*break*/, 4];
                        return [4 /*yield*/, this.spGet(url)];
                    case 2:
                        response = _a.sent();
                        if (!response.ok) {
                            throw new Error("Could not read \"".concat(list.title, "\" (").concat(response.status, ")."));
                        }
                        return [4 /*yield*/, response.json()];
                    case 3:
                        page = _a.sent();
                        (page.value || []).forEach(function (raw) {
                            var item = { Id: Number(raw.Id) };
                            columns.forEach(function (column, index) {
                                item[column] = raw[internal[index]];
                            });
                            items.push(item);
                        });
                        url = page['@odata.nextLink'] || page['odata.nextLink'];
                        return [3 /*break*/, 1];
                    case 4: return [2 /*return*/, items];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.convertValue = function (field, value) {
        var type = field.type;
        if (value === undefined || value === null || value === '') {
            return /^(Text|Note|Choice)$/.test(type) ? (value === '' ? '' : null) : null;
        }
        if (/^(Number|Currency|Integer)$/.test(type)) {
            var parsed = typeof value === 'number' ? value : Number(String(value).replace(/[,\s]/g, ''));
            return isNaN(parsed) ? null : parsed;
        }
        if (type === 'Boolean') {
            return typeof value === 'boolean' ? value : /^(true|yes|1)$/i.test(String(value).trim());
        }
        if (type === 'DateTime') {
            return isNaN(Date.parse(String(value))) ? null : String(value);
        }
        var text = typeof value === 'boolean' ? (value ? 'Yes' : 'No') : String(value);
        if (type === 'Text' && text.length > field.maxLength) {
            text = text.slice(0, field.maxLength - 1) + '…';
        }
        return text;
    };
    NwAgentBuilderWebPart.prototype.saveItem = function (list, values, itemId) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var body, headers, url, response, detail;
            var _this = this;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        body = {};
                        Object.keys(values).forEach(function (name) {
                            var field = list.fields[name];
                            if (field) {
                                body[field.entityName] = _this.convertValue(field, values[name]);
                            }
                        });
                        headers = {
                            Accept: 'application/json;odata=nometadata',
                            'Content-Type': 'application/json;odata=nometadata'
                        };
                        if (itemId !== undefined) {
                            headers['X-HTTP-Method'] = 'MERGE';
                            headers['IF-MATCH'] = '*';
                        }
                        url = itemId === undefined ? "".concat(this.listEndpoint(list.title), "/items") : "".concat(this.listEndpoint(list.title), "/items(").concat(itemId, ")");
                        return [4 /*yield*/, this.spPost(url, { headers: headers, body: JSON.stringify(body) })];
                    case 1:
                        response = _a.sent();
                        if (!!response.ok) return [3 /*break*/, 3];
                        return [4 /*yield*/, response.text()];
                    case 2:
                        detail = _a.sent();
                        throw new Error("SharePoint could not save an item in \"".concat(list.title, "\" (").concat(response.status, "): ").concat(detail.slice(0, 400)));
                    case 3: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.runPool = function (items, worker, progress) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var next, done, failure, run, runners, index;
            var _this = this;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        next = 0;
                        done = 0;
                        run = function () { return tslib_1.__awaiter(_this, void 0, void 0, function () {
                            var item, error_11;
                            return tslib_1.__generator(this, function (_a) {
                                switch (_a.label) {
                                    case 0:
                                        if (!(next < items.length && !failure)) return [3 /*break*/, 5];
                                        item = items[next++];
                                        _a.label = 1;
                                    case 1:
                                        _a.trys.push([1, 3, , 4]);
                                        return [4 /*yield*/, worker(item)];
                                    case 2:
                                        _a.sent();
                                        return [3 /*break*/, 4];
                                    case 3:
                                        error_11 = _a.sent();
                                        failure = failure || error_11;
                                        return [2 /*return*/];
                                    case 4:
                                        done++;
                                        if (done % 10 === 0 || done === items.length) {
                                            progress(done);
                                        }
                                        return [3 /*break*/, 0];
                                    case 5: return [2 /*return*/];
                                }
                            });
                        }); };
                        runners = [];
                        for (index = 0; index < Math.min(WRITE_CONCURRENCY, items.length); index++) {
                            runners.push(run());
                        }
                        return [4 /*yield*/, Promise.all(runners)];
                    case 1:
                        _a.sent();
                        if (failure) {
                            throw failure;
                        }
                        return [2 /*return*/];
                }
            });
        });
    };
    /* ---------------- Set up lists and folders ---------------- */
    NwAgentBuilderWebPart.prototype.checkListsReady = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var lists, _a;
            var _this = this;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        _b.trys.push([0, 2, , 3]);
                        return [4 /*yield*/, Promise.all(listSchema_1.LIST_SPECS.map(function (spec) { return _this.resolveList(spec.key); }))];
                    case 1:
                        lists = _b.sent();
                        this.showSetupButton(lists.some(function (list) {
                            return list.missing.length > 0 ||
                                list.spec.columns.some(function (column) { return column.indexed && list.fields[column.name] && !list.fields[column.name].indexed; }) ||
                                (list.spec.key === 'register' && list.fields.Title && !list.fields.Title.indexed);
                        }));
                        return [3 /*break*/, 3];
                    case 2:
                        _a = _b.sent();
                        this.showSetupButton(true);
                        return [3 /*break*/, 3];
                    case 3: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.showSetupButton = function (show) {
        var button = this.domElement.querySelector('#nwSetup');
        if (button) {
            button.hidden = false;
            button.title = show ? 'Set up missing lists, columns or indexes. Needs Manage Lists permission.'
                : 'Check or extend the list schema safely. Existing columns and data are preserved.';
        }
    };
    NwAgentBuilderWebPart.prototype.fieldSchemaXml = function (column) {
        var name = escapeXml(column.name);
        var common = "Name=\"".concat(name, "\" StaticName=\"").concat(name, "\" DisplayName=\"").concat(escapeXml(column.title), "\"") +
            (column.indexed ? ' Indexed="TRUE"' : '') + (column.unique ? ' EnforceUniqueValues="TRUE"' : '');
        switch (column.type) {
            case 'Text':
                return "<Field Type=\"Text\" ".concat(common, " MaxLength=\"255\" />");
            case 'Note':
                return "<Field Type=\"Note\" ".concat(common, " NumLines=\"6\" RichText=\"FALSE\" AppendOnly=\"FALSE\" />");
            case 'Number':
                return "<Field Type=\"Number\" ".concat(common, " Decimals=\"0\" />");
            case 'DateTime':
                return "<Field Type=\"DateTime\" ".concat(common, " Format=\"").concat(column.dateOnly ? 'DateOnly' : 'DateTime', "\" />");
            case 'Boolean':
                return "<Field Type=\"Boolean\" ".concat(common, "><Default>0</Default></Field>");
            case 'User':
                return "<Field Type=\"User\" ".concat(common, " UserSelectionMode=\"PeopleOnly\" List=\"UserInfo\" ShowField=\"ImnName\" />");
            case 'Choice':
            default:
                return "<Field Type=\"Choice\" ".concat(common, " Format=\"Dropdown\" FillInChoice=\"FALSE\">") +
                    (column.default ? "<Default>".concat(escapeXml(column.default), "</Default>") : '') +
                    "<CHOICES>".concat((column.choices || []).map(function (choice) { return "<CHOICE>".concat(escapeXml(choice), "</CHOICE>"); }).join(''), "</CHOICES></Field>");
        }
    };
    NwAgentBuilderWebPart.prototype.setUpLists = function () {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var done, verbose, listCreateHeaders, noMetadata, _loop_1, this_1, _i, LIST_SPECS_1, spec, web, root, segments, folders_2, depth, _a, folders_1, path, created, error_12;
            var _this = this;
            var _b;
            return tslib_1.__generator(this, function (_c) {
                switch (_c.label) {
                    case 0:
                        if (this.busy) {
                            return [2 /*return*/];
                        }
                        this.busy = true;
                        this.setButtonsDisabled(true);
                        done = [];
                        _c.label = 1;
                    case 1:
                        _c.trys.push([1, 10, 11, 12]);
                        verbose = {
                            Accept: 'application/json;odata=verbose',
                            'Content-Type': 'application/json;odata=verbose',
                            'OData-Version': '3.0'
                        };
                        listCreateHeaders = {
                            Accept: 'application/json;odata=verbose',
                            'Content-Type': 'application/json'
                        };
                        noMetadata = {
                            Accept: 'application/json;odata=nometadata',
                            'Content-Type': 'application/json;odata=nometadata'
                        };
                        _loop_1 = function (spec) {
                            var title, initial, needsCreation, created, detail, permissionHint, rename, resolved, _d, normalized, current, existingIndexes, pendingIndexes, titleField, indexed, detail, added, _e, _f, column, existingField, indexed, detail, response, detail;
                            return tslib_1.__generator(this, function (_g) {
                                switch (_g.label) {
                                    case 0:
                                        title = this_1.listTitle(spec.key);
                                        this_1.setStatus("Setting up \"".concat(title, "\"\u2026"));
                                        return [4 /*yield*/, this_1.resolveList(spec.key)];
                                    case 1:
                                        initial = _g.sent();
                                        needsCreation = initial.missing.length === 1 && initial.missing[0] === 'the whole list';
                                        if (!needsCreation) return [3 /*break*/, 6];
                                        return [4 /*yield*/, this_1.spPost("".concat(this_1.context.pageContext.web.absoluteUrl, "/_api/web/lists"), {
                                                headers: listCreateHeaders,
                                                body: JSON.stringify({
                                                    __metadata: { type: 'SP.List' }, Title: title, Description: spec.description,
                                                    BaseTemplate: 100, AllowContentTypes: false, ContentTypesEnabled: false
                                                })
                                            })];
                                    case 2:
                                        created = _g.sent();
                                        if (!!created.ok) return [3 /*break*/, 4];
                                        return [4 /*yield*/, created.text()];
                                    case 3:
                                        detail = _g.sent();
                                        permissionHint = created.status === 401 || created.status === 403
                                            ? ' Check that you have Manage Lists permission on this site.'
                                            : '';
                                        throw new Error("Could not create \"".concat(title, "\" (").concat(created.status, "): ").concat(detail.slice(0, 600)).concat(permissionHint));
                                    case 4:
                                        done.push("created \"".concat(title, "\""));
                                        return [4 /*yield*/, this_1.spPost("".concat(this_1.listEndpoint(title), "/fields/getbyinternalnameortitle('Title')"), {
                                                headers: tslib_1.__assign(tslib_1.__assign({}, noMetadata), { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }),
                                                body: JSON.stringify({ Title: spec.titleLabel })
                                            })];
                                    case 5:
                                        rename = _g.sent();
                                        if (!rename.ok) {
                                            console.warn("NW Agent Builder: could not relabel the Title column in \"".concat(title, "\"."));
                                        }
                                        _g.label = 6;
                                    case 6:
                                        if (!needsCreation) return [3 /*break*/, 8];
                                        return [4 /*yield*/, this_1.resolveList(spec.key)];
                                    case 7:
                                        _d = _g.sent();
                                        return [3 /*break*/, 9];
                                    case 8:
                                        _d = initial;
                                        _g.label = 9;
                                    case 9:
                                        resolved = _d;
                                        return [4 /*yield*/, this_1.clearLegacyPerCheckIndexes(spec, resolved)];
                                    case 10:
                                        normalized = _g.sent();
                                        current = normalized || resolved;
                                        existingIndexes = current.indexedFieldNames || [];
                                        pendingIndexes = spec.columns.filter(function (column) { var _a; return column.indexed && !((_a = current.fields[column.name]) === null || _a === void 0 ? void 0 : _a.indexed); }).map(function (column) { return column.name; });
                                        if (spec.key === 'register' && !((_b = current.fields.Title) === null || _b === void 0 ? void 0 : _b.indexed)) {
                                            pendingIndexes.push('Title');
                                        }
                                        if (existingIndexes.length + pendingIndexes.length > 20) {
                                            throw new Error("\"".concat(title, "\" has ").concat(existingIndexes.length, " existing indexed columns and needs ").concat(pendingIndexes.length, " additional indexes, exceeding SharePoint's limit of 20. ") +
                                                'Legacy per-check indexes were already removed if present. In List settings > Indexed columns, remove other unused custom indexes (not columns), then rerun setup. ' +
                                                "Existing: ".concat(existingIndexes.join(', '), ". Needed: ").concat(pendingIndexes.join(', '), "."));
                                        }
                                        if (!(spec.key === 'register' && current.fields.Title && !current.fields.Title.indexed)) return [3 /*break*/, 14];
                                        titleField = current.fields.Title;
                                        return [4 /*yield*/, this_1.spPost("".concat(this_1.listEndpoint(title), "/fields/getbyinternalnameortitle('").concat(titleField.internalName, "')"), {
                                                headers: {
                                                    Accept: 'application/json;odata=nometadata',
                                                    'Content-Type': 'application/json;odata=nometadata',
                                                    'X-HTTP-Method': 'MERGE',
                                                    'IF-MATCH': '*'
                                                },
                                                body: JSON.stringify({ Indexed: true })
                                            })];
                                    case 11:
                                        indexed = _g.sent();
                                        if (!!indexed.ok) return [3 /*break*/, 13];
                                        return [4 /*yield*/, indexed.text()];
                                    case 12:
                                        detail = _g.sent();
                                        throw new Error("Could not index \"Agent name\" in \"".concat(title, "\" (").concat(indexed.status, "): ").concat(detail.slice(0, 300)));
                                    case 13:
                                        done.push("indexed \"Agent name\" in \"".concat(title, "\""));
                                        _g.label = 14;
                                    case 14:
                                        added = 0;
                                        _e = 0, _f = spec.columns;
                                        _g.label = 15;
                                    case 15:
                                        if (!(_e < _f.length)) return [3 /*break*/, 25];
                                        column = _f[_e];
                                        existingField = current.fields[column.name];
                                        if (!existingField) return [3 /*break*/, 20];
                                        if (!(column.indexed && !existingField.indexed)) return [3 /*break*/, 19];
                                        return [4 /*yield*/, this_1.spPost("".concat(this_1.listEndpoint(title), "/fields/getbyinternalnameortitle('").concat(existingField.internalName, "')"), {
                                                headers: {
                                                    Accept: 'application/json;odata=nometadata',
                                                    'Content-Type': 'application/json;odata=nometadata',
                                                    'X-HTTP-Method': 'MERGE',
                                                    'IF-MATCH': '*'
                                                },
                                                body: JSON.stringify({ Indexed: true })
                                            })];
                                    case 16:
                                        indexed = _g.sent();
                                        if (!!indexed.ok) return [3 /*break*/, 18];
                                        return [4 /*yield*/, indexed.text()];
                                    case 17:
                                        detail = _g.sent();
                                        throw new Error("Could not index \"".concat(column.title, "\" in \"").concat(title, "\" (").concat(indexed.status, "): ").concat(detail.slice(0, 300)));
                                    case 18:
                                        done.push("indexed \"".concat(column.title, "\" in \"").concat(title, "\""));
                                        _g.label = 19;
                                    case 19: return [3 /*break*/, 24];
                                    case 20: return [4 /*yield*/, this_1.spPost("".concat(this_1.listEndpoint(title), "/fields/CreateFieldAsXml"), {
                                            headers: verbose,
                                            body: JSON.stringify({
                                                parameters: {
                                                    SchemaXml: this_1.fieldSchemaXml(column),
                                                    // 8 = use the Name attribute as the internal name; 16 = add to the default view.
                                                    Options: column.view ? 24 : 8
                                                }
                                            })
                                        })];
                                    case 21:
                                        response = _g.sent();
                                        if (!!response.ok) return [3 /*break*/, 23];
                                        return [4 /*yield*/, response.text()];
                                    case 22:
                                        detail = _g.sent();
                                        throw new Error("Could not add \"".concat(column.title, "\" to \"").concat(title, "\" (").concat(response.status, "): ").concat(detail.slice(0, 300)));
                                    case 23:
                                        added++;
                                        _g.label = 24;
                                    case 24:
                                        _e++;
                                        return [3 /*break*/, 15];
                                    case 25:
                                        if (added) {
                                            done.push("".concat(added, " column").concat(added === 1 ? '' : 's', " added to \"").concat(title, "\""));
                                        }
                                        return [2 /*return*/];
                                }
                            });
                        };
                        this_1 = this;
                        _i = 0, LIST_SPECS_1 = listSchema_1.LIST_SPECS;
                        _c.label = 2;
                    case 2:
                        if (!(_i < LIST_SPECS_1.length)) return [3 /*break*/, 5];
                        spec = LIST_SPECS_1[_i];
                        return [5 /*yield**/, _loop_1(spec)];
                    case 3:
                        _c.sent();
                        _c.label = 4;
                    case 4:
                        _i++;
                        return [3 /*break*/, 2];
                    case 5:
                        this.setStatus('Creating the source folders…');
                        web = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
                        root = (this.properties.sourceFolder || 'Shared Documents/Agent Builder Dashboard').replace(/^\/+|\/+$/g, '');
                        segments = root.split('/');
                        folders_2 = [];
                        for (depth = 2; depth <= segments.length; depth++) {
                            folders_2.push("".concat(web, "/").concat(segments.slice(0, depth).join('/')));
                        }
                        ['agents', 'users', 'franchise'].forEach(function (kind) { return folders_2.push(_this.sourceFolderPath(kind)); });
                        _a = 0, folders_1 = folders_2;
                        _c.label = 6;
                    case 6:
                        if (!(_a < folders_1.length)) return [3 /*break*/, 9];
                        path = folders_1[_a];
                        return [4 /*yield*/, this.ensureFolder(path)];
                    case 7:
                        created = _c.sent();
                        if (created) {
                            done.push("folder created: ".concat(path.slice(web.length + 1)));
                        }
                        _c.label = 8;
                    case 8:
                        _a++;
                        return [3 /*break*/, 6];
                    case 9:
                        this.showSetupButton(false);
                        delete this.governanceFilterOptions.register;
                        delete this.governanceFilterOptions.actions;
                        this.setStatus("Set-up complete: ".concat(done.join('; ') || 'everything was already in place', "."));
                        return [3 /*break*/, 12];
                    case 10:
                        error_12 = _c.sent();
                        this.setStatus("Set-up stopped: ".concat(this.errorMessage(error_12)).concat(done.length ? " (done so far: ".concat(done.join('; '), ")") : ''), true);
                        return [3 /*break*/, 12];
                    case 11:
                        this.busy = false;
                        this.setButtonsDisabled(false);
                        return [7 /*endfinally*/];
                    case 12: return [2 /*return*/];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.ensureFolder = function (serverRelativePath) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var web, alias, existing, _a, response;
            return tslib_1.__generator(this, function (_b) {
                switch (_b.label) {
                    case 0:
                        web = this.context.pageContext.web.absoluteUrl;
                        alias = "@a='".concat(encodeURIComponent(serverRelativePath.replace(/'/g, '\'\'')), "'");
                        return [4 /*yield*/, this.spGet("".concat(web, "/_api/web/GetFolderByServerRelativePath(decodedUrl=@a)?$select=Exists&").concat(alias))];
                    case 1:
                        existing = _b.sent();
                        _a = existing.ok;
                        if (!_a) return [3 /*break*/, 3];
                        return [4 /*yield*/, existing.json()];
                    case 2:
                        _a = (_b.sent()).Exists;
                        _b.label = 3;
                    case 3:
                        if (_a) {
                            return [2 /*return*/, false];
                        }
                        return [4 /*yield*/, this.spPost("".concat(web, "/_api/web/folders/AddUsingPath(DecodedUrl=@a,overwrite=@o)?").concat(alias, "&@o=false"), {
                                headers: { Accept: 'application/json;odata=nometadata' }
                            })];
                    case 4:
                        response = _b.sent();
                        if (!response.ok) {
                            throw new Error("Could not create the folder \"".concat(serverRelativePath, "\" (").concat(response.status, "). ") +
                                'Check that the document library in the source folder setting exists.');
                        }
                        return [2 /*return*/, true];
                }
            });
        });
    };
    NwAgentBuilderWebPart.prototype.openList = function (title) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var response, view;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0: return [4 /*yield*/, this.spGet("".concat(this.listEndpoint(title), "/DefaultView?$select=ServerRelativeUrl"))];
                    case 1:
                        response = _a.sent();
                        if (!response.ok) {
                            this.setStatus("\"".concat(title, "\" was not found on this site. Use \"Set up lists & folders\" first."), true);
                            this.showSetupButton(true);
                            return [2 /*return*/];
                        }
                        return [4 /*yield*/, response.json()];
                    case 2:
                        view = _a.sent();
                        window.open("".concat(new URL(this.context.pageContext.web.absoluteUrl).origin).concat(view.ServerRelativeUrl), '_blank', 'noopener');
                        return [2 /*return*/];
                }
            });
        });
    };
    /* ---------------- HTTP with throttling retry ---------------- */
    NwAgentBuilderWebPart.prototype.spGet = function (url_1) {
        return tslib_1.__awaiter(this, arguments, void 0, function (url, accept) {
            var _this = this;
            if (accept === void 0) { accept = 'application/json;odata=nometadata'; }
            return tslib_1.__generator(this, function (_a) {
                return [2 /*return*/, this.withRetry(function () { return _this.context.spHttpClient.get(url, sp_http_1.SPHttpClient.configurations.v1, { headers: { Accept: accept } }); })];
            });
        });
    };
    NwAgentBuilderWebPart.prototype.spPost = function (url, options) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var _this = this;
            return tslib_1.__generator(this, function (_a) {
                return [2 /*return*/, this.withRetry(function () { return _this.context.spHttpClient.post(url, sp_http_1.SPHttpClient.configurations.v1, options); })];
            });
        });
    };
    NwAgentBuilderWebPart.prototype.withRetry = function (request) {
        return tslib_1.__awaiter(this, void 0, void 0, function () {
            var attempt, response, retryAfter;
            return tslib_1.__generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        attempt = 0;
                        _a.label = 1;
                    case 1: return [4 /*yield*/, request()];
                    case 2:
                        response = _a.sent();
                        if ((response.status !== 429 && response.status !== 503) || attempt >= MAX_RETRIES) {
                            return [2 /*return*/, response];
                        }
                        retryAfter = Number(response.headers.get('Retry-After'));
                        return [4 /*yield*/, wait((retryAfter > 0 ? retryAfter : Math.pow(2, attempt)) * 1000)];
                    case 3:
                        _a.sent();
                        attempt++;
                        _a.label = 4;
                    case 4: return [3 /*break*/, 1];
                    case 5: return [2 /*return*/];
                }
            });
        });
    };
    /* ---------------- UI helpers ---------------- */
    NwAgentBuilderWebPart.prototype.wireButton = function (selector, handler) {
        var _this = this;
        var button = this.domElement.querySelector(selector);
        if (button) {
            button.addEventListener('click', function () {
                handler().catch(function (error) {
                    console.error("NW Agent Builder: unexpected error handling ".concat(selector, "."), error);
                    _this.setStatus("The requested action failed: ".concat(_this.errorMessage(error)), true);
                });
            });
        }
    };
    NwAgentBuilderWebPart.prototype.setButtonsDisabled = function (disabled) {
        var _this = this;
        ['#nwRefresh', '#nwSaveReport', '#nwSync', '#nwSetup', '#nwOpenRegister', '#nwOpenActions', '#nwOpenReadiness', '#nwOpenHistory', '#nwChangeAgents', '#nwChangeUsers', '#nwChangeFranchise'].forEach(function (selector) {
            var button = _this.domElement.querySelector(selector);
            if (button) {
                button.disabled = disabled;
                button.style.opacity = disabled ? '0.6' : '1';
            }
        });
        var indicator = this.domElement.querySelector('#nwLoadingIndicator');
        if (indicator) {
            indicator.hidden = !disabled;
        }
    };
    NwAgentBuilderWebPart.prototype.setStatus = function (text, isError) {
        if (isError === void 0) { isError = false; }
        if (this.statusElement) {
            var statusText = this.statusElement.querySelector('#nwStatusText');
            if (statusText) {
                statusText.textContent = text;
            }
            else {
                this.statusElement.textContent = text;
            }
            this.statusElement.style.color = isError ? '#A8362A' : '#6B5C78';
        }
    };
    NwAgentBuilderWebPart.prototype.errorMessage = function (error) {
        return error instanceof Error ? error.message : String(error);
    };
    /* ---------------- Property pane ---------------- */
    NwAgentBuilderWebPart.prototype.getPropertyPaneConfiguration = function () {
        return {
            pages: [{
                    header: { description: 'NatWest Agent Builder Dashboard settings' },
                    groups: [
                        {
                            groupName: 'Data source',
                            groupFields: [
                                (0, sp_property_pane_1.PropertyPaneToggle)('folderLoading', {
                                    label: 'Load and check SharePoint CSV folders automatically',
                                    onText: 'On (folder-based mode)',
                                    offText: 'Off (manual uploads and last saved report)'
                                }),
                                (0, sp_property_pane_1.PropertyPaneTextField)('sourceFolder', {
                                    label: 'Source folder (relative to this site)',
                                    description: 'Contains the AgentExport, ActiveUsers and Franchise subfolders. The newest CSV in each is used.'
                                }),
                                (0, sp_property_pane_1.PropertyPaneToggle)('agentBuilderOnly', {
                                    label: 'Only include Agent Builder agents',
                                    onText: 'On (rows from other platforms are excluded when the export has a Platform column)',
                                    offText: 'Off'
                                }),
                                (0, sp_property_pane_1.PropertyPaneTextField)('frameHeight', {
                                    label: 'Dashboard height in pixels (blank = fill the window)'
                                })
                            ]
                        },
                        {
                            groupName: 'SharePoint lists',
                            groupFields: [
                                (0, sp_property_pane_1.PropertyPaneTextField)('registerList', { label: 'Register list' }),
                                (0, sp_property_pane_1.PropertyPaneTextField)('actionsList', { label: 'Actions list' }),
                                (0, sp_property_pane_1.PropertyPaneTextField)('historyList', { label: 'Sync history list' }),
                                (0, sp_property_pane_1.PropertyPaneTextField)('readinessList', { label: 'Release readiness list' }),
                                (0, sp_property_pane_1.PropertyPaneToggle)('autoSync', {
                                    label: 'Sync automatically when a newer export is found',
                                    onText: 'On (runs when someone who can edit the lists opens the page)',
                                    offText: 'Off (sync only with the button)'
                                }),
                                (0, sp_property_pane_1.PropertyPaneTextField)('allowedSiteUrl', {
                                    label: 'Only allow syncing on this site URL (optional)'
                                })
                            ]
                        }
                    ]
                }]
        };
    };
    return NwAgentBuilderWebPart;
}(sp_webpart_base_1.BaseClientSideWebPart));
exports.default = NwAgentBuilderWebPart;
//# sourceMappingURL=NwAgentBuilderWebPart.js.map
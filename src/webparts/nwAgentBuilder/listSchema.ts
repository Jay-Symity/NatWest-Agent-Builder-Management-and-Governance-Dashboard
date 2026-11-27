/* eslint-disable */
// "Set up lists" action and scripts/Provision-NWAgentBuilderLists.ps1.

export type ColumnType = 'Text' | 'Note' | 'Number' | 'DateTime' | 'Boolean' | 'Choice' | 'User';
/** sync = written by every sync; create = written only when the item is created; human = never written by the sync. */
export type ColumnOwner = 'sync' | 'create' | 'human';
export type ListKey = 'register' | 'actions' | 'history' | 'readiness';

export interface ColumnSpec {
  name: string;
  title: string;
  type: ColumnType;
  owner: ColumnOwner;
  view: boolean;
  indexed: boolean;
  unique: boolean;
  dateOnly: boolean;
  required?: boolean;
  choices?: string[];
  default?: string;
  editorChoices?: string[];
  governanceVisible?: boolean;
  section?: string;
}

export interface ListSpec {
  key: ListKey;
  defaultTitle: string;
  titleLabel: string;
  description: string;
  columns: ColumnSpec[];
}

export const REGISTER_LIST_SPEC: ListSpec = {
  key: 'register',
  defaultTitle: "NW Agent Builder Register",
  titleLabel: "Agent name",
  description: "One item per Agent Builder (declarative) agent, kept in step with the latest Agent 365 export by the NatWest Agent Builder Dashboard web part.",
  columns: [
    {"name": "AgentId", "title": "Agent ID", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": true, "dateOnly": false},
    {"name": "AgentStatus", "title": "Status", "type": "Text", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentDescription", "title": "Agent description", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CorporateAttestationStatus", "title": "Corporate attestation result", "type": "Text", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CorporateAttestationStandard", "title": "Declared standard", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CorporateAttestationBy", "title": "Corporate attestation declared by", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CorporateAttestationVersion", "title": "Declared standard version", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CorporateAttestationDate", "title": "Declared attestation date", "type": "DateTime", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": true},
    {"name": "CorporateAttestationDetails", "title": "Corporate attestation source and validation", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "Platform", "title": "Platform", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "OwnerUPN", "title": "Owner (UPN)", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "Franchise", "title": "Franchise", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "FranchiseHead", "title": "Franchise head", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "Publisher", "title": "Publisher", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "PublisherType", "title": "Publisher type", "type": "Text", "owner": "sync", "view": false, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "DateCreated", "title": "Date created", "type": "DateTime", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "LastModifiedOn", "title": "Last modified", "type": "DateTime", "owner": "sync", "view": false, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "LastUsedOn", "title": "Last used", "type": "DateTime", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "NeverModified", "title": "Never modified", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActiveUsers", "title": "Active users", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "TotalSessions", "title": "Total sessions", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "Theme", "title": "Purpose / theme", "type": "Text", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "KnowledgeSources", "title": "Knowledge sources", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "Connectors", "title": "Graph connectors", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "HasUploadedFiles", "title": "Has uploaded files", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsDormant", "title": "Dormant", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsNeverUsed", "title": "Never used", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsGenericName", "title": "Generic name", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsDuplicateName", "title": "Duplicate name", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsMissingOwner", "title": "Missing owner", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "HasNoKnowledgeSource", "title": "No knowledge source", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IssueCount", "title": "Issue count", "type": "Number", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "NeedsAction", "title": "Needs action", "type": "Boolean", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "HighestPriority", "title": "Highest priority", "type": "Choice", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["High", "Medium", "Low", "None"], "default": "None"},
    {"name": "IssuesSummary", "title": "Issues", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ExplainabilityRuleVersion", "title": "Explainability rule version", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FailedChecks", "title": "Failed checks", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FailedCheckCount", "title": "Failed checks count", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FranchiseMatchStatus", "title": "Franchise match status", "type": "Choice", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Matched", "Not mapped", "No owner"], "default": "Not mapped"},
    {"name": "ExplainabilityEvidence", "title": "Explainability evidence", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ExplainabilitySourceSummary", "title": "Explainability source summary", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActiveUsersSourceFile", "title": "Active users source file", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FranchiseSourceFile", "title": "Franchise source file", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "InLatestExport", "title": "In latest export", "type": "Boolean", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "FirstSeenOn", "title": "First seen", "type": "DateTime", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "LastUpdatedBySync", "title": "Last updated by sync", "type": "DateTime", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "SourceFile", "title": "Source export file", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "SyncHash", "title": "Sync hash", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "GovernanceDecision", "title": "Governance decision", "type": "Choice", "owner": "human", "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Not reviewed", "Keep", "Improve", "Retire", "Retired"], "default": "Not reviewed"},
    {"name": "BusinessPurpose", "title": "Business purpose", "type": "Note", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "DeploymentJurisdictions", "title": "Deployment jurisdictions", "type": "Text", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "editorChoices": ["UK", "EU/EEA", "Other"]},
    {"name": "AffectedPeople", "title": "Affected people / user groups", "type": "Note", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "PotentialArticle5Cue", "title": "Potential prohibited-practice cue?", "type": "Choice", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not answered", "Yes", "No", "Unknown"], "default": "Not answered", "governanceVisible": false},
    {"name": "PotentialAnnexIIICue", "title": "Potential Annex III high-risk-use cue?", "type": "Choice", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not answered", "Yes", "No", "Unknown"], "default": "Not answered", "governanceVisible": false},
    {"name": "PotentialTransparencyCue", "title": "Potential transparency-obligation cue?", "type": "Choice", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not answered", "Yes", "No", "Unknown"], "default": "Not answered", "governanceVisible": false},
    {"name": "ScreeningOutcome", "title": "Automated screening outcome", "type": "Choice", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Human review required", "No potential trigger identified", "Screening incomplete"], "default": "Screening incomplete", "governanceVisible": false},
    {"name": "ScreeningTriggerSummary", "title": "Screening trigger summary", "type": "Note", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "ScreenedBy", "title": "Screened by", "type": "User", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "ScreenedOn", "title": "Screened on", "type": "DateTime", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "HumanReviewStatus", "title": "Human review status", "type": "Choice", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not required - no potential trigger identified", "Required", "In progress", "Completed", "Escalated for legal review"], "default": "Required", "governanceVisible": false},
    {"name": "HumanReviewOutcome", "title": "Human review outcome", "type": "Choice", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not recorded", "Potential trigger confirmed", "No trigger confirmed after review", "Legal advice required", "Unable to determine"], "default": "Not recorded", "governanceVisible": false},
    {"name": "HumanReviewRationale", "title": "Human review rationale / evidence", "type": "Note", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "HumanReviewer", "title": "Human reviewer", "type": "User", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "HumanReviewDate", "title": "Human review date", "type": "DateTime", "owner": "create", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "ReviewNotes", "title": "Review notes", "type": "Note", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "ReviewedBy", "title": "Reviewed by", "type": "User", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "ReviewedOn", "title": "Reviewed on", "type": "DateTime", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": true, "governanceVisible": false},
    {"name": "AISuggestedCategory", "title": "AI suggested category", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Prohibited (unacceptable risk)", "High-risk", "Limited risk (transparency)", "Minimal or no risk", "Not enough information"], "governanceVisible": false},
    {"name": "AISuggestionConfidence", "title": "AI suggestion confidence", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Low", "Medium", "High"], "governanceVisible": false},
    {"name": "AISuggestionStatus", "title": "AI suggestion status", "type": "Choice", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["No suggestion", "Suggested – awaiting review", "Confirmed by a person", "Rejected", "Not enough information"], "governanceVisible": false},
    {"name": "AISuggestionRationale", "title": "AI suggestion rationale", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "AISuggestionInputs", "title": "AI suggestion information used", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "AISuggestionMethod", "title": "AI suggestion method", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "AISuggestionGeneratedOn", "title": "AI suggestion generated on", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "AISuggestionSourceHash", "title": "AI suggestion source hash", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "governanceVisible": false},
    {"name": "EUAIActCategory", "title": "EU AI Act category (official)", "type": "Choice", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not assessed", "Not classified", "Prohibited (unacceptable risk)", "High-risk", "Transparency obligations", "Minimal or no risk", "Other / needs review", "Not in scope"]},
    {"name": "EUAIActRationale", "title": "EU AI Act rationale", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "OrganisationEURole", "title": "Organisation EU role", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not assessed", "Provider", "Deployer", "Importer", "Distributor", "Product manufacturer", "Other"]},
    {"name": "HumanOversightArrangements", "title": "Human oversight arrangements", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "EUAIActReviewStatus", "title": "EU AI Act review status", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not started", "In progress", "Signed off"]},
    {"name": "EUAIActReviewedBy", "title": "EU AI Act reviewed by", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "EUAIActReviewedOn", "title": "EU AI Act reviewed on", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "EUAIActCategoryConfirmedBy", "title": "EU AI Act category confirmed by", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "EUAIActCategoryConfirmedOn", "title": "EU AI Act category confirmed on", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "EUAIActReviewerAttested", "title": "EU AI Act reviewer attested", "type": "Boolean", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "EUAIActReviewDecision", "title": "EU AI Act latest review decision", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ReviewStatus", "title": "Review status", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Required", "In progress", "Reviewed", "Signed off"], "default": "Required", "section": "Decision and lifecycle"},
    {"name": "Reviewer", "title": "Reviewer", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ReviewDate", "title": "Review date", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": true},
    {"name": "SignedOffBy", "title": "Signed off by", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "SignOffDate", "title": "Sign-off date", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": true},
    {"name": "LifecycleDecision", "title": "Lifecycle decision", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Not set", "Keep", "Improve", "Retire", "Retired"], "default": "Not set"},
    {"name": "NextReviewDate", "title": "Next review date", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": true, "unique": false, "dateOnly": true},
    {"name": "OwnerAttestationStatus", "title": "Owner attestation status", "type": "Choice", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Not set", "Confirmed accurate", "Update required"], "default": "Not set"},
    {"name": "OwnerAttestationDate", "title": "Owner attestation date", "type": "DateTime", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": true}
  ]
};

export const ACTIONS_LIST_SPEC: ListSpec = {
  key: 'actions',
  defaultTitle: "NW Agent Builder Actions",
  titleLabel: "Action",
  description: "One item per governance finding (agent x check). Created and resolved automatically by the NatWest Agent Builder Dashboard sync; worked by action owners.",
  columns: [
    {"name": "ActionKey", "title": "Action key", "type": "Text", "owner": "sync", "view": false, "indexed": true, "unique": true, "dateOnly": false},
    {"name": "AgentId", "title": "Agent ID", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "AgentName", "title": "Agent name", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "AgentStatus", "title": "Agent status", "type": "Text", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CheckKey", "title": "Check", "type": "Choice", "owner": "sync", "view": false, "indexed": true, "unique": false, "dateOnly": false, "choices": ["dormant", "neverused", "generic", "duplicate", "missingowner", "noknowledge"]},
    {"name": "Finding", "title": "Finding", "type": "Text", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "RecommendedAction", "title": "Recommended action", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ExplainabilityRuleVersion", "title": "Explainability rule version", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ExplainabilityEvidence", "title": "Explainability evidence", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "Priority", "title": "Priority", "type": "Choice", "owner": "human", "view": true, "indexed": false, "unique": false, "dateOnly": false, "choices": ["High", "Medium", "Low"]},
    {"name": "OwnerUPN", "title": "Agent owner (UPN)", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "Franchise", "title": "Franchise", "type": "Text", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "PublisherType", "title": "Publisher type", "type": "Text", "owner": "sync", "view": false, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "ActionStatus", "title": "Action status", "type": "Choice", "owner": "human", "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Open", "In progress", "Resolved – awaiting verification", "Closed", "Accepted risk"], "default": "Open"},
    {"name": "GovernanceDecision", "title": "Governance decision", "type": "Choice", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Not reviewed", "Keep", "Improve", "Retire", "Retired"], "default": "Not reviewed"},
    {"name": "IsDormant", "title": "Dormant", "type": "Boolean", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsNeverUsed", "title": "Never used", "type": "Boolean", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsGenericName", "title": "Generic name", "type": "Boolean", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsDuplicateName", "title": "Duplicate name", "type": "Boolean", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IsMissingOwner", "title": "Missing owner", "type": "Boolean", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "HasNoKnowledgeSource", "title": "No knowledge source", "type": "Boolean", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "IssueCount", "title": "Issue count", "type": "Number", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "NeedsAction", "title": "Needs action", "type": "Boolean", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "HighestPriority", "title": "Highest priority", "type": "Choice", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["High", "Medium", "Low", "None"], "default": "None"},
    {"name": "FirstDetected", "title": "First detected", "type": "DateTime", "owner": "create", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "ResolvedDetectedOn", "title": "Fix detected on", "type": "DateTime", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ReopenedOn", "title": "Reopened on", "type": "DateTime", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "SyncHash", "title": "Sync hash", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AssignedTo", "title": "Assigned to", "type": "User", "owner": "human", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "DueDate", "title": "Due date", "type": "DateTime", "owner": "human", "view": true, "indexed": true, "unique": false, "dateOnly": true},
    {"name": "ActionNotes", "title": "Notes / evidence", "type": "Note", "owner": "human", "view": false, "indexed": false, "unique": false, "dateOnly": false}
  ]
};

export const HISTORY_LIST_SPEC: ListSpec = {
  key: 'history',
  defaultTitle: "NW Agent Builder Sync History",
  titleLabel: "Sync run",
  description: "One item per sync: estate KPIs and what changed, for trend reporting.",
  columns: [
    {"name": "SyncedOn", "title": "Synced on", "type": "DateTime", "owner": "sync", "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "SyncedBy", "title": "Synced by", "type": "Text", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CompleteExport", "title": "Full export synced", "type": "Boolean", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "TotalAgents", "title": "Total agents", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActiveAgents", "title": "Active agents", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "NeverUsed", "title": "Never used", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "Dormant", "title": "Dormant", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "GenericNamed", "title": "Generic named", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "DuplicateNamed", "title": "Duplicate named", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "MissingOwner", "title": "Missing owner", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "NoKnowledgeSource", "title": "No knowledge source", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "NeedsAction", "title": "Agents needing action", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "DistinctOwners", "title": "Distinct owners", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FranchisesMapped", "title": "Franchises mapped", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActiveUsersInExport", "title": "Users in active users export", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "TotalUserSessions", "title": "Total user sessions", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentsAdded", "title": "Agents added", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentsUpdated", "title": "Agents updated", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentsUnchanged", "title": "Agents unchanged", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentsNoLongerInExport", "title": "Agents no longer in export", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActionsOpened", "title": "Actions opened", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActionsReopened", "title": "Actions reopened", "type": "Number", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActionsResolved", "title": "Actions resolved", "type": "Number", "owner": "sync", "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentExportFile", "title": "Agent export file", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AgentExportVersion", "title": "Agent export version", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ActiveUsersFile", "title": "Active users file", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FranchiseFile", "title": "Franchise file", "type": "Text", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "FranchiseBreakdown", "title": "Franchise breakdown (JSON)", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "SyncNotes", "title": "Sync notes", "type": "Note", "owner": "sync", "view": false, "indexed": false, "unique": false, "dateOnly": false}
  ]
};

export const READINESS_LIST_SPEC: ListSpec = {
  key: 'readiness',
  defaultTitle: "NW Agent Release Readiness Checks",
  titleLabel: "Readiness check",
  description: "Evidence-backed release readiness assessments for Agent Builder agents, including draft, submission and approval history.",
  columns: [
    {"name": "AgentId", "title": "Agent ID", "type": "Text", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "AgentName", "title": "Agent name", "type": "Text", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": false},
    {"name": "AccountableOwner", "title": "Accountable owner", "type": "Text", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "GovernanceRating", "title": "Governance rating", "type": "Choice", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Red", "Amber", "Green", "Microsoft and partner agent"]},
    {"name": "EUAIActCategory", "title": "EU AI Act category", "type": "Text", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ReleaseScope", "title": "Release scope", "type": "Choice", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false, "choices": ["Pilot group", "Department", "Organisation-wide", "External users"]},
    {"name": "ReleaseApprover", "title": "Release approver (work email)", "type": "Text", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "NextCheckDate", "title": "Next check date", "type": "DateTime", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": true},
    {"name": "CheckedBy", "title": "Checked by", "type": "Text", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "CheckedByUPN", "title": "Checked by UPN", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ChecklistJson", "title": "Readiness checklist evidence (JSON)", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "GateResult", "title": "Gate result", "type": "Choice", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Blocked", "Ready"]},
    {"name": "GateReasons", "title": "Gate reasons", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "AssessmentStatus", "title": "Review status", "type": "Choice", "owner": "human", "required": true, "view": true, "indexed": true, "unique": false, "dateOnly": false, "choices": ["Draft", "Submitted for approval", "Approved", "Changes requested", "Withdrawn"]},
    {"name": "SubmittedOn", "title": "Submitted on", "type": "DateTime", "owner": "human", "required": true, "view": true, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "SubmittedByUPN", "title": "Submitted by UPN", "type": "Text", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false},
    {"name": "ApproverComments", "title": "Approver comments", "type": "Note", "owner": "human", "required": true, "view": false, "indexed": false, "unique": false, "dateOnly": false}
  ]
};

export const LIST_SPECS: ListSpec[] = [REGISTER_LIST_SPEC, ACTIONS_LIST_SPEC, HISTORY_LIST_SPEC, READINESS_LIST_SPEC];

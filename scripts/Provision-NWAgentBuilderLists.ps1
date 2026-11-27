<#
.SYNOPSIS
  Creates the SharePoint lists, columns, views and source folders used by the
  NatWest Agent Builder Dashboard web part.

.DESCRIPTION
  Safe to run more than once: existing lists, columns and folders are left as
  they are, and nothing is deleted. Generated from the same list design the web
  part uses, so internal column names match exactly.

  Requires PnP.PowerShell 2.x and an Entra app registration allowed to sign in
  interactively (PnP no longer ships a shared multi-tenant app).

.EXAMPLE
  ./Provision-NWAgentBuilderLists.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -ClientId <app-id>
#>
param(
  [Parameter(Mandatory = $true)] [string] $SiteUrl,
  [Parameter(Mandatory = $true)] [string] $ClientId,
  [string] $SourceFolder = "Shared Documents/Agent Builder Dashboard",
  [string] $RegisterList = "NW Agent Builder Register",
  [string] $ActionsList = "NW Agent Builder Actions",
  [string] $HistoryList = "NW Agent Builder Sync History",
  [string] $ReadinessList = "NW Agent Release Readiness Checks"
)

$ErrorActionPreference = "Stop"
Import-Module PnP.PowerShell
Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive

function Escape-Xml([string] $text) { return [System.Security.SecurityElement]::Escape($text) }

function Assert-IndexBudget([string] $list, [array] $columns, [bool] $indexTitle = $false) {
  $fields = @(Get-PnPField -List $list)
  $existing = @($fields | Where-Object { $_.Indexed -and $_.InternalName -ne 'ID' })
  $needed = @($columns | Where-Object {
    $column = $_
    $column.Indexed -and -not ($existing | Where-Object { $_.InternalName -eq $column.Name })
  })
  $extraTitle = 0
  if ($indexTitle -and -not ($existing | Where-Object { $_.InternalName -eq 'Title' })) { $extraTitle = 1 }
  if ($existing.Count + $needed.Count + $extraTitle -gt 20) {
    throw "'$list' would exceed 20 indexed columns ($($existing.Count) existing, $($needed.Count + $extraTitle) needed). Remove unused legacy per-check or custom indexes in List settings > Indexed columns, not columns or data, then rerun. No indexes are removed automatically."
  }
}

function Remove-LegacyPerCheckIndexes([string] $list) {
  foreach ($name in @('IsDormant', 'IsNeverUsed', 'IsGenericName', 'IsDuplicateName', 'IsMissingOwner', 'HasNoKnowledgeSource')) {
    $field = Get-PnPField -List $list -Identity $name -ErrorAction SilentlyContinue
    if ($field -and $field.Indexed) {
      Set-PnPField -List $list -Identity $name -Values @{ Indexed = $false } | Out-Null
      Write-Host "  removed legacy index from $name"
    }
  }
}

function Ensure-List([string] $title, [string] $description, [string] $titleLabel) {
  $list = Get-PnPList -Identity $title -ErrorAction SilentlyContinue
  if (-not $list) {
    Write-Host "Creating list '$title'"
    $list = New-PnPList -Title $title -Template GenericList -OnQuickLaunch
    Set-PnPList -Identity $title -Description $description -EnableVersioning $true | Out-Null
    Set-PnPField -List $title -Identity "Title" -Values @{ Title = $titleLabel } | Out-Null
  }
  return $list
}

function Ensure-Field([string] $list, [hashtable] $c) {
  $existing = Get-PnPField -List $list -Identity $c.Name -ErrorAction SilentlyContinue
  if ($existing) {
    if ($c.Indexed -and -not $existing.Indexed) {
      Set-PnPField -List $list -Identity $c.Name -Values @{ Indexed = $true } | Out-Null
      Write-Host "  indexed $($c.Title)"
    }
    return
  }
  $name = Escape-Xml $c.Name
  # Created with the internal name as display name (so SharePoint keeps the exact internal name), then relabelled.
  $common = "Name=`"$name`" StaticName=`"$name`" DisplayName=`"$name`""
  if ($c.Indexed) { $common += ' Indexed="TRUE"' }
  if ($c.Unique) { $common += ' EnforceUniqueValues="TRUE"' }
  switch ($c.Type) {
    "Text"     { $xml = "<Field Type=`"Text`" $common MaxLength=`"255`" />" }
    "Note"     { $xml = "<Field Type=`"Note`" $common NumLines=`"6`" RichText=`"FALSE`" AppendOnly=`"FALSE`" />" }
    "Number"   { $xml = "<Field Type=`"Number`" $common Decimals=`"0`" />" }
    "DateTime" { $fmt = if ($c.DateOnly) { "DateOnly" } else { "DateTime" }; $xml = "<Field Type=`"DateTime`" $common Format=`"$fmt`" />" }
    "Boolean"  { $xml = "<Field Type=`"Boolean`" $common><Default>0</Default></Field>" }
    "User"     { $xml = "<Field Type=`"User`" $common UserSelectionMode=`"PeopleOnly`" List=`"UserInfo`" ShowField=`"ImnName`" />" }
    "Choice"   {
      $default = if ($c.Default) { "<Default>$(Escape-Xml $c.Default)</Default>" } else { "" }
      $choices = ($c.Choices | ForEach-Object { "<CHOICE>$(Escape-Xml $_)</CHOICE>" }) -join ""
      $xml = "<Field Type=`"Choice`" $common Format=`"Dropdown`" FillInChoice=`"FALSE`">$default<CHOICES>$choices</CHOICES></Field>"
    }
  }
  Write-Host "  + $($c.Title)"
  Add-PnPFieldFromXml -List $list -FieldXml $xml | Out-Null
  Set-PnPField -List $list -Identity $c.Name -Values @{ Title = $c.Title } | Out-Null
}


# ---------------- NW Agent Builder Register ----------------
$registerColumns = @(
  @{ Name='AgentId'; Title='Agent ID'; Type='Text'; Indexed=$true; Unique=$true },
  @{ Name='AgentStatus'; Title='Status'; Type='Text' },
  @{ Name='AgentDescription'; Title='Agent description'; Type='Note' },
  @{ Name='CorporateAttestationStatus'; Title='Corporate attestation result'; Type='Text' },
  @{ Name='CorporateAttestationStandard'; Title='Declared standard'; Type='Text' },
  @{ Name='CorporateAttestationBy'; Title='Corporate attestation declared by'; Type='Text' },
  @{ Name='CorporateAttestationVersion'; Title='Declared standard version'; Type='Text' },
  @{ Name='CorporateAttestationDate'; Title='Declared attestation date'; Type='DateTime'; DateOnly=$true },
  @{ Name='CorporateAttestationDetails'; Title='Corporate attestation source and validation'; Type='Note' },
  @{ Name='Platform'; Title='Platform'; Type='Text' },
  @{ Name='OwnerUPN'; Title='Owner (UPN)'; Type='Text'; Indexed=$true },
  @{ Name='Franchise'; Title='Franchise'; Type='Text'; Indexed=$true },
  @{ Name='FranchiseHead'; Title='Franchise head'; Type='Text' },
  @{ Name='Publisher'; Title='Publisher'; Type='Text' },
  @{ Name='PublisherType'; Title='Publisher type'; Type='Text'; Indexed=$true },
  @{ Name='DateCreated'; Title='Date created'; Type='DateTime'; Indexed=$true },
  @{ Name='LastModifiedOn'; Title='Last modified'; Type='DateTime'; Indexed=$true },
  @{ Name='LastUsedOn'; Title='Last used'; Type='DateTime'; Indexed=$true },
  @{ Name='NeverModified'; Title='Never modified'; Type='Boolean' },
  @{ Name='ActiveUsers'; Title='Active users'; Type='Number' },
  @{ Name='TotalSessions'; Title='Total sessions'; Type='Number' },
  @{ Name='Theme'; Title='Purpose / theme'; Type='Text' },
  @{ Name='KnowledgeSources'; Title='Knowledge sources'; Type='Note' },
  @{ Name='Connectors'; Title='Graph connectors'; Type='Note' },
  @{ Name='HasUploadedFiles'; Title='Has uploaded files'; Type='Boolean' },
  @{ Name='IsDormant'; Title='Dormant'; Type='Boolean' },
  @{ Name='IsNeverUsed'; Title='Never used'; Type='Boolean' },
  @{ Name='IsGenericName'; Title='Generic name'; Type='Boolean' },
  @{ Name='IsDuplicateName'; Title='Duplicate name'; Type='Boolean' },
  @{ Name='IsMissingOwner'; Title='Missing owner'; Type='Boolean' },
  @{ Name='HasNoKnowledgeSource'; Title='No knowledge source'; Type='Boolean' },
  @{ Name='IssueCount'; Title='Issue count'; Type='Number'; Indexed=$true },
  @{ Name='NeedsAction'; Title='Needs action'; Type='Boolean'; Indexed=$true },
  @{ Name='HighestPriority'; Title='Highest priority'; Type='Choice'; Indexed=$true; Default='None'; Choices=@('High','Medium','Low','None') },
  @{ Name='IssuesSummary'; Title='Issues'; Type='Note' },
  @{ Name='InLatestExport'; Title='In latest export'; Type='Boolean'; Indexed=$true },
  @{ Name='FirstSeenOn'; Title='First seen'; Type='DateTime' },
  @{ Name='LastUpdatedBySync'; Title='Last updated by sync'; Type='DateTime' },
  @{ Name='SourceFile'; Title='Source export file'; Type='Text' },
  @{ Name='SyncHash'; Title='Sync hash'; Type='Text' },
  @{ Name='GovernanceDecision'; Title='Governance decision'; Type='Choice'; Indexed=$true; Default='Not reviewed'; Choices=@('Not reviewed','Keep','Improve','Retire','Retired') },
  @{ Name='BusinessPurpose'; Title='Business purpose'; Type='Note' },
  @{ Name='DeploymentJurisdictions'; Title='Deployment jurisdictions'; Type='Text' },
  @{ Name='AffectedPeople'; Title='Affected people / user groups'; Type='Note' },
  @{ Name='PotentialArticle5Cue'; Title='Potential prohibited-practice cue?'; Type='Choice'; Default='Not answered'; Choices=@('Not answered','Yes','No','Unknown') },
  @{ Name='PotentialAnnexIIICue'; Title='Potential Annex III high-risk-use cue?'; Type='Choice'; Default='Not answered'; Choices=@('Not answered','Yes','No','Unknown') },
  @{ Name='PotentialTransparencyCue'; Title='Potential transparency-obligation cue?'; Type='Choice'; Default='Not answered'; Choices=@('Not answered','Yes','No','Unknown') },
  @{ Name='ScreeningOutcome'; Title='Automated screening outcome'; Type='Choice'; Default='Screening incomplete'; Choices=@('Human review required','No potential trigger identified','Screening incomplete') },
  @{ Name='ScreeningTriggerSummary'; Title='Screening trigger summary'; Type='Note' },
  @{ Name='ScreenedBy'; Title='Screened by'; Type='User' },
  @{ Name='ScreenedOn'; Title='Screened on'; Type='DateTime' },
  @{ Name='HumanReviewStatus'; Title='Human review status'; Type='Choice'; Default='Required'; Choices=@('Not required - no potential trigger identified','Required','In progress','Completed','Escalated for legal review') },
  @{ Name='HumanReviewOutcome'; Title='Human review outcome'; Type='Choice'; Default='Not recorded'; Choices=@('Not recorded','Potential trigger confirmed','No trigger confirmed after review','Legal advice required','Unable to determine') },
  @{ Name='HumanReviewRationale'; Title='Human review rationale / evidence'; Type='Note' },
  @{ Name='HumanReviewer'; Title='Human reviewer'; Type='User' },
  @{ Name='HumanReviewDate'; Title='Human review date'; Type='DateTime' },
  @{ Name='ReviewNotes'; Title='Review notes'; Type='Note' },
  @{ Name='ReviewedBy'; Title='Reviewed by'; Type='User' },
  @{ Name='ReviewedOn'; Title='Reviewed on'; Type='DateTime'; DateOnly=$true },
  @{ Name='AISuggestedCategory'; Title='AI suggested category'; Type='Choice'; Choices=@('Prohibited (unacceptable risk)','High-risk','Limited risk (transparency)','Minimal or no risk','Not enough information') },
  @{ Name='AISuggestionConfidence'; Title='AI suggestion confidence'; Type='Choice'; Choices=@('Low','Medium','High') },
  @{ Name='AISuggestionStatus'; Title='AI suggestion status'; Type='Choice'; Indexed=$true; Choices=@('No suggestion','Suggested – awaiting review','Confirmed by a person','Rejected','Not enough information') },
  @{ Name='AISuggestionRationale'; Title='AI suggestion rationale'; Type='Note' },
  @{ Name='AISuggestionInputs'; Title='AI suggestion information used'; Type='Note' },
  @{ Name='AISuggestionMethod'; Title='AI suggestion method'; Type='Text' },
  @{ Name='AISuggestionGeneratedOn'; Title='AI suggestion generated on'; Type='DateTime' },
  @{ Name='AISuggestionSourceHash'; Title='AI suggestion source hash'; Type='Text' },
  @{ Name='EUAIActCategory'; Title='EU AI Act category (official)'; Type='Choice'; Choices=@('Not assessed','Not classified','Prohibited (unacceptable risk)','High-risk','Transparency obligations','Minimal or no risk','Other / needs review','Not in scope') },
  @{ Name='EUAIActRationale'; Title='EU AI Act rationale'; Type='Note' },
  @{ Name='OrganisationEURole'; Title='Organisation EU role'; Type='Choice'; Choices=@('Not assessed','Provider','Deployer','Importer','Distributor','Product manufacturer','Other') },
  @{ Name='HumanOversightArrangements'; Title='Human oversight arrangements'; Type='Note' },
  @{ Name='EUAIActReviewStatus'; Title='EU AI Act review status'; Type='Choice'; Choices=@('Not started','In progress','Signed off') },
  @{ Name='EUAIActReviewedBy'; Title='EU AI Act reviewed by'; Type='Text' },
  @{ Name='EUAIActReviewedOn'; Title='EU AI Act reviewed on'; Type='DateTime' },
  @{ Name='EUAIActCategoryConfirmedBy'; Title='EU AI Act category confirmed by'; Type='Text' },
  @{ Name='EUAIActCategoryConfirmedOn'; Title='EU AI Act category confirmed on'; Type='DateTime' },
  @{ Name='EUAIActReviewerAttested'; Title='EU AI Act reviewer attested'; Type='Boolean' },
  @{ Name='EUAIActReviewDecision'; Title='EU AI Act latest review decision'; Type='Text' },
  @{ Name='ReviewStatus'; Title='Review status'; Type='Choice'; Indexed=$true; Default='Required'; Choices=@('Required','In progress','Reviewed','Signed off') },
  @{ Name='Reviewer'; Title='Reviewer'; Type='Text' },
  @{ Name='ReviewDate'; Title='Review date'; Type='DateTime'; DateOnly=$true },
  @{ Name='SignedOffBy'; Title='Signed off by'; Type='Text' },
  @{ Name='SignOffDate'; Title='Sign-off date'; Type='DateTime'; DateOnly=$true },
  @{ Name='LifecycleDecision'; Title='Lifecycle decision'; Type='Choice'; Indexed=$true; Default='Not set'; Choices=@('Not set','Keep','Improve','Retire','Retired') },
  @{ Name='NextReviewDate'; Title='Next review date'; Type='DateTime'; Indexed=$true; DateOnly=$true },
  @{ Name='OwnerAttestationStatus'; Title='Owner attestation status'; Type='Choice'; Default='Not set'; Choices=@('Not set','Confirmed accurate','Update required') },
  @{ Name='OwnerAttestationDate'; Title='Owner attestation date'; Type='DateTime'; DateOnly=$true }
)
Ensure-List $RegisterList "One item per Agent Builder (declarative) agent, kept in step with the latest Agent 365 export by the NatWest Agent Builder Dashboard web part." "Agent name" | Out-Null
Remove-LegacyPerCheckIndexes $RegisterList
Assert-IndexBudget $RegisterList $registerColumns $true
Set-PnPField -List $RegisterList -Identity "Title" -Values @{ Indexed = $true } | Out-Null
$registerColumns | ForEach-Object { Ensure-Field $RegisterList $_ }
Set-PnPView -List $RegisterList -Identity (Get-PnPView -List $RegisterList | Where-Object { $_.DefaultView }).Id -Fields @("LinkTitle","AgentId","AgentStatus","OwnerUPN","Franchise","DateCreated","LastUsedOn","Theme","IssueCount","NeedsAction","HighestPriority","InLatestExport","GovernanceDecision") | Out-Null

# ---------------- NW Agent Builder Actions ----------------
$actionsColumns = @(
  @{ Name='ActionKey'; Title='Action key'; Type='Text'; Indexed=$true; Unique=$true },
  @{ Name='AgentId'; Title='Agent ID'; Type='Text'; Indexed=$true },
  @{ Name='AgentName'; Title='Agent name'; Type='Text'; Indexed=$true },
  @{ Name='CheckKey'; Title='Check'; Type='Choice'; Indexed=$true; Choices=@('dormant','neverused','generic','duplicate','missingowner','noknowledge') },
  @{ Name='Finding'; Title='Finding'; Type='Text' },
  @{ Name='RecommendedAction'; Title='Recommended action'; Type='Note' },
  @{ Name='Priority'; Title='Priority'; Type='Choice'; Choices=@('High','Medium','Low') },
  @{ Name='OwnerUPN'; Title='Agent owner (UPN)'; Type='Text'; Indexed=$true },
  @{ Name='Franchise'; Title='Franchise'; Type='Text'; Indexed=$true },
  @{ Name='PublisherType'; Title='Publisher type'; Type='Text'; Indexed=$true },
  @{ Name='ActionStatus'; Title='Action status'; Type='Choice'; Indexed=$true; Default='Open'; Choices=@('Open','In progress','Resolved – awaiting verification','Closed','Accepted risk') },
  @{ Name='GovernanceDecision'; Title='Governance decision'; Type='Choice'; Indexed=$true; Default='Not reviewed'; Choices=@('Not reviewed','Keep','Improve','Retire','Retired') },
  @{ Name='IsDormant'; Title='Dormant'; Type='Boolean' },
  @{ Name='IsNeverUsed'; Title='Never used'; Type='Boolean' },
  @{ Name='IsGenericName'; Title='Generic name'; Type='Boolean' },
  @{ Name='IsDuplicateName'; Title='Duplicate name'; Type='Boolean' },
  @{ Name='IsMissingOwner'; Title='Missing owner'; Type='Boolean' },
  @{ Name='HasNoKnowledgeSource'; Title='No knowledge source'; Type='Boolean' },
  @{ Name='IssueCount'; Title='Issue count'; Type='Number'; Indexed=$true },
  @{ Name='NeedsAction'; Title='Needs action'; Type='Boolean'; Indexed=$true },
  @{ Name='HighestPriority'; Title='Highest priority'; Type='Choice'; Indexed=$true; Default='None'; Choices=@('High','Medium','Low','None') },
  @{ Name='FirstDetected'; Title='First detected'; Type='DateTime'; Indexed=$true },
  @{ Name='ResolvedDetectedOn'; Title='Fix detected on'; Type='DateTime' },
  @{ Name='ReopenedOn'; Title='Reopened on'; Type='DateTime' },
  @{ Name='SyncHash'; Title='Sync hash'; Type='Text' },
  @{ Name='AssignedTo'; Title='Assigned to'; Type='User' },
  @{ Name='DueDate'; Title='Due date'; Type='DateTime'; Indexed=$true; DateOnly=$true },
  @{ Name='ActionNotes'; Title='Notes / evidence'; Type='Note' }
)
Ensure-List $ActionsList "One item per governance finding (agent x check). Created and resolved automatically by the NatWest Agent Builder Dashboard sync; worked by action owners." "Action" | Out-Null
Remove-LegacyPerCheckIndexes $ActionsList
Assert-IndexBudget $ActionsList $actionsColumns
$actionsColumns | ForEach-Object { Ensure-Field $ActionsList $_ }
Set-PnPView -List $ActionsList -Identity (Get-PnPView -List $ActionsList | Where-Object { $_.DefaultView }).Id -Fields @("LinkTitle","AgentId","AgentName","Finding","Priority","OwnerUPN","Franchise","ActionStatus","FirstDetected","AssignedTo","DueDate") | Out-Null

# ---------------- NW Agent Builder Sync History ----------------
$historyColumns = @(
  @{ Name='SyncedOn'; Title='Synced on'; Type='DateTime'; Indexed=$true },
  @{ Name='SyncedBy'; Title='Synced by'; Type='Text' },
  @{ Name='CompleteExport'; Title='Full export synced'; Type='Boolean' },
  @{ Name='TotalAgents'; Title='Total agents'; Type='Number' },
  @{ Name='ActiveAgents'; Title='Active agents'; Type='Number' },
  @{ Name='NeverUsed'; Title='Never used'; Type='Number' },
  @{ Name='Dormant'; Title='Dormant'; Type='Number' },
  @{ Name='GenericNamed'; Title='Generic named'; Type='Number' },
  @{ Name='DuplicateNamed'; Title='Duplicate named'; Type='Number' },
  @{ Name='MissingOwner'; Title='Missing owner'; Type='Number' },
  @{ Name='NoKnowledgeSource'; Title='No knowledge source'; Type='Number' },
  @{ Name='NeedsAction'; Title='Agents needing action'; Type='Number' },
  @{ Name='DistinctOwners'; Title='Distinct owners'; Type='Number' },
  @{ Name='FranchisesMapped'; Title='Franchises mapped'; Type='Number' },
  @{ Name='ActiveUsersInExport'; Title='Users in active users export'; Type='Number' },
  @{ Name='TotalUserSessions'; Title='Total user sessions'; Type='Number' },
  @{ Name='AgentsAdded'; Title='Agents added'; Type='Number' },
  @{ Name='AgentsUpdated'; Title='Agents updated'; Type='Number' },
  @{ Name='AgentsUnchanged'; Title='Agents unchanged'; Type='Number' },
  @{ Name='AgentsNoLongerInExport'; Title='Agents no longer in export'; Type='Number' },
  @{ Name='ActionsOpened'; Title='Actions opened'; Type='Number' },
  @{ Name='ActionsReopened'; Title='Actions reopened'; Type='Number' },
  @{ Name='ActionsResolved'; Title='Actions resolved'; Type='Number' },
  @{ Name='AgentExportFile'; Title='Agent export file'; Type='Text' },
  @{ Name='AgentExportVersion'; Title='Agent export version'; Type='Text' },
  @{ Name='ActiveUsersFile'; Title='Active users file'; Type='Text' },
  @{ Name='FranchiseFile'; Title='Franchise file'; Type='Text' },
  @{ Name='FranchiseBreakdown'; Title='Franchise breakdown (JSON)'; Type='Note' },
  @{ Name='SyncNotes'; Title='Sync notes'; Type='Note' }
)
Ensure-List $HistoryList "One item per sync: estate KPIs and what changed, for trend reporting." "Sync run" | Out-Null
Assert-IndexBudget $HistoryList $historyColumns
$historyColumns | ForEach-Object { Ensure-Field $HistoryList $_ }
Set-PnPView -List $HistoryList -Identity (Get-PnPView -List $HistoryList | Where-Object { $_.DefaultView }).Id -Fields @("LinkTitle","SyncedOn","SyncedBy","TotalAgents","ActiveAgents","NeverUsed","Dormant","NeedsAction","AgentsAdded","AgentsUpdated","AgentsNoLongerInExport","ActionsOpened","ActionsResolved") | Out-Null

# ---------------- NW Agent Release Readiness Checks ----------------
$readinessColumns = @(
  @{ Name='AgentId'; Title='Agent ID'; Type='Text'; Indexed=$true },
  @{ Name='AgentName'; Title='Agent name'; Type='Text'; Indexed=$true },
  @{ Name='AccountableOwner'; Title='Accountable owner'; Type='Text' },
  @{ Name='GovernanceRating'; Title='Governance rating'; Type='Choice'; Indexed=$true; Choices=@('Red','Amber','Green','Microsoft and partner agent') },
  @{ Name='EUAIActCategory'; Title='EU AI Act category'; Type='Text' },
  @{ Name='ReleaseScope'; Title='Release scope'; Type='Choice'; Choices=@('Pilot group','Department','Organisation-wide','External users') },
  @{ Name='ReleaseApprover'; Title='Release approver (work email)'; Type='Text' },
  @{ Name='NextCheckDate'; Title='Next check date'; Type='DateTime'; Indexed=$true; DateOnly=$true },
  @{ Name='CheckedBy'; Title='Checked by'; Type='Text' },
  @{ Name='CheckedByUPN'; Title='Checked by UPN'; Type='Text' },
  @{ Name='ChecklistJson'; Title='Readiness checklist evidence (JSON)'; Type='Note' },
  @{ Name='GateResult'; Title='Gate result'; Type='Choice'; Indexed=$true; Choices=@('Blocked','Ready') },
  @{ Name='GateReasons'; Title='Gate reasons'; Type='Note' },
  @{ Name='AssessmentStatus'; Title='Review status'; Type='Choice'; Indexed=$true; Choices=@('Draft','Submitted for approval','Approved','Changes requested','Withdrawn') },
  @{ Name='SubmittedOn'; Title='Submitted on'; Type='DateTime' },
  @{ Name='SubmittedByUPN'; Title='Submitted by UPN'; Type='Text' },
  @{ Name='ApproverComments'; Title='Approver comments'; Type='Note' }
)
Ensure-List $ReadinessList "Evidence-backed release readiness assessments for Agent Builder agents, including draft, submission and approval history." "Readiness check" | Out-Null
Assert-IndexBudget $ReadinessList $readinessColumns
$readinessColumns | ForEach-Object { Ensure-Field $ReadinessList $_ }
Set-PnPView -List $ReadinessList -Identity (Get-PnPView -List $ReadinessList | Where-Object { $_.DefaultView }).Id -Fields @("LinkTitle","AgentId","AgentName","GovernanceRating","EUAIActCategory","ReleaseScope","NextCheckDate","GateResult","AssessmentStatus","SubmittedOn","CheckedBy") | Out-Null

# ---------------- Helpful views ----------------
if (-not (Get-PnPView -List $RegisterList -Identity "Needs action" -ErrorAction SilentlyContinue)) {
  Add-PnPView -List $RegisterList -Title "Needs action" -Fields "LinkTitle","OwnerUPN","Franchise","HighestPriority","IssueCount","IssuesSummary","LastUsedOn","GovernanceDecision" `
    -Query "<Where><And><Eq><FieldRef Name='NeedsAction'/><Value Type='Boolean'>1</Value></Eq><Eq><FieldRef Name='InLatestExport'/><Value Type='Boolean'>1</Value></Eq></And></Where><OrderBy><FieldRef Name='IssueCount' Ascending='FALSE'/></OrderBy>" | Out-Null
}
if (-not (Get-PnPView -List $ActionsList -Identity "Open actions" -ErrorAction SilentlyContinue)) {
  Add-PnPView -List $ActionsList -Title "Open actions" -Fields "LinkTitle","AgentName","Priority","OwnerUPN","Franchise","ActionStatus","AssignedTo","DueDate","FirstDetected" `
    -Query "<Where><Or><Eq><FieldRef Name='ActionStatus'/><Value Type='Choice'>Open</Value></Eq><Eq><FieldRef Name='ActionStatus'/><Value Type='Choice'>In progress</Value></Eq></Or></Where><GroupBy><FieldRef Name='Priority'/></GroupBy>" | Out-Null
}
if (-not (Get-PnPView -List $ActionsList -Identity "Awaiting verification" -ErrorAction SilentlyContinue)) {
  Add-PnPView -List $ActionsList -Title "Awaiting verification" -Fields "LinkTitle","AgentName","OwnerUPN","ResolvedDetectedOn","AssignedTo","ActionNotes" `
    -Query "<Where><Eq><FieldRef Name='ActionStatus'/><Value Type='Choice'>Resolved – awaiting verification</Value></Eq></Where>" | Out-Null
}

# ---------------- Source folders ----------------
$web = Get-PnPWeb
foreach ($sub in @("AgentExport", "ActiveUsers", "Franchise")) {
  # Resolve-PnPFolder creates any missing parent folders too.
  Resolve-PnPFolder -SiteRelativePath "$($SourceFolder.Trim('/'))/$sub" | Out-Null
}
Write-Host "Done. Lists, columns, views and folders are ready on $($web.Url)." -ForegroundColor Green

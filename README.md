# NatWest Agent Builder Dashboard — SPFx web part

This SharePoint Framework project hosts the NatWest **Power BI-aligned Agent Builder report generator** (`NW-agent-builder-report-generator-Nov-Version.html`) as a SharePoint web part, and saves its results to SharePoint lists. It follows the same pattern as the CVD Agent Adoption & Governance web part, but it covers **Agent Builder (declarative) agents only**, not the whole agent estate.

## What the web part does

| Control | What it does |
|---|---|
| Dashboard | The NatWest report: summary, governance checks, franchise view, filters (including Publisher and Publisher type), growth, lifecycle, usage, adoption, themes and knowledge sources. Publisher filters recalculate report metrics, charts and tables; PowerPoint, PDF (print) and CSV downloads remain available. |
| **Upload datasets / Save shared report** | Manual mode is the default. Choose Agent export, Active users and optional Franchise mapping CSVs with the toolbar. The report recalculates locally; **Save shared report** persists the datasets in a shared SharePoint snapshot. Other viewers load the last saved snapshot, without checking CSV folders. The persistent status strip distinguishes the saved report from unsaved uploads and shows the last successful list sync. Saving a report does not sync lists. |
| **Load SharePoint folder data** | Available when **Load and check SharePoint CSV folders automatically** is enabled in settings. Loads the newest CSV from each source folder, recalculates, and saves a shared snapshot. |
| **Sync to SharePoint lists** | Saves the dashboard results to the register, actions and sync history lists (rules below). |
| **View/Edit Governance Register/Action Tracker** | Opens an in-page window with Publisher type (LOB) filtering, search by Agent ID or owner (UPN), franchise, and agent name. The register includes date-type/date-range, governance decision and Issues filters; the action tracker includes a Checks filter. Both retain needs-action and priority filters. Internal screening and suggestion fields are retained for the EU AI Act workflow but hidden from the general register grid and form. Select **View/Edit Register** on a row to open its form. Deployment Jurisdictions offers UK, EU/EEA and Other. The Decision and lifecycle section includes review, sign-off, lifecycle and owner-attestation fields; reviewer and signatory must be different people, and the current user's email/UPN is filled when the corresponding status is selected. |
| **Agent Release Readiness Check** | Summarises the six metadata, ownership, lifecycle and estate-hygiene checks with affected-agent counts, priority, rationale and recommended next steps. Filter by Publisher type (LOB), then select an agent from the dropdown or paged table to review its governance results and assess the ten release-readiness criteria with status and evidence. The gate is Ready only when every criterion is Met or justified as Not applicable. Save drafts and past checks to SharePoint; **Submit for approval** records a submitted item only—no approval flow or notification is configured. Results are screening aids, not an audit or readiness certification. |
| **EU AI Act Suggestions** | The organisation-built agent queue generates batches of up to 100 rule-based suggestions. **Review**, with an information tooltip, opens a separate browser window (allow pop-ups for the site). The simplified form offers UK / EU/EEA / Other jurisdiction selection and an official category chosen by a person. Both acceptance and rejection require a reviewer-attestation checkbox and save the signed-in email/login, decision and date/time. Acceptance saves the **official selector**, not the suggested category; rejection preserves the official category. When a category is accepted, the register also stores who confirmed that category and when. Removed screening, purpose, affected-people and rationale controls do not erase stored values. Existing official rationale is preserved; acceptance leaves review status In progress, not Signed off. Rules v2 adds category explanations and references to EU Regulation 2024/1689 and the UK 2023 policy paper. UK policy is not a UK AI Act or a source of EU classifications. Guidance is static, not live policy retrieval or an AI service. Old Rules v1 suggestions must be regenerated before a decision. |
| **Open register / Open actions / Open sync history** | Opens each list in a new tab. |
| **Set up lists & folders** | Always available. Adds missing lists, columns, indexes and source folders, checking existing custom indexes against the 20-index limit before adding indexes to each list. Needs Manage Lists permission. Never deletes indexes, fields or records. |

### Data sources

In manual mode the toolbar accepts these datasets. Optional folder mode reads their newest CSVs from three subfolders of the **source folder** (default `Shared Documents/Agent Builder Dashboard`), which also stores the shared snapshot:

| Folder | File | Required |
|---|---|---|
| `AgentExport` | Agent 365 export from the Microsoft 365 admin centre (Agents > All agents, filtered to Platform = *Agent Builder in Microsoft 365 Copilot*) | Yes |
| `ActiveUsers` | Active users export (User Principal Name, Total Agents Used, Total Sessions, Last Activity Date) | No |
| `Franchise` | Mapping with UserPrincipalName and CEO-1. | No |

**Agent Builder only:** when the export has a `Platform` column, rows from other platforms (for example Copilot Studio) are excluded and the status line says how many. You can turn this off in the web part settings. UTF-8 and UTF-16 (PowerShell) CSV files are both supported.

### Corporate attestation in the Governance Register

The Governance Register shows **Declared attestation**, **Missing**, **Incomplete / invalid**, or **Unable to assess** for each synced agent. Open **View/Edit Register** for the declaration details, which are read-only and refreshed by list sync. The report does not show corporate-attestation counts, filters, or downloads. This check is separate from the six legacy action checks and manual owner-attestation fields.

Because no actual attestation-containing export was supplied, detection is deliberately explicit: scan all exported columns for `[CORPORATE_ATTESTATION]` delimiters, and also consider Description, AgentDescription, Instructions, Attestation and CorporateAttestation headers (ignoring punctuation/case). There is no assumption that Agent 365 exports a particular attestation header. With usable source text but no block the result is Missing; without usable source text it is Unable to assess. An export that omits the real source cannot prove absence.

A complete declaration needs one paired block with non-empty `standard`, `attested_by`, `standard_version`, `compliance_status=attested`, and a real ISO `attestation_date` (YYYY-MM-DD). Values containing spaces are supported. Multiple blocks, duplicate attributes, malformed dates and incomplete blocks are flagged. The declared identity, standard/version and compliance are **not independently verified**, and no expected corporate standard/version or expiry policy is assumed. Confirm the detected source fields with NW against a real export before production reliance.

List sync stores the result, declared standard, person, version, date and source/validation details in unindexed register columns. This is separate from the EU AI Act **reviewer's** attestation.

## SharePoint lists

All four lists are created by **Set up lists & folders** or by `scripts/Provision-NWAgentBuilderLists.ps1`. Both use the same design (`src/webparts/nwAgentBuilder/listSchema.ts`), so the internal column names always match.

### NW Agent Builder Register (one item per agent, matched on Agent ID = *Title ID*)

* **Written by every sync:** status, owner, franchise, publisher, dates (created, modified, last used), usage counts, theme, knowledge sources, connectors, corporate-attestation results, the six governance flags (Dormant, Never used, Generic name, Duplicate name, Missing owner, No knowledge source), issue count, needs action, highest priority, issues, explainability evidence (rule version, failed checks, failed-check count, source summary, evidence text, franchise match status), in latest export, source file.
* **Written once:** First seen.
* **Never written by the sync (people maintain these):** Governance decision, Deployment Jurisdictions, decision/lifecycle fields, human screening/review fields, AI suggestion snapshots, and official EU AI Act assessment/reviewer-attestation fields. The simplified review updates only jurisdiction, decision, official category on acceptance, and reviewer identity/time/attestation. Legacy values are preserved.

### NW Agent Builder Actions (one item per finding = agent × check)

* New findings are created as **Open**, with the recommended action, priority, owner, franchise and publisher type (LOB).
* The list also carries the linked register's governance decision and check indicators, issue count, needs-action flag, and highest priority to support action filtering and review. Those summary values are refreshed on sync; the governance decision itself remains human-owned in the register.
* Each action also stores the explainability rule version and per-check evidence text so every finding can be challenged with deterministic source evidence.
* When a later export shows a finding fixed (or the agent gone), an **Open** or **In progress** action is set to **Resolved – awaiting verification**, with *Fix detected on*.
* If a **Resolved – awaiting verification** or **Closed** finding comes back, it is reopened (**Open**, *Reopened on*). **Accepted risk** is never changed.
* Assigned to, Due date and Notes / evidence are never written by the sync.

### NW Agent Builder Sync History (one item per sync)

Estate KPIs (total, active, never used, dormant, generic, duplicate, missing owner, no knowledge source, needs action, owners, franchises, users, sessions), what changed (agents added / updated / unchanged / no longer in export; actions opened / reopened / resolved), the source file names, a per-franchise breakdown (JSON) and notes. Use it for trend charts (for example in Power BI or a list view).

### NW Agent Release Readiness Checks (one item per saved assessment)

Each saved draft or submission is retained as a separate history item. Checklist evidence is stored per criterion; the item also records the gate result/reasons, release scope, accountable owner, approver, next check date, reviewer and submission status. Submitting does not start an approval workflow or send a notification.

### Sync rules and safeguards

* **Register index budget (v1.1.25 onward):** 17 configured indexes, including Agent name (`Title`), below SharePoint's limit of 20. The six individual governance flags are retained as columns but no longer request indexes; the register's Issues filter uses indexed Issue count instead. Setup and the provisioning script now remove indexes on those six legacy per-check flags automatically if they still exist. Other custom indexes are never removed automatically.
* **Actions index budget (v1.1.26 onward):** 14 configured indexes, down from 20. The same six redundant per-check flag indexes are no longer requested; action filtering uses CheckKey. Setup and the provisioning script now remove those six legacy per-check indexes automatically if they still exist. New corporate-attestation and EU review fields add **no indexes**. History uses 1 configured index and Readiness uses 6. Both provisioners count existing indexed fields (excluding SharePoint's built-in ID) and stop with guidance if required additions would exceed 20; they do not remove unrelated custom indexes.
* Nothing is ever deleted. Agents missing from a new export are marked **In latest export = No**.
* Only changed items are written (each item stores a hash of its sync-owned values), so repeat syncs are fast. Running the sync again after an error is safe.
* Before the first sync on a site, a site owner must click **Set up lists & folders** and wait for **Set-up complete**. This creates any missing register, actions, history and readiness lists/columns and the indexes used by filters. If setup reports a permissions error, ask a site owner to run it; retrying Sync alone cannot create missing lists or columns.
* If list setup previously stopped while adding columns with an OData `__metadata` error, deploy the latest package and run setup again. Setup is resumable: it skips lists and fields already created and continues adding missing ones.
* The in-page register editor writes only human-owned fields. Sync-owned values remain read-only in the editor and are not changed by manual edits.
* When a **local** agent file is used, agents missing from it are not marked as removed and fixed actions are not resolved. This safeguard persists when the shared snapshot is reopened. Folder-based full exports retain normal resolution behaviour.
* SharePoint throttling (429/503) is retried automatically, honouring *Retry-After*.
* The sync uses the signed-in user's own SharePoint permissions. It declares no Microsoft Graph permissions.
* Optional **Only allow syncing on this site URL** setting restricts where the sync can run.

### Automation

* **Manual mode (default, including existing pages without the new setting):** loads only the shared snapshot plus lightweight list-schema/sync-history metadata. No CSV folder scan or automatic list sync runs. Upload datasets, **Save shared report**, then explicitly **Sync to SharePoint lists**.
* **Folder mode (opt-in):** on page open, load the saved snapshot, check source filenames/timestamps and rebuild if exports changed. **Load SharePoint folder data** forces an update. This is not continuous or push refresh.
* **Automatic sync (optional, off by default):** when it's on, the web part syncs by itself when someone who can edit the lists opens the page and the agent export in `AgentExport` is newer than the last synced one. So the routine is: an administrator drops the new export into the folder, and the next editor visit syncs it. One sync runs per new export.
* **Power Automate:** because the results are in standard lists, you can add flows (for example, email the agent owner when an action is opened, or remind on overdue due dates) without changing this web part.
* A fully unattended, scheduled sync (with no one opening the page) would need a server-side job, such as an Azure Function or a PnP PowerShell runbook, that reuses the same rules. It isn't included here.
* The shared `NWAgentBuilderDashboardSnapshot.json` contains the uploaded source CSV text and report generation time, and is parsed in the browser on reopen. It is not a pre-rendered or server-computed report. True server-side/background processing needs separately approved infrastructure. Saved-report and last-successful-sync times are separate; report generation does not imply the register has synced.
* With no snapshot, manual mode prompts for uploads; folder mode generates a first report from folder exports. A site owner should set up folders/lists first. Saving a shared report requires permission to add/replace the snapshot in the configured folder. Viewers need read access to that snapshot, which includes the underlying datasets; apply appropriate site/library permissions.
* The report's duplicate-name analysis uses a per-export lookup table to avoid repeated full-estate scans, which previously made report generation slow on large exports.

## Web part settings

Folder-based loading toggle · Source folder · Only include Agent Builder agents · Dashboard height · Register / Actions / Sync history / Release readiness list names · Sync automatically when a newer folder export is found · Only allow syncing on this site URL.

## Build the package

Use Node.js 22.14.x and npm, then from this folder run:

```powershell
npm install
npm test
npm run build
```

The package is created at `sharepoint/solution/nw-agent-builder-dashboard.sppkg`.

## Deploy

1. Have the NatWest SharePoint administrator review the source, permissions and browser security behaviour.
2. Upload the `.sppkg` to the tenant (or site collection) App Catalog and deploy it. It doesn't request tenant-wide deployment or API permissions.
3. On the target site, add the app, then add the **NatWest Agent Builder Dashboard** web part to a modern page (a single-column, full-width section works best).
4. As a site owner, click **Set up lists & folders** once (or run the provisioning script).
5. Upload the datasets using the toolbar, select **Save shared report**, then **Sync to SharePoint lists**. Alternatively enable folder mode and load folder exports. For existing sites, remove unnecessary legacy per-check indexes if required, never their columns.
6. Publish the page. Viewers need read access to the shared snapshot; report savers need folder write access; list editors/reviewers need corresponding list permissions. Allow pop-ups to use the separate EU AI Act review window.

### Provisioning script (alternative to the in-page set-up)

```powershell
./scripts/Provision-NWAgentBuilderLists.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site> -ClientId <entra-app-id>
```

It also adds the release-readiness list and three views: **Needs action** (register), **Open actions** and **Awaiting verification** (actions).

## How the report runs inside SharePoint

The report HTML is embedded unchanged and loaded into a sandboxed iframe (`allow-scripts allow-forms allow-modals allow-downloads`). At runtime the web part:

* adds the SharePoint page's script nonce to each script so it runs under SharePoint's Content Security Policy,
* replaces the report's inline `onclick` / `onchange` attributes with delegated listeners (inline handlers are blocked under a nonce-based policy),
* injects `assets/nw-sharepoint-bridge.html`, which loads the SharePoint CSVs, hides the upload screen, re-runs the report on refresh without duplicating listeners, and builds the sync payload from the report's own calculations (so the lists always match what is on screen).

Use the web-part toolbar for manual uploads and shared saving. The standalone HTML remains browser-session-only; its uploads do not write SharePoint.

## Updating the report

Replace `src/webparts/nwAgentBuilder/assets/NW-agent-builder-report-generator-Nov-Version.html` with the approved version and rebuild. If you rename the file, update the import at the top of `NwAgentBuilderWebPart.ts`. The bridge relies on these report functions and variables: `csvTextToObjects`, `buildActiveUsersMap`, `buildFranchiseMap`, `buildAgentObjects`, `bootstrapReport`, `refreshReport`, `matchesDataQualityCondition`, `getAllConnectorTags`, `activeUserSummary`, `DATA_QUALITY_CONDITION_LABELS`, `ALL_AGENTS`, `ACTIVE_USERS_DATA`, `FRANCHISE_USED`, `FRANCHISE_FILTER_SELECTION`, `EXTRA`.

## Performance note

Duplicate-name checks cache name counts per immutable dataset rather than rescan the full estate for every agent. The EU AI Act queue loads only summary fields and fetches detailed rationale on Review.

The first sync still writes one register item per agent and one action per finding (four concurrent writes with retry/backoff); at 8,500 agents it can take several minutes. Later syncs write only changed values. Manual snapshots reduce folder reads, not SharePoint throttling or the 5,000-item list-view threshold; indexed filters are not a guarantee that every broad query is threshold-safe. No tenant performance SLA is implied.

For sustained growth, the next architectural step is an NW-approved tenant-controlled background ingestion job (for example Azure Functions) and precomputed report data; list writes should run independently of a user's browser. A tenant-controlled database/API may be needed for larger action/history workloads. These infrastructure changes are **not** included in this package.

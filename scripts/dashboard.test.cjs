'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const ts = require('typescript');

const root = path.join(__dirname, '..');
const source = path.join(root, 'src', 'webparts', 'nwAgentBuilder');
function loadTs(name, dependencies = {}) {
  const module = { exports: {} };
  const compiled = ts.transpileModule(fs.readFileSync(path.join(source, name), 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2020 }
  }).outputText;
  const context = {
    module, exports: module.exports, console, Blob, URLSearchParams, TextDecoder, Uint8Array,
    setTimeout, clearTimeout, window: {},
    require: id => {
      if (Object.prototype.hasOwnProperty.call(dependencies, id)) return dependencies[id];
      throw new Error('Unexpected dependency: ' + id);
    }
  };
  vm.runInNewContext(compiled, context, { filename: name });
  return module.exports;
}
const schema = loadTs('listSchema.ts');
const WebPart = loadTs('NwAgentBuilderWebPart.ts', {
  '@microsoft/sp-core-library': { Version: {} },
  '@microsoft/sp-http': {},
  '@microsoft/sp-property-pane': {},
  '@microsoft/sp-webpart-base': { BaseClientSideWebPart: class {} },
  './generated/embeddedHtml': { REPORT_HTML: '', BRIDGE_HTML: '' },
  './listSchema': schema
}).default;

function app() {
  const instance = new WebPart();
  instance.properties = {};
  instance.domElement = { querySelector: () => undefined };
  instance.context = { pageContext: {
    user: { email: 'reviewer@example.test', loginName: 'reviewer@example.test' },
    web: { absoluteUrl: 'https://tenant.example.test/sites/inventory', serverRelativeUrl: '/sites/inventory' }
  }};
  instance.setButtonsDisabled = () => {};
  instance.setStatus = message => { instance.message = message; };
  return instance;
}

for (const file of [
  path.join(source, 'assets', 'NW-agent-builder-report-generator-Nov-Version.html'),
  path.join(root, '..', 'agent-builder-report-powerbi-aligned.html')
]) {
  const html = fs.readFileSync(file, 'utf8');
  const parser = {};
  vm.createContext(parser);
  vm.runInContext(html.slice(html.indexOf('function corporateAttestationSources('), html.indexOf('function buildAgentObjects(')), parser);
  test(path.basename(file) + ': governance checks in the report exclude corporate attestation', () => {
    const output = { innerHTML: '' };
    const renderer = {
      document: { getElementById: () => output },
      num: String,
      pct: () => '0%'
    };
    vm.runInNewContext(html.slice(html.indexOf('function renderDataQualityTop('), html.indexOf('function renderFranchiseDataQuality(')) +
      '\nrenderDataQualityTop({ dormant: 1 });', renderer);
    assert.match(output.innerHTML, /Dormant agents/);
    assert.doesNotMatch(output.innerHTML, /attestation/i);
  });
  test(path.basename(file) + ': attestation detection and incomplete-source handling', () => {
    const block = '[CORPORATE_ATTESTATION] standard=Corporate Copilot Agent Terms and Conditions compliance_status=attested attested_by=Dan Smith standard_version=3.0 attestation_date=2026-11-17 [/CORPORATE_ATTESTATION]';
    const rows = [{ 'Unknown export field': block }, { 'Unknown export field': 'Ordinary agent text' }];
    const headers = parser.corporateAttestationSources(rows);
    const result = parser.parseCorporateAttestation(rows[0], headers);
    assert.equal(result.status, 'Declared attestation');
    assert.equal(result.attestedBy, 'Dan Smith');
    assert.equal(result.standard, 'Corporate Copilot Agent Terms and Conditions');
    assert.equal(parser.parseCorporateAttestation(rows[1], headers).status, 'Missing');
    assert.equal(parser.parseCorporateAttestation({ Name: 'Example' }, []).status, 'Unable to assess');
    assert.equal(parser.parseCorporateAttestation({ Description: '' }, ['Description']).status, 'Unable to assess');
    for (const invalid of [
      block.replace('2026-11-17', '2026-02-30'),
      block.replace('compliance_status=attested', 'compliance_status=pending'),
      block.replace('[/CORPORATE_ATTESTATION]', ''),
      block + block,
      block.replace('standard_version=3.0', 'standard_version=3.0 standard_version=4.0')
    ]) assert.equal(parser.parseCorporateAttestation({ Description: invalid }, ['Description']).status, 'Incomplete / invalid');
    const estate = Array.from({ length: 8500 }, (_, i) => ({ Description: i % 2 ? block : 'No declaration' }));
    const fields = parser.corporateAttestationSources(estate);
    assert.equal(estate.map(row => parser.parseCorporateAttestation(row, fields)).filter(row => row.status === 'Declared attestation').length, 4250);
  });
  test(path.basename(file) + ': CEO-1 mapping is required', () => {
    const mapping = {};
    vm.createContext(mapping);
    vm.runInContext(html.slice(html.indexOf('function splitFranchiseValue('), html.indexOf('function parseDate(')), mapping);
    assert.equal(mapping.buildFranchiseMap([{ UserPrincipalName: 'owner@example.test', 'CEO-1': 'Legacy' }])['owner@example.test'].franchise, 'Legacy');
    assert.throws(
      () => mapping.buildFranchiseMap([{ UserPrincipalName: 'owner@example.test', 'CEO-3': 'Retail (Person)' }]),
      /CEO-1/
    );
  });
  test(path.basename(file) + ': 8,500 duplicate checks use a linear lookup and preserve name normalisation', () => {
    const duplicates = {};
    vm.createContext(duplicates);
    vm.runInContext(html.match(/function powerBINameKey\(name\) \{[^\n]+/)[0], duplicates);
    vm.runInContext(html.slice(html.indexOf('const GENERIC_AGENT_NAMES'), html.indexOf('function isGenericNamed(')), duplicates);
    let reads = 0;
    const agents = Array.from({ length: 8500 }, (_, i) => ({
      get name() { reads++; return i === 0 ? 'Shared  name' : i === 1 ? 'shared name' : 'Agent ' + i; }
    }));
    assert.equal(agents.filter(agent => duplicates.isDuplicateNamedWithin(agent, agents)).length, 2);
    assert.ok(reads <= agents.length * 3, 'Duplicate detection must not repeatedly scan the full estate');
    assert.equal(duplicates.isDuplicateNamedWithin(agents[0], [agents[0]]), false);
  });
}

test('manual startup loads a saved snapshot without checking CSV folders', async () => {
  const instance = app();
  let foldersRead = false;
  instance.loadLastSuccessfulSync = async () => {};
  instance.loadDashboardSnapshot = async () => true;
  instance.refreshIfExportsChanged = async () => { foldersRead = true; };
  await instance.initializeDashboard();
  assert.equal(foldersRead, false);
  instance.properties.folderLoading = true;
  await instance.initializeDashboard();
  assert.equal(foldersRead, true);
  instance.properties.folderLoading = false;
  instance.loadDashboardSnapshot = async () => false;
  instance.refreshData = async () => { throw new Error('Manual mode must not read CSV folders'); };
  instance.postToFrame = async () => ({});
  await instance.initializeDashboard();
  assert.match(instance.message, /Upload the datasets/);
});

test('shared snapshot preserves manual-upload safety and the report filter on reopen', async () => {
  const writer = app();
  writer.sources = { agents: { kind: 'agents', name: 'agents.csv (local)', text: 'Name,Title ID\nExample,A1', version: 'local|agents.csv|123', modifiedAt: '2026-11-17T10:00:00Z' } };
  writer.reportGeneratedAt = '2026-11-18T10:00:00Z';
  writer.reportFilterOverride = false;
  writer.agentSourceOverridden = true;
  let saved;
  writer.spPost = async (_url, request) => {
    saved = await request.body.text();
    return { ok: true };
  };
  await writer.saveDashboardSnapshot();
  assert.equal(JSON.parse(saved).agentBuilderOnly, false);
  const reader = app();
  reader.spGet = async () => ({ ok: true, arrayBuffer: async () => new TextEncoder().encode(saved).buffer });
  reader.sendSourcesToFrame = async () => ({ agents: 1 });
  await reader.loadDashboardSnapshot();
  assert.equal(reader.agentSourceOverridden, true);
  assert.equal(reader.sources.agents.text, writer.sources.agents.text);
  assert.equal(reader.reportFilterOverride, false);
  assert.equal(reader.savedReportGeneratedAt, writer.reportGeneratedAt);
  assert.ok(Number.isFinite(Date.parse(reader.reportSavedAt)));
});

function reviewApp() {
  const instance = app();
  const controls = {
    '#nwAiActReviewerAttestation': { checked: false },
    '#nwAiActJurisdictions': { value: 'EU/EEA' },
    '#nwAiActOfficialCategory': { value: 'High-risk' },
    '#nwAiActSuggestedCategory': { value: 'Minimal or no risk' }
  };
  instance.domElement.querySelector = selector => controls[selector];
  instance.selectedAiActRecord = { AgentId: 'A1', Agent: 'Example' };
  instance.selectedAiActList = {};
  instance.selectedAiActItemId = 9;
  instance.getAiSuggestionStatus = () => 'Suggested – awaiting review';
  instance.renderAiActQueue = () => {};
  instance.setFeatureModalStatus = () => {};
  instance.showAiActLastReview = () => {};
  return { instance, controls };
}
test('review requires attestation and saves the official selection, reviewer and timestamp', async () => {
  const { instance, controls } = reviewApp();
  let saved;
  instance.saveItem = async (_list, values, id) => { saved = { values, id }; };
  await assert.rejects(instance.saveAiActReviewDecision(true), /attestation/);
  assert.equal(saved, undefined);
  controls['#nwAiActReviewerAttestation'].checked = true;
  await instance.saveAiActReviewDecision(true);
  assert.equal(saved.id, 9);
  assert.equal(saved.values.EUAIActCategory, 'High-risk');
  assert.equal(saved.values.EUAIActReviewerAttested, true);
  assert.equal(saved.values.EUAIActReviewedBy, 'reviewer@example.test');
  assert.ok(Number.isFinite(Date.parse(saved.values.EUAIActReviewedOn)));
  assert.equal(saved.values.EUAIActCategoryConfirmedBy, 'reviewer@example.test');
  assert.ok(Number.isFinite(Date.parse(saved.values.EUAIActCategoryConfirmedOn)));
  assert.equal('EUAIActRationale' in saved.values, false);
});
test('reject records reviewer attestation without overwriting official assessment or hidden fields', async () => {
  const { instance, controls } = reviewApp();
  controls['#nwAiActReviewerAttestation'].checked = true;
  let saved;
  instance.saveItem = async (_list, values) => { saved = values; };
  await instance.saveAiActReviewDecision(false);
  assert.equal(saved.AISuggestionStatus, 'Rejected');
  assert.equal(saved.EUAIActReviewDecision, 'Rejected suggestion');
  assert.equal(saved.EUAIActReviewedBy, 'reviewer@example.test');
  assert.equal('EUAIActCategoryConfirmedBy' in saved, false);
  assert.equal('EUAIActCategoryConfirmedOn' in saved, false);
  for (const field of ['EUAIActCategory', 'EUAIActRationale', 'BusinessPurpose', 'AffectedPeople', 'HumanReviewRationale', 'PotentialArticle5Cue']) {
    assert.equal(field in saved, false);
  }
});
test('stale suggestions cannot be accepted', async () => {
  const { instance, controls } = reviewApp();
  controls['#nwAiActReviewerAttestation'].checked = true;
  instance.getAiSuggestionStatus = () => 'Re-suggest needed';
  await assert.rejects(instance.saveAiActReviewDecision(true), /current suggestion/);
});
test('Review loads by escaped Agent ID, not numeric item ID, and avoids unexpanded Person fields', async () => {
  const instance = app();
  instance.aiActRecords = [{ AgentId: "Agent'9", Agent: 'Example' }];
  instance.aiActReviewWindow = { closed: false };
  instance.setFeatureModalStatus = () => {};
  const fields = {};
  schema.REGISTER_LIST_SPEC.columns.forEach(column => { fields[column.name] = { entityName: column.name }; });
  instance.resolveList = async () => ({ title: 'Register', fields });
  let url;
  const item = { Id: 9, AgentId: "Agent'9", AISuggestionStatus: 'Suggested – awaiting review' };
  instance.spGet = async request => { url = request; return { ok: true, json: async () => ({ value: [item] }) }; };
  instance.populateAiActForm = () => {};
  await instance.loadAiActAgent(0);
  const params = new URL(url).searchParams;
  assert.equal(params.get('$filter'), "AgentId eq 'Agent''9'");
  assert.equal(params.get('$top'), '2');
  assert.doesNotMatch(params.get('$select'), /(?:^|,)(?:ScreenedBy|HumanReviewer)(?:,|$)/);
  assert.equal(instance.selectedAiActItemId, 9);
});
test('rules provide category explanations and both policy sources without auto-classifying unknown metadata', () => {
  const instance = app();
  const suggestion = instance.aiSuggestionForRecord({ AgentId: 'A1', Agent: 'Example' });
  assert.equal(suggestion.category, 'Not enough information');
  assert.match(suggestion.rationale, /Article 5/);
  assert.match(suggestion.rationale, /Article 6/);
  assert.match(suggestion.rationale, /Article 50/);
  assert.match(suggestion.rationale, /eur-lex\.europa\.eu/);
  assert.match(suggestion.rationale, /www\.gov\.uk/);
  assert.match(suggestion.rationale, /not a UK AI Act/);
});
test('bridge persists corporate declarations without invalid date writes', () => {
  const bridge = fs.readFileSync(path.join(source, 'assets', 'nw-sharepoint-bridge.html'), 'utf8');
  const context = {
    ALL_AGENTS: [{
      titleId: 'A1', name: 'Example', owner: 'owner@example.test', connectors: [],
      corporateAttestation: { status: 'Incomplete / invalid', standard: 'Terms', attestedBy: 'Person', version: '3', date: '2026-02-30', source: 'Description', complianceStatus: 'attested', detail: 'Invalid date' }
    }],
    currentSources: { agents: 'agents.csv' }, platformNote: '', FRANCHISE_USED: false,
    matchesDataQualityCondition: () => false, getAllConnectorTags: () => [],
    powerBINameKey: name => name.trim().replace(/ +/g, ' ').toLowerCase(),
    iso: value => value ? value.toISOString() : null, DATA_QUALITY_CONDITION_LABELS: {}
  };
  vm.createContext(context);
  vm.runInContext(bridge.slice(bridge.indexOf('var CHECKS ='), bridge.indexOf('/* ---------- 4.')), context);
  const payload = context.buildPayload();
  assert.equal(payload.records[0].CorporateAttestationStatus, 'Incomplete / invalid');
  assert.equal(payload.records[0].CorporateAttestationDate, null);
  assert.match(payload.records[0].CorporateAttestationDetails, /Description/);
  context.ALL_AGENTS[0].corporateAttestation.date = '2026-11-17';
  assert.equal(context.buildPayload().records[0].CorporateAttestationDate, '2026-11-17T00:00:00Z');
});
test('list index budgets stay below 20 and setup checks existing custom indexes before writing', async () => {
  for (const spec of schema.LIST_SPECS) {
    const count = spec.columns.filter(column => column.indexed).length + (spec.key === 'register' ? 1 : 0);
    assert.ok(count <= 20, spec.key + ': ' + count);
  }
  assert.equal(schema.ACTIONS_LIST_SPEC.columns.filter(column => column.indexed).length, 14);
  const instance = app();
  const fields = { Title: { indexed: true } };
  schema.REGISTER_LIST_SPEC.columns.forEach(column => { fields[column.name] = { indexed: column.indexed }; });
  fields.AgentId.indexed = false;
  instance.resolveList = async () => ({
    fields, missing: [], indexedFieldNames: Array.from({ length: 20 }, (_, i) => 'Custom' + i)
  });
  instance.spPost = async () => { throw new Error('Must stop before an index write'); };
  await instance.setUpLists();
  assert.match(instance.message, /exceeding SharePoint's limit of 20/);
});

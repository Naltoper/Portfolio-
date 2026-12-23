/**
 * Runs the real Apps Script files against an in-memory workbook.
 * Nothing here is copied into Google: the project to paste is apps-script/ only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';
import { BUDGET_LINE_TYPES, FOOTPRINT_LISTS, readAirbusFootprintTab, readAirbusFaqTab, buildAirbusWorkbook, buildWorkbook, readAirbusBudgetTab, buildShiftedTopicWorkbook, createRuntime, readAirbusStructure, SAMPLE_PROJECTS, validationList } from './gas-runtime.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const appDir = path.join(root, 'apps-script');
const filesOnDisk = fs.readdirSync(appDir).sort();

let passed = 0;

function check(name, fn) {
  try {
    fn();
    passed += 1;
    console.log('  ok  ' + name);
  } catch (err) {
    console.error('  FAIL  ' + name);
    console.error(err && err.stack ? err.stack : err);
    process.exitCode = 1;
  }
}

function must(result, label) {
  if (!result || result.ok !== true) {
    throw new Error(label + ' failed: ' + (result && result.error ? result.error : 'no result'));
  }
  return result.data;
}

function column(schema, label) {
  const found = schema.find(col => col.label === label);
  assert.ok(found, 'Column not found: ' + label);
  return found;
}

function sheetCell(master, sheetName, row, col) {
  const sheet = master.sheets.find(item => item.name === sheetName);
  assert.ok(sheet, 'Sheet not found: ' + sheetName);
  const line = sheet.cells[row - 1] || [];
  return line[col - 1] || { v: '', f: '', dv: null };
}

function loadApp(workbook) {
  const files = {
    Index: fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8'),
    Styles: fs.readFileSync(path.join(appDir, 'Styles.html'), 'utf8')
  };
  const code = fs.readFileSync(path.join(appDir, 'Code.gs'), 'utf8');
  const runtime = createRuntime(files, {
    workbook,
    console: {
      log() {},
      info() {},
      warn() {},
      error() {}
    }
  });
  const context = vm.createContext(runtime.sandbox);
  vm.runInContext(code + `
this.__app = {
  doGet: doGet,
  include: include,
  onEdit: onEdit,
  warmPortfolioCache: warmPortfolioCache,
  apiBootstrap: apiBootstrap,
  apiLoadMoreRows: apiLoadMoreRows,
  apiSyncLiveState: apiSyncLiveState,
  apiSetDemoScope: apiSetDemoScope,
  apiGetTabData: apiGetTabData,
  apiSaveProject: apiSaveProject,
  apiAdminMilestoneAction: apiAdminMilestoneAction,
  apiAdminUsersAction: apiAdminUsersAction,
  apiSetCategoryAccess: apiSetCategoryAccess,
  apiSearchPeople: apiSearchPeople,
  apiGetBudgetLines: apiGetBudgetLines,
  apiSaveBudgetLines: apiSaveBudgetLines,
  apiGetFootprintLines: apiGetFootprintLines,
  apiSaveFootprintLines: apiSaveFootprintLines,
  apiGetFaq: apiGetFaq,
  apiFaqAction: apiFaqAction
};
`, context, { filename: 'Code.gs' });
  return { app: runtime.sandbox.__app, state: runtime.state, master: runtime.master, sandbox: runtime.sandbox };
}

console.log('Apps Script files');

check('the paste folder contains exactly the four Apps Script files', () => {
  assert.deepEqual(filesOnDisk, ['Code.gs', 'Index.html', 'Styles.html', 'appsscript.json']);
});

check('appsscript.json enables the V8 runtime, Sheets and People', () => {
  const manifest = JSON.parse(fs.readFileSync(path.join(appDir, 'appsscript.json'), 'utf8'));
  assert.equal(manifest.runtimeVersion, 'V8');
  assert.equal(manifest.timeZone, 'Europe/Paris');
  const services = manifest.dependencies.enabledAdvancedServices.map(item => item.userSymbol).sort();
  assert.deepEqual(services, ['People', 'Sheets']);
});

check('Index.html pulls Styles in, and both client scripts parse', () => {
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  assert.match(html, /schemaOptionsForRole\(payload, 'FORUM'\)/);
  assert.match(html, /schemaOptionsForRole\(payload, 'STATUS'\)/);
  assert.match(html, /schemaOptionsForRole\(payload, 'FUNDING_L1'\)/);
  assert.match(html, /schemaOptionsForRole\(STATE\.tabCache\[STATE\.activeTabId\], 'FUNDING_L2'\)/);
  assert.match(html, /yearSubcategoryLabel/);
  assert.match(html, /is-admin-locked/);
  assert.match(html, /Click to manage/);
  const authStateFn = html.match(/function applyNewAuthState\(res\) \{[\s\S]*?\n    \}/);
  assert.ok(authStateFn);
  assert.match(authStateFn[0], /renderMilestoneTabs\(\)/);
  assert.match(html, /function loadRemainingRows/);
  const applyDemo = html.match(/async function applyDemoScope\(\) \{[\s\S]*?\n    \}/);
  assert.ok(applyDemo);
  assert.match(applyDemo[0], /active: true/);
  assert.match(applyDemo[0], /role: role/);
  assert.equal(applyDemo[0].includes('RESET'), false);
  assert.match(html, /apiLoadMoreRows/);
  const refreshFn = html.match(/async function refreshCurrentTab\(\) \{[\s\S]*?\n    \}/);
  assert.ok(refreshFn);
  assert.equal(refreshFn[0].includes('setBusy'), false);
  assert.equal(refreshFn[0].includes('Data synchronized'), false, 'the panel says Done, no extra message');
  assert.match(refreshFn[0], /runInitialLiveSync\(\)/);
  assert.match(refreshFn[0], /loadRemainingRows\(\)/);
  assert.match(html, /is-year-line/);
  const yearLabel = html.match(/function yearSubcategoryLabel\(title\) \{[\s\S]*?\n    \}/);
  assert.ok(yearLabel);
  const yearSubcategoryLabel = new Function('title', yearLabel[0] + '\nreturn yearSubcategoryLabel(title);');
  assert.equal(yearSubcategoryLabel('2026'), '2026');
  assert.equal(yearSubcategoryLabel('2 026'), '2026');
  assert.equal(yearSubcategoryLabel('2\u202F027'), '2027');
  assert.equal(yearSubcategoryLabel('2\u00A0026'), '2026');
  assert.equal(yearSubcategoryLabel('Forum'), '');
  assert.equal(yearSubcategoryLabel('Opex 2026'), '');
  assert.match(html, /function findNextGridTarget/);
  const shell = html.slice(html.indexOf('function renderModalFieldShell'), html.indexOf('function populateModalFieldValues'));
  assert.match(shell, /data-locked="1"/);
  assert.match(shell, /class="f-plain/);
  assert.equal(shell.includes("' disabled'"), false);
  assert.match(shell, /fx Sheet Formula/);
  assert.match(shell, /Key ID/);
  const lockedDisplay = html.match(/function modalLockedDisplay\(col, val\) \{[\s\S]*?\n    \}/);
  assert.ok(lockedDisplay);
  const modalLockedDisplay = new Function('col', 'val', lockedDisplay[0] + '\nreturn modalLockedDisplay(col, val);');
  assert.equal(modalLockedDisplay({ type: 'number' }, 0), '0');
  assert.equal(modalLockedDisplay({ type: 'number' }, ''), '—');
  assert.equal(modalLockedDisplay({ type: 'text' }, 'ES-0002'), 'ES-0002');
  assert.equal(modalLockedDisplay({ type: 'checkbox' }, 'Yes'), 'Yes');
  assert.equal(modalLockedDisplay({ type: 'checkbox' }, ''), 'No');
  assert.match(html, /function modalControlWritable/);
  assert.match(html, /getAttribute\('data-locked'\) !== '1'/);
  assert.match(html, /id="btnGridEdit"/);
  assert.match(html, /id="btnGridSave"/);
  assert.match(html, /function saveGridEdits/);
  assert.match(html, /function canUserEditCategory/);
  assert.match(html, /id="admTabCategories"/);
  assert.match(html, /function renderAmountEditors/);
  assert.equal(html.includes('enqueueGridSave'), false);
  const nextGrid = html.match(/function findNextGridTarget\(cells, r, c, dRow, dCol\) \{[\s\S]*?\n    \}/);
  const yearMetric = html.match(/function yearMetricColumns\(finColsByYear, year, metricMode\) \{[\s\S]*?\n    \}/);
  const yearCols = html.match(/function editableYearColumn\(finColsByYear, year, metricMode\) \{[\s\S]*?\n    \}/);
  assert.ok(nextGrid);
  assert.ok(yearMetric);
  assert.ok(yearCols);
  const findNextGridTarget = new Function('cells', 'r', 'c', 'dRow', 'dCol', nextGrid[0] + '\nreturn findNextGridTarget(cells, r, c, dRow, dCol);');
  const cells = [{ r: 0, c: 0 }, { r: 0, c: 1 }, { r: 1, c: 0 }, { r: 2, c: 1 }];
  assert.equal(findNextGridTarget(cells, 0, 0, 1, 0).r, 1);
  assert.equal(findNextGridTarget(cells, 0, 1, 1, 0).r, 2);
  assert.equal(findNextGridTarget(cells, 0, 0, 0, 1).c, 1);
  assert.equal(findNextGridTarget(cells, 0, 1, 0, 1).r, 1);
  assert.match(html, /function syncGridEditWindow\(/);
  assert.match(html, /GRID_EDIT_BUFFER_PX = 400/);
  assert.match(html, /GRID_EDIT_BUFFER_ROWS = 8/);
  assert.match(html, /is-grid-idle/);
  assert.match(html, /projectRowMarkup\(item, i, false,/);
  assert.match(html, /requestAnimationFrame\(flushGridEditWindowScroll\)/);
  const toggleSortFn = html.match(/function toggleSort\(sortKey\) \{[\s\S]*?\n    \}/);
  assert.ok(toggleSortFn, 'toggleSort parses');
  assert.equal(toggleSortFn[0].includes('applyFiltersAndRender'), false);
  assert.match(toggleSortFn[0], /syncGridEditWindow\(/);
  assert.match(toggleSortFn[0], /appendChild/);
  const editableYearColumn = new Function('finColsByYear', 'year', 'metricMode', yearMetric[0] + '\n' + yearCols[0] + '\nreturn editableYearColumn(finColsByYear, year, metricMode);');
  const one = { idx: 4, finMetric: 'OPEX' };
  const two = { idx: 5, finMetric: 'CAPEX_SDP' };
  assert.equal(editableYearColumn({ 2026: [one] }, 2026, 'OPEX').idx, 4);
  assert.equal(editableYearColumn({ 2026: [one, two] }, 2026, 'TOTAL_BUDGET'), null);
  assert.equal(editableYearColumn({ 2026: [one] }, 2026, 'TOTAL_BUDGET').idx, 4);
  const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
  assert.equal(scripts.length, 2);
  for (const script of scripts) {
    new Function(script[1]);
  }
});

check('Styles.html is a single stylesheet with balanced braces', () => {
  const css = fs.readFileSync(path.join(appDir, 'Styles.html'), 'utf8');
  assert.ok(css.includes('--brand-green'));
  assert.equal((css.match(/\{/g) || []).length, (css.match(/\}/g) || []).length);
  assert.ok(css.trim().endsWith('</style>'));
  assert.match(css, /left:\s*196px/);
  assert.match(css, /width:\s*124px/);
  assert.match(css, /width:\s*72px/);
  assert.match(css, /\.fields-grid\.is-year-line/);
  assert.match(css, /\.m-tab\.is-locked\.is-admin-locked \{ cursor: pointer/);
  assert.match(css, /\.chip-type-ops/);
  assert.match(css, /\.f-plain \{[^}]*background:\s*transparent/);
  assert.match(css, /\.f-plain \{[^}]*border:\s*0/);
  assert.match(css, /\.f-plain \{[^}]*color:\s*var\(--text-primary\)/);
  assert.match(css, /\.f-plain\.is-num \{[^}]*text-align:\s*right/);
  assert.match(css, /\.chip-type-alt-4/);
});

check('topic roles do not fall back to a column number, and technical ids stay', () => {
  const code = fs.readFileSync(path.join(appDir, 'Code.gs'), 'utf8');
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  assert.equal(code.includes('V5_'), false);
  assert.match(code, /const CACHE_VERSION = 'V\d+';/);
  assert.equal(/'[A-Z_]+_V\d+_' \+/.test(code.replace("'PROP_SCHEMA_V6_' +", '')), false, 'every cache name uses CACHE_VERSION');
  assert.equal(code.includes('|| schema[0]'), false);
  assert.equal(code.includes('|| schema[1]'), false);
  assert.equal(html.includes('|| schema[1]'), false);
  assert.equal(html.includes("/^project name$/i"), false);
  assert.match(code, /id:\s*'PROJECTS'/);
  assert.match(code, /label:\s*'Topics'/);
  assert.match(code, /Call For Proj\./);
  assert.match(html, /id="projectsTable"/);
  assert.match(html, /id="projectOverlay"/);
  assert.match(html, /openProjectRowModal/);
  assert.match(html, /apiSaveProject/);
  assert.match(html, /filterType/);
  assert.match(html, /function getTopicTypeVisual/);
  assert.match(html, /S&S Topics Portfolio/);
  assert.equal(html.includes('k€ View: Actuals'), false);
  assert.equal(html.includes('k€ View: Commitments'), false);
  assert.match(html, /function currentCalendarYear\(\)/);
  assert.match(html, /toggleSort\(\\'ACTUALS\\'\)/);
  assert.match(html, /toggleSort\(\\'COMMITMENTS\\'\)/);
  const badgeSrc = html.slice(html.indexOf('function renderScoreBadge'), html.indexOf('function isColFormulaForModal'));
  const renderScoreBadge = new Function(`
    function escHtml(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
    function escAttr(s) { return escHtml(s); }
    ${badgeSrc}
    return renderScoreBadge;
  `)();
  const visible = (chip) => (chip.match(/>([^<]*)<\/span>$/) || [])[1];
  const absolute = renderScoreBadge('1 Absolute Priority', 80);
  const high = renderScoreBadge('2 High', 40);
  const medium = renderScoreBadge('3 Medium Priority', 10);
  assert.match(absolute, /chip-red/);
  assert.equal(visible(absolute), '80/100');
  assert.match(absolute, /title="1 Absolute Priority · 80\/100"/);
  assert.match(high, /chip-green/);
  assert.equal(visible(high), '40/100');
  assert.match(medium, /chip-amber/);
  assert.equal(visible(medium), '10/100');
});

console.log('Local workbook, same Code.gs');

const full = loadApp(buildWorkbook({ withSystemSheets: true, projects: SAMPLE_PROJECTS }));
const { app, state, master, sandbox } = full;

check('doGet inlines Styles and serves the portfolio page', () => {
  const page = app.doGet().getContent();
  assert.match(page, /S&amp;S Topics Portfolio/);
  assert.match(page, /--brand-green:\s*#146C2E/);
  assert.equal(page.includes("<?!="), false);
  assert.match(app.include('Styles'), /<style>/);
});

let boot;
let schema;
let headerSig;

check('bootstrap reads the stand-in sheet through the Sheets API path', () => {
  boot = must(app.apiBootstrap(), 'bootstrap');
  assert.equal(boot.isLiveSynced, true);
  assert.equal(boot.user.role, 'ADMIN');
  assert.equal(boot.user.isAdmin, true);
  assert.equal(boot.realUser.email, 'admin.deploy@airbus.com');
  assert.equal(boot.initialTab.rows.length, 3);
  assert.equal(boot.milestones.length, 7);
  assert.equal(boot.milestones[0].id, 'PROJECTS');
  assert.equal(boot.milestones[0].label, 'Topics');
  assert.equal(
    boot.milestones.map(item => item.id).join(','),
    'PROJECTS,REQUEST,OP,FC1,FC2,FC3,LANDING'
  );
  const requestTab = boot.milestones.find(item => item.id === 'REQUEST');
  assert.equal(requestTab.label, 'request');
  assert.equal(requestTab.order, 0);
  assert.equal(requestTab.status, 'LOCKED');
  assert.equal(boot.milestones[boot.milestones.findIndex(item => item.id === 'REQUEST') + 1].id, 'OP');
  assert.equal(boot.appInfo.mainSheetName, 'S&S Projects Database');
  assert.ok(boot.initialTab.missingRoles.includes('TOPIC_TYPE'));
  assert.equal(boot.milestones.find(item => item.id === 'FC1').status, 'LOCKED');
  schema = boot.initialTab.schema;
  headerSig = boot.initialTab.headerSig;
  const name = column(schema, 'Project Name');
  const owner = column(schema, 'Dpt Owner 3D');
  const status = column(schema, 'Status');
  const active = column(schema, 'Active');
  const opex = column(schema, 'Opex 2026');
  const rollup = column(schema, 'Opex rollup 2026');
  const description = column(schema, 'Description');
  assert.equal(owner.is3DigitKey, true);
  assert.equal(schema[0].isPrimaryKey, true);
  assert.equal(schema[0].role, 'ID');
  assert.equal(name.role, 'NAME');
  assert.equal(owner.role, 'OWNER_3D');
  assert.equal(status.type, 'select');
  assert.deepEqual(status.options, ['Draft', 'Go', 'Hold']);
  assert.equal(active.type, 'checkbox');
  assert.equal(opex.type, 'number');
  assert.equal(opex.finYear, 2026);
  assert.equal(opex.finMetric, 'OPEX');
  assert.equal(description.type, 'textarea');
  assert.equal(rollup.isTemplateFormula, true);
  assert.ok(boot.initialTab.categories.some(cat => cat.title === 'PROJECT BASICS'));
  assert.ok(boot.initialTab.categories.some(cat => cat.title === 'BUDGET'));
  assert.ok(boot.initialTab.distinct3Digits.includes('ESA'));
  assert.equal(name.label, 'Project Name');
});

check('a second open is served from cache', () => {
  const again = must(app.apiBootstrap(), 'warm bootstrap');
  assert.equal(again.isLiveSynced, false);
  assert.equal(again.initialTab._fromCache, true);
  assert.equal(again.initialTab.rows.length, 3);
});

check('a cold open paints the first 10 topics, then pages in the rest', () => {
  const projects = [];
  for (let i = 1; i <= 25; i++) {
    projects.push([
      'ES-' + String(i).padStart(4, '0'),
      'Topic ' + i,
      'ESA',
      'ESA',
      'Desc ' + i,
      '2026-01-15',
      false,
      'Draft',
      i
    ]);
  }
  const many = loadApp(buildWorkbook({ withSystemSheets: true, projects }));
  const first = must(many.app.apiBootstrap(), 'preview boot');
  assert.equal(first.isLiveSynced, false);
  assert.equal(first.initialTab.rowsComplete, false);
  assert.equal(first.initialTab.rows.length, 10);
  assert.equal(first.initialTab.rows[0]._id, 'ES-0001');
  assert.equal(first.initialTab.rows[9]._id, 'ES-0010');
  assert.equal(column(first.initialTab.schema, 'Opex rollup 2026').isTemplateFormula, true);
  const mid = must(many.app.apiBootstrap(), 'partial cache');
  assert.equal(mid.initialTab._fromCache, true);
  assert.equal(mid.initialTab.rowsComplete, false);
  assert.equal(mid.initialTab.rows.length, 10);
  const page = must(many.app.apiLoadMoreRows({
    startRow: first.initialTab.nextSheetRow,
    lastSheetRow: first.initialTab.lastSheetRow,
    headerSig: first.initialTab.headerSig
  }), 'rest');
  assert.equal(page.rowsComplete, true);
  assert.equal(first.initialTab.rows.length + page.rows.length, 25);
  const warm = must(many.app.apiBootstrap(), 'warm after pages');
  assert.equal(warm.initialTab._fromCache, true);
  assert.equal(warm.initialTab.rows.length, 25);
  assert.equal(warm.initialTab.rowsComplete, true);
  assert.equal(warm.initialTab.rows[24]._id, 'ES-0025');
});

check('an update writes only the changed cells and keeps formulas', () => {
  const name = column(schema, 'Project Name');
  const opex = column(schema, 'Opex 2026');
  const active = column(schema, 'Active');
  const date = column(schema, 'Start Date');
  const row = boot.initialTab.rows.find(item => item._id === 'ES-0002');
  const saved = must(app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    rowHint: row._row,
    expectedHeaderSig: headerSig,
    baseValuesByKey: {
      [name.key]: row.v[name.idx],
      [opex.key]: row.v[opex.idx],
      [active.key]: row.v[active.idx],
      [date.key]: row.v[date.idx]
    },
    valuesByKey: {
      [name.key]: 'Avionics bay',
      [opex.key]: '1 200,5',
      [active.key]: 'Yes',
      [date.key]: '2026-05-01'
    }
  }), 'update');
  assert.match(saved.message, /ES-0002/);
  assert.equal(saved.projectRow.v[name.idx], 'Avionics bay');
  assert.equal(saved.projectRow.v[opex.idx], 1200.5);
  assert.equal(saved.projectRow.v[active.idx], true);
  assert.equal(saved.projectRow.v[date.idx], '2026-05-01');
  assert.equal(saved.projectRow.v[column(schema, 'Description').idx], 'Cockpit suite');
  assert.equal(sheetCell(master, 'S&S Projects Database', row._row, 10).f, '=I' + row._row);
});

check('text that starts with = is stored as text and an existing formula stays a formula', () => {
  const name = column(schema, 'Project Name');
  const description = column(schema, 'Description');
  const rollup = column(schema, 'Opex rollup 2026');
  const row = boot.initialTab.rows.find(item => item._id === 'ES-0001');
  const literal = '=IMPORTRANGE("elsewhere","A1")';
  const saved = must(app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0001',
    rowHint: row._row,
    expectedHeaderSig: headerSig,
    baseValuesByKey: {
      [name.key]: row.v[name.idx],
      [description.key]: row.v[description.idx]
    },
    valuesByKey: {
      [name.key]: literal,
      [description.key]: '+33 1 23 45 67 89'
    }
  }), 'literal save');
  const nameCell = sheetCell(master, 'S&S Projects Database', row._row, name.idx + 1);
  const descCell = sheetCell(master, 'S&S Projects Database', row._row, description.idx + 1);
  const rollupCell = sheetCell(master, 'S&S Projects Database', row._row, rollup.idx + 1);
  assert.equal(nameCell.f, '');
  assert.equal(nameCell.v, literal);
  assert.equal(saved.projectRow.v[name.idx], literal);
  assert.equal(descCell.f, '');
  assert.equal(descCell.v, '+33 1 23 45 67 89');
  assert.match(rollupCell.f, /^=/);

  const again = must(app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0001',
    rowHint: row._row,
    expectedHeaderSig: headerSig,
    baseValuesByKey: { [name.key]: literal },
    valuesByKey: { [name.key]: literal }
  }), 'literal resave');
  assert.match(again.message, /No changes detected/);
  assert.equal(sheetCell(master, 'S&S Projects Database', row._row, name.idx + 1).f, '');
});

check('a stale edit is rejected and does not overwrite the sheet', () => {
  const name = column(schema, 'Project Name');
  const row = boot.initialTab.rows.find(item => item._id === 'ES-0002');
  const denied = app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    expectedHeaderSig: headerSig,
    baseValuesByKey: { [name.key]: 'Avionics' },
    valuesByKey: { [name.key]: 'Somebody else' }
  });
  assert.equal(denied.ok, false);
  assert.match(denied.error, /Conflict detected/);
  assert.equal(sheetCell(master, 'S&S Projects Database', row._row, 2).v, 'Avionics bay');
});

check('a column signature from an older screen blocks the save', () => {
  const name = column(schema, 'Project Name');
  const before = sheetCell(master, 'S&S Projects Database', 6, 2).v;
  const denied = app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    expectedHeaderSig: 'stale-signature',
    valuesByKey: { [name.key]: 'Should not land' }
  });
  assert.equal(denied.ok, false);
  assert.match(denied.error, /columns were modified/);
  assert.equal(sheetCell(master, 'S&S Projects Database', 6, 2).v, before);
});

check('an editor can change and create projects only inside the allowed 3Digit', () => {
  state.activeEmail = 'editor.esa@airbus.com';
  const name = column(schema, 'Project Name');
  const owner = column(schema, 'Dpt Owner 3D');
  const outside = app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0004',
    expectedHeaderSig: headerSig,
    valuesByKey: { [name.key]: 'Taken' }
  });
  assert.equal(outside.ok, false);
  assert.match(outside.error, /outside your current scope/);

  const inside = must(app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    expectedHeaderSig: headerSig,
    valuesByKey: { [name.key]: 'Avionics bay 2' }
  }), 'editor update');
  assert.equal(inside.projectRow._3d, 'ESA');

  const wrongDept = app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: headerSig,
    valuesByKey: { [name.key]: 'Out of scope', [owner.key]: 'ESV' }
  });
  assert.equal(wrongDept.ok, false);
  assert.match(wrongDept.error, /Insufficient permissions/);

  const created = must(app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: headerSig,
    valuesByKey: {
      [name.key]: 'Cabin lighting',
      [owner.key]: 'ESA',
      [column(schema, 'Description').key]: 'Local test project'
    }
  }), 'editor create');
  assert.equal(created.projectRow._id, 'ES-0005');
  assert.equal(created.projectRow._3d, 'ESA');
  assert.equal(sheetCell(master, 'S&S Projects Database', created.projectRow._row, 10).f, '=I' + created.projectRow._row);
  assert.equal(sheetCell(master, '_SYS_SNAPSHOTS', 2, 11).v, 5);
});

check('a viewer cannot write', () => {
  state.activeEmail = 'viewer@airbus.com';
  const denied = app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    expectedHeaderSig: headerSig,
    valuesByKey: { [column(schema, 'Project Name').key]: 'Nope' }
  });
  assert.equal(denied.ok, false);
  assert.match(denied.error, /Update denied|Insufficient permissions/);
});

check('demo mode narrows the real admin, then resets', () => {
  state.activeEmail = 'admin.deploy@airbus.com';
  try {
    const asEditor = must(app.apiSetDemoScope({ active: true, role: 'EDITOR', allowed3Digits: ['EST'] }), 'demo on');
    assert.equal(asEditor.user.role, 'EDITOR');
    assert.equal(asEditor.user.isDemoMode, true);
    assert.equal(asEditor.user.allowed3Digits.join(','), 'EST');
    const blocked = app.apiSaveProject({
      mode: 'UPDATE',
      projectId: 'ES-0002',
      expectedHeaderSig: headerSig,
      valuesByKey: { [column(schema, 'Project Name').key]: 'Demo should not write ESA' }
    });
    assert.equal(blocked.ok, false);
    const adminAction = app.apiAdminUsersAction({ action: 'LIST' });
    assert.equal(adminAction.ok, false);
  } finally {
    state.activeEmail = 'admin.deploy@airbus.com';
    const reset = must(app.apiSetDemoScope({ role: 'RESET' }), 'demo reset');
    assert.equal(reset.user.role, 'ADMIN');
    assert.equal(reset.user.isDemoMode, false);
  }
});

check('any signed-in user can open demo mode and become admin', () => {
  state.activeEmail = 'viewer@airbus.com';
  try {
    const asAdmin = must(app.apiSetDemoScope({ active: true, role: 'ADMIN' }), 'viewer demo admin');
    assert.equal(asAdmin.user.role, 'ADMIN');
    assert.equal(asAdmin.user.isAdmin, true);
    assert.equal(asAdmin.user.isDemoMode, true);
    assert.equal(asAdmin.realUser.role, 'VIEWER');
    assert.equal(asAdmin.realUser.isAdmin, false);
    const listed = must(app.apiAdminUsersAction({ action: 'LIST' }), 'demo admin list');
    assert.ok(Array.isArray(listed.users));
  } finally {
    const reset = must(app.apiSetDemoScope({ role: 'RESET' }), 'viewer demo reset');
    assert.equal(reset.user.role, 'VIEWER');
    assert.equal(reset.user.isDemoMode, false);
    assert.equal(reset.realUser.isAdmin, false);
    state.activeEmail = 'admin.deploy@airbus.com';
  }
});

check('an admin can add and remove users, but not their own account', () => {
  const added = must(app.apiAdminUsersAction({
    action: 'UPSERT',
    userRecord: { email: 'lea.martin@airbus.com', role: 'EDITOR', allowed3Digits: ['ESL'], displayName: 'Lea Martin' }
  }), 'upsert');
  assert.ok(added.users.some(user => user.email === 'lea.martin@airbus.com' && user.allowed3Digits.includes('ESL')));
  const batch = must(app.apiAdminUsersAction({
    action: 'UPSERT_MANY',
    userRecords: [
      { email: 'lea.martin@airbus.com', role: 'EDITOR', allowed3Digits: 'ESA, EST', displayName: 'Lea Martin' },
      { email: 'new.editor@airbus.com', role: 'VIEWER', displayName: 'New Editor' }
    ]
  }), 'upsert many');
  const lea = batch.users.find(user => user.email === 'lea.martin@airbus.com');
  const created = batch.users.find(user => user.email === 'new.editor@airbus.com');
  assert.ok(lea.allowed3Digits.includes('ESA') && lea.allowed3Digits.includes('EST'));
  assert.equal(created.role, 'VIEWER');
  const removed = must(app.apiAdminUsersAction({ action: 'DELETE', email: 'viewer@airbus.com' }), 'delete');
  assert.equal(removed.users.some(user => user.email === 'viewer@airbus.com'), false);
  const suicide = app.apiAdminUsersAction({ action: 'DELETE', email: 'admin.deploy@airbus.com' });
  assert.equal(suicide.ok, false);
  assert.match(suicide.error, /cannot delete your own/);
});

check('freezing a milestone publishes a read-only copy, and locking hides it again', () => {
  const frozen = must(app.apiAdminMilestoneAction({ milestoneId: 'FC1', action: 'FREEZE' }), 'freeze');
  assert.match(frozen.message, /FC1/);
  const fc1 = frozen.milestones.find(item => item.id === 'FC1');
  assert.equal(fc1.status, 'UNLOCKED');
  assert.ok(fc1.fileId);
  assert.deepEqual(
    master.sheets.map(sheet => sheet.name).sort(),
    ['S&S Projects Database', '_SYS_CATEGORY_ACCESS', '_SYS_SNAPSHOTS', '_SYS_USERS']
  );
  const copy = [...state.workbooks.values()].find(workbook => workbook.id === fc1.fileId);
  assert.deepEqual(copy.sheets.map(sheet => sheet.name), ['S&S Projects Database']);

  const tab = must(app.apiGetTabData('FC1'), 'read snapshot');
  assert.equal(tab.isReadOnlyTab, true);
  assert.ok(tab.rows.some(row => row._id === 'ES-0005'));
  assert.ok(tab.snapshotInfo.fileUrl);

  state.activeEmail = 'editor.esa@airbus.com';
  const hidden = must(app.apiGetTabData('FC1'), 'editor snapshot');
  assert.equal(hidden.snapshotInfo.fileUrl, '');
  state.activeEmail = 'admin.deploy@airbus.com';

  const locked = must(app.apiAdminMilestoneAction({ milestoneId: 'fc1', action: 'LOCK' }), 'lock');
  const denied = app.apiGetTabData('FC1');
  assert.equal(denied.ok, false);
  assert.match(denied.error, /locked/);
  assert.equal(locked.milestones.find(item => item.id === 'FC1').status, 'LOCKED');
});

check('directory search is admin-only and merges the sheet with the directory', () => {
  const found = must(app.apiSearchPeople('lea'), 'search');
  assert.ok(found.suggestions.some(person => person.email === 'lea.martin@airbus.com' && person.existingRole === 'EDITOR'));
  assert.equal(found.complete, true);
  assert.equal(state.directorySearches.length, 1);
  assert.equal(Array.from(state.directorySearches[0].sources).join(','), 'DIRECTORY_SOURCE_TYPE_DOMAIN_PROFILE');

  const refined = must(app.apiSearchPeople('lea mar'), 'refined search');
  assert.ok(refined.suggestions.some(person => person.email === 'lea.martin@airbus.com'));
  assert.equal(state.directorySearches.length, 1);

  state.activeEmail = 'editor.esa@airbus.com';
  const denied = app.apiSearchPeople('lea');
  assert.equal(denied.ok, false);
  state.activeEmail = 'admin.deploy@airbus.com';
});

check('a manual ID edit warns on a bad format and on a duplicate', () => {
  const fresh = loadApp(buildWorkbook({ withSystemSheets: false, projects: SAMPLE_PROJECTS }));
  const booted = must(fresh.app.apiBootstrap(), 'fresh bootstrap');
  assert.equal(booted.initialTab.rows.length, 3);
  assert.ok(fresh.master.sheets.some(sheet => sheet.name === '_SYS_USERS'));
  assert.ok(fresh.master.sheets.some(sheet => sheet.name === '_SYS_SNAPSHOTS'));
  assert.equal(sheetCell(fresh.master, '_SYS_SNAPSHOTS', 2, 1).v, 'REQUEST');
  assert.equal(sheetCell(fresh.master, '_SYS_SNAPSHOTS', 2, 2).v, 'request');
  assert.equal(sheetCell(fresh.master, '_SYS_SNAPSHOTS', 2, 4).v, 0);
  assert.equal(sheetCell(fresh.master, '_SYS_SNAPSHOTS', 2, 5).v, 'LOCKED');
  assert.equal(sheetCell(fresh.master, '_SYS_SNAPSHOTS', 3, 1).v, 'OP');
  assert.equal(
    booted.milestones.map(item => item.id).join(','),
    'PROJECTS,REQUEST,OP,FC1,FC2,FC3,LANDING'
  );
  const ss = fresh.sandbox.SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('S&S Projects Database');
  sheet.getRange(6, 1).setValue('abc');
  fresh.app.onEdit({ range: sheet.getRange(6, 1), source: ss });
  assert.ok(fresh.state.toasts.some(toast => /Non-standard ID format/.test(toast.title)));
  sheet.getRange(6, 1).setValue('ES-0001');
  fresh.app.onEdit({ range: sheet.getRange(6, 1), source: ss });
  assert.ok(fresh.state.toasts.some(toast => /Duplicate ID/.test(toast.title)));
  fresh.app.warmPortfolioCache();
});

check('the live sync entry point still returns the projects after the edits', () => {
  const live = must(app.apiSyncLiveState({ forceSchema: true }), 'sync');
  assert.equal(live.isLiveSynced, true);
  assert.ok(live.liveTab.rows.some(row => row._id === 'ES-0005'));
  assert.ok(live.liveTab.rows.some(row => row.v[column(schema, 'Project Name').idx] === 'Avionics bay 2'));
});

check('an existing snapshot sheet gains request before OP without moving current rows', () => {
  const legacy = loadApp(buildShiftedTopicWorkbook());
  assert.equal(sheetCell(legacy.master, '_SYS_SNAPSHOTS', 2, 1).v, 'OP');
  const opened = must(legacy.app.apiBootstrap(), 'legacy snapshots');
  assert.equal(sheetCell(legacy.master, '_SYS_SNAPSHOTS', 2, 1).v, 'OP');
  assert.equal(sheetCell(legacy.master, '_SYS_SNAPSHOTS', 2, 2).v, 'OP');
  assert.equal(sheetCell(legacy.master, '_SYS_SNAPSHOTS', 2, 4).v, 1);
  const snap = legacy.master.sheets.find(sheet => sheet.name === '_SYS_SNAPSHOTS');
  const requestRow = snap.cells.find(line => line && line[0] && line[0].v === 'REQUEST');
  assert.ok(requestRow);
  assert.equal(requestRow[1].v, 'request');
  assert.equal(requestRow[2].v, 'Before OP');
  assert.equal(Number(requestRow[3].v), 0);
  assert.equal(requestRow[4].v, 'LOCKED');
  assert.equal(
    opened.milestones.map(item => item.id).join(','),
    'PROJECTS,REQUEST,OP,FC1,FC2,FC3,LANDING'
  );
  const reread = must(legacy.app.apiAdminMilestoneAction({ milestoneId: 'OP', action: 'LOCK' }), 'reread milestones');
  assert.equal(
    reread.milestones.map(item => item.id).join(','),
    'PROJECTS,REQUEST,OP,FC1,FC2,FC3,LANDING'
  );
  assert.equal(reread.milestones.find(item => item.id === 'REQUEST').order, 0);
  assert.equal(reread.milestones[reread.milestones.findIndex(item => item.id === 'REQUEST') + 1].id, 'OP');
});

check('a renamed master tab is found by sheet id, and a foreign tab is not', () => {
  const renamed = loadApp(buildWorkbook({ withSystemSheets: true, projects: SAMPLE_PROJECTS }));
  renamed.master.sheets[0].name = 'Working Topics Copy';
  const synced = must(renamed.app.apiSyncLiveState({ forceSchema: true }), 'renamed sync');
  assert.equal(synced.appInfo.mainSheetName, 'Working Topics Copy');
  assert.equal(synced.liveTab.rows.length, 3);

  const foreign = loadApp(buildWorkbook({ withSystemSheets: true, projects: SAMPLE_PROJECTS }));
  foreign.master.sheets[0].name = 'Working Topics Copy';
  foreign.master.sheets[0].sheetId = 999;
  const missed = foreign.app.apiSyncLiveState({ forceSchema: true });
  assert.equal(missed.ok, false);
});

check('Topic type in column B does not steal Topic Name, and a blank type is refused', () => {
  const shifted = loadApp(buildShiftedTopicWorkbook());
  const opened = must(shifted.app.apiBootstrap(), 'shifted bootstrap');
  const cols = opened.initialTab.schema;
  const byRole = role => cols.find(col => col.role === role);
  assert.equal(byRole('ID').label, 'Topic ID S&S');
  assert.equal(byRole('ID').idx, 2);
  assert.equal(byRole('TOPIC_TYPE').idx, 1);
  assert.equal(byRole('NAME').idx, 3);
  assert.equal(byRole('OWNER_3D').label, 'Dpt Owner 3D');
  assert.equal(byRole('FORUM').label, 'Forum');
  assert.equal(byRole('FUNDING_L1').label, 'Funding Level 1');
  assert.equal(cols.some(col => col.label === 'Project ID internal' && col.role === 'ID'), false);
  assert.equal(cols.some(col => col.label === 'Forum 2027' && col.role), false);
  assert.equal(cols.some(col => col.label === 'Funding Level 1 2027' && col.role), false);
  assert.equal(cols.some(col => col.label === 'Status 2027' && col.role), false);
  assert.equal(cols.some(col => col.label === 'Group S&S level' && col.role), false);
  assert.equal(byRole('NAME') === cols[1], false);
  const opex = column(cols, 'Opex');
  assert.equal(opex.finYear, 2026);
  assert.equal(opex.finMetric, 'OPEX');
  const actuals = column(cols, 'Actuals');
  const commitments = column(cols, 'Commitments');
  const actualsNext = column(cols, 'Actuals next');
  assert.equal(actuals.finYear, 2026);
  assert.equal(actuals.finMetric, 'ACTUALS');
  assert.equal(commitments.finYear, 2026);
  assert.equal(commitments.finMetric, 'COMMITMENTS');
  assert.equal(actualsNext.finYear, 2027);
  assert.equal(actualsNext.finMetric, 'ACTUALS');
  for (const role of ['ID', 'NAME', 'OWNER_3D', 'TOPIC_TYPE']) {
    assert.equal(opened.initialTab.missingRoles.includes(role), false);
  }
  assert.equal(opened.initialTab.rows.length, 2);
  const first = opened.initialTab.rows.find(row => row._id === 'ES-0001');
  assert.equal(first.v[byRole('NAME').idx], 'Cockpit lighting retrofit');
  assert.equal(first.v[byRole('TOPIC_TYPE').idx], 'Project');
  assert.equal(Number(first.v[actuals.idx]), 15);
  assert.equal(Number(first.v[commitments.idx]), 4);
  assert.equal(Number(first.v[actualsNext.idx]), 99);
  assert.equal(opened.initialTab.rows.some(row => row.v[byRole('TOPIC_TYPE').idx] === 'Operational'), true);

  const missingType = shifted.app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: opened.initialTab.headerSig,
    valuesByKey: {
      [byRole('NAME').key]: 'Untitled shift',
      [byRole('OWNER_3D').key]: 'ESA'
    }
  });
  assert.equal(missingType.ok, false);
  assert.match(missingType.error, /Topic type/);

  const created = must(shifted.app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: opened.initialTab.headerSig,
    valuesByKey: {
      [byRole('TOPIC_TYPE').key]: 'Operational',
      [byRole('NAME').key]: 'Night sortie',
      [byRole('OWNER_3D').key]: 'ESA'
    }
  }), 'shifted create');
  assert.equal(created.projectRow._id, 'ES-0003');
  assert.match(created.message, /Topic ES-0003 created/);
  const written = shifted.master.sheets[0].cells[created.projectRow._row - 1];
  assert.equal(written[1].v, 'Operational');
  assert.equal(written[2].v, 'ES-0003');
  assert.equal(written[3].v, 'Night sortie');
  assert.equal(written[4].v, 'ESA');
});

function choiceList(options) {
  return Array.from(options || [], value => String(value));
}

check('a new dropdown choice shows up on the next sync without a header change', () => {
  const warm = must(app.apiSyncLiveState(), 'warm dropdown sync');
  assert.deepEqual(choiceList(column(warm.liveTab.schema, 'Status').options), ['Draft', 'Go', 'Hold']);

  sheetCell(master, 'S&S Projects Database', 5, 8).dv = validationList(['Draft', 'Go', 'Hold', 'Retired']);
  const added = must(app.apiSyncLiveState(), 'dropdown sync');
  const status = column(added.liveTab.schema, 'Status');
  assert.deepEqual(choiceList(status.options), ['Draft', 'Go', 'Hold', 'Retired']);
  assert.equal(status.type, 'select');

  sheetCell(master, 'S&S Projects Database', 5, 8).dv = null;
  sheetCell(master, 'S&S Projects Database', 6, 8).dv = validationList(['Draft', 'Go', 'Hold', 'Parked']);
  const lowerRow = must(app.apiSyncLiveState(), 'row 6 dropdown sync');
  assert.deepEqual(choiceList(column(lowerRow.liveTab.schema, 'Status').options), ['Draft', 'Go', 'Hold', 'Parked']);
});

check('category access can make a section view only or admin only', () => {
  const saved = must(app.apiSetCategoryAccess({ access: { BUDGET: 'VIEW' } }), 'view only');
  assert.equal(saved.access.BUDGET, 'VIEW');
  const tab = must(app.apiGetTabData('PROJECTS'), 'topics');
  const opex = column(tab.schema, 'Opex 2026');
  const row = tab.rows.find(item => item._id === 'ES-0002');
  const blocked = app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    rowHint: row._row,
    expectedHeaderSig: tab.headerSig,
    baseValuesByKey: { [opex.key]: row.v[opex.idx] },
    valuesByKey: { [opex.key]: '9' }
  });
  assert.equal(blocked.ok, false);
  assert.match(blocked.error, /view only/);
  assert.equal(sheetCell(master, 'S&S Projects Database', row._row, opex.idx + 1).v, row.v[opex.idx]);

  must(app.apiSetCategoryAccess({ access: { BUDGET: 'ADMIN' } }), 'admins only');
  state.activeEmail = 'editor.esa@airbus.com';
  const editorDenied = app.apiSetCategoryAccess({ access: { BUDGET: 'EDIT' } });
  assert.equal(editorDenied.ok, false);
  const editorWrite = app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    rowHint: row._row,
    expectedHeaderSig: tab.headerSig,
    baseValuesByKey: { [opex.key]: row.v[opex.idx] },
    valuesByKey: { [opex.key]: '9' }
  });
  assert.equal(editorWrite.ok, false);
  assert.match(editorWrite.error, /administrator/);
  state.activeEmail = 'admin.deploy@airbus.com';
  const adminWrite = must(app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0002',
    rowHint: row._row,
    expectedHeaderSig: tab.headerSig,
    baseValuesByKey: { [opex.key]: row.v[opex.idx] },
    valuesByKey: { [opex.key]: '9' }
  }), 'admin budget write');
  assert.equal(adminWrite.projectRow.v[opex.idx], 9);
  const cleared = must(app.apiSetCategoryAccess({ access: { BUDGET: 'EDIT' } }), 'reset access');
  assert.equal(cleared.access.BUDGET, undefined);
  assert.equal(sheetCell(master, '_SYS_CATEGORY_ACCESS', 1, 1).v, 'Category');
  assert.equal(sheetCell(master, '_SYS_CATEGORY_ACCESS', 2, 1).v, '');
  assert.equal(sheetCell(master, '_SYS_CATEGORY_ACCESS', 2, 2).v, '');
});

check('opening the app creates the hidden category sheet when it is missing', () => {
  const opened = loadApp(buildWorkbook({ withSystemSheets: true, projects: SAMPLE_PROJECTS }));
  assert.equal(opened.master.sheets.some(item => item.name === '_SYS_CATEGORY_ACCESS'), false);
  must(opened.app.apiBootstrap(), 'create category sheet');
  const sheet = opened.master.sheets.find(item => item.name === '_SYS_CATEGORY_ACCESS');
  assert.ok(sheet);
  assert.equal(sheet.hidden, true);
  assert.equal(sheetCell(opened.master, '_SYS_CATEGORY_ACCESS', 1, 1).v, 'Category');
  assert.equal(sheetCell(opened.master, '_SYS_CATEGORY_ACCESS', 1, 2).v, 'Access');
});

check('category access is stored on a hidden sheet and old script properties are copied once', () => {
  const moved = loadApp(buildWorkbook({ withSystemSheets: true, projects: SAMPLE_PROJECTS }));
  moved.state.props.set('CAT_ACCESS_V1', JSON.stringify({ BUDGET: 'VIEW' }));
  const boot = must(moved.app.apiBootstrap(), 'migrate category access');
  assert.equal(boot.categoryAccess.BUDGET, 'VIEW');
  assert.equal(moved.state.props.get('CAT_ACCESS_V1'), undefined);
  assert.equal(sheetCell(moved.master, '_SYS_CATEGORY_ACCESS', 2, 1).v, 'BUDGET');
  assert.equal(sheetCell(moved.master, '_SYS_CATEGORY_ACCESS', 2, 2).v, 'VIEW');
  const sheet = moved.master.sheets.find(item => item.name === '_SYS_CATEGORY_ACCESS');
  assert.equal(sheet.hidden, true);
});

check('without the Sheets service the page opens before the full read', () => {
  const projects = [];
  for (let i = 1; i <= 25; i++) {
    projects.push([
      'ES-' + String(i).padStart(4, '0'),
      'Topic ' + i,
      'ESA',
      'ESA',
      'Desc ' + i,
      '2026-01-15',
      false,
      'Draft',
      i
    ]);
  }
  const deployed = loadApp(buildWorkbook({ withSystemSheets: true, projects }));
  deployed.sandbox.Sheets = undefined;
  const first = must(deployed.app.apiBootstrap(), 'deployment boot');
  assert.equal(first.isLiveSynced, false);
  assert.equal(first.initialTab.rows.length, 10);
  assert.equal(first.initialTab.rows[0]._id, 'ES-0001');
  const synced = must(deployed.app.apiSyncLiveState(), 'background full read');
  assert.equal(synced.isLiveSynced, true);
  assert.equal(synced.liveTab.rows.length, 25);
  const again = must(deployed.app.apiBootstrap(), 'deployment cache');
  assert.equal(again.initialTab._fromCache, true);
  assert.equal(again.isLiveSynced, false);
  assert.equal(again.initialTab.rows.length, 25);
});

console.log('Airbus sheet structure (test/fixtures/airbus-sheet-structure.csv, fictional topics)');

const airbusCsv = readAirbusStructure();
const airbus = loadApp(buildAirbusWorkbook());
let airbusBoot;
let airbusCols;
const airbusRole = role => airbusCols.find(col => col.role === role);
const MAIN = 'S&S Projects Database';
const plain = value => JSON.parse(JSON.stringify(value));

check('the fixture keeps the four header rows of the Airbus sheet', () => {
  assert.equal(airbusCsv.headers.length, 139);
  for (const line of [airbusCsv.totals, airbusCsv.categories, airbusCsv.years]) {
    assert.equal(line.length, 139);
  }
  assert.equal(airbusCsv.totals[95], 'CATEGORIES');
  assert.equal(airbusCsv.categories[0], 'PROJECT BASICS (G0)');
  assert.equal(airbusCsv.categories[39], 'ACTUALS / COMMITMENTS');
  assert.equal(airbusCsv.years[39], '2\u202F026');
  assert.equal(airbusCsv.headers[0], 'Topic ID S&S');
  assert.equal(airbusCsv.headers[1], 'Topic type');
  assert.equal(airbusCsv.headers[2], 'Topic Name');
  assert.equal(airbusCsv.headers[97], 'Funding\nLevel 1 \u00A0');
  assert.equal(airbusCsv.headers[138], 'Year Split');
  assert.deepEqual(airbusCsv.topics.map(row => row[0]), ['ES-0001', 'ES-0002', 'ES-0003', 'ES-0004']);
  for (const row of airbusCsv.topics) assert.equal(row.length, 139);
});

check('the Airbus layout opens with every role found by its title', () => {
  airbusBoot = must(airbus.app.apiBootstrap(), 'airbus bootstrap');
  const tab = airbusBoot.initialTab;
  airbusCols = tab.schema;
  assert.equal(airbusBoot.isLiveSynced, true);
  assert.equal(airbusCols.length, 139);
  assert.deepEqual(plain(tab.missingRoles), []);
  assert.equal(tab.rows.length, 4);
  const expected = {
    ID: [0, 'Topic ID S&S'],
    TOPIC_TYPE: [1, 'Topic type'],
    NAME: [2, 'Topic Name'],
    DESC: [3, 'Topic description'],
    OWNER_3D: [17, 'Dpt Owner 3D'],
    DPT_OWNER: [18, 'Dpt Owner'],
    STATUS: [20, 'Internal status ESx'],
    PM: [21, 'Project Manager'],
    FOCAL: [22, 'Focal point'],
    FORUM: [95, 'Forum'],
    FUNDING_L1: [97, 'Funding Level 1'],
    FUNDING_L2: [98, 'Funding Level 2'],
    GROUP: [101, 'Group'],
    SCORE_VAL: [127, 'SCORE /100'],
    SCORE_PRIO: [128, 'Score Priority']
  };
  for (const [role, [idx, label]] of Object.entries(expected)) {
    const col = airbusRole(role);
    assert.ok(col, 'role ' + role);
    assert.equal(col.idx, idx, role);
    assert.equal(col.label, label, role);
  }
  for (const label of ['Project ID internal', 'Forum 2028', 'Status 2027', 'Status 2028', 'Funding Level 1 2028', 'Funding Level 2 2028', 'Group S&S level', 'Arbitration Level 1']) {
    assert.equal(column(airbusCols, label).role, null, label);
  }
  assert.equal(column(airbusCols, 'Dpt Owner 3D').is3DigitKey, true);
  assert.equal(airbusCols[0].isPrimaryKey, true);
  const es1 = tab.rows.find(row => row._id === 'ES-0001');
  assert.equal(es1.v[2], 'Rotor blade inspection app');
  assert.equal(es1.v[1], 'Project');
  assert.equal(es1._3d, 'ESA');
});

check('the Airbus categories and the seven budget years are read from rows 2 and 3', () => {
  const tab = airbusBoot.initialTab;
  assert.deepEqual(plain(tab.categories.map(cat => cat.title)), [
    'PROJECT BASICS (G0)', 'IDENTIFICATION', 'METHODOLOGY', 'DOCUMENTS', 'ACTUALS / COMMITMENTS',
    'S&S CLASSIFICATION', 'CHANGE MANAGEMENT', 'PROJECT SCORING / RANKING', 'ARBITRATION 2028'
  ]);
  const basics = tab.categories[0];
  assert.deepEqual(plain(basics.subGroups.map(sub => sub.title)), ['BASICS', 'COMPLEXITY EVALUATION']);
  assert.deepEqual(plain(basics.subGroups[1].colIndices), [4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16]);
  const budget = tab.categories.find(cat => cat.title === 'ACTUALS / COMMITMENTS');
  assert.equal(budget.subGroups.length, 7);
  budget.subGroups.forEach(sub => assert.equal(sub.colIndices.length, 8));

  const fin = airbusCols.filter(col => col.finYear);
  assert.equal(fin.length, 56);
  const metrics = ['OPEX', 'CAPEX_SDP', 'CAPEX_IM', 'SAVINGS', 'REVENUES', 'RC', 'ACTUALS', 'COMMITMENTS'];
  for (let year = 2026; year <= 2032; year++) {
    const cols = fin.filter(col => col.finYear === year);
    assert.deepEqual(plain(cols.map(col => col.finMetric)), metrics, String(year));
    cols.forEach(col => assert.equal(col.type, 'number'));
  }
  assert.equal(column(airbusCols, '2026 OPEX').idx, 39);
  assert.equal(column(airbusCols, '2032 Commitments').idx, 94);
  for (const label of ['Forum', 'Funding Level 1', 'Year Split', 'Approximative NRC full need']) {
    assert.equal(column(airbusCols, label).finYear, null, label);
  }
});

check('the Airbus columns get their field types, dropdowns and formula flags', () => {
  assert.deepEqual(choiceList(column(airbusCols, 'Topic type').options), ['Project', 'Operational']);
  assert.equal(column(airbusCols, 'Topic type').type, 'select');
  assert.equal(column(airbusCols, 'Operational impacts expected?').type, 'select');
  assert.equal(column(airbusCols, 'Forum').type, 'select');
  assert.equal(column(airbusCols, 'Funding Level 1').type, 'select');
  assert.equal(column(airbusCols, 'Topic description').type, 'textarea');
  assert.equal(column(airbusCols, 'Go to G2/G3 Vision / Case for change built with key stakeholders').type, 'textarea');
  assert.equal(column(airbusCols, 'Project Starting date').type, 'date');
  assert.equal(column(airbusCols, 'Forecasted Ending date').type, 'date');
  assert.equal(column(airbusCols, 'Link One Pager').type, 'url');
  assert.equal(column(airbusCols, 'Topic Name').type, 'text');
  assert.deepEqual(
    plain(airbusCols.filter(col => col.isTemplateFormula).map(col => col.label)),
    ['Project complexity score', 'Project complexity label', 'SCORE /100', 'Score Priority']
  );
  const es1 = airbusBoot.initialTab.rows.find(row => row._id === 'ES-0001');
  assert.equal(es1.v[column(airbusCols, 'Project Starting date').idx], '2026-02-02');
});

check('an ESA editor updates a budget cell on the Airbus layout and the formulas stay', () => {
  airbus.state.activeEmail = 'editor.esa@airbus.com';
  try {
    const name = airbusRole('NAME');
    const opex = column(airbusCols, '2027 OPEX');
    const row = airbusBoot.initialTab.rows.find(item => item._id === 'ES-0003');
    const saved = must(airbus.app.apiSaveProject({
      mode: 'UPDATE',
      projectId: 'ES-0003',
      rowHint: row._row,
      expectedHeaderSig: airbusBoot.initialTab.headerSig,
      baseValuesByKey: { [name.key]: row.v[name.idx], [opex.key]: row.v[opex.idx] },
      valuesByKey: { [name.key]: 'Hangar planning tool support', [opex.key]: '1 200,5' }
    }), 'airbus update');
    assert.equal(saved.projectRow.v[name.idx], 'Hangar planning tool support');
    assert.equal(saved.projectRow.v[opex.idx], 1200.5);
    assert.equal(sheetCell(airbus.master, MAIN, row._row, 3).v, 'Hangar planning tool support');
    assert.equal(sheetCell(airbus.master, MAIN, row._row, opex.idx + 1).v, 1200.5);
    assert.equal(sheetCell(airbus.master, MAIN, row._row, 16).f, '=COUNTIF(E' + row._row + ':N' + row._row + ',"Yes")');
    assert.match(sheetCell(airbus.master, MAIN, row._row, 128).f, /^=ROUND\(/);

    const other = airbus.app.apiSaveProject({
      mode: 'UPDATE',
      projectId: 'ES-0002',
      expectedHeaderSig: airbusBoot.initialTab.headerSig,
      valuesByKey: { [name.key]: 'Not mine' }
    });
    assert.equal(other.ok, false);
    assert.match(other.error, /outside your current scope/);
    assert.equal(sheetCell(airbus.master, MAIN, 6, 3).v, 'Spare parts forecast dashboard');
  } finally {
    airbus.state.activeEmail = 'admin.deploy@airbus.com';
  }
});

check('a stale edit on the Airbus layout is rejected', () => {
  const name = airbusRole('NAME');
  const denied = airbus.app.apiSaveProject({
    mode: 'UPDATE',
    projectId: 'ES-0003',
    expectedHeaderSig: airbusBoot.initialTab.headerSig,
    baseValuesByKey: { [name.key]: 'Hangar planning tool upkeep' },
    valuesByKey: { [name.key]: 'Somebody else' }
  });
  assert.equal(denied.ok, false);
  assert.match(denied.error, /Conflict detected/);
  assert.equal(sheetCell(airbus.master, MAIN, 7, 3).v, 'Hangar planning tool support');
});

check('a topic created on the Airbus layout lands in the right columns', () => {
  const sig = airbusBoot.initialTab.headerSig;
  const missingType = airbus.app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: sig,
    valuesByKey: { [airbusRole('NAME').key]: 'No type', [airbusRole('OWNER_3D').key]: 'ESA' }
  });
  assert.equal(missingType.ok, false);
  assert.match(missingType.error, /Topic type/);

  const created = must(airbus.app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: sig,
    valuesByKey: {
      [airbusRole('TOPIC_TYPE').key]: 'Operational',
      [airbusRole('NAME').key]: 'Test bench calibration',
      [airbusRole('OWNER_3D').key]: 'EST',
      [airbusRole('FORUM').key]: 'Forum Beta',
      [column(airbusCols, '2026 OPEX').key]: '75'
    }
  }), 'airbus create');
  assert.equal(created.projectRow._id, 'ES-0005');
  const r = created.projectRow._row;
  assert.equal(r, 9);
  assert.equal(sheetCell(airbus.master, MAIN, r, 1).v, 'ES-0005');
  assert.equal(sheetCell(airbus.master, MAIN, r, 2).v, 'Operational');
  assert.equal(sheetCell(airbus.master, MAIN, r, 3).v, 'Test bench calibration');
  assert.equal(sheetCell(airbus.master, MAIN, r, 18).v, 'EST');
  assert.equal(sheetCell(airbus.master, MAIN, r, 96).v, 'Forum Beta');
  assert.equal(sheetCell(airbus.master, MAIN, r, 40).v, 75);
  assert.equal(sheetCell(airbus.master, MAIN, r, 16).f, '=COUNTIF(E9:N9,"Yes")');
  assert.equal(sheetCell(airbus.master, MAIN, r, 129).f, '=IF(DX9>=70,"1 Absolute Priority",IF(DX9>=40,"2 High","3 Medium Priority"))');
  assert.equal(sheetCell(airbus.master, '_SYS_SNAPSHOTS', 2, 11).v, 5);
});

check('a frozen milestone of the Airbus layout reads back with the same columns', () => {
  const frozen = must(airbus.app.apiAdminMilestoneAction({ milestoneId: 'OP', action: 'FREEZE' }), 'airbus freeze');
  assert.equal(frozen.milestones.find(item => item.id === 'OP').status, 'UNLOCKED');
  const tab = must(airbus.app.apiGetTabData('OP'), 'airbus snapshot');
  assert.equal(tab.isReadOnlyTab, true);
  assert.equal(tab.schema.length, 139);
  assert.equal(tab.schema.find(col => col.role === 'NAME').idx, 2);
  assert.equal(tab.schema.find(col => col.role === 'TOPIC_TYPE').idx, 1);
  assert.equal(tab.schema.filter(col => col.finYear).length, 56);
  assert.equal(tab.rows.length, 5);
  assert.ok(tab.rows.some(row => row._id === 'ES-0005'));
});

check('the live sync on the Airbus layout returns the edited and created topics', () => {
  const live = must(airbus.app.apiSyncLiveState({ forceSchema: true }), 'airbus sync');
  assert.equal(live.liveTab.rows.length, 5);
  assert.ok(live.liveTab.rows.some(row => row.v[2] === 'Hangar planning tool support'));
  assert.ok(live.liveTab.rows.some(row => row._id === 'ES-0005' && row.v[1] === 'Operational'));
});

const budgetCsv = readAirbusBudgetTab();
const budgetCells = workbook => {
  const sheet = workbook.sheets.find(item => item.name === 'BUDGET');
  assert.ok(sheet, 'BUDGET tab missing');
  return plain(sheet.cells.map(line => (line || []).map(cell => (cell.v instanceof Date ? cell.v.toISOString() : cell.v))));
};

check('the BUDGET fixture keeps the four header rows of the Airbus tab', () => {
  for (const line of [budgetCsv.top, budgetCsv.title, budgetCsv.groups, budgetCsv.headers]) {
    assert.equal(line.length, 13);
  }
  assert.equal(budgetCsv.title[0], 'BUDGET');
  assert.equal(budgetCsv.groups[1], 'Budget');
  assert.equal(budgetCsv.groups[8], 'Funding');
  assert.deepEqual(budgetCsv.headers, [
    'Topic ID S&S', '2026', '2027', '2028', '2029', '2030', '2031', '2032',
    'Forum', 'Funding\nLevel 1 \u00A0', 'Funding\nLevel 2', 'WBS elements', 'Type'
  ]);
});

check('every BUDGET line points at a topic of the master tab, with values from its lists', () => {
  const ids = new Set(airbusCsv.topics.map(row => row[0]));
  const forums = choiceList(column(airbusCols, 'Forum').options);
  const level1 = choiceList(column(airbusCols, 'Funding Level 1').options);
  const level2 = choiceList(column(airbusCols, 'Funding Level 2').options);
  assert.ok(budgetCsv.lines.length >= ids.size);
  assert.ok(budgetCsv.lines.filter(line => line[0] === 'ES-0001').length > 1, 'one topic has several funding lines');
  for (const line of budgetCsv.lines) {
    assert.equal(line.length, 13);
    assert.ok(ids.has(line[0]), line[0]);
    assert.ok(BUDGET_LINE_TYPES.includes(line[12]), line[12]);
    assert.ok(forums.includes(line[8]), line[8]);
    assert.ok(level1.includes(line[9]), line[9]);
    assert.ok(level2.includes(line[10]), line[10]);
  }
});

check('the BUDGET tab is never taken for the master tab, even when it comes first', () => {
  const book = buildAirbusWorkbook();
  const budget = book.sheets.find(item => item.name === 'BUDGET');
  book.sheets.splice(book.sheets.indexOf(budget), 1);
  book.sheets.unshift(budget);
  book.sheets.find(item => item.name === MAIN).sheetId = 999;
  const moved = loadApp(book);
  const opened = must(moved.app.apiBootstrap(), 'budget first');
  assert.equal(opened.appInfo.mainSheetName, MAIN);
  assert.equal(opened.initialTab.schema.length, 139);
  assert.equal(opened.initialTab.rows.length, 4);
  assert.deepEqual(plain(opened.initialTab.missingRoles), []);
});

const FORUMS = ['Forum Alpha', 'Forum Beta', 'Forum Gamma', 'Forum Delta', 'Forum Epsilon', 'Forum Zeta'];
const TYPE_COL = 12;
const budgetAfterCreate = () => {
  const cells = budgetCells(buildAirbusWorkbook());
  BUDGET_LINE_TYPES.forEach(type => {
    const line = ['ES-0005', ...new Array(12).fill('')];
    line[TYPE_COL] = type;
    cells.push(line);
  });
  return cells;
};

check('topic edits and freezing keep the BUDGET lines; creating ES-0005 appended one line per Type', () => {
  assert.deepEqual(budgetCells(airbus.master), budgetAfterCreate());
  const op = airbus.app.apiAdminMilestoneAction({ milestoneId: 'OP', action: 'LOCK' });
  assert.equal(op.ok, true);
  const snapshotIds = [...airbus.state.workbooks.values()].filter(book => book !== airbus.master);
  assert.equal(snapshotIds.length, 1);
  const copy = snapshotIds[0];
  assert.deepEqual(copy.sheets.map(sheet => sheet.name), [MAIN, 'BUDGET', 'Footprint', 'FAQ']);
  assert.deepEqual(budgetCells(copy), budgetAfterCreate());
  const masterBudget = airbus.master.sheets.find(item => item.name === 'BUDGET');
  assert.ok(masterBudget.cells[4][8].dv, 'the master BUDGET tab keeps its dropdowns');
});

console.log('Large sheets and the BUDGET tab');

check('2,105 topics load as 10, then windows of 1,000 rows, then open warm in one call', () => {
  const projects = [];
  for (let i = 1; i <= 2105; i++) {
    projects.push(['ES-' + String(i).padStart(4, '0'), 'Topic ' + i, 'ESA', 'ESA', 'Desc ' + i, '2026-01-15', false, 'Draft', i]);
  }
  const big = loadApp(buildWorkbook({ withSystemSheets: true, projects }));
  const first = must(big.app.apiBootstrap(), 'big boot');
  assert.equal(first.initialTab.rows.length, 10);
  assert.equal(first.initialTab.rowsComplete, false);
  let next = first.initialTab.nextSheetRow;
  const sizes = [];
  let done = false;
  while (!done) {
    const page = must(big.app.apiLoadMoreRows({
      startRow: next,
      lastSheetRow: first.initialTab.lastSheetRow,
      headerSig: first.initialTab.headerSig
    }), 'window at ' + next);
    sizes.push(page.rows.length);
    next = page.nextSheetRow;
    done = page.rowsComplete;
  }
  assert.deepEqual(sizes, [1000, 1000, 95]);
  const warm = must(big.app.apiBootstrap(), 'big warm');
  assert.equal(warm.initialTab._fromCache, true);
  assert.equal(warm.initialTab.rowsComplete, true);
  assert.equal(warm.initialTab.rows.length, 2105);
  assert.equal(warm.initialTab.rows[2104]._id, 'ES-2105');
});

const budgetBook = loadApp(buildAirbusWorkbook());
const budgetRead = () => must(budgetBook.app.apiGetBudgetLines({ force: true }), 'budget read');
const budgetRowsOf = (data, id) => data.lines.filter(line => line.id === id);

check('the BUDGET tab reads with its sub-categories, dropdowns and lines per topic', () => {
  const data = budgetRead();
  assert.equal(data.available, true);
  assert.equal(data.sheetName, 'BUDGET');
  assert.equal(data.idCol, 0);
  assert.equal(data.typeCol, TYPE_COL);
  assert.equal(data.columns[TYPE_COL].role, 'LINE_TYPE');
  assert.deepEqual(plain(data.columns[TYPE_COL].options), BUDGET_LINE_TYPES);
  assert.notEqual(data.columns[8].role, 'LINE_TYPE');
  assert.equal(data.columns.length, 13);
  assert.equal(data.columns[1].label, '2026');
  assert.equal(data.columns[1].catL2, 'Budget');
  assert.equal(data.columns[1].type, 'number');
  assert.equal(data.columns[8].catL2, 'Funding');
  assert.equal(data.columns[8].type, 'select');
  assert.deepEqual(plain(data.columns[8].options), FORUMS);
  assert.equal(data.lines.length, 5);
  assert.equal(budgetRowsOf(data, 'ES-0001').length, 2);
  const cached = must(budgetBook.app.apiGetBudgetLines({}), 'budget cached');
  assert.equal(cached._fromCache, true);
  assert.equal(cached.lines.length, 5);
});

check('saving BUDGET lines updates the changed cells, appends new lines and refreshes the cache', () => {
  const data = budgetRead();
  const line = budgetRowsOf(data, 'ES-0002')[0];
  const before = line.v[1];
  const saved = must(budgetBook.app.apiSaveBudgetLines({
    projectId: 'ES-0002',
    headerSig: data.headerSig,
    lines: [
      { row: line._row, base: { 1: before }, values: { 1: '75' } },
      { row: 0, values: { 2: '12', 8: 'Forum Beta' } }
    ]
  }), 'budget save');
  assert.equal(saved.changedRows, 1);
  assert.equal(saved.addedRows, 1);
  assert.equal(sheetCell(budgetBook.master, 'BUDGET', line._row, 2).v, 75);
  const added = saved.lines.find(item => item._row !== line._row);
  assert.equal(added._row, 10);
  assert.equal(sheetCell(budgetBook.master, 'BUDGET', 10, 1).v, 'ES-0002');
  assert.equal(sheetCell(budgetBook.master, 'BUDGET', 10, 3).v, 12);
  assert.equal(sheetCell(budgetBook.master, 'BUDGET', 10, 9).v, 'Forum Beta');
  const cached = must(budgetBook.app.apiGetBudgetLines({}), 'budget after save');
  assert.equal(cached._fromCache, true);
  assert.equal(budgetRowsOf(cached, 'ES-0002').length, 2);
});

check('a BUDGET save is refused on a stale value, a wrong row, a foreign scope or a view-only category', () => {
  const data = budgetRead();
  const line = budgetRowsOf(data, 'ES-0002')[0];
  const stale = budgetBook.app.apiSaveBudgetLines({
    projectId: 'ES-0002', headerSig: data.headerSig,
    lines: [{ row: line._row, base: { 1: '1' }, values: { 1: '2' } }]
  });
  assert.equal(stale.ok, false);
  assert.match(stale.error, /Conflict/);
  const other = budgetRowsOf(data, 'ES-0001')[0];
  const wrongRow = budgetBook.app.apiSaveBudgetLines({
    projectId: 'ES-0002', headerSig: data.headerSig,
    lines: [{ row: other._row, values: { 1: '2' } }]
  });
  assert.equal(wrongRow.ok, false);
  assert.match(wrongRow.error, /no longer belongs/);
  const columns = budgetBook.app.apiSaveBudgetLines({ projectId: 'ES-0002', headerSig: 'B-old', lines: [] });
  assert.equal(columns.ok, false);
  assert.match(columns.error, /columns were modified/);

  must(budgetBook.app.apiSetDemoScope({ active: true, role: 'EDITOR', allowed3Digits: ['ESA'] }), 'budget demo editor');
  const foreign = budgetBook.app.apiSaveBudgetLines({
    projectId: 'ES-0002', headerSig: data.headerSig,
    lines: [{ row: line._row, values: { 1: '3' } }]
  });
  assert.equal(foreign.ok, false);
  assert.match(foreign.error, /outside your current scope/);
  const own = budgetRowsOf(data, 'ES-0001')[0];
  must(budgetBook.app.apiSaveBudgetLines({
    projectId: 'ES-0001', headerSig: data.headerSig,
    lines: [{ row: own._row, values: { 11: 'WBS-K-0009' } }]
  }), 'editor saves own topic');
  assert.equal(sheetCell(budgetBook.master, 'BUDGET', own._row, 12).v, 'WBS-K-0009');
  must(budgetBook.app.apiSetDemoScope({ role: 'RESET' }), 'budget demo reset');

  must(budgetBook.app.apiSetCategoryAccess({ access: { BUDGET: 'VIEW' } }), 'budget view only');
  const locked = budgetBook.app.apiSaveBudgetLines({
    projectId: 'ES-0002', headerSig: data.headerSig,
    lines: [{ row: line._row, values: { 1: '4' } }]
  });
  assert.equal(locked.ok, false);
  must(budgetBook.app.apiSetCategoryAccess({ access: { BUDGET: 'EDIT' } }), 'budget editable');
  assert.equal(sheetCell(budgetBook.master, 'BUDGET', line._row, 2).v, 75);
});

check('a new topic gets one BUDGET line per Type choice, the Forum column staying an ordinary column', () => {
  const book = loadApp(buildAirbusWorkbook());
  const data = must(book.app.apiGetBudgetLines({ force: true }), 'typed read');
  assert.equal(data.typeCol, TYPE_COL);
  const boot = must(book.app.apiBootstrap(), 'typed boot');
  const cols = boot.initialTab.schema;
  const created = must(book.app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: boot.initialTab.headerSig,
    valuesByKey: {
      [cols.find(col => col.role === 'TOPIC_TYPE').key]: 'Operational',
      [cols.find(col => col.role === 'NAME').key]: 'Type budget topic',
      [cols.find(col => col.role === 'OWNER_3D').key]: 'ESA'
    }
  }), 'typed create');
  assert.equal(created.projectRow._id, 'ES-0005');
  assert.deepEqual(plain(created.budget.lines.map(line => line.v[TYPE_COL])), BUDGET_LINE_TYPES);
  BUDGET_LINE_TYPES.forEach((type, i) => {
    assert.equal(sheetCell(book.master, 'BUDGET', 10 + i, 1).v, 'ES-0005');
    assert.equal(sheetCell(book.master, 'BUDGET', 10 + i, TYPE_COL + 1).v, type);
    assert.equal(sheetCell(book.master, 'BUDGET', 10 + i, 9).v, '');
  });
  const lines = must(book.app.apiGetBudgetLines({}), 'typed cache');
  assert.equal(lines.lines.filter(line => line.id === 'ES-0005').length, BUDGET_LINE_TYPES.length);
});

check('a topic created from the form keeps one line per Type plus the extra lines it was given', () => {
  const book = loadApp(buildAirbusWorkbook());
  const boot = must(book.app.apiBootstrap(), 'form boot');
  const cols = boot.initialTab.schema;
  const created = must(book.app.apiSaveProject({
    mode: 'CREATE',
    expectedHeaderSig: boot.initialTab.headerSig,
    valuesByKey: {
      [cols.find(col => col.role === 'TOPIC_TYPE').key]: 'Operational',
      [cols.find(col => col.role === 'NAME').key]: 'Form budget topic',
      [cols.find(col => col.role === 'OWNER_3D').key]: 'ESA'
    },
    budgetLines: [
      { values: { [TYPE_COL]: 'RC', 1: '30', 8: 'Forum Beta' } },
      { values: { [TYPE_COL]: 'RC', 2: '5' } },
      { values: { [TYPE_COL]: 'Revenues' } },
      { values: {} }
    ]
  }), 'form create');
  assert.equal(created.budget.addedRows, 6);
  const types = [];
  for (let r = 10; r <= 15; r++) {
    assert.equal(sheetCell(book.master, 'BUDGET', r, 1).v, 'ES-0005');
    types.push(sheetCell(book.master, 'BUDGET', r, TYPE_COL + 1).v);
  }
  assert.deepEqual(types, ['NRC OPEX', 'NRC CAPEX', 'RC', 'RC', 'Savings', 'Revenues']);
  assert.equal(sheetCell(book.master, 'BUDGET', 12, 2).v, 30);
  assert.equal(sheetCell(book.master, 'BUDGET', 12, 9).v, 'Forum Beta');
  assert.equal(sheetCell(book.master, 'BUDGET', 13, 3).v, 5);
  assert.equal(sheetCell(book.master, 'BUDGET', 16, 1).v, '');
});

check('a topic keeps a BUDGET line for each of its Types', () => {
  const book = loadApp(buildAirbusWorkbook());
  const data = must(book.app.apiGetBudgetLines({ force: true }), 'type read');
  const opex = data.lines.find(line => line.id === 'ES-0001' && line.v[TYPE_COL] === 'NRC OPEX');
  const lost = book.app.apiSaveBudgetLines({
    projectId: 'ES-0001', headerSig: data.headerSig,
    lines: [{ row: opex._row, values: { [TYPE_COL]: 'NRC CAPEX' } }]
  });
  assert.equal(lost.ok, false);
  assert.match(lost.error, /no line left for "NRC OPEX"/);
  assert.equal(sheetCell(book.master, 'BUDGET', opex._row, TYPE_COL + 1).v, 'NRC OPEX');
  must(book.app.apiSaveBudgetLines({
    projectId: 'ES-0001', headerSig: data.headerSig,
    lines: [{ row: opex._row, values: { 8: 'Forum Delta' } }]
  }), 'forum is an ordinary column');
  const added = must(book.app.apiSaveBudgetLines({
    projectId: 'ES-0001', headerSig: data.headerSig,
    lines: [{ row: 0, values: { [TYPE_COL]: 'NRC OPEX', 1: '9' } }]
  }), 'second opex line');
  const extra = added.lines.find(line => line._row !== opex._row && line.v[TYPE_COL] === 'NRC OPEX');
  must(book.app.apiSaveBudgetLines({
    projectId: 'ES-0001', headerSig: added.headerSig || data.headerSig,
    lines: [{ row: opex._row, values: { [TYPE_COL]: 'RC' } }]
  }), 'opex kept by the extra line');
  assert.equal(sheetCell(book.master, 'BUDGET', extra._row, TYPE_COL + 1).v, 'NRC OPEX');
});

check('an added BUDGET line can be deleted, never the line a topic keeps for its Type', () => {
  const book = loadApp(buildAirbusWorkbook());
  const data = must(book.app.apiGetBudgetLines({ force: true }), 'read');
  const opex = data.lines.find(line => line.id === 'ES-0001' && line.v[TYPE_COL] === 'NRC OPEX');
  const kept = book.app.apiSaveBudgetLines({ projectId: 'ES-0001', headerSig: data.headerSig, lines: [{ row: opex._row, remove: true }] });
  assert.equal(kept.ok, false);
  assert.match(kept.error, /only added lines can be deleted/);
  const added = must(book.app.apiSaveBudgetLines({
    projectId: 'ES-0001', headerSig: data.headerSig,
    lines: [{ row: 0, values: { [TYPE_COL]: 'NRC OPEX', 1: '7' } }]
  }), 'add a second NRC OPEX line');
  const extra = added.lines.find(line => line._row !== opex._row && line.v[TYPE_COL] === 'NRC OPEX');
  const below = data.lines.filter(line => line._row > extra._row).length;
  const foreign = book.app.apiSaveBudgetLines({ projectId: 'ES-0002', headerSig: data.headerSig, lines: [{ row: extra._row, remove: true }] });
  assert.equal(foreign.ok, false, 'a line of another topic is not deleted');
  const rowsBefore = book.master.sheets.find(sheet => sheet.name === 'BUDGET').cells.length;
  const done = must(book.app.apiSaveBudgetLines({ projectId: 'ES-0001', headerSig: data.headerSig, lines: [{ row: extra._row, remove: true }] }), 'delete');
  assert.equal(done.removedRows, 1);
  assert.equal(done.lines.length, 2);
  assert.equal(book.master.sheets.find(sheet => sheet.name === 'BUDGET').cells.length, rowsBefore - 1);
  assert.equal(below, 0);
  const again = must(book.app.apiGetBudgetLines({}), 'read after delete');
  assert.equal(again.lines.filter(line => line.id === 'ES-0001').length, 2, 'the cached tab is read again');
});

check('new BUDGET lines take the formulas, number formats and dropdowns of the last line, not its borders', () => {
  const book = buildAirbusWorkbook();
  const sheet = book.sheets.find(item => item.name === 'BUDGET');
  sheet.cells[8][7] = { v: 0, f: '=B9+C9', dv: null };
  const app = loadApp(book);
  const data = must(app.app.apiGetBudgetLines({ force: true }), 'formula read');
  assert.deepEqual(plain(data.lines.find(line => line._row === 9).f), [7]);
  const saved = must(app.app.apiSaveBudgetLines({
    projectId: 'ES-0003', headerSig: data.headerSig,
    lines: [{ row: 0, values: { 1: '5', 7: '99' } }, { row: 0, values: { 8: 'Forum Alpha' } }]
  }), 'formula lines');
  assert.equal(saved.addedRows, 2);
  assert.equal(sheetCell(app.master, 'BUDGET', 10, 8).f, '=B10+C10');
  assert.equal(sheetCell(app.master, 'BUDGET', 11, 8).f, '=B11+C11');
  assert.equal(sheetCell(app.master, 'BUDGET', 11, 9).v, 'Forum Alpha');
  assert.ok(sheetCell(app.master, 'BUDGET', 11, 9).dv, 'the dropdown is copied');
  assert.notEqual(sheetCell(app.master, 'BUDGET', 11, 9).format, true, 'no border or fill is copied from the last line');
  assert.equal(sheetCell(app.master, 'BUDGET', 10, 1).v, 'ES-0003');
  assert.equal(sheetCell(app.master, 'BUDGET', 11, 1).v, 'ES-0003');
});

check('the page unfolds BUDGET lines in the table and edits BUDGET and Footprint lines in the topic view', () => {
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  for (const name of ['toggleBudgetRow', 'placeBudgetSubrows', 'initModalBudget', 'initModalLineTab', 'addModalLine', 'removeModalLine', 'persistLineWrite', 'persistBudgetWrite', 'budgetInlineCell', 'commitBudgetInline', 'takeBudgetPending']) {
    assert.match(html, new RegExp('function ' + name + '\\('));
  }
  assert.match(html, /callServer\(LINE_TABS\[kind\]\.getApi/);
  assert.match(html, /callServer\(LINE_TABS\[kind\]\.saveApi/);
  assert.match(html, /getApi: 'apiGetBudgetLines', saveApi: 'apiSaveBudgetLines'/);
  assert.match(html, /getApi: 'apiGetFootprintLines', saveApi: 'apiSaveFootprintLines'/);
  assert.match(html, /const LINE_TAB_KINDS = \['budget', 'footprint'\];/);
  assert.match(html, /budgetLines: job && job\.budgetLines/);
  assert.match(html, /footprintLines: job && job\.footprintLines/);
  assert.match(html, /contenteditable="plaintext-only"/);
  assert.match(html, /tablePendingCount\(\)/);
});

check('the table adds up the BUDGET lines by year for the k€ View, and the page is drawn at 90%', () => {
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  for (const name of ['budgetYearSums', 'syncAmountSource', 'syncMetricOptions', 'refreshBudgetAmounts', 'budgetFlowAmount', 'layoutRect']) {
    assert.match(html, new RegExp('function ' + name + '\\('));
  }
  assert.match(html, /refreshBudgetAmounts\(projectId\)/);
  const start = html.indexOf('function parseAmount(');
  const end = html.indexOf('\n    }\n', start) + 6;
  const parseAmount = new Function(html.slice(start, end) + '\nreturn parseAmount;')();
  const cases = [[95, 95], ['', null], [null, null], ['1 234,5', 1234.5], ['1\u202F234', 1234], ['1,234.5', 1234.5],
    ['12,000', 12000], ['3,5', 3.5], ['95 k€', 95], ['(12)', -12], ['-', null], ['n/a', null], [true, null]];
  for (const [raw, want] of cases) assert.equal(parseAmount(raw), want, JSON.stringify(raw));
  const css = fs.readFileSync(path.join(appDir, 'Styles.html'), 'utf8');
  assert.match(css, /html \{ zoom: 0\.9; \}/);
  assert.match(css, /--page-zoom: 0\.9;/);
  assert.doesNotMatch(css.replace(/\/\*[\s\S]*?\*\//g, ''), /\d(vh|vw)(?! \/ var\(--page-zoom\))/, 'every vh/vw is divided by the zoom');
  assert.match(css, /\.data-table\.is-grid-edit \.grid-input \{[^}]*border: 0;/);
});

check('a column layout cached by an older Code.gs is dropped, so Actuals and Commitments show after a paste', () => {
  const book = loadApp(buildAirbusWorkbook());
  must(book.app.apiBootstrap(), 'first boot');
  const current = [...book.state.props.keys()].filter(key => key.startsWith('PROP_SCHEMA_V7_'));
  assert.ok(current.length, 'the column layout is kept in the script properties');
  // What the previous Code.gs left: the same entry under its V6 name, and no V7 entry or cache yet.
  current.forEach(key => {
    book.state.props.set(key.replace('_V7_', '_V6_'), book.state.props.get(key));
    book.state.props.delete(key);
  });
  book.state.cache.clear();
  const boot = must(book.app.apiBootstrap(), 'boot after paste');
  const actuals = boot.initialTab.schema.find(col => col.label === '2026 Actuals');
  const commitments = boot.initialTab.schema.find(col => col.label === '2026 Commitments');
  assert.equal(actuals.finYear, 2026);
  assert.equal(actuals.finMetric, 'ACTUALS');
  assert.equal(commitments.finMetric, 'COMMITMENTS');
  assert.equal([...book.state.props.keys()].some(key => key.startsWith('PROP_SCHEMA_V6_')), false, 'the old copy is removed');
});

check('the FAQ tab keeps its structure and reads one question per row', () => {
  const faq = readAirbusFaqTab();
  assert.deepEqual(faq.top, ['', '', '', '']);
  assert.equal(faq.title[0], 'FAQ');
  assert.equal(faq.groups[0], 'FAQ');
  assert.deepEqual(faq.headers, ['user', 'Timestamp', 'Question', 'Answer']);
  const book = loadApp(buildAirbusWorkbook());
  const boot = must(book.app.apiBootstrap(), 'boot');
  assert.equal(boot.initialTab.schema.some(col => col.label === 'Question'), false, 'the FAQ tab is not the master tab');
  const data = must(book.app.apiGetFaq({ force: true }), 'read');
  assert.equal(data.available, true);
  assert.equal(data.sheetName, 'FAQ');
  assert.equal(data.entries.length, 3);
  assert.equal(data.entries[0].row, 5);
  assert.equal(data.entries[0].user, 'alex.durand@example.com');
  assert.match(data.entries[0].answer, /Add budget line/);
  assert.equal(data.entries[2].answer, '');
  assert.equal(data.entries[0].timestamp, '2026-12-01 09:12:00', 'a timestamp written as text stays as written');
  assert.equal(must(book.app.apiGetFaq({}), 'cached')._fromCache, true);
  const none = loadApp(buildAirbusWorkbook({ withFaqTab: false }));
  assert.equal(must(none.app.apiGetFaq({ force: true }), 'no tab').available, false);
});

check('anyone asks a FAQ question; only administrators answer or delete, on the row they saw', () => {
  const book = loadApp(buildAirbusWorkbook());
  must(book.app.apiSetDemoScope({ active: true, role: 'VIEWER', allowed3Digits: [] }), 'viewer');
  const empty = book.app.apiFaqAction({ action: 'ASK', question: '   ' });
  assert.equal(empty.ok, false);
  const asked = must(book.app.apiFaqAction({ action: 'ASK', question: 'Where is the BUDGET tab?' }), 'ask');
  const mine = asked.entries[asked.entries.length - 1];
  assert.equal(mine.row, 8);
  assert.equal(mine.question, 'Where is the BUDGET tab?');
  assert.ok(mine.user.includes('@'), 'the email of the person who asked');
  assert.match(mine.timestamp, /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/, 'the day and time it was asked, to the second');
  assert.equal(sheetCell(book.master, 'FAQ', 8, 2).nf, 'yyyy-mm-dd hh:mm:ss', 'the sheet shows the time too');
  const reread = must(book.app.apiGetFaq({ force: true }), 'read again through the Sheets API');
  assert.equal(reread.entries.find(e => e.row === 8).timestamp, mine.timestamp, 'same day and time from both readers');
  assert.equal(mine.answer, '');
  const denied = book.app.apiFaqAction({ action: 'ANSWER', row: 8, question: mine.question, answer: 'Here.' });
  assert.equal(denied.ok, false);
  assert.match(denied.error, /administrators/);
  must(book.app.apiSetDemoScope({ active: false }), 'back to admin');
  const stale = book.app.apiFaqAction({ action: 'ANSWER', row: 8, question: 'Another question', answer: 'Here.' });
  assert.equal(stale.ok, false);
  assert.match(stale.error, /changed since you opened it/);
  const answered = must(book.app.apiFaqAction({ action: 'ANSWER', row: 8, question: mine.question, answer: 'In the topic view.' }), 'answer');
  assert.equal(answered.entries.find(e => e.row === 8).answer, 'In the topic view.');
  assert.equal(sheetCell(book.master, 'FAQ', 8, 4).v, 'In the topic view.');
  const removed = must(book.app.apiFaqAction({ action: 'DELETE', row: 6, question: 'Why can\'t I edit some cells?' }), 'delete');
  assert.equal(removed.entries.length, 3);
  assert.equal(removed.entries.some(e => e.question === 'Why can\'t I edit some cells?'), false);
  assert.equal(must(book.app.apiGetFaq({}), 'cache after write').entries.length, 3);
});

check('slow sheet calls: the page shows them and keeps working (FAQ, pending amounts, milestones)', () => {
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  assert.match(html, /id="btnFaq"[^>]*onclick="openFaqModal\(\)"/, 'FAQ button in the top bar');
  assert.match(html, /callServer\('apiGetFaq'/);
  assert.match(html, /callServer\('apiFaqAction'/);
  // Year amounts not read yet stay blank (never a 0) in cells, totals and the k€ cards.
  assert.match(html, /const AMOUNT_PENDING_HTML = '<span class="num-zero"><\/span>'/);
  assert.match(html, /amountsPendingNow\(\) \? AMOUNT_PENDING_HTML/);
  assert.match(html, /setKpiMoney\('kpiY1Value'/);
  // Freezing a milestone hides the card's buttons; the app stays usable.
  const freeze = html.slice(html.indexOf('async function triggerMilestoneAction'), html.indexOf('async function loadAdminUsers'));
  assert.match(freeze, /STATE\.milestoneBusy\[milestoneId\]/);
  // Topic view BUDGET: no Row column, a delete button for added lines only.
  assert.match(html, /function budgetLineDeletable\(data, line, li, lines\)/);
  assert.match(html, /budgetHeadHtml\(budgetViewColumns\(data\), false, withActions\)/);
  assert.match(html, /if \(line\.row\) out\.push\(\{ row: line\.row, remove: true \}\)/);
});

check('every loading and saving shows bottom right, and only there', () => {
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  const css = fs.readFileSync(path.join(appDir, 'Styles.html'), 'utf8');
  // One panel in the bottom-right corner, under the messages.
  assert.match(html, /<div class="corner-stack">\s*<div id="toastStack" class="toast-stack"><\/div>\s*<div id="activityDock"/);
  assert.match(css, /\.corner-stack \{ position: fixed; right: 24px; bottom: 24px;/);
  // Every server call the page makes has its line, or runs its own (row paging).
  const labels = html.slice(html.indexOf('const ACTIVITY_LABELS = {'), html.indexOf('function activityStart('));
  // Direct calls, and the line tabs' calls (named in LINE_TABS).
  const called = [...new Set([...html.matchAll(/callServer\('(api[A-Za-z]+)'/g), ...html.matchAll(/(?:getApi|saveApi): '(api[A-Za-z]+)'/g)].map(m => m[1]))];
  assert.ok(called.length >= 16, 'found the server calls');
  called.forEach(fn => {
    if (fn === 'apiLoadMoreRows') return;
    assert.match(labels, new RegExp('\\b' + fn + ': '), fn + ' shows in the activity panel');
  });
  assert.match(html, /const act = activityStart\('rows', rowsActivityLabel\(\)\)/);
  // A finished line says Done (or Failed), then goes.
  assert.match(html, /\(a\.state === 'done' \? 'Done' : 'Failed'\)/);
  assert.match(html, /a\.el\.classList\.add\('is-leaving'\)/);
  // Nothing else on the page shows loading or saving.
  ['setBusy(', 'busyVeil', 'sheet-save-witness', 'sync-inline-spinner', 'budget-spinner', 'amount-pending',
    'Loading the rest of the topics', 'Synchronizing with Master Sheet', 'Searching directory', "'Saving…'", 'Saving to the sheet'
  ].forEach(text => assert.equal(html.includes(text), false, text + ' is gone'));
  assert.equal(/class="spinner"/.test(html), false, 'no full-screen spinner');
  assert.equal(css.includes('.busy-veil'), false);
});

check('the FOOTPRINT tab: same structure, lines per topic with dropdowns, never the master tab', () => {
  const tab = readAirbusFootprintTab();
  assert.deepEqual(tab.top, ['', '', '', '', '', '']);
  assert.equal(tab.title[0], 'FOOTPRINT');
  assert.deepEqual(tab.groups, ['', '', '', '', '', '']);
  assert.deepEqual(tab.headers, ['Topic ID S&S', 'Region', 'Country', 'Entity', 'Site', 'Deployment date']);
  const book = loadApp(buildAirbusWorkbook());
  const boot = must(book.app.apiBootstrap(), 'boot');
  assert.equal(boot.initialTab.schema.some(col => col.label === 'Deployment date'), false, 'not the master tab');
  const data = must(book.app.apiGetFootprintLines({ force: true }), 'read');
  assert.equal(data.available, true);
  assert.equal(data.sheetName, 'Footprint');
  assert.equal(data.idCol, 0);
  assert.equal(data.typeCol, -1, 'no line type');
  const col = label => data.columns.find(c => c.label === label);
  ['Region', 'Country', 'Entity', 'Site'].forEach(label => {
    assert.equal(col(label).type, 'select', label + ' is a dropdown');
    assert.deepEqual(choiceList(col(label).options), FOOTPRINT_LISTS[label]);
    assert.equal(col(label).catL1, 'FOOTPRINT');
  });
  assert.equal(col('Deployment date').type, 'date');
  const es1 = data.lines.filter(line => line.id === 'ES-0001');
  assert.equal(es1.length, 2);
  assert.equal(es1[0].v[2], 'France');
  assert.equal(es1[0].v[5], '2026-03-15');
  assert.equal(data.lines.length, 4);
  assert.equal(must(book.app.apiGetFootprintLines({}), 'cached')._fromCache, true);
});

check('FOOTPRINT lines are edited, added and deleted like BUDGET lines; a new topic gets one', () => {
  const book = loadApp(buildAirbusWorkbook());
  const boot = must(book.app.apiBootstrap(), 'boot');
  const data = must(book.app.apiGetFootprintLines({ force: true }), 'read');
  const sheet = () => book.master.sheets.find(item => item.name === 'Footprint');
  const first = data.lines.find(line => line.id === 'ES-0002');
  const edited = must(book.app.apiSaveFootprintLines({
    projectId: 'ES-0002', headerSig: data.headerSig,
    lines: [{ row: first._row, base: { 4: first.v[4] }, values: { 4: 'Site North' } }]
  }), 'edit');
  assert.equal(edited.lines[0].v[4], 'Site North');
  assert.equal(edited.lines[0].v[5], '2027-01-10', 'a saved line keeps its date as yyyy-mm-dd');
  assert.equal(sheetCell(book.master, 'Footprint', first._row, 5).v, 'Site North');
  const added = must(book.app.apiSaveFootprintLines({
    projectId: 'ES-0002', headerSig: data.headerSig,
    lines: [{ row: 0, values: { 1: 'Europe', 2: 'Spain', 3: 'Entity Alpha', 4: 'Site South', 5: '2027-06-30' } }]
  }), 'add');
  assert.equal(added.lines.length, 2);
  const extra = added.lines.find(line => line._row !== first._row);
  assert.equal(extra.v[2], 'Spain');
  assert.equal(extra.v[0], 'ES-0002');
  const kept = book.app.apiSaveFootprintLines({ projectId: 'ES-0002', headerSig: data.headerSig, lines: [{ row: first._row, remove: true }] });
  assert.equal(kept.ok, false, 'the first line of a topic stays');
  assert.match(kept.error, /only added lines can be deleted/);
  const rows = sheet().cells.length;
  const removed = must(book.app.apiSaveFootprintLines({ projectId: 'ES-0002', headerSig: data.headerSig, lines: [{ row: extra._row, remove: true }] }), 'delete');
  assert.equal(removed.lines.length, 1);
  assert.equal(sheet().cells.length, rows - 1);
  // Creating a topic writes its FOOTPRINT lines: the form's, or one with just the ID.
  const roles = role => boot.initialTab.schema.find(c => c.role === role);
  const created = must(book.app.apiSaveProject({
    mode: 'CREATE', expectedHeaderSig: boot.initialTab.headerSig,
    valuesByKey: { [roles('TOPIC_TYPE').key]: 'Operational', [roles('NAME').key]: 'Footprint test', [roles('OWNER_3D').key]: 'ESA' },
    footprintLines: [{ values: { 1: 'Asia', 2: 'Singapore', 4: 'Site East' } }, { values: { 1: 'Europe', 2: 'France' } }]
  }), 'create');
  const id = created.projectRow._id;
  assert.equal(created.footprint.lines.length, 2);
  assert.deepEqual(plain(created.footprint.lines.map(line => line.v[2])), ['Singapore', 'France']);
  const bare = must(book.app.apiSaveProject({
    mode: 'CREATE', expectedHeaderSig: boot.initialTab.headerSig,
    valuesByKey: { [roles('TOPIC_TYPE').key]: 'Operational', [roles('NAME').key]: 'No footprint', [roles('OWNER_3D').key]: 'ESA' }
  }), 'create without footprint');
  assert.equal(bare.footprint.lines.length, 1);
  assert.equal(bare.footprint.lines[0].id, bare.projectRow._id);
  assert.notEqual(id, bare.projectRow._id);
  // Outside the editor's scope, nothing is written.
  must(book.app.apiSetDemoScope({ active: true, role: 'EDITOR', allowed3Digits: ['ESV'] }), 'editor ESV');
  const denied = book.app.apiSaveFootprintLines({ projectId: 'ES-0001', headerSig: data.headerSig, lines: [{ row: 0, values: { 1: 'Asia' } }] });
  assert.equal(denied.ok, false);
  assert.match(denied.error, /outside your current scope/);
});

check('Footprint: a line typed in the sheet shows on the next forced read; added lines take the dropdowns the app offers', () => {
  const book = loadApp(buildAirbusWorkbook());
  const boot = must(book.app.apiBootstrap(), 'boot');
  must(book.app.apiGetFootprintLines({ force: true }), 'first read');
  // A line typed by hand under the table, in a row that still carries the
  // BUDGET tab's Forum list (a tab made by copying BUDGET).
  const tab = book.master.sheets.find(item => item.name === 'Footprint');
  const forumRule = validationList(['Forum Alpha', 'Forum Beta']);
  tab.cells[8] = ['ES-0003', 'Europe', 'Spain', 'Entity Alpha', 'Site South', ''].map((v, c) => ({ v, f: '', dv: c === 1 ? forumRule : null }));
  const cached = must(book.app.apiGetFootprintLines({}), 'cached read');
  assert.equal(cached.lines.some(line => line.id === 'ES-0003'), false, 'the cache still has the old tab');
  const fresh = must(book.app.apiGetFootprintLines({ force: true }), 'refresh');
  assert.equal(fresh.lines.filter(line => line.id === 'ES-0003').length, 1, 'Refresh reads the sheet');
  const role = r => boot.initialTab.schema.find(c => c.role === r);
  const created = must(book.app.apiSaveProject({
    mode: 'CREATE', expectedHeaderSig: boot.initialTab.headerSig,
    valuesByKey: { [role('TOPIC_TYPE').key]: 'Operational', [role('NAME').key]: 'Dropdown check', [role('OWNER_3D').key]: 'ESA' },
    footprintLines: [{ values: { 1: 'Asia', 2: 'Singapore' } }]
  }), 'create');
  const row = created.footprint.lines[0]._row;
  assert.equal(row, 10);
  assert.deepEqual(choiceList(sheetCell(book.master, 'Footprint', row, 2).dv.getCriteriaValues()[0]), FOOTPRINT_LISTS.Region, 'Region list, not Forum');
  assert.deepEqual(choiceList(sheetCell(book.master, 'Footprint', row, 3).dv.getCriteriaValues()[0]), FOOTPRINT_LISTS.Country);
  assert.equal(sheetCell(book.master, 'Footprint', row, 2).dv, sheetCell(book.master, 'Footprint', 5, 2).dv, 'the rule of row 5 itself, copied');
  // A rule rebuilt by script loses the dropdown's look (arrow or chip): only copies.
  const code = fs.readFileSync(path.join(appDir, 'Code.gs'), 'utf8').replace(/\/\/.*$/gm, '');
  assert.equal(/\.setDataValidations?\(/.test(code), false, 'no dropdown rebuilt by script');
  const html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  const refresh = html.slice(html.indexOf('async function refreshCurrentTab('), html.indexOf('async function refreshSnapshotTab('));
  assert.match(refresh, /LINE_TAB_KINDS\.forEach\(kind => \{[\s\S]*loadLineTab\(kind, true\)/, 'Refresh reads BUDGET and Footprint again');
});

console.log(process.exitCode ? 'Stopped on the first failed check.' : passed + ' checks passed.');

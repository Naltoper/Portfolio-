/**
 * ============================================================================
 * S&S PORTFOLIO MANAGER (3DIGIT) — APPS SCRIPT BACKEND
 * File 1/3: Code.gs (Modular IIFE Architecture & Surgical Diff-Only Writes)
 * ============================================================================
 */
// ============================================================================
// BLOCK 1: CENTRAL CONFIGURATION & WEB APP ENTRY POINTS
// ============================================================================
const APP_CONFIG = Object.freeze({
  MASTER_SPREADSHEET_ID: '1ankQ_155NccRpJF9uuQn0dkcOHoKDZYeSCVUe19PiZ0',
  MAIN_SHEET_NAME: 'S&S Projects Database',
  MAIN_SHEET_GID: 1419181878,
  MAIN_SHEET_ALIASES: ['S&S Projects Database', 'S&S Topics Database', 'Topics Database', 'Topics', 'Projects Database'],
  REQUIRE_TOPIC_TYPE_ON_CREATE: true,

  ARCHIVE_FOLDER_ID: '',
  DEFAULT_ARCHIVE_FOLDER_NAME: 'S&S_Portfolio_Snapshots',

  SYS_SHEETS: {
    SNAPSHOTS: '_SYS_SNAPSHOTS',
    USERS: '_SYS_USERS',
    CATEGORY_ACCESS: '_SYS_CATEGORY_ACCESS'
  },

  ROWS: {
    TOTALS: 1,
    CAT_L1: 2,
    CAT_L2: 3,
    HEADERS: 4,
    DATA_START: 5
  },
  DROPDOWN_SCAN_ROWS: 8,
  PREVIEW_ROWS: 10,
  ROW_CHUNK_ROWS: 1000,

  // Second tab of the workbook: one row per budget line of a topic, same header
  // layout as the master tab (row 2 category, row 3 sub-category, row 4 titles).
  BUDGET_TAB: {
    ALIASES: ['BUDGET', 'Budget', 'Budget lines', 'Topics Budget'],
    // The line type of the tab is its "Type" column (NRC OPEX, NRC CAPEX…):
    // a new topic gets one line per Type choice, and each Type a topic has
    // keeps at least one line. Found by its row-4 title, wherever it sits.
    LINE_TYPE_HEADER_RE: /^((budget|line)\s*)?type$/i,
    SCAN_ROWS: 8
  },

  // FAQ tab: rows 2 and 3 hold "FAQ", row 4 the titles user, Timestamp,
  // Question, Answer; one question per row from row 5. Columns found by title.
  // "Footprint" tab: where a topic is deployed. Same layout as BUDGET (row 2
  // "FOOTPRINT", row 4 titles Topic ID S&S, Region, Country, Entity, Site,
  // Deployment date); one row per site, any number per topic. No line type.
  // It replaces the Region / Country / Entity / Site columns of the master tab,
  // which stay in place until they are deleted from the sheet by hand.
  FOOTPRINT_TAB: {
    ALIASES: ['Footprint', 'FOOTPRINT'],
    SCAN_ROWS: 8
  },

  FAQ_TAB: {
    ALIASES: ['FAQ', 'Faq'],
    MAX_QUESTION: 2000,
    MAX_ANSWER: 10000
  },
  ROW_PROBE_SPAN: 2000,

  MILESTONES: [
    { id: 'REQUEST', label: 'request', period: 'Before OP',                 order: 0 },
    { id: 'OP',      label: 'OP',      period: 'January',                   order: 1 },
    { id: 'FC1',     label: 'FC1',     period: 'February • Call For Proj.', order: 2 },
    { id: 'FC2',     label: 'FC2',     period: 'May',                       order: 3 },
    { id: 'FC3',     label: 'FC3',     period: 'July',                      order: 4 },
    { id: 'LANDING', label: 'Landing', period: 'October',                   order: 5 }
  ],

  DEFAULT_3DIGITS: ['ESA', 'EST', 'ESV', 'ESX', 'ESL', 'ESP'],
  CACHE_TTL_SECONDS: 21600,
  LIVE_CACHE_TTL_SECONDS: 21600,
  META_CACHE_TTL_SECONDS: 21600
});

// Part of every cache name. Bump it whenever Code.gs changes how the sheet is
// read (roles, money columns, field types, BUDGET columns…): caches written by
// an older Code.gs are then ignored, so a new paste takes effect at once even
// when the sheet's header rows have not changed.
const CACHE_VERSION = 'V7';
const PREVIOUS_PROP_SCHEMA_KEYS = ['PROP_SCHEMA_V6_' + APP_CONFIG.MASTER_SPREADSHEET_ID];

const CACHE_KEYS = Object.freeze({
  INIT_OK: 'SYS_INIT_OK_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  SYS_META: 'SYS_META_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  LIVE_SCHEMA: 'LIVE_SCHEMA_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  PROP_SCHEMA: 'PROP_SCHEMA_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  LIVE_TAB: 'LIVE_TAB_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  LAST_WRITE_TS: 'LIVE_WRITE_TS_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  CATEGORY_ACCESS: 'CAT_ACCESS_SHEET_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  BUDGET_TAB: 'BUDGET_TAB_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  FOOTPRINT_TAB: 'FOOTPRINT_TAB_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID,
  FAQ_TAB: 'FAQ_TAB_' + CACHE_VERSION + '_' + APP_CONFIG.MASTER_SPREADSHEET_ID
});

function doGet() {
  // Stream HTML immediately without opening SpreadsheetApp here
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('S&S Topics Portfolio — 3Digit')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


// ============================================================================
// BLOCK 2: MULTI-CHUNK CACHE & PERSISTENT PROPERTIES HELPER (UTF-8 SAFE)
// ============================================================================
const CacheHelper = (() => {
  const CHUNK_SIZE = 42000;
  const MAX_CHUNKS = 120;
  const PROP_CHUNK_SIZE = 7500;
  const MAX_PROP_CHUNKS = 14;

  function getRaw(key) {
    try {
      return CacheService.getScriptCache().get(key);
    } catch (_) {
      return null;
    }
  }

  function putRaw(key, val, ttlSeconds) {
    try {
      CacheService.getScriptCache().put(key, String(val), ttlSeconds || APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
      return true;
    } catch (_) {
      return false;
    }
  }

  function getSmallJson(key) {
    try {
      const raw = CacheService.getScriptCache().get(key);
      return raw ? JSON.parse(raw) : null;
    } catch (_) {
      return null;
    }
  }

  function putSmallJson(key, obj, ttlSeconds) {
    try {
      CacheService.getScriptCache().put(key, JSON.stringify(obj), ttlSeconds || APP_CONFIG.META_CACHE_TTL_SECONDS);
      return true;
    } catch (_) {
      return false;
    }
  }

  function removeSmall(key) {
    try {
      CacheService.getScriptCache().remove(key);
    } catch (_) {}
  }

  function getJson(baseKey) {
    try {
      const cache = CacheService.getScriptCache();
      const metaRaw = cache.get(baseKey + '__META');
      if (!metaRaw) return null;
      const meta = JSON.parse(metaRaw);
      if (!meta.chunks) return null;
      let fullStr = '';
      for (let start = 0; start < meta.chunks; start += 20) {
        const keys = [];
        const end = Math.min(meta.chunks, start + 20);
        for (let i = start; i < end; i++) keys.push(baseKey + '__' + i);
        const map = cache.getAll(keys);
        for (let i = start; i < end; i++) {
          const part = map[baseKey + '__' + i];
          if (part == null) return null;
          fullStr += part;
        }
      }
      return JSON.parse(fullStr);
    } catch (_) {
      return null;
    }
  }

  function putJson(baseKey, dataObj, ttlSeconds) {
    try {
      const jsonStr = JSON.stringify(dataObj);
      const totalChunks = Math.ceil(jsonStr.length / CHUNK_SIZE) || 1;
      if (totalChunks > MAX_CHUNKS) return false;
      const cache = CacheService.getScriptCache();
      const ttl = ttlSeconds || APP_CONFIG.CACHE_TTL_SECONDS;
      // Hide the previous value until every piece is stored. One putAll of the
      // whole table is rejected once the pieces together pass the cache limit.
      cache.put(baseKey + '__META', JSON.stringify({ chunks: 0, ts: Date.now() }), ttl);
      for (let i = 0; i < totalChunks; i++) {
        cache.put(baseKey + '__' + i, jsonStr.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE), ttl);
      }
      cache.put(baseKey + '__META', JSON.stringify({ chunks: totalChunks, ts: Date.now() }), ttl);
      return true;
    } catch (_) {
      return false;
    }
  }

  function remove(baseKey) {
    try {
      const keys = [baseKey + '__META'];
      for (let i = 0; i < MAX_CHUNKS; i++) keys.push(baseKey + '__' + i);
      CacheService.getScriptCache().removeAll(keys);
    } catch (_) {}
  }

  function getPersistentJson(baseKey) {
    try {
      const props = PropertiesService.getScriptProperties();
      const all = props.getProperties();
      const metaRaw = all[baseKey + '__META'];
      if (!metaRaw) return null;
      const meta = JSON.parse(metaRaw);
      let fullStr = '';
      for (let i = 0; i < meta.chunks; i++) {
        const part = all[baseKey + '__' + i];
        if (part == null) return null;
        fullStr += part;
      }
      return JSON.parse(fullStr);
    } catch (_) {
      return null;
    }
  }

  function putPersistentJson(baseKey, dataObj) {
    try {
      const jsonStr = JSON.stringify(dataObj);
      const totalChunks = Math.ceil(jsonStr.length / PROP_CHUNK_SIZE);
      if (totalChunks > MAX_PROP_CHUNKS) return false;
      const props = PropertiesService.getScriptProperties();
      const entries = {};
      for (let i = 0; i < totalChunks; i++) {
        entries[baseKey + '__' + i] = jsonStr.slice(i * PROP_CHUNK_SIZE, (i + 1) * PROP_CHUNK_SIZE);
      }
      entries[baseKey + '__META'] = JSON.stringify({ chunks: totalChunks, ts: Date.now() });
      props.setProperties(entries, false);
      return true;
    } catch (_) {
      return false;
    }
  }

  function removePersistent(baseKey) {
    try {
      const props = PropertiesService.getScriptProperties();
      props.deleteProperty(baseKey + '__META');
      for (let i = 0; i < MAX_PROP_CHUNKS; i++) {
        props.deleteProperty(baseKey + '__' + i);
      }
    } catch (_) {}
  }

  return {
    getRaw,
    putRaw,
    getSmallJson,
    putSmallJson,
    removeSmall,
    getJson,
    putJson,
    remove,
    getPersistentJson,
    putPersistentJson,
    removePersistent
  };
})();


// ============================================================================
// BLOCK 3: AUTOMATIC SYSTEM INITIALIZATION & METADATA CACHE
// ============================================================================
const SysModule = (() => {
  let memoSS_ = null;

  function getMasterSpreadsheet() {
    if (!memoSS_) {
      memoSS_ = SpreadsheetApp.openById(APP_CONFIG.MASTER_SPREADSHEET_ID);
    }
    return memoSS_;
  }

  function getMasterUrl() {
    return 'https://docs.google.com/spreadsheets/d/' + APP_CONFIG.MASTER_SPREADSHEET_ID + '/edit';
  }

  function ensureInitialized(forceCheck) {
    const ss = getMasterSpreadsheet();
    if (!forceCheck && CacheHelper.getRaw(CACHE_KEYS.INIT_OK) === '1') {
      return ss;
    }
    ensureSnapshotsSheet_(ss);
    ensureUsersSheet_(ss);
    ensureCategoryAccessSheet_(ss);
    CacheHelper.putRaw(CACHE_KEYS.INIT_OK, '1', APP_CONFIG.CACHE_TTL_SECONDS);
    return ss;
  }

  function ensureSnapshotsSheet_(ss) {
    let sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
    if (!sheet) {
      sheet = ss.insertSheet(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
      const headers = ['MilestoneId', 'Label', 'Period', 'Order', 'Status', 'FileId', 'FileUrl', 'FrozenAt', 'FrozenBy'];
      const seedRows = APP_CONFIG.MILESTONES.map(m => [m.id, m.label, m.period, m.order, 'LOCKED', '', '', '', '']);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.getRange(2, 1, seedRows.length, headers.length).setValues(seedRows);
      sheet.hideSheet();
      return sheet;
    }

    const lastRow = sheet.getLastRow();
    const seen = {};
    if (lastRow >= 2) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 3).getDisplayValues();
      for (let i = 0; i < existing.length; i++) {
        const id = (existing[i][0] || '').trim().toUpperCase();
        if (id) seen[id] = true;
        const cfg = APP_CONFIG.MILESTONES.find(m => m.id === id);
        if (cfg && (existing[i][1] !== cfg.label || existing[i][2] !== cfg.period)) {
          sheet.getRange(i + 2, 2, 1, 2).setValues([[cfg.label, cfg.period]]);
        }
      }
    }
    APP_CONFIG.MILESTONES.forEach(cfg => {
      if (seen[cfg.id]) return;
      sheet.appendRow([cfg.id, cfg.label, cfg.period, cfg.order, 'LOCKED', '', '', '', '']);
    });
    return sheet;
  }

  function ensureUsersSheet_(ss) {
    let sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.USERS);
    if (!sheet) {
      sheet = ss.insertSheet(APP_CONFIG.SYS_SHEETS.USERS);
      const headers = ['Email', 'Role', 'Allowed3Digits', 'DisplayName', 'UpdatedAt'];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

      const ownerEmail = (Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
      const activeEmail = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
      const nowIso = new Date().toISOString();
      const seed = [];

      if (ownerEmail) seed.push([ownerEmail, 'ADMIN', 'ALL', formatNameFromEmail_(ownerEmail), nowIso]);
      if (activeEmail && activeEmail !== ownerEmail) {
        seed.push([activeEmail, 'ADMIN', 'ALL', formatNameFromEmail_(activeEmail), nowIso]);
      }
      if (seed.length > 0) {
        sheet.getRange(2, 1, seed.length, headers.length).setValues(seed);
      }
      sheet.hideSheet();
    }
    return sheet;
  }

  function ensureCategoryAccessSheet_(ss) {
    let sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS);
    if (!sheet) {
      sheet = ss.insertSheet(APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS);
      sheet.getRange(1, 1, 1, 3).setValues([['Category', 'Access', 'UpdatedAt']]).setFontWeight('bold');
      sheet.hideSheet();
    }
    return sheet;
  }

  function getOrCreateArchiveFolder() {
    if (APP_CONFIG.ARCHIVE_FOLDER_ID && APP_CONFIG.ARCHIVE_FOLDER_ID.trim() !== '') {
      return DriveApp.getFolderById(APP_CONFIG.ARCHIVE_FOLDER_ID.trim());
    }
    const props = PropertiesService.getScriptProperties();
    const savedId = props.getProperty('SYS_ARCHIVE_FOLDER_ID');
    if (savedId) {
      try {
        const existing = DriveApp.getFolderById(savedId);
        if (!existing.isTrashed()) return existing;
      } catch (_) {}
    }
    const iter = DriveApp.getFoldersByName(APP_CONFIG.DEFAULT_ARCHIVE_FOLDER_NAME);
    const folder = iter.hasNext() ? iter.next() : DriveApp.createFolder(APP_CONFIG.DEFAULT_ARCHIVE_FOLDER_NAME);
    props.setProperty('SYS_ARCHIVE_FOLDER_ID', folder.getId());
    return folder;
  }

  function getArchiveFolderUrlSafe() {
    const props = PropertiesService.getScriptProperties();
    const id = (APP_CONFIG.ARCHIVE_FOLDER_ID || props.getProperty('SYS_ARCHIVE_FOLDER_ID') || '').trim();
    return id ? ('https://drive.google.com/drive/folders/' + id) : '';
  }

  function sheetAliasHit_(sheet) {
    if (!sheet || !sheet.getName) return false;
    const name = String(sheet.getName() || '').trim().toLowerCase();
    const aliases = APP_CONFIG.MAIN_SHEET_ALIASES || [];
    for (let i = 0; i < aliases.length; i++) {
      if (String(aliases[i] || '').trim().toLowerCase() === name) return true;
    }
    return false;
  }

  function resolveMainSheet(ss) {
    if (!ss || !ss.getSheets) return null;
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === APP_CONFIG.MAIN_SHEET_GID) return sheets[i];
    }
    for (let i = 0; i < sheets.length; i++) {
      if (sheetAliasHit_(sheets[i])) return sheets[i];
    }
    return null;
  }

  function isMainSheet(sheet) {
    if (!sheet) return false;
    if (sheet.getSheetId() === APP_CONFIG.MAIN_SHEET_GID) return true;
    return sheetAliasHit_(sheet);
  }

  function getSystemMeta(forceRefresh, ssOpt) {
    if (!forceRefresh) {
      const cached = CacheHelper.getSmallJson(CACHE_KEYS.SYS_META);
      if (cached && Array.isArray(cached.milestones) && Array.isArray(cached.users)) {
        return { ...cached, _fromCache: true };
      }
    }
    const ss = ssOpt || ensureInitialized(Boolean(forceRefresh));
    const mainSheet = resolveMainSheet(ss);
    const meta = {
      spreadsheetTitle: ss.getName(),
      mainSheetName: mainSheet ? mainSheet.getName() : APP_CONFIG.MAIN_SHEET_NAME,
      milestones: SnapshotModule.readMilestonesFromSheet(ss),
      users: AuthModule.readUsersFromSheet(ss)
    };
    CacheHelper.putSmallJson(CACHE_KEYS.SYS_META, meta, APP_CONFIG.META_CACHE_TTL_SECONDS);
    return { ...meta, _fromCache: false };
  }

  function invalidateSystemMeta() {
    CacheHelper.removeSmall(CACHE_KEYS.SYS_META);
  }

  function formatNameFromEmail_(email) {
    if (!email) return 'User';
    const local = email.split('@')[0] || email;
    return local
      .replace(/\.external$/i, '')
      .split(/[._-]/)
      .filter(Boolean)
      .map(p => p.charAt(0).toUpperCase() + p.slice(1).toLowerCase())
      .join(' ');
  }

  return {
    getMasterSpreadsheet,
    getMasterUrl,
    ensureInitialized,
    getOrCreateArchiveFolder,
    getArchiveFolderUrlSafe,
    getSystemMeta,
    invalidateSystemMeta,
    formatNameFromEmail: formatNameFromEmail_,
    resolveMainSheet,
    isMainSheet
  };
})();

// ============================================================================
// BLOCK 4: AUTHENTICATION, 3DIGIT PERMISSIONS & "DEMO SETTINGS" SIMULATION
// ============================================================================
const AuthModule = (() => {
  const DEMO_PROP_PREFIX = 'DEMO_OVERRIDE::';

  function readUsersFromSheet(ssOpt) {
    let ss = ssOpt || SysModule.ensureInitialized();
    let sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.USERS);
    if (!sheet) {
      ss = SysModule.ensureInitialized(true);
      sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.USERS);
    }
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const data = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
    const result = [];
    for (let i = 0; i < data.length; i++) {
      const email = (data[i][0] || '').trim().toLowerCase();
      if (!email) continue;
      const role = (data[i][1] || 'VIEWER').trim().toUpperCase();
      const raw3d = (data[i][2] || '').trim().toUpperCase();
      const allowed3Digits = raw3d ? raw3d.split(/[,;|]/).map(s => s.trim()).filter(Boolean) : [];
      result.push({
        email,
        role,
        allowed3Digits,
        displayName: (data[i][3] || '').trim() || SysModule.formatNameFromEmail(email),
        updatedAt: data[i][4] || ''
      });
    }
    return result;
  }

  function listAllUsers(ssOpt, forceRefresh) {
    if (!ssOpt && !forceRefresh) {
      return SysModule.getSystemMeta(false).users;
    }
    return readUsersFromSheet(ssOpt);
  }

  function getRealUser_(ssOpt, preloadedUsers) {
    const activeEmail = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    const effectiveEmail = (Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
    const email = activeEmail || effectiveEmail || 'guest@airbus.com';

    const users = preloadedUsers || listAllUsers(ssOpt, false);
    const match = users.find(u => u.email === email);

    // The deployment owner retains their real ADMIN identity
    if (effectiveEmail && email === effectiveEmail) {
      return {
        email,
        displayName: (match && match.displayName) || SysModule.formatNameFromEmail(email),
        role: 'ADMIN',
        isAdmin: true,
        allowed3Digits: ['ALL']
      };
    }

    if (!match) {
      return {
        email,
        displayName: SysModule.formatNameFromEmail(email),
        role: 'VIEWER',
        isAdmin: false,
        allowed3Digits: []
      };
    }

    const role = (match.role || 'VIEWER').toUpperCase();
    const isAdmin = role === 'ADMIN';
    return {
      email: match.email,
      displayName: match.displayName || SysModule.formatNameFromEmail(match.email),
      role,
      isAdmin,
      allowed3Digits: isAdmin ? ['ALL'] : match.allowed3Digits
    };
  }

  function getAuthContext(ssOpt, preloadedUsers) {
    const realUser = getRealUser_(ssOpt, preloadedUsers);
    let demoOverride = null;
    const raw = PropertiesService.getScriptProperties().getProperty(DEMO_PROP_PREFIX + realUser.email);
    if (raw) {
      try {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.active) demoOverride = parsed;
      } catch (_) {}
    }

    if (!demoOverride) {
      return {
        realUser,
        effectiveUser: { ...realUser, isDemoMode: false },
        demoOverride: { active: false, role: 'ADMIN', allowed3Digits: ['ALL'] }
      };
    }

    const simRole = ['ADMIN', 'EDITOR', 'VIEWER'].includes(demoOverride.role) ? demoOverride.role : 'VIEWER';
    const simIsAdmin = simRole === 'ADMIN';
    const sim3d = simIsAdmin
      ? ['ALL']
      : (simRole === 'VIEWER' ? [] : (Array.isArray(demoOverride.allowed3Digits) ? demoOverride.allowed3Digits : []));

    return {
      realUser,
      effectiveUser: {
        email: realUser.email,
        displayName: realUser.displayName,
        role: simRole,
        isAdmin: simIsAdmin,
        allowed3Digits: sim3d,
        isDemoMode: true
      },
      demoOverride: {
        active: true,
        role: simRole,
        allowed3Digits: sim3d
      }
    };
  }

  function setDemoOverride(ssOpt, config) {
    const realUser = getRealUser_(ssOpt);
    const propKey = DEMO_PROP_PREFIX + realUser.email;
    const props = PropertiesService.getScriptProperties();

    if (!config || !config.active || config.role === 'RESET') {
      props.deleteProperty(propKey);
      return getAuthContext(ssOpt);
    }

    const role = ['ADMIN', 'EDITOR', 'VIEWER'].includes(String(config.role || '').toUpperCase())
      ? String(config.role).toUpperCase()
      : 'EDITOR';

    let list3d = Array.isArray(config.allowed3Digits)
      ? config.allowed3Digits
      : String(config.allowed3Digits || '').split(/[,;|]/);
    list3d = list3d.map(s => String(s).trim().toUpperCase()).filter(Boolean);

    if (role === 'EDITOR' && list3d.length === 0) {
      throw new Error('Select at least one 3Digit scope to simulate the EDITOR role (or choose VIEWER).');
    }

    props.setProperty(propKey, JSON.stringify({
      active: true,
      role,
      allowed3Digits: role === 'ADMIN' ? ['ALL'] : (role === 'VIEWER' ? [] : list3d)
    }));

    return getAuthContext(ssOpt);
  }

  function canEdit3Digit(user, target3Digit) {
    if (!user) return false;
    if (user.isAdmin || user.role === 'ADMIN') return true;
    if (user.role !== 'EDITOR') return false;
    const cleanTarget = String(target3Digit || '').trim().toUpperCase();
    if (!cleanTarget) return false;
    return user.allowed3Digits.includes('ALL') || user.allowed3Digits.includes(cleanTarget);
  }

  function requireEffectiveAdmin(user) {
    if (!user || !user.isAdmin) {
      throw new Error(
        user && user.isDemoMode
          ? 'Action blocked because you are simulating a non-Admin profile. Switch back to ADMIN via "Demo Settings".'
          : 'Access denied: action restricted to Administrators.'
      );
    }
  }

  function parseUsersGrid_(rows) {
    const result = [];
    for (let i = 0; i < (rows || []).length; i++) {
      const r = rows[i] || [];
      const email = String(r[0] || '').trim().toLowerCase();
      if (!email) continue;
      const role = String(r[1] || 'VIEWER').trim().toUpperCase();
      const raw3d = String(r[2] || '').trim().toUpperCase();
      const allowed3Digits = raw3d ? raw3d.split(/[,;|]/).map(s => s.trim()).filter(Boolean) : [];
      result.push({
        email,
        role,
        allowed3Digits,
        displayName: String(r[3] || '').trim() || SysModule.formatNameFromEmail(email),
        updatedAt: r[4] || ''
      });
    }
    return result;
  }

  function syncUsersToMetaCache_(updatedUsers) {
    const cachedMeta = CacheHelper.getSmallJson(CACHE_KEYS.SYS_META);
    if (cachedMeta && Array.isArray(cachedMeta.milestones)) {
      cachedMeta.users = updatedUsers;
      CacheHelper.putSmallJson(CACHE_KEYS.SYS_META, cachedMeta, APP_CONFIG.META_CACHE_TTL_SECONDS);
    } else {
      SysModule.invalidateSystemMeta();
    }
  }

  function normalizeUserRecord_(record) {
    const email = String((record && record.email) || '').trim().toLowerCase();
    if (!email || email.indexOf('@') === -1) throw new Error('Invalid email address.');

    const role = ['ADMIN', 'EDITOR', 'VIEWER'].includes(String((record && record.role) || '').toUpperCase())
      ? String(record.role).toUpperCase()
      : 'EDITOR';

    let raw3d = Array.isArray(record && record.allowed3Digits)
      ? record.allowed3Digits.join(',')
      : String((record && record.allowed3Digits) || '');
    raw3d = raw3d.toUpperCase().split(/[,;|]/).map(s => s.trim()).filter(Boolean).join(',');
    if (role === 'ADMIN') raw3d = 'ALL';
    if (role === 'VIEWER') raw3d = '';

    const displayName = String((record && record.displayName) || '').trim() || SysModule.formatNameFromEmail(email);
    const nowIso = new Date().toISOString();
    return { email: email, role: role, raw3d: raw3d, newRow: [email, role, raw3d, displayName, nowIso] };
  }

  function upsertUser(adminUser, record) {
    return upsertUsers(adminUser, [record]);
  }

  function upsertUsers(adminUser, records) {
    requireEffectiveAdmin(adminUser);
    const list = Array.isArray(records) ? records : [];
    if (!list.length) throw new Error('Add at least one person.');

    const prepared = [];
    const seen = {};
    for (let i = 0; i < list.length; i++) {
      const row = normalizeUserRecord_(list[i]);
      if (seen[row.email]) throw new Error('Duplicate email: ' + row.email);
      seen[row.email] = true;
      prepared.push(row);
    }

    const nowIso = new Date().toISOString();
    for (let i = 0; i < prepared.length; i++) prepared[i].newRow[4] = nowIso;

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      throw new Error('Another user operation is in progress. Please retry in a few seconds.');
    }

    try {
      // Fast path (~350ms): read & write _SYS_USERS via Sheets REST API v4 without opening SpreadsheetApp
      if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets) {
        try {
          const ssId = APP_CONFIG.MASTER_SPREADSHEET_ID;
          const qUsers = "'" + APP_CONFIG.SYS_SHEETS.USERS.replace(/'/g, "''") + "'";
          const getRes = Sheets.Spreadsheets.Values.get(ssId, qUsers + '!A2:E1000', {
            valueRenderOption: 'FORMATTED_VALUE'
          });
          const rows = (getRes && getRes.values) ? getRes.values : [];

          const toAppend = [];
          for (let p = 0; p < prepared.length; p++) {
            const row = prepared[p];
            let foundIdx = -1;
            for (let i = 0; i < rows.length; i++) {
              if (String((rows[i] && rows[i][0]) || '').trim().toLowerCase() === row.email) {
                foundIdx = i;
                break;
              }
            }
            if (foundIdx !== -1) {
              const sheetRowNum = foundIdx + 2;
              Sheets.Spreadsheets.Values.update(
                { values: [row.newRow] },
                ssId,
                qUsers + '!A' + sheetRowNum + ':E' + sheetRowNum,
                { valueInputOption: 'RAW' }
              );
              rows[foundIdx] = row.newRow;
            } else {
              toAppend.push(row.newRow);
              rows.push(row.newRow);
            }
          }
          if (toAppend.length) {
            Sheets.Spreadsheets.Values.append(
              { values: toAppend },
              ssId,
              qUsers + '!A1:E1',
              { valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS' }
            );
          }

          const updatedUsers = parseUsersGrid_(rows);
          syncUsersToMetaCache_(updatedUsers);
          return updatedUsers;
        } catch (fastErr) {
          console.warn('[AuthModule.upsertUser fast path fallback]', fastErr);
        }
      }

      // Fallback path via SpreadsheetApp
      const ss = SysModule.ensureInitialized();
      const sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.USERS);
      const lastRow = sheet.getLastRow();

      const emailToRow = {};
      if (lastRow >= 2) {
        const emails = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
        for (let i = 0; i < emails.length; i++) {
          const existingEmail = (emails[i][0] || '').trim().toLowerCase();
          if (existingEmail) emailToRow[existingEmail] = i + 2;
        }
      }
      for (let p = 0; p < prepared.length; p++) {
        const row = prepared[p];
        const sheetRow = emailToRow[row.email];
        if (sheetRow) sheet.getRange(sheetRow, 1, 1, 5).setValues([row.newRow]);
        else sheet.appendRow(row.newRow);
      }
      const updated = readUsersFromSheet(ss);
      syncUsersToMetaCache_(updated);
      return updated;
    } finally {
      lock.releaseLock();
    }
  }

  function deleteUser(adminUser, targetEmail) {
    requireEffectiveAdmin(adminUser);
    const cleanTarget = String(targetEmail || '').trim().toLowerCase();
    if (!cleanTarget) throw new Error('Missing email address.');
    if (cleanTarget === adminUser.email) {
      throw new Error('You cannot delete your own Administrator account.');
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      throw new Error('Another user operation is in progress. Please retry in a few seconds.');
    }

    try {
      // Fast path (~400ms): delete matching row(s) via Sheets API v4 batchUpdate
      if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets) {
        try {
          const ssId = APP_CONFIG.MASTER_SPREADSHEET_ID;
          const ssMeta = Sheets.Spreadsheets.get(ssId, {
            fields: 'sheets(properties(sheetId,title))'
          });
          const userSheetObj = ((ssMeta && ssMeta.sheets) || []).find(
            s => s.properties && s.properties.title === APP_CONFIG.SYS_SHEETS.USERS
          );

          if (userSheetObj) {
            const qUsers = "'" + APP_CONFIG.SYS_SHEETS.USERS.replace(/'/g, "''") + "'";
            const getRes = Sheets.Spreadsheets.Values.get(ssId, qUsers + '!A2:E1000', {
              valueRenderOption: 'FORMATTED_VALUE'
            });
            const rows = (getRes && getRes.values) ? getRes.values : [];
            const requests = [];

            for (let i = rows.length - 1; i >= 0; i--) {
              if (String((rows[i] && rows[i][0]) || '').trim().toLowerCase() === cleanTarget) {
                requests.push({
                  deleteDimension: {
                    range: {
                      sheetId: userSheetObj.properties.sheetId,
                      dimension: 'ROWS',
                      startIndex: i + 1,
                      endIndex: i + 2
                    }
                  }
                });
                rows.splice(i, 1);
              }
            }

            if (requests.length > 0) {
              Sheets.Spreadsheets.batchUpdate({ requests }, ssId);
            }

            const updatedUsers = parseUsersGrid_(rows);
            syncUsersToMetaCache_(updatedUsers);
            return updatedUsers;
          }
        } catch (fastErr) {
          console.warn('[AuthModule.deleteUser fast path fallback]', fastErr);
        }
      }

      // Fallback path via SpreadsheetApp
      const ss = SysModule.ensureInitialized();
      const sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.USERS);
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) return [];

      const emails = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = emails.length - 1; i >= 0; i--) {
        if ((emails[i][0] || '').trim().toUpperCase() === cleanTarget.toUpperCase()) {
          sheet.deleteRow(i + 2);
        }
      }
      const updated = readUsersFromSheet(ss);
      syncUsersToMetaCache_(updated);
      return updated;
    } finally {
      lock.releaseLock();
    }
  }

  return {
    readUsersFromSheet,
    getAuthContext,
    setDemoOverride,
    canEdit3Digit,
    requireEffectiveAdmin,
    listAllUsers,
    upsertUser,
    upsertUsers,
    deleteUser
  };
})();

const CategoryAccess = (() => {
  const LEGACY_PROP = 'CAT_ACCESS_V1';

  function normalizeMode(mode) {
    const value = String(mode || '').trim().toUpperCase();
    if (value === 'VIEW' || value === 'ADMIN') return value;
    return 'EDIT';
  }

  function cleanMap(input) {
    const clean = {};
    const source = input && typeof input === 'object' && !Array.isArray(input) ? input : {};
    Object.keys(source).forEach(title => {
      const key = String(title || '').trim();
      if (!key) return;
      const mode = normalizeMode(source[title]);
      if (mode !== 'EDIT') clean[key] = mode;
    });
    return clean;
  }

  function parseRows(rows) {
    const clean = {};
    (rows || []).forEach(row => {
      const title = String((row && row[0]) || '').trim();
      if (!title) return;
      const mode = normalizeMode(row[1]);
      if (mode !== 'EDIT') clean[title] = mode;
    });
    return clean;
  }

  function remember_(map) {
    CacheHelper.putSmallJson(CACHE_KEYS.CATEGORY_ACCESS, { ready: true, map: map }, APP_CONFIG.META_CACHE_TTL_SECONDS);
  }

  function forgetLegacy_() {
    try {
      const props = PropertiesService.getScriptProperties();
      if (props.getProperty(LEGACY_PROP) != null) props.deleteProperty(LEGACY_PROP);
    } catch (_) {}
  }

  function readLegacy_() {
    try {
      const raw = PropertiesService.getScriptProperties().getProperty(LEGACY_PROP);
      if (!raw) return {};
      return cleanMap(JSON.parse(raw));
    } catch (_) {
      return {};
    }
  }

  function readStored_() {
    const title = APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS;
    if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets) {
      try {
        const ssId = APP_CONFIG.MASTER_SPREADSHEET_ID;
        const ssMeta = Sheets.Spreadsheets.get(ssId, { fields: 'sheets(properties(title))' });
        const found = ((ssMeta && ssMeta.sheets) || []).some(
          s => s.properties && s.properties.title === title
        );
        if (!found) return null;
        const quoted = "'" + title.replace(/'/g, "''") + "'!A2:B500";
        const got = Sheets.Spreadsheets.Values.get(ssId, quoted, { valueRenderOption: 'FORMATTED_VALUE' });
        return parseRows((got && got.values) || []);
      } catch (err) {
        console.warn('[CategoryAccess sheet]', err);
      }
    }
    const ss = SysModule.ensureInitialized(true);
    const sheet = ss.getSheetByName(title);
    if (!sheet) return null;
    return readSheet_(sheet);
  }

  function readSheet_(sheet) {
    const last = sheet.getLastRow();
    if (last < 2) return {};
    return parseRows(sheet.getRange(2, 1, last - 1, 2).getValues());
  }

  function readMap() {
    const cached = CacheHelper.getSmallJson(CACHE_KEYS.CATEGORY_ACCESS);
    if (cached && cached.ready && cached.map && typeof cached.map === 'object' && !Array.isArray(cached.map)) {
      return cached.map;
    }

    let stored = readStored_();
    if (stored === null) {
      const ss = SysModule.ensureInitialized(true);
      const sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS);
      stored = sheet ? readSheet_(sheet) : {};
    }
    const legacy = readLegacy_();
    if (stored && Object.keys(stored).length) {
      forgetLegacy_();
      remember_(stored);
      return stored;
    }
    if (Object.keys(legacy).length) return writeMap(legacy);
    const empty = stored || {};
    remember_(empty);
    return empty;
  }

  function writeMap(input) {
    const clean = cleanMap(input);
    const ss = SysModule.ensureInitialized(true);
    const sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS);
    const nowIso = new Date().toISOString();
    const rows = Object.keys(clean).map(title => [title, clean[title], nowIso]);
    const last = sheet.getLastRow();
    const height = Math.max(last - 1, rows.length);
    if (height > 0) {
      const block = [];
      for (let i = 0; i < height; i++) block.push(rows[i] || ['', '', '']);
      sheet.getRange(2, 1, height, 3).setValues(block);
    }
    forgetLegacy_();
    remember_(clean);
    return clean;
  }

  function modeFor(title, map) {
    const src = map || readMap();
    return normalizeMode(src[String(title || '').trim()]);
  }

  function canEdit(user, title, map) {
    const mode = modeFor(title, map);
    if (mode === 'VIEW') return false;
    if (mode === 'ADMIN') return Boolean(user && (user.isAdmin || user.role === 'ADMIN'));
    return true;
  }

  function assertCanEdit(user, col, map) {
    if (!col || canEdit(user, col.catL1, map)) return;
    const label = col.catL1 || 'Untitled';
    if (modeFor(col.catL1, map) === 'VIEW') throw new Error('Category "' + label + '" is view only.');
    throw new Error('Category "' + label + '" can only be edited by an administrator.');
  }

  return { readMap, writeMap, modeFor, canEdit, assertCanEdit };
})();

// ============================================================================
// BLOCK 5: DYNAMIC SCHEMA PARSER (PERSISTENT HEADER FINGERPRINT + VALIDATIONS)
// ============================================================================
const SchemaModule = (() => {

  const ROLE_MATCHERS = [
    { role: 'ID', re: /^(topic|project)\s*id(\s*s&s)?$/i },
    { role: 'TOPIC_TYPE', re: /^((topic|project)\s*type|type)$/i },
    { role: 'NAME', re: /^((topic|project)\s*(name|title)|topic|project)$/i },
    { role: 'DESC', re: /^(topic|project)\s*description$/i },
    { role: 'OWNER_3D', re: /^dpt\s*owner\s*3d$/i },
    { role: 'DPT_OWNER', re: /^dpt\s*owner$/i },
    { role: 'FORUM', re: /^forum$/i },
    { role: 'FUNDING_L1', re: /^funding(\s*(level|lvl)\.?\s*1)?$/i },
    { role: 'FUNDING_L2', re: /^funding\s*(level|lvl)\.?\s*2$/i },
    { role: 'PM', re: /^(project|topic)\s*manager$/i },
    { role: 'FOCAL', re: /^focal\s*point$/i },
    { role: 'STATUS', re: /^internal\s*status\b/i },
    { role: 'SCORE_VAL', re: /^score\s*\/?\s*100$/i },
    { role: 'SCORE_PRIO', re: /^score\s*priority$/i },
    { role: 'GROUP', re: /^group$/i }
  ];

  function matchRole_(baseLabel, assignedRoles) {
    for (let i = 0; i < ROLE_MATCHERS.length; i++) {
      const rule = ROLE_MATCHERS[i];
      if (assignedRoles.has(rule.role)) continue;
      if (rule.re.test(baseLabel)) return rule.role;
    }
    return null;
  }

  function colIndexToLetter(colIdxZeroBased) {
    let temp;
    let letter = '';
    let col = colIdxZeroBased + 1;
    while (col > 0) {
      temp = (col - 1) % 26;
      letter = String.fromCharCode(temp + 65) + letter;
      col = (col - temp - 1) / 26;
    }
    return letter;
  }

  function cleanText_(val) {
    return String(val || '').replace(/\r?\n/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function padCleanRow_(rowArr, lastCol) {
    const out = new Array(lastCol);
    for (let c = 0; c < lastCol; c++) {
      out[c] = cleanText_(rowArr && rowArr[c] != null ? rowArr[c] : '');
    }
    return out;
  }

  function computeHeaderSig(lastCol, rawRowL1, rawRowL2, rawRowHeaders, merges1Based) {
    const l1 = padCleanRow_(rawRowL1, lastCol);
    const l2 = padCleanRow_(rawRowL2, lastCol);
    const h = padCleanRow_(rawRowHeaders, lastCol);

    const mergeTokens = [];
    for (let m = 0; m < (merges1Based || []).length; m++) {
      const mg = merges1Based[m];
      if (mg.rEnd >= APP_CONFIG.ROWS.CAT_L1 && mg.rStart <= APP_CONFIG.ROWS.HEADERS && mg.cEnd >= 1 && mg.cStart <= lastCol) {
        mergeTokens.push(mg.rStart + ':' + mg.cStart + '-' + mg.rEnd + ':' + mg.cEnd);
      }
    }
    mergeTokens.sort();

    return lastCol + '::' + l1.join('|') + '::' + l2.join('|') + '::' + h.join('|') + '::' + mergeTokens.join(',');
  }

  function getCachedLiveSchema(expectedHeaderSig) {
    const memCached = CacheHelper.getJson(CACHE_KEYS.LIVE_SCHEMA);
    if (memCached && memCached.headerSig === expectedHeaderSig && Array.isArray(memCached.schema)) {
      return packCachedSchema_(memCached, expectedHeaderSig);
    }
    const propCached = CacheHelper.getPersistentJson(CACHE_KEYS.PROP_SCHEMA);
    if (propCached && propCached.headerSig === expectedHeaderSig && Array.isArray(propCached.schema)) {
      CacheHelper.putJson(CACHE_KEYS.LIVE_SCHEMA, propCached, APP_CONFIG.CACHE_TTL_SECONDS);
      return packCachedSchema_(propCached, expectedHeaderSig);
    }
    // Rebuilt from the sheet: drop the copy an older Code.gs left in the script properties.
    if (!propCached) PREVIOUS_PROP_SCHEMA_KEYS.forEach(key => CacheHelper.removePersistent(key));
    return null;
  }

  function packCachedSchema_(cached, expectedHeaderSig) {
    return {
      schema: cached.schema,
      categories: cached.categories,
      headerSig: expectedHeaderSig,
      missingRoles: cached.missingRoles || [],
      validationSig: cached.validationSig || ''
    };
  }

  function validationSignature_(colOptions, validationTypes) {
    const parts = [];
    const n = Math.max((colOptions && colOptions.length) || 0, (validationTypes && validationTypes.length) || 0);
    for (let c = 0; c < n; c++) {
      const opts = colOptions && colOptions[c];
      const kind = (validationTypes && validationTypes[c]) || '';
      const list = (opts && opts.length) ? opts.join('\u0001') : '';
      if (!list && !kind) continue;
      parts.push(c + '=' + kind + ':' + list);
    }
    return parts.join('\u0002');
  }

  function sameOptionList_(left, right) {
    const a = (left && left.length) ? left : null;
    const b = (right && right.length) ? right : null;
    if (!a && !b) return true;
    if (!a || !b || a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
      if (a[i] !== b[i]) return false;
    }
    return true;
  }

  function applyDropdownRules(schemaPack, colOptions, validationTypes, validationSig) {
    const schema = (schemaPack.schema || []).map(col => {
      const opts = (colOptions && colOptions[col.idx] && colOptions[col.idx].length) ? colOptions[col.idx] : null;
      const valType = (validationTypes && validationTypes[col.idx]) || '';
      const finMeta = col.finYear ? { year: col.finYear, metric: col.finMetric } : null;
      const fieldType = detectFieldType_(col.label, finMeta, opts, valType);
      if (col.type === fieldType && sameOptionList_(col.options, opts)) return col;
      const next = {};
      for (const key in col) next[key] = col[key];
      next.type = fieldType;
      next.options = opts;
      return next;
    });
    const packed = {
      schema,
      categories: schemaPack.categories,
      headerSig: schemaPack.headerSig,
      missingRoles: schemaPack.missingRoles || [],
      validationSig: validationSig || ''
    };
    CacheHelper.putJson(CACHE_KEYS.LIVE_SCHEMA, packed, APP_CONFIG.CACHE_TTL_SECONDS);
    CacheHelper.putPersistentJson(CACHE_KEYS.PROP_SCHEMA, packed);
    return packed;
  }

  function resolveCategoriesAndHeaders_(lastCol, topVals, merges1Based) {
    const topRowsCount = APP_CONFIG.ROWS.HEADERS;
    const catL1 = padCleanRow_(topVals[APP_CONFIG.ROWS.CAT_L1 - 1], lastCol);
    const catL2 = padCleanRow_(topVals[APP_CONFIG.ROWS.CAT_L2 - 1], lastCol);
    const rawColNames = padCleanRow_(topVals[APP_CONFIG.ROWS.HEADERS - 1], lastCol);

    for (let m = 0; m < merges1Based.length; m++) {
      const mg = merges1Based[m];
      if (mg.rEnd < APP_CONFIG.ROWS.CAT_L1 || mg.rStart > APP_CONFIG.ROWS.HEADERS) continue;
      const cStart = Math.max(0, mg.cStart - 1);
      const cEnd = Math.min(mg.cEnd - 1, lastCol - 1);
      const topRowIdx = mg.rStart - 1;
      const topVal = (topRowIdx >= 0 && topRowIdx < topRowsCount && topVals[topRowIdx])
        ? cleanText_(topVals[topRowIdx][cStart])
        : '';
      if (!topVal) continue;

      for (let r = mg.rStart; r <= mg.rEnd; r++) {
        for (let c = cStart; c <= cEnd; c++) {
          if (r === APP_CONFIG.ROWS.CAT_L1) catL1[c] = topVal;
          if (r === APP_CONFIG.ROWS.CAT_L2) catL2[c] = topVal;
        }
      }
    }

    const firstRealCatL1 = catL1.find(Boolean) || 'TOPIC BASICS';
    for (let c = 0; c < lastCol; c++) {
      if (!catL1[c]) catL1[c] = c > 0 ? catL1[c - 1] : firstRealCatL1;
      if (!catL2[c] && c > 0 && catL1[c] === catL1[c - 1]) catL2[c] = catL2[c - 1];
    }

    for (let c = 0; c < lastCol; c++) {
      if (catL2[c] && catL2[c].toUpperCase() === catL1[c].toUpperCase()) catL2[c] = '';
    }

    return { catL1, catL2, rawColNames };
  }

  function assembleSchemaObjects_(lastCol, catL1, catL2, rawColNames, colOptions, validationTypes, isTemplateFormula, formulaRefRow, isReadOnlySnapshot) {
    const seenKeys = {};
    const schema = [];
    const categoriesMap = new Map();
    const assignedRoles = new Set();

    for (let c = 0; c < lastCol; c++) {
      const letter = colIndexToLetter(c);
      const baseLabel = rawColNames[c] || ('Column ' + letter);

      let uniqueKey = baseLabel;
      if (seenKeys[baseLabel]) {
        seenKeys[baseLabel] += 1;
        uniqueKey = baseLabel + ' #' + seenKeys[baseLabel];
      } else {
        seenKeys[baseLabel] = 1;
      }

      const l1 = catL1[c];
      const l2 = catL2[c] || '';
      const matchedRole = matchRole_(baseLabel, assignedRoles);
      if (matchedRole) assignedRoles.add(matchedRole);
      const isPrimaryKey = matchedRole === 'ID';
      const is3DigitKey = matchedRole === 'OWNER_3D';
      const finMeta = detectFinancialMeta_(l1, l2, baseLabel);
      const optsForCol = colOptions ? colOptions[c] : null;
      const valTypeForCol = validationTypes ? validationTypes[c] : '';
      const fieldType = detectFieldType_(baseLabel, finMeta, optsForCol, valTypeForCol);

      schema.push({
        idx: c,
        colLetter: letter,
        key: uniqueKey,
        label: baseLabel,
        role: matchedRole || null,
        catL1: l1,
        catL2: l2,
        type: fieldType,
        options: optsForCol || null,
        isTemplateFormula: isTemplateFormula ? Boolean(isTemplateFormula[c]) : false,
        formulaRefRow: formulaRefRow ? (formulaRefRow[c] || 0) : 0,
        isPrimaryKey,
        is3DigitKey,
        isSnapshotReadOnly: Boolean(isReadOnlySnapshot),
        finYear: finMeta ? finMeta.year : null,
        finMetric: finMeta ? finMeta.metric : null
      });

      if (!categoriesMap.has(l1)) {
        categoriesMap.set(l1, {
          id: 'cat_' + categoriesMap.size,
          title: l1,
          subGroupsMap: new Map()
        });
      }
      const catEntry = categoriesMap.get(l1);
      const subKey = l2 || '__MAIN__';
      if (!catEntry.subGroupsMap.has(subKey)) {
        catEntry.subGroupsMap.set(subKey, { title: l2, colIndices: [] });
      }
      catEntry.subGroupsMap.get(subKey).colIndices.push(c);
    }

    const categories = Array.from(categoriesMap.values()).map(cat => ({
      id: cat.id,
      title: cat.title,
      subGroups: Array.from(cat.subGroupsMap.values())
    }));

    const requiredRoles = ['ID', 'NAME', 'OWNER_3D'];
    if (!isReadOnlySnapshot) requiredRoles.push('TOPIC_TYPE');
    const missingRoles = requiredRoles.filter(role => !assignedRoles.has(role));

    return { schema, categories, missingRoles };
  }

  function buildSnapshotSchemaFromGrids(lastCol, topVals, merges1Based) {
    const headerSig = computeHeaderSig(
      lastCol,
      topVals[APP_CONFIG.ROWS.CAT_L1 - 1],
      topVals[APP_CONFIG.ROWS.CAT_L2 - 1],
      topVals[APP_CONFIG.ROWS.HEADERS - 1],
      merges1Based
    );
    const { catL1, catL2, rawColNames } = resolveCategoriesAndHeaders_(lastCol, topVals, merges1Based);
    const { schema, categories, missingRoles } = assembleSchemaObjects_(
      lastCol, catL1, catL2, rawColNames, null, null, null, null, true
    );
    return { schema, categories, headerSig, missingRoles: missingRoles || [] };
  }

  function extractSchema(sheet, isReadOnlySnapshot, opts) {
    const lastCol = sheet.getLastColumn();
    if (lastCol === 0) throw new Error('Empty sheet: no columns found.');

    const topRowsCount = APP_CONFIG.ROWS.HEADERS;
    const topVals = sheet.getRange(1, 1, topRowsCount, lastCol).getDisplayValues();
    const headerRange = sheet.getRange(APP_CONFIG.ROWS.CAT_L1, 1, 3, lastCol);
    const mergedRanges = headerRange.getMergedRanges();

    const merges1Based = [];
    for (let m = 0; m < mergedRanges.length; m++) {
      const mr = mergedRanges[m];
      merges1Based.push({
        rStart: mr.getRow(),
        rEnd: mr.getLastRow(),
        cStart: mr.getColumn(),
        cEnd: mr.getLastColumn()
      });
    }

    const headerSig = computeHeaderSig(
      lastCol,
      topVals[APP_CONFIG.ROWS.CAT_L1 - 1],
      topVals[APP_CONFIG.ROWS.CAT_L2 - 1],
      topVals[APP_CONFIG.ROWS.HEADERS - 1],
      merges1Based
    );

    const forceSchema = Boolean(opts && opts.forceSchema);
    if (!isReadOnlySnapshot && !forceSchema) {
      const cached = getCachedLiveSchema(headerSig);
      if (cached) return cached;
    }

    const lastRow = sheet.getLastRow();
    const { catL1, catL2, rawColNames } = resolveCategoriesAndHeaders_(lastCol, topVals, merges1Based);

    const isTemplateFormula = new Array(lastCol).fill(false);
    const formulaRefRow = new Array(lastCol).fill(0);

    if (!isReadOnlySnapshot && lastRow >= APP_CONFIG.ROWS.DATA_START) {
      let valuesSample = opts && opts.rawValues;
      let formulasSample = opts && opts.rawFormulas;

      if (!valuesSample || !formulasSample) {
        const sampleCount = Math.min(lastRow - APP_CONFIG.ROWS.DATA_START + 1, 60);
        const sampleRange = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, sampleCount, lastCol);
        formulasSample = sampleRange.getFormulas();
        valuesSample = sampleRange.getDisplayValues();
      }

      const sampleLen = Math.min(valuesSample.length, 60);
      for (let c = 0; c < lastCol; c++) {
        let fCount = 0;
        let nonEmptyCount = 0;
        for (let r = 0; r < sampleLen; r++) {
          const rowV = valuesSample[r] || [];
          const rowF = formulasSample[r] || [];
          const vCell = rowV[c];
          const hasVal = vCell !== '' && vCell !== null && vCell !== undefined;
          const hasF = rowF[c] && String(rowF[c]).charAt(0) === '=';
          if (hasVal || hasF) nonEmptyCount++;
          if (hasF) {
            fCount++;
            if (!formulaRefRow[c]) formulaRefRow[c] = APP_CONFIG.ROWS.DATA_START + r;
          }
        }
        if (fCount >= 3 && nonEmptyCount > 0 && (fCount / nonEmptyCount) >= 0.75) {
          isTemplateFormula[c] = true;
        }
      }
    }

    const colOptions = new Array(lastCol).fill(null);
    const validationTypes = new Array(lastCol).fill('');

    if (!isReadOnlySnapshot && lastRow >= APP_CONFIG.ROWS.DATA_START) {
      try {
        const scanRows = Math.min(
          APP_CONFIG.DROPDOWN_SCAN_ROWS,
          lastRow - APP_CONFIG.ROWS.DATA_START + 1
        );
        const rulesGrid = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, scanRows, lastCol).getDataValidations();
        const rangeCache = {};
        const helperSheetMatrixCache = {};
        const mainSheetName = sheet.getName();
        const seenRule = new Array(lastCol).fill(false);

        for (let r = 0; r < rulesGrid.length; r++) {
          const rules = rulesGrid[r] || [];
          for (let c = 0; c < lastCol; c++) {
            if (seenRule[c]) continue;
            const rule = rules[c];
            if (!rule) continue;
            seenRule[c] = true;
            const critType = rule.getCriteriaType();
            const critVals = rule.getCriteriaValues();

            if (critType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
              colOptions[c] = (critVals[0] || []).map(v => String(v).trim()).filter(Boolean);
            } else if (critType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
              const srcRange = critVals[0];
              if (srcRange) {
                const srcSheet = srcRange.getSheet();
                const srcSheetName = srcSheet.getName();
                const cacheKey = srcSheetName + '!' + srcRange.getA1Notation();

                if (!rangeCache[cacheKey]) {
                  let rawOpts = null;
                  if (srcSheetName !== mainSheetName) {
                    if (!(srcSheetName in helperSheetMatrixCache)) {
                      const hLastR = srcSheet.getLastRow();
                      const hLastC = srcSheet.getLastColumn();
                      if (hLastR > 0 && hLastC > 0 && hLastR <= 2500 && hLastC <= 80) {
                        helperSheetMatrixCache[srcSheetName] = srcSheet.getRange(1, 1, hLastR, hLastC).getDisplayValues();
                      } else {
                        helperSheetMatrixCache[srcSheetName] = null;
                      }
                    }
                    const matrix = helperSheetMatrixCache[srcSheetName];
                    if (matrix) {
                      rawOpts = [];
                      const r0 = srcRange.getRow() - 1;
                      const c0 = srcRange.getColumn() - 1;
                      const rEnd = Math.min(matrix.length, r0 + srcRange.getNumRows());
                      const cEnd = Math.min(matrix[0].length, c0 + srcRange.getNumColumns());
                      for (let rr = r0; rr < rEnd; rr++) {
                        for (let cc = c0; cc < cEnd; cc++) {
                          const s = String(matrix[rr][cc] || '').trim();
                          if (s) rawOpts.push(s);
                        }
                      }
                    }
                  }
                  if (rawOpts === null) {
                    const cappedRows = Math.min(srcRange.getNumRows(), 250);
                    const cappedCols = Math.min(srcRange.getNumColumns(), 10);
                    rawOpts = srcSheet
                      .getRange(srcRange.getRow(), srcRange.getColumn(), cappedRows, cappedCols)
                      .getDisplayValues()
                      .flat()
                      .map(v => String(v).trim())
                      .filter(Boolean);
                  }
                  rangeCache[cacheKey] = Array.from(new Set(rawOpts));
                }
                if (rangeCache[cacheKey].length <= 200) {
                  colOptions[c] = rangeCache[cacheKey];
                }
              }
            } else if (critType === SpreadsheetApp.DataValidationCriteria.CHECKBOX) {
              validationTypes[c] = 'checkbox';
            } else if (String(critType).indexOf('DATE') !== -1) {
              validationTypes[c] = 'date';
            }
          }
        }
      } catch (_) {}
    }

    const { schema, categories, missingRoles } = assembleSchemaObjects_(
      lastCol, catL1, catL2, rawColNames, colOptions, validationTypes, isTemplateFormula, formulaRefRow, isReadOnlySnapshot
    );
    const validationSig = validationSignature_(colOptions, validationTypes);

    if (!isReadOnlySnapshot) {
      const payloadToStore = { headerSig, schema, categories, missingRoles: missingRoles || [], validationSig };
      CacheHelper.putJson(CACHE_KEYS.LIVE_SCHEMA, payloadToStore, APP_CONFIG.CACHE_TTL_SECONDS);
      CacheHelper.putPersistentJson(CACHE_KEYS.PROP_SCHEMA, payloadToStore);
    }

    return { schema, categories, headerSig, missingRoles: missingRoles || [], validationSig };
  }

  function detectFinancialMeta_(catL1, catL2, label) {
    // The money columns sit under BUDGET (older sheets), REQUESTED, or
    // ACTUALS / COMMITMENTS since the budget moved to the BUDGET tab. A title
    // such as "2026 OPEX" or "2026 Actuals" counts under any category.
    const upperL1 = String(catL1 || '').toUpperCase();
    const moneyCategory = /BUDGET|REQUESTED|ACTUAL|COMMITMENT/.test(upperL1);
    const moneyTitle = /^\s*20\d{2}\s+(opex|capex\s*(sdp|im)|savings?|revenues?|rc|actuals?|commitments?)\s*$/i.test(String(label || ''));
    if (!moneyCategory && !moneyTitle) return null;
    const combined = (catL2 + ' ' + label).replace(/\b(2)[\s\u00A0\u202F]+(0[23]\d)\b/g, '$1$2');
    const yearMatch = combined.match(/\b(202[6-9]|203[0-5])\b/);
    if (!yearMatch) return null;

    let metric = 'OTHER';
    if (/opex/i.test(label)) metric = 'OPEX';
    else if (/capex\s*sdp/i.test(label)) metric = 'CAPEX_SDP';
    else if (/capex\s*im/i.test(label)) metric = 'CAPEX_IM';
    else if (/saving/i.test(label)) metric = 'SAVINGS';
    else if (/revenue/i.test(label)) metric = 'REVENUES';
    else if (/\brc\b/i.test(label)) metric = 'RC';
    else if (/actual/i.test(label)) metric = 'ACTUALS';
    else if (/commitment/i.test(label)) metric = 'COMMITMENTS';

    return { year: parseInt(yearMatch[1], 10), metric };
  }

  function detectFieldType_(label, finMeta, options, valType) {
    if (valType === 'checkbox') return 'checkbox';
    if (options && options.length > 0) return 'select';
    if (finMeta) return 'number';
    if (valType === 'date' || /\bdate\b/i.test(label)) return 'date';
    if (/^(link\b|url\b)/i.test(label)) return 'url';
    if (/description|business value|risk of not doing|comments|dedicated\s*(project|topic)\s*kpi|go to g/i.test(label)) {
      return 'textarea';
    }
    return 'text';
  }

  return {
    extractSchema,
    colIndexToLetter,
    computeHeaderSig,
    getCachedLiveSchema,
    buildSnapshotSchemaFromGrids,
    validationSignature: validationSignature_,
    applyDropdownRules
  };
})();


function resolvedMilestoneOrder_(cfg, rawOrder, fallback) {
  if (cfg && typeof cfg.order === 'number' && !isNaN(cfg.order)) return cfg.order;
  const parsed = parseInt(rawOrder, 10);
  return isNaN(parsed) ? fallback : parsed;
}

function compareMilestoneTabs_(a, b) {
  if (a.order !== b.order) return a.order - b.order;
  if (a.isLive === b.isLive) return 0;
  return a.isLive ? -1 : 1;
}

// ============================================================================
// BLOCK 6: ADMIN SNAPSHOT ENGINE (WITH DATAVALIDATION NEUTRALIZATION)
// ============================================================================
const SnapshotModule = (() => {

  function readMilestonesFromSheet(ssOpt) {
    let ss = ssOpt || SysModule.ensureInitialized();
    let sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
    if (!sheet) {
      ss = SysModule.ensureInitialized(true);
      sheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
    }
    const lastRow = sheet.getLastRow();

    const tabs = [{
      id: 'PROJECTS',
      label: 'Topics',
      period: 'Active Database',
      order: 0,
      isLive: true,
      status: 'UNLOCKED',
      fileId: APP_CONFIG.MASTER_SPREADSHEET_ID,
      fileUrl: SysModule.getMasterUrl(),
      frozenAt: '',
      frozenBy: ''
    }];

    if (lastRow < 2) return tabs;

    const rows = sheet.getRange(2, 1, lastRow - 1, 9).getDisplayValues();
    const savedById = {};
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (!r[0]) continue;
      const id = r[0].trim().toUpperCase();
      const cfg = APP_CONFIG.MILESTONES.find(m => m.id === id);
      savedById[id] = {
        id,
        label: (cfg && cfg.label) || r[1] || id,
        period: (cfg && cfg.period) || r[2] || '',
        order: resolvedMilestoneOrder_(cfg, r[3], i + 1),
        isLive: false,
        status: (r[4] || 'LOCKED').trim().toUpperCase(),
        fileId: (r[5] || '').trim(),
        fileUrl: (r[6] || '').trim(),
        frozenAt: r[7] || '',
        frozenBy: r[8] || ''
      };
    }

    APP_CONFIG.MILESTONES.forEach(cfg => {
      tabs.push(savedById[cfg.id] || {
        id: cfg.id, label: cfg.label, period: cfg.period, order: cfg.order,
        isLive: false, status: 'LOCKED', fileId: '', fileUrl: '', frozenAt: '', frozenBy: ''
      });
    });

    return tabs.sort(compareMilestoneTabs_);
  }

  function listMilestones(ssOpt, forceRefresh) {
    if (!ssOpt && !forceRefresh) {
      return SysModule.getSystemMeta(false).milestones;
    }
    return readMilestonesFromSheet(ssOpt);
  }

  function executeMilestoneAction(adminUser, milestoneId, action) {
    AuthModule.requireEffectiveAdmin(adminUser);

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      throw new Error('A system operation is already in progress. Please try again in a few seconds.');
    }

    try {
      const cleanId = String(milestoneId || '').trim().toUpperCase();
      const cleanAction = String(action || '').trim().toUpperCase();
      const milestoneCfg = APP_CONFIG.MILESTONES.find(m => m.id === cleanId);
      if (!milestoneCfg) throw new Error('Unknown milestone: ' + cleanId);

      const ss = SysModule.ensureInitialized();
      const snapSheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
      const rowIndex = findOrCreateMilestoneRow_(snapSheet, milestoneCfg);
      const currentRow = snapSheet.getRange(rowIndex, 1, 1, 9).getDisplayValues()[0];
      const existingFileId = (currentRow[5] || '').trim();

      let message = '';

      if (cleanAction === 'FREEZE' || cleanAction === 'REFREEZE') {
        const folder = SysModule.getOrCreateArchiveFolder();
        const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Europe/Paris';
        const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
        const copyTitle = '[SNAPSHOT ' + milestoneCfg.label + '] S&S Portfolio — ' + stamp;

        let copiedFile = null;
        try {
          const masterFile = DriveApp.getFileById(APP_CONFIG.MASTER_SPREADSHEET_ID);
          copiedFile = masterFile.makeCopy(copyTitle, folder);

          const copiedSS = SpreadsheetApp.openById(copiedFile.getId());
          const copiedMainSheet = SysModule.resolveMainSheet(copiedSS);
          if (!copiedMainSheet) {
            throw new Error('Sheet "' + APP_CONFIG.MAIN_SHEET_NAME + '" not found in the spreadsheet.');
          }

          const dataRange = copiedMainSheet.getDataRange();
          const frozenValues = dataRange.getValues();

          let snapMaxSeq = parseInt(snapSheet.getRange('K2').getValue(), 10) || 0;
          const headerRow = frozenValues[APP_CONFIG.ROWS.HEADERS - 1] || [];
          let idColIdx = 0;
          for (let c = 0; c < headerRow.length; c++) {
            const headerLabel = String(headerRow[c] || '').replace(/\r?\n/g, ' ').replace(/\s+/g, ' ').trim();
            if (/^(topic|project)\s*id(\s*s&s)?$/i.test(headerLabel)) {
              idColIdx = c;
              break;
            }
          }
          for (let r = APP_CONFIG.ROWS.DATA_START - 1; r < frozenValues.length; r++) {
            const m = String((frozenValues[r] || [])[idColIdx] || '').trim().match(/^ES-(\d+)$/i);
            if (m && parseInt(m[1], 10) > snapMaxSeq) snapMaxSeq = parseInt(m[1], 10);
          }
          snapSheet.getRange('K1:K2').setValues([['LastEsSeq'], [snapMaxSeq]]);

          dataRange.clearDataValidations();
          SpreadsheetApp.flush();
          dataRange.setValues(frozenValues);

          const sysSnapCopy = copiedSS.getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
          if (sysSnapCopy) copiedSS.deleteSheet(sysSnapCopy);
          const sysUsersCopy = copiedSS.getSheetByName(APP_CONFIG.SYS_SHEETS.USERS);
          if (sysUsersCopy) copiedSS.deleteSheet(sysUsersCopy);
          const sysAccessCopy = copiedSS.getSheetByName(APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS);
          if (sysAccessCopy) copiedSS.deleteSheet(sysAccessCopy);

          SpreadsheetApp.flush();
        } catch (copyErr) {
          if (copiedFile) {
            try { copiedFile.setTrashed(true); } catch (_) {}
          }
          throw copyErr;
        }

        if (existingFileId) {
          try {
            const oldFile = DriveApp.getFileById(existingFileId);
            if (
              !oldFile.isTrashed() &&
              oldFile.getName().indexOf('[REPLACED]') === -1 &&
              oldFile.getName().indexOf('[REMPLACÉ]') === -1
            ) {
              oldFile.setName('[REPLACED] ' + oldFile.getName());
            }
          } catch (_) {}
          CacheHelper.remove('SNAP_TAB_' + CACHE_VERSION + '_' + cleanId + '_' + existingFileId);
        }

        const nowIso = new Date().toISOString();
        snapSheet.getRange(rowIndex, 5, 1, 5).setValues([[
          'UNLOCKED',
          copiedFile.getId(),
          copiedFile.getUrl(),
          nowIso,
          adminUser.email
        ]]);

        message = cleanAction === 'REFREEZE'
          ? 'Snapshot for milestone ' + milestoneCfg.label + ' has been successfully replaced.'
          : 'Milestone ' + milestoneCfg.label + ' closed, frozen in Drive, and unlocked!';

      } else if (cleanAction === 'LOCK') {
        snapSheet.getRange(rowIndex, 5).setValue('LOCKED');
        message = 'Tab ' + milestoneCfg.label + ' re-locked (grayed out).';

      } else if (cleanAction === 'UNLOCK') {
        if (!existingFileId) {
          throw new Error('No existing snapshot for ' + milestoneCfg.label + '. Use "Freeze & Publish" first.');
        }
        snapSheet.getRange(rowIndex, 5).setValue('UNLOCKED');
        message = 'Tab ' + milestoneCfg.label + ' unlocked.';

      } else {
        throw new Error('Unknown action: ' + cleanAction);
      }

      SpreadsheetApp.flush();
      SysModule.invalidateSystemMeta();
      return {
        milestones: readMilestonesFromSheet(ss),
        archiveFolderUrl: SysModule.getArchiveFolderUrlSafe(),
        message
      };
    } finally {
      lock.releaseLock();
    }
  }

  function findOrCreateMilestoneRow_(snapSheet, milestoneCfg) {
    const lastRow = snapSheet.getLastRow();
    if (lastRow >= 2) {
      const ids = snapSheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) {
        if ((ids[i][0] || '').trim().toUpperCase() === milestoneCfg.id) return i + 2;
      }
    }
    snapSheet.appendRow([milestoneCfg.id, milestoneCfg.label, milestoneCfg.period, milestoneCfg.order, 'LOCKED', '', '', '', '']);
    return snapSheet.getLastRow();
  }

  return { readMilestonesFromSheet, listMilestones, executeMilestoneAction };
})();

// ============================================================================
// BLOCK 7: SHEETS API v4 ULTRA-FAST READER, CONFLICT CHECKS & SURGICAL WRITES
// ============================================================================
const FastSheetReader = (() => {

  function isAvailable() {
    return typeof Sheets !== 'undefined' && Boolean(Sheets.Spreadsheets);
  }

  function quoteSheet_(name) {
    return "'" + String(name).replace(/'/g, "''") + "'";
  }

  function serialToIsoDate(serial) {
    const wholeDays = Math.floor(Number(serial) + 1e-7);
    const utcMs = Date.UTC(1899, 11, 30) + wholeDays * 86400000;
    return new Date(utcMs).toISOString().slice(0, 10);
  }

  function serializeApiCell_(val, colDef) {
    if (val === null || val === undefined || val === '') return '';
    if (colDef && colDef.type === 'checkbox') {
      if (typeof val === 'boolean') return val;
      const up = String(val).trim().toUpperCase();
      if (up === 'TRUE' || up === 'YES') return true;
      if (up === 'FALSE' || up === 'NO') return false;
      return Boolean(val);
    }
    if (colDef && colDef.type === 'date') {
      if (typeof val === 'number' && !isNaN(val) && val > 10000 && val < 100000) {
        return serialToIsoDate(val);
      }
      return String(val);
    }
    if (typeof val === 'boolean') return val ? 'Yes' : 'No';
    if (typeof val === 'number') return isNaN(val) ? '' : Math.round(val * 10000) / 10000;
    return String(val);
  }

  function parseMilestonesRows_(rows) {
    const tabs = [{
      id: 'PROJECTS',
      label: 'Topics',
      period: 'Active Database',
      order: 0,
      isLive: true,
      status: 'UNLOCKED',
      fileId: APP_CONFIG.MASTER_SPREADSHEET_ID,
      fileUrl: SysModule.getMasterUrl(),
      frozenAt: '',
      frozenBy: ''
    }];

    const savedById = {};
    for (let i = 0; i < (rows || []).length; i++) {
      const r = rows[i] || [];
      if (!r[0]) continue;
      const id = String(r[0]).trim().toUpperCase();
      const cfg = APP_CONFIG.MILESTONES.find(m => m.id === id);
      savedById[id] = {
        id,
        label: (cfg && cfg.label) || r[1] || id,
        period: (cfg && cfg.period) || r[2] || '',
        order: resolvedMilestoneOrder_(cfg, r[3], i + 1),
        isLive: false,
        status: String(r[4] || 'LOCKED').trim().toUpperCase(),
        fileId: String(r[5] || '').trim(),
        fileUrl: String(r[6] || '').trim(),
        frozenAt: r[7] || '',
        frozenBy: r[8] || ''
      };
    }

    APP_CONFIG.MILESTONES.forEach(cfg => {
      tabs.push(savedById[cfg.id] || {
        id: cfg.id, label: cfg.label, period: cfg.period, order: cfg.order,
        isLive: false, status: 'LOCKED', fileId: '', fileUrl: '', frozenAt: '', frozenBy: ''
      });
    });

    return tabs.sort(compareMilestoneTabs_);
  }

  function parseUsersRows_(rows) {
    const result = [];
    for (let i = 0; i < (rows || []).length; i++) {
      const r = rows[i] || [];
      const email = String(r[0] || '').trim().toLowerCase();
      if (!email) continue;
      const role = String(r[1] || 'VIEWER').trim().toUpperCase();
      const raw3d = String(r[2] || '').trim().toUpperCase();
      const allowed3Digits = raw3d ? raw3d.split(/[,;|]/).map(s => s.trim()).filter(Boolean) : [];
      result.push({
        email,
        role,
        allowed3Digits,
        displayName: String(r[3] || '').trim() || SysModule.formatNameFromEmail(email),
        updatedAt: r[4] || ''
      });
    }
    return result;
  }

  function extractMergesAndLastCol_(rawMerges, topFormatted, unformattedGrid, formulaGrid) {
    let lastCol = 0;
    if (formulaGrid) {
      for (let r = 0; r < formulaGrid.length; r++) {
        if (formulaGrid[r] && formulaGrid[r].length > lastCol) lastCol = formulaGrid[r].length;
      }
    }
    if (unformattedGrid) {
      for (let r = 0; r < unformattedGrid.length; r++) {
        if (unformattedGrid[r] && unformattedGrid[r].length > lastCol) lastCol = unformattedGrid[r].length;
      }
    }
    if (topFormatted) {
      for (let r = 0; r < topFormatted.length; r++) {
        if (topFormatted[r] && topFormatted[r].length > lastCol) lastCol = topFormatted[r].length;
      }
    }

    const merges1Based = [];
    for (let m = 0; m < (rawMerges || []).length; m++) {
      const mg = rawMerges[m];
      const rStart = (mg.startRowIndex || 0) + 1;
      const rEnd = mg.endRowIndex || rStart;
      const cStart = (mg.startColumnIndex || 0) + 1;
      const cEnd = mg.endColumnIndex || cStart;
      if (cEnd > lastCol) lastCol = cEnd;
      merges1Based.push({ rStart, rEnd, cStart, cEnd });
    }
    return { lastCol, merges1Based };
  }

  function buildRowsFromApiGrids_(schema, unformattedGrid, formulaGrid, isReadOnlySnapshot, gridStartRow) {
    const lastCol = schema.length;
    const pkCol = schema.find(c => c.role === 'ID') || null;
    const nameCol = schema.find(c => c.role === 'NAME') || null;
    const owner3dCol = schema.find(c => c.role === 'OWNER_3D') || null;

    const rows = [];
    const distinct3dSet = new Set(APP_CONFIG.DEFAULT_3DIGITS);
    const origin = gridStartRow || 1;
    const startIdx = Math.max(0, APP_CONFIG.ROWS.DATA_START - origin);
    const maxLen = Math.max(unformattedGrid.length, formulaGrid ? formulaGrid.length : 0);

    for (let rIdx = startIdx; rIdx < maxLen; rIdx++) {
      const rawRow = unformattedGrid[rIdx] || [];
      const formRow = (!isReadOnlySnapshot && formulaGrid) ? (formulaGrid[rIdx] || []) : null;

      const idStr = pkCol ? String(rawRow[pkCol.idx] ?? '').trim() : '';
      const nameStr = nameCol ? String(rawRow[nameCol.idx] ?? '').trim() : '';
      if (pkCol || nameCol) {
        if (!idStr && !nameStr) continue;
      } else {
        let filled = 0;
        for (let c = 0; c < rawRow.length; c++) {
          const cell = rawRow[c];
          if (cell !== '' && cell !== null && cell !== undefined) filled++;
        }
        if (filled < 2) continue;
      }

      const serialized = new Array(lastCol);
      const formulaCols = [];

      for (let c = 0; c < lastCol; c++) {
        serialized[c] = serializeApiCell_(rawRow[c], schema[c]);
        if (formRow && formRow[c] !== undefined && formRow[c] !== '' && String(formRow[c]).charAt(0) === '=') {
          formulaCols.push(c);
        }
      }

      const owner3d = owner3dCol ? String(serialized[owner3dCol.idx] || '').trim().toUpperCase() : '';
      if (owner3d && owner3d.length <= 12) distinct3dSet.add(owner3d);

      rows.push({
        _row: origin + rIdx,
        _id: idStr || ('ROW-' + (origin + rIdx)),
        _3d: owner3d,
        _f: formulaCols,
        v: serialized
      });
    }

    return { rows, distinct3Digits: Array.from(distinct3dSet).sort() };
  }

  /**
   * Reads Master Sheet metadata, _SYS_USERS, _SYS_SNAPSHOTS, headers, values, and formulas
   * in ~1.5s via Google Sheets REST API v4 without invoking SpreadsheetApp.openById().
   */
  function readDropdownRules_(ssId, quotedSheet, lastCol) {
    const start = APP_CONFIG.ROWS.DATA_START;
    const end = start + APP_CONFIG.DROPDOWN_SCAN_ROWS - 1;
    const grid = Sheets.Spreadsheets.get(ssId, {
      ranges: [quotedSheet + '!' + start + ':' + end],
      includeGridData: true,
      fields: 'sheets(data(startRow,startColumn,rowData(values(dataValidation))))'
    });
    const sheets = (grid && grid.sheets) || [];
    let block = null;
    for (let s = 0; s < sheets.length && !block; s++) {
      const blocks = (sheets[s] && sheets[s].data) || [];
      for (let b = 0; b < blocks.length; b++) {
        if (blocks[b] && blocks[b].rowData && blocks[b].rowData.length) {
          block = blocks[b];
          break;
        }
      }
    }
    if (!block) return null;

    const colOptions = new Array(lastCol).fill(null);
    const validationTypes = new Array(lastCol).fill('');
    const seen = new Array(lastCol).fill(false);
    const rowData = (block && block.rowData) || [];
    const startCol = (block && block.startColumn) || 0;
    const rangeRefs = [];

    for (let r = 0; r < rowData.length; r++) {
      const values = (rowData[r] && rowData[r].values) || [];
      for (let i = 0; i < values.length; i++) {
        const c = startCol + i;
        if (c >= lastCol || seen[c]) continue;
        const condition = values[i] && values[i].dataValidation && values[i].dataValidation.condition;
        if (!condition || !condition.type) continue;
        seen[c] = true;
        const type = String(condition.type);
        if (type === 'ONE_OF_LIST') {
          colOptions[c] = (condition.values || [])
            .map(item => String((item && item.userEnteredValue) || '').trim())
            .filter(Boolean);
        } else if (type === 'ONE_OF_RANGE') {
          const raw = String((condition.values && condition.values[0] && condition.values[0].userEnteredValue) || '').trim();
          if (raw) rangeRefs.push({ col: c, raw });
        } else if (type === 'BOOLEAN') {
          validationTypes[c] = 'checkbox';
        } else if (type.indexOf('DATE') === 0) {
          validationTypes[c] = 'date';
        }
      }
    }

    // Every range-based dropdown is read in one batchGet instead of one call each.
    const capped = [];
    for (let i = 0; i < rangeRefs.length; i++) {
      const a1 = capDropdownRange_(rangeRefs[i].raw, quotedSheet);
      if (a1) capped.push({ col: rangeRefs[i].col, a1 });
    }
    if (capped.length) {
      let blocks = [];
      try {
        const got = Sheets.Spreadsheets.Values.batchGet(ssId, {
          ranges: capped.map(item => item.a1),
          valueRenderOption: 'FORMATTED_VALUE'
        });
        blocks = (got && got.valueRanges) || [];
      } catch (batchErr) {
        blocks = capped.map(item => {
          try {
            return Sheets.Spreadsheets.Values.get(ssId, item.a1, { valueRenderOption: 'FORMATTED_VALUE' });
          } catch (_) {
            return null;
          }
        });
      }
      for (let i = 0; i < capped.length; i++) {
        const resolved = distinctDropdownValues_((blocks[i] && blocks[i].values) || []);
        if (resolved.length && resolved.length <= 200) colOptions[capped[i].col] = resolved;
      }
    }

    return {
      colOptions,
      validationTypes,
      sig: SchemaModule.validationSignature(colOptions, validationTypes)
    };
  }

  function distinctDropdownValues_(grid) {
    const found = [];
    const seen = {};
    for (let r = 0; r < grid.length && r < 250; r++) {
      const line = grid[r] || [];
      const width = Math.min(line.length, 10);
      for (let c = 0; c < width; c++) {
        const text = String(line[c] || '').trim();
        if (!text || seen[text]) continue;
        seen[text] = true;
        found.push(text);
      }
    }
    return found;
  }

  function capDropdownRange_(formula, quotedMain) {
    let expr = String(formula || '').trim().replace(/^=/, '').replace(/\$/g, '');
    if (!expr) return null;
    let sheetPrefix = quotedMain;
    let cells = expr;
    if (expr.charAt(0) === "'") {
      let name = '';
      let i = 1;
      while (i < expr.length) {
        if (expr.charAt(i) === "'") {
          if (expr.charAt(i + 1) === "'") {
            name += "'";
            i += 2;
            continue;
          }
          i += 1;
          if (expr.charAt(i) === '!') i += 1;
          cells = expr.slice(i);
          sheetPrefix = "'" + name.replace(/'/g, "''") + "'";
          break;
        }
        name += expr.charAt(i);
        i += 1;
      }
    } else if (expr.indexOf('!') !== -1) {
      const cut = expr.indexOf('!');
      sheetPrefix = "'" + expr.slice(0, cut).replace(/'/g, "''") + "'";
      cells = expr.slice(cut + 1);
    }
    const parts = cells.split(':');
    const start = splitA1Cell_(parts[0]);
    const finish = parts[1] ? splitA1Cell_(parts[1]) : start;
    if (!start || !finish) return null;
    const row1 = Math.min(start.row, finish.row);
    const row2 = Math.min(Math.max(start.row, finish.row), row1 + 249);
    return sheetPrefix + '!' + start.col + row1 + ':' + finish.col + row2;
  }

  function splitA1Cell_(text) {
    const match = String(text || '').match(/^([A-Za-z]+)(\d+)?$/);
    if (!match) return null;
    return { col: match[1].toUpperCase(), row: match[2] ? parseInt(match[2], 10) : 1 };
  }

  function columnLetter_(zeroBased) {
    let col = zeroBased + 1;
    let letter = '';
    while (col > 0) {
      const temp = (col - 1) % 26;
      letter = String.fromCharCode(65 + temp) + letter;
      col = Math.floor((col - temp - 1) / 26);
    }
    return letter;
  }

  function locateIdAndNameColumns_(headerRow) {
    let idCol = -1;
    let nameCol = -1;
    for (let c = 0; c < headerRow.length; c++) {
      const label = String(headerRow[c] || '').replace(/\s+/g, ' ').trim();
      if (idCol < 0 && /^(topic|project)\s*id(\s*s&s)?$/i.test(label)) idCol = c;
      else if (nameCol < 0 && /^((topic|project)\s*(name|title)|topic|project)$/i.test(label)) nameCol = c;
    }
    if (idCol < 0) idCol = 0;
    if (nameCol < 0) nameCol = idCol === 0 ? Math.min(1, Math.max(0, headerRow.length - 1)) : 0;
    return { idCol, nameCol };
  }

  function probePopulatedRows_(ssId, quoted, idCol, nameCol) {
    const span = APP_CONFIG.ROW_PROBE_SPAN;
    const populated = [];
    let cursor = APP_CONFIG.ROWS.DATA_START;
    for (let guard = 0; guard < 25; guard++) {
      const end = cursor + span - 1;
      const idLetter = columnLetter_(idCol);
      const nameLetter = columnLetter_(nameCol);
      const ranges = [quoted + '!' + idLetter + cursor + ':' + idLetter + end];
      if (nameCol !== idCol) ranges.push(quoted + '!' + nameLetter + cursor + ':' + nameLetter + end);
      const batch = Sheets.Spreadsheets.Values.batchGet(ssId, {
        ranges,
        valueRenderOption: 'FORMATTED_VALUE'
      });
      const blocks = (batch && batch.valueRanges) || [];
      const idVals = (blocks[0] && blocks[0].values) || [];
      const nameVals = nameCol !== idCol ? ((blocks[1] && blocks[1].values) || []) : idVals;
      const len = Math.max(idVals.length, nameVals.length);
      let lastFilledOffset = -1;
      for (let i = 0; i < len; i++) {
        const idText = String((idVals[i] && idVals[i][0]) || '').trim();
        const nameText = String((nameVals[i] && nameVals[i][0]) || '').trim();
        if (!idText && !nameText) continue;
        populated.push(cursor + i);
        lastFilledOffset = i;
      }
      if (len < span || lastFilledOffset < span - 1) break;
      cursor = end + 1;
    }
    return populated;
  }

  function readSheetWindow_(ssId, quoted, startRow, endRow) {
    const a1 = quoted + '!' + startRow + ':' + endRow;
    let unformattedRes = Sheets.Spreadsheets.Values.get(ssId, a1, {
      valueRenderOption: 'UNFORMATTED_VALUE',
      dateTimeRenderOption: 'SERIAL_NUMBER'
    });
    let formulaRes = Sheets.Spreadsheets.Values.get(ssId, a1, {
      valueRenderOption: 'FORMULA'
    });
    return {
      unformattedGrid: (unformattedRes && unformattedRes.values) || [],
      formulaGrid: (formulaRes && formulaRes.values) || []
    };
  }

  function fetchRowWindow(sheetName, schema, startRow, endRow) {
    if (!isAvailable()) return null;
    const windowRows = readSheetWindow_(APP_CONFIG.MASTER_SPREADSHEET_ID, quoteSheet_(sheetName), startRow, endRow);
    return buildRowsFromApiGrids_(schema, windowRows.unformattedGrid, windowRows.formulaGrid, false, startRow);
  }

  function fetchMasterBundle(opts) {
    if (!isAvailable()) return null;
    const forceSchema = Boolean(opts && opts.forceSchema);

    try {
      const readStartTs = Date.now();
      const ssId = APP_CONFIG.MASTER_SPREADSHEET_ID;

      const ssMeta = Sheets.Spreadsheets.get(ssId, {
        fields: 'properties(title,timeZone),sheets(properties(sheetId,title),merges)'
      });
      const sheetList = (ssMeta && ssMeta.sheets) || [];
      const aliasHit = {};
      (APP_CONFIG.MAIN_SHEET_ALIASES || []).forEach(name => {
        aliasHit[String(name).trim().toLowerCase()] = true;
      });
      let mainSheetObj = sheetList.find(s => s.properties && s.properties.sheetId === APP_CONFIG.MAIN_SHEET_GID);
      if (!mainSheetObj) {
        mainSheetObj = sheetList.find(s => s.properties && aliasHit[String(s.properties.title || '').trim().toLowerCase()]);
      }
      const hasSnap = sheetList.some(s => s.properties && s.properties.title === APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
      const hasUsers = sheetList.some(s => s.properties && s.properties.title === APP_CONFIG.SYS_SHEETS.USERS);

      // If hidden system sheets do not exist yet on a fresh copy, let SpreadsheetApp initialize them
      if (!mainSheetObj || !hasSnap || !hasUsers) return null;

      const mainTitle = mainSheetObj.properties.title;
      const qMain = quoteSheet_(mainTitle);
      const qSnap = quoteSheet_(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
      const qUsers = quoteSheet_(APP_CONFIG.SYS_SHEETS.USERS);

      const metaBatch = Sheets.Spreadsheets.Values.batchGet(ssId, {
        ranges: [
          qMain + '!1:' + APP_CONFIG.ROWS.HEADERS,
          qSnap + '!A2:I25',
          qUsers + '!A2:E500'
        ],
        valueRenderOption: 'FORMATTED_VALUE'
      });

      const vRanges = (metaBatch && metaBatch.valueRanges) || [];
      const topFormatted = (vRanges[0] && vRanges[0].values) || [];
      const snapRows = (vRanges[1] && vRanges[1].values) || [];
      const userRows = (vRanges[2] && vRanges[2].values) || [];
      const seenMilestone = {};
      for (let i = 0; i < snapRows.length; i++) {
        const id = String((snapRows[i] && snapRows[i][0]) || '').trim().toUpperCase();
        if (id) seenMilestone[id] = true;
      }
      if (APP_CONFIG.MILESTONES.some(cfg => !seenMilestone[cfg.id])) {
        SysModule.ensureInitialized(true);
      }

      const previewLimit = Math.max(0, Number(opts && opts.previewRows) || 0);
      let unformattedGrid;
      let formulaGrid;
      let gridStartRow = 1;
      let rowsComplete = true;
      let nextSheetRow = 0;
      let lastSheetRow = 0;

      if (previewLimit) {
        const headerRow = topFormatted[APP_CONFIG.ROWS.HEADERS - 1] || [];
        const probeCols = locateIdAndNameColumns_(headerRow);
        const populated = probePopulatedRows_(ssId, qMain, probeCols.idCol, probeCols.nameCol);
        lastSheetRow = populated.length ? populated[populated.length - 1] : 0;
        const previewEnd = populated.length ? populated[Math.min(populated.length, previewLimit) - 1] : 0;
        if (previewEnd) {
          const windowRows = readSheetWindow_(ssId, qMain, APP_CONFIG.ROWS.DATA_START, previewEnd);
          unformattedGrid = windowRows.unformattedGrid;
          formulaGrid = windowRows.formulaGrid;
          gridStartRow = APP_CONFIG.ROWS.DATA_START;
          const lastWriteTs = Number(CacheHelper.getRaw(CACHE_KEYS.LAST_WRITE_TS) || 0);
          if (lastWriteTs > readStartTs) {
            const again = readSheetWindow_(ssId, qMain, APP_CONFIG.ROWS.DATA_START, previewEnd);
            unformattedGrid = again.unformattedGrid;
            formulaGrid = again.formulaGrid;
          }
        } else {
          unformattedGrid = [];
          formulaGrid = [];
          gridStartRow = APP_CONFIG.ROWS.DATA_START;
        }
        rowsComplete = populated.length <= previewLimit;
        nextSheetRow = previewEnd ? previewEnd + 1 : APP_CONFIG.ROWS.DATA_START;
      } else {
        let unformattedRes = Sheets.Spreadsheets.Values.get(ssId, qMain, {
          valueRenderOption: 'UNFORMATTED_VALUE',
          dateTimeRenderOption: 'SERIAL_NUMBER'
        });
        let formulaRes = Sheets.Spreadsheets.Values.get(ssId, qMain, {
          valueRenderOption: 'FORMULA'
        });
        const lastWriteTs = Number(CacheHelper.getRaw(CACHE_KEYS.LAST_WRITE_TS) || 0);
        if (lastWriteTs > readStartTs) {
          unformattedRes = Sheets.Spreadsheets.Values.get(ssId, qMain, {
            valueRenderOption: 'UNFORMATTED_VALUE',
            dateTimeRenderOption: 'SERIAL_NUMBER'
          });
          formulaRes = Sheets.Spreadsheets.Values.get(ssId, qMain, {
            valueRenderOption: 'FORMULA'
          });
        }
        unformattedGrid = (unformattedRes && unformattedRes.values) || [];
        formulaGrid = (formulaRes && formulaRes.values) || [];
      }
      const { lastCol, merges1Based } = extractMergesAndLastCol_(
        mainSheetObj.merges, topFormatted, unformattedGrid, formulaGrid
      );
      if (lastCol === 0) return null;

      const headerSig = SchemaModule.computeHeaderSig(
        lastCol,
        topFormatted[APP_CONFIG.ROWS.CAT_L1 - 1],
        topFormatted[APP_CONFIG.ROWS.CAT_L2 - 1],
        topFormatted[APP_CONFIG.ROWS.HEADERS - 1],
        merges1Based
      );

      let dropdowns = null;
      try {
        dropdowns = readDropdownRules_(ssId, qMain, lastCol);
      } catch (dropdownErr) {
        console.warn('[FastSheetReader dropdown rules]', dropdownErr);
      }

      let schemaPack = !forceSchema ? SchemaModule.getCachedLiveSchema(headerSig) : null;
      if (!schemaPack) {
        // Only open SpreadsheetApp if columns changed or user requested a forced schema refresh
        const ss = SysModule.ensureInitialized(forceSchema);
        const liveSheet = SysModule.resolveMainSheet(ss);
        const dataValues = gridStartRow === 1
          ? unformattedGrid.slice(APP_CONFIG.ROWS.DATA_START - 1)
          : unformattedGrid;
        const dataFormulas = gridStartRow === 1
          ? formulaGrid.slice(APP_CONFIG.ROWS.DATA_START - 1)
          : formulaGrid;
        // A short first page is not a reliable formula sample. When the schema
        // has to be rebuilt, let the sheet reader look at up to 60 data rows.
        const formulaSampleReady = rowsComplete || dataValues.length >= 60;
        schemaPack = SchemaModule.extractSchema(liveSheet, false, {
          forceSchema: true,
          rawValues: formulaSampleReady ? dataValues : undefined,
          rawFormulas: formulaSampleReady ? dataFormulas : undefined
        });
      }
      if (dropdowns && schemaPack.validationSig !== dropdowns.sig) {
        schemaPack = SchemaModule.applyDropdownRules(
          schemaPack,
          dropdowns.colOptions,
          dropdowns.validationTypes,
          dropdowns.sig
        );
      }

      const { rows, distinct3Digits } = buildRowsFromApiGrids_(
        schemaPack.schema, unformattedGrid, formulaGrid, false, gridStartRow
      );

      const meta = {
        spreadsheetTitle: (ssMeta.properties && ssMeta.properties.title) || APP_CONFIG.MAIN_SHEET_NAME,
        mainSheetName: mainTitle,
        milestones: parseMilestonesRows_(snapRows),
        users: parseUsersRows_(userRows)
      };

      const nowTs = Date.now();
      const dataset = {
        headerSig: schemaPack.headerSig,
        schema: schemaPack.schema,
        categories: schemaPack.categories,
        missingRoles: schemaPack.missingRoles || [],
        rows,
        distinct3Digits,
        rowsComplete,
        nextSheetRow,
        lastSheetRow
      };

      CacheHelper.putRaw(CACHE_KEYS.INIT_OK, '1', APP_CONFIG.CACHE_TTL_SECONDS);
      CacheHelper.putSmallJson(CACHE_KEYS.SYS_META, meta, APP_CONFIG.META_CACHE_TTL_SECONDS);
      CacheHelper.putJson(CACHE_KEYS.LIVE_TAB, { ...dataset, _cachedAt: nowTs }, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);

      return {
        meta: { ...meta, _fromCache: false },
        liveTab: {
          tabId: 'PROJECTS',
          isReadOnlyTab: false,
          snapshotInfo: null,
          _fromCache: false,
          _cachedAt: nowTs,
          ...dataset
        }
      };
    } catch (err) {
      console.warn('[FastSheetReader.fetchMasterBundle fallback]', err);
      return null;
    }
  }

  function fetchSnapshotDataset(fileId) {
    if (!isAvailable() || !fileId) return null;
    try {
      const ssMeta = Sheets.Spreadsheets.get(fileId, {
        fields: 'sheets(properties(sheetId,title),merges)'
      });
      const sheetList = (ssMeta && ssMeta.sheets) || [];
      if (!sheetList.length) return null;
      const aliasHit = {};
      (APP_CONFIG.MAIN_SHEET_ALIASES || []).forEach(name => {
        aliasHit[String(name).trim().toLowerCase()] = true;
      });
      let snapSheetObj = sheetList.find(s => s.properties && s.properties.sheetId === APP_CONFIG.MAIN_SHEET_GID);
      if (!snapSheetObj) {
        snapSheetObj = sheetList.find(s => s.properties && aliasHit[String(s.properties.title || '').trim().toLowerCase()]);
      }
      if (!snapSheetObj) snapSheetObj = sheetList[0];
      const qTarget = quoteSheet_(snapSheetObj.properties.title);

      const headerRes = Sheets.Spreadsheets.Values.get(fileId, qTarget + '!1:' + APP_CONFIG.ROWS.HEADERS, {
        valueRenderOption: 'FORMATTED_VALUE'
      });
      const unformattedRes = Sheets.Spreadsheets.Values.get(fileId, qTarget, {
        valueRenderOption: 'UNFORMATTED_VALUE',
        dateTimeRenderOption: 'SERIAL_NUMBER'
      });

      const topFormatted = (headerRes && headerRes.values) || [];
      const unformattedGrid = (unformattedRes && unformattedRes.values) || [];
      const { lastCol, merges1Based } = extractMergesAndLastCol_(
        snapSheetObj.merges, topFormatted, unformattedGrid, null
      );
      if (lastCol === 0) return null;

      const schemaPack = SchemaModule.buildSnapshotSchemaFromGrids(lastCol, topFormatted, merges1Based);
      const { rows, distinct3Digits } = buildRowsFromApiGrids_(
        schemaPack.schema, unformattedGrid, null, true
      );

      return {
        headerSig: schemaPack.headerSig,
        schema: schemaPack.schema,
        categories: schemaPack.categories,
        missingRoles: schemaPack.missingRoles || [],
        rows,
        distinct3Digits
      };
    } catch (err) {
      console.warn('[FastSheetReader.fetchSnapshotDataset fallback]', err);
      return null;
    }
  }

  return { isAvailable, serialToIsoDate, fetchMasterBundle, fetchSnapshotDataset, fetchRowWindow, readDropdownRules: readDropdownRules_, quoteSheet: quoteSheet_ };
})();


const ProjectModule = (() => {

  function makeDateFormatter_(tz) {
    try {
      const fmt = new Intl.DateTimeFormat('en-US', {
        timeZone: tz || 'Europe/Paris',
        year: 'numeric',
        month: '2-digit',
        day: '2-digit'
      });
      return (d) => {
        const parts = fmt.formatToParts(d);
        let y = '', m = '', day = '';
        for (let i = 0; i < parts.length; i++) {
          const t = parts[i].type;
          if (t === 'year') y = parts[i].value;
          else if (t === 'month') m = parts[i].value;
          else if (t === 'day') day = parts[i].value;
        }
        return y + '-' + m + '-' + day;
      };
    } catch (_) {
      return (d) => Utilities.formatDate(d, tz || 'Europe/Paris', 'yyyy-MM-dd');
    }
  }

  function getTabPayload(tabId, effectiveUser, opts) {
    const rawTabId = String(tabId || 'PROJECTS').trim().toUpperCase();
    const cleanTabId = (rawTabId === 'PROJETS' || rawTabId === 'TOPICS') ? 'PROJECTS' : rawTabId;
    const forceRefresh = Boolean(opts && opts.forceRefresh);
    const forceSchema = Boolean(opts && opts.forceSchema);

    if (cleanTabId === 'PROJECTS') {
      if (!forceRefresh) {
        const cachedLive = CacheHelper.getJson(CACHE_KEYS.LIVE_TAB);
        if (cachedLive && Array.isArray(cachedLive.rows) && Array.isArray(cachedLive.schema) && cachedLive.headerSig) {
          return {
            tabId: 'PROJECTS',
            isReadOnlyTab: false,
            snapshotInfo: null,
            _fromCache: true,
            _cachedAt: cachedLive._cachedAt || 0,
            headerSig: cachedLive.headerSig,
            schema: cachedLive.schema,
            categories: cachedLive.categories,
            rows: cachedLive.rows,
            distinct3Digits: cachedLive.distinct3Digits,
            missingRoles: cachedLive.missingRoles || []
          };
        }
      }

      const previewOnly = Boolean(opts && opts.previewOnly);
      const fastBundle = FastSheetReader.fetchMasterBundle({
        forceSchema,
        previewRows: previewOnly ? APP_CONFIG.PREVIEW_ROWS : 0
      });
      if (fastBundle && fastBundle.liveTab) {
        return fastBundle.liveTab;
      }

      const readStartTs = Date.now();
      const ssMaster = (opts && opts.ss) || SysModule.ensureInitialized(forceSchema);
      const liveSheet = SysModule.resolveMainSheet(ssMaster);
      if (!liveSheet) throw new Error('Sheet "' + APP_CONFIG.MAIN_SHEET_NAME + '" not found.');

      const readOpts = {
        forceSchema,
        maxDataRows: previewOnly ? APP_CONFIG.PREVIEW_ROWS : 0
      };
      let dataset = readSheetDataset_(liveSheet, false, ssMaster.getSpreadsheetTimeZone(), readOpts);
      if (!previewOnly) {
        const lastWriteTs = Number(CacheHelper.getRaw(CACHE_KEYS.LAST_WRITE_TS) || 0);
        if (lastWriteTs > readStartTs) {
          dataset = readSheetDataset_(liveSheet, false, ssMaster.getSpreadsheetTimeZone(), { forceSchema: false });
        }
        const nowTs = Date.now();
        CacheHelper.putJson(CACHE_KEYS.LIVE_TAB, { ...dataset, _cachedAt: nowTs }, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
        dataset._cachedAt = nowTs;
      }

      return {
        tabId: 'PROJECTS',
        isReadOnlyTab: false,
        snapshotInfo: null,
        _fromCache: false,
        _cachedAt: dataset._cachedAt || Date.now(),
        ...dataset
      };
    }

    const milestones = (opts && opts.milestones) || SnapshotModule.listMilestones(opts && opts.ss, forceRefresh);
    const targetMilestone = milestones.find(m => m.id === cleanTabId);
    if (!targetMilestone) throw new Error('Tab not found: ' + cleanTabId);

    if (targetMilestone.status !== 'UNLOCKED') {
      throw new Error('Milestone ' + targetMilestone.label + ' is locked.');
    }
    if (!targetMilestone.fileId) {
      throw new Error('No snapshot file associated with ' + targetMilestone.label + '.');
    }

    const cacheKey = 'SNAP_TAB_' + CACHE_VERSION + '_' + cleanTabId + '_' + targetMilestone.fileId;
    const snapMeta = {
      label: targetMilestone.label,
      period: targetMilestone.period,
      frozenAt: targetMilestone.frozenAt,
      frozenBy: targetMilestone.frozenBy,
      fileUrl: effectiveUser.isAdmin ? targetMilestone.fileUrl : ''
    };

    if (!forceRefresh) {
      const cachedData = CacheHelper.getJson(cacheKey);
      if (cachedData) {
        return { tabId: cleanTabId, isReadOnlyTab: true, snapshotInfo: snapMeta, ...cachedData };
      }
    }

    let dataset = FastSheetReader.fetchSnapshotDataset(targetMilestone.fileId);
    if (!dataset) {
      let snapSS;
      try {
        snapSS = SpreadsheetApp.openById(targetMilestone.fileId);
      } catch (_) {
        throw new Error('Snapshot file not found in Drive (ID: ' + targetMilestone.fileId + ').');
      }
      const snapSheet = SysModule.resolveMainSheet(snapSS) || snapSS.getSheets()[0];
      dataset = readSheetDataset_(snapSheet, true, snapSS.getSpreadsheetTimeZone(), {});
    }

    CacheHelper.putJson(cacheKey, dataset, APP_CONFIG.CACHE_TTL_SECONDS);
    return { tabId: cleanTabId, isReadOnlyTab: true, snapshotInfo: snapMeta, ...dataset };
  }

  function readSheetDataset_(sheet, isReadOnlySnapshot, tzOpt, opts) {
    const tz = tzOpt || Session.getScriptTimeZone() || 'Europe/Paris';
    const formatDateFast = makeDateFormatter_(tz);
    const lastCol = sheet.getLastColumn();
    const maxSheetRow = sheet.getLastRow();
    const maxDataRows = Math.max(0, Number(opts && opts.maxDataRows) || 0);

    let actualLastRow = maxSheetRow;
    if (maxDataRows > 0) {
      actualLastRow = Math.min(maxSheetRow, APP_CONFIG.ROWS.DATA_START + maxDataRows - 1);
    } else if (maxSheetRow > APP_CONFIG.ROWS.DATA_START + 50) {
      const checkCols = Math.min(5, lastCol);
      const idNameProbe = sheet
        .getRange(APP_CONFIG.ROWS.DATA_START, 1, maxSheetRow - APP_CONFIG.ROWS.DATA_START + 1, checkCols)
        .getDisplayValues();
      actualLastRow = APP_CONFIG.ROWS.DATA_START - 1;
      for (let r = idNameProbe.length - 1; r >= 0; r--) {
        const probeRow = idNameProbe[r];
        let hasText = false;
        for (let k = 0; k < checkCols; k++) {
          if (probeRow[k] && probeRow[k].trim()) { hasText = true; break; }
        }
        if (hasText) {
          actualLastRow = APP_CONFIG.ROWS.DATA_START + r;
          break;
        }
      }
    }

    let rawValues = null;
    let rawFormulas = null;
    if (actualLastRow >= APP_CONFIG.ROWS.DATA_START) {
      const numRows = actualLastRow - APP_CONFIG.ROWS.DATA_START + 1;
      const dataRange = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, numRows, lastCol);
      rawValues = dataRange.getValues();
      rawFormulas = isReadOnlySnapshot ? null : dataRange.getFormulas();
    }

    const { schema, categories, headerSig, missingRoles } = SchemaModule.extractSchema(sheet, isReadOnlySnapshot, {
      forceSchema: Boolean(opts && opts.forceSchema),
      rawValues,
      rawFormulas
    });

    const pkCol = schema.find(c => c.role === 'ID') || null;
    const nameCol = schema.find(c => c.role === 'NAME') || null;
    const owner3dCol = schema.find(c => c.role === 'OWNER_3D') || null;

    const rows = [];
    const distinct3dSet = new Set(APP_CONFIG.DEFAULT_3DIGITS);

    if (rawValues) {
      for (let r = 0; r < rawValues.length; r++) {
        const rawRow = rawValues[r];
        const idStr = pkCol ? String(rawRow[pkCol.idx] ?? '').trim() : '';
        const nameStr = nameCol ? String(rawRow[nameCol.idx] ?? '').trim() : '';
        if (pkCol || nameCol) {
          if (!idStr && !nameStr) continue;
        } else {
          let filled = 0;
          for (let c = 0; c < rawRow.length; c++) {
            const cell = rawRow[c];
            if (cell !== '' && cell !== null && cell !== undefined) filled++;
          }
          if (filled < 2) continue;
        }

        const serialized = new Array(lastCol);
        const formulaCols = [];

        for (let c = 0; c < lastCol; c++) {
          serialized[c] = serializeCellValue_(rawRow[c], schema[c], formatDateFast);
          if (rawFormulas && rawFormulas[r][c] && rawFormulas[r][c].charAt(0) === '=') {
            formulaCols.push(c);
          }
        }

        const owner3d = owner3dCol ? String(serialized[owner3dCol.idx] || '').trim().toUpperCase() : '';
        if (owner3d && owner3d.length <= 12) distinct3dSet.add(owner3d);

        rows.push({
          _row: APP_CONFIG.ROWS.DATA_START + r,
          _id: idStr || ('ROW-' + (APP_CONFIG.ROWS.DATA_START + r)),
          _3d: owner3d,
          _f: formulaCols,
          v: serialized
        });
      }
    }

    return {
      headerSig,
      schema,
      categories,
      rows,
      distinct3Digits: Array.from(distinct3dSet).sort(),
      missingRoles: missingRoles || []
    };
  }

  function serializeCellValue_(val, colDef, formatDateFn) {
    if (val === null || val === undefined || val === '') return '';
    if (val instanceof Date) {
      return isNaN(val.getTime()) ? '' : formatDateFn(val);
    }
    if (typeof val === 'number') {
      return isNaN(val) ? '' : Math.round(val * 10000) / 10000;
    }
    if (typeof val === 'boolean') {
      return colDef && colDef.type === 'checkbox' ? val : (val ? 'Yes' : 'No');
    }
    return String(val);
  }

  function parseInputForSheet_(rawInput, colDef) {
    if (rawInput === null || rawInput === undefined || rawInput === '') return '';
    if (colDef.type === 'checkbox') {
      return Boolean(rawInput === true || rawInput === 'true' || rawInput === 'Yes');
    }
    if (colDef.type === 'number') {
      if (typeof rawInput === 'number') return isNaN(rawInput) ? '' : rawInput;
      const cleaned = String(rawInput).replace(/[\s\u00A0\u202F€kK]/g, '').replace(',', '.');
      if (cleaned === '') return '';
      const num = Number(cleaned);
      return isNaN(num) ? String(rawInput).trim() : num;
    }
    if (colDef.type === 'date') {
      const str = String(rawInput).trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
        const parts = str.split('-').map(Number);
        return new Date(parts[0], parts[1] - 1, parts[2], 12, 0, 0);
      }
      return str;
    }
    return String(rawInput);
  }

  // Sheets treats a value starting with = as a formula when setValues runs.
  // A leading apostrophe forces plain text and is not stored in the cell.
  function asSheetLiteral_(value) {
    if (typeof value !== 'string' || value.length === 0) return value;
    const first = value.charAt(0);
    if (first === '=' || first === '+' || first === '-' || first === '@') return "'" + value;
    return value;
  }

  function syncSavedRowToCache_(freshRow, mode, expectedHeaderSig) {
    const nowTs = Date.now();
    CacheHelper.putRaw(CACHE_KEYS.LAST_WRITE_TS, String(nowTs), APP_CONFIG.LIVE_CACHE_TTL_SECONDS);

    const cached = CacheHelper.getJson(CACHE_KEYS.LIVE_TAB);
    if (!cached || !Array.isArray(cached.rows) || cached.headerSig !== expectedHeaderSig) {
      CacheHelper.remove(CACHE_KEYS.LIVE_TAB);
      return;
    }

    if (mode === 'CREATE') {
      cached.rows.push(freshRow);
    } else {
      const idx = cached.rows.findIndex(r => r._id === freshRow._id || r._row === freshRow._row);
      if (idx !== -1) cached.rows[idx] = freshRow;
      else cached.rows.push(freshRow);
    }
    if (freshRow._3d && Array.isArray(cached.distinct3Digits) && !cached.distinct3Digits.includes(freshRow._3d)) {
      cached.distinct3Digits.push(freshRow._3d);
      cached.distinct3Digits.sort();
    }
    cached._cachedAt = nowTs;
    if (!CacheHelper.putJson(CACHE_KEYS.LIVE_TAB, cached, APP_CONFIG.LIVE_CACHE_TTL_SECONDS)) {
      CacheHelper.remove(CACHE_KEYS.LIVE_TAB);
    }
  }

  function saveProject(effectiveUser, payload) {
    if (!payload || typeof payload !== 'object') throw new Error('Invalid payload data.');
    const mode = String(payload.mode || 'UPDATE').toUpperCase();
    const valuesByKey = payload.valuesByKey || {};
    const baseValuesByKey = (payload.baseValuesByKey && typeof payload.baseValuesByKey === 'object')
      ? payload.baseValuesByKey
      : null;

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) {
      throw new Error('Concurrent save in progress. Please try again in a few seconds.');
    }

    try {
      const ss = SysModule.ensureInitialized();
      const tz = ss.getSpreadsheetTimeZone() || 'Europe/Paris';
      const formatDateFast = makeDateFormatter_(tz);
      const sheet = SysModule.resolveMainSheet(ss);
      if (!sheet) throw new Error('Sheet "' + APP_CONFIG.MAIN_SHEET_NAME + '" not found.');

      const { schema, headerSig } = SchemaModule.extractSchema(sheet, false);
      const categoryAccess = CategoryAccess.readMap();

      if (payload.expectedHeaderSig && payload.expectedHeaderSig !== headerSig) {
        CacheHelper.remove(CACHE_KEYS.LIVE_TAB);
        CacheHelper.remove(CACHE_KEYS.LIVE_SCHEMA);
        CacheHelper.removePersistent(CACHE_KEYS.PROP_SCHEMA);
        throw new Error(
          'Master Sheet columns were modified since you opened the app. ' +
          'Your changes were not saved to prevent column misalignment — please click Refresh and try again.'
        );
      }

      const lastCol = schema.length;
      const pkCol = schema.find(c => c.role === 'ID');
      const nameCol = schema.find(c => c.role === 'NAME');
      const typeCol = schema.find(c => c.role === 'TOPIC_TYPE');
      const owner3dCol = schema.find(c => c.role === 'OWNER_3D');
      const dptOwnerCol = schema.find(c => c.role === 'DPT_OWNER');
      if (!pkCol || !nameCol) {
        throw new Error('Master Sheet structure error: required column "Topic ID S&S" or "Topic Name" is missing on row 4.');
      }

      // ----------------------------------------------------------------------
      // CASE 1: CREATE A NEW PROJECT
      // ----------------------------------------------------------------------
      if (mode === 'CREATE') {
        const submittedName = nameCol ? String(valuesByKey[nameCol.key] || '').trim() : '';
        if (!submittedName) throw new Error('Field "' + (nameCol ? nameCol.label : 'Topic Name') + '" is required.');

        if (typeCol && APP_CONFIG.REQUIRE_TOPIC_TYPE_ON_CREATE && !String(valuesByKey[typeCol.key] || '').trim()) {
          throw new Error('Field "' + typeCol.label + '" is required.');
        }

        const submittedDptOwner = dptOwnerCol ? String(valuesByKey[dptOwnerCol.key] || '').trim().toUpperCase() : '';

        let submitted3d = owner3dCol ? String(valuesByKey[owner3dCol.key] || '').trim().toUpperCase() : '';
        if (!submitted3d && /^ES[A-Z]/.test(submittedDptOwner)) {
          submitted3d = submittedDptOwner.slice(0, 3);
        }
        if (!submitted3d && effectiveUser.role === 'EDITOR' && effectiveUser.allowed3Digits.length === 1 && effectiveUser.allowed3Digits[0] !== 'ALL') {
          submitted3d = effectiveUser.allowed3Digits[0];
        }

        if (owner3dCol && !submitted3d) {
          throw new Error('Department "' + owner3dCol.label + '" (3Digit) is required.');
        }

        if (!AuthModule.canEdit3Digit(effectiveUser, submitted3d)) {
          throw new Error(
            'Insufficient permissions: you can only create a topic within your allowed scope (' +
            (effectiveUser.allowed3Digits.join(', ') || 'None') + ').'
          );
        }

        const { nextId, targetRow, lastPopulatedRow } = computeNextProjectSlot_(sheet, pkCol.idx, nameCol.idx);
        if (targetRow > sheet.getMaxRows()) sheet.insertRowAfter(sheet.getMaxRows());

        const destRange = sheet.getRange(targetRow, 1, 1, lastCol);
        destRange.clearDataValidations();

        if (lastPopulatedRow >= APP_CONFIG.ROWS.DATA_START && lastPopulatedRow !== targetRow) {
          const refRange = sheet.getRange(lastPopulatedRow, 1, 1, lastCol);
          refRange.copyTo(destRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        }

        for (let c = 0; c < lastCol; c++) {
          const col = schema[c];
          if (col.isTemplateFormula && col.formulaRefRow >= APP_CONFIG.ROWS.DATA_START) {
            sheet.getRange(col.formulaRefRow, c + 1, 1, 1)
              .copyTo(sheet.getRange(targetRow, c + 1, 1, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
          }
        }

        const rowFormulas = sheet.getRange(targetRow, 1, 1, lastCol).getFormulas()[0];
        const changes = [{ colIdx: pkCol.idx, value: nextId }];

        for (let c = 0; c < lastCol; c++) {
          const col = schema[c];
          if (col.isPrimaryKey || (rowFormulas[c] && rowFormulas[c].charAt(0) === '=')) continue;
          if (Object.prototype.hasOwnProperty.call(valuesByKey, col.key)) {
            const parsed = parseInputForSheet_(valuesByKey[col.key], col);
            if (parsed !== '') {
              CategoryAccess.assertCanEdit(effectiveUser, col, categoryAccess);
              changes.push({ colIdx: c, value: parsed });
            }
          }
        }

        writeChangedCellsSpans_(sheet, targetRow, changes);
        SpreadsheetApp.flush();

        if (owner3dCol) {
          const cell3d = sheet.getRange(targetRow, owner3dCol.idx + 1);
          const evaluated3d = String(cell3d.getDisplayValue() || '').trim().toUpperCase();

          if (!evaluated3d || evaluated3d.charAt(0) === '#') {
            cell3d.setValue(asSheetLiteral_(submitted3d));
            SpreadsheetApp.flush();
          } else if (!AuthModule.canEdit3Digit(effectiveUser, evaluated3d)) {
            sheet.deleteRow(targetRow);
            throw new Error(
              'The Dpt Owner field evaluates to 3Digit "' + evaluated3d +
              '", which is outside your authorized scope (' + (effectiveUser.allowed3Digits.join(', ') || 'None') + ').'
            );
          }
        }

        if (lastPopulatedRow >= APP_CONFIG.ROWS.DATA_START && lastPopulatedRow !== targetRow) {
          sheet.getRange(lastPopulatedRow, 1, 1, lastCol)
            .copyTo(destRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
        }

        const freshRow = readSingleProjectRow_(sheet, targetRow, schema, pkCol, owner3dCol, formatDateFast);
        syncSavedRowToCache_(freshRow, 'CREATE', headerSig);

        // The BUDGET tab gets the new topic's lines in the same save: the lines
        // filled in the form, or one empty line per line type by default.
        let budget = null;
        let budgetNote = '';
        try {
          budget = BudgetModule.addLinesForNewTopic(ss, effectiveUser, nextId, payload.budgetLines);
        } catch (budgetErr) {
          console.warn('[saveProject budget lines]', budgetErr);
          budgetNote = ' Its BUDGET tab lines were not added: ' + (budgetErr.message || String(budgetErr));
        }
        // Same for the FOOTPRINT tab: the lines filled in the form, or one empty line.
        let footprint = null;
        try {
          footprint = FootprintModule.addLinesForNewTopic(ss, effectiveUser, nextId, payload.footprintLines);
        } catch (footprintErr) {
          console.warn('[saveProject footprint lines]', footprintErr);
          budgetNote += ' Its Footprint tab lines were not added: ' + (footprintErr.message || String(footprintErr));
        }
        return {
          mode: 'CREATE',
          projectRow: freshRow,
          headerSig,
          budget,
          footprint,
          message: 'Topic ' + nextId + ' created successfully.' + budgetNote
        };
      }

      // ----------------------------------------------------------------------
      // CASE 2: SURGICAL UPDATE OF AN EXISTING PROJECT (DIFF-ONLY + CONFLICT GUARD)
      // ----------------------------------------------------------------------
      const targetId = String(payload.projectId || '').trim();
      const targetRow = locateProjectRowById_(sheet, pkCol.idx, targetId, payload.rowHint);
      if (!targetRow) throw new Error('Topic "' + targetId + '" not found.');

      const targetRange = sheet.getRange(targetRow, 1, 1, lastCol);
      const existingValues = targetRange.getValues()[0];
      const existingFormulas = targetRange.getFormulas()[0];

      const current3d = owner3dCol ? String(existingValues[owner3dCol.idx] || '').trim().toUpperCase() : '';
      const rawSub3d = (owner3dCol && Object.prototype.hasOwnProperty.call(valuesByKey, owner3dCol.key))
        ? String(valuesByKey[owner3dCol.key] || '').trim().toUpperCase()
        : '';
      const effectiveTarget3d = rawSub3d || current3d;

      if (owner3dCol && !effectiveTarget3d) {
        throw new Error('Please specify the "' + owner3dCol.label + '" (3Digit) department.');
      }

      if (!AuthModule.canEdit3Digit(effectiveUser, current3d || effectiveTarget3d)) {
        throw new Error(
          'Update denied: this topic belongs to scope "' + (current3d || effectiveTarget3d) +
          '", outside your current scope (' + (effectiveUser.allowed3Digits.join(', ') || 'Read-only') + ').'
        );
      }
      if (rawSub3d && current3d && rawSub3d !== current3d && !AuthModule.canEdit3Digit(effectiveUser, rawSub3d)) {
        throw new Error('Transfer denied to department "' + rawSub3d + '" (outside your scope).');
      }

      if (nameCol && Object.prototype.hasOwnProperty.call(valuesByKey, nameCol.key)) {
        const hasNameFormula = existingFormulas[nameCol.idx] && existingFormulas[nameCol.idx].charAt(0) === '=';
        if (!hasNameFormula && !String(valuesByKey[nameCol.key] || '').trim()) {
          throw new Error('Field "' + nameCol.label + '" cannot be empty.');
        }
      }

      const conflicts = [];
      const changes = [];

      for (let c = 0; c < lastCol; c++) {
        const col = schema[c];
        if (col.isPrimaryKey) continue;
        if (existingFormulas[c] && existingFormulas[c].charAt(0) === '=') continue;
        if (!Object.prototype.hasOwnProperty.call(valuesByKey, col.key)) continue;

        const sheetCurrentSerialized = serializeCellValue_(existingValues[c], col, formatDateFast);
        const newParsed = parseInputForSheet_(valuesByKey[col.key], col);
        const newSerialized = serializeCellValue_(newParsed, col, formatDateFast);

        if (String(sheetCurrentSerialized) === String(newSerialized)) continue;
        CategoryAccess.assertCanEdit(effectiveUser, col, categoryAccess);

        if (baseValuesByKey && Object.prototype.hasOwnProperty.call(baseValuesByKey, col.key)) {
          const expectedBase = baseValuesByKey[col.key] == null ? '' : String(baseValuesByKey[col.key]);
          const sheetStr = String(sheetCurrentSerialized);
          const isDateSerialEquiv = (existingValues[c] instanceof Date) &&
            /^\d+(\.\d+)?$/.test(expectedBase) &&
            FastSheetReader.serialToIsoDate(Number(expectedBase)) === sheetStr;

          if (sheetStr !== expectedBase && !isDateSerialEquiv) {
            const shownVal = sheetStr === '' ? 'empty' : sheetStr.slice(0, 40);
            conflicts.push('"' + col.label + '" (current Sheet value: ' + shownVal + ')');
            continue;
          }
        }

        changes.push({ colIdx: c, value: newParsed });
      }

      if (conflicts.length > 0) {
        CacheHelper.remove(CACHE_KEYS.LIVE_TAB);
        throw new Error(
          'Conflict detected — another user modified ' + conflicts.join(', ') +
          ' while you were editing. Nothing was overwritten; please close, click Refresh, and re-apply your change.'
        );
      }

      if (changes.length > 0) {
        writeChangedCellsSpans_(sheet, targetRow, changes);
        SpreadsheetApp.flush();
      }

      const freshRow = readSingleProjectRow_(sheet, targetRow, schema, pkCol, owner3dCol, formatDateFast);
      if (changes.length > 0) syncSavedRowToCache_(freshRow, 'UPDATE', headerSig);

      const msg = changes.length > 0
        ? 'Topic ' + freshRow._id + ' updated (' + changes.length + ' field' + (changes.length > 1 ? 's' : '') + ' modified).'
        : 'No changes detected on ' + freshRow._id + '.';

      return { mode: 'UPDATE', projectRow: freshRow, headerSig, message: msg };
    } finally {
      lock.releaseLock();
    }
  }

  function writeChangedCellsSpans_(sheet, rowIdx, changes) {
    if (!changes || changes.length === 0) return;
    changes.sort((a, b) => a.colIdx - b.colIdx);

    let spanStart = changes[0].colIdx;
    let buffer = [asSheetLiteral_(changes[0].value)];

    for (let i = 1; i < changes.length; i++) {
      const item = changes[i];
      if (item.colIdx === spanStart + buffer.length) {
        buffer.push(asSheetLiteral_(item.value));
      } else {
        sheet.getRange(rowIdx, spanStart + 1, 1, buffer.length).setValues([buffer]);
        spanStart = item.colIdx;
        buffer = [asSheetLiteral_(item.value)];
      }
    }
    sheet.getRange(rowIdx, spanStart + 1, 1, buffer.length).setValues([buffer]);
  }

  function computeNextProjectSlot_(sheet, pkColIdx, nameColIdx) {
    const lastRow = sheet.getLastRow();
    let maxEsNumber = 0;
    let lastPopulatedRow = APP_CONFIG.ROWS.DATA_START - 1;
    const existingIds = new Set();

    if (lastRow >= APP_CONFIG.ROWS.DATA_START) {
      const numRows = lastRow - APP_CONFIG.ROWS.DATA_START + 1;
      const width = Math.max(pkColIdx, nameColIdx) + 1;
      const vals = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, numRows, width).getDisplayValues();

      for (let r = 0; r < numRows; r++) {
        const idVal = (vals[r][pkColIdx] || '').trim();
        const nameVal = (vals[r][nameColIdx] || '').trim();
        if (idVal || nameVal) lastPopulatedRow = APP_CONFIG.ROWS.DATA_START + r;
        if (idVal) existingIds.add(idVal.toUpperCase());

        const m = idVal.match(/^ES-(\d+)$/i);
        if (m) {
          const n = parseInt(m[1], 10);
          if (n > maxEsNumber) maxEsNumber = n;
        }
      }
    }

    const snapSheet = sheet.getParent().getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
    const savedSeq = snapSheet ? (parseInt(snapSheet.getRange('K2').getValue(), 10) || 0) : 0;

    let nextNum = Math.max(maxEsNumber, savedSeq) + 1;
    let nextId = 'ES-' + String(nextNum).padStart(4, '0');
    while (existingIds.has(nextId)) {
      nextNum++;
      nextId = 'ES-' + String(nextNum).padStart(4, '0');
    }

    if (snapSheet) {
      snapSheet.getRange('K1:K2').setValues([['LastEsSeq'], [nextNum]]);
    }

    return {
      nextId,
      targetRow: Math.max(APP_CONFIG.ROWS.DATA_START, lastPopulatedRow + 1),
      lastPopulatedRow
    };
  }

  function locateProjectRowById_(sheet, pkColIdx, projectId, rowHint) {
    const lastRow = sheet.getLastRow();
    if (lastRow < APP_CONFIG.ROWS.DATA_START) return null;

    const targetUpper = String(projectId || '').trim().toUpperCase();
    const parsedHint = parseInt(rowHint, 10);

    if (parsedHint >= APP_CONFIG.ROWS.DATA_START && parsedHint <= lastRow) {
      if (!targetUpper || targetUpper.indexOf('ROW-') === 0) return parsedHint;
      const hintId = (sheet.getRange(parsedHint, pkColIdx + 1).getDisplayValue() || '').trim().toUpperCase();
      if (hintId === targetUpper) return parsedHint;
    }

    if (targetUpper && targetUpper.indexOf('ROW-') !== 0) {
      const numRows = lastRow - APP_CONFIG.ROWS.DATA_START + 1;
      const ids = sheet.getRange(APP_CONFIG.ROWS.DATA_START, pkColIdx + 1, numRows, 1).getDisplayValues();
      for (let r = 0; r < numRows; r++) {
        if ((ids[r][0] || '').trim().toUpperCase() === targetUpper) {
          return APP_CONFIG.ROWS.DATA_START + r;
        }
      }
    }
    return null;
  }

  function readSingleProjectRow_(sheet, rowIdx, schema, pkCol, owner3dCol, formatDateFn) {
    const rowRange = sheet.getRange(rowIdx, 1, 1, schema.length);
    const rawRow = rowRange.getValues()[0];
    const rawFormulas = rowRange.getFormulas()[0];
    const formulaCols = [];
    const serialized = rawRow.map((val, c) => {
      if (rawFormulas[c] && rawFormulas[c].charAt(0) === '=') formulaCols.push(c);
      return serializeCellValue_(val, schema[c], formatDateFn);
    });

    const idStr = String(serialized[pkCol.idx] || '').trim() || ('ROW-' + rowIdx);
    const owner3d = owner3dCol ? String(serialized[owner3dCol.idx] || '').trim().toUpperCase() : '';
    return { _row: rowIdx, _id: idStr, _3d: owner3d, _f: formulaCols, v: serialized };
  }

  // 3Digit owner of a topic, read from the master tab (used by the BUDGET tab writes).
  function topicOwner3d(ss, projectId) {
    const sheet = SysModule.resolveMainSheet(ss);
    if (!sheet) throw new Error('Sheet "' + APP_CONFIG.MAIN_SHEET_NAME + '" not found.');
    const { schema } = SchemaModule.extractSchema(sheet, false);
    const pkCol = schema.find(c => c.role === 'ID');
    const owner3dCol = schema.find(c => c.role === 'OWNER_3D');
    if (!pkCol) throw new Error('Master Sheet structure error: "Topic ID S&S" is missing on row 4.');
    const row = locateProjectRowById_(sheet, pkCol.idx, projectId, null);
    if (!row) return null;
    return owner3dCol ? String(sheet.getRange(row, owner3dCol.idx + 1).getDisplayValue() || '').trim().toUpperCase() : '';
  }

  return { getTabPayload, saveProject, topicOwner3d, parseInput: parseInputForSheet_, asSheetLiteral: asSheetLiteral_ };
})();


// ============================================================================
// BLOCK 8: API CONTROLLER & CACHE WARMER (google.script.run + Triggers)
// ============================================================================
// ============================================================================
// BLOCK 7b: LINE TABS (BUDGET, Footprint): LINES OF EACH TOPIC
// ============================================================================
// A line tab holds one row per line of a topic: the topic ID ("Topic ID S&S"),
// then its fields. A topic can have any number of lines. Rows 2 to 4 carry the
// category, sub-category and column titles, as on the master tab.
// BUDGET: an amount per year, the funding fields and the Type (line type).
// Footprint: Region, Country, Entity, Site (dropdowns) and Deployment date.
// makeLineTabModule_ builds the module of one tab: read, save, creation lines.
function makeLineTabModule_(TAB) {
  const CONF = TAB.conf;
  const CACHE_KEY = TAB.cacheKey;
  const TAB_LABEL = TAB.name + ' tab';
  const ID_RE = /^(topic|project)\s*id(\s*s&s)?$/i;

  function cleanLabel_(value) {
    return String(value == null ? '' : value).replace(/\r?\n/g, ' ').replace(/[\s\u00A0\u202F]+/g, ' ').trim();
  }

  function yearOf_(label) {
    const compact = String(label || '').replace(/[\s\u00A0\u202F]/g, '');
    return /^(19|20)\d{2}$/.test(compact) ? Number(compact) : null;
  }

  function isTabTitle_(title) {
    const name = String(title || '').trim().toLowerCase();
    if (!name) return false;
    return (CONF.ALIASES || []).some(alias => String(alias).trim().toLowerCase() === name);
  }

  function findSheet_(ss) {
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      if (SysModule.isMainSheet(sheets[i])) continue;
      if (isTabTitle_(sheets[i].getName())) return sheets[i];
    }
    return null;
  }

  function headerSig_(lastCol, top) {
    const rows = [1, 2, 3].map(r => {
      const line = top[r] || [];
      const out = [];
      for (let c = 0; c < lastCol; c++) out.push(cleanLabel_(line[c]));
      return out.join('|');
    });
    return 'B' + lastCol + '::' + rows.join('::');
  }

  // Columns of the tab, with the category and sub-category each one sits under.
  function buildColumns_(lastCol, top, colOptions, validationTypes) {
    const l1 = top[1] || [];
    const l2 = top[2] || [];
    const titles = top[3] || [];
    const columns = [];
    let curL1 = '';
    let curL2 = '';
    let idCol = -1;
    for (let c = 0; c < lastCol; c++) {
      const cat = cleanLabel_(l1[c]);
      if (cat) { curL1 = cat; curL2 = ''; }
      const sub = cleanLabel_(l2[c]);
      if (sub) curL2 = sub;
      const label = cleanLabel_(titles[c]) || ('Column ' + SchemaModule.colIndexToLetter(c));
      const year = yearOf_(label);
      const options = colOptions && colOptions[c] && colOptions[c].length ? colOptions[c] : null;
      let type = 'text';
      if (validationTypes && validationTypes[c] === 'checkbox') type = 'checkbox';
      else if (options) type = 'select';
      else if (year) type = 'number';
      else if ((validationTypes && validationTypes[c] === 'date') || /\bdate\b/i.test(label)) type = 'date';
      let role = null;
      if (idCol < 0 && ID_RE.test(label)) { role = 'ID'; idCol = c; }
      columns.push({
        idx: c,
        colLetter: SchemaModule.colIndexToLetter(c),
        label,
        catL1: curL1 || TAB.name,
        catL2: role === 'ID' ? '' : curL2,
        type,
        options,
        year,
        role
      });
    }
    let typeCol = -1;
    for (let c = 0; c < columns.length && typeCol < 0; c++) {
      if (!columns[c].role && CONF.LINE_TYPE_HEADER_RE && CONF.LINE_TYPE_HEADER_RE.test(columns[c].label)) typeCol = c;
    }
    if (typeCol >= 0) columns[typeCol].role = 'LINE_TYPE';
    return { columns, idCol, typeCol };
  }

  function linesFromGrid_(grid, formulas, idCol, lastCol, firstRow) {
    const lines = [];
    for (let r = 0; r < grid.length; r++) {
      const raw = grid[r] || [];
      const id = idCol >= 0 ? String(raw[idCol] == null ? '' : raw[idCol]).trim() : '';
      if (!id) continue;
      const v = new Array(lastCol);
      const f = [];
      const fl = (formulas && formulas[r]) || [];
      for (let c = 0; c < lastCol; c++) {
        let val = raw[c];
        if (val === undefined || val === null) val = '';
        if (val instanceof Date) {
          val = val.getFullYear() + '-' + String(val.getMonth() + 1).padStart(2, '0') + '-' + String(val.getDate()).padStart(2, '0');
        }
        v[c] = val;
        if (fl[c] && String(fl[c]).charAt(0) === '=') f.push(c);
      }
      lines.push({ _row: firstRow + r, id, v, f });
    }
    return lines;
  }

  // A date column holds yyyy-mm-dd, whatever the cell's display format: the
  // Sheets API gives dates as day serials.
  function isoDates_(lines, columns) {
    const dateCols = (columns || []).filter(col => col.type === 'date').map(col => col.idx);
    if (dateCols.length) {
      lines.forEach(line => dateCols.forEach(c => {
        if (typeof line.v[c] === 'number' && line.v[c] > 0) line.v[c] = FastSheetReader.serialToIsoDate(line.v[c]);
      }));
    }
    return lines;
  }

  function packed_(sheetName, lastCol, top, dropdowns, grid, formulas) {
    const { columns, idCol, typeCol } = buildColumns_(
      lastCol, top, dropdowns && dropdowns.colOptions, dropdowns && dropdowns.validationTypes
    );
    const lines = isoDates_(idCol >= 0 ? linesFromGrid_(grid, formulas, idCol, lastCol, APP_CONFIG.ROWS.DATA_START) : [], columns);
    return {
      available: true,
      sheetName,
      headerSig: headerSig_(lastCol, top),
      columns,
      idCol,
      typeCol,
      lines,
      _cachedAt: Date.now()
    };
  }

  // Sheets API path: four reads, no SpreadsheetApp.
  function readFast_() {
    if (!FastSheetReader.isAvailable()) return null;
    try {
      const ssId = APP_CONFIG.MASTER_SPREADSHEET_ID;
      const meta = Sheets.Spreadsheets.get(ssId, { fields: 'sheets(properties(sheetId,title))' });
      const found = ((meta && meta.sheets) || []).find(s =>
        s.properties && s.properties.sheetId !== APP_CONFIG.MAIN_SHEET_GID && isTabTitle_(s.properties.title)
      );
      if (!found) return { available: false };
      const title = found.properties.title;
      const quoted = FastSheetReader.quoteSheet(title);
      const headerBatch = Sheets.Spreadsheets.Values.batchGet(ssId, {
        ranges: [quoted + '!1:' + APP_CONFIG.ROWS.HEADERS],
        valueRenderOption: 'FORMATTED_VALUE'
      });
      const top = (headerBatch.valueRanges && headerBatch.valueRanges[0] && headerBatch.valueRanges[0].values) || [];
      const all = Sheets.Spreadsheets.Values.get(ssId, quoted, {
        valueRenderOption: 'UNFORMATTED_VALUE',
        dateTimeRenderOption: 'SERIAL_NUMBER'
      });
      const formulaRes = Sheets.Spreadsheets.Values.get(ssId, quoted, { valueRenderOption: 'FORMULA' });
      const grid = ((all && all.values) || []).slice(APP_CONFIG.ROWS.DATA_START - 1);
      const formulas = ((formulaRes && formulaRes.values) || []).slice(APP_CONFIG.ROWS.DATA_START - 1);
      let lastCol = 0;
      top.forEach(line => { if (line && line.length > lastCol) lastCol = line.length; });
      if (!lastCol) return { available: false };
      let dropdowns = null;
      try {
        dropdowns = FastSheetReader.readDropdownRules(ssId, quoted, lastCol);
      } catch (dropErr) {
        console.warn('[' + TAB.name + ' dropdowns]', dropErr);
      }
      return packed_(title, lastCol, top, dropdowns, grid, formulas);
    } catch (err) {
      console.warn('[' + TAB.name + ' readFast_ fallback]', err);
      return null;
    }
  }

  function readValidations_(sheet, lastCol) {
    const colOptions = new Array(lastCol).fill(null);
    const validationTypes = new Array(lastCol).fill('');
    const lastRow = sheet.getLastRow();
    if (lastRow < APP_CONFIG.ROWS.DATA_START) return { colOptions, validationTypes };
    const scan = Math.min((CONF.SCAN_ROWS || 8), lastRow - APP_CONFIG.ROWS.DATA_START + 1);
    const rules = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, scan, lastCol).getDataValidations();
    for (let r = 0; r < rules.length; r++) {
      for (let c = 0; c < lastCol; c++) {
        const rule = rules[r][c];
        if (!rule || colOptions[c] || validationTypes[c]) continue;
        const kind = String(rule.getCriteriaType());
        const args = rule.getCriteriaValues() || [];
        if (kind === 'VALUE_IN_LIST') {
          colOptions[c] = (args[0] || []).map(v => String(v).trim()).filter(Boolean);
        } else if (kind === 'VALUE_IN_RANGE' && args[0] && args[0].getValues) {
          const seen = {};
          const list = [];
          args[0].getDisplayValues().forEach(line => line.forEach(v => {
            const t = String(v || '').trim();
            if (t && !seen[t]) { seen[t] = true; list.push(t); }
          }));
          if (list.length && list.length <= 200) colOptions[c] = list;
        } else if (kind === 'CHECKBOX') {
          validationTypes[c] = 'checkbox';
        } else if (kind.indexOf('DATE') === 0) {
          validationTypes[c] = 'date';
        }
      }
    }
    return { colOptions, validationTypes };
  }

  function readSlow_(ssOpt) {
    const ss = ssOpt || SysModule.ensureInitialized();
    const sheet = findSheet_(ss);
    if (!sheet) return { available: false };
    const lastCol = sheet.getLastColumn();
    if (!lastCol) return { available: false };
    const top = sheet.getRange(1, 1, APP_CONFIG.ROWS.HEADERS, lastCol).getDisplayValues();
    const lastRow = sheet.getLastRow();
    let grid = [];
    let formulas = [];
    if (lastRow >= APP_CONFIG.ROWS.DATA_START) {
      const range = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, lastRow - APP_CONFIG.ROWS.DATA_START + 1, lastCol);
      grid = range.getValues();
      formulas = range.getFormulas();
    }
    return packed_(sheet.getName(), lastCol, top, readValidations_(sheet, lastCol), grid, formulas);
  }

  function read(opts) {
    const force = Boolean(opts && opts.force);
    if (!force) {
      const cached = CacheHelper.getJson(CACHE_KEY);
      if (cached && (cached.available === false || Array.isArray(cached.lines))) return { ...cached, _fromCache: true };
    }
    const data = readFast_() || readSlow_(opts && opts.ss);
    CacheHelper.putJson(CACHE_KEY, data, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
    return data;
  }

  function cachedIfAny() {
    const cached = CacheHelper.getJson(CACHE_KEY);
    return cached && (cached.available === false || Array.isArray(cached.lines)) ? cached : null;
  }

  function sameValue_(a, b) {
    const x = a == null ? '' : a;
    const y = b == null ? '' : b;
    if (typeof x === 'number' || typeof y === 'number') {
      if (x === '' || y === '') return x === y;
      return Number(x) === Number(y);
    }
    return String(x) === String(y);
  }

  function parseFor_(col, raw) {
    const parsed = ProjectModule.parseInput(raw, col);
    return typeof parsed === 'string' ? ProjectModule.asSheetLiteral(parsed) : parsed;
  }

  function writeSpans_(sheet, row, changes) {
    changes.sort((a, b) => a.c - b.c);
    let i = 0;
    while (i < changes.length) {
      let j = i;
      while (j + 1 < changes.length && changes[j + 1].c === changes[j].c + 1) j++;
      const values = [];
      for (let k = i; k <= j; k++) values.push(changes[k].value);
      sheet.getRange(row, changes[i].c + 1, 1, values.length).setValues([values]);
      i = j + 1;
    }
  }

  // The topic's lines as they are in the sheet now (read from the ID column).
  function readTopicLines_(sheet, lastCol, idCol, projectId, columns) {
    const lastRow = sheet.getLastRow();
    if (lastRow < APP_CONFIG.ROWS.DATA_START) return [];
    const count = lastRow - APP_CONFIG.ROWS.DATA_START + 1;
    const ids = sheet.getRange(APP_CONFIG.ROWS.DATA_START, idCol + 1, count, 1).getDisplayValues();
    const want = String(projectId).trim().toUpperCase();
    const rows = [];
    for (let r = 0; r < count; r++) {
      if (String(ids[r][0] || '').trim().toUpperCase() === want) rows.push(APP_CONFIG.ROWS.DATA_START + r);
    }
    if (!rows.length) return [];
    const first = rows[0];
    const block = sheet.getRange(first, 1, rows[rows.length - 1] - first + 1, lastCol);
    const values = block.getValues();
    const formulas = block.getFormulas();
    const keep = rows.map(row => row - first);
    return isoDates_(linesFromGrid_(
      keep.map(i => values[i]), keep.map(i => formulas[i]), idCol, lastCol, 0
    ).map((line, i) => ({ ...line, _row: rows[i] })), columns);
  }

  function patchCache_(projectId, freshLines, headerSig) {
    const cached = cachedIfAny();
    if (!cached || !cached.available || cached.headerSig !== headerSig) {
      CacheHelper.remove(CACHE_KEY);
      return;
    }
    const want = String(projectId).trim().toUpperCase();
    const freshRows = {};
    freshLines.forEach(line => { freshRows[line._row] = true; });
    cached.lines = cached.lines
      .filter(line => String(line.id).trim().toUpperCase() !== want && !freshRows[line._row])
      .concat(freshLines)
      .sort((a, b) => a._row - b._row);
    cached._cachedAt = Date.now();
    CacheHelper.putJson(CACHE_KEY, cached, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
  }

  // Writes one topic's lines. The caller holds the script lock.
  // lines: [{ row, base: { colIdx: value }, values: { colIdx: value } }]; row 0 is a new line;
  // { row, remove: true } deletes that sheet row (only a line added to the topic, never
  // the first line of a Type, which every topic keeps).
  // A line's type may change only while another line of the topic keeps it.
  function assertTypesKept_(sheet, lastCol, idCol, typeCol, typeLabel, projectId, typeChanges, removedRows) {
    const current = readTopicLines_(sheet, lastCol, idCol, projectId);
    const label = v => String(v == null ? '' : v).trim();
    const before = {};
    current.forEach(line => { const t = label(line.v[typeCol]); if (t) before[t] = true; });
    const after = {};
    current.forEach(line => {
      if (removedRows && removedRows[line._row]) return;
      const t = Object.prototype.hasOwnProperty.call(typeChanges, line._row) ? label(typeChanges[line._row]) : label(line.v[typeCol]);
      if (t) after[t] = true;
    });
    const lost = Object.keys(before).filter(t => !after[t]);
    if (lost.length) {
      throw new Error('Each ' + typeLabel + ' keeps its ' + TAB.name + ' line: ' + projectId + ' would have no line left for "' + lost.join('", "') + '". Add a line with another ' + typeLabel + ' instead. Nothing was saved.');
    }
  }

  // createTopic: the topic is new, so every type choice it lacks gets a line.
  function writeLinesLocked_(ss, effectiveUser, projectId, lines, expectedSig, createTopic) {
    const sheet = findSheet_(ss);
    if (!sheet) throw new Error('The ' + TAB_LABEL + ' was not found in the spreadsheet.');
    const lastCol = sheet.getLastColumn();
    const top = sheet.getRange(1, 1, APP_CONFIG.ROWS.HEADERS, lastCol).getDisplayValues();
    const sig = headerSig_(lastCol, top);
    if (expectedSig && expectedSig !== sig) {
      CacheHelper.remove(CACHE_KEY);
      throw new Error(TAB_LABEL + ' columns were modified since you opened the app. Nothing was saved — click Refresh and try again.');
    }
    const { columns, idCol, typeCol } = buildColumns_(
      lastCol, top,
      createTopic ? readValidations_(sheet, lastCol).colOptions : null,
      null
    );
    if (idCol < 0) throw new Error(TAB_LABEL + ' structure error: no "Topic ID S&S" column on row 4.');
    const categoryAccess = CategoryAccess.readMap();
    const want = String(projectId).trim().toUpperCase();

    const removals = createTopic ? [] : (lines || []).filter(line => line && line.remove && Number(line.row) >= APP_CONFIG.ROWS.DATA_START);
    const removedRows = {};
    removals.forEach(line => { removedRows[Number(line.row)] = true; });
    const updates = (lines || []).filter(line => line && !line.remove && Number(line.row) >= APP_CONFIG.ROWS.DATA_START && !removedRows[Number(line.row)]);
    let additions = (lines || []).filter(line => line && !line.remove && !(Number(line.row) >= APP_CONFIG.ROWS.DATA_START));
    if (createTopic) {
      const types = typeCol >= 0 ? (columns[typeCol].options || []) : [];
      const has = {};
      additions.forEach(line => {
        const t = String((line.values || {})[typeCol] == null ? '' : line.values[typeCol]).trim();
        if (t) has[t] = true;
      });
      const missing = types.filter(type => !has[type]).map(type => ({ values: { [typeCol]: type } }));
      additions = missing.concat(additions.filter(line => {
        // A blank line is dropped when the type lines already stand for the topic.
        return types.length === 0 || Object.keys(line.values || {}).some(k => String(line.values[k] == null ? '' : line.values[k]).trim() !== '');
      }));
      if (!additions.length) additions = [{ values: {} }];
      const order = {};
      types.forEach((type, i) => { order[type] = i; });
      const rank = line => {
        const t = String((line.values || {})[typeCol] == null ? '' : line.values[typeCol]).trim();
        return Object.prototype.hasOwnProperty.call(order, t) ? order[t] : types.length;
      };
      additions = additions.map((line, i) => ({ line, i })).sort((a, b) => (rank(a.line) - rank(b.line)) || (a.i - b.i)).map(x => x.line);
    }

    const conflicts = [];
    const pending = [];
    if (updates.length) {
      const rowsWanted = updates.map(line => Number(line.row));
      const first = Math.min.apply(null, rowsWanted);
      const last = Math.max.apply(null, rowsWanted);
      const block = sheet.getRange(first, 1, last - first + 1, lastCol);
      const values = block.getValues();
      const formulas = block.getFormulas();
      updates.forEach(line => {
        const r = Number(line.row) - first;
        const current = values[r] || [];
        const currentFormulas = formulas[r] || [];
        if (String(current[idCol] == null ? '' : current[idCol]).trim().toUpperCase() !== want) {
          conflicts.push('row ' + line.row + ' no longer belongs to ' + projectId);
          return;
        }
        const changes = [];
        Object.keys(line.values || {}).forEach(key => {
          const c = Number(key);
          const col = columns[c];
          if (!col || c === idCol) return;
          if (currentFormulas[c] && String(currentFormulas[c]).charAt(0) === '=') return;
          const next = ProjectModule.parseInput(line.values[key], col);
          if (sameValue_(current[c], next)) return;
          CategoryAccess.assertCanEdit(effectiveUser, col, categoryAccess);
          if (line.base && Object.prototype.hasOwnProperty.call(line.base, key) && !sameValue_(current[c], ProjectModule.parseInput(line.base[key], col))) {
            conflicts.push('"' + col.label + '" on row ' + line.row);
            return;
          }
          changes.push({ c, value: parseFor_(col, line.values[key]) });
        });
        if (changes.length) pending.push({ row: Number(line.row), changes });
      });
    }
    if (removals.length) {
      // Only an added line goes: the topic keeps the first line of each Type
      // (or its first line when the tab has no Type column).
      const current = readTopicLines_(sheet, lastCol, idCol, projectId, columns);
      const kept = {};
      const seen = {};
      current.forEach((line, i) => {
        const t = typeCol >= 0 ? String(line.v[typeCol] == null ? '' : line.v[typeCol]).trim() : '';
        if (typeCol >= 0 ? (t && !seen[t]) : i === 0) { kept[line._row] = true; if (t) seen[t] = true; }
      });
      const byRow = {};
      current.forEach(line => { byRow[line._row] = line; });
      removals.forEach(line => {
        const row = Number(line.row);
        const found = byRow[row];
        if (!found) { conflicts.push('row ' + row + ' no longer belongs to ' + projectId); return; }
        if (kept[row]) {
          throw new Error('Row ' + row + ' is the line every topic keeps' + (typeCol >= 0 ? ' for its ' + columns[typeCol].label + ' "' + String(found.v[typeCol]).trim() + '"' : '') + ': only added lines can be deleted. Nothing was saved.');
        }
        columns.forEach(col => {
          if (col.idx === idCol) return;
          const v = found.v[col.idx];
          if (v !== '' && v != null) CategoryAccess.assertCanEdit(effectiveUser, col, categoryAccess);
        });
      });
    }
    if (conflicts.length) {
      CacheHelper.remove(CACHE_KEY);
      throw new Error('Conflict detected on the ' + TAB_LABEL + ' — ' + conflicts.join(', ') + '. Nothing was overwritten; click Refresh and re-apply your change.');
    }

    additions.forEach(line => {
      Object.keys(line.values || {}).forEach(key => {
        const col = columns[Number(key)];
        if (col && Number(key) !== idCol && String(line.values[key] == null ? '' : line.values[key]).trim() !== '') {
          CategoryAccess.assertCanEdit(effectiveUser, col, categoryAccess);
        }
      });
    });

    if (typeCol >= 0) {
      const typeChanges = {};
      pending.forEach(item => item.changes.forEach(change => {
        if (change.c === typeCol) typeChanges[item.row] = change.value;
      }));
      if (Object.keys(typeChanges).length || removals.length) {
        assertTypesKept_(sheet, lastCol, idCol, typeCol, columns[typeCol].label, projectId, typeChanges, removedRows);
      }
    }

    pending.forEach(item => writeSpans_(sheet, item.row, item.changes));

    if (additions.length) {
      const lastRow = Math.max(sheet.getLastRow(), APP_CONFIG.ROWS.HEADERS);
      const startRow = lastRow + 1;
      const needed = startRow + additions.length - 1 - sheet.getMaxRows();
      if (needed > 0) sheet.insertRowsAfter(sheet.getMaxRows(), needed);
      const refRow = lastRow >= APP_CONFIG.ROWS.DATA_START ? lastRow : 0;
      const refFormulas = refRow ? sheet.getRange(refRow, 1, 1, lastCol).getFormulas()[0] : [];
      const block = [];
      additions.forEach(line => {
        const out = new Array(lastCol).fill('');
        out[idCol] = projectId;
        Object.keys(line.values || {}).forEach(key => {
          const c = Number(key);
          const col = columns[c];
          if (!col || c === idCol) return;
          out[c] = parseFor_(col, line.values[key]);
        });
        block.push(out);
      });
      const dest = sheet.getRange(startRow, 1, block.length, lastCol);
      dest.setValues(block);
      if (refRow) {
        // Number formats of the last line, not its whole format: PASTE_FORMAT
        // would also copy its borders (the black lines closing the table).
        const ref = sheet.getRange(refRow, 1, 1, lastCol);
        // Dropdowns: the rule the app offers, i.e. the first one in each column
        // of the first lines (readValidations_), else the last line's. Never the
        // last line's alone: a row typed by hand below the table can carry
        // another tab's lists (a tab made by copying BUDGET, for instance).
        // Copied cell to cell (PASTE_DATA_VALIDATION), never rebuilt with
        // setDataValidations: a rule set by script loses the dropdown's display
        // style (arrow or chip), which Apps Script cannot read or set.
        const firstRules = sheet.getRange(APP_CONFIG.ROWS.DATA_START, 1, Math.min(CONF.SCAN_ROWS || 8, refRow - APP_CONFIG.ROWS.DATA_START + 1), lastCol).getDataValidations();
        const sourceRow = [];
        for (let c = 0; c < lastCol; c++) {
          sourceRow[c] = refRow;
          for (let r = 0; r < firstRules.length; r++) {
            if (firstRules[r][c]) { sourceRow[c] = APP_CONFIG.ROWS.DATA_START + r; break; }
          }
        }
        // One copy per run of columns that share their source row (usually one or two).
        let from = 0;
        while (from < lastCol) {
          let to = from;
          while (to + 1 < lastCol && sourceRow[to + 1] === sourceRow[from]) to++;
          sheet.getRange(sourceRow[from], from + 1, 1, to - from + 1).copyTo(
            sheet.getRange(startRow, from + 1, block.length, to - from + 1),
            SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false
          );
          from = to + 1;
        }
        const numberFormats = ref.getNumberFormats()[0];
        dest.setNumberFormats(block.map(() => numberFormats));
        let c = 0;
        while (c < lastCol) {
          const isFormula = col => col !== idCol && refFormulas[col] && String(refFormulas[col]).charAt(0) === '=';
          if (!isFormula(c)) { c++; continue; }
          let end = c;
          while (end + 1 < lastCol && isFormula(end + 1)) end++;
          sheet.getRange(refRow, c + 1, 1, end - c + 1).copyTo(
            sheet.getRange(startRow, c + 1, block.length, end - c + 1),
            SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false
          );
          c = end + 1;
        }
      }
    }

    // Deleted last, from the bottom up, so the row numbers above stay right.
    removals.map(line => Number(line.row)).sort((a, b) => b - a).forEach(row => sheet.deleteRow(row));

    if (pending.length || additions.length || removals.length) SpreadsheetApp.flush();
    const fresh = readTopicLines_(sheet, lastCol, idCol, projectId, columns);
    // A deleted row moves every line below it up: the whole cached tab is stale.
    if (removals.length) CacheHelper.remove(CACHE_KEY);
    else if (pending.length || additions.length) patchCache_(projectId, fresh, sig);
    return {
      projectId,
      headerSig: sig,
      lines: fresh,
      changedRows: pending.length,
      addedRows: additions.length,
      removedRows: removals.length
    };
  }

  // Called by the topic creation, inside its lock. budgetLines comes from the
  // form; whatever it holds, the topic gets one line per Type choice.
  function addLinesForNewTopic(ss, effectiveUser, projectId, budgetLines) {
    if (!findSheet_(ss)) return null;
    const lines = (Array.isArray(budgetLines) ? budgetLines : [])
      .map(line => ({ values: (line && line.values) || {} }));
    return writeLinesLocked_(ss, effectiveUser, projectId, lines, '', true);
  }

  function saveLines(effectiveUser, payload) {
    if (!payload || typeof payload !== 'object') throw new Error('Invalid payload data.');
    const projectId = String(payload.projectId || '').trim();
    if (!projectId) throw new Error('A topic ID is required.');
    const lines = Array.isArray(payload.lines) ? payload.lines : [];
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) throw new Error('Concurrent save in progress. Please try again in a few seconds.');
    try {
      const ss = SysModule.ensureInitialized();
      const owner = ProjectModule.topicOwner3d(ss, projectId);
      if (owner === null) throw new Error('Topic "' + projectId + '" not found on the master tab.');
      if (!AuthModule.canEdit3Digit(effectiveUser, owner)) {
        throw new Error('Update denied: topic ' + projectId + ' belongs to scope "' + owner + '", outside your current scope.');
      }
      return writeLinesLocked_(ss, effectiveUser, projectId, lines, String(payload.headerSig || ''));
    } finally {
      lock.releaseLock();
    }
  }

  return { read, cachedIfAny, saveLines, addLinesForNewTopic, invalidate: () => CacheHelper.remove(CACHE_KEY), isTabTitle: isTabTitle_ };
}

const BudgetModule = makeLineTabModule_({ name: 'BUDGET', conf: APP_CONFIG.BUDGET_TAB, cacheKey: CACHE_KEYS.BUDGET_TAB });
const FootprintModule = makeLineTabModule_({ name: 'Footprint', conf: APP_CONFIG.FOOTPRINT_TAB, cacheKey: CACHE_KEYS.FOOTPRINT_TAB });

function apiGetBudgetLines(opts) {
  try {
    return { ok: true, data: BudgetModule.read({ force: Boolean(opts && opts.force) }) };
  } catch (err) {
    console.error('[apiGetBudgetLines]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiSaveBudgetLines(payload) {
  try {
    const ss = SysModule.ensureInitialized(false);
    const auth = AuthModule.getAuthContext(ss, AuthModule.readUsersFromSheet(ss));
    return { ok: true, data: BudgetModule.saveLines(auth.effectiveUser, payload) };
  } catch (err) {
    console.error('[apiSaveBudgetLines]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiGetFootprintLines(opts) {
  try {
    return { ok: true, data: FootprintModule.read({ force: Boolean(opts && opts.force) }) };
  } catch (err) {
    console.error('[apiGetFootprintLines]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiSaveFootprintLines(payload) {
  try {
    const ss = SysModule.ensureInitialized(false);
    const auth = AuthModule.getAuthContext(ss, AuthModule.readUsersFromSheet(ss));
    return { ok: true, data: FootprintModule.saveLines(auth.effectiveUser, payload) };
  } catch (err) {
    console.error('[apiSaveFootprintLines]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

// =============================================================================
// FAQ — the "FAQ" tab of the master sheet. Anyone who opens the app can read
// it and ask a question (their email and the time are written with it);
// administrators answer, edit an answer or delete a question.
// =============================================================================
const FaqModule = (() => {
  const TITLE_RES = {
    user: /^(user|e-?mail|asked by)$/i,
    timestamp: /^(time\s*stamp|date)$/i,
    question: /^questions?$/i,
    answer: /^(answers?|r[ée]ponses?)$/i
  };

  function isFaqTitle_(title) {
    const name = String(title || '').trim().toLowerCase();
    return (APP_CONFIG.FAQ_TAB.ALIASES || []).some(alias => String(alias).trim().toLowerCase() === name);
  }

  function findSheet_(ss) {
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      if (SysModule.isMainSheet(sheets[i])) continue;
      if (isFaqTitle_(sheets[i].getName())) return sheets[i];
    }
    return null;
  }

  // Column index (0-based) of each field, from the row-4 titles.
  function columnsOf_(titles) {
    const cols = { user: -1, timestamp: -1, question: -1, answer: -1 };
    (titles || []).forEach((raw, c) => {
      const t = String(raw == null ? '' : raw).replace(/\s+/g, ' ').trim();
      Object.keys(TITLE_RES).forEach(key => {
        if (cols[key] < 0 && TITLE_RES[key].test(t)) cols[key] = c;
      });
    });
    return cols;
  }

  function cell_(row, c) {
    if (c < 0 || !row) return '';
    const v = row[c];
    return v == null ? '' : String(v).trim();
  }

  const STAMP_FORMAT = 'yyyy-MM-dd HH:mm:ss';

  // Timestamp with hours, minutes and seconds, whatever the column's format:
  // a Date (SpreadsheetApp), a day serial (Sheets API), or text kept as written.
  function stamp_(value, tz) {
    if (value === null || value === undefined || value === '') return '';
    if (Object.prototype.toString.call(value) === '[object Date]') {
      return isNaN(value.getTime()) ? '' : Utilities.formatDate(value, tz, STAMP_FORMAT);
    }
    if (typeof value === 'number' && isFinite(value) && value > 1) {
      // A serial counts days from 1899-12-30 in the sheet's own time zone:
      // read as UTC it gives that wall-clock time back.
      const ms = Math.round((value - 25569) * 86400) * 1000;
      return Utilities.formatDate(new Date(ms), 'UTC', STAMP_FORMAT);
    }
    return String(value).trim();
  }

  // grid: the tab's values from row 1 (raw values; titles as text).
  function packed_(title, grid, tz) {
    const titles = grid[APP_CONFIG.ROWS.HEADERS - 1] || [];
    const cols = columnsOf_(titles);
    if (cols.question < 0) {
      return { available: false, sheetName: title, error: 'The ' + title + ' tab has no "Question" title on row ' + APP_CONFIG.ROWS.HEADERS + '.' };
    }
    const entries = [];
    for (let r = APP_CONFIG.ROWS.DATA_START - 1; r < grid.length; r++) {
      const row = grid[r];
      const question = cell_(row, cols.question);
      if (!question) continue;
      entries.push({
        row: r + 1,
        user: cell_(row, cols.user),
        timestamp: cols.timestamp >= 0 && row ? stamp_(row[cols.timestamp], tz) : '',
        question: question,
        answer: cell_(row, cols.answer)
      });
    }
    return { available: true, sheetName: title, columns: cols, entries: entries, readAt: Date.now() };
  }

  function readFast_() {
    if (!FastSheetReader.isAvailable()) return null;
    try {
      const ssId = APP_CONFIG.MASTER_SPREADSHEET_ID;
      const meta = Sheets.Spreadsheets.get(ssId, { fields: 'sheets(properties(sheetId,title))' });
      const found = ((meta && meta.sheets) || []).find(sh =>
        sh.properties && sh.properties.sheetId !== APP_CONFIG.MAIN_SHEET_GID && isFaqTitle_(sh.properties.title)
      );
      if (!found) return { available: false };
      const title = found.properties.title;
      const res = Sheets.Spreadsheets.Values.get(ssId, FastSheetReader.quoteSheet(title), {
        valueRenderOption: 'UNFORMATTED_VALUE',
        dateTimeRenderOption: 'SERIAL_NUMBER'
      });
      return packed_(title, (res && res.values) || [], 'UTC');
    } catch (err) {
      console.warn('[FaqModule.readFast_ fallback]', err);
      return null;
    }
  }

  function readSheet_(sheet) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (!lastRow || !lastCol) return packed_(sheet.getName(), [], 'UTC');
    const ss = sheet.getParent();
    const tz = (ss && ss.getSpreadsheetTimeZone()) || Session.getScriptTimeZone() || 'Europe/Paris';
    return packed_(sheet.getName(), sheet.getRange(1, 1, lastRow, lastCol).getValues(), tz);
  }

  function readSlow_() {
    const sheet = findSheet_(SysModule.ensureInitialized());
    return sheet ? readSheet_(sheet) : { available: false };
  }

  function read(opts) {
    if (!(opts && opts.force)) {
      const cached = CacheHelper.getJson(CACHE_KEYS.FAQ_TAB);
      if (cached && (cached.available === false || Array.isArray(cached.entries))) return { ...cached, _fromCache: true };
    }
    const data = readFast_() || readSlow_();
    CacheHelper.putJson(CACHE_KEYS.FAQ_TAB, data, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
    return data;
  }

  function invalidate() {
    CacheHelper.remove(CACHE_KEYS.FAQ_TAB);
  }

  function withSheet_(fn) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) throw new Error('Another save is in progress. Please try again in a few seconds.');
    try {
      const sheet = findSheet_(SysModule.ensureInitialized());
      if (!sheet) throw new Error('The FAQ tab was not found in the spreadsheet.');
      const lastCol = Math.max(sheet.getLastColumn(), 1);
      const titles = sheet.getRange(APP_CONFIG.ROWS.HEADERS, 1, 1, lastCol).getDisplayValues()[0];
      const cols = columnsOf_(titles);
      if (cols.question < 0) throw new Error('The FAQ tab has no "Question" title on row ' + APP_CONFIG.ROWS.HEADERS + '.');
      fn(sheet, cols, lastCol);
      SpreadsheetApp.flush();
      const data = readSheet_(sheet);
      CacheHelper.putJson(CACHE_KEYS.FAQ_TAB, data, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
      return data;
    } finally {
      lock.releaseLock();
    }
  }

  function cleanText_(value, max, what) {
    const text = String(value == null ? '' : value).replace(/\r\n?/g, '\n').trim();
    if (text.length > max) throw new Error('The ' + what + ' is too long (' + text.length + ' characters, at most ' + max + ').');
    return text;
  }

  // The row must still hold the question the admin saw: rows move when a line is
  // deleted or inserted on the sheet.
  function assertSameQuestion_(sheet, cols, row, expected) {
    if (!(row >= APP_CONFIG.ROWS.DATA_START) || row > sheet.getLastRow()) {
      throw new Error('This question is no longer on the FAQ tab. Click Refresh in the FAQ and try again.');
    }
    const current = String(sheet.getRange(row, cols.question + 1).getDisplayValue() || '').trim();
    if (current !== String(expected || '').trim()) {
      throw new Error('Row ' + row + ' of the FAQ tab changed since you opened it. Nothing was saved; refresh the FAQ and try again.');
    }
  }

  function ask(realUser, payload) {
    const question = cleanText_(payload && payload.question, APP_CONFIG.FAQ_TAB.MAX_QUESTION, 'question');
    if (!question) throw new Error('Write a question first.');
    return withSheet_((sheet, cols, lastCol) => {
      const out = new Array(lastCol).fill('');
      if (cols.user >= 0) out[cols.user] = realUser.email || '';
      if (cols.timestamp >= 0) out[cols.timestamp] = new Date();
      out[cols.question] = question;
      const row = Math.max(sheet.getLastRow(), APP_CONFIG.ROWS.HEADERS) + 1;
      if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
      sheet.getRange(row, 1, 1, lastCol).setValues([out]);
      // The sheet shows the time too, not only the day.
      if (cols.timestamp >= 0) sheet.getRange(row, cols.timestamp + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    });
  }

  function answer(effectiveUser, payload) {
    if (!effectiveUser.isAdmin) throw new Error('Only administrators answer FAQ questions.');
    const text = cleanText_(payload && payload.answer, APP_CONFIG.FAQ_TAB.MAX_ANSWER, 'answer');
    return withSheet_((sheet, cols) => {
      if (cols.answer < 0) throw new Error('The FAQ tab has no "Answer" title on row ' + APP_CONFIG.ROWS.HEADERS + '.');
      const row = Number(payload && payload.row);
      assertSameQuestion_(sheet, cols, row, payload && payload.question);
      sheet.getRange(row, cols.answer + 1).setValue(text);
    });
  }

  function remove(effectiveUser, payload) {
    if (!effectiveUser.isAdmin) throw new Error('Only administrators delete FAQ questions.');
    return withSheet_((sheet, cols) => {
      const row = Number(payload && payload.row);
      assertSameQuestion_(sheet, cols, row, payload && payload.question);
      sheet.deleteRow(row);
    });
  }

  return { read, ask, answer, remove, invalidate, isFaqTitle: isFaqTitle_ };
})();

function apiGetFaq(opts) {
  try {
    return { ok: true, data: FaqModule.read({ force: Boolean(opts && opts.force) }) };
  } catch (err) {
    console.error('[apiGetFaq]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

// action: 'ASK' (anyone), 'ANSWER' or 'DELETE' (administrators).
function apiFaqAction(payload) {
  try {
    const ss = SysModule.ensureInitialized(false);
    const auth = AuthModule.getAuthContext(ss, AuthModule.readUsersFromSheet(ss));
    const action = String((payload && payload.action) || '').toUpperCase();
    let data;
    if (action === 'ASK') data = FaqModule.ask(auth.realUser, payload);
    else if (action === 'ANSWER') data = FaqModule.answer(auth.effectiveUser, payload);
    else if (action === 'DELETE') data = FaqModule.remove(auth.effectiveUser, payload);
    else throw new Error('Unknown FAQ action.');
    return { ok: true, data: data };
  } catch (err) {
    console.error('[apiFaqAction]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiBootstrap() {
  try {
    const cachedMeta = CacheHelper.getSmallJson(CACHE_KEYS.SYS_META);
    const cachedLive = CacheHelper.getJson(CACHE_KEYS.LIVE_TAB);

    // 1. Warm path (~150ms): serve immediately from CacheService
    if (
      cachedMeta && Array.isArray(cachedMeta.milestones) && Array.isArray(cachedMeta.users) &&
      cachedLive && Array.isArray(cachedLive.rows) && Array.isArray(cachedLive.schema) && cachedLive.headerSig
    ) {
      const auth = AuthModule.getAuthContext(null, cachedMeta.users);
      return {
        ok: true,
        data: {
          user: auth.effectiveUser,
          realUser: auth.realUser,
          demoOverride: auth.demoOverride,
          milestones: cachedMeta.milestones,
          categoryAccess: CategoryAccess.readMap(),
          initialTab: {
            tabId: 'PROJECTS',
            isReadOnlyTab: false,
            snapshotInfo: null,
            _fromCache: true,
            _cachedAt: cachedLive._cachedAt || 0,
            headerSig: cachedLive.headerSig,
            schema: cachedLive.schema,
            categories: cachedLive.categories,
            rows: cachedLive.rows,
            distinct3Digits: cachedLive.distinct3Digits,
            missingRoles: cachedLive.missingRoles || [],
            rowsComplete: cachedLive.rowsComplete !== false,
            nextSheetRow: cachedLive.nextSheetRow || 0,
            lastSheetRow: cachedLive.lastSheetRow || 0
          },
          isLiveSynced: false,
          appInfo: {
            spreadsheetTitle: cachedMeta.spreadsheetTitle,
            mainSheetName: cachedMeta.mainSheetName || APP_CONFIG.MAIN_SHEET_NAME,
            masterUrl: auth.realUser.isAdmin ? SysModule.getMasterUrl() : '',
            archiveFolderUrl: auth.realUser.isAdmin ? SysModule.getArchiveFolderUrlSafe() : ''
          }
        }
      };
    }

    // 2. Cold path: first 10 topics, then the client pages the rest
    const fastBundle = FastSheetReader.fetchMasterBundle({
      forceSchema: false,
      previewRows: APP_CONFIG.PREVIEW_ROWS
    });
    if (fastBundle) {
      const auth = AuthModule.getAuthContext(null, fastBundle.meta.users);
      const previewDone = fastBundle.liveTab.rowsComplete !== false;
      return {
        ok: true,
        data: {
          user: auth.effectiveUser,
          realUser: auth.realUser,
          demoOverride: auth.demoOverride,
          milestones: fastBundle.meta.milestones,
          categoryAccess: CategoryAccess.readMap(),
          initialTab: fastBundle.liveTab,
          isLiveSynced: previewDone,
          appInfo: {
            spreadsheetTitle: fastBundle.meta.spreadsheetTitle,
            mainSheetName: fastBundle.meta.mainSheetName || APP_CONFIG.MAIN_SHEET_NAME,
            masterUrl: auth.realUser.isAdmin ? SysModule.getMasterUrl() : '',
            archiveFolderUrl: auth.realUser.isAdmin ? SysModule.getArchiveFolderUrlSafe() : ''
          }
        }
      };
    }

    // 3. Sheets API unavailable. A full SpreadsheetApp read here is what keeps the
    // loader up on a versioned deployment. Return the first rows and let the
    // client finish the read behind the orange bar, same as a cache hit.
    const ss = SysModule.ensureInitialized(true);
    const meta = SysModule.getSystemMeta(true, ss);
    const auth = AuthModule.getAuthContext(ss, meta.users);
    const initialTab = ProjectModule.getTabPayload('PROJECTS', auth.effectiveUser, {
      ss,
      milestones: meta.milestones,
      forceRefresh: true,
      previewOnly: true
    });

    return {
      ok: true,
      data: {
        user: auth.effectiveUser,
        realUser: auth.realUser,
        demoOverride: auth.demoOverride,
        milestones: meta.milestones,
        categoryAccess: CategoryAccess.readMap(),
        initialTab,
        isLiveSynced: false,
        appInfo: {
          spreadsheetTitle: meta.spreadsheetTitle,
          mainSheetName: meta.mainSheetName || APP_CONFIG.MAIN_SHEET_NAME,
          masterUrl: auth.realUser.isAdmin ? SysModule.getMasterUrl() : '',
          archiveFolderUrl: auth.realUser.isAdmin ? SysModule.getArchiveFolderUrlSafe() : ''
        }
      }
    };
  } catch (err) {
    console.error('[apiBootstrap]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiLoadMoreRows(opts) {
  try {
    const startRow = Math.max(APP_CONFIG.ROWS.DATA_START, Number(opts && opts.startRow) || APP_CONFIG.ROWS.DATA_START);
    const lastSheetRow = Number(opts && opts.lastSheetRow) || 0;
    const expectedSig = String((opts && opts.headerSig) || '');
    const cached = CacheHelper.getJson(CACHE_KEYS.LIVE_TAB);
    if (!cached || !Array.isArray(cached.schema) || !cached.headerSig) {
      throw new Error('The first rows are not ready yet. Reload the page.');
    }
    if (expectedSig && expectedSig !== cached.headerSig) {
      throw new Error('Master Sheet columns were modified since you opened the app. Click Refresh.');
    }
    if (!lastSheetRow || startRow > lastSheetRow) {
      cached.rowsComplete = true;
      cached.nextSheetRow = startRow;
      CacheHelper.putJson(CACHE_KEYS.LIVE_TAB, cached, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
      return {
        ok: true,
        data: {
          rows: [],
          distinct3Digits: cached.distinct3Digits || [],
          nextSheetRow: startRow,
          rowsComplete: true,
          headerSig: cached.headerSig
        }
      };
    }

    const meta = CacheHelper.getSmallJson(CACHE_KEYS.SYS_META);
    const sheetName = (meta && meta.mainSheetName) || APP_CONFIG.MAIN_SHEET_NAME;
    const chunk = Math.max(1, APP_CONFIG.ROW_CHUNK_ROWS);
    const endRow = Math.min(lastSheetRow, startRow + chunk - 1);
    const windowRows = FastSheetReader.fetchRowWindow(sheetName, cached.schema, startRow, endRow);
    if (!windowRows) throw new Error('Sheets API is not available.');

    const rowsComplete = endRow >= lastSheetRow;
    const nextSheetRow = endRow + 1;
    const distinct = {};
    (cached.distinct3Digits || []).concat(windowRows.distinct3Digits || []).forEach(code => {
      if (code) distinct[code] = true;
    });
    (windowRows.rows || []).forEach(row => { if (row._3d) distinct[row._3d] = true; });

    // Each window is kept under its own key; the shared table is written once,
    // with the last window, instead of being rewritten after every window.
    const partKey = CACHE_KEYS.LIVE_TAB + '_PART_' + startRow;
    if (!rowsComplete) {
      CacheHelper.putJson(partKey, { headerSig: cached.headerSig, rows: windowRows.rows || [] }, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
    } else if (cached.rowsComplete === false) {
      const byRow = {};
      (cached.rows || []).forEach(row => { byRow[row._row] = row; });
      let partsOk = true;
      const firstPart = Number(cached.nextSheetRow) || APP_CONFIG.ROWS.DATA_START;
      for (let at = firstPart; at < startRow && partsOk; at += chunk) {
        const part = CacheHelper.getJson(CACHE_KEYS.LIVE_TAB + '_PART_' + at);
        if (!part || part.headerSig !== cached.headerSig || !Array.isArray(part.rows)) partsOk = false;
        else part.rows.forEach(row => { byRow[row._row] = row; });
        CacheHelper.remove(CACHE_KEYS.LIVE_TAB + '_PART_' + at);
      }
      (windowRows.rows || []).forEach(row => { byRow[row._row] = row; });
      if (partsOk) {
        const merged = Object.keys(byRow).map(key => byRow[key]);
        merged.sort((a, b) => a._row - b._row);
        merged.forEach(row => { if (row._3d) distinct[row._3d] = true; });
        cached.rows = merged;
        cached.distinct3Digits = Object.keys(distinct).sort();
        cached.rowsComplete = true;
        cached.nextSheetRow = nextSheetRow;
        cached.lastSheetRow = lastSheetRow;
        cached._cachedAt = Date.now();
        CacheHelper.putJson(CACHE_KEYS.LIVE_TAB, cached, APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
      }
    }

    return {
      ok: true,
      data: {
        rows: windowRows.rows || [],
        distinct3Digits: Object.keys(distinct).sort(),
        nextSheetRow,
        rowsComplete,
        headerSig: cached.headerSig
      }
    };
  } catch (err) {
    console.error('[apiLoadMoreRows]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiSyncLiveState(opts) {
  try {
    const forceSchema = Boolean(opts && opts.forceSchema);
    const fastBundle = FastSheetReader.fetchMasterBundle({ forceSchema });

    if (fastBundle) {
      const auth = AuthModule.getAuthContext(null, fastBundle.meta.users);
      return {
        ok: true,
        data: {
          user: auth.effectiveUser,
          realUser: auth.realUser,
          demoOverride: auth.demoOverride,
          milestones: fastBundle.meta.milestones,
          categoryAccess: CategoryAccess.readMap(),
          liveTab: fastBundle.liveTab,
          isLiveSynced: true,
          appInfo: {
            spreadsheetTitle: fastBundle.meta.spreadsheetTitle,
            mainSheetName: fastBundle.meta.mainSheetName || APP_CONFIG.MAIN_SHEET_NAME,
            masterUrl: auth.realUser.isAdmin ? SysModule.getMasterUrl() : '',
            archiveFolderUrl: auth.realUser.isAdmin ? SysModule.getArchiveFolderUrlSafe() : ''
          }
        }
      };
    }

    const ss = SysModule.ensureInitialized(forceSchema);
    const meta = SysModule.getSystemMeta(true, ss);
    const auth = AuthModule.getAuthContext(ss, meta.users);
    const liveTab = ProjectModule.getTabPayload('PROJECTS', auth.effectiveUser, {
      ss,
      milestones: meta.milestones,
      forceRefresh: true,
      forceSchema
    });

    return {
      ok: true,
      data: {
        user: auth.effectiveUser,
        realUser: auth.realUser,
        demoOverride: auth.demoOverride,
        milestones: meta.milestones,
        categoryAccess: CategoryAccess.readMap(),
        liveTab,
        isLiveSynced: true,
        appInfo: {
          spreadsheetTitle: meta.spreadsheetTitle,
          mainSheetName: meta.mainSheetName || APP_CONFIG.MAIN_SHEET_NAME,
          masterUrl: auth.realUser.isAdmin ? SysModule.getMasterUrl() : '',
          archiveFolderUrl: auth.realUser.isAdmin ? SysModule.getArchiveFolderUrlSafe() : ''
        }
      }
    };
  } catch (err) {
    console.error('[apiSyncLiveState]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

/**
 * Time-driven trigger target (run every 15 minutes via Apps Script Triggers ⏰)
 * so users consistently hit a warm CacheService even first thing in the morning.
 */
function warmPortfolioCache() {
  try {
    if (FastSheetReader.fetchMasterBundle({ forceSchema: false })) return;
    const ss = SysModule.ensureInitialized(false);
    const meta = SysModule.getSystemMeta(true, ss);
    const adminStub = { email: 'system@airbus.com', role: 'ADMIN', isAdmin: true, allowed3Digits: ['ALL'] };
    ProjectModule.getTabPayload('PROJECTS', adminStub, {
      ss,
      milestones: meta.milestones,
      forceRefresh: true,
      forceSchema: false
    });
  } catch (err) {
    console.error('[warmPortfolioCache]', err);
  }
}

function apiSetDemoScope(config) {
  try {
    const auth = AuthModule.setDemoOverride(null, config);
    return {
      ok: true,
      data: {
        user: auth.effectiveUser,
        realUser: auth.realUser,
        demoOverride: auth.demoOverride
      }
    };
  } catch (err) {
    console.error('[apiSetDemoScope]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiGetTabData(arg) {
  try {
    const isObj = arg && typeof arg === 'object';
    const tabId = isObj ? arg.tabId : arg;
    const forceRefresh = Boolean(isObj && arg.forceRefresh);
    const forceSchema = Boolean(isObj && arg.forceSchema);

    const meta = SysModule.getSystemMeta(forceSchema);
    const auth = AuthModule.getAuthContext(null, meta.users);
    const tabPayload = ProjectModule.getTabPayload(tabId, auth.effectiveUser, {
      milestones: meta.milestones,
      forceRefresh,
      forceSchema
    });
    return { ok: true, data: tabPayload };
  } catch (err) {
    console.error('[apiGetTabData]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiSaveProject(payload) {
  try {
    const ss = SysModule.ensureInitialized(false);
    const freshUsers = AuthModule.readUsersFromSheet(ss);
    const auth = AuthModule.getAuthContext(ss, freshUsers);
    const result = ProjectModule.saveProject(auth.effectiveUser, payload);
    return { ok: true, data: result };
  } catch (err) {
    console.error('[apiSaveProject]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiAdminMilestoneAction(actionPayload) {
  try {
    const auth = AuthModule.getAuthContext();
    const result = SnapshotModule.executeMilestoneAction(
      auth.effectiveUser,
      actionPayload && actionPayload.milestoneId,
      actionPayload && actionPayload.action
    );
    return { ok: true, data: result };
  } catch (err) {
    console.error('[apiAdminMilestoneAction]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiAdminUsersAction(userPayload) {
  try {
    const auth = AuthModule.getAuthContext();
    AuthModule.requireEffectiveAdmin(auth.effectiveUser);

    const action = String((userPayload && userPayload.action) || 'LIST').toUpperCase();
    let users = [];
    let message = '';

    if (action === 'UPSERT') {
      users = AuthModule.upsertUser(auth.effectiveUser, userPayload.userRecord || {});
      message = 'User permissions saved.';
    } else if (action === 'UPSERT_MANY') {
      const records = (userPayload && userPayload.userRecords) || [];
      users = AuthModule.upsertUsers(auth.effectiveUser, records);
      message = records.length + ' user permission' + (records.length === 1 ? '' : 's') + ' saved.';
    } else if (action === 'DELETE') {
      users = AuthModule.deleteUser(auth.effectiveUser, userPayload.email);
      message = 'User removed.';
    } else {
      users = AuthModule.listAllUsers(null, false);
    }

    return { ok: true, data: { users, message } };
  } catch (err) {
    console.error('[apiAdminUsersAction]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

function apiSetCategoryAccess(payload) {
  try {
    const auth = AuthModule.getAuthContext();
    AuthModule.requireEffectiveAdmin(auth.effectiveUser);
    const access = CategoryAccess.writeMap(payload && payload.access);
    return { ok: true, data: { access: access, message: 'Category access saved.' } };
  } catch (err) {
    console.error('[apiSetCategoryAccess]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

// ============================================================================
// DIRECTORY & CONTACTS AUTOCOMPLETE (GOOGLE PEOPLE API)
// ============================================================================
const PeopleSearchModule = (() => {
  const CACHE_PREFIX = 'PPL_AC_V3::';
  const CACHE_TTL_SEC = 21600;
  const RETURN_LIMIT = 15;
  const PAGE_SIZE = 10;

  function enrichWithRoles_(candidates, existingUsers) {
    const roleMap = new Map(existingUsers.map(u => [u.email.toLowerCase(), u]));
    return candidates.map(c => {
      const match = roleMap.get(c.email);
      return {
        email: c.email,
        displayName: (match && match.displayName) || c.displayName,
        source: c.source,
        existingRole: match ? match.role : ''
      };
    });
  }

  function searchDirectoryAndContacts(adminUser, rawQuery) {
    AuthModule.requireEffectiveAdmin(adminUser);
    const q = String(rawQuery || '').trim();
    if (q.length < 2) return { suggestions: [], warning: '' };

    const qLower = q.toLowerCase();
    const existingUsers = AuthModule.listAllUsers(null, false);
    const cached = readSuggestionCache_(qLower);
    if (cached) {
      return {
        suggestions: enrichWithRoles_(cached.suggestions, existingUsers),
        complete: !!cached.complete,
        warning: ''
      };
    }

    const byEmail = new Map();

    function addCandidate_(emailRaw, nameRaw, sourceLabel) {
      const email = String(emailRaw || '').trim().toLowerCase();
      if (!email || !email.includes('@')) return;
      if (/^(room|resource|equip)\./i.test(email) || email.endsWith('@resource.calendar.google.com')) return;
      if (/\broom$/i.test(String(nameRaw || '').trim())) return;
      if (byEmail.has(email)) return;

      const displayName = String(nameRaw || '').trim() || SysModule.formatNameFromEmail(email);
      byEmail.set(email, { email, displayName, source: sourceLabel });
    }

    let ingestTruncated = false;

    function ingestPersonList_(list, sourceLabel) {
      if (!Array.isArray(list)) return;
      for (let i = 0; i < list.length; i++) {
        const p = (list[i] && list[i].person) ? list[i].person : list[i];
        if (!p || !Array.isArray(p.emailAddresses)) continue;
        const bestName = (Array.isArray(p.names) && p.names[0] && p.names[0].displayName) || '';
        for (let e = 0; e < p.emailAddresses.length; e++) {
          addCandidate_(p.emailAddresses[e].value, bestName, sourceLabel);
          if (byEmail.size >= RETURN_LIMIT * 2) {
            ingestTruncated = true;
            return;
          }
        }
      }
    }

    function searchDirectorySource_(source) {
      const dirRes = People.People.searchDirectoryPeople({
        query: q,
        readMask: 'names,emailAddresses',
        sources: [source],
        pageSize: PAGE_SIZE
      });
      const people = (dirRes && dirRes.people) || [];
      const beforeCount = byEmail.size;
      ingestPersonList_(people, 'DIRECTORY');
      return {
        added: byEmail.size - beforeCount,
        rawCount: people.length
      };
    }

    // 1. Instant local match against configured _SYS_USERS
    existingUsers.forEach(u => {
      if (u.email.includes(qLower) || (u.displayName || '').toLowerCase().includes(qLower)) {
        addCandidate_(u.email, u.displayName, 'SYS_USERS');
      }
    });

    let warning = '';
    let directoryComplete = false;
    if (typeof People === 'undefined') {
      warning = 'Enable "People API" in Apps Script Services (+) to search the company directory.';
    } else {
      let dirMatchCount = 0;

      // Profiles first. Shared directory contacts are a second corpus, queried only
      // when no employee matched, so a normal name does not wait on both.
      try {
        const profile = searchDirectorySource_('DIRECTORY_SOURCE_TYPE_DOMAIN_PROFILE');
        dirMatchCount = profile.added;
        if (profile.rawCount > 0) {
          directoryComplete = profile.rawCount < PAGE_SIZE && !ingestTruncated;
        } else {
          const shared = searchDirectorySource_('DIRECTORY_SOURCE_TYPE_DOMAIN_CONTACT');
          dirMatchCount += shared.added;
          directoryComplete = shared.rawCount < PAGE_SIZE && !ingestTruncated;
        }
      } catch (dirErr) {
        warning = 'Directory lookup unavailable (' + (dirErr.message || dirErr) + ').';
        directoryComplete = false;
      }

      // 3. Only query personal/other contacts when the corporate directory returned 0 matches
      if (dirMatchCount === 0 && byEmail.size === 0) {
        try {
          const cRes = People.People.searchContacts({
            query: q,
            readMask: 'names,emailAddresses',
            pageSize: 8
          });
          if (cRes && cRes.results) {
            ingestPersonList_(cRes.results, 'CONTACTS');
            if (cRes.results.length >= 8) directoryComplete = false;
          }
        } catch (_) {}

        if (byEmail.size === 0) {
          try {
            const oRes = People.OtherContacts.search({
              query: q,
              readMask: 'names,emailAddresses',
              pageSize: 8
            });
            if (oRes && oRes.results) {
              ingestPersonList_(oRes.results, 'OTHER_CONTACTS');
              if (oRes.results.length >= 8) directoryComplete = false;
            }
          } catch (_) {}
        }
      }
    }

    const baseCandidates = Array.from(byEmail.values())
      .sort((a, b) => {
        const aAirbus = a.email.endsWith('@airbus.com') ? 0 : 1;
        const bAirbus = b.email.endsWith('@airbus.com') ? 0 : 1;
        if (aAirbus !== bAirbus) return aAirbus - bAirbus;
        return a.displayName.localeCompare(b.displayName);
      })
      .slice(0, RETURN_LIMIT);

    const complete = !warning && directoryComplete && !ingestTruncated;
    if (!warning && baseCandidates.length > 0) {
      try {
        CacheService.getScriptCache().put(
          CACHE_PREFIX + qLower,
          JSON.stringify({ suggestions: baseCandidates, complete: complete }),
          CACHE_TTL_SEC
        );
      } catch (_) {}
    }

    return {
      suggestions: enrichWithRoles_(baseCandidates, existingUsers),
      complete: complete,
      warning
    };
  }

  function personMatches_(person, qLower) {
    const email = String((person && person.email) || '').toLowerCase();
    const name = String((person && person.displayName) || '').toLowerCase();
    return email.indexOf(qLower) !== -1 || name.indexOf(qLower) !== -1;
  }

  function readSuggestionCache_(qLower) {
    const shortest = Math.max(2, qLower.length - 40);
    const keys = [];
    for (let len = qLower.length; len >= shortest; len--) keys.push(CACHE_PREFIX + qLower.substring(0, len));

    let found = {};
    try {
      found = CacheService.getScriptCache().getAll(keys) || {};
    } catch (_) {
      return null;
    }

    for (let len = qLower.length; len >= shortest; len--) {
      const raw = found[CACHE_PREFIX + qLower.substring(0, len)];
      if (!raw) continue;
      let parsed;
      try {
        parsed = JSON.parse(raw);
      } catch (_) {
        continue;
      }
      if (!parsed || !Array.isArray(parsed.suggestions)) continue;
      if (len === qLower.length) return parsed;
      if (!parsed.complete) continue;
      const filtered = [];
      for (let i = 0; i < parsed.suggestions.length; i++) {
        if (personMatches_(parsed.suggestions[i], qLower)) filtered.push(parsed.suggestions[i]);
      }
      return { suggestions: filtered, complete: true };
    }
    return null;
  }

  return { searchDirectoryAndContacts };
})();

function apiSearchPeople(query) {
  try {
    const auth = AuthModule.getAuthContext();
    const data = PeopleSearchModule.searchDirectoryAndContacts(auth.effectiveUser, query);
    return { ok: true, data };
  } catch (err) {
    console.error('[apiSearchPeople]', err);
    return { ok: false, error: err.message || String(err) };
  }
}

// ============================================================================
// BLOCK 9: SOFT MONITORING OF MANUAL ID EDITS + CACHE INVALIDATION
// ============================================================================
function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (!sheet) return;
  const sName = sheet.getName();

  if (sName === APP_CONFIG.SYS_SHEETS.USERS || sName === APP_CONFIG.SYS_SHEETS.SNAPSHOTS) {
    SysModule.invalidateSystemMeta();
    return;
  }
  if (FaqModule.isFaqTitle(sName)) {
    FaqModule.invalidate();
    return;
  }
  // A hand edit in a line tab: the next read takes the sheet, not the cache.
  if (BudgetModule.isTabTitle(sName)) { BudgetModule.invalidate(); return; }
  if (FootprintModule.isTabTitle(sName)) { FootprintModule.invalidate(); return; }
  if (sName === APP_CONFIG.SYS_SHEETS.CATEGORY_ACCESS) {
    CacheHelper.removeSmall(CACHE_KEYS.CATEGORY_ACCESS);
    return;
  }

  if (!SysModule.isMainSheet(sheet)) return;

  // Invalidate live data cache whenever the master sheet is edited directly
  CacheHelper.putRaw(CACHE_KEYS.LAST_WRITE_TS, String(Date.now()), APP_CONFIG.LIVE_CACHE_TTL_SECONDS);
  CacheHelper.remove(CACHE_KEYS.LIVE_TAB);
  if (e.range.getRow() <= APP_CONFIG.ROWS.HEADERS) {
    CacheHelper.remove(CACHE_KEYS.LIVE_SCHEMA);
    CacheHelper.removePersistent(CACHE_KEYS.PROP_SCHEMA);
    return;
  }

  if (e.range.getRow() < APP_CONFIG.ROWS.DATA_START) return;
  if (e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;

  const headerLabel = String(sheet.getRange(APP_CONFIG.ROWS.HEADERS, e.range.getColumn()).getDisplayValue() || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!/^(topic|project)\s*id(\s*s&s)?$/i.test(headerLabel)) return;

  const newVal = String(e.range.getDisplayValue() || '').trim();
  if (!newVal) return;

  const ss = e.source || SpreadsheetApp.getActiveSpreadsheet();
  const targetRow = e.range.getRow();

  // 1. Warn if format is non-standard (without erasing user input)
  const formatMatch = newVal.match(/^ES-(\d{4,})$/);
  if (!formatMatch) {
    ss.toast(
      'ID "' + newVal + '" does not match the uppercase ES-XXXX format (e.g., ES-0472).',
      '⚠️ Non-standard ID format',
      8
    );
    return;
  }

  // 2. Check for duplicates and current max sequence in the sheet
  const enteredNum = parseInt(formatMatch[1], 10);
  const lastRow = sheet.getLastRow();
  let maxOtherNum = 0;
  let duplicateRow = 0;

  if (lastRow >= APP_CONFIG.ROWS.DATA_START) {
    const numRows = lastRow - APP_CONFIG.ROWS.DATA_START + 1;
    const idColumn = e.range.getColumn();
    const allIds = sheet.getRange(APP_CONFIG.ROWS.DATA_START, idColumn, numRows, 1).getDisplayValues();

    for (let r = 0; r < numRows; r++) {
      const rowNum = APP_CONFIG.ROWS.DATA_START + r;
      if (rowNum === targetRow) continue;

      const cellId = (allIds[r][0] || '').trim();
      if (!cellId) continue;

      if (cellId.toUpperCase() === newVal.toUpperCase()) duplicateRow = rowNum;

      const m = cellId.match(/^ES-(\d+)$/i);
      if (m && parseInt(m[1], 10) > maxOtherNum) {
        maxOtherNum = parseInt(m[1], 10);
      }
    }
  }

  if (duplicateRow > 0) {
    ss.toast(
      'ID "' + newVal + '" already exists on row ' + duplicateRow + '.',
      '⚠️ Duplicate ID detected',
      10
    );
    return;
  }

  // 3. Synchronize with historical sequence counter (_SYS_SNAPSHOTS!K2)
  const snapSheet = ss.getSheetByName(APP_CONFIG.SYS_SHEETS.SNAPSHOTS);
  const savedSeq = snapSheet ? (parseInt(snapSheet.getRange('K2').getValue(), 10) || 0) : 0;
  const highWater = Math.max(maxOtherNum, savedSeq);

  if (enteredNum <= highWater) {
    ss.toast(
      'Note: "' + newVal + '" is less than or equal to the last issued number (ES-' +
      String(highWater).padStart(4, '0') + '). Please check that it was not already used in an older snapshot.',
      'ℹ️ Historical ID number',
      8
    );
  } else if (snapSheet) {
    snapSheet.getRange('K1:K2').setValues([['LastEsSeq'], [enteredNum]]);
  }
}

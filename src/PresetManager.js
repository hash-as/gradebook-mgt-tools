/**
 * Named Presets Manager (Per-Workbook Presets + 1-Click Google Drive Transfer)
 *
 * - Each course workbook keeps its own independent presets in DocumentProperties
 *   (`PRESET::<tool>::<name>`), so editing a preset in Course A never overwrites Course B.
 * - Use `savePresetsToDrive()` and `loadPresetsFromDrive()` (in Settings -> Transfer Presets)
 *   to sync presets across courses or future semesters via a single Drive file
 *   (`Workbook Tools Presets.json`), automatically created inside
 *   `_Institution-Mac > Scripts > Workbook Tools` when `_Institution-Mac > Scripts` exists
 *   (or `Workbook Tools` in Drive root otherwise).
 */

const PRESET_TOOLS_ = ['generator', 'review', 'feedback', 'copysheet', 'email', 'collect'];
const PRESET_KEY_PREFIX_ = 'PRESET::';
const PRESET_ACTIVE_PREFIX_ = 'PRESET_ACTIVE::';
const DRIVE_PRESETS_FILE_ID_KEY_ = 'DRIVE_PRESETS_FILE_ID';
const PRESET_AUTO_SYNC_KEY_ = 'PRESET_AUTO_SYNC_DRIVE';
const SHARED_PRESETS_FILENAME_ = 'Workbook Tools Presets.json';
const SHARED_PRESETS_SUBFOLDER_ = 'Workbook Tools';
const SHARED_PRESETS_PARENT_PATH_ = ['_Institution-Mac', 'Scripts'];
const PROPERTY_MAX_BYTES_ = 9000; // Apps Script PropertiesService ~9 KB per-key limit
const PROPERTIES_STORE_MAX_BYTES_ = 500000; // Apps Script PropertiesService ~500 KB total store limit

function utf8ByteLength_(str) {
  const s = String(str || '');
  let bytes = 0;
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code < 0x80) bytes += 1;
    else if (code < 0x800) bytes += 2;
    else if (code >= 0xd800 && code <= 0xdbff) {
      bytes += 4;
      i++;
    } else bytes += 3;
  }
  return bytes;
}

/**
 * Guards against Google Apps Script's ~9 KB per-property limit with an actionable error.
 */
function assertPropertySizeWithinLimit_(jsonStr, label) {
  const bytes = utf8ByteLength_(jsonStr);
  if (bytes > PROPERTY_MAX_BYTES_) {
    const kb = (bytes / 1024).toFixed(1);
    throw new Error(
      `${label || 'This configuration'} is ${kb} KB, exceeding Google Sheets' ~9 KB per-preset storage limit. Shorten long email bodies/rules or split it into smaller presets.`
    );
  }
  return bytes;
}

/**
 * Returns DocumentProperties storage usage vs Apps Script's 500 KB limit.
 */
function getPropertiesStorageUsage() {
  const props = PropertiesService.getDocumentProperties();
  const all = props.getProperties() || {};
  const keys = Object.keys(all);
  let totalBytes = 0;
  let largestKey = '';
  let largestBytes = 0;

  keys.forEach(k => {
    const kb = utf8ByteLength_(k) + utf8ByteLength_(all[k]);
    totalBytes += kb;
    if (kb > largestBytes) {
      largestBytes = kb;
      largestKey = k;
    }
  });

  const pct = Math.min(100, Math.round((totalBytes / PROPERTIES_STORE_MAX_BYTES_) * 100));
  return {
    totalBytes: totalBytes,
    maxBytes: PROPERTIES_STORE_MAX_BYTES_,
    percentUsed: pct,
    keyCount: keys.length,
    largestKey: largestKey,
    largestBytes: largestBytes,
    nearLimit: pct >= 75,
  };
}

function getConfiguredDrivePresetsFolderSpec_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('COURSE_DEFAULTS');
    if (!raw) return '';
    const parsed = JSON.parse(raw);
    return String((parsed && parsed.drivePresetsFolder) || '').trim();
  } catch (_) {
    return '';
  }
}

function validatePresetTool_(tool) {
  const key = String(tool || '').trim().toLowerCase();
  if (PRESET_TOOLS_.indexOf(key) === -1) {
    throw new Error(`Unsupported preset tool: "${tool}"`);
  }
  return key;
}

function cleanPresetName_(name) {
  const cleaned = String(name || '').trim();
  if (!cleaned) {
    throw new Error('Please enter a preset name.');
  }
  if (cleaned.length > 80) {
    throw new Error('Preset name must be 80 characters or fewer.');
  }
  return cleaned;
}

function presetKey_(tool, name) {
  return `${PRESET_KEY_PREFIX_}${tool}::${name}`;
}

function presetActiveKey_(tool) {
  return `${PRESET_ACTIVE_PREFIX_}${tool}`;
}

/* ==================== LOCAL PER-WORKBOOK PRESETS ==================== */

/**
 * Reads all presets for all 5 tools from DocumentProperties in a single call.
 */
function getAllToolPresets() {
  const props = PropertiesService.getDocumentProperties();
  const allProps = props.getProperties() || {};

  const result = {};
  const rawEntriesByTool = {};
  PRESET_TOOLS_.forEach(tool => {
    result[tool] = { activePreset: '', presets: {} };
    rawEntriesByTool[tool] = [];
  });

  Object.keys(allProps).forEach(key => {
    if (key.indexOf(PRESET_KEY_PREFIX_) === 0) {
      const rest = key.slice(PRESET_KEY_PREFIX_.length);
      const sepIdx = rest.indexOf('::');
      if (sepIdx <= 0) return;
      const tool = rest.slice(0, sepIdx);
      const nameFromKey = rest.slice(sepIdx + 2);
      if (!result[tool] || !nameFromKey) return;

      try {
        const parsed = JSON.parse(allProps[key]);
        if (parsed && typeof parsed === 'object') {
          rawEntriesByTool[tool].push({
            name: parsed.name || nameFromKey,
            updatedAt: parsed.updatedAt || '',
            config: parsed.config && typeof parsed.config === 'object' ? parsed.config : {},
          });
        }
      } catch (e) {}
    }
  });

  PRESET_TOOLS_.forEach(tool => {
    rawEntriesByTool[tool].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
    rawEntriesByTool[tool].forEach(entry => {
      result[tool].presets[entry.name] = entry;
    });

    const activeName = allProps[presetActiveKey_(tool)] || '';
    if (activeName && result[tool].presets[activeName]) {
      result[tool].activePreset = activeName;
    }
  });

  return result;
}

function isPresetAutoSyncEnabled_() {
  try {
    const val = PropertiesService.getDocumentProperties().getProperty(PRESET_AUTO_SYNC_KEY_);
    return val !== 'false';
  } catch (_) {
    return true;
  }
}

function getPresetAutoSyncSetting() {
  return { enabled: isPresetAutoSyncEnabled_() };
}

function setPresetAutoSyncSetting(payload) {
  const enabled = payload && payload.enabled !== undefined ? Boolean(payload.enabled) : true;
  PropertiesService.getDocumentProperties().setProperty(PRESET_AUTO_SYNC_KEY_, enabled ? 'true' : 'false');
  return { enabled: enabled };
}

function getCurrentWorkbookName_() {
  try {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getActiveSpreadsheet === 'function') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss && typeof ss.getName === 'function') return String(ss.getName() || '').trim();
    }
  } catch (_) {}
  return '';
}

function cacheDrivePresetsFileId_(file) {
  try {
    if (!file || typeof file.getId !== 'function') return;
    const id = String(file.getId() || '').trim();
    if (!id) return;
    const props = PropertiesService.getDocumentProperties();
    if (props.getProperty(DRIVE_PRESETS_FILE_ID_KEY_) !== id) {
      props.setProperty(DRIVE_PRESETS_FILE_ID_KEY_, id);
    }
  } catch (_) {}
}

function readLocalQuickCommentsMap_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('REVIEW_QUICK_COMMENTS_BY_ACTIVITY');
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
  } catch (_) {
    return {};
  }
}

function mergeQuickCommentsIntoLocal_(driveQuickComments) {
  if (!driveQuickComments || typeof driveQuickComments !== 'object' || Array.isArray(driveQuickComments)) return;
  try {
    const props = PropertiesService.getDocumentProperties();
    const localMap = readLocalQuickCommentsMap_();
    let changed = false;
    Object.keys(driveQuickComments).forEach(k => {
      const arr = driveQuickComments[k];
      if (!Array.isArray(arr) || arr.length === 0) return;
      if (!Array.isArray(localMap[k]) || localMap[k].length === 0) {
        localMap[k] = arr.slice();
        changed = true;
      }
    });
    if (changed) {
      props.setProperty('REVIEW_QUICK_COMMENTS_BY_ACTIVITY', JSON.stringify(localMap));
    }
  } catch (_) {}
}

function readQuickCommentsFromDrive_(activityKey) {
  if (typeof DriveApp === 'undefined') return null;
  try {
    const file = findDrivePresetsFile_();
    if (!file) return null;
    const parsed = JSON.parse(file.getBlob().getDataAsString() || '{}') || {};
    const map = parsed.quickComments;
    if (!map || typeof map !== 'object') return null;
    const key = String(activityKey || '').trim().toLowerCase() || 'default';
    return Array.isArray(map[key]) ? map[key].filter(c => String(c || '').trim()) : null;
  } catch (_) {
    return null;
  }
}

function autoSyncQuickCommentsToDrive_(activityKey, comments) {
  if (!isPresetAutoSyncEnabled_()) return { synced: false, disabled: true };
  if (typeof DriveApp === 'undefined' || typeof DriveApp.getRootFolder !== 'function') {
    return { synced: false };
  }
  try {
    const key = String(activityKey || '').trim().toLowerCase() || 'default';
    let existingFile = findDrivePresetsFile_();
    let prev = {};
    if (existingFile) {
      try {
        prev = JSON.parse(existingFile.getBlob().getDataAsString() || '{}') || {};
      } catch (_) {}
    }
    const qcMap = prev.quickComments && typeof prev.quickComments === 'object' ? prev.quickComments : {};
    qcMap[key] = Array.isArray(comments) ? comments.slice() : [];

    const finalJson = JSON.stringify(
      {
        format: 'workbook-tools-presets',
        version: 1,
        exportedAt: new Date().toISOString(),
        presets: prev.presets && typeof prev.presets === 'object' ? prev.presets : {},
        presetMeta: prev.presetMeta && typeof prev.presetMeta === 'object' ? prev.presetMeta : {},
        quickComments: qcMap,
      },
      null,
      2
    );

    if (existingFile) {
      existingFile.setContent(finalJson);
      cacheDrivePresetsFileId_(existingFile);
    } else {
      const folder = resolveDrivePresetsFolder_();
      const created = folder.createFile(SHARED_PRESETS_FILENAME_, finalJson, 'application/json');
      cacheDrivePresetsFileId_(created);
    }
    return { synced: true };
  } catch (err) {
    return { synced: false, error: err && err.message ? err.message : String(err) };
  }
}

/**
 * Silently merges a single saved/renamed preset into the active Google Drive presets file
 * so it is immediately available to load in other course workbooks without manual export.
 * Never throws — returns { synced: boolean, error?: string }.
 */
function autoSyncPresetToDrive_(tool, name, config, oldNameToRemove) {
  if (!isPresetAutoSyncEnabled_()) return { synced: false, disabled: true };
  if (typeof DriveApp === 'undefined' || typeof DriveApp.getRootFolder !== 'function') {
    return { synced: false };
  }
  try {
    let existingFile = findDrivePresetsFile_();
    const mergedPresets = {};
    const mergedMeta = {};
    let mergedQc = readLocalQuickCommentsMap_();
    PRESET_TOOLS_.forEach(t => {
      mergedPresets[t] = {};
      mergedMeta[t] = {};
    });

    if (existingFile) {
      try {
        const prev = JSON.parse(existingFile.getBlob().getDataAsString() || '{}');
        if (prev && prev.presets && typeof prev.presets === 'object') {
          PRESET_TOOLS_.forEach(t => {
            const prevTool = prev.presets[t];
            if (prevTool && typeof prevTool === 'object' && !Array.isArray(prevTool)) {
              Object.keys(prevTool).forEach(k => {
                mergedPresets[t][k] = prevTool[k];
              });
            }
          });
        }
        if (prev && prev.presetMeta && typeof prev.presetMeta === 'object') {
          PRESET_TOOLS_.forEach(t => {
            const pm = prev.presetMeta[t];
            if (pm && typeof pm === 'object' && !Array.isArray(pm)) {
              Object.keys(pm).forEach(k => {
                mergedMeta[t][k] = pm[k];
              });
            }
          });
        }
        if (prev && prev.quickComments && typeof prev.quickComments === 'object') {
          mergedQc = Object.assign({}, prev.quickComments, mergedQc);
        }
      } catch (_) {}
    }

    if (oldNameToRemove && oldNameToRemove !== name) {
      if (mergedPresets[tool]) delete mergedPresets[tool][oldNameToRemove];
      if (mergedMeta[tool]) delete mergedMeta[tool][oldNameToRemove];
    }
    const nowIso = new Date().toISOString();
    mergedPresets[tool][name] = config || {};
    mergedMeta[tool][name] = {
      updatedAt: nowIso,
      sourceWorkbook: getCurrentWorkbookName_(),
    };

    const cleanPresets = {};
    const cleanMeta = {};
    PRESET_TOOLS_.forEach(t => {
      const names = Object.keys(mergedPresets[t]);
      if (names.length === 0) return;
      cleanPresets[t] = {};
      cleanMeta[t] = {};
      names.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
      names.forEach(k => {
        cleanPresets[t][k] = mergedPresets[t][k];
        if (mergedMeta[t][k]) cleanMeta[t][k] = mergedMeta[t][k];
      });
    });

    const finalJson = JSON.stringify(
      {
        format: 'workbook-tools-presets',
        version: 1,
        exportedAt: nowIso,
        presets: cleanPresets,
        presetMeta: cleanMeta,
        quickComments: mergedQc,
      },
      null,
      2
    );

    if (existingFile) {
      existingFile.setContent(finalJson);
      cacheDrivePresetsFileId_(existingFile);
    } else {
      const folder = resolveDrivePresetsFolder_();
      const created = folder.createFile(SHARED_PRESETS_FILENAME_, finalJson, 'application/json');
      cacheDrivePresetsFileId_(created);
    }
    return { synced: true };
  } catch (err) {
    return { synced: false, error: err && err.message ? err.message : String(err) };
  }
}

/**
 * Creates or updates a named preset for a tool and marks it active.
 * Automatically syncs the preset to Google Drive so it can be loaded in other workbooks.
 *
 * @param {{ tool: string, name: string, config: Object }} payload
 */
function saveToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = cleanPresetName_(opts.name);
  const config = opts.config && typeof opts.config === 'object' ? opts.config : {};

  const props = PropertiesService.getDocumentProperties();
  const entry = {
    name: name,
    updatedAt: new Date().toISOString(),
    config: config,
  };
  const serialized = JSON.stringify(entry);
  assertPropertySizeWithinLimit_(serialized, `Preset "${name}"`);
  props.setProperty(presetKey_(tool, name), serialized);
  props.setProperty(presetActiveKey_(tool), name);

  const driveSync = autoSyncPresetToDrive_(tool, name, config);

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    presets: all[tool].presets,
    driveSynced: Boolean(driveSync.synced),
  };
}

/**
 * Updates the active preset pointer for a tool (or clears it when name is blank).
 *
 * @param {{ tool: string, name?: string }} payload
 */
function setActiveToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = String(opts.name || '').trim();
  const props = PropertiesService.getDocumentProperties();

  if (name && props.getProperty(presetKey_(tool, name))) {
    props.setProperty(presetActiveKey_(tool), name);
    return { tool: tool, activePreset: name };
  }

  props.deleteProperty(presetActiveKey_(tool));
  return { tool: tool, activePreset: '' };
}

/**
 * Renames an existing named preset for a tool and keeps it active if selected.
 *
 * @param {{ tool: string, oldName: string, newName: string }} payload
 */
function renameToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const oldName = cleanPresetName_(opts.oldName);
  const newName = cleanPresetName_(opts.newName);

  const props = PropertiesService.getDocumentProperties();
  const oldKey = presetKey_(tool, oldName);
  const raw = props.getProperty(oldKey);
  if (!raw) {
    throw new Error(`Preset "${oldName}" was not found.`);
  }

  if (oldName !== newName) {
    let parsed = {};
    try {
      parsed = JSON.parse(raw) || {};
    } catch (e) {}

    const updated = {
      name: newName,
      updatedAt: new Date().toISOString(),
      config: parsed.config && typeof parsed.config === 'object' ? parsed.config : {},
    };
    const serialized = JSON.stringify(updated);
    assertPropertySizeWithinLimit_(serialized, `Preset "${newName}"`);
    props.setProperty(presetKey_(tool, newName), serialized);
    props.deleteProperty(oldKey);

    if (props.getProperty(presetActiveKey_(tool)) === oldName) {
      props.setProperty(presetActiveKey_(tool), newName);
    }
    autoSyncPresetToDrive_(tool, newName, updated.config, oldName);
  }

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    presets: all[tool].presets,
  };
}

/**
 * Deletes a named preset for a tool.
 *
 * @param {{ tool: string, name: string }} payload
 */
function deleteToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = cleanPresetName_(opts.name);
  const props = PropertiesService.getDocumentProperties();

  props.deleteProperty(presetKey_(tool, name));
  if (props.getProperty(presetActiveKey_(tool)) === name) {
    props.deleteProperty(presetActiveKey_(tool));
  }

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    presets: all[tool].presets,
  };
}

/* ==================== 1-CLICK GOOGLE DRIVE TRANSFER ==================== */

function resolveCustomDrivePresetsFolder_(spec, createMissing) {
  if (!spec || typeof DriveApp === 'undefined') return null;

  // 1. Direct Drive folder URL or bare ID
  if (typeof looksLikeDriveIdOrUrl_ === 'function' && looksLikeDriveIdOrUrl_(spec)) {
    const id = typeof extractId_ === 'function' ? extractId_(spec) : '';
    if (id && typeof DriveApp.getFolderById === 'function') {
      try {
        const byId = DriveApp.getFolderById(id);
        if (byId && (typeof byId.isTrashed !== 'function' || !byId.isTrashed())) {
          return byId;
        }
      } catch (e) {}
    }
    return null;
  }

  // 2. Slash- or ">" -delimited Drive path (e.g. "Courses/Workbook Tools" or "Teaching > Presets")
  if (typeof DriveApp.getRootFolder !== 'function') return null;
  const segments = spec
    .split(/[/>]+/)
    .map(s => s.trim())
    .filter(Boolean);
  if (segments.length === 0) return null;

  let cur = DriveApp.getRootFolder();
  for (let i = 0; i < segments.length; i++) {
    const seg = segments[i];
    const iter = cur.getFoldersByName(seg);
    let found = null;
    while (iter.hasNext()) {
      const cand = iter.next();
      if (typeof cand.isTrashed !== 'function' || !cand.isTrashed()) {
        found = cand;
        break;
      }
    }
    if (found) {
      cur = found;
    } else if (createMissing && typeof cur.createFolder === 'function') {
      cur = cur.createFolder(seg);
    } else {
      return null;
    }
  }
  return cur;
}

function findDrivePresetsFolderExisting_() {
  if (typeof DriveApp === 'undefined' || typeof DriveApp.getRootFolder !== 'function') return null;

  const customSpec = getConfiguredDrivePresetsFolderSpec_();
  if (customSpec) {
    const customFolder = resolveCustomDrivePresetsFolder_(customSpec, false);
    if (customFolder) return customFolder;
  }

  let parent = DriveApp.getRootFolder();

  let matchedParent = parent;
  let allSegmentsFound = true;
  for (let i = 0; i < SHARED_PRESETS_PARENT_PATH_.length; i++) {
    const seg = SHARED_PRESETS_PARENT_PATH_[i];
    const iter = matchedParent.getFoldersByName(seg);
    let found = null;
    while (iter.hasNext()) {
      const cand = iter.next();
      if (typeof cand.isTrashed !== 'function' || !cand.isTrashed()) {
        found = cand;
        break;
      }
    }
    if (!found) {
      allSegmentsFound = false;
      break;
    }
    matchedParent = found;
  }

  if (allSegmentsFound) parent = matchedParent;

  const existingSub = parent.getFoldersByName(SHARED_PRESETS_SUBFOLDER_);
  while (existingSub.hasNext()) {
    const sub = existingSub.next();
    if (typeof sub.isTrashed !== 'function' || !sub.isTrashed()) {
      return sub;
    }
  }
  return null;
}

function getSelectedDrivePresetsFileId_() {
  try {
    return String(PropertiesService.getDocumentProperties().getProperty(DRIVE_PRESETS_FILE_ID_KEY_) || '').trim();
  } catch (e) {
    return '';
  }
}

function findDrivePresetsFile_(fileIdOverride) {
  if (typeof DriveApp === 'undefined') return null;

  const targetId = String(fileIdOverride || getSelectedDrivePresetsFileId_() || '').trim();
  if (targetId && typeof DriveApp.getFileById === 'function') {
    try {
      const byId = DriveApp.getFileById(targetId);
      if (byId && (typeof byId.isTrashed !== 'function' || !byId.isTrashed())) {
        return byId;
      }
    } catch (e) {}
  }

  if (typeof DriveApp.getFilesByName !== 'function') return null;
  const files = DriveApp.getFilesByName(SHARED_PRESETS_FILENAME_);
  while (files.hasNext()) {
    const f = files.next();
    if (typeof f.isTrashed !== 'function' || !f.isTrashed()) {
      if (!fileIdOverride) cacheDrivePresetsFileId_(f);
      return f;
    }
  }
  return null;
}

function resolveDrivePresetsFolder_() {
  const customSpec = getConfiguredDrivePresetsFolderSpec_();
  if (customSpec) {
    const customFolder = resolveCustomDrivePresetsFolder_(customSpec, true);
    if (customFolder) return customFolder;
  }

  let parent = DriveApp.getRootFolder();

  let matchedParent = parent;
  let allSegmentsFound = true;
  for (let i = 0; i < SHARED_PRESETS_PARENT_PATH_.length; i++) {
    const seg = SHARED_PRESETS_PARENT_PATH_[i];
    const iter = matchedParent.getFoldersByName(seg);
    let found = null;
    while (iter.hasNext()) {
      const cand = iter.next();
      if (typeof cand.isTrashed !== 'function' || !cand.isTrashed()) {
        found = cand;
        break;
      }
    }
    if (!found) {
      allSegmentsFound = false;
      break;
    }
    matchedParent = found;
  }

  if (allSegmentsFound) {
    parent = matchedParent;
  }

  const existingSub = parent.getFoldersByName(SHARED_PRESETS_SUBFOLDER_);
  while (existingSub.hasNext()) {
    const sub = existingSub.next();
    if (typeof sub.isTrashed !== 'function' || !sub.isTrashed()) {
      return sub;
    }
  }
  return parent.createFolder(SHARED_PRESETS_SUBFOLDER_);
}

/**
 * Lists all `.json` preset files in the Workbook Tools Drive folder (plus the active
 * file if stored elsewhere) so the instructor can switch between preset libraries.
 */
function listDrivePresetFiles() {
  if (typeof DriveApp === 'undefined') {
    return { folderName: SHARED_PRESETS_SUBFOLDER_, folderUrl: '', activeFileId: '', files: [] };
  }

  const filesById = {};
  const addFile = f => {
    if (!f || (typeof f.isTrashed === 'function' && f.isTrashed())) return;
    const id = typeof f.getId === 'function' ? f.getId() : '';
    const name = typeof f.getName === 'function' ? f.getName() : SHARED_PRESETS_FILENAME_;
    if (!id || !/\.json$/i.test(name)) return;
    let updatedAt = '';
    try {
      if (typeof f.getLastUpdated === 'function') updatedAt = f.getLastUpdated().toISOString();
    } catch (e) {}
    filesById[id] = {
      id: id,
      name: name,
      updatedAt: updatedAt,
      url: typeof f.getUrl === 'function' ? f.getUrl() : '',
    };
  };

  let folderUrl = '';
  const folder = findDrivePresetsFolderExisting_();
  if (folder) {
    if (typeof folder.getUrl === 'function') folderUrl = folder.getUrl();
    if (typeof folder.getFiles === 'function') {
      const iter = folder.getFiles();
      while (iter.hasNext()) addFile(iter.next());
    }
  }

  const activeFile = findDrivePresetsFile_();
  if (activeFile) addFile(activeFile);

  const files = Object.keys(filesById)
    .map(id => filesById[id])
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));

  const activeFileId = activeFile && typeof activeFile.getId === 'function' ? activeFile.getId() : '';
  return {
    folderName: SHARED_PRESETS_SUBFOLDER_,
    folderUrl: folderUrl,
    activeFileId: activeFileId,
    files: files,
  };
}

/**
 * Selects an existing Drive `.json` preset file (by ID or Drive URL) for this workbook.
 */
function selectDrivePresetFile(payload) {
  if (typeof DriveApp === 'undefined') {
    throw new Error('Google Drive access is required.');
  }
  const opts = payload || {};
  const raw = String(opts.fileIdOrUrl || opts.fileId || '').trim();
  const fileId = extractId_(raw) || raw;
  if (!fileId) throw new Error('Enter a valid Google Drive file URL or ID.');

  let file;
  try {
    file = DriveApp.getFileById(fileId);
  } catch (e) {
    throw new Error('Could not open that Google Drive file. Check the URL/ID and permissions.');
  }
  if (!file || (typeof file.isTrashed === 'function' && file.isTrashed())) {
    throw new Error('That Google Drive file was not found or is in the Trash.');
  }

  PropertiesService.getDocumentProperties().setProperty(DRIVE_PRESETS_FILE_ID_KEY_, fileId);
  return getPresetHubData();
}

/**
 * Creates a brand-new `.json` preset library file in the Workbook Tools Drive folder
 * and selects it for this workbook.
 */
function createDrivePresetFile(payload) {
  if (typeof DriveApp === 'undefined') {
    throw new Error('Google Drive access is required.');
  }
  const opts = payload || {};
  let name = String(opts.fileName || '').trim();
  if (!name) throw new Error('Enter a file name (e.g. "COMP 225 Presets.json").');
  if (!/\.json$/i.test(name)) name += '.json';

  const folder = resolveDrivePresetsFolder_();
  const initialJson = JSON.stringify(
    {
      format: 'workbook-tools-presets',
      version: 1,
      exportedAt: new Date().toISOString(),
      presets: {},
    },
    null,
    2
  );
  const newFile = folder.createFile(name, initialJson, 'application/json');
  const newId = typeof newFile.getId === 'function' ? newFile.getId() : '';
  if (newId) {
    PropertiesService.getDocumentProperties().setProperty(DRIVE_PRESETS_FILE_ID_KEY_, newId);
  }
  return getPresetHubData();
}

/**
 * Reads full preset configs from the active Drive file (for the Preset Hub modal).
 */
function readDrivePresetsFull_(fileIdOverride) {
  const empty = {};
  PRESET_TOOLS_.forEach(t => (empty[t] = {}));
  const file = findDrivePresetsFile_(fileIdOverride);
  if (!file) return empty;

  try {
    const parsed = JSON.parse(file.getBlob().getDataAsString() || '{}') || {};
    if (!parsed.presets || typeof parsed.presets !== 'object') return empty;
    const metaRoot = parsed.presetMeta && typeof parsed.presetMeta === 'object' ? parsed.presetMeta : {};
    PRESET_TOOLS_.forEach(tool => {
      const toolMap = parsed.presets[tool];
      if (!toolMap || typeof toolMap !== 'object' || Array.isArray(toolMap)) return;
      const toolMeta = metaRoot[tool] && typeof metaRoot[tool] === 'object' ? metaRoot[tool] : {};
      Object.keys(toolMap)
        .sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }))
        .forEach(name => {
          const val = toolMap[name];
          const cfg = val && typeof val === 'object' && val.config && typeof val.config === 'object' ? val.config : val;
          if (cfg && typeof cfg === 'object') {
            const m = toolMeta[name] || {};
            empty[tool][name] = {
              name: name,
              config: cfg,
              updatedAt: m.updatedAt || (val && val.updatedAt) || '',
              sourceWorkbook: m.sourceWorkbook || '',
            };
          }
        });
    });
  } catch (e) {}
  return empty;
}

/**
 * Returns complete data for the Preset Manager Hub modal in a single call.
 */
function getPresetHubData() {
  return {
    localPresets: getAllToolPresets(),
    driveFiles: listDrivePresetFiles(),
    driveSummary: getDrivePresetsSummary(),
    drivePresets: readDrivePresetsFull_(),
  };
}

/**
 * Updates an individual preset's name and/or configuration in either 'local' (this workbook)
 * or 'drive' (the selected Google Drive library file).
 *
 * @param {{ scope: 'local'|'drive', tool: string, name: string, newName?: string, config: Object }} payload
 */
function updatePresetConfig(payload) {
  const opts = payload || {};
  const scope = String(opts.scope || 'local').trim().toLowerCase();
  const tool = validatePresetTool_(opts.tool);
  const oldName = cleanPresetName_(opts.name);
  const newName = cleanPresetName_(opts.newName || oldName);
  const config = opts.config && typeof opts.config === 'object' && !Array.isArray(opts.config) ? opts.config : null;
  if (!config) throw new Error('Preset configuration must be a valid JSON object.');

  if (scope === 'drive') {
    if (typeof DriveApp === 'undefined') throw new Error('Google Drive access is required.');
    const file = findDrivePresetsFile_(opts.fileId);
    if (!file) throw new Error('No Drive presets file selected.');

    let parsed = {};
    try {
      parsed = JSON.parse(file.getBlob().getDataAsString() || '{}') || {};
    } catch (e) {}
    if (!parsed.presets || typeof parsed.presets !== 'object') parsed.presets = {};
    if (!parsed.presets[tool] || typeof parsed.presets[tool] !== 'object') parsed.presets[tool] = {};
    if (!parsed.presetMeta || typeof parsed.presetMeta !== 'object') parsed.presetMeta = {};
    if (!parsed.presetMeta[tool] || typeof parsed.presetMeta[tool] !== 'object') parsed.presetMeta[tool] = {};

    if (oldName !== newName) {
      delete parsed.presets[tool][oldName];
      delete parsed.presetMeta[tool][oldName];
    }
    const nowIso = new Date().toISOString();
    parsed.presets[tool][newName] = config;
    parsed.presetMeta[tool][newName] = {
      updatedAt: nowIso,
      sourceWorkbook: getCurrentWorkbookName_(),
    };
    parsed.exportedAt = nowIso;
    file.setContent(JSON.stringify(parsed, null, 2));
    return getPresetHubData();
  }

  // Local workbook preset
  const props = PropertiesService.getDocumentProperties();
  const serialized = JSON.stringify({ name: newName, updatedAt: new Date().toISOString(), config: config });
  assertPropertySizeWithinLimit_(serialized, `Preset "${newName}"`);
  if (oldName !== newName) {
    props.deleteProperty(presetKey_(tool, oldName));
    if (props.getProperty(presetActiveKey_(tool)) === oldName) {
      props.setProperty(presetActiveKey_(tool), newName);
    }
  }
  props.setProperty(presetKey_(tool, newName), serialized);
  autoSyncPresetToDrive_(tool, newName, config, oldName !== newName ? oldName : '');
  return getPresetHubData();
}

/**
 * Opens the interactive Preset Manager Hub modal dialog inside Google Sheets.
 */
function showPresetHubModal() {
  const html = HtmlService.createHtmlOutputFromFile('PresetHubModal')
    .setWidth(760)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'Preset Manager Hub');
  return { opened: true };
}

/**
 * Returns a lightweight summary of what is currently saved in the active Drive presets file.
 */
function getDrivePresetsSummary(fileIdOverride) {
  const emptyLists = {};
  PRESET_TOOLS_.forEach(t => (emptyLists[t] = []));

  if (typeof DriveApp === 'undefined') {
    return { exists: false, fileId: '', fileName: SHARED_PRESETS_FILENAME_, fileUrl: '', updatedAt: '', totalCount: 0, presets: emptyLists };
  }

  const file = findDrivePresetsFile_(fileIdOverride);
  if (!file) {
    return { exists: false, fileId: '', fileName: SHARED_PRESETS_FILENAME_, fileUrl: '', updatedAt: '', totalCount: 0, presets: emptyLists };
  }

  let parsed = {};
  try {
    parsed = JSON.parse(file.getBlob().getDataAsString() || '{}') || {};
  } catch (e) {}

  let totalCount = 0;
  const lists = {};
  PRESET_TOOLS_.forEach(tool => {
    const toolMap = parsed.presets && parsed.presets[tool];
    if (toolMap && typeof toolMap === 'object' && !Array.isArray(toolMap)) {
      const names = Object.keys(toolMap).sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
      lists[tool] = names;
      totalCount += names.length;
    } else {
      lists[tool] = [];
    }
  });

  let updatedAt = parsed.exportedAt || '';
  if (!updatedAt && typeof file.getLastUpdated === 'function') {
    try {
      updatedAt = file.getLastUpdated().toISOString();
    } catch (e) {}
  }

  const fileUrl = typeof file.getUrl === 'function' ? file.getUrl() : '';
  const fileId = typeof file.getId === 'function' ? file.getId() : '';
  const fileName = typeof file.getName === 'function' ? file.getName() : SHARED_PRESETS_FILENAME_;
  return {
    exists: true,
    fileId: fileId,
    fileName: fileName,
    fileUrl: fileUrl,
    updatedAt: updatedAt,
    totalCount: totalCount,
    presets: lists,
  };
}

/**
 * Strips course-specific dates, labels, and template overrides when loading presets
 * into a new course or semester.
 */
function stripCourseSpecificFields_(config) {
  const clone = JSON.parse(JSON.stringify(config || {}));
  if (Object.prototype.hasOwnProperty.call(clone, 'courseLabel')) clone.courseLabel = '';
  if (Object.prototype.hasOwnProperty.call(clone, 'calStartDate')) clone.calStartDate = '';
  if (Object.prototype.hasOwnProperty.call(clone, 'calEndDate')) clone.calEndDate = '';
  if (Object.prototype.hasOwnProperty.call(clone, 'endRow')) clone.endRow = '';
  if (Object.prototype.hasOwnProperty.call(clone, 'templateId')) clone.templateId = '';
  return clone;
}

function buildSelectionSet_(selected) {
  if (!Array.isArray(selected)) return null;
  const map = {};
  selected.forEach(item => {
    if (!item || !item.tool || !item.name) return;
    map[`${String(item.tool).toLowerCase()}::${String(item.name).trim()}`] = true;
  });
  return map;
}

/**
 * Saves this workbook's presets (all, or a selective list) into `Workbook Tools Presets.json`
 * in Google Drive, merging with existing Drive presets by default.
 *
 * @param {{ replaceExisting?: boolean, selected?: Array<{ tool: string, name: string }> }} [payload]
 */
function savePresetsToDrive(payload) {
  if (typeof DriveApp === 'undefined') {
    throw new Error('Google Drive access is required to save presets to Drive.');
  }

  const opts = payload || {};
  const selectionSet = buildSelectionSet_(opts.selected);
  const exported = exportAllToolPresets();
  if (exported.totalCount === 0) {
    throw new Error('No saved presets in this workbook yet. Save at least one preset on a tab first.');
  }

  const localBundle = JSON.parse(exported.json);
  const allLocal = getAllToolPresets();
  const mergedPresets = {};
  const mergedMeta = {};
  let mergedQuickComments = readLocalQuickCommentsMap_();
  PRESET_TOOLS_.forEach(tool => {
    mergedPresets[tool] = {};
    mergedMeta[tool] = {};
  });

  const existingFile = findDrivePresetsFile_();
  if (existingFile) {
    try {
      const prev = JSON.parse(existingFile.getBlob().getDataAsString() || '{}');
      if (prev && prev.quickComments && typeof prev.quickComments === 'object' && !Array.isArray(prev.quickComments)) {
        mergedQuickComments = Object.assign({}, prev.quickComments, mergedQuickComments);
      }
      if (!opts.replaceExisting) {
        if (prev && prev.presets && typeof prev.presets === 'object') {
          PRESET_TOOLS_.forEach(tool => {
            const prevTool = prev.presets[tool];
            if (prevTool && typeof prevTool === 'object' && !Array.isArray(prevTool)) {
              Object.keys(prevTool).forEach(name => {
                mergedPresets[tool][name] = prevTool[name];
              });
            }
          });
        }
        if (prev && prev.presetMeta && typeof prev.presetMeta === 'object') {
          PRESET_TOOLS_.forEach(tool => {
            const prevMeta = prev.presetMeta[tool];
            if (prevMeta && typeof prevMeta === 'object' && !Array.isArray(prevMeta)) {
              Object.keys(prevMeta).forEach(name => {
                mergedMeta[tool][name] = prevMeta[name];
              });
            }
          });
        }
      }
    } catch (e) {}
  }

  const nowIso = new Date().toISOString();
  const sourceWbName = getCurrentWorkbookName_();
  let savedCount = 0;
  PRESET_TOOLS_.forEach(tool => {
    const localTool = localBundle.presets[tool];
    if (!localTool) return;
    Object.keys(localTool).forEach(name => {
      if (selectionSet && !selectionSet[`${tool}::${name}`]) return;
      mergedPresets[tool][name] = localTool[name];
      const localEntry = allLocal[tool] && allLocal[tool].presets && allLocal[tool].presets[name];
      mergedMeta[tool][name] = {
        updatedAt: (localEntry && localEntry.updatedAt) || nowIso,
        sourceWorkbook: sourceWbName,
      };
      savedCount++;
    });
  });

  if (savedCount === 0) {
    throw new Error('Select at least one preset to save to Google Drive.');
  }

  let totalInDrive = 0;
  let toolsInDrive = 0;
  const cleanPresets = {};
  const cleanMeta = {};
  PRESET_TOOLS_.forEach(tool => {
    const names = Object.keys(mergedPresets[tool]);
    if (names.length === 0) return;
    cleanPresets[tool] = {};
    cleanMeta[tool] = {};
    toolsInDrive++;
    names.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
    names.forEach(name => {
      cleanPresets[tool][name] = mergedPresets[tool][name];
      if (mergedMeta[tool][name]) cleanMeta[tool][name] = mergedMeta[tool][name];
      totalInDrive++;
    });
  });

  const payloadObj = {
    format: 'workbook-tools-presets',
    version: 1,
    exportedAt: nowIso,
    presets: cleanPresets,
    presetMeta: cleanMeta,
  };
  if (Object.keys(mergedQuickComments).length > 0) {
    payloadObj.quickComments = mergedQuickComments;
  }
  const finalJson = JSON.stringify(payloadObj, null, 2);

  if (existingFile) {
    existingFile.setContent(finalJson);
    cacheDrivePresetsFileId_(existingFile);
  } else {
    const folder = resolveDrivePresetsFolder_();
    const created = folder.createFile(SHARED_PRESETS_FILENAME_, finalJson, 'application/json');
    cacheDrivePresetsFileId_(created);
  }

  return {
    savedCount: savedCount,
    totalInDrive: totalInDrive,
    toolsCount: toolsInDrive,
    fileName: SHARED_PRESETS_FILENAME_,
    driveSummary: getDrivePresetsSummary(),
  };
}

/**
 * Loads presets (all, or a selective list) from `Workbook Tools Presets.json` in Google Drive
 * into this workbook, optionally clearing course-specific dates/labels.
 *
 * @param {{ replaceExisting?: boolean, selected?: Array<{ tool: string, name: string }>, resetCourseFields?: boolean }} [payload]
 */
function loadPresetsFromDrive(payload) {
  if (typeof DriveApp === 'undefined') {
    throw new Error('Google Drive access is required to load presets from Drive.');
  }
  const opts = payload || {};
  const file = findDrivePresetsFile_();
  if (!file) {
    throw new Error(
      `No "${SHARED_PRESETS_FILENAME_}" file found in Google Drive yet. Save presets to Drive from another workbook first.`
    );
  }

  const raw = file.getBlob().getDataAsString();
  try {
    const parsedForQc = JSON.parse(raw);
    if (parsedForQc && parsedForQc.quickComments) {
      mergeQuickCommentsIntoLocal_(parsedForQc.quickComments);
    }
  } catch (_) {}
  const selectionSet = buildSelectionSet_(opts.selected);
  const resetCourseFields = Boolean(opts.resetCourseFields);

  if (!selectionSet && !resetCourseFields) {
    return importAllToolPresets({
      jsonText: raw,
      replaceExisting: Boolean(opts.replaceExisting),
    });
  }

  let parsed;
  try {
    parsed = JSON.parse(raw);
  } catch (e) {
    throw new Error(`Invalid Drive presets JSON: ${e.message}`);
  }
  if (!parsed || !parsed.presets || typeof parsed.presets !== 'object') {
    throw new Error('Unrecognized Drive presets file format.');
  }

  const filteredPresets = {};
  PRESET_TOOLS_.forEach(tool => {
    const toolMap = parsed.presets[tool];
    if (!toolMap || typeof toolMap !== 'object' || Array.isArray(toolMap)) return;
    Object.keys(toolMap).forEach(name => {
      if (selectionSet && !selectionSet[`${tool}::${name}`]) return;
      if (!filteredPresets[tool]) filteredPresets[tool] = {};
      const val = toolMap[name];
      const cfg = val && typeof val === 'object' && val.config && typeof val.config === 'object' ? val.config : val;
      filteredPresets[tool][name] = resetCourseFields ? stripCourseSpecificFields_(cfg) : cfg;
    });
  });

  if (Object.keys(filteredPresets).length === 0) {
    throw new Error('Select at least one preset to load from Google Drive.');
  }

  return importAllToolPresets({
    jsonText: JSON.stringify({ format: 'workbook-tools-presets', version: 1, presets: filteredPresets }),
    replaceExisting: Boolean(opts.replaceExisting),
  });
}

/**
 * Deletes a single named preset from `Workbook Tools Presets.json` in Google Drive.
 *
 * @param {{ tool: string, name: string }} payload
 */
function deleteDrivePreset(payload) {
  if (typeof DriveApp === 'undefined') {
    throw new Error('Google Drive access is required to manage Drive presets.');
  }
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = cleanPresetName_(opts.name);

  const file = findDrivePresetsFile_();
  if (!file) {
    throw new Error(`No "${SHARED_PRESETS_FILENAME_}" file found in Google Drive.`);
  }

  let parsed = {};
  try {
    parsed = JSON.parse(file.getBlob().getDataAsString() || '{}') || {};
  } catch (e) {}

  if (parsed.presets && parsed.presets[tool] && Object.prototype.hasOwnProperty.call(parsed.presets[tool], name)) {
    delete parsed.presets[tool][name];
    if (Object.keys(parsed.presets[tool]).length === 0) {
      delete parsed.presets[tool];
    }
    if (parsed.presetMeta && parsed.presetMeta[tool]) {
      delete parsed.presetMeta[tool][name];
      if (Object.keys(parsed.presetMeta[tool]).length === 0) {
        delete parsed.presetMeta[tool];
      }
    }
    parsed.exportedAt = new Date().toISOString();
    file.setContent(JSON.stringify(parsed, null, 2));
  }

  return {
    deleted: true,
    driveSummary: getDrivePresetsSummary(),
  };
}

/* ==================== MANUAL JSON EXPORT / IMPORT ==================== */

function exportAllToolPresets() {
  const all = getAllToolPresets();
  const presetsBundle = {};
  let totalCount = 0;
  let toolsCount = 0;

  PRESET_TOOLS_.forEach(tool => {
    const names = Object.keys(all[tool].presets);
    if (names.length === 0) return;
    presetsBundle[tool] = {};
    toolsCount++;
    names.forEach(name => {
      presetsBundle[tool][name] = all[tool].presets[name].config;
      totalCount++;
    });
  });

  const payload = {
    format: 'workbook-tools-presets',
    version: 1,
    exportedAt: new Date().toISOString(),
    presets: presetsBundle,
  };

  return {
    totalCount: totalCount,
    toolsCount: toolsCount,
    json: JSON.stringify(payload, null, 2),
  };
}

function importAllToolPresets(payload) {
  const opts = payload || {};
  const raw = String(opts.jsonText || '').trim();
  if (!raw) {
    throw new Error('Paste exported preset JSON before clicking Import.');
  }

  let parsed;
  try {
    parsed = JSON.parse(raw);
  } catch (e) {
    throw new Error(`Invalid JSON: ${e.message}`);
  }

  if (!parsed || typeof parsed !== 'object' || !parsed.presets || typeof parsed.presets !== 'object') {
    throw new Error('Unrecognized preset file format. Expected an exported Workbook Tools presets JSON.');
  }

  const props = PropertiesService.getDocumentProperties();
  if (opts.replaceExisting) {
    const existing = props.getProperties() || {};
    Object.keys(existing).forEach(key => {
      if (key.indexOf(PRESET_KEY_PREFIX_) === 0 || key.indexOf(PRESET_ACTIVE_PREFIX_) === 0) {
        props.deleteProperty(key);
      }
    });
  }

  let importedCount = 0;
  let toolsCount = 0;
  const now = new Date().toISOString();

  PRESET_TOOLS_.forEach(tool => {
    const toolMap = parsed.presets[tool];
    if (!toolMap || typeof toolMap !== 'object' || Array.isArray(toolMap)) return;

    let toolImported = 0;
    Object.keys(toolMap).forEach(rawName => {
      const name = String(rawName || '').trim();
      if (!name || name.length > 80) return;

      const rawVal = toolMap[rawName];
      if (!rawVal || typeof rawVal !== 'object' || Array.isArray(rawVal)) return;

      const config =
        rawVal.config && typeof rawVal.config === 'object' && !Array.isArray(rawVal.config)
          ? rawVal.config
          : rawVal;

      const entry = {
        name: name,
        updatedAt: now,
        config: config,
      };
      const serialized = JSON.stringify(entry);
      assertPropertySizeWithinLimit_(serialized, `Preset "${name}"`);
      props.setProperty(presetKey_(tool, name), serialized);
      importedCount++;
      toolImported++;
    });

    if (toolImported > 0) toolsCount++;
  });

  if (importedCount === 0) {
    throw new Error('No valid presets were found in the pasted JSON.');
  }

  return {
    importedCount: importedCount,
    toolsCount: toolsCount,
    allPresets: getAllToolPresets(),
  };
}

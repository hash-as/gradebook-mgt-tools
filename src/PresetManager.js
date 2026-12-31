/**
 * Named Presets Manager (Local Workbook + Shared Google Drive Library)
 *
 * - Local presets ("This Workbook") are stored per spreadsheet in DocumentProperties
 *   (`PRESET::<tool>::<name>`), giving every preset its own 9 KB property budget.
 * - Shared presets ("Shared — All Courses") are stored in a single JSON file
 *   (`Workbook Tools Presets.json`) in Google Drive so every course workbook you open
 *   automatically shares the same presets with zero copy-pasting.
 *   When first created, if `_Institution-Mac > Scripts` exists in Drive root, the
 *   `Workbook Tools` folder is created inside it; otherwise `Workbook Tools` is created
 *   in Drive root.
 */

const PRESET_TOOLS_ = ['generator', 'feedback', 'copysheet', 'email', 'collect'];
const PRESET_KEY_PREFIX_ = 'PRESET::';
const PRESET_ACTIVE_PREFIX_ = 'PRESET_ACTIVE::';
const PRESET_ACTIVE_SCOPE_PREFIX_ = 'PRESET_ACTIVE_SCOPE::';
const SHARED_PRESETS_FILENAME_ = 'Workbook Tools Presets.json';
const SHARED_PRESETS_SUBFOLDER_ = 'Workbook Tools';
const SHARED_PRESETS_PARENT_PATH_ = ['_Institution-Mac', 'Scripts'];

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

function normalizePresetScope_(scope) {
  return String(scope || '').trim().toLowerCase() === 'shared' ? 'shared' : 'local';
}

function presetKey_(tool, name) {
  return `${PRESET_KEY_PREFIX_}${tool}::${name}`;
}

function presetActiveKey_(tool) {
  return `${PRESET_ACTIVE_PREFIX_}${tool}`;
}

function presetActiveScopeKey_(tool) {
  return `${PRESET_ACTIVE_SCOPE_PREFIX_}${tool}`;
}

/* ==================== DRIVE SHARED PRESETS HELPERS ==================== */

/**
 * Finds the existing `Workbook Tools Presets.json` file anywhere in the user's Drive
 * (skipping trashed files). Returns null if not yet created or DriveApp unavailable.
 */
function findSharedPresetsFile_() {
  if (typeof DriveApp === 'undefined' || typeof DriveApp.getFilesByName !== 'function') {
    return null;
  }
  try {
    const files = DriveApp.getFilesByName(SHARED_PRESETS_FILENAME_);
    while (files.hasNext()) {
      const f = files.next();
      if (typeof f.isTrashed !== 'function' || !f.isTrashed()) {
        return f;
      }
    }
  } catch (e) {}
  return null;
}

/**
 * Resolves (or creates) the folder where `Workbook Tools Presets.json` should be created:
 * - If `_Institution-Mac > Scripts` exists in Drive root, creates/uses `Workbook Tools` inside it.
 * - Otherwise creates/uses `Workbook Tools` in Drive root.
 */
function resolveSharedPresetsFolder_() {
  let parent = DriveApp.getRootFolder();

  // Walk preferred parent path only if every existing parent segment is found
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

function emptySharedPresetsStore_() {
  const presets = {};
  PRESET_TOOLS_.forEach(tool => (presets[tool] = {}));
  return { format: 'workbook-tools-shared-presets', version: 1, presets: presets };
}

/**
 * Reads all shared presets from Google Drive (never throws if file does not exist yet).
 */
function readSharedPresetsStore_() {
  const store = emptySharedPresetsStore_();
  const file = findSharedPresetsFile_();
  if (!file) return store;

  try {
    const raw = file.getBlob().getDataAsString();
    const parsed = raw ? JSON.parse(raw) : null;
    if (!parsed || typeof parsed !== 'object' || !parsed.presets) return store;

    PRESET_TOOLS_.forEach(tool => {
      const toolMap = parsed.presets[tool];
      if (!toolMap || typeof toolMap !== 'object') return;
      const names = Object.keys(toolMap).sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
      names.forEach(name => {
        const val = toolMap[name];
        if (!val || typeof val !== 'object') return;
        const config = val.config && typeof val.config === 'object' ? val.config : val;
        store.presets[tool][name] = {
          name: val.name || name,
          scope: 'shared',
          updatedAt: val.updatedAt || '',
          config: config,
        };
      });
    });
  } catch (e) {}

  return store;
}

/**
 * Writes the shared presets store back to `Workbook Tools Presets.json` in Google Drive
 * (creating the folder and file on first save).
 */
function writeSharedPresetsStore_(store) {
  if (typeof DriveApp === 'undefined') {
    throw new Error('Google Drive access is required to save Shared presets.');
  }
  const json = JSON.stringify(
    {
      format: 'workbook-tools-shared-presets',
      version: 1,
      updatedAt: new Date().toISOString(),
      presets: store.presets,
    },
    null,
    2
  );

  let file = findSharedPresetsFile_();
  if (file) {
    file.setContent(json);
    return file;
  }

  const folder = resolveSharedPresetsFolder_();
  return folder.createFile(SHARED_PRESETS_FILENAME_, json, 'application/json');
}

/* ==================== PUBLIC PRESET ACTIONS ==================== */

/**
 * Reads all local + shared presets for all 5 tools.
 */
function getAllToolPresets() {
  const props = PropertiesService.getDocumentProperties();
  const allProps = props.getProperties() || {};
  const sharedStore = readSharedPresetsStore_();

  const result = {};
  const rawLocalByTool = {};
  PRESET_TOOLS_.forEach(tool => {
    result[tool] = {
      activePreset: '',
      activeScope: '',
      presets: {},
      sharedPresets: sharedStore.presets[tool] || {},
    };
    rawLocalByTool[tool] = [];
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
          rawLocalByTool[tool].push({
            name: parsed.name || nameFromKey,
            scope: 'local',
            updatedAt: parsed.updatedAt || '',
            config: parsed.config && typeof parsed.config === 'object' ? parsed.config : {},
          });
        }
      } catch (e) {}
    }
  });

  PRESET_TOOLS_.forEach(tool => {
    rawLocalByTool[tool].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
    rawLocalByTool[tool].forEach(entry => {
      result[tool].presets[entry.name] = entry;
    });

    const activeName = allProps[presetActiveKey_(tool)] || '';
    const storedScope = allProps[presetActiveScopeKey_(tool)] || '';
    if (activeName) {
      if (storedScope === 'shared' && result[tool].sharedPresets[activeName]) {
        result[tool].activePreset = activeName;
        result[tool].activeScope = 'shared';
      } else if (result[tool].presets[activeName]) {
        result[tool].activePreset = activeName;
        result[tool].activeScope = 'local';
      } else if (result[tool].sharedPresets[activeName]) {
        result[tool].activePreset = activeName;
        result[tool].activeScope = 'shared';
      }
    }
  });

  return result;
}

/**
 * Creates or updates a named preset (local to this workbook or shared via Drive)
 * and marks it active.
 *
 * @param {{ tool: string, name: string, config: Object, scope?: 'local'|'shared' }} payload
 */
function saveToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = cleanPresetName_(opts.name);
  const scope = normalizePresetScope_(opts.scope);
  const config = opts.config && typeof opts.config === 'object' ? opts.config : {};
  const props = PropertiesService.getDocumentProperties();

  const entry = {
    name: name,
    scope: scope,
    updatedAt: new Date().toISOString(),
    config: config,
  };

  if (scope === 'shared') {
    const store = readSharedPresetsStore_();
    store.presets[tool][name] = entry;
    writeSharedPresetsStore_(store);
  } else {
    props.setProperty(presetKey_(tool, name), JSON.stringify(entry));
  }

  props.setProperty(presetActiveKey_(tool), name);
  props.setProperty(presetActiveScopeKey_(tool), scope);

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    activeScope: all[tool].activeScope,
    presets: all[tool].presets,
    sharedPresets: all[tool].sharedPresets,
  };
}

/**
 * Updates the active preset pointer for a tool (or clears it when name is blank).
 *
 * @param {{ tool: string, name?: string, scope?: 'local'|'shared' }} payload
 */
function setActiveToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = String(opts.name || '').trim();
  const scope = normalizePresetScope_(opts.scope);
  const props = PropertiesService.getDocumentProperties();

  if (name) {
    if (scope === 'shared') {
      const store = readSharedPresetsStore_();
      if (store.presets[tool] && store.presets[tool][name]) {
        props.setProperty(presetActiveKey_(tool), name);
        props.setProperty(presetActiveScopeKey_(tool), 'shared');
        return { tool: tool, activePreset: name, activeScope: 'shared' };
      }
    } else if (props.getProperty(presetKey_(tool, name))) {
      props.setProperty(presetActiveKey_(tool), name);
      props.setProperty(presetActiveScopeKey_(tool), 'local');
      return { tool: tool, activePreset: name, activeScope: 'local' };
    }
  }

  props.deleteProperty(presetActiveKey_(tool));
  props.deleteProperty(presetActiveScopeKey_(tool));
  return { tool: tool, activePreset: '', activeScope: '' };
}

/**
 * Renames an existing named preset and/or moves it between Local ("This Workbook")
 * and Shared ("All Courses" via Google Drive), keeping it active if selected.
 *
 * @param {{ tool: string, oldName: string, newName: string, scope?: 'local'|'shared', newScope?: 'local'|'shared' }} payload
 */
function renameToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const oldName = cleanPresetName_(opts.oldName);
  const newName = cleanPresetName_(opts.newName);
  const oldScope = normalizePresetScope_(opts.scope);
  const newScope = opts.newScope ? normalizePresetScope_(opts.newScope) : oldScope;
  const props = PropertiesService.getDocumentProperties();

  if (oldName === newName && oldScope === newScope) {
    const unchanged = getAllToolPresets();
    return {
      tool: tool,
      activePreset: unchanged[tool].activePreset,
      activeScope: unchanged[tool].activeScope,
      presets: unchanged[tool].presets,
      sharedPresets: unchanged[tool].sharedPresets,
    };
  }

  // 1. Read existing preset config from oldScope
  let config = null;
  let sharedStore = null;

  if (oldScope === 'shared') {
    sharedStore = readSharedPresetsStore_();
    const existing = sharedStore.presets[tool] && sharedStore.presets[tool][oldName];
    if (!existing) {
      throw new Error(`Shared preset "${oldName}" was not found.`);
    }
    config = existing.config || {};
  } else {
    const raw = props.getProperty(presetKey_(tool, oldName));
    if (!raw) {
      throw new Error(`Preset "${oldName}" was not found.`);
    }
    try {
      const parsed = JSON.parse(raw) || {};
      config = parsed.config && typeof parsed.config === 'object' ? parsed.config : {};
    } catch (e) {
      config = {};
    }
  }

  // 2. Write to newScope under newName
  const updated = {
    name: newName,
    scope: newScope,
    updatedAt: new Date().toISOString(),
    config: config,
  };

  if (newScope === 'shared') {
    if (!sharedStore) sharedStore = readSharedPresetsStore_();
    sharedStore.presets[tool][newName] = updated;
  } else {
    props.setProperty(presetKey_(tool, newName), JSON.stringify(updated));
  }

  // 3. Remove from oldScope
  if (oldScope === 'shared') {
    delete sharedStore.presets[tool][oldName];
  } else {
    props.deleteProperty(presetKey_(tool, oldName));
  }

  if (sharedStore && (oldScope === 'shared' || newScope === 'shared')) {
    writeSharedPresetsStore_(sharedStore);
  }

  // 4. Update active pointer if this preset was selected
  if (
    props.getProperty(presetActiveKey_(tool)) === oldName &&
    (props.getProperty(presetActiveScopeKey_(tool)) || 'local') === oldScope
  ) {
    props.setProperty(presetActiveKey_(tool), newName);
    props.setProperty(presetActiveScopeKey_(tool), newScope);
  }

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    activeScope: all[tool].activeScope,
    presets: all[tool].presets,
    sharedPresets: all[tool].sharedPresets,
  };
}

/**
 * Deletes a named preset (local or shared) for a tool.
 *
 * @param {{ tool: string, name: string, scope?: 'local'|'shared' }} payload
 */
function deleteToolPreset(payload) {
  const opts = payload || {};
  const tool = validatePresetTool_(opts.tool);
  const name = cleanPresetName_(opts.name);
  const scope = normalizePresetScope_(opts.scope);
  const props = PropertiesService.getDocumentProperties();

  if (scope === 'shared') {
    const store = readSharedPresetsStore_();
    if (store.presets[tool] && store.presets[tool][name]) {
      delete store.presets[tool][name];
      writeSharedPresetsStore_(store);
    }
    if (
      props.getProperty(presetActiveKey_(tool)) === name &&
      (props.getProperty(presetActiveScopeKey_(tool)) || 'local') === 'shared'
    ) {
      props.deleteProperty(presetActiveKey_(tool));
      props.deleteProperty(presetActiveScopeKey_(tool));
    }
  } else {
    props.deleteProperty(presetKey_(tool, name));
    if (
      props.getProperty(presetActiveKey_(tool)) === name &&
      (props.getProperty(presetActiveScopeKey_(tool)) || 'local') === 'local'
    ) {
      props.deleteProperty(presetActiveKey_(tool));
      props.deleteProperty(presetActiveScopeKey_(tool));
    }
  }

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    activeScope: all[tool].activeScope,
    presets: all[tool].presets,
    sharedPresets: all[tool].sharedPresets,
  };
}

/**
 * Exports all local saved presets across all 5 tools as a portable JSON bundle.
 */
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

/**
 * Imports a JSON preset bundle into this workbook's local DocumentProperties.
 *
 * @param {{ jsonText: string, replaceExisting?: boolean }} payload
 */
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
      if (
        key.indexOf(PRESET_KEY_PREFIX_) === 0 ||
        key.indexOf(PRESET_ACTIVE_PREFIX_) === 0 ||
        key.indexOf(PRESET_ACTIVE_SCOPE_PREFIX_) === 0
      ) {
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
        scope: 'local',
        updatedAt: now,
        config: config,
      };
      props.setProperty(presetKey_(tool, name), JSON.stringify(entry));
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

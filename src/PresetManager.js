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

const PRESET_TOOLS_ = ['generator', 'feedback', 'copysheet', 'email', 'collect'];
const PRESET_KEY_PREFIX_ = 'PRESET::';
const PRESET_ACTIVE_PREFIX_ = 'PRESET_ACTIVE::';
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

/**
 * Creates or updates a named preset for a tool and marks it active.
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
  props.setProperty(presetKey_(tool, name), JSON.stringify(entry));
  props.setProperty(presetActiveKey_(tool), name);

  const all = getAllToolPresets();
  return {
    tool: tool,
    activePreset: all[tool].activePreset,
    presets: all[tool].presets,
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
    props.setProperty(presetKey_(tool, newName), JSON.stringify(updated));
    props.deleteProperty(oldKey);

    if (props.getProperty(presetActiveKey_(tool)) === oldName) {
      props.setProperty(presetActiveKey_(tool), newName);
    }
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

function findDrivePresetsFile_() {
  if (typeof DriveApp === 'undefined' || typeof DriveApp.getFilesByName !== 'function') {
    return null;
  }
  const files = DriveApp.getFilesByName(SHARED_PRESETS_FILENAME_);
  while (files.hasNext()) {
    const f = files.next();
    if (typeof f.isTrashed !== 'function' || !f.isTrashed()) {
      return f;
    }
  }
  return null;
}

function resolveDrivePresetsFolder_() {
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
 * Returns a lightweight summary of what is currently saved in `Workbook Tools Presets.json`
 * in Google Drive (preset names grouped by tool, total count, last updated timestamp, and URL).
 */
function getDrivePresetsSummary() {
  const emptyLists = {};
  PRESET_TOOLS_.forEach(t => (emptyLists[t] = []));

  if (typeof DriveApp === 'undefined') {
    return { exists: false, fileName: SHARED_PRESETS_FILENAME_, fileUrl: '', updatedAt: '', totalCount: 0, presets: emptyLists };
  }

  const file = findDrivePresetsFile_();
  if (!file) {
    return { exists: false, fileName: SHARED_PRESETS_FILENAME_, fileUrl: '', updatedAt: '', totalCount: 0, presets: emptyLists };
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
  return {
    exists: true,
    fileName: SHARED_PRESETS_FILENAME_,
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
  const mergedPresets = {};
  PRESET_TOOLS_.forEach(tool => (mergedPresets[tool] = {}));

  const existingFile = findDrivePresetsFile_();
  if (existingFile && !opts.replaceExisting) {
    try {
      const prev = JSON.parse(existingFile.getBlob().getDataAsString() || '{}');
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
    } catch (e) {}
  }

  let savedCount = 0;
  PRESET_TOOLS_.forEach(tool => {
    const localTool = localBundle.presets[tool];
    if (!localTool) return;
    Object.keys(localTool).forEach(name => {
      if (selectionSet && !selectionSet[`${tool}::${name}`]) return;
      mergedPresets[tool][name] = localTool[name];
      savedCount++;
    });
  });

  if (savedCount === 0) {
    throw new Error('Select at least one preset to save to Google Drive.');
  }

  let totalInDrive = 0;
  let toolsInDrive = 0;
  const cleanPresets = {};
  PRESET_TOOLS_.forEach(tool => {
    const names = Object.keys(mergedPresets[tool]);
    if (names.length === 0) return;
    cleanPresets[tool] = {};
    toolsInDrive++;
    names.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
    names.forEach(name => {
      cleanPresets[tool][name] = mergedPresets[tool][name];
      totalInDrive++;
    });
  });

  const finalJson = JSON.stringify(
    {
      format: 'workbook-tools-presets',
      version: 1,
      exportedAt: new Date().toISOString(),
      presets: cleanPresets,
    },
    null,
    2
  );

  if (existingFile) {
    existingFile.setContent(finalJson);
  } else {
    const folder = resolveDrivePresetsFolder_();
    folder.createFile(SHARED_PRESETS_FILENAME_, finalJson, 'application/json');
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

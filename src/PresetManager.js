/**
 * Named Presets Manager (per-tool saved task configurations)
 *
 * Stores named presets per workbook in DocumentProperties using one key per preset
 * (`PRESET::<tool>::<name>`) so every individual preset gets its own 9 KB property
 * budget while `getAllToolPresets()` still loads everything in a single API call.
 *
 * Also supports JSON export/import so instructors can carry all course presets
 * forward into a new semester's workbook.
 */

const PRESET_TOOLS_ = ['generator', 'feedback', 'copysheet', 'email', 'collect'];
const PRESET_KEY_PREFIX_ = 'PRESET::';
const PRESET_ACTIVE_PREFIX_ = 'PRESET_ACTIVE::';

/**
 * Validates that the requested tool key is supported.
 */
function validatePresetTool_(tool) {
  const key = String(tool || '').trim().toLowerCase();
  if (PRESET_TOOLS_.indexOf(key) === -1) {
    throw new Error(`Unsupported preset tool: "${tool}"`);
  }
  return key;
}

/**
 * Validates and trims a preset name.
 */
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

/**
 * Builds the DocumentProperties storage key for a specific preset.
 */
function presetKey_(tool, name) {
  return `${PRESET_KEY_PREFIX_}${tool}::${name}`;
}

/**
 * Builds the DocumentProperties key tracking the last selected preset for a tool.
 */
function presetActiveKey_(tool) {
  return `${PRESET_ACTIVE_PREFIX_}${tool}`;
}

/**
 * Reads all presets for all 5 tools from DocumentProperties in a single call.
 *
 * @returns {Object<string, { activePreset: string, presets: Object<string, { name: string, updatedAt: string, config: Object }> }>}
 */
function getAllToolPresets() {
  const props = PropertiesService.getDocumentProperties();
  const allProps = props.getProperties() || {};

  const result = {};
  PRESET_TOOLS_.forEach(tool => {
    result[tool] = { activePreset: '', presets: {} };
  });

  const rawEntriesByTool = {};
  PRESET_TOOLS_.forEach(tool => (rawEntriesByTool[tool] = []));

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
 * Renames an existing named preset for a tool and keeps it active if it was selected.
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

/**
 * Exports all saved presets across all 5 tools as a portable JSON bundle for
 * copying into future semester workbooks.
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
 * Imports a JSON preset bundle into this workbook's DocumentProperties.
 * Merges by default (overwriting only same-named presets); set `replaceExisting: true`
 * to clear existing presets first.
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

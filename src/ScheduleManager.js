/**
 * Scheduled Daily Auto-Reminders Manager
 *
 * Uses Google Apps Script time-driven triggers (`runScheduledReminders` in wrapper/Code.js)
 * to automatically run saved Email presets (with optional Calendar Bookings pre-sync) once
 * per day until students meet the stop condition, hit Max Reminders, or pass the Stop Date,
 * and sends a consolidated Daily Summary Email to the instructor.
 */

const SCHEDULED_REMINDERS_KEY_ = 'scheduledRemindersConfig';
const SCHEDULE_TRIGGER_FN_ = 'runScheduledReminders';
const SCHEDULE_MAX_RUNTIME_MS_ = 270000; // 4.5 min safety cap (Apps Script trigger limit is 6 min)

function loadScheduleConfig_() {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty(SCHEDULED_REMINDERS_KEY_);
  let parsed = {};
  try {
    parsed = raw ? JSON.parse(raw) : {};
  } catch (e) {}

  return {
    enabled: Boolean(parsed.enabled),
    runHour: Number.isInteger(parsed.runHour) ? parsed.runHour : 9,
    summaryEmail: String(parsed.summaryEmail || '').trim(),
    jobs: Array.isArray(parsed.jobs) ? parsed.jobs : [],
    lastRunAt: String(parsed.lastRunAt || ''),
    lastSummary: String(parsed.lastSummary || ''),
  };
}

function saveScheduleConfigRaw_(cfg) {
  PropertiesService.getDocumentProperties().setProperty(SCHEDULED_REMINDERS_KEY_, JSON.stringify(cfg));
}

function getScheduleTriggers_() {
  if (typeof ScriptApp === 'undefined' || typeof ScriptApp.getProjectTriggers !== 'function') {
    return [];
  }
  return (ScriptApp.getProjectTriggers() || []).filter(
    t => typeof t.getHandlerFunction === 'function' && t.getHandlerFunction() === SCHEDULE_TRIGGER_FN_
  );
}

function syncScheduledTrigger_(cfg) {
  if (typeof ScriptApp === 'undefined' || typeof ScriptApp.newTrigger !== 'function') {
    return false;
  }

  getScheduleTriggers_().forEach(t => {
    try {
      ScriptApp.deleteTrigger(t);
    } catch (e) {}
  });

  const hasActiveJob = (cfg.jobs || []).some(j => j && j.active && j.emailPresetName);
  if (!cfg.enabled || !hasActiveJob) {
    return false;
  }

  const hour = Math.max(0, Math.min(23, parseInt(cfg.runHour, 10) || 9));
  ScriptApp.newTrigger(SCHEDULE_TRIGGER_FN_).timeBased().everyDays(1).atHour(hour).create();
  return true;
}

/**
 * Returns the saved schedule configuration and live Apps Script trigger status.
 */
function getScheduledRemindersState() {
  const cfg = loadScheduleConfig_();
  const userEmail = getCurrentUserEmail_();
  if (!cfg.summaryEmail && userEmail) {
    cfg.summaryEmail = userEmail;
  }
  const triggerActive = getScheduleTriggers_().length > 0;
  return {
    config: cfg,
    triggerActive: triggerActive,
    userEmail: userEmail,
  };
}

/**
 * Saves schedule settings & jobs, and creates/updates/removes the daily Apps Script trigger.
 */
function saveScheduledRemindersConfig(payload) {
  const opts = payload || {};
  const prev = loadScheduleConfig_();

  const runHour = Math.max(0, Math.min(23, parseInt(opts.runHour, 10) || 9));
  const summaryEmail = String(opts.summaryEmail !== undefined ? opts.summaryEmail : prev.summaryEmail || '').trim();
  const rawJobs = Array.isArray(opts.jobs) ? opts.jobs : prev.jobs;

  const cleanJobs = rawJobs
    .filter(j => j && String(j.emailPresetName || '').trim())
    .map((j, idx) => ({
      id: String(j.id || `job_${Date.now()}_${idx}`),
      emailPresetName: String(j.emailPresetName || '').trim(),
      calendarPresetName: String(j.calendarPresetName || '').trim(),
      maxReminders: Math.max(0, parseInt(j.maxReminders, 10) || 0),
      stopDate: String(j.stopDate || '').trim(),
      weekdaysOnly: j.weekdaysOnly !== false,
      autoStopWhenEmpty: j.autoStopWhenEmpty !== false,
      active: j.active !== false,
      lastStatus: String(j.lastStatus || ''),
      lastRunAt: String(j.lastRunAt || ''),
    }));

  const enabled = Boolean(opts.enabled) && cleanJobs.some(j => j.active);
  if (enabled) {
    const missingStop = cleanJobs.find(j => j.active && !j.stopDate);
    if (missingStop) {
      throw new Error(`Set a Stop Date for "${missingStop.emailPresetName}" before enabling the daily schedule.`);
    }
  }

  const nextCfg = {
    enabled: enabled,
    runHour: runHour,
    summaryEmail: summaryEmail || getCurrentUserEmail_(),
    jobs: cleanJobs,
    lastRunAt: prev.lastRunAt || '',
    lastSummary: prev.lastSummary || '',
  };

  saveScheduleConfigRaw_(nextCfg);
  const triggerActive = syncScheduledTrigger_(nextCfg);

  return {
    config: nextCfg,
    triggerActive: triggerActive,
    userEmail: getCurrentUserEmail_(),
  };
}

/**
 * Executes all active scheduled reminder jobs (or simulates them when `payload.dryRun` is true).
 * Called automatically by the daily Apps Script trigger or manually via "Test Run (Dry Run)".
 */
function runScheduledReminders(payload) {
  const opts = payload || {};
  const dryRun = Boolean(opts.dryRun);
  const targetJobId = String(opts.jobId || '').trim();
  const maxRuntimeMs = Math.max(1000, parseInt(opts._maxRuntimeMs, 10) || SCHEDULE_MAX_RUNTIME_MS_);
  const startedAtMs = Date.now();

  // Prevent overlapping live trigger runs from double-sending student emails
  let lock = null;
  if (!dryRun && typeof LockService !== 'undefined' && typeof LockService.getDocumentLock === 'function') {
    lock = LockService.getDocumentLock();
    if (!lock.tryLock(15000)) {
      return {
        dryRun: false,
        skippedLocked: true,
        results: [],
      };
    }
  }

  try {
    return runScheduledRemindersLocked_(opts, dryRun, targetJobId, startedAtMs, maxRuntimeMs);
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function runScheduledRemindersLocked_(opts, dryRun, targetJobId, startedAtMs, maxRuntimeMs) {

  const cfg = loadScheduleConfig_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const workbookName = ss && typeof ss.getName === 'function' ? ss.getName() : 'Course Workbook';
  const workbookUrl = ss && typeof ss.getUrl === 'function' ? ss.getUrl() : '';
  const now = new Date();
  const tz = getWorkbookTimeZone_(ss);
  const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const dayOfWeek = parseInt(Utilities.formatDate(now, tz, 'u'), 10); // 1=Mon .. 6=Sat, 7=Sun
  const isWeekend = dayOfWeek === 6 || dayOfWeek === 7;
  const runStamp = formatShortTimestamp_(now);

  const allPresets = getAllToolPresets();
  const emailPresets = (allPresets.email && allPresets.email.presets) || {};
  const collectPresets = (allPresets.collect && allPresets.collect.presets) || {};

  const jobsToProcess = (cfg.jobs || []).filter(j => {
    if (!j) return false;
    if (targetJobId) return j.id === targetJobId;
    return Boolean(j.active);
  });

  const results = [];
  let configMutated = false;

  jobsToProcess.forEach(job => {
    const res = {
      jobId: job.id,
      emailPresetName: job.emailPresetName,
      calendarPresetName: job.calendarPresetName || '',
      sheetName: '',
      sheetUrl: workbookUrl,
      dryRun: dryRun,
      status: 'ran',
      note: '',
      calendarSummary: '',
      sentCount: 0,
      draftCount: 0,
      wouldSendCount: 0,
      recipientNames: [],
      skippedMaxReminders: 0,
      skippedAlreadyToday: 0,
      skippedNoThread: 0,
      errors: [],
    };

    // 1. Stop Date guardrail
    if (job.stopDate && todayIso > job.stopDate) {
      res.status = 'stopped_date';
      res.note = `Past stop date (${job.stopDate}) — auto-paused.`;
      if (!dryRun) {
        job.active = false;
        job.lastStatus = res.note;
        job.lastRunAt = runStamp;
        configMutated = true;
      }
      results.push(res);
      return;
    }

    // 2. Weekdays-only guardrail (on dry-run we note it but still preview)
    if (!dryRun && job.weekdaysOnly && isWeekend) {
      res.status = 'skipped_weekend';
      res.note = 'Skipped (weekends paused).';
      job.lastStatus = res.note;
      job.lastRunAt = runStamp;
      configMutated = true;
      results.push(res);
      return;
    }

    // 3. Optional Calendar Bookings pre-sync
    if (job.calendarPresetName) {
      const calEntry = collectPresets[job.calendarPresetName];
      if (!calEntry || !calEntry.config) {
        res.errors.push(`Calendar preset "${job.calendarPresetName}" was not found.`);
      } else {
        try {
          const calOpts = buildCalendarOptsFromCollectPreset_(calEntry.config);
          const calRes = dryRun ? previewCalendarBookings(calOpts) : syncCalendarBookings(calOpts);
          res.calendarSummary = dryRun
            ? `Calendar preview: ${calRes.bookedCount} booked, ${calRes.unbookedCount} unbooked (${calRes.changesCount || 0} pending changes)`
            : `Calendar synced: ${calRes.bookedCount} booked, ${calRes.unbookedCount} unbooked`;
        } catch (e) {
          res.errors.push(`Calendar sync failed: ${e.message}`);
        }
      }
    }

    // 4. Load saved Email preset
    const emEntry = emailPresets[job.emailPresetName];
    if (!emEntry || !emEntry.config) {
      res.status = 'error';
      res.errors.push(`Email preset "${job.emailPresetName}" was not found.`);
      if (!dryRun) {
        job.lastStatus = 'Error: preset not found';
        job.lastRunAt = runStamp;
        configMutated = true;
      }
      results.push(res);
      return;
    }

    if (emEntry.config.sheetName) {
      res.sheetName = String(emEntry.config.sheetName);
      if (workbookUrl && ss && typeof ss.getSheetByName === 'function') {
        const targetSheet = ss.getSheetByName(res.sheetName);
        if (targetSheet && typeof targetSheet.getSheetId === 'function') {
          res.sheetUrl = `${workbookUrl}#gid=${targetSheet.getSheetId()}`;
        }
      }
    }

    const emailOpts = Object.assign({}, emEntry.config, {
      selectedRowsOnly: false,
      skipAlreadySent: true,
      maxReminders: job.maxReminders || 0,
    });

    try {
      const scan = previewProgressEmails(emailOpts);
      res.skippedMaxReminders = scan.skippedMaxReminders || 0;
      res.skippedAlreadyToday = (scan.skippedSent || 0) + (scan.skippedDrafts || 0);
      res.skippedNoThread = scan.skippedNoThread || 0;
      res.recipientNames = (scan.recipients || []).map(r => r.name);

      if (scan.total === 0) {
        res.status = 'empty';
        if (job.autoStopWhenEmpty && res.skippedAlreadyToday === 0) {
          res.note = '0 students remaining — auto-completed.';
          if (!dryRun) {
            job.active = false;
            job.lastStatus = res.note;
            job.lastRunAt = runStamp;
            configMutated = true;
          }
        } else {
          res.note = '0 eligible students today.';
          if (!dryRun) {
            job.lastStatus = res.note;
            job.lastRunAt = runStamp;
            configMutated = true;
          }
        }
        results.push(res);
        return;
      }

      if (dryRun) {
        res.status = 'dry_run';
        res.wouldSendCount = scan.total;
        res.note = `Would ${emailOpts.saveAsDraft ? 'draft' : 'send'} ${scan.total} ${
          emailOpts.emailMode === 'reply' ? 'follow-up reminder(s)' : 'email(s)'
        }.`;
        results.push(res);
        return;
      }

      // Live run: hoist sheet headers & Central Roster once per job and respect execution time budget
      const jobSheet =
        (emailOpts.sheetName && ss && typeof ss.getSheetByName === 'function' ? ss.getSheetByName(emailOpts.sheetName) : null) ||
        (ss && typeof ss.getActiveSheet === 'function' ? ss.getActiveSheet() : null);
      const jobHeaderRow = Math.max(1, parseInt(emailOpts.headerRow, 10) || 1);
      const jobLastCol = jobSheet && typeof jobSheet.getLastColumn === 'function' ? jobSheet.getLastColumn() : 0;
      const jobHeaders =
        jobSheet && jobLastCol > 0 ? jobSheet.getRange(jobHeaderRow, 1, 1, jobLastCol).getDisplayValues()[0] : [];
      const jobRosterMap =
        typeof emailNeedsCentralRoster_ === 'function' && !emailNeedsCentralRoster_(emailOpts)
          ? null
          : loadCentralRosterMap_(ss);
      const jobSections = typeof parseEmailSections_ === 'function' ? parseEmailSections_(jobHeaders, emailOpts) : null;
      const jobReferencedCols =
        typeof findReferencedColumnIndices_ === 'function'
          ? findReferencedColumnIndices_([emailOpts.subject, emailOpts.introText, emailOpts.closingText], jobHeaders)
          : null;
      const preloadedCtx = jobSheet
        ? {
            ss: ss,
            sheet: jobSheet,
            lastCol: jobLastCol,
            headers: jobHeaders,
            rosterMap: jobRosterMap,
            sections: jobSections,
            referencedCols: jobReferencedCols,
          }
        : null;

      let pausedForTimeLimit = false;
      let remainingCount = 0;

      for (let i = 0; i < scan.recipients.length; i++) {
        if (i > 0 && Date.now() - startedAtMs >= maxRuntimeMs) {
          pausedForTimeLimit = true;
          remainingCount = scan.recipients.length - i;
          break;
        }
        const r = scan.recipients[i];
        const sendRes = sendSingleProgressEmail(
          Object.assign({}, emailOpts, {
            currentRow: r.row,
            matchedThreadId: r.matchedThreadId || '',
          }),
          preloadedCtx
        );
        if (sendRes && sendRes.success) {
          if (sendRes.draft) res.draftCount++;
          else res.sentCount++;
        } else if (sendRes && sendRes.errors && sendRes.errors.length) {
          res.errors.push.apply(res.errors, sendRes.errors);
        }
      }

      if (pausedForTimeLimit) {
        res.status = 'partial_timeout';
        res.note = `Sent ${res.sentCount}${res.draftCount ? `, drafted ${res.draftCount}` : ''}; paused near time limit (${remainingCount} remaining for next run).`;
      } else {
        res.note = `Sent ${res.sentCount}${res.draftCount ? `, drafted ${res.draftCount}` : ''}${
          res.errors.length ? `, ${res.errors.length} error(s)` : ''
        }.`;
      }
      job.lastStatus = res.note;
      job.lastRunAt = runStamp;
      configMutated = true;
    } catch (e) {
      res.status = 'error';
      res.errors.push(e.message);
      if (!dryRun) {
        job.lastStatus = `Error: ${e.message}`;
        job.lastRunAt = runStamp;
        configMutated = true;
      }
    }

    results.push(res);
  });

  // Update stored schedule state & auto-remove trigger if all jobs finished
  let triggerActive = getScheduleTriggers_().length > 0;
  if (!dryRun && (configMutated || results.length > 0)) {
    const anyStillActive = (cfg.jobs || []).some(j => j && j.active);
    if (!anyStillActive) {
      cfg.enabled = false;
    }
    cfg.lastRunAt = runStamp;
    cfg.lastSummary = results.map(r => `${r.emailPresetName}: ${r.note}`).join(' | ');
    saveScheduleConfigRaw_(cfg);
    if (!anyStillActive) {
      triggerActive = syncScheduledTrigger_(cfg);
    }
    if (typeof logRunHistoryEntry === 'function') {
      try {
        const totalSent = results.reduce((acc, r) => acc + (r.sentCount || 0) + (r.draftCount || 0), 0);
        const allErrs = results.reduce((acc, r) => acc.concat(r.errors || []), []);
        logRunHistoryEntry({
          timestamp: runStamp,
          tool: 'Schedule',
          action: 'Daily Auto-Reminders',
          total: results.length,
          succeeded: totalSent,
          failed: allErrs.length,
          detail: cfg.lastSummary,
          errors: allErrs,
        });
      } catch (_) {}
    }
  }

  // Send consolidated Daily Summary Email to instructor
  const summaryEmail = String(opts.summaryEmail || cfg.summaryEmail || getCurrentUserEmail_() || '').trim();
  let summarySent = false;
  if (summaryEmail && isValidEmail_(summaryEmail) && results.length > 0) {
    const summaryPayload = buildDailySummaryEmail_(workbookName, workbookUrl, results, dryRun, runStamp, triggerActive);
    GmailApp.sendEmail(summaryEmail, summaryPayload.subject, summaryPayload.textBody, {
      htmlBody: summaryPayload.htmlBody,
    });
    summarySent = true;
  }

  return {
    dryRun: dryRun,
    ranAt: runStamp,
    workbookName: workbookName,
    summaryEmail: summaryEmail,
    summarySent: summarySent,
    triggerActive: triggerActive,
    results: results,
  };
}

/**
 * Runs Calendar Bookings sync using a saved Collect preset by name.
 * Used by manual Email sends/previews when "Pre-sync Calendar Preset" is enabled.
 */
function syncCalendarByPresetName(payload) {
  const presetName = String((payload && payload.presetName) || '').trim();
  if (!presetName) throw new Error('Calendar preset name is required.');
  const allPresets = getAllToolPresets();
  const collectPresets = (allPresets.collect && allPresets.collect.presets) || {};
  const entry = collectPresets[presetName];
  if (!entry || !entry.config) {
    throw new Error(`Calendar preset "${presetName}" was not found. Save it on the Collect tab first.`);
  }
  const calOpts = buildCalendarOptsFromCollectPreset_(entry.config);
  const res = syncCalendarBookings(calOpts);
  return {
    presetName: presetName,
    bookedCount: res.bookedCount || 0,
    unbookedCount: res.unbookedCount || 0,
    matchedEventsCount: res.matchedEventsCount || 0,
  };
}

function buildCalendarOptsFromCollectPreset_(c) {
  return {
    sheetName: c.studentSheetName || '',
    headerRow: c.headerRow || '1',
    nameCol: c.studentNameCol || 'A',
    emailCol: c.calEmailCol || c.studentEmailCol || '',
    destCol: c.calDestCol || '',
    startRow: c.startRow || '2',
    endRow: c.endRow || '',
    selectedRowsOnly: false,
    titleFilter: c.calTitleFilter || '',
    titleMatchMode: c.calTitleMatchMode || 'starts_with',
    startDate: c.calStartDate || '',
    endDate: c.calEndDate || '',
    enableNameFallback: c.calNameFallback !== false,
    filterCol: c.filterCol || '',
    filterOp: c.filterOp || 'is',
    filterValue: c.filterValue || '',
    filter2Col: c.filter2Col || '',
    filter2Op: c.filter2Op || 'is',
    filter2Value: c.filter2Value || '',
  };
}

function buildDailySummaryEmail_(workbookName, workbookUrl, results, dryRun, runStamp, triggerActive) {
  const prefix = dryRun ? '[DRY RUN] ' : '';
  const subject = `${prefix}Daily Reminder Summary — ${workbookName}`;

  const textLines = [
    `${prefix}Workbook Tools Daily Reminder Summary`,
    `Workbook: ${workbookName}${workbookUrl ? ` (${workbookUrl})` : ''}`,
    `Run time: ${runStamp}`,
    `Daily trigger status: ${triggerActive ? 'Active' : 'Stopped / Paused'}`,
    '',
  ];

  const cardsHtml = results
    .map(r => {
      textLines.push(`• ${r.emailPresetName}: ${r.note}`);
      if (r.sheetUrl) textLines.push(`  Sheet${r.sheetName ? ` (${r.sheetName})` : ''}: ${r.sheetUrl}`);
      if (r.calendarSummary) textLines.push(`  ${r.calendarSummary}`);
      if (r.recipientNames.length > 0) {
        textLines.push(`  Students (${r.recipientNames.length}): ${r.recipientNames.join(', ')}`);
      }
      if (r.errors.length > 0) textLines.push(`  Errors: ${r.errors.join('; ')}`);

      const skipBits = [];
      if (r.skippedMaxReminders > 0) skipBits.push(`${r.skippedMaxReminders} reached max reminders`);
      if (r.skippedAlreadyToday > 0) skipBits.push(`${r.skippedAlreadyToday} already reminded today`);
      if (r.skippedNoThread > 0) skipBits.push(`${r.skippedNoThread} no prior thread`);

      const sheetLinkHtml = r.sheetUrl
        ? `<a href="${escapeHtml_(r.sheetUrl)}" target="_blank" style="font-size:12px;font-weight:600;color:#1a56db;text-decoration:none;white-space:nowrap;">Open ${escapeHtml_(
            r.sheetName || 'Sheet'
          )} &rarr;</a>`
        : '';

      return `<div style="border:1px solid #e2e8f0;border-radius:8px;padding:12px 14px;margin-bottom:10px;background:#ffffff;">
        <div style="display:flex;justify-content:space-between;align-items:baseline;gap:8px;margin-bottom:4px;">
          <div style="font-weight:700;font-size:14px;color:#0f172a;">${escapeHtml_(r.emailPresetName)}</div>
          ${sheetLinkHtml}
        </div>
        <div style="font-size:13px;color:#1e293b;margin-bottom:4px;">${escapeHtml_(r.note)}</div>
        ${r.calendarSummary ? `<div style="font-size:12px;color:#1a56db;margin-bottom:4px;">${escapeHtml_(r.calendarSummary)}</div>` : ''}
        ${
          r.recipientNames.length > 0
            ? `<div style="font-size:12px;color:#475569;margin-bottom:4px;"><strong>${
                dryRun ? 'Would email' : 'Emailed'
              } (${r.recipientNames.length}):</strong> ${r.recipientNames.map(escapeHtml_).join(', ')}</div>`
            : ''
        }
        ${skipBits.length ? `<div style="font-size:11.5px;color:#64748b;">Skipped: ${escapeHtml_(skipBits.join(', '))}</div>` : ''}
        ${
          r.errors.length > 0
            ? `<div style="font-size:12px;color:#c5221f;margin-top:4px;"><strong>Errors:</strong> ${r.errors.map(escapeHtml_).join('<br>')}</div>`
            : ''
        }
      </div>`;
    })
    .join('');

  const dryBanner = dryRun
    ? `<div style="background:#fef7e0;border:1px solid #fbbc04;border-radius:7px;padding:10px 12px;margin-bottom:14px;font-size:12.5px;color:#5f4b00;"><strong>DRY RUN</strong> — No emails were sent to students and no spreadsheet cells were modified.</div>`
    : '';

  const openWbBtnHtml = workbookUrl
    ? `<div style="margin-top:14px;"><a href="${escapeHtml_(workbookUrl)}" target="_blank" style="display:inline-block;background:#1f3a5f;color:#ffffff;text-decoration:none;font-weight:600;font-size:13px;padding:9px 16px;border-radius:7px;">Open Course Workbook &rarr;</a></div>`
    : '';

  const htmlBody = `<!DOCTYPE html>
<html>
  <body style="margin:0;padding:18px;background:#f1f5f9;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;color:#1e293b;">
    <div style="max-width:600px;margin:0 auto;">
      ${dryBanner}
      <div style="font-size:16px;font-weight:700;color:#0f172a;margin-bottom:4px;">Daily Reminder Summary</div>
      <div style="font-size:12px;color:#64748b;margin-bottom:14px;">${escapeHtml_(workbookName)} · ${escapeHtml_(runStamp)} · Schedule: <strong>${triggerActive ? 'Active' : 'Stopped'}</strong></div>
      ${cardsHtml}
      ${openWbBtnHtml}
    </div>
  </body>
</html>`;

  return { subject: subject, textBody: textLines.join('\n'), htmlBody: htmlBody };
}

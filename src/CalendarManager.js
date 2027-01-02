/**
 * Calendar Bookings Manager (Google Calendar Appointment Schedules)
 *
 * Scans the instructor's primary Google Calendar for events matching a title prefix
 * or keyword within a date range, matches non-declined guest emails against students
 * in a chosen sheet, and writes each student's latest appointment date/time into the
 * sheet (leaving unbooked or canceled students blank, and attaching a cell note listing
 * all slots whenever a student has multiple bookings).
 */

function getSavedCalendarSettings() {
  const props = PropertiesService.getDocumentProperties();
  const data = props.getProperty('calendarBookingSettings');
  const saved = data ? JSON.parse(data) : {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  saved.sheets = ss.getSheets().map(s => s.getName());
  saved.activeSheet = ss.getActiveSheet().getName();
  return saved;
}

function saveCalendarSettings(settings) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('calendarBookingSettings', JSON.stringify(settings || {}));
}

/**
 * Previews who has booked, who has multiple bookings, and who has not booked yet
 * without modifying the sheet.
 */
function previewCalendarBookings(options) {
  const scan = scanCalendarBookings_(options);
  return {
    totalStudents: scan.rows.length,
    bookedCount: scan.booked.length,
    multipleCount: scan.multiple.length,
    unbookedCount: scan.unbooked.length,
    nameMatchedCount: scan.nameMatched.length,
    unmatchedEventsCount: scan.unmatchedEvents.length,
    skippedFilter: scan.skippedFilter,
    matchedEventsCount: scan.matchedEventsCount,
    hasDestCol: scan.hasDestCol,
    changesCount: scan.changesCount,
    newCount: scan.newCount,
    changedCount: scan.changedCount,
    clearedCount: scan.clearedCount,
    alreadySyncedCount: scan.alreadySyncedCount,
    booked: scan.booked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      count: r.count,
      cellValue: r.cellValue,
      currentVal: r.currentVal,
      syncState: r.syncState,
      allSlots: r.allSlots,
      matchedByName: r.matchedByName,
    })),
    multiple: scan.multiple.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      count: r.count,
      cellValue: r.cellValue,
      allSlots: r.allSlots,
    })),
    nameMatched: scan.nameMatched.map(r => ({
      row: r.row,
      name: r.name,
      cellValue: r.cellValue,
      bookedEmails: r.nameMatchedEmails,
    })),
    unmatchedEvents: scan.unmatchedEvents,
    unbooked: scan.unbooked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      currentVal: r.currentVal,
      syncState: r.syncState,
    })),
  };
}

/**
 * Syncs booking status from the instructor's primary Google Calendar into the target
 * column in a single fast pass:
 * - Single booking: writes formatted date/time and clears any stale cell note.
 * - Multiple bookings: writes latest date/time + `(+N)` and attaches a cell note listing all slots.
 * - Unbooked / canceled: clears both the cell value and any stale cell note.
 */
function syncCalendarBookings(options) {
  const opts = options || {};
  const destColIdx = letterToColumn(opts.destCol);
  if (!destColIdx) {
    throw new Error('Please select a Booking Destination Column.');
  }

  const scan = scanCalendarBookings_(opts);
  const sheet = scan.sheet;

  if (scan.rows.length > 0) {
    const minRow = scan.rows.reduce((m, r) => Math.min(m, r.row), scan.rows[0].row);
    const maxRow = scan.rows.reduce((m, r) => Math.max(m, r.row), scan.rows[0].row);
    const span = maxRow - minRow + 1;
    const colRange = sheet.getRange(minRow, destColIdx, span, 1);

    if (typeof colRange.getValues === 'function' && typeof colRange.setValues === 'function' &&
        typeof colRange.getNotes === 'function' && typeof colRange.setNotes === 'function') {
      const vals = colRange.getValues();
      const notes = colRange.getNotes();
      let valsDirty = false;
      let notesDirty = false;

      for (let i = 0; i < scan.rows.length; i++) {
        const entry = scan.rows[i];
        const idx = entry.row - minRow;
        const nextVal = entry.cellValue;
        const nextNote = entry.note || '';
        if (String(vals[idx][0] === undefined || vals[idx][0] === null ? '' : vals[idx][0]) !== String(nextVal)) {
          vals[idx][0] = nextVal;
          valsDirty = true;
        }
        if (String(notes[idx][0] || '') !== nextNote) {
          notes[idx][0] = nextNote;
          notesDirty = true;
        }
      }

      if (valsDirty) colRange.setValues(vals);
      if (notesDirty) colRange.setNotes(notes);
    } else {
      for (let i = 0; i < scan.rows.length; i++) {
        const entry = scan.rows[i];
        const cell = sheet.getRange(entry.row, destColIdx);
        if (entry.syncState !== 'synced') {
          cell.setValue(entry.cellValue);
        }
        if (entry.note) {
          if (typeof cell.setNote === 'function') cell.setNote(entry.note);
        } else if (typeof cell.clearNote === 'function') {
          cell.clearNote();
        } else if (typeof cell.setNote === 'function') {
          cell.setNote('');
        }
      }
    }
  }

  return {
    totalStudents: scan.rows.length,
    bookedCount: scan.booked.length,
    multipleCount: scan.multiple.length,
    unbookedCount: scan.unbooked.length,
    nameMatchedCount: scan.nameMatched.length,
    unmatchedEventsCount: scan.unmatchedEvents.length,
    skippedFilter: scan.skippedFilter,
    matchedEventsCount: scan.matchedEventsCount,
    hasDestCol: scan.hasDestCol,
    changesCount: scan.changesCount,
    newCount: scan.newCount,
    changedCount: scan.changedCount,
    clearedCount: scan.clearedCount,
    alreadySyncedCount: scan.alreadySyncedCount,
    booked: scan.booked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      count: r.count,
      cellValue: r.cellValue,
      currentVal: r.cellValue,
      syncState: 'synced',
      allSlots: r.allSlots,
      matchedByName: r.matchedByName,
    })),
    multiple: scan.multiple.map(r => ({
      row: r.row,
      name: r.name,
      count: r.count,
      allSlots: r.allSlots,
    })),
    nameMatched: scan.nameMatched.map(r => ({
      row: r.row,
      name: r.name,
      cellValue: r.cellValue,
      bookedEmails: r.nameMatchedEmails,
    })),
    unmatchedEvents: scan.unmatchedEvents,
    unbooked: scan.unbooked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      currentVal: '',
      syncState: 'synced',
    })),
  };
}

/* ==================== INTERNAL HELPERS ==================== */

function parseCalendarDateBound_(dateStr, isEndOfDay) {
  const raw = String(dateStr || '').trim();
  const m = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) {
    throw new Error(`Please choose a valid ${isEndOfDay ? 'End' : 'Start'} Date.`);
  }
  const tz = typeof getWorkbookTimeZone_ === 'function' ? getWorkbookTimeZone_() : Session.getScriptTimeZone();
  if (typeof Utilities !== 'undefined' && typeof Utilities.parseDate === 'function') {
    try {
      const timePart = isEndOfDay ? '23:59:59' : '00:00:00';
      const parsed = Utilities.parseDate(`${raw} ${timePart}`, tz, 'yyyy-MM-dd HH:mm:ss');
      if (parsed && !isNaN(parsed.getTime())) {
        return isEndOfDay ? new Date(parsed.getTime() + 999) : parsed;
      }
    } catch (e) {}
  }
  const year = parseInt(m[1], 10);
  const month = parseInt(m[2], 10) - 1;
  const day = parseInt(m[3], 10);
  return isEndOfDay
    ? new Date(year, month, day, 23, 59, 59, 999)
    : new Date(year, month, day, 0, 0, 0, 0);
}

function formatBookingSlot_(dateObj) {
  return Utilities.formatDate(dateObj, getWorkbookTimeZone_(), 'EEE M/d h:mm a');
}

/**
 * Tokenizes text into normalized lowercase word tokens (stripping punctuation & accents)
 * for safe first+last name fallback matching against calendar event titles.
 */
function tokenizeNameText_(text) {
  const normalized = String(text || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
  return normalized ? normalized.split(/\s+/) : [];
}

/**
 * Builds unique `{ first, last }` token pairs from a roster name (covering both
 * legal name and preferred name in `(...)` or `/`).
 */
function buildStudentNameVariants_(rawName) {
  const raw = String(rawName || '').trim();
  if (!raw) return [];

  const seen = {};
  const variants = [];
  const addFullName = fullName => {
    const tokens = tokenizeNameText_(fullName);
    if (tokens.length < 2) return;
    const first = tokens[0];
    const last = tokens[tokens.length - 1];
    const key = `${first}|${last}`;
    if (!seen[key]) {
      seen[key] = true;
      variants.push({ first: first, last: last });
    }
  };

  addFullName(parseStudentName_(raw, true).displayName);
  addFullName(parseStudentName_(raw, false).displayName);
  return variants;
}

function scanCalendarBookings_(options) {
  const opts = options || {};
  const titleFilter = String(opts.titleFilter || '').trim();
  if (!titleFilter) {
    throw new Error('Please enter an Event Title prefix or keyword (e.g. "EoS Check In").');
  }

  const startDate = parseCalendarDateBound_(opts.startDate, false);
  const endDate = parseCalendarDateBound_(opts.endDate, true);
  if (startDate.getTime() > endDate.getTime()) {
    throw new Error('Start Date must be on or before End Date.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(opts.sheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Sheet "${opts.sheetName || ''}" not found.`);

  const useRosterEmail = isRosterSentinel_(opts.emailCol);
  const emailColIdx = useRosterEmail ? 0 : letterToColumn(opts.emailCol);
  if (!useRosterEmail && !emailColIdx) throw new Error('Please select a valid Email Column.');
  const nameColIdx = opts.nameCol ? letterToColumn(opts.nameCol) : 0;
  const destColIdx = opts.destCol ? letterToColumn(opts.destCol) : 0;
  const rosterMap = useRosterEmail ? loadCentralRosterMap_(ss) : null;
  if (useRosterEmail && !rosterMap) {
    throw new Error('Central Roster sheet is not configured. Set it in ⚙ Course Defaults, or choose a column on this sheet.');
  }
  if (useRosterEmail && !nameColIdx) {
    throw new Error('Select a Name Col so students can be matched to the Central Roster.');
  }

  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const startRow = Math.max(headerRow + 1, parseInt(opts.startRow, 10) || headerRow + 1);
  const endRow = opts.endRow ? Math.min(lastRow, parseInt(opts.endRow, 10)) : lastRow;

  const matchMode = opts.titleMatchMode === 'contains' ? 'contains' : 'starts_with';
  const enableNameFallback = opts.enableNameFallback !== false;
  const needle = titleFilter.toLowerCase();

  // 1. Collect all matching calendar events with active (non-declined) guests
  const calendar = CalendarApp.getDefaultCalendar();
  const rawEvents = calendar.getEvents(startDate, endDate) || [];
  const matchingEvents = [];

  const declinedStatus =
    typeof CalendarApp !== 'undefined' && CalendarApp.GuestStatus ? CalendarApp.GuestStatus.NO : 'NO';

  for (let i = 0; i < rawEvents.length; i++) {
    const ev = rawEvents[i];
    const title = String(ev.getTitle() || '').trim();
    const titleLower = title.toLowerCase();
    const matches =
      matchMode === 'contains' ? titleLower.indexOf(needle) !== -1 : titleLower.indexOf(needle) === 0;
    if (!matches) continue;

    const guests = (typeof ev.getGuestList === 'function' ? ev.getGuestList() : []) || [];
    const activeGuests = [];
    for (let g = 0; g < guests.length; g++) {
      const guest = guests[g];
      const gEmail = String(guest.getEmail() || '').trim().toLowerCase();
      if (!gEmail) continue;
      const gStatus = typeof guest.getGuestStatus === 'function' ? guest.getGuestStatus() : null;
      if (gStatus === declinedStatus || String(gStatus || '').toUpperCase() === 'NO') continue;
      activeGuests.push(gEmail);
    }

    if (activeGuests.length === 0) continue;

    const startTime = ev.getStartTime();
    matchingEvents.push({
      ms: startTime.getTime(),
      label: formatBookingSlot_(startTime),
      title: title,
      titleTokens: tokenizeNameText_(title),
      guestEmails: activeGuests,
      matched: false,
    });
  }

  matchingEvents.sort((a, b) => a.ms - b.ms);
  const matchedEventsCount = matchingEvents.length;

  if (startRow > endRow || endRow < 1 || lastCol < 1) {
    return {
      sheet: sheet,
      matchedEventsCount: matchedEventsCount,
      skippedFilter: 0,
      hasDestCol: destColIdx > 0,
      changesCount: 0,
      newCount: 0,
      changedCount: 0,
      clearedCount: 0,
      alreadySyncedCount: 0,
      rows: [],
      booked: [],
      multiple: [],
      nameMatched: [],
      unmatchedEvents: matchingEvents.map(ev => ({
        title: ev.title,
        slot: ev.label,
        guestEmails: ev.guestEmails,
      })),
      unbooked: [],
    };
  }

  // 2. Read eligible student rows
  const numRows = endRow - startRow + 1;
  const data = sheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const selectedRowSet = getSelectedRowSet_(sheet, opts);
  const students = [];
  const studentByEmail = {};
  let skippedFilter = 0;

  for (let i = 0; i < data.length; i++) {
    const rowNum = startRow + i;
    if (selectedRowSet && !selectedRowSet[rowNum]) continue;
    const rowValues = data[i];
    const rawName = nameColIdx && nameColIdx <= rowValues.length ? String(rowValues[nameColIdx - 1] || '').trim() : '';
    const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
    const email = useRosterEmail
      ? (rosterEntry ? rosterEntry.email : '')
      : String(rowValues[emailColIdx - 1] || '').trim();

    if (!email || !isValidEmail_(email)) continue;

    if (!rowMatchesColumnFilter_(rowValues, opts)) {
      skippedFilter++;
      continue;
    }

    const emailKey = email.toLowerCase();
    const currentDestVal =
      destColIdx && destColIdx <= rowValues.length ? String(rowValues[destColIdx - 1] || '').trim() : '';
    const stu = {
      row: rowNum,
      name: rawName || email,
      email: email,
      emailKey: emailKey,
      currentDestVal: currentDestVal,
      nameVariants: buildStudentNameVariants_(rawName),
      slots: [],
    };
    students.push(stu);
    if (!studentByEmail[emailKey]) studentByEmail[emailKey] = [];
    studentByEmail[emailKey].push(stu);
  }

  // 3. Pass 1: Exact guest email match
  matchingEvents.forEach(ev => {
    ev.guestEmails.forEach(gEmail => {
      const targets = studentByEmail[gEmail];
      if (targets && targets.length > 0) {
        ev.matched = true;
        targets.forEach(stu => {
          stu.slots.push({
            ms: ev.ms,
            label: ev.label,
            title: ev.title,
            matchType: 'email',
            guestEmail: gEmail,
          });
        });
      }
    });
  });

  // 4. Pass 2: Unambiguous first+last name fallback for remaining unmatched events
  if (enableNameFallback) {
    matchingEvents.forEach(ev => {
      if (ev.matched) return;
      const tokenSet = {};
      ev.titleTokens.forEach(t => (tokenSet[t] = true));

      const candidates = students.filter(stu =>
        stu.nameVariants.some(v => tokenSet[v.first] && tokenSet[v.last])
      );

      if (candidates.length === 1) {
        ev.matched = true;
        candidates[0].slots.push({
          ms: ev.ms,
          label: ev.label,
          title: ev.title,
          matchType: 'name',
          guestEmail: ev.guestEmails[0] || '',
        });
      }
    });
  }

  // 5. Build final row entries + unmatched events safety list
  const rows = [];
  const booked = [];
  const multiple = [];
  const nameMatched = [];
  const unbooked = [];
  let newCount = 0;
  let changedCount = 0;
  let clearedCount = 0;
  let alreadySyncedCount = 0;

  students.forEach(stu => {
    stu.slots.sort((a, b) => a.ms - b.ms);
    const slots = stu.slots;
    const allSlots = slots.map(s => s.label);
    const nameMatchedEmails = [];
    slots.forEach(s => {
      if (s.matchType === 'name' && s.guestEmail && nameMatchedEmails.indexOf(s.guestEmail) === -1) {
        nameMatchedEmails.push(s.guestEmail);
      }
    });
    const matchedByName = nameMatchedEmails.length > 0;

    let cellValue = '';
    let note = '';

    if (slots.length === 1) {
      cellValue = slots[0].label;
      if (slots[0].matchType === 'name') {
        note = `Matched by name (booked via ${slots[0].guestEmail})`;
      }
    } else if (slots.length > 1) {
      const latest = slots[slots.length - 1];
      const extraCount = slots.length - 1;
      cellValue = `${latest.label} (+${extraCount})`;
      const noteLines = [`All matching bookings (${slots.length}):`];
      slots.forEach((s, idx) => {
        const tags = [];
        if (idx === slots.length - 1) tags.push('latest');
        if (s.matchType === 'name' && s.guestEmail) tags.push(`via ${s.guestEmail}`);
        const suffix = tags.length ? ` (${tags.join(', ')})` : '';
        noteLines.push(`• ${s.label}${suffix}`);
      });
      note = noteLines.join('\n');
    }

    let syncState = 'unknown';
    if (destColIdx > 0) {
      const cur = stu.currentDestVal;
      if (cur === cellValue) {
        syncState = 'synced';
        alreadySyncedCount++;
      } else if (!cur && cellValue) {
        syncState = 'new';
        newCount++;
      } else if (cur && !cellValue) {
        syncState = 'cleared';
        clearedCount++;
      } else {
        syncState = 'changed';
        changedCount++;
      }
    }

    const entry = {
      row: stu.row,
      name: stu.name,
      email: stu.email,
      count: slots.length,
      cellValue: cellValue,
      currentVal: stu.currentDestVal,
      syncState: syncState,
      note: note,
      allSlots: allSlots,
      matchedByName: matchedByName,
      nameMatchedEmails: nameMatchedEmails,
    };

    rows.push(entry);
    if (slots.length === 0) {
      unbooked.push(entry);
    } else {
      booked.push(entry);
      if (slots.length > 1) multiple.push(entry);
      if (matchedByName) nameMatched.push(entry);
    }
  });

  const unmatchedEvents = matchingEvents
    .filter(ev => !ev.matched)
    .map(ev => ({
      title: ev.title,
      slot: ev.label,
      guestEmails: ev.guestEmails,
    }));

  return {
    sheet: sheet,
    matchedEventsCount: matchedEventsCount,
    skippedFilter: skippedFilter,
    hasDestCol: destColIdx > 0,
    changesCount: newCount + changedCount + clearedCount,
    newCount: newCount,
    changedCount: changedCount,
    clearedCount: clearedCount,
    alreadySyncedCount: alreadySyncedCount,
    rows: rows,
    booked: booked,
    multiple: multiple,
    nameMatched: nameMatched,
    unmatchedEvents: unmatchedEvents,
    unbooked: unbooked,
  };
}

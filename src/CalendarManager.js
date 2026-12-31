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
    skippedFilter: scan.skippedFilter,
    matchedEventsCount: scan.matchedEventsCount,
    booked: scan.booked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      count: r.count,
      cellValue: r.cellValue,
      allSlots: r.allSlots,
    })),
    multiple: scan.multiple.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
      count: r.count,
      cellValue: r.cellValue,
      allSlots: r.allSlots,
    })),
    unbooked: scan.unbooked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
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

  for (let i = 0; i < scan.rows.length; i++) {
    const entry = scan.rows[i];
    const cell = sheet.getRange(entry.row, destColIdx);
    cell.setValue(entry.cellValue);
    if (entry.note) {
      if (typeof cell.setNote === 'function') cell.setNote(entry.note);
    } else if (typeof cell.clearNote === 'function') {
      cell.clearNote();
    } else if (typeof cell.setNote === 'function') {
      cell.setNote('');
    }
  }

  return {
    totalStudents: scan.rows.length,
    bookedCount: scan.booked.length,
    multipleCount: scan.multiple.length,
    unbookedCount: scan.unbooked.length,
    skippedFilter: scan.skippedFilter,
    matchedEventsCount: scan.matchedEventsCount,
    multiple: scan.multiple.map(r => ({
      row: r.row,
      name: r.name,
      count: r.count,
      allSlots: r.allSlots,
    })),
    unbooked: scan.unbooked.map(r => ({
      row: r.row,
      name: r.name,
      email: r.email,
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
  const year = parseInt(m[1], 10);
  const month = parseInt(m[2], 10) - 1;
  const day = parseInt(m[3], 10);
  return isEndOfDay
    ? new Date(year, month, day, 23, 59, 59, 999)
    : new Date(year, month, day, 0, 0, 0, 0);
}

function formatBookingSlot_(dateObj) {
  return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'EEE M/d h:mm a');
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

  const emailColIdx = letterToColumn(opts.emailCol);
  if (!emailColIdx) throw new Error('Please select a valid Email Column.');
  const nameColIdx = opts.nameCol ? letterToColumn(opts.nameCol) : 0;

  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const startRow = Math.max(headerRow + 1, parseInt(opts.startRow, 10) || headerRow + 1);
  const endRow = opts.endRow ? Math.min(lastRow, parseInt(opts.endRow, 10)) : lastRow;

  const matchMode = opts.titleMatchMode === 'contains' ? 'contains' : 'starts_with';
  const needle = titleFilter.toLowerCase();

  const calendar = CalendarApp.getDefaultCalendar();
  const events = calendar.getEvents(startDate, endDate) || [];
  const bookingsByEmail = {};
  let matchedEventsCount = 0;

  const declinedStatus =
    typeof CalendarApp !== 'undefined' && CalendarApp.GuestStatus ? CalendarApp.GuestStatus.NO : 'NO';

  for (let i = 0; i < events.length; i++) {
    const ev = events[i];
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
    matchedEventsCount++;

    const startTime = ev.getStartTime();
    const startMs = startTime.getTime();
    const slotLabel = formatBookingSlot_(startTime);

    activeGuests.forEach(email => {
      if (!bookingsByEmail[email]) bookingsByEmail[email] = [];
      bookingsByEmail[email].push({ ms: startMs, label: slotLabel, title: title });
    });
  }

  Object.keys(bookingsByEmail).forEach(email => {
    bookingsByEmail[email].sort((a, b) => a.ms - b.ms);
  });

  if (startRow > endRow || endRow < 1 || lastCol < 1) {
    return {
      sheet: sheet,
      matchedEventsCount: matchedEventsCount,
      skippedFilter: 0,
      rows: [],
      booked: [],
      multiple: [],
      unbooked: [],
    };
  }

  const numRows = endRow - startRow + 1;
  const data = sheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();

  const rows = [];
  const booked = [];
  const multiple = [];
  const unbooked = [];
  let skippedFilter = 0;

  for (let i = 0; i < data.length; i++) {
    const rowNum = startRow + i;
    const rowValues = data[i];
    const email = String(rowValues[emailColIdx - 1] || '').trim();
    const rawName = nameColIdx && nameColIdx <= rowValues.length ? String(rowValues[nameColIdx - 1] || '').trim() : '';

    if (!email || !isValidEmail_(email)) continue;

    if (!rowMatchesColumnFilter_(rowValues, opts)) {
      skippedFilter++;
      continue;
    }

    const emailKey = email.toLowerCase();
    const slots = bookingsByEmail[emailKey] || [];
    const displayName = rawName || email;

    let cellValue = '';
    let note = '';
    const allSlots = slots.map(s => s.label);

    if (slots.length === 1) {
      cellValue = slots[0].label;
    } else if (slots.length > 1) {
      const latest = slots[slots.length - 1];
      const extraCount = slots.length - 1;
      cellValue = `${latest.label} (+${extraCount})`;
      const noteLines = [`All matching bookings (${slots.length}):`];
      slots.forEach((s, idx) => {
        const tag = idx === slots.length - 1 ? ' (latest)' : '';
        noteLines.push(`• ${s.label}${tag}`);
      });
      note = noteLines.join('\n');
    }

    const entry = {
      row: rowNum,
      name: displayName,
      email: email,
      count: slots.length,
      cellValue: cellValue,
      note: note,
      allSlots: allSlots,
    };

    rows.push(entry);
    if (slots.length === 0) {
      unbooked.push(entry);
    } else {
      booked.push(entry);
      if (slots.length > 1) multiple.push(entry);
    }
  }

  return {
    sheet: sheet,
    matchedEventsCount: matchedEventsCount,
    skippedFilter: skippedFilter,
    rows: rows,
    booked: booked,
    multiple: multiple,
    unbooked: unbooked,
  };
}

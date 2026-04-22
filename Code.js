// ============================================================
//  CALENDAR MAKER — Standalone Web App (Code.gs)
//  Saves calendar sheets to the MAIN spreadsheet.
//  Updated: supports custom tab names (multiple calendars per month)
// ============================================================

const MAIN_SS_ID = '1w6dtxvdMqtFl0iVl4DzsgLQ5WLO-HPa54TqXv1uhSIw';

// ============================================================
//  WEB APP ENTRY POINT
// ============================================================
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Calendar Maker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// ============================================================
//  USER INFO
// ============================================================
function getUserInfo() {
  try {
    const email = Session.getActiveUser().getEmail();
    return { email };
  } catch (e) {
    return { email: '' };
  }
}


// ============================================================
//  SAVE CALENDAR SHEET
//  Tab name = "Month YYYY - Suffix" (e.g. "April 2026 - JO")
//  Multiple calendars per month are allowed.
// ============================================================
function saveCalendarSheet(payload) {
  Logger.log('saveCalendarSheet: ' + payload.sheetName);
  try {
    const ss = SpreadsheetApp.openById(MAIN_SS_ID);
    const sheetName = payload.sheetName; // full custom name supplied by client

    // Block if sheet already exists AND this is a new create (not edit)
    let existing = ss.getSheetByName(sheetName);
    if (existing && !payload.isEdit) {
      return {
        success: false,
        message: '"' + sheetName + '" already exists. Use Load & Edit to update it.'
      };
    }

    let sheet;
    if (existing) {
      existing.clearContents();
      existing.clearFormats();
      sheet = existing;
    } else {
      sheet = ss.insertSheet(sheetName);
    }

    // ── Column widths ──
    sheet.setColumnWidth(1, 90);
    sheet.setColumnWidth(2, 65);
    sheet.setColumnWidth(3, 400);
    sheet.setColumnWidth(4, 80);
    sheet.setColumnWidth(5, 80);
    sheet.setColumnWidth(6, 80);
    sheet.setColumnWidth(7, 80);
    sheet.setColumnWidth(8, 80);

    // ── Row 1: Title (full custom name) ──
    sheet.getRange(1, 1, 1, 8).merge();
    sheet.getRange(1, 1).setValue(sheetName)
      .setFontSize(18).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBackground('#4f46e5').setFontColor('#ffffff');
    sheet.setRowHeight(1, 50);

    // ── Row 2: Sub-header (Month Year) ──
    sheet.getRange(2, 1, 1, 8).merge();
    sheet.getRange(2, 1).setValue(payload.monthName + ' ' + payload.year)
      .setFontSize(11).setFontWeight('normal')
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBackground('#6d63f5').setFontColor('#e0e7ff');
    sheet.setRowHeight(2, 24);

    // ── Row 3: Headers ──
    sheet.getRange(3, 1, 1, 8).setValues([['Day','Date','Notes / Events','','','','','']]);
    sheet.getRange(3, 1, 1, 8)
      .setBackground('#e0e7ff').setFontWeight('bold')
      .setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sheet.getRange(3, 3, 1, 6).merge();
    sheet.setRowHeight(3, 30);

    // ── Day rows ──
    const DATA_START = 4;
    for (let i = 0; i < payload.rows.length; i++) {
      const r   = payload.rows[i];
      const row = DATA_START + i;
      sheet.setRowHeight(row, 60);

      sheet.getRange(row, 1).setValue(r.dayName)
        .setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(false);
      sheet.getRange(row, 2).setValue(r.day)
        .setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
      sheet.getRange(row, 3, 1, 6).merge();
      // Prefix with ' to prevent formula injection
      const noteVal = r.note || '';
      sheet.getRange(row, 3).setValue(noteVal ? "'" + noteVal : '')
        .setFontSize(10).setVerticalAlignment('top').setHorizontalAlignment('left').setWrap(true);

      const dow = new Date(r.date).getDay();
      if (dow === 0) {
        sheet.getRange(row, 1, 1, 8).setBackground('#fff1f2');
        sheet.getRange(row, 1).setFontColor('#dc2626').setFontWeight('bold');
        sheet.getRange(row, 2).setFontColor('#dc2626');
      } else if (dow === 6) {
        sheet.getRange(row, 1, 1, 8).setBackground('#eff6ff');
        sheet.getRange(row, 1).setFontColor('#2563eb').setFontWeight('bold');
        sheet.getRange(row, 2).setFontColor('#2563eb');
      } else {
        const bg = (i % 2 === 0) ? '#ffffff' : '#f9fafb';
        sheet.getRange(row, 1, 1, 8).setBackground(bg);
        sheet.getRange(row, 1).setFontColor('#374151');
        sheet.getRange(row, 2).setFontColor('#111827');
      }

      sheet.getRange(row, 1, 1, 8).setBorder(
        true, true, true, true, false, false,
        '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID
      );
    }

    sheet.setFrozenRows(3);

    // ── Audit log ──
    try {
      const userEmail = Session.getActiveUser().getEmail();
      if (!payload.isEdit) {
        writeAuditLog_('CALENDAR_CREATED', {
          sheetName,
          month: payload.month,
          year: payload.year,
          suffix: payload.suffix || '',
          createdBy: userEmail
        });
      } else {
        const changes = [];
        const oldNotes = payload.originalNotes || {};
        payload.rows.forEach(r => {
          const oldVal = (oldNotes[r.date] || '').trim();
          const newVal = (r.note || '').trim();
          if (oldVal === newVal) return;
          if (!oldVal && newVal)       changes.push({ date: r.date, change: 'ADDED',   note: newVal });
          else if (oldVal && !newVal)  changes.push({ date: r.date, change: 'REMOVED', was: oldVal });
          else                         changes.push({ date: r.date, change: 'EDITED',  was: oldVal, now: newVal });
        });
        writeAuditLog_(changes.length ? 'CALENDAR_UPDATED' : 'CALENDAR_SAVED_NO_CHANGES', {
          sheetName, editedBy: userEmail, totalChanges: changes.length, changes
        });
      }
    } catch(e) { Logger.log('Audit log failed: ' + e.message); }

    Logger.log('saveCalendarSheet SUCCESS: ' + sheetName);
    return { success: true, sheetName, message: '"' + sheetName + '" saved successfully!' };

  } catch (err) {
    Logger.log('saveCalendarSheet ERROR: ' + err.message);
    return { success: false, message: err.message };
  }
}

// ============================================================
//  GET LIST OF SAVED CALENDAR SHEETS
//  Now returns ALL sheets that match "Month YYYY" or
//  "Month YYYY - anything" pattern.
// ============================================================
function getCalendarSheetList() {
  try {
    const ss = SpreadsheetApp.openById(MAIN_SS_ID);
    const CM_MONTHS = ['January','February','March','April','May','June',
                       'July','August','September','October','November','December'];
    const list = [];

    ss.getSheets().forEach(sh => {
      const name  = sh.getName();
      // Match: "Month YYYY" or "Month YYYY - Anything" or "Month YYYY – Anything"
      const parts = name.match(/^([A-Za-z]+)\s+(\d{4})(?:\s*[-–]\s*(.+))?$/);
      if (!parts) return;
      const mIdx = CM_MONTHS.indexOf(parts[1]);
      if (mIdx === -1) return;
      const suffix = parts[3] ? parts[3].trim() : '';
      list.push({
        sheetName: name,
        month: mIdx + 1,
        year: parseInt(parts[2]),
        monthName: parts[1],
        suffix: suffix,
        displayLabel: suffix ? parts[1] + ' ' + parts[2] + ' — ' + suffix : parts[1] + ' ' + parts[2]
      });
    });

    // Sort: newest year/month first, then alphabetically by suffix
    list.sort((a, b) => {
      if (a.year !== b.year) return b.year - a.year;
      if (a.month !== b.month) return b.month - a.month;
      return a.suffix.localeCompare(b.suffix);
    });

    return { success: true, list };
  } catch(e) {
    return { success: false, message: e.message, list: [] };
  }
}

// ============================================================
//  LOAD EXISTING CALENDAR SHEET
//  Batch-reads notes in one getValues() call.
// ============================================================
function loadCalendarSheet(sheetName) {
  try {
    const ss    = SpreadsheetApp.openById(MAIN_SS_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { success: false, message: 'Sheet "' + sheetName + '" not found.' };

    const CM_MONTHS = ['January','February','March','April','May','June',
                       'July','August','September','October','November','December'];

    // Parse name: "Month YYYY" or "Month YYYY - Suffix"
    const parts = sheetName.match(/^([A-Za-z]+)\s+(\d{4})(?:\s*[-–]\s*(.+))?$/);
    if (!parts) return { success: false, message: 'Could not parse sheet name: ' + sheetName };

    const monthName   = parts[1];
    const year        = parseInt(parts[2]);
    const suffix      = parts[3] ? parts[3].trim() : '';
    const month       = CM_MONTHS.indexOf(monthName) + 1;
    const daysInMonth = new Date(year, month, 0).getDate();

    // Batch read: DATA_START is row 4 now (rows 1-3 are title/subtitle/headers)
    const DATA_START_ROW = 4;
    const lastRow = sheet.getLastRow();
    const readRows = Math.min(daysInMonth, lastRow - DATA_START_ROW + 1);
    const notes = {};

    if (readRows > 0) {
      // Columns B (day number) and C (note) — cols 2 and 3
      const data = sheet.getRange(DATA_START_ROW, 2, readRows, 2).getValues();
      data.forEach(row => {
        const day  = row[0];
        let   note = row[1];
        if (!day) return;
        const d   = parseInt(day);
        const key = year + '-' + String(month).padStart(2,'0') + '-' + String(d).padStart(2,'0');
        // Strip the leading apostrophe-escape if present (stored as string, Sheets strips it automatically)
        notes[key] = note ? String(note) : '';
      });
    }

    return { success: true, sheetName, month, year, monthName, suffix, notes };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

// ============================================================
//  CHECK IF SHEET NAME ALREADY EXISTS
//  Client calls this before save to show live feedback.
// ============================================================
function checkSheetExists(sheetName) {
  try {
    const ss = SpreadsheetApp.openById(MAIN_SS_ID);
    return { exists: !!ss.getSheetByName(sheetName) };
  } catch(e) {
    return { exists: false };
  }
}

// ============================================================
//  AUDIT LOG — writes to main spreadsheet
// ============================================================
function writeAuditLog_(action, payloadData) {
  try {
    const ss         = SpreadsheetApp.openById(MAIN_SS_ID);
    const auditSheet = ss.getSheetByName('JO Audit Logs');
    if (!auditSheet) { Logger.log('JO Audit Logs sheet not found'); return; }
    const userEmail = Session.getActiveUser().getEmail();
    if (auditSheet.getLastRow() === 0) {
      auditSheet.getRange(1,1,1,5).setValues([['DateTime','Action','User','Role','PayloadJSON']]);
    }
    auditSheet.insertRowBefore(2);
    auditSheet.getRange(2,1).setValue(new Date());
    auditSheet.getRange(2,2).setValue(action);
    auditSheet.getRange(2,3).setValue(userEmail);
    auditSheet.getRange(2,4).setValue('Calendar');
    auditSheet.getRange(2,5).setValue(JSON.stringify(payloadData));
  } catch (err) {
    Logger.log('writeAuditLog_ ERROR: ' + err.message);
  }
}
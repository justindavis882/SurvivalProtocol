// ============================================================
// SURVIVAL PROTOCOL // GOOGLE APPS SCRIPT BACKEND (Code.gs)
// ============================================================

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Live Table State Sheet
  let stateSheet = ss.getSheetByName('LiveState');
  if (!stateSheet) {
    stateSheet = ss.insertSheet('LiveState');
    stateSheet.appendRow(['Key', 'Value', 'UpdatedAt']);
    stateSheet.appendRow(['decibel', '0', new Date().toISOString()]);
    stateSheet.appendRow(['watchHour', '08:00 (DAY 1)', new Date().toISOString()]);
    stateSheet.appendRow(['sector', 'SECTOR A-1 // PERIMETER', new Date().toISOString()]);
    stateSheet.appendRow(['hazard', 'CLEAR SKIES // NO MODIFIER', new Date().toISOString()]);
    stateSheet.appendRow(['havenIntegrity', '60', new Date().toISOString()]);
    stateSheet.appendRow(['alertBanner', 'SYSTEM ONLINE // AWAITING OVERSEER DIRECTIVE', new Date().toISOString()]);
    stateSheet.appendRow(['soundTrigger', 'none_0', new Date().toISOString()]);
    stateSheet.appendRow(['threatsJson', '[]', new Date().toISOString()]);
  }

  // 2. Player Intake & Media Request Log
  let intakeSheet = ss.getSheetByName('IntakeAndMedia');
  if (!intakeSheet) {
    intakeSheet = ss.insertSheet('IntakeAndMedia');
    intakeSheet.appendRow([
      'Timestamp', 'SubmissionType', 'NameOrCallsign', 'ContactHandle',
      'LocationOrPlatform', 'ExperienceLevel', 'MediaOutletOrNotes', 'Status'
    ]);
  }
}

function doGet(e) {
  setupSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const stateSheet = ss.getSheetByName('LiveState');
  const rows = stateSheet.getDataRange().getValues();
  
  const state = {};
  for (let i = 1; i < rows.length; i++) {
    state[rows[i][0]] = rows[i][1];
  }
  
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, state: state }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  setupSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const payload = JSON.parse(e.postData.contents);
  const action = payload.action;

  if (action === 'updateState') {
    const stateSheet = ss.getSheetByName('LiveState');
    const data = stateSheet.getDataRange().getValues();
    const updates = payload.updates || {};
    const now = new Date().toISOString();

    for (let i = 1; i < data.length; i++) {
      const key = data[i][0];
      if (updates.hasOwnProperty(key)) {
        stateSheet.getRange(i + 1, 2).setValue(String(updates[key]));
        stateSheet.getRange(i + 1, 3).setValue(now);
      }
    }
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, updated: now }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === 'submitIntake') {
    const intakeSheet = ss.getSheetByName('IntakeAndMedia');
    const f = payload.form || {};
    intakeSheet.appendRow([
      new Date().toISOString(),
      f.type || 'Player Playtest',
      f.name || '',
      f.contact || '',
      f.location || '',
      f.experience || '',
      f.notes || '',
      'NEW'
    ]);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, message: 'Logged to HQ' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ ok: false, error: 'Unknown action' }))
    .setMimeType(ContentService.MimeType.JSON);
}
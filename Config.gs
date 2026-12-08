/**
 * This script is designed to be bound to a Google Spreadsheet.
 * It reads configuration from a "Assignment Setup" tab to find student documents
 * in Google Drive and update a main "All Students" list with the doc IDs.
 */

// --- NEW: TIME TRIGGER FUNCTION ---
// Set your daily time-based trigger to run THIS function.
function updateStudentDocs_TimeTrigger() {
  Logger.log("Starting nightly run: updateStudentDocs_TimeTrigger");
  // Call the main function with silentMode = true
  processStudentDocs(true);
  Logger.log("Finished nightly run: updateStudentDocs_TimeTrigger");
}

/**
 * Creates a custom menu in the spreadsheet UI when the file is opened.
 * This function calls helper functions from other .gs files to build the menu.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // Create the main menu
  const mainMenu = ui.createMenu('Student Doc Sync');
  
  // --- Items from your other files ---
  mainMenu.addItem('Update Student Information', 'processStudentDocs');
  
  // --- Separator ---
  mainMenu.addSeparator();
  
  // --- Add the "Collect Student Work" sub-menu ---
  // This createDataCollectionMenu() function is defined in Code.gs
  const collectionMenu = createDataCollectionMenu(); 
  mainMenu.addSubMenu(collectionMenu);
  
  // --- Add the new "Push Feedback" item ---
  // This showPushFeedbackDialog() function is also defined in Code.gs
  mainMenu.addSeparator();
  mainMenu.addItem('Push Feedback to Docs', 'showPushFeedbackDialog');
  
  // Add the combined menu to the UI
  mainMenu.addToUi();
}

/**
 * Main function to process the "Assignment Setup" tab and update the "All Students" tab.
 *
 * A doc belongs to a student when the student's email (All Students, column D)
 * OWNS it or can EDIT it. That is checked in Drive, not guessed from the file
 * name, so the result is the same every run.
 *
 * Column G rules:
 *  - The Doc ID already there is kept whenever that doc is the student's own
 *    (owner/editor). That includes a modified-assignment doc typed in by hand.
 *  - Otherwise it is set to the student's doc from the assignment folders, if
 *    exactly one is found. If none, or more than one, is found, it is left as
 *    it is and the reason is written to the "Doc ID Check" sheet.
 *
 * @param {boolean} silentMode - If true, suppresses UI alerts (for automation).
 */
function processStudentDocs(silentMode = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName("Assignment Setup");
  const allStudentsSheet = ss.getSheetByName("All Students");

  if (!configSheet) {
    const msg = 'Error: "Assignment Setup" sheet not found.';
    if (!silentMode) SpreadsheetApp.getUi().alert(msg);
    Logger.log(msg);
    return;
  }
  if (!allStudentsSheet) {
    const msg = 'Error: "All Students" sheet not found.';
    if (!silentMode) SpreadsheetApp.getUi().alert(msg);
    Logger.log(msg);
    return;
  }

  // 1. Students: A = First, B = Last, C = Name, D = Email, G = Doc ID.
  const lastStudentRow = allStudentsSheet.getLastRow();
  if (lastStudentRow < 2) return;
  const studentRows = allStudentsSheet.getRange(2, 1, lastStudentRow - 1, 7).getValues();
  const students = [];
  const studentByEmail = {};
  studentRows.forEach((r, i) => {
    const email = (r[3] || '').toString().trim().toLowerCase();
    const name = (r[2] || `${r[0]} ${r[1]}`).toString().replace(/\s+/g, ' ').trim();
    if (!email && !name) return;
    const st = { row: i + 2, name, email, docId: (r[6] || '').toString().trim() };
    students.push(st);
    if (email) studentByEmail[email] = st;
  });
  Logger.log(`Loaded ${students.length} students from "All Students" tab.`);

  // 2. Every doc in the assignment folders, with the students who own/edit it.
  const lastConfigRow = configSheet.getLastRow();
  if (lastConfigRow < 2) {
    Logger.log('No configuration data found in "Assignment Setup" sheet.');
    return;
  }
  const configData = configSheet.getRange(2, 1, lastConfigRow - 1, 4).getValues();
  const filesById = {};
  let filesProcessed = 0;
  const scanLog = []; // one line per Assignment Setup row, shown on the Doc ID Check sheet

  configData.forEach((row, index) => {
    const configRowNumber = index + 2;
    const parentFolderId = row[2] ? row[2].toString().trim() : null; // Column C
    const assignmentTitle = row[3] ? row[3].toString().trim() : null; // Column D
    const titleIsLink = !!assignmentTitle && /\/folders\/|^[-\w]{25,}$/.test(assignmentTitle);
    if (!assignmentTitle || (!parentFolderId && !titleIsLink)) {
      Logger.log(`Skipping Assignment Setup row ${configRowNumber}: Missing Folder ID or Assignment Title.`);
      scanLog.push(`Setup row ${configRowNumber}: skipped (no folder ID or assignment title).`);
      return;
    }
    let folderCount = 0, fileCount = 0, withStudent = 0;
    try {
      const found = findAssignmentFolders_(parentFolderId, assignmentTitle);
      if (!found.folders.length) {
        scanLog.push(`Setup row ${configRowNumber}: no folder matching "${assignmentTitle}". Folders there: ${found.available.join(' | ') || '(none)'}`);
        return;
      }
      for (const folder of found.folders) {
        folderCount++;
        const files = folder.getFilesByType(MimeType.GOOGLE_DOCS);
        while (files.hasNext()) {
          const file = files.next();
          fileCount++;
          if (filesById[file.getId()]) continue;
          filesProcessed++;
          const f = {
            id: file.getId(),
            name: file.getName(),
            folder: folder.getName(),
            students: studentsOnFile_(file, studentByEmail)
          };
          if (f.students.length) withStudent++;
          filesById[f.id] = f;
        }
      }
      scanLog.push(`Setup row ${configRowNumber}: folder "${found.folders.map(f => f.getName()).join('", "')}" (${found.how}), ${fileCount} docs, ${withStudent} with a student's email on them.`);
    } catch (e) {
      Logger.log(`CRITICAL ERROR processing Assignment Setup row ${configRowNumber} (Folder ID: ${parentFolderId}): ${e.message}`);
      scanLog.push(`Setup row ${configRowNumber}: ERROR after ${folderCount} folder(s), ${fileCount} docs: ${e.message}`);
    }
  });

  // Each student's docs: the ones only they (of all students) own or edit.
  const docsOf = {};
  const namedFor = {}; // fallback: "first last" -> files named "[First] [Last] - ..."
  for (const id in filesById) {
    const f = filesById[id];
    if (f.students.length === 1) {
      (docsOf[f.students[0].email] = docsOf[f.students[0].email] || []).push(f);
    }
    const n = fileStudentName_(f.name);
    (namedFor[n] = namedFor[n] || []).push(f);
  }

  // 3. Decide column G for each student and write the report.
  const report = [];
  let filled = 0, corrected = 0;

  students.forEach(st => {
    const mine = st.email ? (docsOf[st.email] || []) : [];
    let action, newId = st.docId, note = '';

    // No doc carries this student's email (sharing hidden from whoever runs
    // this, or the student isn't an editor): fall back to the file name, but
    // only a doc named for them that no OTHER student's email is on.
    const byName = mine.length ? [] : (namedFor[st.name.toLowerCase()] || [])
      .filter(f => f.students.length === 0 || (f.students.length === 1 && f.students[0].email === st.email));

    if (st.docId && docBelongsTo_(st.docId, st, filesById, studentByEmail)) {
      action = 'kept';
      note = 'Doc in column G is this student\'s own (owner/editor).';
    } else if (mine.length === 1) {
      newId = mine[0].id;
      action = st.docId ? 'corrected' : 'filled';
      note = st.docId
        ? `Was ${st.docId}, which isn't this student's doc. Now "${mine[0].name}".`
        : `"${mine[0].name}".`;
      allStudentsSheet.getRange(st.row, 7).setValue(newId);
      if (st.docId) corrected++; else filled++;
    } else if (mine.length > 1) {
      action = 'CHECK';
      note = `${mine.length} docs in the folders belong to this student: ${mine.map(f => `"${f.name}" (${f.id})`).join(', ')}. Column G left as it is; paste the right one in by hand.`;
    } else if (st.docId && byName.some(f => f.id === st.docId)) {
      action = 'kept';
      note = 'Doc in column G is named for this student (no student email found on it).';
    } else if (byName.length === 1) {
      newId = byName[0].id;
      action = st.docId ? 'corrected (by name)' : 'filled (by name)';
      note = `"${byName[0].name}" (matched by file name; no student email found on it).` + (st.docId ? ` Was ${st.docId}.` : '');
      allStudentsSheet.getRange(st.row, 7).setValue(newId);
      if (st.docId) corrected++; else filled++;
    } else if (byName.length > 1) {
      action = 'CHECK';
      note = `${byName.length} docs are named for this student: ${byName.map(f => `"${f.name}" (${f.id})`).join(', ')}. Column G left as it is; paste the right one in by hand.`;
    } else {
      action = st.docId ? 'CHECK' : 'missing';
      const named = namedFor[st.name.toLowerCase()] || [];
      note = 'No doc in the assignment folders is owned or editable by ' + (st.email || '(no email)') + '.';
      if (named.length) {
        note += ` Named for this student: ${named.map(f => `"${f.name}" (${f.id}, students on it: ${f.students.map(s => s.name).join(', ') || 'none'})`).join(', ')}.`;
      }
      if (st.docId) note += ' Column G left as it is.';
    }
    report.push([st.name, st.email, st.row, action, st.docId, newId, note]);
  });

  // Doc IDs on more than one row.
  const rowsById = {};
  report.forEach(r => { if (r[5]) (rowsById[r[5]] = rowsById[r[5]] || []).push(r[0]); });
  const shared = Object.keys(rowsById).filter(id => rowsById[id].length > 1).map(id => rowsById[id].join(' + '));
  report.forEach(r => {
    if (r[5] && rowsById[r[5]].length > 1) {
      r[3] = 'SHARED';
      r[6] = `Same Doc ID as ${rowsById[r[5]].filter(n => n !== r[0]).join(', ')}. ` + r[6];
    }
  });

  writeDocCheckSheet_(ss, report, scanLog);

  const checks = report.filter(r => r[3] === 'CHECK' || r[3] === 'SHARED').length;
  const missing = report.filter(r => r[3] === 'missing').length;
  Logger.log(`Script finished. Files: ${filesProcessed}. Filled: ${filled}. Corrected: ${corrected}. To check: ${checks}. Missing: ${missing}.`);

  if (!silentMode) {
    let msg = `Checked ${filesProcessed} docs against each student's email.\n\nDoc IDs filled in: ${filled}\nDoc IDs corrected: ${corrected}\nNeed a look: ${checks}\nNo doc found: ${missing}`;
    if (checks || missing) msg += `\n\nSee the "Doc ID Check" sheet for each student.`;
    SpreadsheetApp.getUi().alert(msg);
  }
}

/**
 * The assignment folder(s) for one Assignment Setup row.
 * Column D may be the folder's URL or ID (used as is), or a title. A title
 * matches a subfolder of the course folder exactly first; failing that,
 * ignoring case, punctuation and "&" vs "and"; failing that, a subfolder whose
 * name contains the title or is contained in it. Schoology folder names don't
 * always equal the assignment title.
 * @return {{folders: Folder[], how: string, available: string[]}}
 */
function findAssignmentFolders_(parentFolderId, titleOrLink) {
  const idMatch = titleOrLink.match(/\/folders\/([-\w]{20,})/) || titleOrLink.match(/^([-\w]{25,})$/);
  if (idMatch) {
    return { folders: [DriveApp.getFolderById(idMatch[1])], how: 'folder link in column D', available: [] };
  }

  const subs = [];
  const it = DriveApp.getFolderById(parentFolderId).getFolders();
  while (it.hasNext()) subs.push(it.next());
  const available = subs.map(f => f.getName());

  const norm = t => t.toString().toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, ' ').trim();
  const want = norm(titleOrLink);

  let folders = subs.filter(f => f.getName() === titleOrLink);
  if (folders.length) return { folders, how: 'exact title', available };
  folders = subs.filter(f => norm(f.getName()) === want);
  if (folders.length) return { folders, how: 'title ignoring punctuation', available };
  folders = subs.filter(f => { const n = norm(f.getName()); return n && (n.includes(want) || want.includes(n)); });
  if (folders.length === 1) return { folders, how: 'partial title match', available };
  if (folders.length > 1) return { folders: [], how: '', available: folders.map(f => `${f.getName()} (several match: paste the folder link in column D)`) };
  return { folders: [], how: '', available };
}

/** "Temperance Allen - Novel Study ..." -> "temperance allen" */
function fileStudentName_(fileName) {
  return fileName.split(' - ')[0].replace(/\s+/g, ' ').trim().toLowerCase();
}

/** Students (from All Students) who own or can edit this file. */
function studentsOnFile_(file, studentByEmail) {
  const emails = [];
  try {
    const owner = file.getOwner();
    if (owner) emails.push(owner.getEmail());
  } catch (e) { /* shared drive files have no owner */ }
  try {
    file.getEditors().forEach(u => emails.push(u.getEmail()));
  } catch (e) {
    Logger.log(`Could not read editors of "${file.getName()}": ${e.message}`);
  }
  const out = [];
  emails.forEach(e => {
    const st = studentByEmail[(e || '').toLowerCase()];
    if (st && !out.includes(st)) out.push(st);
  });
  return out;
}

/** True when the doc is owned/editable by this student and by no other student. */
function docBelongsTo_(docId, st, filesById, studentByEmail) {
  if (!st.email) return false;
  let students = filesById[docId] ? filesById[docId].students : null;
  if (!students) {
    try {
      students = studentsOnFile_(DriveApp.getFileById(docId), studentByEmail);
    } catch (e) {
      Logger.log(`Could not open Doc ID ${docId} for ${st.name}: ${e.message}`);
      return false;
    }
  }
  return students.length === 1 && students[0].email === st.email;
}

/** Writes (or rewrites) the "Doc ID Check" sheet: one row per student. */
function writeDocCheckSheet_(ss, report, scanLog = []) {
  let sh = ss.getSheetByName('Doc ID Check');
  if (!sh) sh = ss.insertSheet('Doc ID Check');
  sh.clear();
  const header = ['Student', 'Email', 'All Students row', 'Result', 'Doc ID before', 'Doc ID now', 'Details'];
  const order = { SHARED: 0, CHECK: 1, missing: 2, corrected: 3, 'corrected (by name)': 3, filled: 4, 'filled (by name)': 4, kept: 5 };
  const rows = report.slice().sort((a, b) => ((order[a[3]] ?? 9) - (order[b[3]] ?? 9)) || (a[2] - b[2]));
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(1);
  let who = '';
  try { who = Session.getActiveUser().getEmail(); } catch (e) { /* needs a scope this script may not have */ }
  sh.getRange(1, 9).setValue(`Last run: ${new Date()}${who ? ' by ' + who : ''}`);
  if (scanLog.length) sh.getRange(2, 9, scanLog.length, 1).setValues(scanLog.map(l => [l]));
}

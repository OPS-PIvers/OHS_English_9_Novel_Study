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

  // 1. Create a map of student names to their row numbers in "All Students"
  // Starts reading from ROW 2 to skip headers.
  const studentNameMap = {};
  const lastStudentRow = allStudentsSheet.getLastRow();
  if (lastStudentRow > 1) {
    // Get all names from Column C (starting row 2)
    const studentNames = allStudentsSheet.getRange(2, 3, lastStudentRow - 1, 1).getValues();
    
    studentNames.forEach((row, index) => {
      const name = row[0];
      if (name) {
        // Store the name as the key and the actual row number as the value
        // index is 0-based, and we started at row 2, so (index + 2) is the row number.
        studentNameMap[name.toString().replace(/\s+/g, " ").trim().toLowerCase()] = index + 2; 
      }
    });
  }
  Logger.log(`Loaded ${Object.keys(studentNameMap).length} students from "All Students" tab.`);


  // 2. Process the "Assignment Setup" sheet
  const lastConfigRow = configSheet.getLastRow();
  if (lastConfigRow < 2) {
    Logger.log('No configuration data found in "Assignment Setup" sheet.');
    return;
  }

  // Get all config data (Col A to D) from row 2 to the end
  const configData = configSheet.getRange(2, 1, lastConfigRow - 1, 4).getValues();
  let filesProcessed = 0;

  // 2a. Find every student's doc first: { "first last": [{ id, name, updated }] }.
  // Files are named "[First] [Last] - [Assignment Title]".
  const filesByStudent = {};

  configData.forEach((row, index) => {
    const configRowNumber = index + 2;
    const parentFolderId = row[2] ? row[2].toString().trim() : null; // Column C
    const assignmentTitle = row[3] ? row[3].toString().trim() : null; // Column D

    // Skip row if essential info is missing
    if (!parentFolderId || !assignmentTitle) {
      Logger.log(`Skipping Assignment Setup row ${configRowNumber}: Missing Folder ID or Assignment Title.`);
      return;
    }

    try {
      const parentFolder = DriveApp.getFolderById(parentFolderId);
      const assignmentFolders = parentFolder.getFoldersByName(assignmentTitle);

      if (!assignmentFolders.hasNext()) {
        Logger.log(`Assignment folder not found: "${assignmentTitle}" in parent folder ID "${parentFolderId}" (Assignment Setup row ${configRowNumber})`);
        return;
      }
      const assignmentFolder = assignmentFolders.next();
      const files = assignmentFolder.getFilesByType(MimeType.GOOGLE_DOCS);

      while (files.hasNext()) {
        filesProcessed++;
        const file = files.next();
        const fileName = file.getName();
        const studentName = fileName.split(' - ')[0].replace(/\s+/g, ' ').trim().toLowerCase();
        if (!studentName) {
          Logger.log(`File name format incorrect, could not parse name: "${fileName}" in folder "${assignmentFolder.getName()}"`);
          continue;
        }
        if (!studentNameMap.hasOwnProperty(studentName)) {
          Logger.log(`Student not found in "All Students" list for file: "${fileName}" (Parsed name: "${studentName}")`);
          continue;
        }
        (filesByStudent[studentName] = filesByStudent[studentName] || []).push({
          id: file.getId(),
          name: fileName,
          updated: file.getLastUpdated()
        });
      }
    } catch (e) {
      Logger.log(`CRITICAL ERROR processing Assignment Setup row ${configRowNumber} (Folder ID: ${parentFolderId}): ${e.message}`);
    }
  });

  // 2b. Write each student's own doc into Column G.
  // An empty cell is filled. A filled cell is only REPLACED when the ID in it
  // is another student's file (by file name) from these folders: that is the
  // wrong-doc case, and keeping it is how one ID ended up on two rows.
  // Anything else already in Column G (e.g. a modified-assignment doc typed in
  // by hand) is left alone.
  const TARGET_COLUMN = 7; // Column G
  const ownerOfFile = {};
  for (const name in filesByStudent) {
    filesByStudent[name].forEach(f => { ownerOfFile[f.id] = name; });
  }
  let filled = 0;
  let corrected = 0;
  let keptManual = 0;

  for (const studentName in filesByStudent) {
    const candidates = filesByStudent[studentName];
    if (candidates.length > 1) {
      candidates.sort((a, b) => b.updated - a.updated);
      Logger.log(`${candidates.length} docs found for "${studentName}"; using the most recently edited: "${candidates[0].name}" (${candidates[0].id}). Others: ${candidates.slice(1).map(c => c.id).join(', ')}`);
    }
    const fileId = candidates[0].id;
    const targetRow = studentNameMap[studentName];
    const cell = allStudentsSheet.getRange(targetRow, TARGET_COLUMN);
    const existingValue = (cell.getValue() || '').toString().trim();

    if (existingValue === fileId) continue;

    if (!existingValue) {
      cell.setValue(fileId);
      filled++;
      Logger.log(`Row ${targetRow} (${studentName}): filled Doc ID ${fileId}.`);
    } else if (ownerOfFile[existingValue] && ownerOfFile[existingValue] !== studentName) {
      cell.setValue(fileId);
      corrected++;
      Logger.log(`Row ${targetRow} (${studentName}): replaced Doc ID ${existingValue}, which is ${ownerOfFile[existingValue]}'s file, with ${fileId}.`);
    } else {
      keptManual++;
      Logger.log(`Row ${targetRow} (${studentName}): kept Doc ID ${existingValue} (not another student's file); their file in the folder is ${fileId}.`);
    }
  }

  // 3. Report Doc IDs that are still on more than one student's row.
  const lastRow = allStudentsSheet.getLastRow();
  const idRows = {};
  if (lastRow > 1) {
    allStudentsSheet.getRange(2, 1, lastRow - 1, 7).getValues().forEach((r, i) => {
      const id = (r[6] || '').toString().trim();
      if (id) (idRows[id] = idRows[id] || []).push(`${r[0]} ${r[1]} (row ${i + 2})`);
    });
  }
  const shared = Object.keys(idRows).filter(id => idRows[id].length > 1).map(id => idRows[id].join(' + '));
  shared.forEach(s => Logger.log(`Same Doc ID on more than one row: ${s}`));

  Logger.log(`Script finished. Files processed: ${filesProcessed}. Doc IDs filled: ${filled}. Doc IDs corrected: ${corrected}. Kept as entered: ${keptManual}. Shared Doc IDs left: ${shared.length}.`);

  // Only show alert if NOT in silent mode
  if (!silentMode) {
    let msg = `Sync complete. Checked ${filesProcessed} files.\n\nDoc IDs filled in: ${filled}\nDoc IDs corrected (a student had someone else's doc): ${corrected}`;
    if (shared.length) {
      msg += `\n\nThese students still share one Doc ID, so their work will be skipped until it's fixed in Column G:\n- ${shared.join('\n- ')}`;
    }
    SpreadsheetApp.getUi().alert(msg);
  }
}
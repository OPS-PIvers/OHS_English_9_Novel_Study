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
        studentNameMap[name.toString().trim().toLowerCase()] = index + 2; 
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
  let updatesMade = 0;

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
      // Access the parent folder
      const parentFolder = DriveApp.getFolderById(parentFolderId);
      
      // Find the assignment subfolder by name
      const assignmentFolders = parentFolder.getFoldersByName(assignmentTitle);

      if (assignmentFolders.hasNext()) {
        const assignmentFolder = assignmentFolders.next();
        
        // Process all Google Docs in this subfolder
        const files = assignmentFolder.getFilesByType(MimeType.GOOGLE_DOCS);
        
        while (files.hasNext()) {
          filesProcessed++;
          const file = files.next();
          const fileName = file.getName();
          
          // Parse name: "[Student First] [Student Last] - [Assignment Title] Google Docs"
          const nameParts = fileName.split(' - ');
          
          if (nameParts.length > 0) {
            const studentName = nameParts[0].toString().trim().toLowerCase();
            const fileId = file.getId();
            
            // 3. Find match in "All Students" map and update sheet
            if (studentNameMap.hasOwnProperty(studentName)) {
              const targetRow = studentNameMap[studentName];
              
              // Column G has index 7
              const TARGET_COLUMN = 7; 
              
              // Check the value in Column G to see if it's already filled
              const existingValue = allStudentsSheet.getRange(targetRow, TARGET_COLUMN).getValue();
              
              if (!existingValue) {
                // Write the Doc ID to Column G only if the cell is currently empty
                allStudentsSheet.getRange(targetRow, TARGET_COLUMN).setValue(fileId);
                updatesMade++;
                Logger.log(`Updated Row ${targetRow} (Column G) for ${nameParts[0]} with Doc ID: ${fileId}`);
              } else {
                // Log that we skipped an update because data was already present
                // Logger.log(`Preserved existing Doc ID for ${nameParts[0]} in Row ${targetRow}.`);
              }
            } else {
              Logger.log(`Student not found in "All Students" list for file: "${fileName}" (Parsed name: "${nameParts[0].trim()}")`);
            }
          } else {
            Logger.log(`File name format incorrect, could not parse name: "${fileName}" in folder "${assignmentFolder.getName()}"`);
          }
        }
      } else {
        Logger.log(`Assignment folder not found: "${assignmentTitle}" in parent folder ID "${parentFolderId}" (Assignment Setup row ${configRowNumber})`);
      }
    } catch (e) {
      Logger.log(`CRITICAL ERROR processing Assignment Setup row ${configRowNumber} (Folder ID: ${parentFolderId}): ${e.message}`);
    }
  });

  Logger.log(`Script finished. Files processed: ${filesProcessed}. Doc IDs updated: ${updatesMade}.`);
  
  // Only show alert if NOT in silent mode
  if (!silentMode) {
    SpreadsheetApp.getUi().alert(`Sync complete. Processed ${filesProcessed} files and made ${updatesMade} updates (only filling empty cells in Column G). Check logs for details.`);
  }
}

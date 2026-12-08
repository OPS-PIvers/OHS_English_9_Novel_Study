/**
 * This script adds custom menus to:
 * 1. Collect student work from linked Google Docs.
 * 2. Push feedback (scores/comments) from the Sheet to the Google Docs.
 */

// --- TRIGGER FUNCTIONS ---

function collectAllSheets_TimeTrigger() {
  Logger.log("Starting nightly run: collectAllSheets_TimeTrigger");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tasksToRun = ['THESIS', 'CLAIM_1', 'CLAIM_2', 'CLAIM_3', 'EVIDENCE_1_1', 'EVIDENCE_1_2', 'EVIDENCE_2_1', 'EVIDENCE_2_2', 'EVIDENCE_3_1', 'EVIDENCE_3_2', 'REASONING_1', 'REASONING_2', 'REASONING_3'];
  
  for (const name of ALLOWED_SHEET_NAMES) {
    const sheet = ss.getSheetByName(name);
    if (sheet) {
      Logger.log(`collectAllSheets_TimeTrigger: Processing sheet ${name}`);
      try {
        collectData(tasksToRun, sheet, false);
      } catch (e) {
        Logger.log(`A critical error occurred while processing sheet ${name}: ${e}`);
      }
    }
  }
  Logger.log("Finished nightly run: collectAllSheets_TimeTrigger");
}

function pushAllFeedback_TimeTrigger() {
  Logger.log("Starting nightly run: pushAllFeedback_TimeTrigger");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  for (const name of ALLOWED_SHEET_NAMES) {
    const sheet = ss.getSheetByName(name);
    if (sheet) {
      Logger.log(`pushAllFeedback_TimeTrigger: Processing sheet ${name}`);
      try {
        processFeedbackForSheet(sheet, false);
      } catch (e) {
        Logger.log(`A critical error occurred while processing sheet ${name}: ${e}`);
      }
    }
  }
  Logger.log("Finished nightly run: pushAllFeedback_TimeTrigger");
}


// --- CONFIGURATION ---

const TASKS_CONFIG = {
  THESIS: { header: 'Thesis Statement', func: getThesis, name: 'Thesis Statement' },
  CLAIM_1: { header: 'Claim/Topic Sentence 1', func: getClaim1, name: 'Claim/Topic Sentence 1' },
  CLAIM_2: { header: 'Claim/Topic Sentence 2', func: getClaim2, name: 'Claim/Topic Sentence 2' },
  CLAIM_3: { header: 'Claim/Topic Sentence 3', func: getClaim3, name: 'Claim/Topic Sentence 3' },
  EVIDENCE_1_1: { header: 'Claim 1 Evidence (1)', func: getEvidence1_1, name: 'Claim 1 Evidence (1)' },
  EVIDENCE_1_2: { header: 'Claim 1 Evidence (2)', func: getEvidence1_2, name: 'Claim 1 Evidence (2)' },
  EVIDENCE_2_1: { header: 'Claim 2 Evidence (1)', func: getEvidence2_1, name: 'Claim 2 Evidence (1)' },
  EVIDENCE_2_2: { header: 'Claim 2 Evidence (2)', func: getEvidence2_2, name: 'Claim 2 Evidence (2)' },
  EVIDENCE_3_1: { header: 'Claim 3 Evidence (1)', func: getEvidence3_1, name: 'Claim 3 Evidence (1)' },
  EVIDENCE_3_2: { header: 'Claim 3 Evidence (2)', func: getEvidence3_2, name: 'Claim 3 Evidence (2)' },
  REASONING_1: { header: 'Practice Reasoning: Paragraph 1', func: getReasoning1, name: 'Practice Reasoning: Paragraph 1' },
  REASONING_2: { header: 'Practice Reasoning: Paragraph 2', func: getReasoning2, name: 'Practice Reasoning: Paragraph 2' },
  REASONING_3: { header: 'Practice Reasoning: Paragraph 3', func: getReasoning3, name: 'Practice Reasoning: Paragraph 3' }
};

const FEEDBACK_CONFIG = [
  {
    name: "Thesis",
    checkHeader: "Send Thesis Feedback", 
    scoreHeader: "Thesis Score", 
    commentsHeader: "Thesis Extra Teacher Comments", 
    timestampHeader: "Thesis Feedback Sent On"
  },
  {
    name: "Organization",
    checkHeader: "Send Organization Feedback", 
    scoreHeader: "Organization (Claim) Score", 
    commentsHeader: "Organization (Claim) Comments", 
    timestampHeader: "Organization Feedback Sent On"
  },
  {
    name: "Evidence",
    checkHeader: "Send Evidence Feedback", 
    scoreHeader: "Citing & integrating Evidence Score", 
    commentsHeader: "Citing & integrating Evidence Comments", 
    timestampHeader: "Evidence Feedback Sent On"
  },
  {
    name: "Analysis",
    checkHeader: "Send Analysis Feedback", 
    scoreHeader: "Analysis of Evidence Score", 
    commentsHeader: "Analysis of Evidence Comments", 
    timestampHeader: "Analysis Feedback Sent On"
  }
];

const ALLOWED_SHEET_NAMES = ["Ivers", "Cole", "Erickson"];
const ALL_SHEETS_OPTION = "-- All Sheets --";
const DOC_ID_HEADER = "Doc ID"; 
const START_ROW = 3;
const TAB_ID_ROW = 1;
const HEADER_ROW = 2;


// --- MENU CREATION ---

function createDataCollectionMenu() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu('Collect Student Work');

  menu.addItem('Collect All Completed Work', 'collectAll');
  menu.addSeparator();
  menu.addItem('Thesis Statement', 'collectThesis');

  const claimsMenu = ui.createMenu('Claims');
  claimsMenu.addItem('Claim/Topic Sentence 1', 'collectClaim1');
  claimsMenu.addItem('Claim/Topic Sentence 2', 'collectClaim2');
  claimsMenu.addItem('Claim/Topic Sentence 3', 'collectClaim3');
  menu.addSubMenu(claimsMenu);

  const evidenceMenu = ui.createMenu('Evidence');
  evidenceMenu.addItem('Evidence for Claim 1', 'collectEvidence1');
  evidenceMenu.addItem('Evidence for Claim 2', 'collectEvidence2');
  evidenceMenu.addItem('Evidence for Claim 3', 'collectEvidence3');
  menu.addSubMenu(evidenceMenu);

  const reasoningMenu = ui.createMenu('Paragraph Reasoning');
  reasoningMenu.addItem('Paragraph 1', 'collectReasoning1');
  reasoningMenu.addItem('Paragraph 2', 'collectReasoning2');
  reasoningMenu.addItem('Paragraph 3', 'collectReasoning3');
  menu.addSubMenu(reasoningMenu);

  return menu; 
}

function showPushFeedbackDialog() {
  showSheetSelector('PUSH_FEEDBACK'); 
}

function collectAll() { showSheetSelector('COLLECT_ALL'); }
function collectThesis() { showSheetSelector('THESIS'); }
function collectClaim1() { showSheetSelector('CLAIM_1'); }
function collectClaim2() { showSheetSelector('CLAIM_2'); }
function collectClaim3() { showSheetSelector('CLAIM_3'); }
function collectEvidence1() { showSheetSelector('EVIDENCE_1'); }
function collectEvidence2() { showSheetSelector('EVIDENCE_2'); }
function collectEvidence3() { showSheetSelector('EVIDENCE_3'); }
function collectReasoning1() { showSheetSelector('REASONING_1'); }
function collectReasoning2() { showSheetSelector('REASONING_2'); }
function collectReasoning3() { showSheetSelector('REASONING_3'); }


function showSheetSelector(taskKey) {
  const template = HtmlService.createTemplateFromFile('SheetSelector');
  template.taskKey = taskKey;
  const html = template.evaluate().setWidth(350).setHeight(180);
  SpreadsheetApp.getUi().showModalDialog(html, 'Select Class Sheet to Process');
}

function getAvailableSheetNames() {
  return [ALL_SHEETS_OPTION, ...ALLOWED_SHEET_NAMES];
}

function runCollectionFromDialog(sheetName, taskKey) {
  if (taskKey === 'PUSH_FEEDBACK') {
    handlePushFeedback(sheetName); 
    return;
  }
  
  let tasksToRun = []; 
  
  switch(taskKey) {
    case 'COLLECT_ALL':
      tasksToRun = ['THESIS', 'CLAIM_1', 'CLAIM_2', 'CLAIM_3', 'EVIDENCE_1_1', 'EVIDENCE_1_2', 'EVIDENCE_2_1', 'EVIDENCE_2_2', 'EVIDENCE_3_1', 'EVIDENCE_3_2', 'REASONING_1', 'REASONING_2', 'REASONING_3'];
      break;
    case 'THESIS':
      tasksToRun = ['THESIS'];
      break;
    case 'CLAIM_1':
      tasksToRun = ['CLAIM_1'];
      break;
    case 'CLAIM_2':
      tasksToRun = ['CLAIM_2'];
      break;
    case 'CLAIM_3':
      tasksToRun = ['CLAIM_3'];
      break;
    case 'EVIDENCE_1':
      tasksToRun = ['EVIDENCE_1_1', 'EVIDENCE_1_2'];
      break;
    case 'EVIDENCE_2':
      tasksToRun = ['EVIDENCE_2_1', 'EVIDENCE_2_2'];
      break;
    case 'EVIDENCE_3':
      tasksToRun = ['EVIDENCE_3_1', 'EVIDENCE_3_2'];
      break;
    case 'REASONING_1':
      tasksToRun = ['REASONING_1'];
      break;
    case 'REASONING_2':
      tasksToRun = ['REASONING_2'];
      break;
    case 'REASONING_3':
      tasksToRun = ['REASONING_3'];
      break;
    default:
      Logger.log(`Error: Unknown taskKey "${taskKey}" in runCollectionFromDialog.`);
      return;
  }

  if (sheetName === ALL_SHEETS_OPTION) {
    const ui = SpreadsheetApp.getUi();
    const taskNames = tasksToRun.map(key => TASKS_CONFIG[key]?.name).filter(Boolean).join(', ');
    
    ui.alert(`Starting collection for: ${taskNames} on ALL sheets. This may take a while...`);
    let totalCollected = 0;
    let totalErrors = 0;
    
    for (const name of ALLOWED_SHEET_NAMES) {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
      if (sheet) {
        const result = collectData(tasksToRun, sheet, false); 
        if (result) {
          totalCollected += result.collected;
          totalErrors += result.errors;
        }
      }
    }
    
    ui.alert(`Collection complete for ALL sheets.\n\nCollected ${totalCollected} pieces of data.\nEncountered ${totalErrors} errors.`);
    
  } else {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) {
      Logger.log(`Error: Failed to find sheet "${sheetName}" in runCollectionFromDialog.`);
      return;
    }
    collectData(tasksToRun, sheet, true);
  }
}


function handlePushFeedback(sheetName) {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (sheetName === ALL_SHEETS_OPTION) {
    ui.alert('Starting feedback push for ALL sheets. This may take a while...');
    let totalPushed = 0;
    let totalErrors = 0;

    for (const name of ALLOWED_SHEET_NAMES) {
      const sheet = ss.getSheetByName(name);
      if (sheet) {
        const result = processFeedbackForSheet(sheet, false);
        totalPushed += result.pushed;
        totalErrors += result.errors;
      }
    }
    ui.alert(`Feedback push complete for ALL sheets.\n\nProcessed ${totalPushed} feedback items.\nEncountered ${totalErrors} errors.`);
  } else {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      ui.alert(`Error: Could not find sheet named "${sheetName}".`);
      return;
    }
    processFeedbackForSheet(sheet, true);
  }
}

function processFeedbackForSheet(sheet, forceShowAlerts) {
  const sheetName = sheet.getName();
  Logger.log(`Starting feedback push for sheet: ${sheetName}`);

  if (forceShowAlerts) {
    const ui = SpreadsheetApp.getUi(); 
    ui.alert(`Starting to push feedback for sheet: ${sheetName}. This may take a while...`);
  }

  const { docIdCol, mappedConfig, errors: mapErrors } = createFeedbackColumnMapping(sheet);

  if (mapErrors.length > 0) {
    const message = `Error: Could not process sheet "${sheetName}".\n- ${mapErrors.join('\n- ')}`;
    if (forceShowAlerts) { 
      const ui = SpreadsheetApp.getUi();
      ui.alert(message); 
    }
    else { Logger.log(message); }
    return { pushed: 0, errors: mapErrors.length };
  }

  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  const numRows = values.length;
  if (numRows < START_ROW) {
    Logger.log(`Skipping sheet ${sheetName}: Not enough rows to process (needs at least ${START_ROW}).`);
    return { pushed: 0, errors: 0 };
  }
  const tabIdRowValues = values[TAB_ID_ROW - 1]; 

  let pushedCount = 0;
  let errorCount = 0;
  const now = new Date(); 

  for (let i = START_ROW - 1; i < numRows; i++) { 
    const docId = values[i][docIdCol - 1];
    const studentName = values[i][0] || `Row ${i + 1}`; 

    if (!docId || docId.trim() === "") {
      continue; 
    }

    let doc;
    try {
      doc = DocumentApp.openById(docId);
    } catch (e) {
      Logger.log(`Failed to open doc for ${studentName} (ID: ${docId}). Error: ${e} (Sheet: ${sheetName})`);
      sheet.getRange(i + 1, docIdCol).setComment(`Failed to open doc. Error: ${e.message}`);
      errorCount++;
      continue; 
    }

    for (const task of mappedConfig) {
      if (values[i].length < task.checkCol) continue; 
      
      const isChecked = values[i][task.checkCol - 1];
      const checkCell = sheet.getRange(i + 1, task.checkCol); 

      if (isChecked === true) {
        try {
          const score = values[i][task.scoreCol - 1];
          const comments = values[i][task.commentsCol - 1];
          const tabId = tabIdRowValues[task.checkCol - 1]; 
          
          if (!tabId || tabId.trim() === "") {
            throw new Error(`No Tab ID found in Row 1, Col ${task.checkCol} for task "${task.name}".`);
          }

          const tab = doc.getTab(tabId);
          if (!tab) {
            throw new Error(`Could not find a tab with ID "${tabId}" for task "${task.name}".`);
          }

          const body = tab.asDocumentTab().getBody();
          pushFeedbackToTab(body, score, comments);

          checkCell.setValue(false);
          checkCell.clearComment();
          
          if (task.timestampCol) {
            const timestampCell = sheet.getRange(i + 1, task.timestampCol);
            timestampCell.setValue(now); 
          }

          pushedCount++;
          Logger.log(`Successfully pushed ${task.name} feedback for ${studentName} (Sheet: ${sheetName})`);

        } catch (e) {
          Logger.log(`Error pushing ${task.name} feedback for ${studentName}. Error: ${e.message} (Sheet: ${sheetName})`);
          checkCell.setComment(`Error: ${e.message}`);
          errorCount++;
        }
      }
    } 
  }

  SpreadsheetApp.flush(); 

  const finishMessage = `Feedback push complete for sheet "${sheetName}".\n\nProcessed ${pushedCount} feedback items.\nEncountered ${errorCount} errors (see logs and cell comments for details).`;

  if (forceShowAlerts) {
    const ui = SpreadsheetApp.getUi();
    ui.alert(finishMessage);
  } else {
    Logger.log(finishMessage);
  }

  return { pushed: pushedCount, errors: errorCount };
}


function createFeedbackColumnMapping(sheet) {
  if (sheet.getLastRow() < HEADER_ROW) {
    return { docIdCol: null, mappedConfig: [], errors: [`Header row ${HEADER_ROW} not found.`] };
  }

  const headers = sheet.getRange(HEADER_ROW, 1, 1, sheet.getLastColumn()).getValues()[0];
  const errors = [];
  const mappedConfig = [];
  
  const headerMap = {};
  for (let i = 0; i < headers.length; i++) {
    if (headers[i]) {
      headerMap[headers[i]] = i + 1; 
    }
  }

  const docIdCol = headerMap[DOC_ID_HEADER];
  if (!docIdCol) {
    errors.push(`Could not find header "${DOC_ID_HEADER}" in Row ${HEADER_ROW}.`);
  }

  for (const config of FEEDBACK_CONFIG) {
    const checkCol = headerMap[config.checkHeader];
    const scoreCol = headerMap[config.scoreHeader];
    const commentsCol = headerMap[config.commentsHeader];
    const timestampCol = headerMap[config.timestampHeader] || null;

    if (checkCol && scoreCol && commentsCol) {
      mappedConfig.push({
        name: config.name,
        checkCol: checkCol,
        scoreCol: scoreCol,
        commentsCol: commentsCol,
        timestampCol: timestampCol 
      });
    } else {
      if (!checkCol) errors.push(`Missing feedback header: "${config.checkHeader}"`);
      if (!scoreCol) errors.push(`Missing feedback header: "${config.scoreHeader}"`);
      if (!commentsCol) errors.push(`Missing feedback header: "${config.commentsHeader}"`);
    }
  }

  if (mappedConfig.length === 0 && errors.length === 0) {
    errors.push("No feedback columns found. Check FEEDBACK_CONFIG headers in the script.");
  }

  return { docIdCol, mappedConfig, errors };
}

function pushFeedbackToTab(body, score, comments) {
  const tables = body.getTables();
  if (tables.length === 0) {
    throw new Error("No tables found on this tab.");
  }

  const feedbackTable = tables[tables.length - 1];

  if (feedbackTable.getNumRows() !== 3) {
    throw new Error(`The last table has ${feedbackTable.getNumRows()} rows, but expected 3.`);
  }
  if (feedbackTable.getRow(1).getNumCells() < 2 || feedbackTable.getRow(2).getNumCells() < 2) {
    throw new Error("The last table's feedback rows (2 and 3) must have at least 2 columns.");
  }
  
  const scoreLabel = feedbackTable.getCell(1, 0).getText().trim(); 
  const commentsLabel = feedbackTable.getCell(2, 0).getText().trim(); 
  
  if (scoreLabel !== "Score" || commentsLabel !== "Comments") {
     throw new Error(`The last table's labels in (Row 2, Col A) and (Row 3, Col A) were "${scoreLabel}" and "${commentsLabel}". Expected "Score" and "Comments".`);
  }

  const scoreCell = feedbackTable.getCell(1, 1);
  const commentsCell = feedbackTable.getCell(2, 1);

  scoreCell.setText(String(score || ""));
  commentsCell.setText(String(comments || ""));
}


function createColumnMapping(sheet) {
  if (sheet.getLastRow() < HEADER_ROW) {
    return { columnMap: {}, docIdCol: null, errors: [`Header row ${HEADER_ROW} not found.`] };
  }
  
  const headers = sheet.getRange(HEADER_ROW, 1, 1, sheet.getLastColumn()).getValues()[0];
  const columnMap = {}; 
  let docIdCol = null;
  let errors = [];
  
  const headersToFind = {};
  headersToFind[DOC_ID_HEADER] = 'docIdCol'; 
  for (const key in TASKS_CONFIG) {
    const headerName = TASKS_CONFIG[key].header;
    headersToFind[headerName] = key; 
  }

  for (let i = 0; i < headers.length; i++) {
    const headerText = headers[i];
    if (headersToFind[headerText]) {
      const key = headersToFind[headerText];
      if (key === 'docIdCol') {
        docIdCol = i + 1; 
      } else {
        columnMap[key] = i + 1; 
      }
      delete headersToFind[headerText]; 
    }
  }

  for (const headerName in headersToFind) {
    if (headersToFind[headerName] === 'docIdCol') {
      errors.push(`Could not find header "${DOC_ID_HEADER}" in Row ${HEADER_ROW}.`);
    } else {
      Logger.log(`Info: Task header "${headerName}" not found in Row ${HEADER_ROW}. This task will be skipped.`);
    }
  }
  
  if (!docIdCol && !errors.length) {
       errors.push(`Could not find header "${DOC_ID_HEADER}" in Row ${HEADER_ROW}.`);
  }

  return { columnMap, docIdCol, errors };
}


function collectData(taskKeys, sheetObject = null, forceShowAlerts = false) {
  const sheet = sheetObject ? sheetObject : SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const activeSheetName = sheet.getName();

  if (!ALLOWED_SHEET_NAMES.includes(activeSheetName)) {
    const message = `Error: This script can only be run on one of the following sheets: ${ALLOWED_SHEET_NAMES.join(', ')}.`;
    if (forceShowAlerts) {
      const ui = SpreadsheetApp.getUi(); 
      ui.alert(message);
    } else {
      Logger.log(`${message} (Skipping sheet: ${activeSheetName})`);
    }
    return;
  }

  const { columnMap, docIdCol, errors: mapErrors } = createColumnMapping(sheet);

  if (mapErrors.length > 0 || !docIdCol) { 
    const message = `Error: Could not process sheet "${activeSheetName}".\n- ${mapErrors.join('\n- ')}`;
    if (forceShowAlerts) { 
      const ui = SpreadsheetApp.getUi(); 
      ui.alert(message); 
    } 
    else { Logger.log(message); }
    return;
  }

  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  const numRows = values.length;
  
  if (numRows < START_ROW) {
    Logger.log(`Skipping sheet ${activeSheetName}: Not enough rows to process (needs at least ${START_ROW}).`);
    return { collected: 0, errors: 0 };
  }

  const tasksToRun = taskKeys.map(key => {
    const taskConfig = TASKS_CONFIG[key];
    const colIndex = columnMap[key]; 
    if (taskConfig && colIndex) {
      return {
        ...taskConfig, 
        col: colIndex  
      };
    }
    if (!colIndex) {
      Logger.log(`Skipping task "${key}" on sheet ${activeSheetName} - its column was not found in the map.`);
    }
    return null;
  }).filter(Boolean);


  if (tasksToRun.length === 0) {
    const message = `Error: No valid tasks to run were found for sheet "${activeSheetName}". Check headers.`;
    if (forceShowAlerts) {
      const ui = SpreadsheetApp.getUi();
      ui.alert(message);
    } else {
      Logger.log(`${message}`);
    }
    return;
  }

  const taskNames = tasksToRun.map(t => t.name).join(', ');
  const startMessage = `Starting collection for: ${taskNames}. This may take a while... (Sheet: ${activeSheetName})`;
  
  if (forceShowAlerts) {
    const ui = SpreadsheetApp.getUi(); 
    ui.alert(startMessage); 
  } else {
    Logger.log(startMessage); 
  }

  let collectedCount = 0;
  let errorCount = 0;
  const tabIdRowValues = values[TAB_ID_ROW - 1]; 

  for (let i = START_ROW - 1; i < numRows; i++) {
    const docId = values[i][docIdCol - 1];
    const studentName = values[i][0] || `Row ${i + 1}`;

    if (!docId || docId.trim() === "") {
      continue;
    }

    let doc;
    try {
      doc = DocumentApp.openById(docId); 
    } catch (e) {
      Logger.log(`Failed to open doc for ${studentName} (ID: ${docId}). Error: ${e} (Sheet: ${activeSheetName})`);
      sheet.getRange(i + 1, docIdCol).setComment(`Failed to open doc. Error: ${e.message}`);
      errorCount++;
      continue;
    }

    for (const task of tasksToRun) {
      try {
        const tabId = tabIdRowValues[task.col - 1]; 
        if (!tabId || tabId.trim() === "") {
          throw new Error(`No Tab ID found in Row 1, Column ${task.col} for task "${task.name}".`);
        }

        const tab = doc.getTab(tabId); 
        if (!tab) {
          throw new Error(`Could not find a tab with ID "${tabId}" for task "${task.name}".`);
        }

        const documentTab = tab.asDocumentTab(); 
        const body = documentTab.getBody(); 

        const content = task.func(body); 
        
        if (content !== null && content !== undefined && content.trim() !== "") {
          sheet.getRange(i + 1, task.col).setValue(content);
          sheet.getRange(i + 1, task.col).clearComment(); 
          collectedCount++;
        }
      } catch (e) {
        Logger.log(`Error processing task "${task.name}" for ${studentName}. Error: ${e.message} (Sheet: ${activeSheetName})`);
        sheet.getRange(i + 1, task.col).setComment(`Error: ${e.message}`);
        errorCount++;
      }
    }
  }
  
  SpreadsheetApp.flush();
  
  const finishMessage = `Collection complete for: ${taskNames} on sheet "${activeSheetName}".\n\nCollected ${collectedCount} pieces of data.\nEncountered ${errorCount} errors (see logs and cell comments for details).`;
  
  if (forceShowAlerts) {
    const ui = SpreadsheetApp.getUi(); 
    ui.alert(finishMessage); 
  } else {
    Logger.log(finishMessage); 
  }

  return {
    collected: collectedCount,
    errors: errorCount
  };
}

// --- HELPER: NORMALIZE TEXT ---
/**
 * REVISED: Replaces all whitespace, converts to lowercase, and removes ALL non-alphanumeric chars.
 * This ensures "Claim / Topic Sentence 1" matches "Claim Topic Sentence 1"
 */
function normalizeText(text) {
  if (text === null || text === undefined) {
    return "";
  }
  return text
    .toString()
    .toLowerCase()
    .replace(/[\u200B-\u200D\uFEFF]/g, '') 
    .replace(/[^a-z0-9\s]/g, '') // Remove punctuation (colons, slashes, etc.)
    .replace(/\s+/g, ' ') 
    .trim();             
}

// --- HELPER: LOGGING FOR DEBUGGING ---
function logTableHeaders(body, r, c) {
  const tables = body.getTables();
  let foundHeaders = [];
  let count = 0;
  for (const table of tables) {
    if (count >= 5) break; // Check first 5 tables only
    if (table.getNumRows() > r && table.getRow(r).getNumCells() > c) {
      foundHeaders.push(`Table ${count+1}: "${table.getCell(r, c).getText().trim()}"`);
    }
    count++;
  }
  return foundHeaders.join(', ');
}


// --- HELPER: FIND A SPECIFIC TABLE ---
// UPDATED: Now accepts minRows to skip "notes" tables that are only 1 row high.
function findTableByText(body, searchText, r, c, minRows = 1) {
  const searchFor = normalizeText(searchText);
  const tables = body.getTables();

  for (const table of tables) {
    // 1. Check if table has enough rows to be the "Answer" table (avoids the 1-row notes box)
    if (table.getNumRows() < minRows) {
      continue; 
    }

    // 2. Check if the cell at (r,c) exists
    if (table.getNumRows() > r && table.getRow(r).getNumCells() > c) {
      const cell = table.getCell(r, c);
      const rawCellText = cell.getText();
      const cellText = normalizeText(rawCellText);
      
      // 3. Check for match
      if (cellText.includes(searchFor)) {
        return table;
      }
    }
  }
  return null; 
}

// --- HELPER: GET TEXT FROM CELL ---
function getTextFromCell(cell, debugName = "Cell") {
  if (!cell) {
    return "";
  }
  let texts = [];
  try {
    const numChildren = cell.getNumChildren();

    for (let i = 0; i < numChildren; i++) {
      const child = cell.getChild(i);
      const childType = child.getType();
      
      if (childType == DocumentApp.ElementType.PARAGRAPH) {
        const paragraph = child.asParagraph();
        const paraText = paragraph.getText();
        if (paraText.trim() !== "") { 
          texts.push(paraText);
        }
      } else if (childType == DocumentApp.ElementType.TABLE) {
          const nestedTable = child.asTable();
          const numRows = nestedTable.getNumRows();
          for (let r = 0; r < numRows; r++) {
            const row = nestedTable.getRow(r);
            const numCells = row.getNumCells();
            for (let c = 0; c < numCells; c++) {
              const nestedCellText = getTextFromCell(row.getCell(c), `${debugName}-Nested`);
              if (nestedCellText.trim() !== "") {
                texts.push(nestedCellText);
              }
            }
          }
      }
    }
    
    return texts.join('\n\n'); 

  } catch (e) {
    Logger.log(`Error in getTextFromCell for ${debugName}: ${e}`);
    return texts.join('\n\n'); 
  }
}

// --- DATA PULL FUNCTIONS (MODIFIED WITH MIN ROWS CHECK) ---

function getThesis(body) {
  // Use "thesis statement" (found in screenshot)
  // CRITICAL: Force minRows = 2 to skip the "My notes on thesis development" box (which is 1 row)
  const table = findTableByText(body, "thesis statement", 0, 0, 2);
  
  if (!table) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`getThesis FAILURE: Could not find 2+ row table with 'thesis statement' in cell(0,0). Found headers: [${headers}]`);
    return null;
  }

  // We already checked minRows=2, so we know Row 1 exists.
  if (table.getRow(1).getNumCells() > 0) {
    const cell = table.getCell(1, 0); 
    return getTextFromCell(cell, "Thesis");
  } 
  return null;
}

function getClaim1(body) {
  // Using minRows=2 to ensure we don't grab a label or instruction box by mistake
  const table = findTableByText(body, "Claim/Topic Sentence 1", 0, 0, 2);
  
  if (!table) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`getClaim1 FAILURE: Could not find 2+ row table with 'Claim/Topic Sentence 1' in cell(0,0). Found headers: [${headers}]`);
    return null;
  }

  if (table.getRow(1).getNumCells() > 0) {
    const cell = table.getCell(1, 0); 
    return getTextFromCell(cell, "Claim 1");
  } 
  return null;
}

function getClaim2(body) {
  const table = findTableByText(body, "Claim/Topic Sentence 1", 0, 0, 2);
  if (!table) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`getClaim2 FAILURE: Could not find 2+ row table with 'Claim/Topic Sentence 1'. Found headers: [${headers}]`);
    return null;
  }
  if (table.getRow(1).getNumCells() > 0) {
    const cell = table.getCell(3, 0); 
    return getTextFromCell(cell, "Claim 2");
  }
  return null;
}

function getClaim3(body) {
  const table = findTableByText(body, "Claim/Topic Sentence 1", 0, 0, 2);
  if (!table) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`getClaim3 FAILURE: Could not find 2+ row table with 'Claim/Topic Sentence 1'. Found headers: [${headers}]`);
    return null;
  }
  if (table.getRow(1).getNumCells() > 0) {
    const cell = table.getCell(5, 0); 
    return getTextFromCell(cell, "Claim 3");
  }
  return null;
}

function getEvidence1_1(body) {
  const table = findTableByText(body, "evidence", 0, 0, 2); 
  if (!table) {
    Logger.log(`getEvidence1_1 FAILURE: Could not find 2+ row table with 'evidence 1' in cell(0,0).`);
    return null;
  }
  if (table.getRow(1).getNumCells() > 0) {
    const cell = table.getCell(1, 0); 
    return getTextFromCell(cell, "Evidence 1.1");
  }
  return null;
}

function getEvidence1_2(body) {
  const table = findTableByText(body, "evidence", 0, 0, 2); 
  if (!table) {
    Logger.log(`getEvidence1_2 FAILURE: Could not find 2+ row table with 'evidence 2' in cell(0,0).`);
    return null;
  }
  if (table.getRow(1).getNumCells() > 0) {
    const cell = table.getCell(1, 1); 
    return getTextFromCell(cell, "Evidence 1.2");
  }
  return null;
}

function getEvidence2_1(body) {
  const table = findTableByText(body, "evidence", 0, 1, 2); 
  if (!table) {
    Logger.log(`getEvidence2_1 FAILURE: Could not find 2+ row table with 'evidence 1' in cell(0,1).`);
    return null;
  }
  if (table.getRow(1).getNumCells() > 1) {
    const cell = table.getCell(3, 0); 
    return getTextFromCell(cell, "Evidence 2.1");
  }
  return null;
}

function getEvidence2_2(body) {
  const table = findTableByText(body, "evidence", 0, 1, 2); 
  if (!table) {
    Logger.log(`getEvidence2_2 FAILURE: Could not find 2+ row table with 'evidence 2' in cell(0,1).`);
    return null;
  }
  if (table.getRow(1).getNumCells() > 1) {
    const cell = table.getCell(3, 1); 
    return getTextFromCell(cell, "Evidence 2.2");
  }
  return null;
}

function getEvidence3_1(body) {
  const table = findTableByText(body, "evidence 1", 0, 2, 2); 
  if (!table) {
     Logger.log(`getEvidence3_1 FAILURE: Could not find 2+ row table with 'evidence 1' in cell(0,2).`);
     return null;
  }
  if (table.getRow(1).getNumCells() > 2) {
    const cell = table.getCell(5, 0); 
    return getTextFromCell(cell, "Evidence 3.1");
  }
  return null;
}

function getEvidence3_2(body) {
  const table = findTableByText(body, "evidence 2", 0, 2, 2); 
  if (!table) {
     Logger.log(`getEvidence3_2 FAILURE: Could not find 2+ row table with 'evidence 2' in cell(0,2).`);
     return null;
  }
  if (table.getRow(1).getNumCells() > 2) {
    const cell = table.getCell(5, 1); 
    return getTextFromCell(cell, "Evidence 3.2");
  }
  return null;
}

function getReasoning1(body) {
  const table = findTableByText(body, "Practice reasoning", 0, 0, 2);
  if (!table) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`getReasoning1 FAILURE: Could not find 2+ row table with 'Practice reasoning'. Found headers: [${headers}]`);
    return null;
  }
  // CHANGED: Use column 1 (right side)
  if (table.getRow(1).getNumCells() > 1) {
    const cell = table.getCell(1, 3); 
    return getTextFromCell(cell, "Reasoning 1");
  }
  return null;
}

function getReasoning2(body) {
  // Try finding via "paragraph 2" first (specific)
  let table = findTableByText(body, "Practice reasoning", 0, 0, 2);
  
  if (!table) {
     const headers = logTableHeaders(body, 0, 0);
     Logger.log(`getReasoning2 FAILURE: Could not find 2+ row table with 'Practice reasoning'. Found headers: [${headers}]`);
     return null;
  }
  // CHANGED: Use column 1 (right side)
  if (table.getRow(1).getNumCells() > 1) {
    const cell = table.getCell(3, 3); 
    return getTextFromCell(cell, "Reasoning 2");
  }
  return null;
}

function getReasoning3(body) {
  const table = findTableByText(body, "Practice reasoning", 0, 0, 2);
  if (!table) {
     const headers = logTableHeaders(body, 0, 0);
     Logger.log(`getReasoning3 FAILURE: Could not find 2+ row table with 'Practice reasoning'. Found headers: [${headers}]`);
     return null;
  }
  // CHANGED: Use column 1 (right side)
  if (table.getRow(1).getNumCells() > 1) {
    const cell = table.getCell(5, 3); 
    return getTextFromCell(cell, "Reasoning 3");
  }
  return null;
}
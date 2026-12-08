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
    docLabel: "Draft of my thesis statement",
    checkHeader: "Send Thesis Feedback", 
    scoreHeader: "Thesis Score", 
    commentsHeader: "Thesis Extra Teacher Comments", 
    timestampHeader: "Thesis Feedback Sent On"
  },
  {
    name: "Organization",
    docLabel: "Claim/Topic Sentence 1",
    checkHeader: "Send Organization Feedback", 
    scoreHeader: "Organization (Claim) Score", 
    commentsHeader: "Organization (Claim) Comments", 
    timestampHeader: "Organization Feedback Sent On"
  },
  {
    name: "Evidence",
    docLabel: "1st Piece of Evidence to support Claim 1",
    checkHeader: "Send Evidence Feedback", 
    scoreHeader: "Citing & integrating Evidence Score", 
    commentsHeader: "Citing & integrating Evidence Comments", 
    timestampHeader: "Evidence Feedback Sent On"
  },
  {
    name: "Analysis",
    docLabel: "Practice reasoning: Paragraph 1",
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
  const sharedDocs = findSharedDocIds(values, docIdCol);

  for (let i = START_ROW - 1; i < numRows; i++) { 
    const docId = values[i][docIdCol - 1];
    const studentName = values[i][0] || `Row ${i + 1}`; 

    if (!docId || docId.trim() === "") {
      continue; 
    }

    // Never push one student's scores into a doc that another student's row also points at.
    if (flagSharedDoc(sheet, i + 1, docIdCol, docId, studentName, sharedDocs)) {
      errorCount++;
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
    sheet.getRange(i + 1, docIdCol).clearComment(); // the doc opened and isn't shared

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

          // A modified worksheet may not have the standard tab: then use the
          // tab that holds this section's label.
          let tab = doc.getTab(tabId);
          if (!tab && task.docLabel) {
            tab = allDocumentTabs(doc).find(t => findAnswerCell(t.asDocumentTab().getBody(), task.docLabel)) || null;
          }
          if (!tab) {
            throw new Error(`Could not find a tab with ID "${tabId}" (or one containing "${task.docLabel}") for task "${task.name}".`);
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
        docLabel: config.docLabel,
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

  const sharedDocs = findSharedDocIds(values, docIdCol);

  for (let i = START_ROW - 1; i < numRows; i++) {
    const docId = values[i][docIdCol - 1];
    const studentName = values[i][0] || `Row ${i + 1}`;

    if (!docId || docId.trim() === "") {
      continue;
    }

    if (flagSharedDoc(sheet, i + 1, docIdCol, docId, studentName, sharedDocs)) {
      errorCount++;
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
    sheet.getRange(i + 1, docIdCol).clearComment(); // the doc opened and isn't shared

    for (const task of tasksToRun) {
      try {
        const tabId = tabIdRowValues[task.col - 1]; 
        if (!tabId || tabId.trim() === "") {
          throw new Error(`No Tab ID found in Row 1, Column ${task.col} for task "${task.name}".`);
        }

        // Look on the expected tab first, then on every other tab, so a
        // modified version of the worksheet (different tabs) still works.
        const content = readTaskFromDoc(doc, tabId, task);
        if (content === null) {
          const msg = `Couldn't find "${task.name}" in this student's doc (checked every tab).`;
          Logger.log(`${studentName}: ${msg} (Sheet: ${activeSheetName})`);
          sheet.getRange(i + 1, task.col).setComment(msg);
        }

        // null = the label wasn't found in this doc: leave the cell alone.
        // "" = the student's answer is blank: write it, so text collected
        // earlier (for example from a wrong Doc ID) doesn't stay behind.
        if (content !== null && content !== undefined) {
          sheet.getRange(i + 1, task.col).setValue(content);
          sheet.getRange(i + 1, task.col).clearComment();
          if (content.trim() !== "") collectedCount++;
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

// --- HELPER: READ ONE TASK FROM A DOC ---
/** Every tab in the doc, including nested child tabs. */
function allDocumentTabs(doc) {
  const out = [];
  const walk = tabs => tabs.forEach(t => { out.push(t); walk(t.getChildTabs()); });
  walk(doc.getTabs());
  return out;
}

/**
 * Runs task.func on the tab named in Row 1 of the class sheet, and if that tab
 * is missing or doesn't hold the task's label, on each other tab in turn.
 * Returns the answer text ("" if blank) or null when no tab has the label.
 */
function readTaskFromDoc(doc, tabId, task) {
  const expected = tabId ? doc.getTab(tabId) : null;
  if (expected) {
    const content = task.func(expected.asDocumentTab().getBody());
    if (content !== null && content !== undefined) return content;
  }
  for (const tab of allDocumentTabs(doc)) {
    if (expected && tab.getId() === expected.getId()) continue;
    const content = task.func(tab.asDocumentTab().getBody());
    if (content !== null && content !== undefined) return content;
  }
  return null;
}

// --- HELPER: DOC IDS LINKED TO MORE THAN ONE STUDENT ---
/**
 * Returns { docId: [names...] } for every Doc ID that is on more than one
 * student's row. A shared ID means at least one of those students has someone
 * else's doc, so collecting would copy the wrong student's work and pushing
 * feedback would write into the wrong student's doc.
 *
 * Reads "All Students" (every teacher's students, one row each, which the class
 * sheets are built from); falls back to the class sheet's own rows without it.
 */
function findSharedDocIds(values, docIdCol) {
  const byId = {};
  const add = (id, name) => {
    const key = (id || '').toString().trim();
    if (!key) return;
    (byId[key] = byId[key] || []).push((name || '').toString().trim() || '(unnamed row)');
  };

  const all = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("All Students");
  if (all && all.getLastRow() > 1) {
    // A = First, B = Last, G = Doc ID.
    const rows = all.getRange(2, 1, all.getLastRow() - 1, 7).getValues();
    rows.forEach(r => add(r[6], `${r[0]} ${r[1]}`.trim()));
  } else {
    for (let i = START_ROW - 1; i < values.length; i++) {
      add(values[i][docIdCol - 1], values[i][0]);
    }
  }

  const shared = {};
  for (const id in byId) {
    if (byId[id].length > 1) shared[id] = byId[id];
  }
  return shared;
}

/** Flags a row whose Doc ID is shared. Returns true when the row must be skipped. */
function flagSharedDoc(sheet, row, docIdCol, docId, studentName, sharedDocs) {
  const names = sharedDocs[(docId || '').toString().trim()];
  if (!names) return false;
  const msg = `Skipped: this Doc ID is on more than one student's row (${names.join(', ')}), so at least one of them has the wrong doc. Fix the Doc ID in "All Students" (column G), then collect again.`;
  Logger.log(`${studentName} (Sheet: ${sheet.getName()}): ${msg}`);
  sheet.getRange(row, docIdCol).setComment(msg);
  return true;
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
// Reads every paragraph AND list item in a cell (bulleted or numbered lines
// are LIST_ITEMs, not PARAGRAPHs, and used to be dropped), plus nested tables.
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

      if (childType == DocumentApp.ElementType.TABLE) {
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
      } else if (typeof child.getText === 'function') {
        // PARAGRAPH, LIST_ITEM and any other text-bearing element.
        const text = child.getText();
        if (text.trim() !== "") {
          texts.push(text);
        }
      }
    }

    return texts.join('\n\n');

  } catch (e) {
    Logger.log(`Error in getTextFromCell for ${debugName}: ${e}`);
    return texts.join('\n\n');
  }
}

// --- HELPER: FIND THE ANSWER CELL UNDER A LABEL ---
/**
 * Finds the cell whose text STARTS WITH `label` (compared with normalizeText),
 * and returns the cell directly below it, where the student writes.
 *
 * Cells are found by their label, not by a fixed row/column number, so a
 * student who adds a row, or a template whose rows move, still lines up.
 *
 * @param {Body} body
 * @param {string} label  e.g. "Claim/Topic Sentence 2"
 * @param {string} answerCol  'same' = the cell under the label (same column);
 *                            'last' = the last cell of the row below (used where
 *                            the label row is one merged cell and the writing
 *                            space is the right-hand column).
 * @return {TableCell|null}
 */
function findAnswerCell(body, label, answerCol = 'same') {
  const searchFor = normalizeText(label);
  const tables = body.getTables();

  for (const table of tables) {
    const numRows = table.getNumRows();
    for (let r = 0; r < numRows - 1; r++) {
      const row = table.getRow(r);
      const numCells = row.getNumCells();
      for (let c = 0; c < numCells; c++) {
        const cellText = normalizeText(row.getCell(c).getText());
        if (!cellText.startsWith(searchFor)) continue;

        const answerRow = table.getRow(r + 1);
        const answerCells = answerRow.getNumCells();
        if (answerCol === 'last') {
          return answerRow.getCell(answerCells - 1);
        }
        return c < answerCells ? answerRow.getCell(c) : null;
      }
    }
  }
  return null;
}

/**
 * Reads the student's answer under `label`.
 * Returns null when the label isn't in the doc (so the sheet is left alone),
 * or the answer text, which may be "" when the student left it blank.
 */
function getAnswer(body, label, debugName, answerCol = 'same') {
  const cell = findAnswerCell(body, label, answerCol);
  if (!cell) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`${debugName} FAILURE: Could not find a table cell starting with '${label}'. Found headers: [${headers}]`);
    return null;
  }
  return getTextFromCell(cell, debugName);
}

// --- DATA PULL FUNCTIONS ---
// Labels as they appear in the worksheet template's tables.

function getThesis(body) {
  // Step 1 tab: "Draft of my thesis statement: ..." with the draft in the row below.
  if (findAnswerCell(body, "Draft of my thesis statement")) {
    return getAnswer(body, "Draft of my thesis statement", "Thesis");
  }
  // Older worksheet wording: a 2+ row table whose first cell mentions "thesis statement".
  const table = findTableByText(body, "thesis statement", 0, 0, 2);
  if (!table) {
    const headers = logTableHeaders(body, 0, 0);
    Logger.log(`Thesis FAILURE: Could not find the thesis table. Found headers: [${headers}]`);
    return null;
  }
  return getTextFromCell(table.getCell(1, 0), "Thesis");
}

function getClaim1(body) { return getAnswer(body, "Claim/Topic Sentence 1", "Claim 1"); }
function getClaim2(body) { return getAnswer(body, "Claim/Topic Sentence 2", "Claim 2"); }
function getClaim3(body) { return getAnswer(body, "Claim/Topic Sentence 3", "Claim 3"); }

// Step 3 tab: a 6x2 table, "1st/2nd Piece of Evidence to support Claim N" with
// the evidence in the cell below each label.
function getEvidence1_1(body) { return getAnswer(body, "1st Piece of Evidence to support Claim 1", "Evidence 1.1"); }
function getEvidence1_2(body) { return getAnswer(body, "2nd Piece of Evidence to support Claim 1", "Evidence 1.2"); }
function getEvidence2_1(body) { return getAnswer(body, "1st Piece of Evidence to support Claim 2", "Evidence 2.1"); }
function getEvidence2_2(body) { return getAnswer(body, "2nd Piece of Evidence to support Claim 2", "Evidence 2.2"); }
function getEvidence3_1(body) { return getAnswer(body, "1st Piece of Evidence to support Claim 3", "Evidence 3.1"); }
function getEvidence3_2(body) { return getAnswer(body, "2nd Piece of Evidence to support Claim 3", "Evidence 3.2"); }

// Step 4 tab: "Practice reasoning: Paragraph N" is one merged cell; the row
// below has the Body Paragraph Checklist on the left and the student's
// paragraph in the right-hand (last) cell.
function getReasoning1(body) { return getAnswer(body, "Practice reasoning: Paragraph 1", "Reasoning 1", 'last'); }
function getReasoning2(body) { return getAnswer(body, "Practice reasoning: Paragraph 2", "Reasoning 2", 'last'); }
function getReasoning3(body) { return getAnswer(body, "Practice reasoning: Paragraph 3", "Reasoning 3", 'last'); }

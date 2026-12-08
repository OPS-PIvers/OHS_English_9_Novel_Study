// Run: node tests/collect.test.js
// Loads Code.gs into a VM with Apps Script stand-ins, builds each worksheet tab
// from tests/worksheet-template.json (the tables of the real worksheet, labels
// only), types a unique answer into every blank cell, and checks that each
// column of the class sheet reads the answer under its own label.
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const ElementType = { PARAGRAPH: 'PARAGRAPH', LIST_ITEM: 'LIST_ITEM', TABLE: 'TABLE' };

function textEl(type, text) {
  return { getType: () => type, getText: () => text };
}
function makeCell(paras) {
  return {
    getNumChildren: () => paras.length,
    getChild: i => paras[i],
    getText: () => paras.map(p => p.getText()).join('\n'),
  };
}
function makeTable(rows) {
  const cells = rows.map(r => r.map(makeCell));
  return {
    getType: () => ElementType.TABLE,
    getNumRows: () => cells.length,
    getRow: r => ({ getNumCells: () => cells[r].length, getCell: c => cells[r][c] }),
    getCell: (r, c) => cells[r][c],
  };
}
function makeBody(tables) {
  return { getTables: () => tables };
}

const ctx = {
  Logger: { log: () => {} },
  DocumentApp: { ElementType },
  SpreadsheetApp: {},
  console,
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), ctx);

const fixture = JSON.parse(fs.readFileSync(path.join(__dirname, 'worksheet-template.json'), 'utf8'));

// Fill every blank cell with "ANSWER t<table> r<row> c<col>".
function bodyFor(tabId, edit) {
  const tables = fixture[tabId].tables.map((rows, t) =>
    rows.map((row, r) => row.map((text, c) => {
      let paras = text ? [textEl(ElementType.PARAGRAPH, text)] : [textEl(ElementType.PARAGRAPH, `ANSWER t${t} r${r} c${c}`)];
      if (edit) paras = edit(t, r, c, paras) || paras;
      return paras;
    })));
  return makeBody(tables.map(makeTable));
}

let failures = 0;
function check(name, fn) {
  try { fn(); console.log('ok  ', name); }
  catch (e) { failures++; console.log('FAIL', name, '\n     ', e.message); }
}

const THESIS = 't.id490mw17zo6', CLAIMS = 't.1z0pvrtj08t6', EVIDENCE = 't.k9hvsy13wjmg', REASONING = 't.yubbjemo5cfm';

const expected = {
  getThesis: [THESIS, 'ANSWER t2 r1 c0'],
  getClaim1: [CLAIMS, 'ANSWER t0 r1 c0'],
  getClaim2: [CLAIMS, 'ANSWER t0 r3 c0'],
  getClaim3: [CLAIMS, 'ANSWER t0 r5 c0'],
  getEvidence1_1: [EVIDENCE, 'ANSWER t1 r1 c0'],
  getEvidence1_2: [EVIDENCE, 'ANSWER t1 r1 c1'],
  getEvidence2_1: [EVIDENCE, 'ANSWER t1 r3 c0'],
  getEvidence2_2: [EVIDENCE, 'ANSWER t1 r3 c1'],
  getEvidence3_1: [EVIDENCE, 'ANSWER t1 r5 c0'],
  getEvidence3_2: [EVIDENCE, 'ANSWER t1 r5 c1'],
  getReasoning1: [REASONING, 'ANSWER t1 r1 c3'],
  getReasoning2: [REASONING, 'ANSWER t1 r3 c3'],
  getReasoning3: [REASONING, 'ANSWER t1 r5 c3'],
};

for (const fn in expected) {
  const [tab, want] = expected[fn];
  check(`${fn} reads the cell under its own label`, () => {
    assert.strictEqual(ctx[fn](bodyFor(tab)), want);
  });
}

check('a student\'s extra row above the claims does not shift them', () => {
  const tables = fixture[CLAIMS].tables.map(rows => rows.map(r => r.slice()));
  tables[0].splice(1, 0, ['my notes']);
  const body = makeBody(tables.map((rows, t) => makeTable(rows.map((row, r) =>
    row.map((text, c) => [textEl(ElementType.PARAGRAPH, text || `ANSWER t${t} r${r} c${c}`)])))));
  assert.strictEqual(ctx.getClaim2(body), 'ANSWER t0 r4 c0');
});

check('bulleted lines in an answer are kept', () => {
  const body = bodyFor(EVIDENCE, (t, r, c) => (t === 1 && r === 1 && c === 0)
    ? [textEl(ElementType.PARAGRAPH, 'Quote one'), textEl(ElementType.LIST_ITEM, 'page 12')]
    : null);
  assert.strictEqual(ctx.getEvidence1_1(body), 'Quote one\n\npage 12');
});

check('a blank answer reads as "" (so stale text is cleared), not null', () => {
  const body = bodyFor(CLAIMS, (t, r, c) => (t === 0 && r === 3) ? [textEl(ElementType.PARAGRAPH, '  ')] : null);
  assert.strictEqual(ctx.getClaim2(body), '');
});

check('a missing label reads as null (sheet left alone)', () => {
  assert.strictEqual(ctx.getClaim1(bodyFor(EVIDENCE)), null);
});

check('Doc IDs on two students\' rows are reported as shared', () => {
  const allStudents = [
    ['Faith', 'Dynan', '', '', 'Ivers', 2, 'DOC-A'],
    ['Micah', 'Blum', '', '', 'Ivers', 4, 'DOC-A'],
    ['Temperance', 'Allen', '', '', 'Ivers', 2, 'DOC-B'],
  ];
  ctx.SpreadsheetApp.getActiveSpreadsheet = () => ({
    getSheetByName: () => ({
      getLastRow: () => allStudents.length + 1,
      getRange: () => ({ getValues: () => allStudents }),
    }),
  });
  const shared = ctx.findSharedDocIds([], 3);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(shared)), { 'DOC-A': ['Faith Dynan', 'Micah Blum'] });
});

check('a modified worksheet with different tab IDs is still read (label found on another tab)', () => {
  const mkTab = (id, body) => ({ getId: () => id, asDocumentTab: () => ({ getBody: () => body }), getChildTabs: () => [] });
  const tabs = [mkTab('t.other', makeBody([])), mkTab('t.modified-claims', bodyFor(CLAIMS))];
  const doc = { getTab: id => tabs.find(t => t.getId() === id) || null, getTabs: () => tabs };
  assert.strictEqual(ctx.readTaskFromDoc(doc, CLAIMS, { func: ctx.getClaim2 }), 'ANSWER t0 r3 c0');
  assert.strictEqual(ctx.readTaskFromDoc(doc, CLAIMS, { func: ctx.getEvidence1_1 }), null);
});

// --- Update Student Information (Config.gs) ---
function runSync(allRows, folderFiles) {
  const written = {};
  const sheetAll = {
    getLastRow: () => allRows.length + 1,
    getRange: (r, c, nr, nc) => {
      if (nr !== undefined && c === 3) return { getValues: () => allRows.map(x => [`${x[0]} ${x[1]}`]) };
      if (nr !== undefined) return { getValues: () => allRows.map(x => x.slice(0, 7)) };
      return { getValue: () => allRows[r - 2][6], setValue: v => { allRows[r - 2][6] = v; written[r] = v; } };
    },
  };
  const setup = { getLastRow: () => 2, getRange: () => ({ getValues: () => [['c', 'url', 'FOLDER', 'Title']] }) };
  const files = folderFiles.map(([name, id, t]) => ({ getName: () => `${name} - Title`, getId: () => id, getLastUpdated: () => new Date(t || 0) }));
  const it = arr => { let i = 0; return { hasNext: () => i < arr.length, next: () => arr[i++] }; };
  const c2 = {
    Logger: { log: () => {} }, MimeType: { GOOGLE_DOCS: 'doc' },
    DriveApp: { getFolderById: () => ({ getFoldersByName: () => it([{ getName: () => 'Title', getFilesByType: () => it(files) }]) }) },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: n => n === 'All Students' ? sheetAll : setup }) },
  };
  vm.createContext(c2);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Config.gs'), 'utf8'), c2);
  c2.processStudentDocs(true);
  return written;
}

check('sync fills empty Doc IDs and replaces one that is another student\'s file', () => {
  const rows = [['Faith', 'Dynan', '', '', 'Ivers', 2, 'BLUM-DOC'], ['Micah', 'Blum', '', '', 'Ivers', 4, ''], ['Temperance', 'Allen', '', '', 'Ivers', 2, '']];
  runSync(rows, [['Faith Dynan', 'DYNAN-DOC'], ['Micah Blum', 'BLUM-DOC'], ['Temperance Allen', 'ALLEN-DOC']]);
  assert.deepStrictEqual(rows.map(r => r[6]), ['DYNAN-DOC', 'BLUM-DOC', 'ALLEN-DOC']);
});

check('sync keeps a Doc ID typed in by hand (modified assignment doc)', () => {
  const rows = [['Temperance', 'Allen', '', '', 'Ivers', 2, 'MODIFIED-DOC']];
  runSync(rows, [['Temperance Allen', 'ALLEN-STANDARD']]);
  assert.strictEqual(rows[0][6], 'MODIFIED-DOC');
});

if (failures) {
  console.log(`\n${failures} failed`);
  process.exit(1);
}
console.log('\nall passed');

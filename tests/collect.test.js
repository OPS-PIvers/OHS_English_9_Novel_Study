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
// rows: [First, Last, Name, Email, Teacher, Period, DocId]
// files: [fileName, id, ownerEmail, [editorEmails]]
function runSync(rows, files, outside = {}, subfolderName = 'Title', setupTitle = 'Title') {
  const user = e => ({ getEmail: () => e });
  const mkFile = ([name, id, owner, editors = []]) => ({
    getName: () => name, getId: () => id,
    getOwner: () => user(owner), getEditors: () => editors.map(user),
  });
  const it = arr => { let i = 0; return { hasNext: () => i < arr.length, next: () => arr[i++] }; };
  let report = null;
  const allSheet = {
    getLastRow: () => rows.length + 1,
    getRange: (r, c, nr) => nr !== undefined
      ? { getValues: () => rows.map(x => x.slice()) }
      : { setValue: v => { rows[r - 2][6] = v; } },
  };
  const setup = { getLastRow: () => 2, getRange: () => ({ getValues: () => [['c', 'url', 'FOLDER', setupTitle]] }) };
  const check = {
    clear() {}, setFrozenRows() {},
    getRange: (r, c, nr, nc) => ({ setValues: v => { if (r === 2 && c === 1) report = v; return { setFontWeight() {} }; }, setFontWeight() {}, setValue() {} }),
  };
  const c2 = {
    Logger: { log: () => {} }, MimeType: { GOOGLE_DOCS: 'doc' },
    Session: { getActiveUser: () => ({ getEmail: () => 'me@x' }) },
    DriveApp: {
      getFolderById: () => ({ getFolders: () => it([{ getName: () => subfolderName, getFilesByType: () => it(files.map(mkFile)) }]) }),
      getFileById: id => { if (!outside[id]) throw new Error('not found'); return mkFile(outside[id]); },
    },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({
      getSheetByName: n => n === 'All Students' ? allSheet : n === 'Assignment Setup' ? setup : check,
      insertSheet: () => check,
    }) },
  };
  vm.createContext(c2);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Config.gs'), 'utf8'), c2);
  c2.processStudentDocs(true);
  return report;
}
const stu = (first, last, email, id = '') => [first, last, `${first} ${last}`, email, 'Ivers', 2, id];

check('sync matches docs by the student\'s email, not the file name', () => {
  const rows = [stu('Faith', 'Dynan', 'fd@x', 'BLUM-DOC'), stu('Micah', 'Blum', 'mb@x'), stu('Temperance', 'Allen', 'ta@x')];
  // File names are deliberately wrong: email decides.
  runSync(rows, [['Micah Blum - Title', 'DYNAN-DOC', 'teacher@x', ['fd@x']], ['Faith Dynan - Title', 'BLUM-DOC', 'mb@x'], ['Temperance Allen - Title', 'ALLEN-DOC', 'ta@x']]);
  assert.deepStrictEqual(rows.map(r => r[6]), ['DYNAN-DOC', 'BLUM-DOC', 'ALLEN-DOC']);
});

check('sync gives the same answer on every run', () => {
  const rows = [stu('Faith', 'Dynan', 'fd@x'), stu('Micah', 'Blum', 'mb@x')];
  const files = [['a', 'D1', 'fd@x'], ['b', 'B1', 'mb@x']];
  runSync(rows, files); const first = rows.map(r => r[6]);
  runSync(rows, files.slice().reverse());
  assert.deepStrictEqual(rows.map(r => r[6]), first);
});

check('sync keeps a hand-entered modified doc the student owns', () => {
  const rows = [stu('Temperance', 'Allen', 'ta@x', 'MODIFIED-DOC')];
  runSync(rows, [['Temperance Allen - Title', 'ALLEN-STANDARD', 'ta@x']], { 'MODIFIED-DOC': ['Allen modified', 'MODIFIED-DOC', 'teacher@x', ['ta@x']] });
  assert.strictEqual(rows[0][6], 'MODIFIED-DOC');
});

check('sync leaves column G alone when a student has two docs, and reports it', () => {
  const rows = [stu('Temperance', 'Allen', 'ta@x', 'OLD')];
  const report = runSync(rows, [['x', 'D1', 'ta@x'], ['y', 'D2', 'ta@x']]);
  assert.strictEqual(rows[0][6], 'OLD');
  assert.strictEqual(report[0][3], 'CHECK');
});

check('a doc two students can edit is given to neither', () => {
  const rows = [stu('Faith', 'Dynan', 'fd@x'), stu('Micah', 'Blum', 'mb@x')];
  runSync(rows, [['Faith Dynan - Title', 'SHARED', 'fd@x', ['mb@x']]]);
  assert.deepStrictEqual(rows.map(r => r[6]), ['', '']);
});

check('with no student email on a doc, a single doc named for the student is used', () => {
  const rows = [stu('Micah', 'Blum', 'mb@x'), stu('Faith', 'Dynan', 'fd@x')];
  const report = runSync(rows, [['Micah Blum - Title', 'B1', 'teacher@x'], ['Faith Dynan - Title', 'F1', 'teacher@x'], ['Faith Dynan - Title', 'F2', 'teacher@x']]);
  assert.strictEqual(rows[0][6], 'B1');
  assert.strictEqual(rows[1][6], '');
  assert.strictEqual(report.find(r => r[0] === 'Faith Dynan')[3], 'CHECK');
});

check('a doc named for one student but editable by another is not given by name', () => {
  const rows = [stu('Micah', 'Blum', 'mb@x'), stu('Faith', 'Dynan', 'fd@x')];
  runSync(rows, [['Micah Blum - Title', 'X', 'teacher@x', ['fd@x']]]);
  assert.strictEqual(rows[0][6], '');
});

check('the assignment folder is found when its name differs from the title in punctuation or wording', () => {
  for (const folderName of ['Novel Study Literary Analysis Essay Worksheet and Peer Self Assessment', 'Novel Study Literary Analysis Essay Worksheet & Peer/Self Assessment (P4)']) {
    const rows = [stu('Micah', 'Blum', 'mb@x')];
    runSync(rows, [['Micah Blum - x', 'B1', 'mb@x']], {}, folderName, 'Novel Study Literary Analysis Essay Worksheet & Peer/Self Assessment');
    assert.strictEqual(rows[0][6], 'B1', folderName);
  }
});

if (failures) {
  console.log(`\n${failures} failed`);
  process.exit(1);
}
console.log('\nall passed');

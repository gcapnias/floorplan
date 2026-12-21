// Visual Basic 6 (the plain-text files only): projects list their files, and files use each other by class,
// form and module name. Fixtures are small, self-written and CRLF like the real thing.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { lib, makeProject, run, cleanup, readGraph, writeJson, readJson } from './helpers.mjs';

const { extract } = await lib('extract.mjs');
const { stripVb6, looksLikeVb6, notVb6 } = await lib('vb6.mjs');
const { findIssues, maskSecrets } = await lib('health.mjs');
const { classify } = await lib('common.mjs');

const crlf = (lines) => lines.join('\r\n') + '\r\n';
const scanOut = (files) => {
  const root = makeProject(files);
  try {
    const out = run('scan.mjs', root);
    return { scan: readJson(path.join(root, 'floorplan', '.cache', 'scan.json')), out };
  } finally { cleanup(root); }
};
const scanOf = (files) => scanOut(files).scan;
const linksOf = (scan) => scan.edges.filter((e) => e.via !== 'project').map((e) => `${e.from} -> ${e.to}`).sort();
const file = (scan, p) => scan.files.find((f) => f.path === p);
const vb6File = { path: 'mod/Db.bas', lang: 'vb6', category: 'code' };

// ---------- classification and lines of code ----------

test('VB6: its text files are code with lang vb6, and its binary companions are not', () => {
  for (const f of ['a.bas', 'a.cls', 'a.frm', 'a.ctl', 'a.dsr', 'a.pag', 'a.dob', 'a.vbp', 'a.vbg', 'A.FRM']) {
    assert.deepEqual(classify(f, {}), { category: 'code', lang: 'vb6' }, f);
  }
  for (const f of ['a.frx', 'a.ctx', 'a.ocx', 'a.dll', 'a.vbw']) assert.notEqual(classify(f, {}).lang, 'vb6', f);
});

const FORM = crlf([
  'VERSION 5.00',
  'Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"',
  'Begin VB.Form frmMain',
  '   Caption         =   "Main"',
  '   Begin VB.CommandButton cmdGo',
  '      Caption         =   "Go"',
  '   End',
  'End',
  'Attribute VB_Name = "frmMain"',
  'Attribute VB_GlobalNameSpace = False',
  'Attribute VB_PredeclaredId = True',
  'Option Explicit',
  '',
  "' Starts the work.",
  'Private Sub cmdGo_Click()',
  '    Call DoWork',
  'End Sub',
]);

test('VB6: the designer block and Attribute lines are not lines of code', () => {
  const f = file(scanOf({ 'frmMain.frm': FORM }), 'frmMain.frm');
  assert.equal(f.category, 'code');
  assert.equal(f.lang, 'vb6');
  assert.equal(f.loc, 5); // Option Explicit, the comment, Sub, Call, End Sub
});

test('VB6: Windows-1253 (Greek) text is read as code, not mistaken for a binary file', () => {
  const greek = Buffer.concat([
    Buffer.from('Attribute VB_Name = "modGreek"\r\nOption Explicit\r\n\' '),
    Buffer.from([0xc1, 0xe2, 0xe3, 0xe4, 0xe5, 0xe6, 0xe7]), // Greek letters in cp1253, invalid as utf-8
    Buffer.from('\r\nPublic Function Title() As String\r\n    Title = "'),
    Buffer.from([0xd0, 0xe1, 0xf1, 0xe1, 0xe4, 0xe5, 0xe9, 0xe3, 0xec, 0xe1]),
    Buffer.from('"\r\nEnd Function\r\n'),
  ]);
  const f = file(scanOf({ 'modGreek.bas': greek }), 'modGreek.bas');
  assert.equal(f.category, 'code');
  assert.equal(f.lang, 'vb6');
  assert.equal(f.loc, 5);
  assert.ok(f.symbols.some((s) => s.name === 'Title' && s.kind === 'function'));
});

test('VB6: a .cls or .bas that is another language is not read as VB6', () => {
  assert.ok(looksLikeVb6('Attribute VB_Name = "X"\r\nOption Explicit'));
  assert.ok(looksLikeVb6('Public Sub Go()\r\nEnd Sub'));
  assert.ok(!looksLikeVb6('public with sharing class Invoice {\n  public void go() {}\n}'));
  assert.ok(!looksLikeVb6('\\ProvidesClass{report}\n\\LoadClass{article}'));
  assert.ok(!notVb6('Public foo'), 'a tiny VB6 file is still VB6');
  assert.ok(notVb6('public with sharing class Invoice {\n  public void go() {}\n}'));
  assert.equal(file(scanOf({ 'tiny.bas': 'Public foo\r\n' }), 'tiny.bas').lang, 'vb6');
  const scan = scanOf({ 'force/Invoice.cls': 'public with sharing class Invoice {\n  public void go() {}\n}\n', 'doc/report.cls': '\\ProvidesClass{report}\n\\LoadClass{article}\n' });
  assert.deepEqual(scan.files.filter((f) => f.lang === 'vb6'), []);
  // an Apex nested enum, or a method returning Type, is not a VB6 Enum/Type declaration
  const apexEnum = 'public class Foo {\n  public enum State {\n    A, B\n  }\n  public void run() {\n  }\n}\n';
  assert.ok(!looksLikeVb6(apexEnum));
  assert.ok(notVb6(apexEnum));
  assert.ok(notVb6('public with sharing class Foo {\n  public enum State { A, B }\n  private Integer x;\n}\n'));
  assert.ok(notVb6('public class Foo {\n  public Type getType() {\n    return null;\n  }\n}\n'));
  // VB6 declarations still count
  assert.ok(looksLikeVb6('Public Enum State\r\n A\r\nEnd Enum\r\n'));
  assert.ok(looksLikeVb6('Public Enum State\n A\nEnd Enum\n'));
  assert.ok(looksLikeVb6('Enum State\r\n A\r\nEnd Enum\r\n'));
  assert.ok(looksLikeVb6("Public Enum State ' the states\r\n A\r\nEnd Enum\r\n"));
  assert.ok(looksLikeVb6('Private Type T\r\n x As Long\r\nEnd Type\r\n'));
  assert.ok(looksLikeVb6("Private Type Rec ' note\r\n x As Long\r\nEnd Type\r\n"));
  // scanned, the Apex file is not VB6 and has no State symbol
  const apexScan = scanOf({ 'force/Foo.cls': apexEnum });
  assert.deepEqual(apexScan.files.filter((f) => f.lang === 'vb6'), []);
  assert.ok(!JSON.stringify(apexScan).includes('State'));
});

test('VB6: an Apex .cls with the brace of an enum on the next line, or a wrapped implements clause, is not VB6', () => {
  const braceNext = 'public enum Season\n{\n  WINTER, SPRING\n}\n';
  const wrapped = 'global class Nightly\n    implements Database.Batchable<SObject>,\n        Database.Stateful {\n  global void finish(Database.BatchableContext bc) {}\n}\n';
  const nested = 'public class Seasons {\n  public enum Season\n  {\n    WINTER\n  }\n}\n';
  const allman = 'global class Job\n    implements Schedulable\n{\n  global void execute(SchedulableContext sc) {}\n}\n';
  for (const apex of [braceNext, braceNext.replace(/\n/g, '\r\n'), wrapped, nested, allman, allman.replace(/\n/g, '\r\n')]) {
    assert.ok(!looksLikeVb6(apex), apex);
    assert.ok(notVb6(apex), apex);
  }
  const scan = scanOf({ 'force/Season.cls': braceNext, 'force/Nightly.cls': wrapped, 'force/Seasons.cls': nested, 'force/Job.cls': allman });
  assert.deepEqual(scan.files.filter((f) => f.lang === 'vb6'), []);
  // VB6 declarations still count, with a qualified interface name and a trailing comment
  for (const vb of ['Implements IFoo\r\n', 'Implements Lib.IFoo\r\n', "Implements IFoo ' the contract\r\n", 'Public Enum Season\r\n  Winter\r\nEnd Enum\r\n',
    "Public Enum Season ' the seasons\r\n  Winter\r\nEnd Enum\r\n", 'Private Type Pt\r\n  x As Long\r\nEnd Type\r\n']) assert.ok(looksLikeVb6(vb), vb);
});

test('VB6: a .ctl, .frm, .dsr, .pag or .dob without VB6 designer text is not read as VB6', () => {
  const loader = "LOAD DATA\nINFILE 'emp.dat'\nINTO TABLE emp\nFIELDS TERMINATED BY ','\n(empno, ename, job)\n";
  const control = crlf(['VERSION 5.00', 'Begin VB.UserControl ucGauge', 'End', 'Attribute VB_Name = "ucGauge"', 'Public Sub Hi()', 'End Sub']);
  const scan = scanOf({
    'App.vbp': crlf(['Type=Exe', 'UserControl=ucGauge.ctl']), 'ucGauge.ctl': control,
    'load/emp.ctl': loader, 'notes/Readme.frm': 'plain notes\nnothing here\n', 'x/a.dsr': 'plain\n', 'x/a.pag': 'plain\n', 'x/a.dob': 'plain\n',
  });
  assert.deepEqual(scan.files.filter((f) => f.lang === 'vb6').map((f) => f.path).sort(), ['App.vbp', 'ucGauge.ctl']);
  for (const p of ['load/emp.ctl', 'notes/Readme.frm', 'x/a.dsr', 'x/a.pag', 'x/a.dob']) assert.deepEqual([file(scan, p).category, file(scan, p).lang, file(scan, p).loc], ['other', null, 0], p);
});

// ---------- stripping comments and strings ----------

test('VB6: comments, Rem lines and string contents are blanked, and nothing shifts', () => {
  const src = [
    'x = "it said ""CMsg"" here" \' New CMsg',
    'Rem As CMsg',
    'y = 1 : Rem As Other',
    'z = Foo(name:="Quoted")',
    'Dim r As Remote',
    'Print "unclosed',
  ].join('\r\n');
  const out = stripVb6(src);
  assert.equal(out.length, src.length);
  assert.ok(!/CMsg|Other|Quoted|unclosed/.test(out), out);
  assert.match(out, /Dim r As Remote/); // `Rem` at the start of a word is a name, not a comment
  assert.match(out, /Foo\(name:=/);
  assert.deepEqual(out.split('\r\n').map((l) => l.length), src.split('\r\n').map((l) => l.length));
});

test('VB6: a numeric line label does not hide a Rem comment', () => {
  const src = ['100 Rem New CMsg', '  110\tRem As CMsg', '120 x = 1 : Rem As Other', '130 Remainder = 2', 'x = 100 Rem New CMsg2'].join('\r\n');
  const out = stripVb6(src);
  assert.equal(out.length, src.length);
  const got = out.split('\r\n');
  assert.ok(!/CMsg|Other/.test(got.slice(0, 3).join('')), out);           // the three comments are blanked
  assert.match(got[0], /^100 +$/);                                         // the label stays, the comment goes
  assert.equal(got[3], '130 Remainder = 2');                               // not a comment
  assert.equal(got[4], 'x = 100 Rem New CMsg2');                           // Rem mid-statement is not a comment
  assert.deepEqual(out.split('\r\n').map((l) => l.length), src.split('\r\n').map((l) => l.length));

  const proj = crlf(['Type=Exe', 'Name="App"', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls']);
  const cmsg = 'Attribute VB_Name = "CMsg"\r\nPublic Sub Hi()\r\nEnd Sub\r\n';
  const main = (body) => crlf(['Attribute VB_Name = "Main"', 'Sub Main()', ...body, 'End Sub']);
  assert.deepEqual(linksOf(scanOf({ 'App.vbp': proj, 'CMsg.cls': cmsg, 'Main.bas': main(['100 Rem New CMsg']) })), []);        // today: Main.bas -> CMsg.cls
  assert.deepEqual(linksOf(scanOf({ 'App.vbp': proj, 'CMsg.cls': cmsg, 'Main.bas': main(['100 Dim m As CMsg']) })), ['Main.bas -> CMsg.cls']);
});

test('VB6: a numeric line label does not hide a declaration', () => {
  const proj = crlf(['Type=Exe', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Module=modUtil; modUtil.bas']);
  const util = crlf(['Attribute VB_Name = "modUtil"', 'Public Sub Run()', 'End Sub']);
  const main = (body) => crlf(['Attribute VB_Name = "Main"', 'Sub Main()', ...body, 'End Sub']);
  // a numbered local with a module's name shadows the module (today: Main.bas -> modUtil.bas)
  assert.deepEqual(linksOf(scanOf({ 'App.vbp': proj, 'modUtil.bas': util, 'Main.bas': main(['20 Dim modUtil As Object', '30 modUtil.Run']) })), []);
  // not shadowed: still links
  assert.deepEqual(linksOf(scanOf({ 'App.vbp': proj, 'modUtil.bas': util, 'Main.bas': main(['30 modUtil.Run']) })), ['Main.bas -> modUtil.bas']);
});

test('VB6: numeric line labels are read in linear time', () => {
  const cases = { digits: '1 '.repeat(256 * 1024), labels: '100 Rem x\r\n'.repeat(40000) };
  for (const [name, src] of Object.entries(cases)) {
    for (const p of ['Evil.bas', 'Evil.frm', 'Evil.vbp']) {
      const t = performance.now();
      extract(src, 'vb6', p);
      const ms = performance.now() - t;
      assert.ok(ms < 2000, `${name} ${p}: ${Math.round(ms)} ms`);
    }
  }
});

// ---------- definitions ----------

const MODULE = crlf([
  'Attribute VB_Name = "modUtil"',
  'Option Explicit',
  '',
  "' Formats a name for the title bar.",
  "' Keeps it short.",
  'Public Function FormatName(ByVal s As String) As String',
  '    FormatName = Trim(s)',
  'End Function',
  'Private Sub Helper()',
  'End Sub',
  'Public Property Get Count() As Long',
  'End Property',
  'Public Property Let Count(ByVal v As Long)',
  'End Property',
  'Public Event Done(ByVal ok As Boolean)',
  'Public Enum Mode',
  '    modeFast = 1',
  '    modeSlow',
  'End Enum',
  'Private Type Point',
  '    X As Long',
  'End Type',
  'Public Type Pair',
  '    A As Long',
  'End Type',
  'Private Declare Function GetTickCount Lib "kernel32" () As Long',
  'Public g_Total As Long, g_Name As String',
  'Dim m_Hidden As Long',
  'Public Const MAX_ITEMS = 5',
]);

test('VB6: Sub, Function, Property, Event, Enum, Type and Declare become symbols, with the module name and docs', () => {
  const r = extract(MODULE, 'vb6', 'mod/modUtil.bas');
  const by = Object.fromEntries(r.symbols.map((s) => [s.name, s]));
  assert.equal(by.modUtil.kind, 'module');
  assert.equal(by.FormatName.kind, 'function');
  assert.equal(by.FormatName.doc, 'Formats a name for the title bar.'); // cleanDoc keeps the first sentence
  assert.equal(by.Helper.private, true);
  assert.equal(by.Count.kind, 'property');
  assert.equal(r.symbols.filter((s) => s.name === 'Count').length, 1); // Get and Let are one property
  assert.equal(by.Done.kind, 'event');
  assert.equal(by.Mode.kind, 'enum');
  assert.equal(by.Point.kind, 'type');
  assert.equal(by.Point.private, true);
  assert.equal(by.Pair.private, undefined);
  assert.equal(by.GetTickCount.kind, 'function');
  assert.equal(by.GetTickCount.private, true);
  assert.equal(r.loc, 27);
});

test('VB6: a class takes its name from Attribute VB_Name, not its file name', () => {
  const r = extract(crlf(['VERSION 1.0 CLASS', 'BEGIN', '  MultiUse = -1', 'END', 'Attribute VB_Name = "CACP127"', 'Attribute VB_Creatable = True', 'Public Sub Go()', 'End Sub']), 'vb6', 'cls/CMSG.cls');
  assert.deepEqual(r.symbols.slice(0, 2).map((s) => [s.name, s.kind]), [['CACP127', 'class'], ['Go', 'function']]);
  assert.equal(r.loc, 2);
});

test('VB6: Object lines in a form header and Reference and Object lines in a project are COM packages', () => {
  const form = extract(FORM, 'vb6', 'frmMain.frm');
  assert.deepEqual(form.imports.map((i) => [i.spec, i.kind]), [['mscomctl.ocx', 'com']]);
  const vbp = extract(crlf([
    'Type=Exe',
    'Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#..\\..\\WINDOWS\\system32\\stdole2.tlb#OLE Automation',
    'Reference=*\\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\\Windows\\System32\\scrrun.dll#Microsoft Scripting Runtime',
    'Reference=*\\G{00000200-0000-0010-8000-00AA006D2EA4}#2.0#0#C:\\Program Files\\Common Files\\System\\ado\\msado26.tlb\\3#Microsoft ActiveX Data Objects 2.6 Library',
    'Reference=*\\AOther\\Other.vbp',
    'Object={248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0; MSWINSCK.OCX',
    'Form=frmMain.frm',
    'Startup="frmMain"',
    '',
    '[MS Transaction Server]',
    'AutoRefresh=1',
  ]), 'vb6', 'App.vbp');
  assert.deepEqual(vbp.imports.map((i) => i.spec), ['stdole2.tlb', 'scrrun.dll', 'msado26.tlb', 'mswinsck.ocx']);
});

// ---------- links between files ----------

// Two projects, each with a Form1 and a frmMain, member paths in the wrong case, and a class whose
// `Class=Name;` is not its file name. The second project's forms must not link to the first project's.
const PROJECTS = {
  'App.vbp': crlf([
    'Type=Exe',
    'Form=frm\\FRMMAIN.frm',
    'Form=frm\\Form1.frm',
    'Class=CTheMsg; Cls\\CReadyMsg.cls',
    'Class=CLog; cls\\CLog.cls',
    'Module=ModMain; Mod\\ModMain.bas',
    'Module=modHelpers; mod\\modhelpers.bas',
    'Startup="Sub Main"',
    'Name="App"',
  ]),
  'frm/frmMain.frm': crlf([
    'VERSION 5.00',
    'Begin VB.Form frmMain',
    'End',
    'Attribute VB_Name = "frmMain"',
    'Attribute VB_PredeclaredId = True',
    'Dim m As CTheMsg',
    'Private Sub Form_Load()',
    '    Set m = New CTheMsg',
    '    Call Formatted("x")',
    '    Form1.Show',
    '    Dim Log As String',
    '    Log = "a"',
    "    ' New CLog",
    '    MsgBox "As CLog and ModMain.Boot"',
    'End Sub',
  ]),
  'frm/Form1.frm': crlf(['VERSION 5.00', 'Begin VB.Form Form1', 'End', 'Attribute VB_Name = "Form1"', 'Attribute VB_PredeclaredId = True', 'Option Explicit']),
  'cls/CReadyMsg.cls': crlf(['VERSION 1.0 CLASS', 'BEGIN', 'END', 'Attribute VB_Name = "CTheMsg"', 'Public Sub Go()', '    modHelpers.Formatted "a"', 'End Sub']),
  'cls/CLog.cls': crlf(['VERSION 1.0 CLASS', 'BEGIN', 'END', 'Attribute VB_Name = "CLog"', 'Public Sub Write(ByVal Formatted As String)', '    Debug.Print Formatted', 'End Sub']),
  'mod/ModMain.bas': crlf(['Attribute VB_Name = "ModMain"', 'Public Sub Main()', '    frmMain.Show', 'End Sub', 'Public Sub Boot()', 'End Sub']),
  'mod/modhelpers.bas': crlf(['Attribute VB_Name = "modHelpers"', 'Public Function Formatted(s As String) As String', 'End Function', 'Public Log As Object']),
  // a second project that reuses the names
  'other/Other.vbp': crlf(['Type=Exe', 'Form=frmMain.frm', 'Form=Form1.frm', 'Startup="frmMain"']),
  'other/frmMain.frm': crlf(['VERSION 5.00', 'Begin VB.Form frmMain', 'End', 'Attribute VB_Name = "frmMain"', 'Attribute VB_PredeclaredId = True', 'Private Sub Form_Load()', '    Form1.Show', 'End Sub']),
  'other/Form1.frm': crlf(['VERSION 5.00', 'Begin VB.Form Form1', 'End', 'Attribute VB_Name = "Form1"', 'Attribute VB_PredeclaredId = True']),
  // a class no project lists, beside the first project's files
  'cls/CUnlisted.cls': crlf(['VERSION 1.0 CLASS', 'BEGIN', 'END', 'Attribute VB_Name = "CUnlisted"', 'Public Sub Go()', '    Dim l As New CLog', '    modHelpers.Formatted "a"', 'End Sub']),
};

test('VB6: files link by class, form and module name, inside the project that lists them', () => {
  const links = linksOf(scanOf(PROJECTS));
  // wrong-case member paths, and `Class=CTheMsg;` that is not the file name
  assert.ok(links.includes('frm/frmMain.frm -> cls/CReadyMsg.cls'), links.join('\n'));
  assert.ok(links.includes('frm/frmMain.frm -> frm/Form1.frm'));
  assert.ok(links.includes('frm/frmMain.frm -> mod/modhelpers.bas')); // a public function called bare
  assert.ok(links.includes('mod/ModMain.bas -> frm/frmMain.frm')); // a form used by its name
  assert.ok(links.includes('cls/CReadyMsg.cls -> mod/modhelpers.bas')); // Module.Procedure
  // the second project's same-named forms link to each other, never across projects
  assert.ok(links.includes('other/frmMain.frm -> other/Form1.frm'));
  assert.deepEqual(links.filter((l) => l.includes('other/')), ['other/frmMain.frm -> other/Form1.frm']);
});

test('VB6: a type name on the line after a continuation is the type, at its own line', () => {
  const src = ['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim msg As _', '      CMsg', '  Set msg = New _', '     CMsg', 'End Sub', ''].join('\r\n');
  const { vb6 } = extract(src, 'vb6', 'Main.bas');
  assert.deepEqual([...vb6.types], [['cmsg', 4]]);
  const project = (main) => ({
    'App.vbp': crlf(['Type=Exe', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls']),
    'CMsg.cls': 'Attribute VB_Name = "CMsg"\r\nPublic Sub Hi()\r\nEnd Sub\r\n',
    'Main.bas': main,
  });
  const scan = scanOf(project(src));
  assert.ok(linksOf(scan).includes('Main.bas -> CMsg.cls'), linksOf(scan).join('\n'));
  assert.deepEqual(scan.edges.find((e) => e.from === 'Main.bas' && e.to === 'CMsg.cls').names, ['CMsg']);
  // the same declaration on one line gives the same link
  const flat = scanOf(project(crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim msg As CMsg', 'End Sub'])));
  assert.deepEqual(linksOf(flat), ['Main.bas -> CMsg.cls']);
  // Implements and a qualified type read the same way; names after a continuation keep their own line
  const impl = extract(['Attribute VB_Name = "C"', 'Implements _', '  CMsg', 'Dim x As _', '  Lib.CBase', ''].join('\r\n'), 'vb6', 'C.cls').vb6;
  assert.equal(impl.types.get('cmsg'), 3);
  assert.equal(impl.qtypes.get('lib.cbase'), 5);
  assert.ok(!impl.types.has('_'));
  assert.ok(![...impl.bare.keys()].includes('_'));
});

test('VB6: a continuation in a comment or a string does not join the next line', () => {
  const src = ["Attribute VB_Name = \"Main\"", "Sub Main()", "  Dim a As Long ' trailing _", "  CMsg", '  MsgBox "As _"', '  CMsg2', 'End Sub', ''].join('\r\n');
  const { vb6 } = extract(src, 'vb6', 'Main.bas');
  assert.deepEqual([...vb6.types], [['long', 3]]);
  assert.equal(vb6.bare.get('cmsg'), 4);
  assert.equal(vb6.bare.get('cmsg2'), 6);
});

test('VB6: a public Property Get and Let of one name is one name, and a bare use of it links', () => {
  const cfg = (...props) => crlf(['Attribute VB_Name = "Cfg"', 'Private mLevel As Long', ...props]);
  const main = crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Verbosity = 3', '  Debug.Print Verbosity', 'End Sub']);
  const app = { 'App.vbp': crlf(['Type=Exe', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Module=Cfg; Cfg.bas']), 'Main.bas': main };
  const scan = scanOf({
    ...app,
    'Cfg.bas': cfg('Public Property Get Verbosity() As Long', '  Verbosity = mLevel', 'End Property', 'Public Property Let Verbosity(ByVal v As Long)', '  mLevel = v', 'End Property'),
  });
  assert.ok(linksOf(scan).includes('Main.bas -> Cfg.bas'), linksOf(scan).join('\n'));
  assert.deepEqual(scan.edges.find((e) => e.from === 'Main.bas' && e.to === 'Cfg.bas').names, ['Verbosity']);
  // names that differ only in case are one name
  const cased = scanOf({
    ...app,
    'Cfg.bas': cfg('Public Property Get Verbosity() As Long', 'End Property', 'Public Property Let VERBOSITY(ByVal v As Long)', 'End Property'),
  });
  assert.ok(linksOf(cased).includes('Main.bas -> Cfg.bas'), linksOf(cased).join('\n'));
  assert.deepEqual(cased.edges.find((e) => e.from === 'Main.bas' && e.to === 'Cfg.bas').names, ['Verbosity']);
});

test('VB6: a public property two modules both declare stays unlinked', () => {
  const clash = scanOf({
    'App.vbp': crlf(['Type=Exe', 'Module=Main; Main.bas', 'Module=Cfg; Cfg.bas', 'Module=Cfg2; Cfg2.bas']),
    'Cfg.bas': 'Attribute VB_Name = "Cfg"\r\nPublic Property Get Verbosity() As Long\r\nEnd Property\r\n',
    'Cfg2.bas': 'Attribute VB_Name = "Cfg2"\r\nPublic Property Get Verbosity() As Long\r\nEnd Property\r\n',
    'Main.bas': 'Attribute VB_Name = "Main"\r\nSub Main()\r\n  Debug.Print Verbosity\r\nEnd Sub\r\n',
  });
  assert.deepEqual(linksOf(clash), []);
});

test("VB6: a type qualified with the project's own name links, a library or another project's does not", () => {
  const cls = (n) => `Attribute VB_Name = "${n}"\r\nPublic Sub Hi()\r\nEnd Sub\r\n`;
  const scan = scanOf({
    'App.vbp': crlf(['Type=Exe', 'Name="App"', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls', 'Class=Application; Application.cls']),
    'CMsg.cls': cls('CMsg'),
    'Application.cls': cls('Application'),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim a As App.CMsg', '  Dim b As app . CMsg', '  Dim x As Excel.Application', '  Dim y As Other.CMsg', 'End Sub']),
  });
  const edge = scan.edges.filter((e) => e.from === 'Main.bas' && e.via !== 'project');
  assert.deepEqual(edge.map((e) => e.to), ['CMsg.cls']);
  assert.deepEqual(edge[0].names, ['CMsg']);
  // the qualified names are kept apart from the plain ones, each with its line
  const { vb6 } = extract(['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim a As App.CMsg', '  Dim b As Plain', 'End Sub', ''].join('\r\n'), 'vb6', 'Main.bas');
  assert.deepEqual([...vb6.qtypes], [['app.cmsg', 3]]);
  assert.ok(vb6.types.has('plain') && !vb6.types.has('cmsg'));

  // New, Implements and a qualifier split over a continuation read the same way
  const more = scanOf({
    'App.vbp': crlf(['Type=Exe', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls', 'Class=CBase; CBase.cls']),
    'CMsg.cls': cls('CMsg'),
    'CBase.cls': cls('CBase'),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Implements App.CBase', 'Sub Main()', '  Set a = New _', '    App.CMsg', 'End Sub']),
  });
  assert.deepEqual(linksOf(more), ['Main.bas -> CBase.cls', 'Main.bas -> CMsg.cls']);
});

test("VB6: a control qualified with the project's own name links, a library's or another project's does not", () => {
  const ctl = (n) => crlf(['VERSION 5.00', `Begin VB.UserControl ${n}`, 'End', `Attribute VB_Name = "${n}"`, 'Public Sub Hi()', 'End Sub']);
  const frm = (...ctrls) => crlf(['VERSION 5.00', 'Begin VB.Form F', ...ctrls.map((c) => `   Begin ${c}`), '      Left = 0', ...ctrls.map(() => '   End'), 'End', 'Attribute VB_Name = "F"', 'Option Explicit']);
  const scan = (ctrls, vbp = ['Type=Exe', 'Name="App"']) => linksOf(scanOf({
    'App.vbp': crlf([...vbp, 'Form=F.frm', 'UserControl=StatusBar.ctl', 'UserControl=ucGauge.ctl']),
    'F.frm': frm(...ctrls), 'StatusBar.ctl': ctl('StatusBar'), 'ucGauge.ctl': ctl('ucGauge'),
  }));
  assert.deepEqual(scan(['MSComctlLib.StatusBar sb']), []);
  assert.deepEqual(scan(['Other.ucGauge g']), []);
  assert.deepEqual(scan(['App.ucGauge g']), ['F.frm -> ucGauge.ctl']);
  assert.deepEqual(scan(['app.UCGAUGE g']), ['F.frm -> ucGauge.ctl']); // case does not matter
  assert.deepEqual(scan(['MSComctlLib.StatusBar sb', 'App.ucGauge g']), ['F.frm -> ucGauge.ctl']);
  assert.deepEqual(scan(['VB.PictureBox p']), []);
  assert.deepEqual(scan(['App.ucGauge g'], ['Type=Exe']), ['F.frm -> ucGauge.ctl']); // no Name=: the file name qualifies
  assert.deepEqual(scan(['MSComctlLib.StatusBar sb'], ['Type=Exe']), []);
  // a form no project lists has no project name to qualify with
  assert.deepEqual(linksOf(scanOf({ 'F.frm': frm('App.ucGauge g'), 'ucGauge.ctl': ctl('ucGauge') })), []);
});

test('VB6: a project without a Name is qualified by its file name, and a qualified type in an unlisted file does not link', () => {
  const cls = 'Attribute VB_Name = "CMsg"\r\nPublic Sub Hi()\r\nEnd Sub\r\n';
  const files = {
    'App.vbp': crlf(['Type=Exe', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls']),
    'CMsg.cls': cls,
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim a As App.CMsg', 'End Sub']),
    // no project lists this one
    'Stray.bas': crlf(['Attribute VB_Name = "Stray"', 'Sub Go()', '  Dim a As App.CMsg', 'End Sub']),
  };
  assert.deepEqual(linksOf(scanOf(files)), ['Main.bas -> CMsg.cls']);
  // a project whose Name is something else is not called App
  const renamed = scanOf({ ...files, 'App.vbp': crlf(['Type=Exe', 'Name="Tool"', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls']) });
  assert.deepEqual(linksOf(renamed), []);
});

test('VB6: a qualified type whose class two files share stays unlinked', () => {
  const cls = 'Attribute VB_Name = "CMsg"\r\nPublic Sub Hi()\r\nEnd Sub\r\n';
  const scan = scanOf({
    'App.vbp': crlf(['Type=Exe', 'Name="App"', 'Module=Main; Main.bas', 'Class=CMsg; CMsg.cls', 'Class=CMsg; Other/CMsg.cls']),
    'CMsg.cls': cls,
    'Other/CMsg.cls': cls,
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim a As App.CMsg', '  Dim b As CMsg', 'End Sub']),
  });
  assert.deepEqual(linksOf(scan), []);
});

test('VB6: Load and Unload operands and a plain Is comparison are values a local or parameter shadows; TypeOf x Is T stays a type', () => {
  const form = crlf(['VERSION 5.00', 'Begin VB.Form Form1', 'End', 'Attribute VB_Name = "Form1"', 'Attribute VB_PredeclaredId = True', 'Option Explicit']);
  const klass = crlf(['VERSION 1.0 CLASS', 'BEGIN', '  MultiUse = -1', 'END', 'Attribute VB_Name = "CFoo"', 'Public Sub Hi()', 'End Sub']);
  const links = (...body) => linksOf(scanOf({
    'App.vbp': crlf(['Type=Exe', 'Form=Form1.frm', 'Class=CFoo; CFoo.cls', 'Module=Main; Main.bas']), 'Form1.frm': form, 'CFoo.cls': klass,
    'Main.bas': crlf(['Attribute VB_Name = "Main"', ...body]),
  }));
  const F = ['Main.bas -> Form1.frm'];
  assert.deepEqual(links('Public Sub Go()', 'Unload Form1', 'End Sub'), F);
  assert.deepEqual(links('Public Sub Go()', 'Load Form1', 'End Sub'), F);
  assert.deepEqual(links('Public Sub Go(b As Object)', 'If b Is Form1 Then', 'End If', 'End Sub'), F);
  assert.deepEqual(links('Public Sub Go(Form1 As Object)', 'Unload Form1', 'End Sub'), []);          // today: Main.bas -> Form1.frm
  assert.deepEqual(links('Public Sub Go()', 'Dim Form1 As Object', 'Load Form1', 'End Sub'), []);    // today: Main.bas -> Form1.frm
  assert.deepEqual(links('Public Sub Go(Form1 As Object, b As Object)', 'If b Is Form1 Then', 'End If', 'End Sub'), []); // today: Main.bas -> Form1.frm
  assert.deepEqual(links('Public Sub Go(b As Object)', 'If b Is CFoo Then', 'End If', 'End Sub'), []); // a class name is no instance; today: Main.bas -> CFoo.cls
  assert.deepEqual(links('Public Sub Go(b As Object)', 'If TypeOf b Is CFoo Then', 'End If', 'End Sub'), ['Main.bas -> CFoo.cls']);
  assert.deepEqual(links('Public Sub Go(b As Object)', 'If b Is Nothing Then', 'End If', 'End Sub'), []);
});

test('VB6: a label and a GoTo, GoSub or Resume target are not names a module exports; a real call of the same spelling still links', () => {
  const links = (...body) => linksOf(scanOf({
    'App.vbp': crlf(['Type=Exe', 'Module=Util; Util.bas', 'Module=Main; Main.bas']),
    'Util.bas': crlf(['Attribute VB_Name = "Util"', 'Public Sub Cleanup()', 'End Sub']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Public Sub Go()', ...body, 'End Sub']),
  }));
  for (const body of [['On Error GoTo Cleanup', 'x = 1', 'Cleanup:'], ['Cleanup:'], ['GoTo Cleanup'], ['GoSub Cleanup', 'Exit Sub', 'Cleanup:', 'Return'], ['Resume Cleanup'],
    ['If x Then GoTo Cleanup'], ['On n GoTo Retry, Cleanup', 'Retry:'], ['Cleanup: Debug.Print 1'], ['On Error Resume Next']]) assert.deepEqual(links(...body), [], body.join(' / '));
  for (const body of [['Cleanup'], ['Call Cleanup'], ['x = 1: Cleanup'], ['x = 1: Cleanup: y = 2'], ['Call Cleanup', 'GoTo Cleanup', 'Cleanup:']]) assert.deepEqual(links(...body), ['Main.bas -> Util.bas'], body.join(' / '));
});

test('VB6: a library-qualified type (As Excel.Application) does not link to a local Excel.cls, unless that file declares the Public Type or Enum', () => {
  const excel = (...body) => crlf(['VERSION 1.0 CLASS', 'BEGIN', '  MultiUse = -1', 'END', 'Attribute VB_Name = "Excel"', 'Public Sub Y()', 'End Sub', ...body]);
  const links = (cls, ...body) => linksOf(scanOf({
    'App.vbp': crlf(['Type=Exe', 'Name="App"', 'Class=Excel; Excel.cls', 'Module=Main; Main.bas']), 'Excel.cls': cls,
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Public Sub Go()', ...body, 'End Sub']),
  }));
  for (const body of [['Dim x As Excel.Application'], ['Dim x As Object', 'Set x = New Excel.Application'], ['Dim x As Excel.Workbook', 'Dim y As Excel.Range']]) assert.deepEqual(links(excel(), ...body), [], body.join(' / '));  // today each links
  assert.deepEqual(links(excel(), 'Dim x As Excel'), ['Main.bas -> Excel.cls']);
  assert.deepEqual(links(excel(), 'Dim x As App.Excel'), ['Main.bas -> Excel.cls']);
  // the file does declare it: a Public Enum (or Type) written with its file's name links; a Private one does not
  assert.deepEqual(links(excel('Public Enum Application', 'A', 'End Enum'), 'Dim x As Excel.Application'), ['Main.bas -> Excel.cls']);
  assert.deepEqual(links(excel('Private Enum Application', 'A', 'End Enum'), 'Dim x As Excel.Application'), []);
  // a module's Public Type
  const modT = (...body) => linksOf(scanOf({
    'App.vbp': crlf(['Type=Exe', 'Module=modT; modT.bas', 'Module=Main; Main.bas']),
    'modT.bas': crlf(['Attribute VB_Name = "modT"', 'Public Type tPoint', 'x As Long', 'End Type']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Public Sub Go()', ...body, 'End Sub']),
  }));
  assert.deepEqual(modT('Dim p As modT.tPoint'), ['Main.bas -> modT.bas']);
  assert.deepEqual(modT('Dim p As modT.tOther'), []);
  // a project that shares its name with the file still reads the file's Public Type
  assert.deepEqual(linksOf(scanOf({
    'App.vbp': crlf(['Type=Exe', 'Name="modT"', 'Module=modT; modT.bas', 'Module=Main; Main.bas']),
    'modT.bas': crlf(['Attribute VB_Name = "modT"', 'Public Type tPoint', 'x As Long', 'End Type']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Public Sub Go()', 'Dim p As modT.tPoint', 'End Sub']),
  })), ['Main.bas -> modT.bas']);
  // what the file reads: the qualifier is no bare name or type of its own, the whole reference is in qtypes at its line
  const vb6 = extract(['Attribute VB_Name = "C"', 'Dim x As _', '  Lib.CBase', ''].join('\r\n'), 'vb6', 'C.cls').vb6;
  assert.ok(!vb6.types.has('lib') && !vb6.bare.has('lib') && !vb6.qual.has('lib'));
  assert.equal(vb6.qtypes.get('lib.cbase'), 3);
});

test('VB6: sources with no project file link only inside their own repository', () => {
  const scanRepos = (files, repos) => {
    const root = makeProject(files, { repos });
    try { run('scan.mjs', root); return readJson(path.join(root, 'floorplan', '.cache', 'scan.json')); } finally { cleanup(root); }
  };
  const main = crlf(['Attribute VB_Name = "Main"', 'Public Sub Go()', 'Dim x As Object', 'Set x = New CRun', 'End Sub']);
  const crun = crlf(['VERSION 1.0 CLASS', 'BEGIN', '  MultiUse = -1', 'END', 'Attribute VB_Name = "CRun"', 'Public Sub Y()', 'End Sub']);
  // two repositories, neither has a project file: nothing is shared between them
  assert.deepEqual(linksOf(scanRepos({ 'repoA/Main.bas': main, 'repoB/CRun.cls': crun }, ['repoA', 'repoB'])), []);   // today repoA/Main.bas -> repoB/CRun.cls
  // inside one repository the loose files still read each other
  assert.deepEqual(linksOf(scanRepos({ 'repoC/Main.bas': main, 'repoC/CRun.cls': crun, 'repoD/CRun.cls': crun }, ['repoC', 'repoD'])), ['repoC/Main.bas -> repoC/CRun.cls']);
  // files outside any repository (no git at all) keep reading each other, as today
  assert.deepEqual(linksOf(scanOf({ 'Main.bas': main, 'CRun.cls': crun })), ['Main.bas -> CRun.cls']);
});

test('VB6: a local, a parameter or a control with a module\'s name does not link to the module', () => {
  const scan = scanOf({
    'App.vbp': crlf(['Type=Exe', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Module=modUtil; modUtil.bas', 'Form=frmHelp; frmHelp.frm', 'Module=Help; Help.bas', 'Module=Par; Par.bas']),
    'modUtil.bas': crlf(['Attribute VB_Name = "modUtil"', 'Public Sub Run()', 'End Sub']),
    'Help.bas': crlf(['Attribute VB_Name = "Help"', 'Public Sub Show()', 'End Sub']),
    // a local that has a module's name
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Dim modUtil As Object', '  Set modUtil = CreateObject("X.Y")', '  modUtil.Run', 'End Sub']),
    // a parameter that has a module's name
    'Par.bas': crlf(['Attribute VB_Name = "Par"', 'Sub Foo(modUtil As Object)', '  modUtil.Run', 'End Sub']),
    // a control that has a module's name
    'frmHelp.frm': crlf(['VERSION 5.00', 'Begin VB.Form frmHelp', '   Begin VB.TextBox Help', '      Height = 100', '   End', 'End',
      'Attribute VB_Name = "frmHelp"', 'Private Sub Form_Load()', '  Help.Text = "hi"', 'End Sub']),
  });
  assert.deepEqual(linksOf(scan), []);
  // a module name that is not shadowed still links
  const ok = scanOf({
    'App.vbp': crlf(['Type=Exe', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Module=modUtil; modUtil.bas']),
    'modUtil.bas': crlf(['Attribute VB_Name = "modUtil"', 'Public Sub Run()', 'End Sub']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  modUtil.Run', 'End Sub']),
  });
  assert.deepEqual(linksOf(ok), ['Main.bas -> modUtil.bas']);
});

test('VB6: an event, and the parameters of an event or a Declare, are declared names and do not link to a module', () => {
  const proj = crlf(['Type=Exe', 'Name="App"', 'Startup="Sub Main"', 'Module=Main; Main.bas', 'Module=Util; Util.bas', 'Class=CSrc; CSrc.cls']);
  const util = crlf(['Attribute VB_Name = "Util"', 'Public Sub Done()', 'End Sub', 'Public ID As Long', 'Public Sub Notify()', 'End Sub', 'Public hWnd As Long']);
  const main = crlf(['Attribute VB_Name = "Main"', 'Sub Main()', 'End Sub']);
  const links = (...body) => linksOf(scanOf({
    'App.vbp': proj, 'Main.bas': main, 'Util.bas': util,
    'CSrc.cls': crlf(['VERSION 1.0 CLASS', 'BEGIN', 'END', 'Attribute VB_Name = "CSrc"', ...body]),
  }));
  assert.deepEqual(links('Public Event Done(ByVal ID As Long)'), []);
  assert.deepEqual(links('Public Event Done()', 'Sub X()', '  RaiseEvent Done', 'End Sub'), []); // the event's own name
  assert.deepEqual(links('Public Event Notify(ByRef Val As String, Optional ID As Long)'), []);
  assert.deepEqual(links('Public Event Done( _', '   ByVal ID As Long)'), []); // over a continuation
  assert.deepEqual(links('Private Declare Function Foo Lib "user32" (ByVal hWnd As Long, ByVal ID As Long) As Long'), []);
  assert.deepEqual(links('Private Declare Sub Bar Lib "user32" Alias "BarA" (ByVal hWnd As Long)'), []);
  // a real use still links, and a qualified use of the module still does
  assert.deepEqual(links('Sub X()', '  Done', 'End Sub'), ['CSrc.cls -> Util.bas']);
  assert.deepEqual(links('Public Event Done()', 'Sub X()', '  Util.Done', 'End Sub'), ['CSrc.cls -> Util.bas']);
  // the event is a declared name of the file, not a public name of a module
  const { vb6 } = extract(['VERSION 1.0 CLASS', 'BEGIN', 'END', 'Attribute VB_Name = "CSrc"', 'Public Event Done(ByVal ID As Long)', ''].join('\r\n'), 'vb6', 'CSrc.cls');
  assert.ok(vb6.declared.has('done') && vb6.declared.has('id'));
  assert.deepEqual(vb6.pub, []);
});

test('VB6: a type character on a procedure name (Render$) does not stop its parameters being declared', () => {
  const links = (...body) => linksOf(scanOf({
    'App.vbp': crlf(['Type=Exe', 'Module=Main; Main.bas', 'Module=Ids; Ids.bas']),
    'Ids.bas': crlf(['Attribute VB_Name = "Ids"', 'Public ID As Long']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', ...body]),
  }));
  for (const [sig, end] of [['Public Function Render$(ByVal ID As Long)', 'End Function'], ['Public Function Render%(ByVal ID As Long)', 'End Function'], ['Private Function Render#(ByVal ID As Long)', 'End Function'],
    ['Public Function Render$ (ByVal ID As Long)', 'End Function'], ['Public Property Get Name$(ByVal ID As Long)', 'End Property'], ['Public Function Render(ByVal ID As Long)', 'End Function']]) {
    assert.deepEqual(links(sig, end), [], sig);
  }
  // a use of the module's ID that no parameter shadows still links
  assert.deepEqual(links('Public Function Render$()', 'x = ID', 'End Function'), ['Main.bas -> Ids.bas']);
});

test('VB6: one- and two-letter public names link, a Type field is not a use, and a shared short name stays unlinked', () => {
  const app = (extra) => crlf(['Type=Exe', 'Startup="Sub Main"', 'Module=Main; Main.bas', ...extra]);
  const scan = scanOf({
    'App.vbp': app(['Module=Util; Util.bas', 'Module=IO; IO.bas', 'Module=Rec; Rec.bas', 'Module=Other; Other.bas']),
    'Util.bas': crlf(['Attribute VB_Name = "Util"', 'Public Sub Go()', 'End Sub', 'Public ID As Long', 'Public Const Zed = 1']),
    'IO.bas': crlf(['Attribute VB_Name = "IO"', 'Public Sub Read()', 'End Sub']),
    'Rec.bas': crlf(['Attribute VB_Name = "Rec"', 'Public Type T', '  ID As Long', '  Zed As Long', 'End Type']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Main()', '  Go', '  IO.Read', 'End Sub']),
    'Other.bas': crlf(['Attribute VB_Name = "Other"', 'Sub Other(ByVal Go As Long)', '  Dim Zed As Long', '  Zed = Go + ID', 'End Sub']),
  });
  assert.deepEqual(linksOf(scan), ['Main.bas -> IO.bas', 'Main.bas -> Util.bas', 'Other.bas -> Util.bas']);
  assert.deepEqual(scan.edges.find((e) => e.from === 'Other.bas' && e.to === 'Util.bas').names, ['ID']);
  // a Type's fields are declared in its file, and never public names
  const rec = extract(crlf(['Attribute VB_Name = "Rec"', 'Public Type T', '  ID As Long', 'End Type']), 'vb6', 'Rec.bas').vb6;
  assert.ok(rec.declared.has('id'));
  assert.ok(!rec.pub.some((n) => n.toLowerCase() === 'id'));
  // a short name two modules both declare is ambiguous
  const clash = scanOf({
    'App.vbp': app(['Module=A; A.bas', 'Module=B; B.bas']),
    'A.bas': 'Attribute VB_Name = "A"\r\nPublic Sub Go()\r\nEnd Sub\r\n',
    'B.bas': 'Attribute VB_Name = "B"\r\nPublic Sub Go()\r\nEnd Sub\r\n',
    'Main.bas': 'Attribute VB_Name = "Main"\r\nSub Main()\r\n  Go\r\nEnd Sub\r\n',
  });
  assert.deepEqual(linksOf(clash), []);
});

test('VB6: a name in a comment or string, a shadowing local and a parameter are not links', () => {
  const links = linksOf(scanOf(PROJECTS));
  assert.ok(!links.includes('frm/frmMain.frm -> cls/CLog.cls'), 'CLog is only in a comment and a string');
  assert.ok(!links.includes('frm/frmMain.frm -> mod/ModMain.bas'), 'ModMain.Boot is inside a string');
  // CLog takes `Formatted` as a parameter, so it is not a call to modHelpers.Formatted
  assert.ok(!links.some((l) => l.startsWith('cls/CLog.cls')), links.join('\n'));
  // frmMain declares its own `Log`, which shadows modHelpers' public Log (the Formatted call still links)
  const edge = scanOf(PROJECTS).edges.find((e) => e.from === 'frm/frmMain.frm' && e.to === 'mod/modhelpers.bas');
  assert.deepEqual(edge.names, ['Formatted']);
});

test("VB6: a file no project lists may use its folder's project files, but no project file links to it", () => {
  const { scan, out } = scanOut(PROJECTS);
  const links = linksOf(scan);
  assert.ok(links.includes('cls/CUnlisted.cls -> cls/CLog.cls'));
  assert.ok(links.includes('cls/CUnlisted.cls -> mod/modhelpers.bas'));
  assert.ok(!links.some((l) => l.endsWith('-> cls/CUnlisted.cls')));
  assert.deepEqual(scan.vb6.unlisted, ['cls/CUnlisted.cls']);
  assert.match(out, /NOT IN ANY PROJECT\s+1/);
});

test('VB6: a project links to the files it lists, and starts at Sub Main or at a form', () => {
  const { scan, out } = scanOut(PROJECTS);
  const proj = scan.edges.filter((e) => e.via === 'project').map((e) => `${e.from} -> ${e.to}`);
  assert.ok(proj.includes('App.vbp -> frm/frmMain.frm'));
  assert.ok(proj.includes('App.vbp -> cls/CReadyMsg.cls'));
  assert.deepEqual(scan.vb6.projects.map((p) => [p.path, p.startupFile]).sort(), [['App.vbp', 'mod/ModMain.bas'], ['other/Other.vbp', 'other/frmMain.frm']]);
  const entries = out.slice(out.indexOf('ENTRYPOINT'), out.indexOf('IMPORT EDGES'));
  for (const p of ['App.vbp', 'mod/ModMain.bas', 'other/Other.vbp', 'other/frmMain.frm']) assert.ok(entries.includes(p), p);
});

test('VB6: a project that lists a missing file says so, and stdole is not an external package', () => {
  const { scan, out } = scanOut({
    'P.vbp': crlf(['Type=Exe', 'Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\WINDOWS\\system32\\stdole2.tlb#OLE Automation', 'Reference=*\\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\\Windows\\System32\\scrrun.dll#Microsoft Scripting Runtime', 'Form=Gone.frm', 'Module=M; M.bas']),
    'M.bas': 'Attribute VB_Name = "M"\r\nPublic Sub Main()\r\nEnd Sub\r\n',
  });
  assert.deepEqual(scan.externals.map((e) => e.id), ['com:scrrun.dll']);
  assert.deepEqual(scan.vb6.projects[0].missing, ['Gone.frm']);
  assert.match(out, /1 file\(s\) that aren't there: Gone\.frm/);
});

test('VB6: a name two files share inside one project is left unlinked rather than guessed', () => {
  const links = linksOf(scanOf({
    'P.vbp': crlf(['Type=Exe', 'Module=A; A.bas', 'Module=B; B.bas', 'Class=C; C.cls']),
    'A.bas': 'Attribute VB_Name = "A"\r\nPublic Sub Same()\r\nEnd Sub\r\n',
    'B.bas': 'Attribute VB_Name = "B"\r\nPublic Sub Same()\r\nEnd Sub\r\n',
    'C.cls': 'Attribute VB_Name = "C"\r\nPublic Sub Go()\r\n    Same\r\nEnd Sub\r\n',
  }));
  assert.deepEqual(links, []);
});

test('VB6: a .vbg group links to its projects', () => {
  const scan = scanOf({
    'All.vbg': crlf(['VBGROUP 5.0', 'StartupProject=a\\A.vbp', 'Project=a\\A.vbp']),
    'a/A.vbp': crlf(['Type=Exe', 'Module=M; M.bas']),
    'a/M.bas': 'Attribute VB_Name = "M"\r\nPublic Sub Main()\r\nEnd Sub\r\n',
  });
  assert.ok(scan.edges.some((e) => e.from === 'All.vbg' && e.to === 'a/A.vbp' && e.via === 'project'));
});

test('VB6: a .vbg group links to its StartupProject too, once per project, and skips one that is not scanned', () => {
  const main = (n) => `Attribute VB_Name = "${n}"\r\nPublic Sub Main()\r\nEnd Sub\r\n`;
  const groupEdges = (scan) => scan.edges.filter((e) => e.from === 'All.vbg');

  // the startup project is listed only under StartupProject=
  const { scan, out } = scanOut({
    'All.vbg': crlf(['VBGROUP 5.0', 'StartupProject=a\\A.vbp', 'Project=b\\B.vbp']),
    'a/A.vbp': crlf(['Type=Exe', 'Module=M; M.bas']),
    'b/B.vbp': crlf(['Type=Exe', 'Module=N; N.bas']),
    'a/M.bas': main('M'),
    'b/N.bas': main('N'),
  });
  assert.deepEqual(groupEdges(scan).map((e) => e.to).sort(), ['a/A.vbp', 'b/B.vbp']);
  assert.ok(groupEdges(scan).every((e) => e.via === 'project'));

  // the same project under both keys gives one edge (the scan merges repeats into a count, so none is left to count)
  const both = scanOf({
    'All.vbg': crlf(['VBGROUP 5.0', 'StartupProject=a\\A.vbp', 'Project=a\\A.vbp']),
    'a/A.vbp': crlf(['Type=Exe', 'Module=M; M.bas']),
    'a/M.bas': main('M'),
  });
  const dup = groupEdges(both).filter((e) => e.to === 'a/A.vbp');
  assert.equal(dup.length, 1);
  assert.equal(dup[0].count, undefined);

  // a StartupProject= that names a file that is not scanned adds no edge and raises no error
  const missing = scanOf({
    'All.vbg': crlf(['VBGROUP 5.0', 'StartupProject=gone\\G.vbp', 'Project=a\\A.vbp']),
    'a/A.vbp': crlf(['Type=Exe', 'Module=M; M.bas']),
    'a/M.bas': main('M'),
  });
  assert.deepEqual(groupEdges(missing).map((e) => e.to), ['a/A.vbp']);

  // the group stays an entry point
  assert.ok(out.slice(out.indexOf('ENTRYPOINT'), out.indexOf('IMPORT EDGES')).includes('All.vbg'));
});

test('VB6: a ReDim of an array another module declares still links to that module', () => {
  const linkOf = (stmts) => linksOf(scanOf({
    'P.vbp': crlf(['Type=Exe', 'Module=State; State.bas', 'Module=Main; Main.bas', 'Name="App"']),
    'State.bas': crlf(['Attribute VB_Name = "State"', 'Public Items() As Long']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Sub Go()', ...stmts, 'End Sub']),
  }));
  for (const stmt of ['ReDim Items(10)', 'ReDim Preserve Items(10)', 'ReDim State.Items(10)', 'ReDim Preserve State.Items(10)']) {
    assert.deepEqual(linkOf([`    ${stmt}`]), ['Main.bas -> State.bas'], stmt); // today: no link
  }
  // an array the procedure declares itself is its own
  assert.deepEqual(linkOf(['    Dim Items() As Long', '    ReDim Items(10)']), []);
  assert.deepEqual(linkOf(['    Static Items() As Long', '    ReDim Items(10)']), []);
});

// ---------- health ----------

test('VB6: connection string passwords are found; a password built at run time and commented lines are not', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  assert.equal(issues('Const CN = "Provider=SQLOLEDB;Server=db1;Database=x;User Id=sa;Password=Sup3rS3cret!"').length, 1);
  assert.equal(issues('Const CN = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\data\\a.mdb;Jet OLEDB:Database Password=hunter2secret"').length, 1);
  assert.equal(issues('cn = "Provider=SQLOLEDB;Server=db1;Pwd=" & sPwd & ";"').length, 0);
  assert.equal(issues("' sPassword = \"hunter2secret\"\r\nRem sPassword = \"hunter2secret\"").length, 0);
  assert.equal(issues('sPassword = "hunter2secret"').length, 1);
  // the password can come before the server, or the string can be an ODBC one
  assert.equal(issues('cn = "Provider=SQLOLEDB.1;Password=Sup3rS3cret!;User ID=sa;Initial Catalog=x;Data Source=db1"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=" & sPwd').length, 0);
  // a commented-out connection string is dead code
  assert.equal(issues('\' cn = "Provider=SQLOLEDB;Server=db1;User Id=sa;Password=Sup3rS3cret!"').length, 0);
  assert.equal(issues('cn = "Provider=SQLOLEDB;Server=db1;User Id=sa;Password=Sup3rS3cret!"').length, 1);
  const shown = JSON.stringify(issues('Const CN = "Provider=SQLOLEDB;Server=db1;User Id=sa;Password=Sup3rS3cret!"'));
  assert.ok(!shown.includes('Sup3rS3cret'));
});

test('VB6: a short literal before a connection string on the same line does not hide its password', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  const what = 'a database password inside a connection string';
  // a short literal before the connection string, on the same line
  const one = issues('MsgBox "ok" : cn.ConnectionString = "DSN=orders;UID=sa;PWD=Sup3rS3cret!"');
  assert.equal(one.length, 1);
  assert.equal(one[0].what, what);
  assert.equal(issues('x = "" : cn.ConnectionString = "DSN=orders;UID=sa;PWD=Sup3rS3cret!"').length, 1);
  // guards: an even number of short quotes, and escaped quotes in an earlier literal
  assert.equal(issues('MsgBox "a" & "b" : cn = "Provider=SQLOLEDB;Server=db1;Password=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "x""y" & ";" & "DSN=orders;UID=sa;PWD=Sup3rS3cret!"').length, 1);
  // must stay quiet
  assert.equal(issues('MsgBox "ok" : cn = "DSN=orders;UID=sa;PWD=" & sPwd').length, 0);
  assert.equal(issues('MsgBox "ok" : x = "hello world, nothing here"').length, 0);
  // the reported line is the line of the literal that holds the password; the password is never shown
  const two = issues('x = 1\r\nMsgBox "ok" : cn = "DSN=orders;UID=sa;PWD=Sup3rS3cret!"');
  assert.equal(two.length, 1);
  assert.equal(two[0].line, 2);
  assert.ok(!JSON.stringify(one).includes('Sup3rS3cret'));
});

test('VB6: a connection string built from literals joined with & or + (and line continuations) is read as one string', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  const what = 'a database password inside a connection string';
  assert.equal(issues('cn = "DSN=orders;UID=sa;" & "PWD=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;" + "PWD=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;" & "UID=sa;" & "PWD=Sup3rS3cret!" & ";"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "Provider=SQLOLEDB;" & _\r\n "Data Source=db1;" & _\r\n "Password=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;" _\r\n   & "PWD=Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=" & "Sup3rS3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=Sup3r" & _\r\n   "S3cret!"').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;" & "PWD=Sup3rS3cret!"')[0].what, what);
  // one finding, on the line that holds the password
  assert.equal(issues('x = 1\r\ncn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!"')[0].line, 3);
  assert.equal(issues('cn = "DSN=orders;UID=sa;" _\r\n   & "PWD=Sup3rS3cret!"')[0].line, 2);
  assert.equal(issues('x = 1\r\ncn = "DSN=orders;UID=sa;PWD=" & _\r\n   "Sup3rS3cret!"')[0].line, 3);
  // must stay quiet (variables, other statements, unrelated literals)
  assert.equal(issues('cn = "DSN=orders;UID=sa;" & "PWD=" & sPwd').length, 0);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=" & sPwd & ";x=1"').length, 0);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=" & _\r\n   sPwd').length, 0);
  assert.equal(issues('a = "DSN=orders;UID=sa;"\r\nb = "PWD=Sup3rS3cret!"').length, 0);
  assert.equal(issues('a = "DSN=orders;UID=sa;" : b = "PWD=Sup3rS3cret!"').length, 0);
  assert.equal(issues('Foo "DSN=orders;UID=sa;", "PWD=Sup3rS3cret!"').length, 0);
  assert.equal(issues('cn = "DSN=x;UID=sa;" & sPart & "PWD=Sup3rS3cret!"').length, 0);
  assert.equal(issues("' cn = \"DSN=orders;UID=sa;\" & \"PWD=Sup3rS3cret!\"").length, 0);
  // the password is never shown, and maskSecrets hides it even on a continuation line
  const found = issues('cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!"');
  assert.ok(!JSON.stringify(found).includes('Sup3rS3cret'));
  for (const src of [
    'cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!"',
    'cn = "DSN=orders;UID=sa;" _\r\n   & "PWD=Sup3rS3cret!"',
    'cn = "DSN=orders;UID=sa;PWD=Sup3r" & _\r\n   "S3cret!"',
    'cn = "DSN=orders;UID=sa;PWD=Sup3r" & _\r\n   "S3c" & _\r\n   "ret!"',
    'cn = "DSN=orders;UID=sa;PWD=" & _\r\n   "Sup3rS3cret!"',
    'cn = "DSN=orders;UID=sa;" & "PWD=Sup3rS3cret!"',
  ]) assert.ok(!/Sup3r|S3c|ret!/.test(maskSecrets(src, vb6File)), src);
});

test('VB6: a quoted connection string password (PWD=""x;y"" or PWD=\'x;y\') is read whole, found and hidden', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  // wanted 1
  assert.equal(issues('cn = "Provider=SQLOLEDB;Password=""Sup3r;S3cret!"";Data Source=db1"').length, 1);
  assert.equal(issues('cn = "Provider=SQLOLEDB;Data Source=db1;Password=""Sup3rS3cret!"""').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=""Sup3r;S3cret!"""').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=\'Sup3r;S3cret!\'"').length, 1);
  // quoted and joined
  assert.equal(issues('cn = "DSN=orders;UID=sa;" & "PWD=""Sup3r;S3cret!"""').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=""Sup3r;S3cret!"""')[0].line, 2);
  // must stay quiet
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD="""";x=1"').length, 0); // empty quoted value
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=\'\';x=1"').length, 0); // empty quoted value, single quotes
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=""your password"""').length, 0); // placeholder
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=""" & sPwd & """"').length, 0); // built at run time
  // a single-quoted value is judged as a whole: the part before the ";" alone ('abc) is too short to be a password
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=\'abc;Sup3rS3cret!\'"').length, 1);
  // unquoted passwords and the Jet one are read as before
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=Sup3rS3cret!;x=1"').length, 1);
  assert.equal(issues('cn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=a.mdb;Jet OLEDB:Database Password=hunter2secret"').length, 1);
  // never shown, always hidden
  const quoted = 'cn = "Provider=SQLOLEDB;Password=""Sup3r;S3cret!"";Data Source=db1"';
  assert.ok(!/Sup3r|S3cret/.test(JSON.stringify(issues(quoted))));
  assert.ok(!/Sup3r|S3cret/.test(maskSecrets(quoted, vb6File)));
  for (const src of [
    'cn = "DSN=orders;UID=sa;PWD=""Sup3r;S3cret!"""',
    'cn = "DSN=orders;UID=sa;PWD=\'Sup3r;S3cret!\'"',
    'cn = "DSN=orders;UID=sa;" & "PWD=""Sup3r;S3cret!"""',
    'cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=""Sup3r;S3cret!"""',
  ]) assert.ok(!/Sup3r|S3cret/.test(maskSecrets(src, vb6File)), src);
});

test('VB6: joined literals keep every password found, even two in one run, a long run, or one with an apostrophe', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  // two connection strings chained together: both passwords are found and hidden
  const two = 'a = "DSN=a;UID=sa;PWD=Sup3rS3cret!" & _\r\n "DSN=b;UID=sa;PWD=Hunter2xyzzy!"';
  assert.deepEqual(issues(two).map((i) => i.line), [1, 2]);
  assert.ok(!/Sup3r|Hunter2/.test(maskSecrets(two, vb6File)));
  // a connection string chained to a long text (once more than the old 600 characters) is found on the line where its password is
  const long = 'a = "' + 'x'.repeat(590) + '" & _\r\n "DSN=a;UID=sa;PWD=Sup3rS3cret!"';
  assert.deepEqual(issues(long).map((i) => i.line), [2]);
  assert.ok(!/Sup3r/.test(maskSecrets(long, vb6File)));
  // a password with an apostrophe in it is hidden on its continuation line too
  for (const src of ['cn = "DSN=orders;UID=sa;PWD=Sup3r" & _\r\n "S3c\'ret!"', 'cn = "DSN=orders;UID=sa;PWD=\'Sup3r" & _\r\n ";S3cret!\'"']) {
    assert.equal(issues(src).length, 1, src);
    assert.ok(!/Sup3r|S3c|ret!/.test(maskSecrets(src, vb6File)), src);
  }
});

test('VB6: very long joined connection strings are read in linear time', () => {
  const t0 = Date.now();
  const chain = 'x = ' + '"Server=a;" & '.repeat(30000) + '"z"';
  const lines = 'x = "Server=a;" & _\r\n' + ' "Server=a;" & _\r\n'.repeat(100000) + ' "z"';
  assert.equal(findIssues(chain, vb6File).filter((i) => i.k === 'secret').length, 0);
  assert.equal(findIssues(lines, vb6File).filter((i) => i.k === 'secret').length, 0);
  assert.ok(Date.now() - t0 < 2000, `took ${Date.now() - t0} ms`);
});

test('VB6: a numbered or trailing comment is not live code for Health, but masking still reads it', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  const cn = '"DSN=orders;UID=sa;PWD=Sup3rS3cret!"';
  // a comment after a line number or a statement was read as code
  assert.equal(issues(`100 ' cn = ${cn}`).length, 0);
  assert.equal(issues(`100 Rem cn = ${cn}`).length, 0);
  assert.equal(issues('100 Rem sPassword = "Sup3rS3cret!"').length, 0);
  assert.equal(issues(`x = 1 ' cn = ${cn}`).length, 0);
  assert.equal(issues(`x = 1 : Rem cn = ${cn}`).length, 0);
  assert.equal(issues('sPassword = "x" \' sPwd = "Sup3rS3cret!"').length, 0);
  // live code, and an apostrophe inside a literal, stay found
  assert.equal(issues(`100 cn = ${cn}`).length, 1);
  assert.equal(issues('100 sPassword = "Sup3rS3cret!"').length, 1);
  assert.equal(issues(`x = 1 : cn = ${cn}`).length, 1);
  assert.equal(issues(`cn = ${cn} ' the live one`).length, 1);
  assert.equal(issues('sPassword = "Sup3rS3cret!" \' the live one').length, 1);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=it\'s#S3cret"').length, 1);
  assert.equal(issues(`Remote = ${cn}`).length, 1);
  // masking still hides the string, comment or not
  for (const src of [`100 ' cn = ${cn}`, `100 Rem cn = ${cn}`, `x = 1 ' cn = ${cn}`, `x = 1 : Rem cn = ${cn}`]) assert.ok(!maskSecrets(src, vb6File).includes('Sup3rS3cret'), src);
});

test('VB6: masking hides a password in a commented-out connection string, Health does not report it', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  const cn = '"DSN=orders;UID=sa;PWD=Sup3rS3cret!"';
  for (const src of [`' cn = ${cn}`, `Rem cn = ${cn}`, `100 ' cn = ${cn}`, `100 Rem cn = ${cn}`, `x = 1 ' cn = ${cn}`, `    ' cn = ${cn}`]) {
    assert.ok(!maskSecrets(src, vb6File).includes('Sup3rS3cret'), src);
    assert.equal(issues(src).length, 0, src);
  }
  assert.equal(maskSecrets(`' cn = ${cn}`, vb6File), `' cn = "«hidden»"`);
  // nothing to hide: returned as it is
  assert.equal(maskSecrets("' opens the connection to the orders database", vb6File), "' opens the connection to the orders database");
  // masking does not judge the value, so a placeholder is hidden too (Health still does not report it)
  assert.equal(maskSecrets(`' cn = "DSN=orders;UID=sa;PWD=<password>"`, vb6File), `' cn = "«hidden»"`);
});

test('VB6: a line with one hidden value still has its other connection string passwords hidden', () => {
  const hidden = (src, ...parts) => { const m = maskSecrets(src, vb6File); for (const p of parts) assert.ok(!m.includes(p), `${p} left in ${JSON.stringify(m)}`); return m; };
  hidden('sPassword = "Sup3rS3cret!" : cn = "DSN=orders;UID=sa;PWD=An0therS3cret!"', 'Sup3rS3cret', 'An0therS3cret');
  hidden('cn = "DSN=orders;UID=sa;PWD=An0therS3cret!" : ApiKey = "abcDEF123456ghiJKL"', 'An0therS3cret');
  hidden('cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!" : sPassword = "Zq7!mK2xQw"', 'Sup3rS3cret', 'Zq7!mK2xQw');
  // a commented-out connection string on a line that already holds a hidden value
  hidden('sPassword = "Sup3rS3cret!" \' cn = "DSN=orders;UID=sa;PWD=An0therS3cret!"', 'Sup3rS3cret', 'An0therS3cret');
  // stable, and nothing else is touched
  const once = maskSecrets('sPassword = "Sup3rS3cret!" : cn = "DSN=orders;UID=sa;PWD=An0therS3cret!"', vb6File);
  assert.equal(maskSecrets(once, vb6File), once);
  assert.equal(maskSecrets('x = 1 : Call Log("done")', vb6File), 'x = 1 : Call Log("done")');
  // a line whose literals are all hidden already is left as it is: code before the value is not a value
  assert.equal(maskSecrets('x = 1 : sPassword = "Sup3rS3cret!"', vb6File), 'x = 1 : sPassword = "«hidden»"');
  assert.equal(maskSecrets('Label: sPassword = "Sup3rS3cret!"', vb6File), 'Label: sPassword = "«hidden»"');
  // another language keeps its behavior
  const js = { path: 'a.js', lang: 'javascript', category: 'code' };
  const line = 'const password = "Sup3rS3cret!", other = "keep me";';
  assert.equal(maskSecrets(line, js), maskSecrets(maskSecrets(line, js), js));
});

test('VB6: a connection string over 600 characters is found and hidden, whether one literal or joined', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  const pad = 'a=b;'.repeat(150);
  for (const src of [
    `cn = "DSN=orders;UID=sa;${pad}PWD=Sup3rS3cret!"`,
    `cn = "DSN=orders;UID=sa;" & "${pad}" & "PWD=Sup3rS3cret!"`,
    `cn = "DSN=orders;UID=sa;" & _\r\n   "${pad}" & _\r\n   "PWD=Sup3rS3cret!"`,
    `cn = "Provider=SQLOLEDB;" & "${pad}" & "Password=Sup3rS3cret!"`,
  ]) {
    assert.equal(issues(src).length, 1, src.slice(0, 50));
    assert.equal(issues(src)[0].what, 'a database password inside a connection string');
    assert.ok(!maskSecrets(src, vb6File).includes('Sup3rS3cret'), src.slice(0, 50));
    assert.ok(!JSON.stringify(issues(src)).includes('Sup3rS3cret'));
  }
  assert.equal(issues(`cn = "Server=a;${pad}" & sPwd`).length, 0);
  assert.equal(issues(`cn = "${pad}PWD=Sup3rS3cret!"`).length, 0); // no connection setting in it
  // bounded: runs just under the limit (decoded about 19600 and 18000 characters) made of many literals that each hold a password, one literal of that size, and the same shapes just over the limit
  const t0 = Date.now();
  const many = (n) => 'cn = "Server=a;" & ' + '"x;PWD=Zq7!mK2x" & '.repeat(n) + '"z"';
  const one = (n) => 'cn = "Server=a;' + ';PWD=Zq7!mK2x'.repeat(n) + '"';
  const hollow = 'cn = "Server=a;" & ' + '"" & '.repeat(40000) + '"x;PWD=Zq7!mK2x" & '.repeat(1400) + '"z"'; // empty literals add no length, so the bound does not limit them
  for (const src of [many(1400), one(1500), many(1600), one(1800), hollow]) { findIssues(src, vb6File); maskSecrets(src, vb6File); }
  assert.ok(Date.now() - t0 < 2000, `took ${Date.now() - t0} ms`);
});

test('VB6: a quoted connection string password with a space is found and hidden', () => {
  const issues = (src) => findIssues(src, vb6File).filter((i) => i.k === 'secret');
  const dq = 'cn = "DSN=orders;UID=sa;PWD=""Sup3r S3cret!"""';
  const sq = "cn = \"DSN=orders;UID=sa;PWD='Sup3r S3cret!'\"";
  for (const src of [dq, sq]) {
    assert.equal(issues(src).length, 1, src);
    assert.equal(issues(src)[0].what, 'a database password inside a connection string');
    assert.ok(!/Sup3r|S3cret/.test(maskSecrets(src, vb6File)), src);
    assert.ok(!JSON.stringify(issues(src)).includes('Sup3r'));
  }
  // prose, placeholders and unquoted values with spaces stay quiet
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=""please enter it"""').length, 0);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=""your password here"""').length, 0);
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=Sup3r S3cret!"').length, 0);
  // a quoted password without a space is found as before
  assert.equal(issues('cn = "DSN=orders;UID=sa;PWD=""Sup3rS3cret!"""').length, 1);
});

test('VB6: a long run of spaces after & or + is read in linear time', () => {
  const t0 = Date.now();
  for (const tail of [' '.repeat(80000), ' \t'.repeat(40000)]) {
    findIssues('x = "a" &' + tail, vb6File);
    findIssues('x = "a" +' + tail + 'y', vb6File);
    findIssues('x = "a"' + tail + '&' + tail, vb6File); // spaces before the operator too
    maskSecrets('x = "a" &' + tail, vb6File);
  }
  findIssues('x = "a" &' + ' '.repeat(40000) + '_' + ' '.repeat(40000), vb6File);
  assert.ok(Date.now() - t0 < 2000, `took ${Date.now() - t0} ms`);
});

test('VB6: a project file is something to run (never "unused"), and a very large VB6 file is flagged', () => {
  assert.ok(findIssues('Type=Exe\r\n', { path: 'App.vbp', lang: 'vb6', category: 'code' }).some((i) => i.k === 'runnable'));
  assert.ok(findIssues('Type=Group\r\n', { path: 'All.vbg', lang: 'vb6', category: 'code' }).some((i) => i.k === 'runnable'));
  assert.ok(!findIssues('Public Sub A()\r\nEnd Sub\r\n', vb6File).some((i) => i.k === 'runnable'));

  const big = 'Attribute VB_Name = "Big"\r\n' + 'Public Sub S()\r\nEnd Sub\r\n'.repeat(600);
  const root = makeProject({
    'App.vbp': crlf(['Type=Exe', 'Module=Big; Big.bas', 'Module=Small; Small.bas', 'Startup="Sub S"']),
    'Big.bas': big,
    'Small.bas': 'Attribute VB_Name = "Small"\r\nPublic Sub T()\r\nEnd Sub\r\n',
  }, { arch: { project: { name: 'Demo', summary: 'A small program.', entrypoints: ['App.vbp'] }, nodes: [{ id: 'app', label: 'Program', kind: 'service', summary: 'The program.', paths: ['**'] }] } });
  try {
    run('scan.mjs', root);
    run('build.mjs', root, '--no-claude-md');
    const text = JSON.stringify(readGraph(root).health.issues);
    assert.match(text, /very large/);
    assert.match(text, /Big\.bas/);
    assert.ok(!/App\.vbp/.test(text), text);
  } finally { cleanup(root); }
});

// ---------- the map ----------

test('VB6: a build with no "include" maps the code, and a com: package gathers the libraries it names', () => {
  const root = makeProject({
    'App.vbp': crlf(['Type=Exe', 'Reference=*\\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\\Windows\\System32\\scrrun.dll#Microsoft Scripting Runtime', 'Module=Main; Main.bas', 'Class=CRun; CRun.cls', 'Startup="Sub Main"']),
    'Main.bas': crlf(['Attribute VB_Name = "Main"', 'Public Sub Main()', '    Dim r As New CRun', 'End Sub']),
    'CRun.cls': crlf(['VERSION 1.0 CLASS', 'BEGIN', 'END', 'Attribute VB_Name = "CRun"', 'Public Sub Go()', 'End Sub']),
  });
  try {
    run('scan.mjs', root);
    writeJson(path.join(root, 'floorplan', 'architecture.json'), {
      project: { name: 'Demo', summary: 'A small Visual Basic 6 program.', entrypoints: ['Main.bas', 'App.vbp'] },
      nodes: [
        { id: 'app', label: 'Program', kind: 'service', summary: 'The program.', paths: ['**'] },
        { id: 'scripting', label: 'Scripting runtime', kind: 'external', summary: 'Windows scripting library.', packages: ['com:scrrun.dll'] },
      ],
    });
    const out = run('build.mjs', root, '--no-claude-md');
    assert.ok(!/matches no/.test(out), out);
    const g = readGraph(root);
    assert.ok(g.links.some((l) => l.b === 'n:scripting'), JSON.stringify(g.links));
    assert.ok(g.links.some((l) => l.a === 'f:Main.bas' && l.b === 'f:CRun.cls'));
    assert.equal(g.files.find((f) => f.p === 'Main.bas').l, 'vb6');
  } finally { cleanup(root); }
});

// ---------- hostile input ----------

test('VB6: pathological text is read in linear time', () => {
  const cases = {
    quotes: '"'.repeat(512 * 1024),
    apostrophes: "' ".repeat(256 * 1024),
    continuations: 'x = 1 + _\r\n'.repeat(40000),
    colons: ':'.repeat(512 * 1024),
    words: 'New '.repeat(128 * 1024),
    unclosedBegin: 'VERSION 5.00\r\n' + 'Begin VB.Form F\r\n'.repeat(30000),
    commas: 'Public ' + 'a, '.repeat(150000) + 'b As Long',
    brackets: 'Public Sub P(' + '('.repeat(200000),
    dots: 'a' + '.b'.repeat(200000),
    // long comment lines above a declaration are read for their description
    spacesInComment: "'" + ' '.repeat(100000) + 'x\r\nPublic Sub A()\r\nEnd Sub\r\n',
    tagsInComment: "' " + '<a'.repeat(100000) + '\r\nPublic Sub A()\r\nEnd Sub\r\n',
    tagsInHeader: "' " + '<a'.repeat(100000) + '\r\n\r\nPublic Sub A()\r\nEnd Sub\r\n',
    sameName: 'Public Sub A()\r\nEnd Sub\r\n'.repeat(30000),
  };
  for (const [name, src] of Object.entries(cases)) {
    for (const p of ['Evil.bas', 'Evil.frm', 'Evil.vbp']) {
      const t = performance.now();
      extract(src, 'vb6', p);
      const ms = performance.now() - t;
      assert.ok(ms < 2000, `${name} ${p}: ${Math.round(ms)} ms`);
    }
  }
});

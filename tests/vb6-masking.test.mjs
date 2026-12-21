// Visual Basic 6 masking: what maskSecrets hides from worksheets and the map does not depend on what Health reports.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { lib, makeProject, run, cleanup, readJson } from './helpers.mjs';

const { findIssues, maskSecrets } = await lib('health.mjs');

const crlf = (lines) => lines.join('\r\n') + '\r\n';
const vb = (p = 'mod/Db.bas') => ({ path: p, lang: 'vb6', category: 'code' });
const secrets = (src, p) => findIssues(src, vb(p)).filter((i) => i.k === 'secret').length;
const masked = (src, p) => maskSecrets(src, vb(p));
const leaks = (src, needle, p) => masked(src, p).includes(needle);

test('VB6 masking: a braced or quote-escaped password is hidden whole (#31)', () => {
  for (const src of [
    'cn = "Provider=SQLOLEDB;Data Source=db1;UID=sa;PWD={Sup3r;S3cret!}"',
    'cn = "Provider=SQLOLEDB;Data Source=db1;UID=sa;PWD={Sup3r}}S3cret!}"',
    'cn = "DSN=orders;UID=sa;PWD=""Sup3r""""S3cret"""""',
    'cn = "DSN=orders;UID=sa;PWD=\'Sup3r\'\'S3cret!\'"',
  ]) assert.ok(!leaks(src, 'S3cret'), src); // today: S3cret is left in all four
});

test('VB6 masking: a commented-out connection string over two lines is hidden, Health does not report it (#32)', () => {
  for (const src of [
    '\' cn = "DSN=orders;UID=sa;" & _\r\n\'   "PWD=Sup3rS3cret!"',
    'Rem cn = "DSN=orders;UID=sa;" & _\r\nRem "PWD=Sup3rS3cret!"',
    '\' cn = "DSN=orders;UID=sa;" & _\r\n\'   "x=1;" & _\r\n\'   "PWD=Sup3rS3cret!"', // a comment marker on every continuation line
  ]) {
    assert.ok(!leaks(src, 'Sup3rS3cret'), src); // today: left in
    assert.equal(secrets(src), 0, src);
  }
  // code that is not commented out is unchanged by this
  assert.ok(!leaks('cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!"', 'Sup3rS3cret'));
});

test('VB6 masking: a connection string in a test, sample or example file is hidden, and not reported (#33)', () => {
  const src = 'cn = "DSN=orders;UID=sa;PWD=Sup3rS3cret!"';
  for (const p of ['tests/Db.bas', 'samples/Db.bas', 'examples/Db.bas', 'mod/Db.sample.bas', 'docs/Db.bas']) {
    assert.ok(!leaks(src, 'Sup3rS3cret', p), p); // today: left in
    assert.equal(secrets(src, p), 0, p);          // unchanged: Health keeps its test and example exclusion
  }
});

test('VB6 masking: a password starting with $, % or & is hidden and reported, a variable is neither (#34)', () => {
  for (const pw of ['$Zq7!mK2xQw', '%Zq7!mK2xQw', '&Zq7!mK2xQw']) {
    const src = `cn = "DSN=orders;UID=sa;PWD=${pw}"`;
    assert.ok(!leaks(src, 'Zq7!mK2xQw'), src);   // today: left in
    assert.equal(secrets(src), 1, src);            // today: 0
    assert.ok(!JSON.stringify(findIssues(src, vb())).includes('Zq7!'), 'the finding never shows the value');
  }
  // a variable handed along, a hash and a format placeholder are not passwords
  for (const pw of ['$DB_PASSWORD', '%DB_PASSWORD%', '$(DbPassword)', '$2b$12$abcdefghijklmnopqrstuv', '%s', '{0}']) {
    assert.equal(secrets(`cn = "DSN=orders;UID=sa;PWD=${pw}"`), 0, pw);
  }
});

test('VB6 masking: a joined password assignment is hidden on every line (#35)', () => {
  const src = 'sPassword = "DSN=orders;UID=sa;PWD=Sup3r" & _\r\n    "S3cret!"';
  assert.ok(!leaks(src, 'S3cret'));  // today: S3cret! is left in
  assert.ok(!leaks(src, 'Sup3r'));
  // a secret name alone is enough: every literal of the run goes
  assert.ok(!leaks('sPassword = "Sup3r" & _\r\n    "S3cret!"', 'S3cret'));
  assert.equal(masked('sPassword = "Sup3r" & _\r\n    "S3cret!"'), 'sPassword = "«hidden»" & _\r\n    "«hidden»"');
});

test('VB6 masking: a password with an apostrophe in a quoted literal is hidden (#36)', () => {
  assert.ok(!leaks('sPassword = "Sup3r\'S3cret!"', 'S3cret')); // today: left in
  assert.ok(!leaks('Const PASSWORD = "Sup3r\'S3cret!"', 'S3cret'));
  assert.ok(!leaks('Call Login(User:="sa", Password:="Sup3r\'S3cret!")', 'S3cret'));
  assert.equal(masked('sPassword = "Sup3r\'S3cret!" \' the password'), 'sPassword = "«hidden»" \' the password');
});

test('VB6 masking: a connection string for the local machine is hidden and not reported (#37), a remote one is both', () => {
  for (const host of ['Server=localhost', 'Server=127.0.0.1', 'Server=.', 'Data Source=(local)', 'Data Source=(localdb)\\MSSQLLocalDB', 'Server=tcp:localhost,1433', 'Data Source=.\\SQLEXPRESS']) {
    const src = `cn = "Provider=SQLOLEDB;${host};UID=sa;PWD=Sup3rS3cret!"`;
    assert.equal(secrets(src), 0, host);                       // today: 1
    assert.ok(!leaks(src, 'Sup3rS3cret'), host);               // masked all the same
  }
  for (const src of [
    'cn = "Provider=SQLOLEDB;Server=db1.corp;UID=sa;PWD=Sup3rS3cret!"',
    'cn = "Provider=SQLOLEDB;Server=db;UID=sa;PWD=Sup3rS3cret!"',                 // only this machine is exempt: a server that is called db, database or postgres is not
    'cn = "Provider=SQLOLEDB;Data Source=database;UID=sa;PWD=Sup3rS3cret!"',
    'cn = "DSN=orders;UID=sa;PWD=Sup3rS3cret!"',                                  // no host named: reported as before
    'cn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\data\\a.mdb;Jet OLEDB:Database Password=hunter2secret"',
    'cn = "Server=localhost;UID=sa;PWD=Sup3rS3cret!" & "Server=prod1;UID=sa;PWD=An0therS3cret!"', // the nearest host before each password counts
  ]) assert.equal(secrets(src), 1, src);
});

test('VB6 masking: placeholders are hidden too, and code with nothing to hide is returned as it is', () => {
  assert.equal(masked('\' cn = "DSN=orders;UID=sa;PWD=<password>"'), '\' cn = "«hidden»"'); // masking does not judge the value
  for (const src of [
    'cn = "DSN=orders;UID=sa;PWD=" & sPwd',
    'cn = "Provider=SQLOLEDB;Server=db1;Password=" & sPwd & ";"',
    'If InStr(cn, "Password=") > 0 Then Exit Sub',
    'lblPassword.Caption = "Password:"',
    'x = 1 : Call Log("done")',
    '\' opens the connection to the orders database',
    'sName = "Sup3rS3cret!"',
    'If sPassword = "" Then Exit Sub',                  // an empty literal holds nothing to hide
    'sPassword = ""',
  ]) assert.equal(masked(src), src, src);
  // stable
  const once = masked('cn = "DSN=orders;UID=sa;" & _\r\n   "PWD=Sup3rS3cret!" : x = "keep"');
  assert.equal(masked(once), once);
});

test('VB6 masking: a long line or a long run of literals is read in linear time', () => {
  const t0 = Date.now();
  for (const src of [
    'x = ' + '"a" '.repeat(60000),
    ('x = "a" & "b"\r\n').repeat(40000),
    ('sPassword = "abc"\r\n').repeat(40000),
    ('\' x = "a" & _\r\n\'').repeat(30000) + '"z"',
    '"a" & _\r\n' + ' '.repeat(100000) + 'x',
    '"a" & _\r\n\'' + ' '.repeat(100000) + 'x',
  ]) { maskSecrets(src, vb()); findIssues(src, vb()); }
  assert.ok(Date.now() - t0 < 4000, `took ${Date.now() - t0} ms`);
});

test('VB6: a password in a doc comment does not reach scan.json (#30)', () => {
  const root = makeProject({
    'P.vbp': crlf(['Type=Exe', 'Module=Db; Db.bas', 'Name="App"']),
    'Db.bas': crlf([
      'Attribute VB_Name = "Db"',
      'Option Explicit',
      '',
      '\' Opens the orders database for the nightly import job.',
      '\' It connects with "DSN=orders;UID=sa;PWD=Sup3rS3cret!" for now.',
      '',
      '\' Connect using "DSN=orders;UID=sa;PWD=An0therS3cret!"',
      '\' (the old way was PWD=Plain7S3cret and a second try)',
      'Public Sub Connect()',
      'End Sub',
    ]),
  });
  try {
    run('scan.mjs', root);
    const raw = JSON.stringify(readJson(path.join(root, 'floorplan', '.cache', 'scan.json')));
    for (const s of ['Sup3rS3cret', 'An0therS3cret', 'Plain7S3cret']) assert.ok(!raw.includes(s), s); // today: all three are in scan.json
    assert.ok(raw.includes('Opens the orders database'), 'the rest of the description stays');
    assert.ok(raw.includes('Connect using'), 'and so does the rest of the symbol doc');
  } finally { cleanup(root); }
});

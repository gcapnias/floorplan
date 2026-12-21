// Visual Basic 6, the plain-text source files only: projects (.vbp), groups (.vbg), forms (.frm), classes (.cls),
// modules (.bas), user controls (.ctl), designers (.dsr), property pages (.pag) and user documents (.dob).
// The binary companions (.frx, .ctx, .dsx, .pgx, .dox) and compiled files (.ocx, .dll) stay non-code.
//
// VB6 has no imports, so a file's links come from names: the project (.vbp) lists its files, and a file uses
// another by naming its class or form (`New CMsg`, `As CMsg`, `frmMain.Show`) or by calling a public
// procedure or variable of a module (.bas). extractVb6 reads one file; vb6Links ties the files together,
// project by project. Everything is regular-expression and single-pass work, in time linear in the file's
// size; VB is not case-sensitive, so names are compared in lower case.
import path from 'node:path';

const P = path.posix;

const KIND_BY_EXT = { '.bas': 'module', '.cls': 'class', '.frm': 'form', '.ctl': 'usercontrol', '.dsr': 'designer', '.pag': 'propertypage', '.dob': 'userdocument', '.vbp': 'project', '.vbg': 'group' };
/** The kind of VB6 file a path is (module, class, form, usercontrol, designer, propertypage, userdocument, project, group), or null. */
const vb6Kind = (p) => KIND_BY_EXT[P.extname(String(p).toLowerCase())] || null;

// .cls and .bas also belong to other languages (Apex and LaTeX classes, BASIC programs), and .ctl and .frm to loader and text files; these start a VB6 file.
// The (?!\s*\{) look-aheads keep a declaration line whose brace opens on the next line (Apex Allman style) from counting.
const VB6_LOOKS = /^[ \t]*(?:Attribute[ \t]+VB_|VERSION[ \t]+\d+\.\d+|Option[ \t]+(?:Explicit|Base|Compare|Private)\b|(?:(?:Public|Private|Friend|Global|Static)[ \t]+)?(?:(?:Sub|Function|Property[ \t]+(?:Get|Let|Set)|Declare)[ \t]+\w|(?:Enum|Type)[ \t]+\w+[ \t]*(?:'.*)?$(?!\s*\{))|(?:Public|Private|Global|Dim|Const)[ \t]+\w+[ \t]+As\b|Begin[ \t]+(?:VB\.|\{)|Implements[ \t]+[A-Za-z_]\w*(?:\.[A-Za-z_]\w*)*[ \t]*(?:'.*)?$(?!\s*\{))/im;
/** True when the text reads like Visual Basic 6 (checked on the first 20 KB), for the extensions other languages share (.cls, .bas and the designer files). */
export const looksLikeVb6 = (src) => VB6_LOOKS.test(src.slice(0, 20000));
export const AMBIGUOUS_EXT = /\.(cls|bas)$/i;
/** The designer files (forms, user controls, designers, property pages, user documents): VB6 only when they carry VB6 text. */
export const DESIGNER_EXT = /\.(frm|ctl|dsr|pag|dob)$/i;
// what other languages' .cls and .bas files look like: braces and semicolons ending lines (Apex, C-style), or LaTeX commands
const FOREIGN = /[{};][ \t]*\r?$|^\\[A-Za-z]+/m;
/** True when a .cls or .bas file is more likely Apex, LaTeX or another language than VB6: it doesn't read as VB6 and does read as something else. */
export const notVb6 = (src) => !looksLikeVb6(src) && FOREIGN.test(src.slice(0, 20000));

const isWord = (c) => (c >= 48 && c <= 57) || (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95;

/**
 * VB6 code with comments blanked and the inside of string literals blanked, offsets and line breaks kept.
 * `'` starts a comment, `Rem` too where a statement starts (line start, after a numeric line label, or after `:`); a string ends at its closing
 * quote (`""` is a quote inside it) or at the end of the line, since VB strings can't span lines.
 */
export function stripVb6(src) {
  const n = src.length;
  const out = [];
  let from = 0, i = 0, stmt = true;
  const blankTo = (a, b) => { out.push(src.slice(from, a), ' '.repeat(b - a)); from = b; };
  const eol = (j) => { while (j < n) { const d = src.charCodeAt(j); if (d === 10 || d === 13) break; j++; } return j; };
  while (i < n) {
    const c = src.charCodeAt(i);
    if (c === 10) { stmt = true; i++; }
    else if (c === 32 || c === 9 || c === 13) i++;
    else if (c === 34) {
      let j = i + 1;
      for (; j < n; j++) {
        const d = src.charCodeAt(j);
        if (d === 10 || d === 13) break;
        if (d === 34) { if (src.charCodeAt(j + 1) === 34) j++; else break; }
      }
      blankTo(i + 1, j);
      i = src.charCodeAt(j) === 34 ? j + 1 : j;
      stmt = false;
    } else if (c === 39) { const j = eol(i); blankTo(i, j); i = j; }
    else if (stmt && c >= 48 && c <= 57) { // a numeric line label leaves the statement still to start, unless it is the start of a word
      let j = i + 1;
      while (j < n) { const d = src.charCodeAt(j); if (d < 48 || d > 57) break; j++; }
      stmt = !isWord(src.charCodeAt(j));
      i = j;
    }
    else if (c === 58 && src.charCodeAt(i + 1) !== 61) { stmt = true; i++; }
    else if (stmt && (c | 32) === 114 && (src.charCodeAt(i + 1) | 32) === 101 && (src.charCodeAt(i + 2) | 32) === 109 && !isWord(src.charCodeAt(i + 3))) { const j = eol(i); blankTo(i, j); i = j; }
    else { stmt = false; i++; }
  }
  out.push(src.slice(from));
  return out.join('');
}

const lineIndexer = (src) => {
  const starts = [0];
  for (let i = 0; i < src.length; i++) if (src.charCodeAt(i) === 10) starts.push(i + 1);
  return (offset) => {
    let lo = 0, hi = starts.length - 1;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (starts[mid] <= offset) lo = mid; else hi = mid - 1; }
    return lo + 1;
  };
};

const unquote = (s) => { s = s.trim(); return s.length > 1 && s[0] === '"' && s.endsWith('"') ? s.slice(1, -1) : s; };
/** The file name at the end of a Windows or POSIX path, lower-cased, without a trailing `\3` (a type library's resource number). */
const libName = (p) => p.trim().replace(/[\\/]\d+$/, '').split(/[\\/]/).pop().toLowerCase();

// ---------- the designer block and Attribute lines above the code ----------

/**
 * Where the code of a form, class or module starts: after the `VERSION` line, the `Object = …` lines, the
 * `Begin … End` designer block (`BEGIN … END` for a class) and the `Attribute …` lines. Returns the index of
 * the first line of code, the attributes (lower-cased keys) and the designer's lines.
 */
function splitHeader(lines) {
  const n = lines.length;
  let i = 0;
  while (i < n && !lines[i].trim()) i++;
  if (i < n && /^\s*VERSION\s+\d/i.test(lines[i])) i++;
  const objects = [];
  while (i < n && /^\s*(Object\s*=|$)/i.test(lines[i])) { if (lines[i].trim()) objects.push(i); i++; }
  const designerStart = i;
  if (i < n && /^\s*Begin\b/i.test(lines[i])) {
    let depth = 0, j = i;
    for (; j < n; j++) {
      const t = lines[j];
      if (/^\s*(Begin|BeginProperty)\b/i.test(t)) depth++;
      else if (/^\s*(End|EndProperty)\s*$/i.test(t) && --depth === 0) { j++; break; }
    }
    if (depth === 0) i = j; // a block that never closes isn't a designer: read it as code
  }
  const attrs = new Map();
  let k = i;
  for (; k < n; k++) {
    const t = lines[k].trim();
    if (!t) continue;
    const m = /^Attribute\s+(\w+)\s*=\s*(.*)$/i.exec(t);
    if (!m) break;
    attrs.set(m[1].toLowerCase(), { value: unquote(m[2]), line: k + 1 });
  }
  return { bodyStart: k, attrs, designer: lines.slice(designerStart, i), designerStart, objects };
}

// ---------- reading the statements of the code ----------

const PROC = /^(?:(Public|Private|Friend|Global)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)/i;
const DECLARE = /^(?:(Public|Private)\s+)?Declare\s+(?:Sub|Function)\s+([A-Za-z_]\w*)/i;
const EVENT = /^(?:(Public|Private)\s+)?Event\s+([A-Za-z_]\w*)/i;
const ENUM = /^(?:(Public|Private|Global)\s+)?Enum\s+([A-Za-z_]\w*)/i;
const TYPE = /^(?:(Public|Private|Global)\s+)?Type\s+([A-Za-z_]\w*)/i;
const VAR = /^(Public|Private|Global|Friend|Dim|Const|Static)\s+(?:Const\s+)?(.*)$/i;
const NAME_AT = /^\s*(?:Optional\s+)?(?:(?:ByVal|ByRef)\s+)?(?:ParamArray\s+)?(?:WithEvents\s+)?([A-Za-z_]\w*)/i;

/** The pieces of `text` between commas that aren't inside brackets. */
function topLevelSplit(text) {
  const out = [];
  let depth = 0, from = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (c === '(') depth++;
    else if (c === ')') { if (depth) depth--; }
    else if (c === ',' && !depth) { out.push(text.slice(from, i)); from = i + 1; }
  }
  out.push(text.slice(from));
  return out;
}
const namesIn = (text) => topLevelSplit(text).map((p) => NAME_AT.exec(p)?.[1]).filter(Boolean);
/** The text between the "(" at `open` and its ")", or what's left of the statement when it never closes. */
function bracketed(text, open) {
  let depth = 0;
  for (let i = open; i < text.length; i++) {
    if (text[i] === '(') depth++;
    else if (text[i] === ')' && --depth === 0) return text.slice(open + 1, i);
  }
  return text.slice(open + 1);
}

/** A statement trimmed, without the numeric line label (`20 Dim x`) in front of it. */
const unlabel = (piece) => piece.trim().replace(/^\d+\s+/, '');

/** The statements of stripped code, with a line continued by ` _` joined to the one it continues: [{ text, line }]. */
function statements(code, firstLine) {
  const out = [];
  const lines = code.split('\n');
  let acc = '', accLine = 0;
  for (let i = 0; i < lines.length; i++) {
    const t = lines[i].replace(/\r$/, '');
    if (/(?:^|[ \t])_[ \t]*$/.test(t)) {
      if (!acc) accLine = firstLine + i;
      acc += t.replace(/_[ \t]*$/, ' ');
      continue;
    }
    const line = acc ? accLine : firstLine + i;
    // statements share a line when separated by a colon (but `:=` names an argument)
    for (const piece of (acc + t).split(/:(?!=)/)) { const text = unlabel(piece); if (text) out.push({ text, line }); }
    acc = '';
  }
  for (const piece of acc.split(/:(?!=)/)) { const text = unlabel(piece); if (text) out.push({ text, line: accLine }); }
  return out;
}

/** The comment lines right above line `line` (1-based) of the original text, as plain text for cleanDoc, or null. */
function commentAbove(lines, line) {
  const buf = [];
  for (let i = line - 2; i >= 0 && buf.length < 60; i--) {
    const t = lines[i].replace(/\r$/, '').trim();
    if (/^(?:'|rem\b)/i.test(t)) buf.unshift(t.replace(/^(?:'+|rem\b)\s?/i, ''));
    else break;
  }
  return commentText(buf);
}
const MAX_DOC_LINE = 300;
/** One comment line without XML tags and without the # and * rules around it. Only its first 300 characters are read, so a hostile line costs nothing. */
function tidyLine(raw) {
  let t = raw.length > MAX_DOC_LINE ? raw.slice(0, MAX_DOC_LINE) : raw;
  t = t.replace(/<\/?[A-Za-z][^<>]{0,100}>/g, ' ');
  let a = 0, b = t.length;
  while (a < b && /[#*\s]/.test(t[a])) a++;
  while (b > a && /[#*\s]/.test(t[b - 1])) b--;
  return t.slice(a, b);
}

// a commented-out line of code: a statement keyword with an operator or brackets, a bare block keyword, or an assignment
const CODE_KEYWORD = /^(?:Public|Private|Friend|Global|Dim|Const|Static|Declare|Sub|Function|Property|Option|ReDim|Call|Set|End|Exit|On\s+Error|GoTo|Loop|Next|Wend|Else|ElseIf|Select|Case|With|Do|For|If|While|Debug\.Print)\b/i;
const looksLikeCode = (t) => (CODE_KEYWORD.test(t) && (/[=(]|\b(?:As|Then)\b/i.test(t) || /^(?:End\s+\w+|Loop|Next|Wend|Else|Do|Exit\s+\w+)\s*$/i.test(t))) || /^[\w.]+(?:\(.*\))?\s*=[^=]/.test(t) || /^(?:On\s+Error|GoTo|Resume)\b|^\w+:$/i.test(t);

/** A run of comment lines as prose: rules, "Procedure : x" style banner fields, XML tags and commented-out code are dropped, and "Purpose : text" keeps its text. */
function commentText(buf) {
  const out = [];
  for (const raw of buf) {
    const t = tidyLine(raw);
    // text in an ANSI code page other than UTF-8 comes through as U+FFFD, and a change-log line is dated
    if (looksLikeCode(t) || t.includes('\uFFFD') || /\b\d{1,4}[/.-]\d{1,2}[/.-]\d{1,4}\b/.test(t)) continue;
    if (!t || /^[-=*_~#.]{3,}$/.test(t)) continue;
    const field = /^(procedure|function|sub|method|name|project|created\s+by|return\s+value|type|input|output|status|todo|notes?|datetime|date|time|author|created|modified|module|version|params?|parameters?|returns?|history|revision|changes?|last\s+\w+)\s*:/i.exec(t);
    if (field || /^last\s+(?:time|update|change)/i.test(t)) continue;
    out.push(t.replace(/^(?:purpose|description|summary)\s*:\s*/i, ''));
  }
  const text = out.join('\n');
  // pasted data (an upper-case message in a comment) isn't a description
  const letters = text.replace(/[^A-Za-z]/g, '');
  if (letters.length >= 20 && letters.replace(/[^A-Z]/g, '').length > letters.length * 0.6) return null;
  return text || null;
}

/** The comment block at the top of the code, before any declaration (`Option Explicit` aside): the file's own description. */
function headerComment(lines, from) {
  let i = from;
  while (i < lines.length && (!lines[i].trim() || /^\s*(Option\s|Attribute\s)/i.test(lines[i]))) i++;
  const buf = [];
  while (i < lines.length && /^\s*(?:'|rem\b)/i.test(lines[i]) && buf.length < 60) { buf.push(lines[i].replace(/\r$/, '').trim().replace(/^(?:'+|rem\b)\s?/i, '')); i++; }
  if (!buf.length) return null;
  // a block that runs straight into a declaration describes that declaration (or is a change marker), and only a
  // block set apart by a blank line describes the file
  if (i < lines.length && lines[i].trim()) return null;
  const text = commentText(buf.filter((l) => !/\b\d{1,4}[/.-]\d{1,2}[/.-]\d{1,4}\b|@|\bchange\s+(?:starts|ends)\b/i.test(l)));
  return text && text.split(/\s+/).length >= 4 ? text : null;
}

const TOKEN = /(?<![\w])[A-Za-z_]\w*/g;
// the word before a name that says it is a type or a class: `New CMsg`, `x As CMsg`, `Implements CMsg`; `Is` does so only in `TypeOf x Is CMsg`.
// `Load frmMain`, `Unload frmMain` and a plain `x Is y` take a value, which a local or a parameter of that name shadows
const TYPE_BEFORE = new Set(['new', 'as', 'implements']);
// the words after which a name is a line label to jump to, not a name the file uses
const JUMP_BEFORE = new Set(['goto', 'gosub', 'resume']);

/**
 * The names a file's code uses, for linking it to the files that define them:
 *   bare: every name not reached through a dot (`CMsg`, `ReadIniSettings`, not `.Count`), first line each;
 *   qual: names followed by a dot (`frmMain.Show`, `modUtilities.Trim2`);
 *   types: names after New, As, Implements and `TypeOf x Is`;
 *   qtypes: the same after a qualifier (`App.CMsg`), keyed `qualifier.member` in lower case; the qualifier itself is in none of the others.
 */
function readNames(source, at, firstLine) {
  // a line continued by ` _` reads as one line: blank the continuation (and its line break), keeping every offset, and `at` keeps the real breaks
  const code = source.replace(/(?:^|[ \t])_[ \t]*\r?\n/gm, (c) => ' '.repeat(c.length));
  const bare = new Map(), qual = new Set(), types = new Map(), qtypes = new Map();
  let prev = null, typeOfOpen = false; // typeOfOpen: a `TypeOf` on this statement is still waiting for its `Is`
  const n = code.length;
  for (const m of code.matchAll(TOKEN)) {
    const start = m.index, end = start + m[0].length, l = m[0].toLowerCase();
    let b = start - 1;
    while (b >= 0 && (code[b] === ' ' || code[b] === '\t')) b--;
    const before = b >= 0 ? code[b] : '\n';
    const dotBefore = before === '.' || before === '!';
    let a = end;
    while (a < n && (code[a] === ' ' || code[a] === '\t')) a++;
    const after = code[a];
    const named = after === ':' && code[a + 1] === '=';
    // the token before this one, with only blanks between (for a name after a dot: the blanks before the dot)
    let q = b - 1;
    if (before === '.') while (q >= 0 && (code[q] === ' ' || code[q] === '\t')) q--;
    const adjacent = prev && prev.end === (dotBefore ? q : b) + 1;
    if (typeOfOpen && prev && /\n|:(?!=)/.test(code.slice(prev.end, start))) typeOfOpen = false;
    const typeIs = l === 'is' && !dotBefore && typeOfOpen;
    if (typeIs) typeOfOpen = false;
    else if (l === 'typeof' && !dotBefore) typeOfOpen = true;
    const typeCtx = dotBefore ? !!(adjacent && prev.typeCtx && before === '.') : !!(adjacent && (TYPE_BEFORE.has(prev.l) || prev.typeIs));
    // a label is the first thing on its line, followed by a colon (`x = 1: Cleanup` calls it); a jump target follows GoTo, GoSub or Resume, or a comma after one (`On n GoTo A, B`)
    let c = b - 1;
    while (before === ',' && c >= 0 && (code[c] === ' ' || code[c] === '\t')) c--;
    const jump = !dotBefore && ((adjacent && JUMP_BEFORE.has(prev.l)) || (before === ',' && !!prev?.jump && prev.end === c + 1));
    const label = !dotBefore && before === '\n' && after === ':' && code[a + 1] !== '=';
    // the qualifier of a qualified type (`Excel` in `As Excel.Application`) names a library or a file, not a type: the whole reference is kept in qtypes
    const qualifier = typeCtx && !dotBefore && after === '.';
    const ref = !dotBefore && !named && !jump && !label && !qualifier;
    if (ref) { if (!bare.has(l)) bare.set(l, firstLine + at(start) - 1); if (after === '.') qual.add(l); }
    if (typeCtx && ref && !types.has(l)) types.set(l, firstLine + at(start) - 1);
    if (typeCtx && dotBefore && prev.direct && !qtypes.has(`${prev.l}.${l}`)) qtypes.set(`${prev.l}.${l}`, firstLine + at(start) - 1);
    prev = { l, end, typeCtx: typeCtx && after === '.', direct: typeCtx && !dotBefore, typeIs, jump };
  }
  return { bare, qual, types, qtypes };
}

// ---------- one file ----------

/** Every line but blanks and Attribute lines counts, from the first line of code on: the designer block isn't code. */
function countCode(lines, from) {
  let n = 0;
  for (let i = from; i < lines.length; i++) { const t = lines[i]; if (t.trim() && !/^\s*Attribute\s/i.test(t)) n++; }
  return n;
}

function parseProject(lines) {
  const members = [], refs = [], com = [], groupProjects = [];
  let startup = null, name = null, type = null;
  for (let i = 0; i < lines.length; i++) {
    const t = lines[i].replace(/\r$/, '').trim();
    if (t.startsWith('[')) break; // the sections after the settings are task lists and tool settings
    const eq = t.indexOf('=');
    if (eq < 1) continue;
    const key = t.slice(0, eq).trim().toLowerCase(), value = t.slice(eq + 1).trim();
    const line = i + 1;
    switch (key) {
      case 'form': case 'usercontrol': case 'propertypage': case 'userdocument': case 'designer': case 'resfile32':
        members.push({ key, name: null, path: unquote(value), line }); break;
      case 'class': case 'module': {
        const semi = value.indexOf(';');
        members.push({ key, name: semi < 0 ? null : value.slice(0, semi).trim(), path: unquote(semi < 0 ? value : value.slice(semi + 1)), line });
        break;
      }
      case 'startup': startup = unquote(value); break;
      case 'name': name = unquote(value); break;
      case 'type': type = unquote(value); break;
      case 'project': case 'startupproject': groupProjects.push({ path: unquote(value), line }); break; // a group's startup project is often listed only under StartupProject=
      case 'reference': {
        // *\G{guid}#version#flags#path#description is a library; *\Apath.vbp is another project
        if (/^\*\\A/i.test(value)) { refs.push({ path: value.slice(3).trim(), line }); break; }
        const path = value.split('#')[3];
        if (path && path.trim()) com.push({ spec: libName(path), names: [], kind: 'com', line });
        break;
      }
      case 'object': {
        const semi = value.indexOf(';');
        if (semi >= 0 && value.slice(semi + 1).trim()) com.push({ spec: libName(unquote(value.slice(semi + 1))), names: [], kind: 'com', line });
        break;
      }
      default:
    }
  }
  return { members, refs, com, startup, name, type, groupProjects };
}

/**
 * Reads one VB6 file: its definitions (Sub, Function, Property, Event, Enum, Type, Declare, and the module's or
 * class's own name from `Attribute VB_Name`), the COM libraries it names (a form's `Object =` lines, a project's
 * `Reference=` and `Object=` lines), its lines of code (the designer block and Attribute lines aren't counted),
 * and the names it uses, kept in `vb6` for vb6Links. Doc comments come back as raw text (`docText`) for cleanDoc.
 */
export function extractVb6(src, filePath) {
  const kind = vb6Kind(filePath) || 'module';
  const lines = src.split('\n');
  const base = P.basename(filePath || '').replace(/\.[^.]*$/, '');
  const common = { routes: [], mounts: [], calls: [], hosts: [] };

  if (kind === 'project' || kind === 'group') {
    const proj = parseProject(lines);
    return { ...common, imports: proj.com, symbols: [], loc: lines.filter((l) => l.trim()).length, vb6: { kind, name: proj.name || base, project: proj } };
  }

  const hdr = splitHeader(lines);
  const { bodyStart, attrs } = hdr;
  const name = attrs.get('vb_name')?.value || base;
  const flag = (k) => /^(true|-1)$/i.test(attrs.get(k)?.value || '');

  // COM libraries a form or control names in its header, and the controls it holds
  const imports = [], declared = new Set(), designerTypes = new Map();
  for (const idx of hdr.objects) {
    const m = /^\s*Object\s*=\s*"[^"]*"\s*;\s*"([^"]+)"/i.exec(lines[idx]);
    if (m) imports.push({ spec: libName(m[1]), names: [], kind: 'com', line: idx + 1 });
  }
  hdr.designer.forEach((t, i) => {
    const m = /^\s*Begin\s+([\w.]+)\s+([A-Za-z_]\w*)/i.exec(t);
    if (!m) return;
    declared.add(m[2].toLowerCase());
    if (m[1].includes('.') && !/^vb\./i.test(m[1])) { const q = m[1].toLowerCase(); if (!designerTypes.has(q)) designerTypes.set(q, hdr.designerStart + i + 1); }
  });

  const bodySrc = lines.slice(bodyStart).join('\n');
  const code = stripVb6(bodySrc);
  const firstLine = bodyStart + 1;
  const at = lineIndexer(code);
  const stmts = statements(code, firstLine);

  const symbols = [];
  const pub = []; // a module's public names: procedures, variables, constants, types, enums and enum members
  const seenProp = new Set();
  if (attrs.has('vb_name')) symbols.push({ name, kind: kind === 'module' ? 'module' : 'class', line: attrs.get('vb_name').line });
  let depth = 0, block = null;
  for (const { text, line } of stmts) {
    if (block) {
      if (/^End\s+(?:Enum|Type)\b/i.test(text)) { block = null; continue; }
      // enum members and a Type's fields are declared here; only the members of a public enum are public names
      const m = /^([A-Za-z_]\w*)/.exec(text);
      if (m) { declared.add(m[1].toLowerCase()); if (block.enum && block.pub) pub.push(m[1]); }
      continue;
    }
    let m;
    if ((m = PROC.exec(text))) {
      const isProp = /^Property/i.test(m[2]);
      const priv = /^private$/i.test(m[1] || '');
      const key = m[3].toLowerCase();
      if (!(isProp && seenProp.has(key))) symbols.push({ name: m[3], kind: isProp ? 'property' : 'function', line, ...(priv ? { private: true } : {}) });
      if (isProp) seenProp.add(key);
      if (!priv && kind === 'module') pub.push(m[3]);
      // parameters shadow module names inside the procedure
      const open = text.indexOf('(', m[0].length);
      if (open >= 0 && /^[$%&!#@]?\s*\(/.test(text.slice(m[0].length, open + 1))) for (const p of namesIn(bracketed(text, open))) declared.add(p.toLowerCase());
      declared.add(key);
      depth = 1;
      continue;
    }
    if (depth) {
      if (/^End\s+(?:Sub|Function|Property)\b/i.test(text)) depth = 0;
      else if ((m = /^(?:Dim|Static|ReDim|Const)\s+(?:Preserve\s+)?(?:Const\s+)?(.*)$/i.exec(text))) for (const v of namesIn(m[1])) declared.add(v.toLowerCase());
      continue;
    }
    const def = DECLARE.exec(text) || EVENT.exec(text) || ENUM.exec(text) || TYPE.exec(text);
    if (def) {
      const word = /^(?:(?:Public|Private|Global)\s+)?(Declare|Event|Enum|Type)\b/i.exec(text)[1].toLowerCase();
      const priv = /^private$/i.test(def[1] || '');
      symbols.push({ name: def[2], kind: { declare: 'function', event: 'event', enum: 'enum', type: 'type' }[word], line, ...(priv ? { private: true } : {}) });
      declared.add(def[2].toLowerCase());
      // the parameters of an Event or a Declare are names of the file too; the first "(" after the name opens them
      if (word === 'event' || word === 'declare') {
        const open = text.indexOf('(', def[0].length);
        if (open >= 0) for (const p of namesIn(bracketed(text, open))) declared.add(p.toLowerCase());
      }
      if (!priv && kind === 'module' && word !== 'event') pub.push(def[2]);
      if (word === 'enum') block = { enum: true, pub: !priv && kind === 'module' };
      else if (word === 'type') block = { enum: false };
      continue;
    }
    if ((m = VAR.exec(text))) {
      const isPublic = /^(public|global)$/i.test(m[1]);
      for (const v of namesIn(m[2])) { declared.add(v.toLowerCase()); if (isPublic && kind === 'module') pub.push(v); }
    }
  }

  // docs: the comment block above each declaration, and a header comment for the file
  const docText = headerComment(lines, bodyStart);
  const own = attrs.has('vb_name') ? symbols[0] : null;
  if (own && docText) own.docText = docText;
  for (const s of symbols) { if (s === own) continue; const d = commentAbove(lines, s.line); if (d) s.docText = d; }

  const names = readNames(code, at, firstLine);
  for (const [q, line] of designerTypes) if (!names.qtypes.has(q)) names.qtypes.set(q, line);

  return {
    ...common, imports, symbols, docText, loc: countCode(lines, bodyStart),
    vb6: { kind, name, predeclared: flag('vb_predeclaredid') || kind === 'form', pub, declared, ...names },
  };
}

// ---------- the files of a project, and who uses whom ----------

/** A file's own link rules apply inside each project that lists it; a file no project lists is read with its folder's neighbours. */
export function vb6Links(files) {
  const vb = files.filter((f) => f.vb6);
  if (!vb.length) return { edges: [], projects: [], unlisted: [], entries: [] };
  const lower = new Map();
  for (const f of files) { const k = f.path.toLowerCase(); if (!lower.has(k)) lower.set(k, f.path); }
  const byPath = new Map(files.map((f) => [f.path, f]));
  const sources = vb.filter((f) => f.vb6.kind !== 'project' && f.vb6.kind !== 'group');
  const edges = [];
  const edge = (from, to, line, names = [], via) => { if (from !== to) edges.push({ from, to, names, line, ...(via ? { via } : {}) }); };

  /** The real path a VB6 path (backslashes, any case, relative to `dir`) names among the scanned files, or null. */
  const locate = (dir, spec) => {
    const s = spec.replace(/\\/g, '/').trim();
    if (!s || /^[A-Za-z]:|^\//.test(s)) return null;
    const p = P.normalize(P.join(dir, s));
    return p.startsWith('..') ? null : lower.get(p.toLowerCase()) ?? null;
  };

  // projects: their members, and what is missing
  const projects = [];
  const listedBy = new Map(); // member path -> [project]
  for (const f of vb.filter((x) => x.vb6.kind === 'project')) {
    const pr = f.vb6.project, dir = P.dirname(f.path);
    const members = [], missing = [];
    for (const m of pr.members) {
      const p = locate(dir, m.path);
      if (!p) { missing.push(m.path); continue; }
      members.push({ ...m, file: p });
      edge(f.path, p, m.line, [], 'project');
    }
    for (const r of pr.refs) { const p = locate(dir, r.path); if (p) edge(f.path, p, r.line, [], 'project'); }
    const project = { file: f, name: pr.name || f.vb6.name, type: pr.type, startup: pr.startup, members, missing, scope: null, startupFile: null };
    projects.push(project);
    for (const m of members) { if (!listedBy.has(m.file)) listedBy.set(m.file, []); listedBy.get(m.file).push(project); }
  }
  for (const f of vb.filter((x) => x.vb6.kind === 'group')) {
    const linked = new Set(); // a project named under both keys gets one edge, at the first line that lists it
    for (const p of f.vb6.project.groupProjects) {
      const t = locate(P.dirname(f.path), p.path);
      if (t && !linked.has(t)) { linked.add(t); edge(f.path, t, p.line, [], 'project'); }
    }
  }

  // a file no project lists belongs to the nearest folder up the tree that holds a project: it may use that folder's
  // project files and its unlisted neighbours there, but nothing in a project ever links to it (it isn't compiled)
  const projectDirs = new Set(projects.map((p) => P.dirname(p.file.path)));
  const nearestDir = (p) => {
    for (let d = P.dirname(p); ; d = P.dirname(d)) {
      if (projectDirs.has(d)) return d;
      if (d === P.dirname(d)) return null;
    }
  };
  // with no project folder up the tree, the files of one repository share a scope; so do the files outside any repository
  const orphanKey = (f) => nearestDir(f.path) ?? ('\0' + (f.repo ?? ''));
  const orphans = sources.filter((f) => !listedBy.has(f.path));
  const orphanGroups = new Map();
  for (const f of orphans) { const d = orphanKey(f); if (!orphanGroups.has(d)) orphanGroups.set(d, []); orphanGroups.get(d).push(f); }

  // a scope's names: what a file in it can see
  const makeScope = (paths, project = null) => {
    const types = new Map(), publics = new Map();
    const add = (m, k, v) => { if (m.has(k)) m.get(k).push(v); else m.set(k, [v]); };
    for (const p of paths) {
      const f = byPath.get(p);
      if (!f?.vb6 || f.vb6.kind === 'project' || f.vb6.kind === 'group') continue;
      // the public Enums and Types the file declares: `Dim p As modT.tPoint` reads one of them through the file's name
      const members = new Set(f.symbols.filter((x) => (x.kind === 'enum' || x.kind === 'type') && !x.private).map((x) => x.name.toLowerCase()));
      add(types, f.vb6.name.toLowerCase(), { path: p, kind: f.vb6.kind, predeclared: f.vb6.predeclared, name: f.vb6.name, members });
      if (f.vb6.kind === 'module') {
        // once per file: a Property Get and Let (or any repeat, in any case) is one name, not two files sharing it
        const seen = new Set();
        for (const name of f.vb6.pub) if (!seen.has(name.toLowerCase())) { seen.add(name.toLowerCase()); add(publics, name.toLowerCase(), { path: p, name }); }
      }
    }
    return { types, publics, project: project?.toLowerCase() ?? null };
  };
  for (const pr of projects) pr.scope = makeScope(pr.members.map((m) => m.file), pr.name);
  const orphanScopes = new Map();
  for (const [d, list] of orphanGroups) {
    const own = projects.filter((p) => P.dirname(p.file.path) === d).flatMap((p) => p.members.map((m) => m.file));
    orphanScopes.set(d, makeScope([...new Set([...own, ...list.map((f) => f.path)])]));
  }

  const scopesOf = (f) => listedBy.has(f.path) ? listedBy.get(f.path).map((p) => p.scope) : [orphanScopes.get(orphanKey(f))];
  const unique = (list) => (list && list.length === 1 ? list[0] : null); // a name two files share is left alone

  for (const f of sources) {
    const hits = new Map(); // target -> { names, line }
    const hit = (t, name, line) => {
      if (!t || t.path === f.path) return;
      if (!hits.has(t.path)) hits.set(t.path, { names: new Set(), line });
      hits.get(t.path).names.add(name);
    };
    const v = f.vb6;
    for (const scope of scopesOf(f)) {
      if (!scope) continue;
      for (const [l, line] of v.types) { const t = unique(scope.types.get(l)); if (t && t.kind !== 'module') hit(t, t.name, line); }
      // `App.CMsg` is a class of this project only when App is this project's own name, never a library's or another project's;
      // `modT.tPoint` is a file's own Public Type or Enum, written with the file's name, and nothing else is read through a qualifier
      for (const [k, line] of v.qtypes) {
        const dot = k.indexOf('.'), q = k.slice(0, dot), m = k.slice(dot + 1);
        const own = scope.project && q === scope.project ? unique(scope.types.get(m)) : null;
        if (own && own.kind !== 'module') { hit(own, own.name, line); continue; }
        // a project and a file may share a name (`Main`): the member rule still applies when the project has no such class
        const t = unique(scope.types.get(q));
        if (t?.members.has(m)) hit(t, t.name, line);
      }
      for (const [l, line] of v.bare) {
        const t = unique(scope.types.get(l));
        if (t) {
          const shadowed = v.declared.has(l);
          // a form (or a class with a predeclared instance) is a name on its own; a module name needs its dot; a name the file declares is its own
          if (!shadowed && (t.kind === 'module' ? v.qual.has(l) : t.predeclared)) hit(t, t.name, line);
          continue;
        }
        if (v.declared.has(l)) continue;
        const p = unique(scope.publics.get(l));
        if (p) hit(p, p.name, line);
      }
    }
    for (const [to, { names, line }] of hits) edge(f.path, to, line, [...names]);
  }

  // where each project starts: `Sub Main` is the module that defines it, a form name is that form
  for (const pr of projects) {
    const s = pr.startup;
    if (!s || /^\(none\)$/i.test(s)) continue;
    const sub = /^sub\s+([A-Za-z_]\w*)$/i.exec(s);
    const members = pr.members.map((m) => byPath.get(m.file)).filter((f) => f?.vb6 && f.vb6.kind !== 'project');
    if (sub) {
      const name = sub[1].toLowerCase();
      pr.startupFile = (members.find((f) => f.vb6.kind === 'module' && f.vb6.pub.some((n) => n.toLowerCase() === name)) || members.find((f) => f.symbols?.some((x) => x.kind === 'function' && x.name.toLowerCase() === name)))?.path || null;
    } else {
      pr.startupFile = members.find((f) => f.vb6.name.toLowerCase() === s.toLowerCase())?.path || null;
    }
  }

  const unlisted = orphans.filter((f) => nearestDir(f.path) !== null).map((f) => f.path);
  const entries = [...new Set([...projects.flatMap((p) => [p.file.path, p.startupFile]), ...vb.filter((f) => f.vb6.kind === 'group').map((f) => f.path)].filter(Boolean))];
  return {
    edges,
    projects: projects.map((p) => ({ path: p.file.path, name: p.name, type: p.type || null, startup: p.startup || null, startupFile: p.startupFile, files: p.members.length, missing: p.missing })),
    unlisted,
    entries,
  };
}

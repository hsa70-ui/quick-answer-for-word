import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { pathToFileURL } from 'node:url';
import AdmZip from 'adm-zip';
import { stripAddinReference, cleanFile, createDocCleaner } from '../docCleaner.js';
import { captureLog, quietLog } from './helpers.js';

const ID = '86b83b4b-4fca-470d-94d0-c8cc0b472fd5';
const OTHER_ID = 'a1b2c3d4-0000-4000-8000-123456789abc';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const NS_TP = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11';
const NS_WE = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG = crypto.randomBytes(3000); // incompressible binary part

function webextXml(id, { reference } = {}) {
  const ref = reference || `<we:reference id="${id}" version="1.2.0.0" store="\\\\localhost\\C$\\Users\\someone\\catalog" storeType="Filesystem"/>`;
  return `${XML}<we:webextension xmlns:we="${NS_WE}" id="{00000000-0000-0000-0000-000000000001}">${ref}<we:alternateReferences/><we:properties/><we:bindings/><we:snapshot xmlns:r="${NS_R}"/></we:webextension>`;
}

/**
 * Build a docx-like package. ours/other: add this add-in's / another add-in's task pane.
 * Fixed part names and relationship ids, so removing ours yields exactly the package
 * built without it.
 */
function buildDocx({ ours = true, other = false, ourReference, ownRels = false, usedInBody = false, ourXml } = {}) {
  const exts = [];
  if (ours) exts.push({ n: 1, rid: 'rId1', xml: ourXml || webextXml(ID, { reference: ourReference }) });
  if (other) exts.push({ n: 2, rid: 'rId2', xml: webextXml(OTHER_ID) });

  const overrides = ['<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'];
  if (exts.length) overrides.push('<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>');
  for (const e of exts) overrides.push(`<Override PartName="/word/webextensions/webextension${e.n}.xml" ContentType="application/vnd.ms-office.webextension+xml"/>`);
  overrides.push('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>');
  const ct = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${overrides.join('')}</Types>`;

  let rootRels = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>`;
  if (exts.length) rootRels += '<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"/>';
  rootRels += '</Relationships>';

  let docRels = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>`;
  if (usedInBody) docRels += '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextensions/webextension1.xml"/>';
  docRels += '</Relationships>';

  const files = [
    ['[Content_Types].xml', ct],
    ['_rels/.rels', rootRels],
    ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>What is opportunity cost? Ünïcødé ✓</w:t></w:r></w:p></w:body></w:document>`],
    ['word/_rels/document.xml.rels', docRels],
    ['word/media/image1.png', PNG],
  ];
  if (exts.length) {
    const panes = exts.map((e) => `<wetp:taskpane dockstate="right" visibility="0" width="350" row="${e.n}"><wetp:webextensionref xmlns:r="${NS_R}" r:id="${e.rid}"/></wetp:taskpane>`).join('');
    files.push(['word/webextensions/taskpanes.xml', `${XML}<wetp:taskpanes xmlns:wetp="${NS_TP}">${panes}</wetp:taskpanes>`]);
    const rels = exts.map((e) => `<Relationship Id="${e.rid}" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension${e.n}.xml"/>`).join('');
    files.push(['word/webextensions/_rels/taskpanes.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`]);
    for (const e of exts) files.push([`word/webextensions/webextension${e.n}.xml`, e.xml]);
    if (ours && ownRels) {
      files.push(['word/webextensions/_rels/webextension1.xml.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/></Relationships>`]);
    }
  }
  files.push(['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"/>`]);

  const zip = new AdmZip();
  for (const [name, data] of files) zip.addFile(name, Buffer.isBuffer(data) ? data : Buffer.from(data, 'utf8'));
  return zip.toBuffer();
}

/** name -> uncompressed data */
function entriesOf(buffer) {
  return new Map(new AdmZip(buffer).getEntries().map((e) => [e.entryName, e.getData()]));
}

function assertSameEntries(actual, expected) {
  assert.deepEqual([...actual.keys()].sort(), [...expected.keys()].sort());
  for (const [name, data] of expected) assert.ok(actual.get(name).equals(data), `${name} differs`);
}

function tmpDir() {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'doc-cleaner-test-'));
}

// ---------------------------------------------------------------------------
// stripAddinReference
// ---------------------------------------------------------------------------

test('strip: only our add-in -> every webextension entry, both Overrides and the root Relationship go; the rest is byte-identical', () => {
  const input = buildDocx({ ours: true, ownRels: true });
  const before = entriesOf(input);
  const r = stripAddinReference(input, ID);
  assert.equal(r.changed, true);
  const after = entriesOf(r.buffer);
  assertSameEntries(after, entriesOf(buildDocx({ ours: false })));
  assert.ok(![...after.keys()].some((n) => n.startsWith('word/webextensions/')));
  assert.doesNotMatch(after.get('[Content_Types].xml').toString(), /webextension/);
  assert.doesNotMatch(after.get('_rels/.rels').toString(), /webextension/);
  assert.deepEqual(r.removed.sort(), [
    'word/webextensions/_rels/taskpanes.xml.rels',
    'word/webextensions/_rels/webextension1.xml.rels',
    'word/webextensions/taskpanes.xml',
    'word/webextensions/webextension1.xml',
  ]);
  // Untouched entries are byte-identical to the input (not just to the expected build).
  for (const n of ['word/document.xml', 'word/_rels/document.xml.rels', 'word/media/image1.png', 'docProps/core.xml']) {
    assert.ok(after.get(n).equals(before.get(n)), n);
  }
});

test('strip: ours plus another add-in -> only ours removed, the other pane and part untouched', () => {
  const input = buildDocx({ ours: true, other: true });
  const before = entriesOf(input);
  const r = stripAddinReference(input, ID);
  assert.equal(r.changed, true);
  const after = entriesOf(r.buffer);
  assertSameEntries(after, entriesOf(buildDocx({ ours: false, other: true })));
  assert.ok(after.get('word/webextensions/webextension2.xml').equals(before.get('word/webextensions/webextension2.xml')));
  assert.ok(after.get('_rels/.rels').equals(before.get('_rels/.rels'))); // taskpanes.xml stays, so does its relationship
  const tp = after.get('word/webextensions/taskpanes.xml').toString();
  assert.match(tp, /^<\?xml/);
  assert.equal((tp.match(/<wetp:taskpane\b/g) || []).length, 1);
  assert.match(tp, /r:id="rId2"/);
  assert.ok(!after.has('word/webextensions/webextension1.xml'));
  assert.deepEqual(r.removed, ['word/webextensions/webextension1.xml']);
});

test('strip: only another add-in or none -> unchanged, same buffer', () => {
  for (const input of [buildDocx({ ours: false }), buildDocx({ ours: false, other: true })]) {
    const r = stripAddinReference(input, ID);
    assert.equal(r.changed, false);
    assert.equal(r.buffer, input);
    assert.deepEqual(r.removed, []);
  }
});

test('strip: id in different letter case, braces and attribute order still matches', () => {
  const reference = `<we:reference storeType="Filesystem" store='\\\\localhost\\C$\\x' id='{${ID.toUpperCase()}}' version="1.2.0.0"/>`;
  const r = stripAddinReference(buildDocx({ ourReference: reference }), ID.toUpperCase());
  assert.equal(r.changed, true);
  assertSameEntries(entriesOf(r.buffer), entriesOf(buildDocx({ ours: false })));
  // An id that merely contains ours is not ours.
  const near = `<we:reference id="${ID}0" version="1.0.0.0" store="x" storeType="Filesystem"/>`;
  assert.equal(stripAddinReference(buildDocx({ ourReference: near }), ID).changed, false);
});

test('strip: our part also used in the document body is left alone', () => {
  const input = buildDocx({ usedInBody: true });
  const r = stripAddinReference(input, ID);
  assert.equal(r.changed, false);
  assert.equal(r.buffer, input);
});

test('strip: not a zip throws a clear error', () => {
  assert.throws(() => stripAddinReference(Buffer.from('just some text, not a zip file at all'), ID), (err) => {
    assert.equal(err.code, 'NOT_A_ZIP');
    assert.match(err.message, /not a valid Word file/);
    return true;
  });
  assert.throws(() => stripAddinReference(Buffer.alloc(0), ID), /not a valid Word file/);
  assert.throws(() => stripAddinReference('x', ID), TypeError);
});

// ---------------------------------------------------------------------------
// cleanFile
// ---------------------------------------------------------------------------

test('cleanFile: cleaned in place with times preserved and no temp file left', async () => {
  const dir = tmpDir();
  const file = path.join(dir, 'Report.docx');
  fs.writeFileSync(file, buildDocx({ ours: true, other: true }));
  const when = new Date('2025-03-04T05:06:07Z');
  fs.utimesSync(file, when, when);
  assert.equal(await cleanFile(file, ID), 'cleaned');
  assert.deepEqual(fs.readdirSync(dir), ['Report.docx']);
  assert.equal(fs.statSync(file).mtime.getTime(), when.getTime());
  assertSameEntries(entriesOf(fs.readFileSync(file)), entriesOf(buildDocx({ ours: false, other: true })));
  assert.equal(await cleanFile(file, ID), 'already-clean');
  assert.deepEqual(fs.readdirSync(dir), ['Report.docx']);
});

test('cleanFile: busy while a Word owner file exists, file untouched', async () => {
  const dir = tmpDir();
  const file = path.join(dir, 'Report.docx');
  const data = buildDocx();
  fs.writeFileSync(file, data);
  fs.writeFileSync(path.join(dir, '~$port.docx'), 'owner');
  assert.equal(await cleanFile(file, ID), 'busy');
  assert.ok(fs.readFileSync(file).equals(data));
  fs.rmSync(path.join(dir, '~$port.docx'));
  fs.writeFileSync(path.join(dir, '~$A.docx'), 'owner'); // short names keep the whole name
  const short = path.join(dir, 'A.docx');
  fs.writeFileSync(short, data);
  assert.equal(await cleanFile(short, ID), 'busy');
  assert.equal(await cleanFile(file, ID), 'cleaned'); // "~$A.docx" is not Report.docx's owner file
});

test('cleanFile: missing, skipped for other extensions and for non-zip files', async () => {
  const dir = tmpDir();
  assert.equal(await cleanFile(path.join(dir, 'Gone.docx'), ID), 'missing');
  const txt = path.join(dir, 'notes.txt');
  fs.writeFileSync(txt, buildDocx());
  assert.equal(await cleanFile(txt, ID), 'skipped');
  const fake = path.join(dir, 'Fake.docx');
  fs.writeFileSync(fake, 'not a zip');
  assert.equal(await cleanFile(fake, ID), 'skipped');
  assert.equal(fs.readFileSync(fake, 'utf8'), 'not a zip');
  assert.equal(await cleanFile(path.join(dir, 'folder.docx'), ID), 'missing');
  fs.mkdirSync(path.join(dir, 'folder.docx'));
  assert.equal(await cleanFile(path.join(dir, 'folder.docx'), ID), 'skipped');
  for (const ext of ['.docm', '.dotx', '.DOTM']) {
    const f = path.join(dir, `T${ext}`);
    fs.writeFileSync(f, buildDocx());
    assert.equal(await cleanFile(f, ID), 'cleaned', ext);
  }
});

// ---------------------------------------------------------------------------
// Tracker
// ---------------------------------------------------------------------------

test('tracker: online URLs ignored with one log line per host; other input ignored', () => {
  const dir = tmpDir();
  const log = captureLog();
  const c = createDocCleaner({ addinId: ID, statePath: path.join(dir, 'state.json'), log });
  assert.equal(c.track('https://d.docs.live.net/abc123/Documents/Report.docx'), 'remote');
  assert.equal(c.track('https://d.docs.live.net/abc123/Other.docx'), 'remote');
  assert.equal(c.track('https://contoso.sharepoint.com/sites/x/Report.docx'), 'remote');
  assert.equal(log.lines.filter((l) => l.startsWith('[cleaner]')).length, 2);
  assert.ok(log.lines.some((l) => l.includes('d.docs.live.net')));
  for (const bad of ['', '   ', null, 42, 'Report.docx', 'C:\\Docs\\notes.txt', 'C:\\Docs\\~$port.docx', 'ftp://x/y.docx', '\\Docs\\a.docx']) {
    assert.notEqual(c.track(bad), 'tracked', String(bad));
  }
  assert.deepEqual(c.pending(), []);
  assert.ok(!fs.existsSync(path.join(dir, 'state.json')));
});

test('tracker: file URLs are converted (including %20) and paths persist across restarts', () => {
  const dir = tmpDir();
  const statePath = path.join(dir, 'sub', 'state.json');
  const a = createDocCleaner({ addinId: ID, statePath, log: quietLog });
  assert.equal(a.track('file:///C:/Some%20Folder/My%20Report.docx'), 'tracked');
  assert.equal(a.track('C:\\Docs\\Plain.DOCX'), 'tracked');
  assert.equal(a.track('c:\\docs\\plain.docx'), 'refreshed'); // same file, different case
  assert.equal(a.track('file://server/share/Shared.dotm'), 'tracked');
  const expected = ['C:\\Some Folder\\My Report.docx', 'c:\\docs\\plain.docx','\\\\server\\share\\Shared.dotm'];
  assert.deepEqual(a.pending(), expected);
  assert.deepEqual(fs.readdirSync(path.dirname(statePath)), ['state.json']); // written atomically, no temp left
  const b = createDocCleaner({ addinId: ID, statePath, log: quietLog });
  assert.deepEqual(b.pending(), expected);
  // A corrupt state file is not fatal.
  fs.writeFileSync(statePath, '{not json');
  const log = captureLog();
  assert.deepEqual(createDocCleaner({ addinId: ID, statePath, log }).pending(), []);
  assert.ok(log.lines.some((l) => l.startsWith('[cleaner]')));
});

test('tracker: cleaned file leaves tracking, busy file stays until closed; logs use the base name only', async () => {
  const dir = tmpDir();
  const log = captureLog();
  const statePath = path.join(dir, 'state.json');
  const docs = path.join(dir, 'docs');
  fs.mkdirSync(docs);
  const open = path.join(docs, 'Open Essay.docx');
  const closed = path.join(docs, 'Closed.docx');
  fs.writeFileSync(open, buildDocx());
  fs.writeFileSync(closed, buildDocx());
  fs.writeFileSync(path.join(docs, '~$en Essay.docx'), 'owner');
  const c = createDocCleaner({ addinId: ID, statePath, log });
  c.track(pathToFileURL(open).href);
  c.track(closed);

  const first = c.runOnce();
  assert.equal(c.runOnce(), first); // no overlapping passes
  await first;
  assert.deepEqual(c.pending(), [open]);
  assert.equal(stripAddinReference(fs.readFileSync(closed), ID).changed, false);
  assert.equal(stripAddinReference(fs.readFileSync(open), ID).changed, true);
  assert.deepEqual(createDocCleaner({ addinId: ID, statePath, log: quietLog }).pending(), [open]); // persisted

  await c.runOnce();
  assert.deepEqual(c.pending(), [open]);
  fs.rmSync(path.join(docs, '~$en Essay.docx'));
  await c.runOnce();
  assert.deepEqual(c.pending(), []);
  assert.equal(stripAddinReference(fs.readFileSync(open), ID).changed, false);
  assert.deepEqual(fs.readdirSync(docs).sort(), ['Closed.docx', 'Open Essay.docx']);

  const lines = log.lines.filter((l) => l.startsWith('[cleaner]'));
  assert.equal(lines.filter((l) => /is open/.test(l)).length, 1); // not repeated every pass
  assert.ok(lines.some((l) => l.includes('Closed.docx')));
  for (const l of log.lines) assert.ok(!l.includes(docs) && !l.includes(dir), l);
});

test('tracker: one failing file does not stop another; failing and missing files drop after maxAgeMs', async () => {
  const dir = tmpDir();
  const log = captureLog();
  let clock = 1_000_000;
  const bad = path.join(dir, 'Bad.docx');
  const good = path.join(dir, 'Good.docx');
  const gone = path.join(dir, 'Gone.docx');
  // Our part is present but not UTF-8 XML: stripping throws.
  fs.writeFileSync(bad, buildDocx({ ourXml: Buffer.from([0x3c, 0x00, 0x3f, 0x00]).toString('latin1') + `id="${ID}"` }));
  fs.writeFileSync(good, buildDocx());
  const badBytes = fs.readFileSync(bad);
  const c = createDocCleaner({ addinId: ID, statePath: path.join(dir, 'state.json'), log, maxAgeMs: 1000, now: () => clock });
  c.track(bad);
  c.track(gone);
  c.track(good);
  await c.runOnce();
  assert.deepEqual(c.pending(), [bad, gone]);
  assert.equal(stripAddinReference(fs.readFileSync(good), ID).changed, false);
  assert.ok(fs.readFileSync(bad).equals(badBytes));
  assert.ok(log.lines.some((l) => l.startsWith('[cleaner] Bad.docx: could not clean')));
  for (const l of log.lines) assert.ok(!l.includes(dir), l);

  clock += 500;
  await c.runOnce();
  assert.deepEqual(c.pending(), [bad, gone]);
  clock += 1000;
  await c.runOnce();
  assert.deepEqual(c.pending(), []);
  assert.deepEqual(fs.readdirSync(dir).sort(), ['Bad.docx', 'Good.docx', 'state.json']);
});

test('tracker: start() cleans on its timer and stop() ends it', async () => {
  const dir = tmpDir();
  const file = path.join(dir, 'Timed.docx');
  fs.writeFileSync(file, buildDocx());
  const c = createDocCleaner({ addinId: ID, statePath: path.join(dir, 'state.json'), log: quietLog, intervalMs: 20 });
  c.track(file);
  c.start();
  c.start(); // idempotent
  try {
    for (let i = 0; i < 100 && c.pending().length; i++) await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(c.pending(), []);
    assert.equal(stripAddinReference(fs.readFileSync(file), ID).changed, false);
  } finally {
    c.stop();
  }
});

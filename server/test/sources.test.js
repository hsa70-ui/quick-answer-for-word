import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import {
  SourceStore,
  extractBuffer,
  extractDocx,
  extractPptx,
  extractXlsx,
  extractPdf,
  extractHtml,
  extractText,
  normalizeText,
  chunkText,
  tokenize,
  isIgnoredName,
  documentBlock,
  PDF_SCANNED,
} from '../sources.js';
import { buildSystem, GLOBAL_RULES } from '../prompt.js';
import { quietLog, captureLog } from './helpers.js';

// ---------------------------------------------------------------------------
// Test file builders
// ---------------------------------------------------------------------------

function tmpDir(prefix = 'sources-test-') {
  return fs.mkdtempSync(path.join(os.tmpdir(), prefix));
}

function zip(parts) {
  const z = new AdmZip();
  for (const [name, text] of Object.entries(parts)) z.addFile(name, Buffer.from(text, 'utf8'));
  return z.toBuffer();
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

function makeDocx(bodyXml) {
  return zip({
    '[Content_Types].xml': '<?xml version="1.0"?><Types/>',
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document ${W}><w:body>${bodyXml}</w:body></w:document>`,
  });
}

const para = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

function makePptx(slides, order) {
  const parts = {
    'ppt/presentation.xml':
      '<p:presentation xmlns:p="p" xmlns:r="r"><p:sldIdLst>' +
      order.map((n, i) => `<p:sldId id="${256 + i}" r:id="rId${n + 10}"/>`).join('') +
      '</p:sldIdLst></p:presentation>',
    'ppt/_rels/presentation.xml.rels':
      '<Relationships>' + slides.map((_, i) => `<Relationship Id="rId${i + 1 + 10}" Type="slide" Target="slides/slide${i + 1}.xml"/>`).join('') + '</Relationships>',
  };
  slides.forEach((lines, i) => {
    parts[`ppt/slides/slide${i + 1}.xml`] =
      '<p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree><p:sp><p:txBody>' +
      lines.map((l) => `<a:p><a:r><a:t>${l}</a:t></a:r></a:p>`).join('') +
      '</p:txBody></p:sp></p:spTree></p:cSld></p:sld>';
  });
  return zip(parts);
}

function makeXlsx() {
  return zip({
    'xl/workbook.xml':
      '<workbook xmlns:r="r"><sheets><sheet name="Prices &amp; costs" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" r:id="rId2"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels':
      '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="/xl/worksheets/sheet2.xml"/></Relationships>',
    'xl/sharedStrings.xml': '<sst><si><t>Item</t></si><si><t>Price</t></si><si><r><t>Ap</t></r><r><t>ple</t></r></si></sst>',
    'xl/worksheets/sheet1.xml':
      '<worksheet><sheetData>' +
      '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>' +
      '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>1.5</v></c><c r="D2" t="b"><v>1</v></c></row>' +
      '<row r="3"/>' +
      '</sheetData></worksheet>',
    'xl/worksheets/sheet2.xml':
      '<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Inline &lt;text&gt;</t></is></c></row></sheetData></worksheet>',
  });
}

/** A minimal one-page PDF; text === null gives a page with no text (like a scan). */
function makePdf(text) {
  const content = text == null ? '' : `BT /F1 12 Tf 72 720 Td (${text}) Tj ET`;
  const objs = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ];
  let out = '%PDF-1.4\n';
  const offsets = [];
  objs.forEach((o, i) => {
    offsets.push(out.length);
    out += `${i + 1} 0 obj\n${o}\nendobj\n`;
  });
  const xref = out.length;
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('');
  out += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(out, 'latin1');
}

function write(dir, rel, data, mtime) {
  const p = path.join(dir, ...rel.split('/'));
  fs.mkdirSync(path.dirname(p), { recursive: true });
  fs.writeFileSync(p, data);
  if (mtime) fs.utimesSync(p, mtime, mtime);
  return p;
}

const old = (secondsAgo) => new Date(Date.now() - secondsAgo * 1000);

function store(dir, opts = {}) {
  return new SourceStore(dir, { cacheDir: path.join(dir, '..', `${path.basename(dir)}-cache`), log: quietLog, settleMs: 0, ...opts });
}

// ---------------------------------------------------------------------------
// Extractors
// ---------------------------------------------------------------------------

test('docx: paragraphs, tabs, breaks, tables, entities; no duplicate fallback text or tab-stop definitions', () => {
  const body =
    para('Title &amp; &lt;intro&gt;') +
    '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t><w:br/><w:t>C</w:t></w:r></w:p>' +
    '<w:tbl><w:tr><w:tc>' + para('h1') + '</w:tc><w:tc>' + para('h2') + '</w:tc></w:tr>' +
    '<w:tr><w:tc>' + para('v1') + para('more') + '</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>' +
    '<w:p><w:r><mc:AlternateContent><mc:Choice><w:txbxContent>' + para('Box text') + '</w:txbxContent></mc:Choice>' +
    '<mc:Fallback><w:txbxContent>' + para('Box text') + '</w:txbxContent></mc:Fallback></mc:AlternateContent><w:t>After box</w:t></w:r></w:p>' +
    '<w:p><w:r><w:instrText> PAGE </w:instrText><w:delText>deleted</w:delText><w:t>End</w:t></w:r></w:p>';
  const { text } = extractDocx(makeDocx(body));
  assert.equal(text, 'Title & <intro>\nA\tB\nC\nh1 | h2\nv1 more | \nBox text\nAfter box\nEnd');
});

test('pptx: slide text in presentation order with "Slide N" lines', () => {
  const buf = makePptx([['First file slide'], ['Shown first', 'Second line &amp; more']], [2, 1]);
  const { text } = extractPptx(buf);
  assert.equal(text, 'Slide 1\nShown first\nSecond line & more\n\nSlide 2\nFirst file slide');
});

test('xlsx: sheets with names, shared and inline strings, numbers, booleans, gaps', () => {
  const { text } = extractXlsx(makeXlsx());
  assert.equal(text, 'Sheet: Prices & costs\nItem | Price\nApple | 1.5 |  | TRUE\n\nSheet: Second\nInline <text>');
});

test('pdf: text is extracted; a page without text is reported as scanned', async () => {
  const a = await extractPdf(makePdf('Photosynthesis converts light energy into chemical energy.'));
  assert.equal(a.note, null);
  assert.match(a.text, /Photosynthesis converts light energy into chemical energy\./);
  const b = await extractPdf(makePdf(null));
  assert.equal(b.text, '');
  assert.equal(b.note, PDF_SCANNED);
  await assert.rejects(extractPdf(Buffer.from('not a pdf at all')), /damaged/);
});

test('html: tags stripped, script/style dropped, entities decoded, whitespace collapsed', () => {
  const html = '<html><head><title>T</title><style>p{color:red}</style></head><body><h1>Head&nbsp;line</h1>' +
    '<script>alert("x")</script><p>One   two\n three &amp; four</p><table><tr><td>a</td><td>b</td></tr></table></body></html>';
  const { text } = extractHtml(Buffer.from(html));
  const t = normalizeText(text);
  assert.doesNotMatch(t, /alert|color|<|^T$/m);
  assert.match(t, /Head line/);
  assert.match(t, /One two three & four/);
  assert.match(t, /a \| b/);
});

test('text: BOM, latin1 fallback, UTF-16; normalisation of line ends, control characters and blank lines', async () => {
  assert.equal(extractText(Buffer.from([0xef, 0xbb, 0xbf, 0x68, 0x69])).text, 'hi');
  assert.equal(extractText(Buffer.from([0x63, 0x61, 0x66, 0xe9])).text, 'café'); // latin1 é, not valid UTF-8
  assert.equal(extractText(Buffer.from('ü€', 'utf8')).text, 'ü€');
  assert.equal(extractText(Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('wide', 'utf16le')])).text, 'wide');
  assert.equal(normalizeText('  a\r\nb\u0007c\n\n\n\n\n\nd  \n'), 'a\nbc\n\n\nd');
  const r = await extractBuffer(Buffer.from('x,y\r\n1,2\r\n'), '.csv');
  assert.deepEqual(r, { text: 'x,y\n1,2', note: null });
});

test('chunking keeps paragraphs together and never cuts a word', () => {
  const words = Array.from({ length: 900 }, (_, i) => `word${i}`).join(' ');
  const chunks = chunkText(`Short one.\n\nShort two.\n\n${words}`, 1500);
  assert.equal(chunks[0].startsWith('Short one.\n\nShort two.'), true);
  for (const c of chunks) {
    assert.ok(c.length <= 1500, `chunk of ${c.length}`);
    assert.match(c, /^\S/);
    assert.match(c, /\S$/);
  }
  const rejoined = chunks.join(' ').replace(/\s+/g, ' ');
  for (const w of ['word0', 'word450', 'word899']) assert.match(rejoined, new RegExp(`\\b${w}\\b`));
  assert.deepEqual(tokenize('What is the Photosynthesis of a C4 plant? x'), ['photosynthesis', 'c4', 'plant']);
});

// ---------------------------------------------------------------------------
// SourceStore
// ---------------------------------------------------------------------------

test('ignored names are skipped silently; unsupported types are logged once with advice', async () => {
  const dir = tmpDir();
  const log = captureLog();
  write(dir, 'README.txt', 'about the folder');
  write(dir, '~$Notes.docx', 'lock');
  write(dir, '.hidden.txt', 'hidden');
  write(dir, 'empty.txt', '');
  write(dir, 'download.crdownload', 'partial');
  write(dir, 'Thumbs.db', 'x');
  write(dir, '~WRL0001.tmp', 'x');
  write(dir, 'Old.doc', 'binary');
  write(dir, 'pics/photo.png', 'png');
  write(dir, 'sub/Real.txt', 'real text');
  const s = store(dir, { log });
  await s.refresh();
  await s.refresh();
  assert.deepEqual(s.list().map((f) => [f.name, f.status]), [
    ['Old.doc', 'unsupported'],
    ['pics/photo.png', 'unsupported'],
    ['sub/Real.txt', 'ready'],
  ]);
  const doc = log.lines.filter((l) => l.includes('Old.doc'));
  assert.equal(doc.length, 1);
  assert.match(doc[0], /^\[sources\] skipped Old\.doc: \.doc files are not supported.*save it as \.docx or PDF/);
  assert.equal(log.lines.filter((l) => l.includes('photo.png')).length, 1);
  assert.ok(!log.lines.some((l) => l.includes(dir)), 'no full paths in the log');
  assert.equal(isIgnoredName('README.txt', { atRoot: true }), true);
  assert.equal(isIgnoredName('~$x.pptx'), true);
});

test('cache: a second refresh does not convert again; a new store reuses the disk cache; a changed mtime converts again', async () => {
  const dir = tmpDir();
  write(dir, 'Notes.docx', makeDocx(para('Cached text')), old(60));
  const a = store(dir);
  await a.refresh();
  assert.equal(a.conversions, 1);
  await a.refresh();
  assert.equal(a.conversions, 1);
  const b = store(dir);
  await b.refresh();
  assert.equal(b.conversions, 0);
  assert.equal(b.list()[0].status, 'ready');
  fs.utimesSync(path.join(dir, 'Notes.docx'), old(30), old(30));
  await b.refresh();
  assert.equal(b.conversions, 1);
  const cacheFiles = fs.readdirSync(b.cacheDir);
  assert.equal(cacheFiles.length, 1, 'the entry for the old version was removed');
});

test('added, updated and removed files are logged and a removed file disappears', async () => {
  const dir = tmpDir();
  const log = captureLog();
  const s = store(dir, { log });
  await s.refresh();
  assert.ok(log.lines.includes('[sources] no files in the sources folder yet'));
  const p = write(dir, 'Topic.md', 'first version', old(10));
  await s.refresh();
  assert.ok(log.lines.some((l) => /^\[sources\] added Topic\.md \(~\d+ tokens\)$/.test(l)));
  fs.writeFileSync(p, 'second version, longer');
  fs.utimesSync(p, old(5), old(5));
  await s.refresh();
  assert.ok(log.lines.some((l) => /^\[sources\] updated Topic\.md/.test(l)));
  assert.match((await s.select('version')).text, /second version/);
  fs.rmSync(p);
  await s.refresh();
  assert.ok(log.lines.includes('[sources] removed Topic.md'));
  assert.deepEqual(s.list(), []);
  assert.equal((await s.select('version')).text, '');
  assert.deepEqual(fs.readdirSync(s.cacheDir), []);
});

test('a file dropped just before select is included (default settle time)', async () => {
  const dir = tmpDir();
  write(dir, 'existing.txt', 'Existing material.', old(60));
  const s = new SourceStore(dir, { cacheDir: `${dir}-cache`, log: quietLog });
  await s.refresh();
  write(dir, 'just-dropped.txt', 'Fresh material about tectonic plates.');
  const r = await s.select('tectonic plates');
  assert.deepEqual(r.files, ['existing.txt', 'just-dropped.txt']);
  assert.match(r.text, /Fresh material about tectonic plates\./);
});

test('select leaves out files that are not ready in time and logs them', async () => {
  const dir = tmpDir();
  const log = captureLog();
  const s = new SourceStore(dir, { cacheDir: `${dir}-cache`, log, settleMs: 60_000, selectWaitMs: 300 });
  write(dir, 'copying.txt', 'still being copied');
  const r = await s.select('anything');
  assert.equal(r.text, '');
  assert.ok(log.lines.includes('[sources] not ready in time, left out of this answer: copying.txt'));
  assert.equal(s.list()[0].status, 'pending');
});

test('under budget: every file in full, ordered by relative path, names escaped', async () => {
  const dir = tmpDir();
  write(dir, 'b.txt', 'Bee text.');
  write(dir, 'a/c.md', 'Sea text.');
  write(dir, 'a.txt', 'Ay text.');
  write(dir, 'deck.pptx', makePptx([['Slide words']], [1]));
  write(dir, 'sheet.xlsx', makeXlsx());
  write(dir, 'paper.pdf', makePdf('Readable PDF text for the sources folder test.'));
  write(dir, 'scan.pdf', makePdf(null));
  const log = captureLog();
  const s = store(dir, { log });
  const r = await s.select('anything');
  assert.equal(r.partial, false);
  assert.deepEqual(r.files, ['a.txt', 'a/c.md', 'b.txt', 'deck.pptx', 'paper.pdf', 'sheet.xlsx']);
  assert.ok(r.text.startsWith('<document name="a.txt">\nAy text.\n</document>\n\n<document name="a/c.md">\nSea text.\n</document>\n\n<document name="b.txt">'));
  // Windows file names cannot hold " or <, so escaping is checked directly.
  assert.equal(documentBlock('Q"<x.txt', 'Odd </document> name.'), '<document name="Q&quot;&lt;x.txt">\nOdd [/document] name.\n</document>');
  assert.match(r.text, /Readable PDF text/);
  assert.match(r.text, /Slide 1\nSlide words/);
  assert.equal(r.usedTokens, Math.ceil(r.text.length / 4));
  assert.ok(r.totalTokens > 0);
  assert.equal(r.totalFiles, 6);
  assert.ok(log.lines.some((l) => /^\[sources\] skipped scan\.pdf: it looks like a scanned PDF/.test(l)));
  assert.deepEqual(s.list().find((f) => f.name === 'scan.pdf').status, 'skipped');
});

function filler(tag, n) {
  return `Paragraph ${tag}: ` + Array.from({ length: n }, (_, i) => `committee budget meeting item${i}`).join(' ') + '.';
}

test('over budget: only relevant chunks, original order, within budget, partial', async () => {
  const dir = tmpDir();
  const log = captureLog();
  const bio = [];
  for (let i = 0; i < 24; i++) {
    if (i === 3) bio.push('Marker-early: photosynthesis uses chlorophyll to capture light in the leaf.');
    else if (i === 18) bio.push('Marker-late: chlorophyll absorbs red and blue light during photosynthesis.');
    else bio.push(filler(`bio${i}`, 12));
  }
  write(dir, 'biology.txt', bio.join('\n\n'));
  write(dir, 'minutes.txt', Array.from({ length: 24 }, (_, i) => filler(`min${i}`, 12)).join('\n\n'));
  write(dir, 'z-notes.md', 'Photosynthesis summary: light reactions then the Calvin cycle.');
  const s = store(dir, { log, budgetTokens: 1000 });
  const r = await s.select('Explain how photosynthesis and chlorophyll work');
  assert.equal(r.partial, true);
  assert.ok(r.totalTokens > 1000);
  assert.ok(r.usedTokens <= 1000, `used ${r.usedTokens}`);
  assert.equal(r.usedTokens, Math.ceil(r.text.length / 4));
  assert.deepEqual(r.files, ['biology.txt', 'z-notes.md']);
  assert.doesNotMatch(r.text, /minutes\.txt/);
  const early = r.text.indexOf('Marker-early');
  const late = r.text.indexOf('Marker-late');
  assert.ok(early >= 0 && late > early, 'chunks keep their original order');
  assert.match(r.text.slice(early, late), /\n\n\[\.\.\.\]\n\n/);
  assert.ok(r.text.indexOf('<document name="biology.txt">') < r.text.indexOf('<document name="z-notes.md">'));
  assert.equal(r.text.match(/<document name="biology\.txt">/g).length, 1, 'grouped by file');
  assert.ok(log.lines.some((l) => /more than the 1,000 budget: answers will use the most relevant parts only/.test(l)));
  // Over-budget notice once per change, not on every scan.
  await s.refresh();
  await s.select('photosynthesis');
  assert.equal(log.lines.filter((l) => /more than the 1,000 budget/.test(l)).length, 1);

  // A tighter budget is still respected.
  const tight = store(dir, { budgetTokens: 300 });
  const t = await tight.select('photosynthesis chlorophyll');
  assert.ok(t.usedTokens <= 300);
  assert.ok(t.files.length >= 1);
});

test('over budget with no usable question terms: the start of each file, newest first', async () => {
  const dir = tmpDir();
  write(dir, 'older.txt', Array.from({ length: 20 }, (_, i) => filler(`old${i}`, 12)).join('\n\n'), old(3600));
  write(dir, 'newer.txt', Array.from({ length: 20 }, (_, i) => filler(`new${i}`, 12)).join('\n\n'), old(60));
  const s = store(dir, { budgetTokens: 1200 });
  const r = await s.select('What is the ... ?');
  assert.equal(r.partial, true);
  assert.ok(r.usedTokens <= 1200);
  assert.deepEqual(r.files, ['newer.txt', 'older.txt']);
  assert.ok(r.text.startsWith('<document name="newer.txt">\nParagraph new0:'));
  assert.match(r.text, /<document name="older\.txt">\nParagraph old0:/);
  assert.doesNotMatch(r.text, /\[\.\.\.\]/);
});

test('one damaged file does not stop the others; its error is logged once without the full path', async () => {
  const dir = tmpDir();
  const log = captureLog();
  write(dir, 'broken.docx', 'this is not a zip file');
  write(dir, 'broken.pdf', 'this is not a pdf');
  write(dir, 'broken.xlsx', zip({ 'other.xml': '<x/>' }));
  write(dir, 'good.txt', 'Good content.');
  const s = store(dir, { log });
  const r = await s.select('content');
  assert.deepEqual(r.files, ['good.txt']);
  await s.refresh();
  await s.select('content');
  for (const name of ['broken.docx', 'broken.pdf', 'broken.xlsx']) {
    const lines = log.lines.filter((l) => l.includes(name));
    assert.equal(lines.length, 1, name);
    assert.match(lines[0], new RegExp(`^\\[sources\\] ${name.replace('.', '\\.')} could not be read \\(the file is damaged`));
    assert.equal(s.list().find((f) => f.name === name).status, 'error');
  }
  assert.ok(!log.lines.some((l) => l.includes(dir) || l.includes(os.tmpdir())));
});

test('buildSystem adds a final sources block only when there is source text', () => {
  const subject = { name: 'S', instructions: 'i', knowledge: 'k' };
  assert.deepEqual(buildSystem(subject).map((b) => b.kind), ['rules', 'instructions', 'knowledge']);
  assert.deepEqual(buildSystem(subject, null).map((b) => b.kind), ['rules', 'instructions', 'knowledge']);
  assert.deepEqual(buildSystem(subject, { text: '', partial: false }).map((b) => b.kind), ['rules', 'instructions', 'knowledge']);

  const full = buildSystem(subject, { text: '<document name="a.txt">\nFact.\n</document>', partial: false });
  assert.deepEqual(full.map((b) => b.kind), ['rules', 'instructions', 'knowledge', 'sources']);
  assert.equal(full[0].text, GLOBAL_RULES);
  const last = full[3].text;
  assert.ok(last.startsWith('<source_material>\n'));
  assert.ok(last.endsWith('<document name="a.txt">\nFact.\n</document>\n</source_material>'));
  assert.match(last, /source of truth/);
  assert.match(last, /source documents win/);
  assert.match(last, /Do not mention, cite or quote the documents/);
  assert.doesNotMatch(last, /most relevant extracts/);

  const partial = buildSystem({ name: 'S' }, { text: 'x', partial: true });
  assert.deepEqual(partial.map((b) => b.kind), ['rules', 'sources']);
  assert.match(partial[1].text, /Only the most relevant extracts/);
});

// Source documents: one folder (sources/) where the user drops files of any common type.
// Everything in it is converted to plain text (once per file version, cached under
// data/sources-cache/) and sent with every question. A background timer re-scans the
// folder, and select() re-scans again before each answer, so a file dropped a few seconds
// earlier is used. When all sources together are larger than the token budget, only the
// chunks most relevant to the question (BM25) are sent.
//
// Logging rule: file names are always relative to sources/; never full paths or contents.
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import AdmZip from 'adm-zip';
import sanitizeHtml from 'sanitize-html';
import { estimateTokens } from './subjects.js';

// Bump when extraction changes, so cached conversions are redone.
const EXTRACTOR_VERSION = 1;
export const DEFAULT_BUDGET_TOKENS = 60000;
const DEFAULT_CHECK_INTERVAL_MS = 2000;
const DEFAULT_SETTLE_MS = 1500;
const DEFAULT_SELECT_WAIT_MS = 20000;
const POLL_MS = 200;
const CHUNK_CHARS = 1500;
const MAX_FILE_BYTES = 200 * 1024 * 1024;
const MAX_DEPTH = 12;
const MAX_FILES = 5000;
const BUSY_CODES = new Set(['EBUSY', 'EPERM', 'EACCES']);
const CACHE_NAME_RE = /^[0-9a-f]{64}\.json$/;

// ---------------------------------------------------------------------------
// Which files are read
// ---------------------------------------------------------------------------

export const SUPPORTED_EXTENSIONS = ['.txt', '.md', '.csv', '.pdf', '.docx', '.pptx', '.xlsx', '.html', '.htm'];

// Partly downloaded or temporary files: ignored without a message.
const TEMP_EXT = new Set(['.tmp', '.temp', '.crdownload', '.part', '.partial', '.download', '.opdownload', '.lock', '.bak', '.swp']);
const OS_FILES = new Set(['thumbs.db', 'desktop.ini', 'ehthumbs.db', 'icon\r']);

/** True for names that are never sources (lock files, hidden files, OS/Office temp files). */
export function isIgnoredName(name, { atRoot = false } = {}) {
  const lower = name.toLowerCase();
  if (name.startsWith('~$') || name.startsWith('.')) return true;
  if (atRoot && lower === 'readme.txt') return true;
  if (OS_FILES.has(lower)) return true;
  if (TEMP_EXT.has(path.extname(lower))) return true;
  return false;
}

function unsupportedAdvice(ext) {
  const what = ext ? `${ext} files are not supported` : 'files without an extension are not supported';
  switch (ext) {
    case '.doc':
    case '.rtf':
    case '.odt':
    case '.docm':
    case '.dotx':
      return `${what}. Open it in Word and save it as .docx or PDF, then put that copy in the sources folder.`;
    case '.ppt':
    case '.pps':
    case '.ppsx':
    case '.odp':
    case '.pptm':
      return `${what}. Open it in PowerPoint and save it as .pptx or PDF, then put that copy in the sources folder.`;
    case '.xls':
    case '.xlsm':
    case '.xlsb':
    case '.ods':
      return `${what}. Open it in Excel and save it as .xlsx or PDF, then put that copy in the sources folder.`;
    case '.jpg':
    case '.jpeg':
    case '.png':
    case '.gif':
    case '.bmp':
    case '.tif':
    case '.tiff':
    case '.heic':
    case '.webp':
      return `${what}: pictures cannot be read. Type the text into a .docx or .txt file, or use a PDF that has selectable text.`;
    default:
      return `${what}. Save it as PDF or .docx, then put that copy in the sources folder.`;
  }
}

// ---------------------------------------------------------------------------
// Text helpers
// ---------------------------------------------------------------------------

const NAMED_ENTITIES = {
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', ndash: '–', mdash: '—', hellip: '…',
  lsquo: '‘', rsquo: '’', ldquo: '“', rdquo: '”', bull: '•', middot: '·', copy: '©', reg: '®',
  trade: '™', deg: '°', times: '×', divide: '÷', euro: '€', pound: '£', shy: '',
};

/** Decode XML/HTML entities in one pass (so "&amp;lt;" becomes "&lt;", not "<"). */
export function decodeEntities(s) {
  return String(s).replace(/&(#x[0-9a-f]+|#[0-9]+|[a-z]+);/gi, (m, e) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      try {
        return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : '';
      } catch {
        return '';
      }
    }
    const v = NAMED_ENTITIES[e.toLowerCase()];
    return v === undefined ? m : v;
  });
}

/** \r\n -> \n, no control characters, at most 2 blank lines in a row, trimmed. */
export function normalizeText(text) {
  return String(text ?? '')
    .replace(/\r\n?/g, '\n')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F￾￿]/g, '')
    .replace(/[ \t ]+$/gm, '')
    .replace(/\n{4,}/g, '\n\n\n')
    .trim();
}

// ---------------------------------------------------------------------------
// Extractors: Buffer -> { text, note }. `note` explains an empty result.
// ---------------------------------------------------------------------------

/** .txt / .md / .csv: UTF-8 (BOM handled), UTF-16 with a BOM, otherwise latin1. */
export function extractText(buf) {
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) return { text: buf.subarray(2).toString('utf16le'), note: null };
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    const swapped = Buffer.from(buf.subarray(2));
    swapped.swap16();
    return { text: swapped.toString('utf16le'), note: null };
  }
  const body = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf ? buf.subarray(3) : buf;
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(body), note: null };
  } catch {
    return { text: body.toString('latin1'), note: null };
  }
}

/** .html / .htm: tags stripped (script/style content dropped), whitespace collapsed. */
export function extractHtml(buf) {
  // Source line breaks are just spaces in HTML; block elements become line breaks instead.
  let html = extractText(buf).text.replace(/\s+/g, ' ');
  html = html
    .replace(/<\s*br\s*\/?>/gi, '\n')
    .replace(/<\s*\/\s*(p|div|li|tr|h[1-6]|section|article|header|footer|blockquote|pre|table|ul|ol|dl|dt|dd)\s*>/gi, '\n\n')
    .replace(/<\s*\/\s*(td|th)\s*>/gi, ' | ');
  const stripped = sanitizeHtml(html, {
    allowedTags: [],
    allowedAttributes: {},
    nonTextTags: ['script', 'style', 'textarea', 'option', 'noscript', 'head', 'template', 'svg'],
  });
  const text = decodeEntities(stripped)
    .split('\n')
    .map((l) => l.replace(/[ \t ]+/g, ' ').replace(/(\s*\|\s*)+$/, '').trim())
    .join('\n')
    .replace(/\n{3,}/g, '\n\n');
  return { text, note: null };
}

function readZip(buf) {
  try {
    return new AdmZip(buf);
  } catch {
    throw new Error('the file is damaged or is not a real Office file');
  }
}

function zipText(zip, name) {
  const entry = zip.getEntry(name);
  if (!entry) return null;
  return entry.getData().toString('utf8');
}

/** Relationship id -> target part name, for a .rels part (targets resolved against baseDir). */
function readRels(zip, relsName, baseDir) {
  const out = new Map();
  const xml = zipText(zip, relsName);
  if (!xml) return out;
  for (const m of xml.matchAll(/<(?:\w+:)?Relationship\b([^>]*)>/g)) {
    const id = /\bId\s*=\s*"([^"]*)"/.exec(m[1])?.[1];
    const target = /\bTarget\s*=\s*"([^"]*)"/.exec(m[1])?.[1];
    if (!id || !target) continue;
    const t = decodeEntities(target);
    out.set(id, t.startsWith('/') ? t.slice(1) : path.posix.normalize(path.posix.join(baseDir, t)));
  }
  return out;
}

const TAG_RE = /<(\/?)(?:([\w.-]+):)?([\w.-]+)\b[^>]*?(\/?)>|([^<]+)/g;

/** .docx: body paragraphs as lines; tables as " | "-separated cells, one row per line. */
export function extractDocx(buf) {
  const zip = readZip(buf);
  const xml = zipText(zip, 'word/document.xml');
  if (xml == null) throw new Error('the file is damaged or is not a real Word document');
  const lines = [];
  const tables = []; // stack of { rows: [], row: null, cell: null }
  let cur = null; // current paragraph text, null outside a paragraph
  const outer = []; // enclosing paragraphs (text boxes put paragraphs inside paragraphs)
  let inText = false;
  let skipDepth = 0; // inside mc:Fallback (duplicate of mc:Choice content)
  let inTabs = 0; // inside <w:tabs> (tab stop definitions, not tab characters)

  const emitParagraph = (text) => {
    const top = tables[tables.length - 1];
    if (top && top.cell) top.cell.push(text);
    else lines.push(text);
  };

  for (const m of xml.matchAll(TAG_RE)) {
    const [, close, prefix, name, selfClose, text] = m;
    if (text !== undefined) {
      if (inText && !skipDepth && cur !== null) cur += decodeEntities(text);
      continue;
    }
    if (prefix === 'mc' && name === 'Fallback') {
      if (selfClose) continue;
      skipDepth += close ? -1 : 1;
      if (skipDepth < 0) skipDepth = 0;
      continue;
    }
    if (skipDepth || prefix !== 'w') continue;
    switch (name) {
      case 'p':
        if (selfClose) emitParagraph('');
        else if (!close) {
          outer.push(cur);
          cur = '';
        } else if (cur !== null) {
          emitParagraph(cur);
          cur = outer.length ? outer.pop() : null;
        }
        break;
      case 't':
        inText = !close && !selfClose;
        break;
      case 'tabs':
        if (!selfClose) inTabs += close ? -1 : 1;
        break;
      case 'tab':
        if (!close && !inTabs && cur !== null) cur += '\t';
        break;
      case 'br':
      case 'cr':
        if (!close && cur !== null) cur += '\n';
        break;
      case 'tbl':
        if (!close && !selfClose) tables.push({ rows: [], row: null, cell: null });
        else if (close) {
          const t = tables.pop();
          if (t) for (const r of t.rows) emitParagraph(r);
        }
        break;
      case 'tr': {
        const top = tables[tables.length - 1];
        if (!top) break;
        if (!close && !selfClose) top.row = [];
        else if (close && top.row) {
          const row = top.row.join(' | ');
          if (top.row.some((c) => c.trim())) top.rows.push(row);
          top.row = null;
        }
        break;
      }
      case 'tc': {
        const top = tables[tables.length - 1];
        if (!top) break;
        if (!close && !selfClose) top.cell = [];
        else if (close && top.cell) {
          if (top.row) top.row.push(top.cell.map((s) => s.trim()).filter(Boolean).join(' '));
          top.cell = null;
        }
        break;
      }
      default:
        break;
    }
  }
  return { text: lines.join('\n'), note: null };
}

/** Text of DrawingML paragraphs (<a:p>, <a:t>, <a:br>) as lines. */
function drawingText(xml) {
  const lines = [];
  let cur = null;
  let inText = false;
  for (const m of xml.matchAll(TAG_RE)) {
    const [, close, prefix, name, selfClose, text] = m;
    if (text !== undefined) {
      if (inText && cur !== null) cur += decodeEntities(text);
      continue;
    }
    if (prefix !== 'a') continue;
    if (name === 'p') {
      if (!close && !selfClose) cur = '';
      else if (close && cur !== null) {
        if (cur.trim()) lines.push(cur);
        cur = null;
      }
    } else if (name === 't') inText = !close && !selfClose;
    else if (name === 'br' && !close && cur !== null) cur += '\n';
  }
  return lines;
}

/** .pptx: each slide's text, in presentation order, with a "Slide N" line before it. */
export function extractPptx(buf) {
  const zip = readZip(buf);
  let slides = [];
  const pres = zipText(zip, 'ppt/presentation.xml');
  if (pres) {
    const rels = readRels(zip, 'ppt/_rels/presentation.xml.rels', 'ppt');
    for (const m of pres.matchAll(/<(?:\w+:)?sldId\b([^>]*)>/g)) {
      const rid = /\br:id\s*=\s*"([^"]*)"/.exec(m[1])?.[1];
      const target = rid && rels.get(rid);
      if (target && zip.getEntry(target)) slides.push(target);
    }
  }
  if (!slides.length) {
    slides = zip
      .getEntries()
      .map((e) => e.entryName)
      .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => Number(/(\d+)\.xml$/i.exec(a)[1]) - Number(/(\d+)\.xml$/i.exec(b)[1]));
  }
  if (!slides.length && !pres) throw new Error('the file is damaged or is not a real PowerPoint file');
  const parts = slides.map((name, i) => {
    const lines = drawingText(zipText(zip, name) || '');
    return [`Slide ${i + 1}`, ...lines].join('\n');
  });
  return { text: parts.join('\n\n'), note: null };
}

function columnIndex(ref) {
  const letters = /^([A-Z]+)/i.exec(ref || '')?.[1];
  if (!letters) return -1;
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function runsText(xml) {
  // Phonetic runs (<rPh>) are reading aids, not content.
  const body = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
  let out = '';
  for (const m of body.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)) out += decodeEntities(m[1]);
  return out;
}

/** .xlsx: each sheet's rows as " | "-separated cells, with a "Sheet: name" line before it. */
export function extractXlsx(buf) {
  const zip = readZip(buf);
  const shared = [];
  const sst = zipText(zip, 'xl/sharedStrings.xml');
  if (sst) for (const m of sst.matchAll(/<(?:\w+:)?si\b[^>]*>([\s\S]*?)<\/(?:\w+:)?si>/g)) shared.push(runsText(m[1]));

  let sheets = [];
  const wb = zipText(zip, 'xl/workbook.xml');
  if (wb) {
    const rels = readRels(zip, 'xl/_rels/workbook.xml.rels', 'xl');
    for (const m of wb.matchAll(/<(?:\w+:)?sheet\b([^>]*)>/g)) {
      const name = decodeEntities(/\bname\s*=\s*"([^"]*)"/.exec(m[1])?.[1] ?? '');
      const rid = /\br:id\s*=\s*"([^"]*)"/.exec(m[1])?.[1];
      const target = rid && rels.get(rid);
      if (target && zip.getEntry(target)) sheets.push({ name, part: target });
    }
  } else {
    throw new Error('the file is damaged or is not a real Excel file');
  }
  if (!sheets.length) {
    sheets = zip
      .getEntries()
      .map((e) => e.entryName)
      .filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n))
      .sort((a, b) => Number(/(\d+)\.xml$/i.exec(a)[1]) - Number(/(\d+)\.xml$/i.exec(b)[1]))
      .map((part, i) => ({ name: `Sheet${i + 1}`, part }));
  }

  const parts = [];
  for (const { name, part } of sheets) {
    const xml = zipText(zip, part) || '';
    const rows = [];
    for (const rm of xml.matchAll(/<(?:\w+:)?row\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g)) {
      const cells = [];
      for (const cm of (rm[1] || '').matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
        const attrs = cm[1];
        const inner = cm[2] || '';
        const type = /\bt\s*=\s*"([^"]*)"/.exec(attrs)?.[1] || 'n';
        const col = columnIndex(/\br\s*=\s*"([^"]*)"/.exec(attrs)?.[1]);
        const v = /<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/.exec(inner)?.[1];
        let value = '';
        if (type === 's') value = shared[Number.parseInt(v, 10)] ?? '';
        else if (type === 'inlineStr') value = runsText(/<(?:\w+:)?is>([\s\S]*?)<\/(?:\w+:)?is>/.exec(inner)?.[1] || '');
        else if (type === 'b') value = v === '1' ? 'TRUE' : v === '0' ? 'FALSE' : '';
        else value = v !== undefined ? decodeEntities(v) : '';
        value = value.replace(/\s*\n\s*/g, ' ').trim();
        const at = col >= 0 ? col : cells.length;
        while (cells.length < at) cells.push('');
        cells[at] = value;
      }
      while (cells.length && !cells[cells.length - 1]) cells.pop();
      if (cells.length) rows.push(cells.join(' | '));
    }
    parts.push([`Sheet: ${name}`, ...rows].join('\n'));
  }
  return { text: parts.join('\n\n'), note: null };
}

let pdfjsPromise = null;
function loadPdfjs() {
  if (!pdfjsPromise) pdfjsPromise = import('pdfjs-dist/legacy/build/pdf.mjs').catch(() => null);
  return pdfjsPromise;
}

export const PDF_NOT_INSTALLED = 'PDF support is not installed (run "npm install" in the project folder, then restart the helper)';
export const PDF_SCANNED = 'it looks like a scanned PDF (pictures of pages, no text), which cannot be read. Use a PDF with selectable text, or type the text into a .docx file';

/** .pdf: text of each page via pdf.js (no rendering). A PDF with pages but almost no text is a scan. */
export async function extractPdf(buf) {
  const pdfjs = await loadPdfjs();
  if (!pdfjs) return { text: '', note: PDF_NOT_INSTALLED };
  const task = pdfjs.getDocument({
    data: new Uint8Array(buf),
    verbosity: 0,
    isEvalSupported: false,
    disableFontFace: true,
    useSystemFonts: false,
    stopAtErrors: false,
  });
  try {
    let doc;
    try {
      doc = await task.promise;
    } catch (err) {
      if (err?.name === 'PasswordException') return { text: '', note: 'the PDF is password-protected. Save a copy without a password' };
      throw new Error('the file is damaged or is not a real PDF');
    }
    const pages = [];
    for (let n = 1; n <= doc.numPages; n++) {
      try {
        const page = await doc.getPage(n);
        const content = await page.getTextContent();
        let out = '';
        let lastY = null;
        for (const item of content.items) {
          if (typeof item.str !== 'string') continue;
          const y = Array.isArray(item.transform) ? item.transform[5] : null;
          if (lastY !== null && y !== null && Math.abs(y - lastY) > 2 && out && !out.endsWith('\n')) out += '\n';
          out += item.str;
          if (item.hasEOL) out += '\n';
          if (y !== null) lastY = y;
        }
        pages.push(out.replace(/[ \t]+\n/g, '\n').trim());
        page.cleanup?.();
      } catch {
        pages.push('');
      }
    }
    const text = pages.filter(Boolean).join('\n\n');
    const visible = text.replace(/\s+/g, '').length;
    if (doc.numPages > 0 && visible < Math.max(20, doc.numPages * 10)) return { text: '', note: PDF_SCANNED };
    return { text, note: null };
  } finally {
    await task.destroy().catch(() => {});
  }
}

const EXTRACTORS = {
  '.txt': extractText,
  '.md': extractText,
  '.csv': extractText,
  '.html': extractHtml,
  '.htm': extractHtml,
  '.docx': extractDocx,
  '.pptx': extractPptx,
  '.xlsx': extractXlsx,
  '.pdf': extractPdf,
};

/** Convert a file's bytes to normalised plain text. Throws on damaged files. */
export async function extractBuffer(buf, ext) {
  const fn = EXTRACTORS[ext];
  if (!fn) return { text: '', note: unsupportedAdvice(ext) };
  const { text, note } = await fn(buf);
  return { text: normalizeText(text), note: note || null };
}

// ---------------------------------------------------------------------------
// Chunking and ranking
// ---------------------------------------------------------------------------

function splitAtWords(s, size) {
  const out = [];
  let rest = s;
  while (rest.length > size) {
    let cut = -1;
    for (let i = size; i > 0; i--) {
      if (/\s/.test(rest[i])) {
        cut = i;
        break;
      }
    }
    if (cut <= 0) cut = size; // one "word" longer than a chunk: no boundary to respect
    out.push(rest.slice(0, cut).trimEnd());
    rest = rest.slice(cut).trimStart();
  }
  if (rest) out.push(rest);
  return out;
}

function splitLong(paragraph, size) {
  const out = [];
  let cur = '';
  for (const line of paragraph.split('\n')) {
    const pieces = line.length > size ? splitAtWords(line, size) : [line];
    for (const p of pieces) {
      if (!cur) cur = p;
      else if (cur.length + 1 + p.length <= size) cur += `\n${p}`;
      else {
        out.push(cur);
        cur = p;
      }
    }
  }
  if (cur) out.push(cur);
  return out;
}

/** Split text into chunks of about `size` characters on paragraph boundaries, never mid-word. */
export function chunkText(text, size = CHUNK_CHARS) {
  const pieces = [];
  for (const para of String(text).split(/\n\s*\n/)) {
    const p = para.trim();
    if (!p) continue;
    if (p.length <= size) pieces.push(p);
    else pieces.push(...splitLong(p, size));
  }
  const chunks = [];
  let cur = '';
  for (const p of pieces) {
    if (!cur) cur = p;
    else if (cur.length + 2 + p.length <= size) cur += `\n\n${p}`;
    else {
      chunks.push(cur);
      cur = p;
    }
  }
  if (cur) chunks.push(cur);
  return chunks;
}

const STOP_WORDS = new Set(
  (
    'a an and are as at be been but by can could did do does for from had has have how i if in into is it its ' +
    'me my no not of on or our she he so such than that the their them then there these they this those to ' +
    'was we were what when where which while who whom why will with would you your yours about above after ' +
    'again all also am any because before being below between both each few further here more most other ' +
    'out over own same should some very just only up down off once under until us his her hers him itself ' +
    'themselves ourselves myself yourself explain describe discuss answer question give state define write briefly'
  ).split(' '),
);

/** Lower-cased word tokens, stop words and 1-character tokens removed. */
export function tokenize(text) {
  const out = [];
  for (const m of String(text).toLowerCase().matchAll(/[\p{L}\p{N}]+/gu)) {
    const w = m[0];
    if (w.length >= 2 && !STOP_WORDS.has(w)) out.push(w);
  }
  return out;
}

function termStats(chunk) {
  if (!chunk.tf) {
    const tf = new Map();
    const toks = tokenize(chunk.text);
    for (const t of toks) tf.set(t, (tf.get(t) || 0) + 1);
    chunk.tf = tf;
    chunk.len = toks.length;
  }
  return chunk;
}

/** BM25 scores of `chunks` (objects with .text) for the query terms. */
export function bm25Scores(chunks, terms, { k1 = 1.2, b = 0.75 } = {}) {
  const N = chunks.length;
  if (!N || !terms.length) return new Array(N).fill(0);
  for (const c of chunks) termStats(c);
  const avgdl = chunks.reduce((s, c) => s + c.len, 0) / N || 1;
  const idf = new Map();
  for (const t of terms) {
    let df = 0;
    for (const c of chunks) if (c.tf.has(t)) df++;
    idf.set(t, Math.log(1 + (N - df + 0.5) / (df + 0.5)));
  }
  return chunks.map((c) => {
    let score = 0;
    for (const t of terms) {
      const f = c.tf.get(t);
      if (!f) continue;
      score += idf.get(t) * ((f * (k1 + 1)) / (f + k1 * (1 - b + (b * c.len) / avgdl)));
    }
    return score;
  });
}

// ---------------------------------------------------------------------------
// Prompt text
// ---------------------------------------------------------------------------

function escapeName(name) {
  return String(name).replace(/"/g, '&quot;').replace(/</g, '&lt;');
}

// The documents are wrapped in our own tags; neutralise look-alike closing tags inside them.
function guardBody(text) {
  return text.replace(/<\s*\/\s*(document|source_material)\s*>/gi, '[/$1]');
}

/** One file as it appears in the prompt. */
export function documentBlock(name, body) {
  return `<document name="${escapeName(name)}">\n${guardBody(body)}\n</document>`;
}

const SEPARATOR = '\n\n[...]\n\n';

function wrapperCost(name) {
  return estimateTokens(documentBlock(name, '')) + 1;
}

function chunkCost(chunk) {
  return Math.ceil((chunk.text.length + SEPARATOR.length) / 4);
}

function byPath(a, b) {
  const x = a.rel.toLowerCase();
  const y = b.rel.toLowerCase();
  return x < y ? -1 : x > y ? 1 : a.rel < b.rel ? -1 : a.rel > b.rel ? 1 : 0;
}

// ---------------------------------------------------------------------------
// SourceStore
// ---------------------------------------------------------------------------

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, Math.max(0, ms)));
}

/** Resolves true when `p` settles before `ms`, false otherwise. Never rejects. */
function within(p, ms) {
  let timer;
  return Promise.race([
    p.then(
      () => true,
      () => true,
    ),
    new Promise((resolve) => {
      timer = setTimeout(() => resolve(false), Math.max(0, ms));
    }),
  ]).finally(() => clearTimeout(timer));
}

function fmt(n) {
  return Number(n).toLocaleString('en-US');
}

export class SourceStore {
  /**
   * @param {string} dir  the sources folder
   * @param {object} [opts]
   * @param {string} [opts.cacheDir]        where converted text is kept (none = memory only)
   * @param {Console} [opts.log]
   * @param {number} [opts.budgetTokens]    most source tokens sent with one answer
   * @param {number} [opts.checkIntervalMs] background re-scan interval
   * @param {number} [opts.settleMs]        a file must be unchanged this long before it is read
   * @param {number} [opts.selectWaitMs]    longest select() waits for conversions
   */
  constructor(dir, { cacheDir = null, log = console, budgetTokens = DEFAULT_BUDGET_TOKENS, checkIntervalMs = DEFAULT_CHECK_INTERVAL_MS, settleMs = DEFAULT_SETTLE_MS, selectWaitMs = DEFAULT_SELECT_WAIT_MS } = {}) {
    this.dir = dir;
    this.cacheDir = cacheDir;
    this.log = log;
    this.budgetTokens = budgetTokens > 0 ? budgetTokens : DEFAULT_BUDGET_TOKENS;
    this.checkIntervalMs = checkIntervalMs > 0 ? checkIntervalMs : DEFAULT_CHECK_INTERVAL_MS;
    this.settleMs = settleMs >= 0 ? settleMs : DEFAULT_SETTLE_MS;
    this.selectWaitMs = selectWaitMs >= 0 ? selectWaitMs : DEFAULT_SELECT_WAIT_MS;
    /** rel -> { rel, ext, key, size, mtimeMs, status, text, tokens, note, chunks } */
    this.entries = new Map();
    /** rel -> { stateKey, since, first } : when the current size/mtime was first observed */
    this.seen = new Map();
    /** files found but not converted yet (still being copied, or waiting their turn) */
    this.pending = new Set();
    this.busyLogged = new Set();
    this.conversions = 0;
    this.scans = 0;
    this.timer = null;
    this._running = null;
    this._budgetSignature = null;
  }

  start() {
    if (this.timer) return this;
    try {
      fs.mkdirSync(this.dir, { recursive: true });
    } catch {
      /* reported by the scan */
    }
    this.refresh().catch((err) => this.log.warn(`[sources] scan failed (${this._reason(err)})`));
    this.timer = setInterval(() => {
      this.refresh().catch((err) => this.log.warn(`[sources] scan failed (${this._reason(err)})`));
    }, this.checkIntervalMs);
    this.timer.unref?.();
    return this;
  }

  stop() {
    if (this.timer) clearInterval(this.timer);
    this.timer = null;
  }

  /** One scan of the folder plus any needed conversions. Concurrent calls share the running scan. */
  refresh() {
    if (!this._running) {
      this._running = this._scan().finally(() => {
        this._running = null;
      });
    }
    return this._running;
  }

  /** Every file the store knows about (no contents). */
  list() {
    return [...this.entries.values()]
      .sort(byPath)
      .map((e) => {
        const item = { name: e.rel, tokens: e.tokens || 0, status: this.pending.has(e.rel) ? 'pending' : e.status };
        if (e.note) item.note = e.note;
        return item;
      })
      .concat(
        [...this.pending]
          .filter((rel) => !this.entries.has(rel))
          .sort()
          .map((rel) => ({ name: rel, tokens: 0, status: 'pending' })),
      );
  }

  /** Totals for the files that are in use. */
  totals() {
    const ready = this._ready();
    const totalTokens = ready.reduce((s, e) => s + e.tokens, 0);
    return { files: ready.length, totalTokens, budgetTokens: this.budgetTokens, overBudget: totalTokens > this.budgetTokens };
  }

  /**
   * Source text for one answer. Re-scans first (waiting at most selectWaitMs for
   * conversions) so a file dropped just before the question is included.
   * @returns {Promise<{text:string, files:string[], usedTokens:number, totalTokens:number, partial:boolean, totalFiles:number}>}
   */
  async select(question) {
    const deadline = Date.now() + this.selectWaitMs;
    try {
      if (this._running) await within(this._running, deadline - Date.now());
      for (;;) {
        const left = deadline - Date.now();
        if (left <= 0) break;
        if (!(await within(this.refresh(), left))) break;
        if (!this.pending.size) break;
        await sleep(Math.min(POLL_MS, deadline - Date.now()));
      }
    } catch (err) {
      this.log.warn(`[sources] scan failed (${this._reason(err)})`);
    }
    if (this.pending.size) {
      this.log.info(`[sources] not ready in time, left out of this answer: ${[...this.pending].sort().join(', ')}`);
    }
    return this._pick(question);
  }

  // --- internals -----------------------------------------------------------

  _ready() {
    return [...this.entries.values()].filter((e) => e.status === 'ready' && e.text).sort(byPath);
  }

  _reason(err) {
    if (err?.code) return err.code;
    let msg = String(err?.message || err || 'error');
    msg = msg.split(this.dir).join('<sources>');
    msg = msg.replace(/[A-Za-z]:[\\/][^\s'"]*/g, '<path>').replace(/(^|\s)\/[^\s'"]+/g, '$1<path>');
    return msg.replace(/[\r\n]+/g, ' ').slice(0, 200);
  }

  async _walk() {
    const out = [];
    const visit = async (abs, rel, depth) => {
      let items;
      try {
        items = await fsp.readdir(abs, { withFileTypes: true });
      } catch (err) {
        if (depth === 0 && err?.code !== 'ENOENT') this.log.warn(`[sources] could not read the sources folder (${this._reason(err)})`);
        return;
      }
      items.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
      for (const d of items) {
        if (out.length >= MAX_FILES) return;
        if (isIgnoredName(d.name, { atRoot: depth === 0 })) continue;
        const childAbs = path.join(abs, d.name);
        const childRel = rel ? `${rel}/${d.name}` : d.name;
        if (d.isDirectory()) {
          if (depth < MAX_DEPTH) await visit(childAbs, childRel, depth + 1);
        } else if (d.isFile()) {
          let st;
          try {
            st = await fsp.stat(childAbs);
          } catch {
            continue;
          }
          if (st.size === 0) continue;
          out.push({ rel: childRel, abs: childAbs, size: st.size, mtimeMs: st.mtimeMs, ext: path.extname(d.name).toLowerCase() });
        }
      }
    };
    await visit(this.dir, '', 0);
    return out;
  }

  _cacheKey(f) {
    return crypto.createHash('sha256').update(`v${EXTRACTOR_VERSION}|${f.rel}|${f.size}|${f.mtimeMs}`).digest('hex');
  }

  _cachePath(key) {
    return path.join(this.cacheDir, `${key}.json`);
  }

  async _readCache(key) {
    if (!this.cacheDir) return null;
    try {
      const data = JSON.parse(await fsp.readFile(this._cachePath(key), 'utf8'));
      if (data && typeof data.text === 'string') return { text: data.text, note: typeof data.note === 'string' ? data.note : null };
    } catch {
      /* not cached */
    }
    return null;
  }

  async _writeCache(key, result) {
    if (!this.cacheDir) return;
    try {
      await fsp.mkdir(this.cacheDir, { recursive: true });
      const tmp = `${this._cachePath(key)}.${process.pid}.tmp`;
      await fsp.writeFile(tmp, JSON.stringify({ v: EXTRACTOR_VERSION, text: result.text, note: result.note }), 'utf8');
      await fsp.rename(tmp, this._cachePath(key));
    } catch (err) {
      this.log.warn(`[sources] could not save converted text to the cache (${this._reason(err)})`);
    }
  }

  async _cleanCache(keep) {
    if (!this.cacheDir) return;
    let names;
    try {
      names = await fsp.readdir(this.cacheDir);
    } catch {
      return;
    }
    for (const name of names) {
      if (CACHE_NAME_RE.test(name) && !keep.has(name.slice(0, 64))) await fsp.rm(path.join(this.cacheDir, name), { force: true }).catch(() => {});
    }
  }

  _isSettled(f, now) {
    const stateKey = `${f.size}:${f.mtimeMs}`;
    let s = this.seen.get(f.rel);
    if (!s || s.stateKey !== stateKey) {
      s = { stateKey, since: now, first: !s };
      this.seen.set(f.rel, s);
    }
    if (now - s.since >= this.settleMs) return true;
    // Seen for the first time and not modified recently: already complete (e.g. at startup).
    return s.first && now - f.mtimeMs >= this.settleMs;
  }

  async _scan() {
    const initial = this.scans === 0;
    this.scans++;
    const found = await this._walk();
    const now = Date.now();
    const present = new Set(found.map((f) => f.rel));
    const keep = new Set();
    let changed = false;

    // Removed files.
    for (const [rel, e] of this.entries) {
      if (present.has(rel)) continue;
      this.entries.delete(rel);
      if (e.status !== 'unsupported') this.log.info(`[sources] removed ${rel}`);
      changed = true;
    }
    for (const rel of [...this.seen.keys()]) if (!present.has(rel)) this.seen.delete(rel);
    for (const rel of [...this.busyLogged]) if (!present.has(rel)) this.busyLogged.delete(rel);

    // Files that need work.
    const todo = [];
    for (const f of found) {
      if (!EXTRACTORS[f.ext]) {
        const e = this.entries.get(f.rel);
        if (!e || e.status !== 'unsupported') {
          const note = unsupportedAdvice(f.ext);
          this.entries.set(f.rel, { rel: f.rel, ext: f.ext, key: null, status: 'unsupported', text: '', tokens: 0, note });
          this.log.info(`[sources] skipped ${f.rel}: ${note}`);
        }
        continue;
      }
      f.key = this._cacheKey(f);
      keep.add(f.key);
      const e = this.entries.get(f.rel);
      if (e && e.key === f.key) continue;
      todo.push(f);
    }
    this.pending = new Set(todo.map((f) => f.rel));

    for (const f of todo) {
      if (f.size > MAX_FILE_BYTES) {
        this._setEntry(f, { text: '', note: `the file is larger than ${fmt(MAX_FILE_BYTES / 1024 / 1024)} MB` }, initial);
        this.pending.delete(f.rel);
        changed = true;
        continue;
      }
      if (!this._isSettled(f, Date.now())) continue; // still being copied: next pass
      let result = await this._readCache(f.key);
      if (!result) {
        let buf;
        try {
          buf = await fsp.readFile(f.abs);
        } catch (err) {
          if (BUSY_CODES.has(err?.code)) {
            if (!this.busyLogged.has(f.rel)) this.log.info(`[sources] ${f.rel} is in use by another program; it will be read when it is free`);
            this.busyLogged.add(f.rel);
            continue;
          }
          if (err?.code === 'ENOENT') {
            this.pending.delete(f.rel);
            continue;
          }
          result = { error: err };
        }
        if (buf) {
          // The file changed while we were reading it: try again on the next pass.
          if (buf.length !== f.size) continue;
          try {
            this.conversions++;
            result = await extractBuffer(buf, f.ext);
            await this._writeCache(f.key, result);
          } catch (err) {
            result = { error: err };
          }
        }
      }
      this.busyLogged.delete(f.rel);
      this._setEntry(f, result, initial);
      this.pending.delete(f.rel);
      changed = true;
    }

    await this._cleanCache(keep);

    if (initial) {
      const t = this.totals();
      const waiting = this.pending.size ? ` (${this.pending.size} more being read)` : '';
      this.log.info(
        t.files
          ? `[sources] ${t.files} file(s) in use, ~${fmt(t.totalTokens)} tokens est.${waiting}`
          : `[sources] no files in the sources folder yet${waiting}`,
      );
    }
    if (initial || changed) this._checkBudget();
  }

  _setEntry(f, result, quiet) {
    const prev = this.entries.get(f.rel);
    const base = { rel: f.rel, ext: f.ext, key: f.key, size: f.size, mtimeMs: f.mtimeMs, chunks: null };
    if (result.error) {
      const note = `could not be read (${this._reason(result.error)})`;
      this.entries.set(f.rel, { ...base, status: 'error', text: '', tokens: 0, note });
      this.log.warn(`[sources] ${f.rel} ${note}; it is left out until the file changes`);
      return;
    }
    if (!result.text) {
      const note = result.note || 'no text found in the file';
      this.entries.set(f.rel, { ...base, status: 'skipped', text: '', tokens: 0, note });
      this.log.info(`[sources] skipped ${f.rel}: ${note}`);
      return;
    }
    const tokens = estimateTokens(result.text);
    this.entries.set(f.rel, { ...base, status: 'ready', text: result.text, tokens, note: null });
    if (!quiet) this.log.info(`[sources] ${prev ? 'updated' : 'added'} ${f.rel} (~${fmt(tokens)} tokens)`);
  }

  _checkBudget() {
    const t = this.totals();
    const sig = t.overBudget ? this._ready().map((e) => e.key).join('|') : null;
    if (sig && sig !== this._budgetSignature) {
      this.log.info(
        `[sources] all sources together are ~${fmt(t.totalTokens)} tokens, more than the ${fmt(this.budgetTokens)} budget: ` +
          'answers will use the most relevant parts only',
      );
    }
    this._budgetSignature = sig;
  }

  _chunksOf(e) {
    if (!e.chunks) e.chunks = chunkText(e.text).map((text, index) => ({ entry: e, index, text }));
    return e.chunks;
  }

  _pick(question) {
    const ready = this._ready();
    const totalTokens = ready.reduce((s, e) => s + e.tokens, 0);
    const empty = { text: '', files: [], usedTokens: 0, totalTokens, partial: false, totalFiles: ready.length };
    if (!ready.length) return empty;

    const full = ready.map((e) => documentBlock(e.rel, e.text)).join('\n\n');
    if (estimateTokens(full) <= this.budgetTokens) {
      return { text: full, files: ready.map((e) => e.rel), usedTokens: estimateTokens(full), totalTokens, partial: false, totalFiles: ready.length };
    }

    const chunks = ready.flatMap((e) => this._chunksOf(e));
    const terms = [...new Set(tokenize(question))];
    const scores = bm25Scores(chunks, terms);
    let order = chunks.map((c, i) => ({ c, s: scores[i], i })).filter((x) => x.s > 0);
    let fileOrder;
    const ranked = order.length > 0;
    if (ranked) {
      order.sort((a, b) => b.s - a.s || a.i - b.i);
      order = order.map((x) => x.c);
      fileOrder = ready;
    } else {
      // No usable terms (or none found): the start of each file, newest file first, round-robin.
      fileOrder = [...ready].sort((a, b) => b.mtimeMs - a.mtimeMs || byPath(a, b));
      order = [];
      const most = Math.max(...fileOrder.map((e) => this._chunksOf(e).length));
      for (let i = 0; i < most; i++) for (const e of fileOrder) if (e.chunks[i]) order.push(e.chunks[i]);
    }

    const chosen = new Map(); // entry -> Set(index)
    const stopped = new Set(); // start-of-file mode: a file stops at its first chunk that does not fit
    let used = 0;
    for (const c of order) {
      if (!ranked && stopped.has(c.entry)) continue;
      const cost = chunkCost(c) + (chosen.has(c.entry) ? 0 : wrapperCost(c.entry.rel));
      if (used + cost > this.budgetTokens) {
        stopped.add(c.entry);
        continue;
      }
      used += cost;
      if (!chosen.has(c.entry)) chosen.set(c.entry, new Set());
      chosen.get(c.entry).add(c.index);
    }
    if (!chosen.size) return { ...empty, partial: true };

    const blocks = [];
    const files = [];
    for (const e of fileOrder) {
      const set = chosen.get(e);
      if (!set) continue;
      const idx = [...set].sort((a, b) => a - b);
      let body = '';
      idx.forEach((n, k) => {
        if (k > 0) body += n === idx[k - 1] + 1 ? '\n\n' : SEPARATOR;
        body += e.chunks[n].text;
      });
      blocks.push(documentBlock(e.rel, body));
      files.push(e.rel);
    }
    const text = blocks.join('\n\n');
    return { text, files, usedTokens: estimateTokens(text), totalTokens, partial: true, totalFiles: ready.length };
  }
}

// Document cleaner: removes this add-in's hidden reference from saved Word files.
//
// When the add-in has been used in a document and the document is saved, Word writes a
// task-pane add-in entry into the .docx (word/webextensions/...). It holds the add-in id
// and the catalog path on this PC. The cleaner removes exactly what Word's own
// "Inspect Document -> Task Pane Add-ins -> Remove All" removes, for this add-in only,
// once Word has closed the file. It only ever touches files the add-in reported.
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import AdmZip from 'adm-zip';
import { ROOT_DIR } from './config.js';

export const DOC_EXTENSIONS = ['.docx', '.docm', '.dotx', '.dotm'];
export const DEFAULT_STATE_PATH = path.join(ROOT_DIR, 'data', 'doc-cleaner.json');
const DAY_MS = 24 * 60 * 60 * 1000;
const MAX_URL_CHARS = 4096;
const BUSY_CODES = new Set(['EBUSY', 'EPERM', 'EACCES']);

const CONTENT_TYPES = '[Content_Types].xml';
const ROOT_RELS = '_rels/.rels';
const TASKPANES = 'word/webextensions/taskpanes.xml';
const TASKPANES_RELS = 'word/webextensions/_rels/taskpanes.xml.rels';
const WEBEXT_PART = /^word\/webextensions\/webextension[^/]*\.xml$/i;
const TASKPANES_REL_TYPE = /\/webextensiontaskpanes$/i;

// ---------------------------------------------------------------------------
// Pure part: buffer in, buffer out
// ---------------------------------------------------------------------------

function normId(id) {
  return String(id ?? '').trim().replace(/^\{|\}$/g, '').toLowerCase();
}

function decodeXml(buf, name) {
  if (buf.includes(0)) throw new Error(`${name} is not UTF-8 XML`);
  return buf.toString('utf8');
}

function attr(attrs, name) {
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*("([^"]*)"|'([^']*)')`).exec(attrs);
  return m ? (m[2] ?? m[3]) : null;
}

/** id of the first (primary) <we:reference> in a webextension part, or null. */
function referenceId(xml) {
  const m = /<(?:[\w.-]+:)?reference\b([^>]*)>/.exec(xml);
  return m ? attr(m[1], 'id') : null;
}

/** <Relationship> elements of a .rels part: [{ raw, id, type, target, external }]. */
function parseRels(xml) {
  const out = [];
  const re = /<(?:[\w.-]+:)?Relationship\b([^>]*?)(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?Relationship\s*>)/g;
  for (const m of xml.matchAll(re)) {
    out.push({
      raw: m[0],
      id: attr(m[1], 'Id'),
      type: attr(m[1], 'Type') || '',
      target: attr(m[1], 'Target') || '',
      external: /^external$/i.test(attr(m[1], 'TargetMode') || ''),
    });
  }
  return out;
}

/** Package part name (lower case, no leading slash) a relationship in relsName points at. */
function resolveTarget(relsName, target) {
  let t = target;
  try { t = decodeURIComponent(t); } catch { /* keep as is */ }
  t = t.replace(/\\/g, '/');
  // "x/_rels/y.rels" describes "x/y"; "_rels/.rels" describes the package root.
  const sourceDir = path.posix.dirname(path.posix.dirname(relsName));
  const joined = t.startsWith('/') ? t : path.posix.join(sourceDir === '.' ? '' : sourceDir, t);
  return path.posix.normalize(joined).replace(/^\/+/, '').toLowerCase();
}

function relsPartFor(name) {
  return `${path.posix.dirname(name)}/_rels/${path.posix.basename(name)}.rels`.replace(/^\.\//, '');
}

function rootElement(xml) {
  const m = /<([A-Za-z_][\w.:-]*)/.exec(xml.replace(/<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<![^>]*>/g, ''));
  return m ? m[1] : null;
}

function looksLikeXmlWithRoot(text, root) {
  const t = text.replace(/^\uFEFF/, '');
  if (!t.startsWith('<?xml') || !root) return false;
  const esc = root.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  if (!new RegExp(`<${esc}[\\s>/]`).test(t)) return false;
  return new RegExp(`</${esc}\\s*>\\s*$`).test(t) || new RegExp(`<${esc}\\b[^>]*/>\\s*$`).test(t);
}

function openZip(buffer) {
  try {
    const zip = new AdmZip(buffer, { noSort: true });
    const entries = zip.getEntries();
    return { zip, entries };
  } catch (err) {
    const e = new Error(`not a valid Word file (zip): ${err.message}`);
    e.code = 'NOT_A_ZIP';
    throw e;
  }
}

/**
 * Remove this add-in's task-pane reference from a .docx/.docm/.dotx/.dotm held in memory.
 * Returns { changed, buffer, removed } where removed lists the deleted part names.
 * Throws (err.code 'NOT_A_ZIP') for input that is not a zip, and throws if the rewritten
 * package does not pass verification. Never touches other add-ins' entries.
 */
export function stripAddinReference(buffer, addinId) {
  if (!Buffer.isBuffer(buffer)) throw new TypeError('stripAddinReference: buffer must be a Buffer');
  const want = normId(addinId);
  if (!want) throw new TypeError('stripAddinReference: addinId is required');

  const { zip, entries } = openZip(buffer);
  const byName = new Map(); // lower-case name -> entry
  for (const e of entries) byName.set(e.entryName.toLowerCase(), e);
  const original = new Map(entries.map((e) => [e.entryName, e.getData()]));
  const textOf = (lower) => {
    const e = byName.get(lower);
    return e ? decodeXml(original.get(e.entryName), e.entryName) : null;
  };
  const unchanged = { changed: false, buffer, removed: [] };

  // 1. Our webextension parts.
  let ours = entries
    .filter((e) => !e.isDirectory && WEBEXT_PART.test(e.entryName))
    .filter((e) => normId(referenceId(textOf(e.entryName.toLowerCase()))) === want)
    .map((e) => e.entryName.toLowerCase());
  if (!ours.length) return unchanged;

  // A part also used from anywhere other than taskpanes.xml (e.g. a content add-in in the
  // document body) is left alone: removing it would leave a dangling reference.
  const ownRels = new Set(ours.map(relsPartFor));
  const usedElsewhere = new Set();
  for (const e of entries) {
    const lower = e.entryName.toLowerCase();
    if (e.isDirectory || !lower.endsWith('.rels') || lower === TASKPANES_RELS || ownRels.has(lower)) continue;
    for (const r of parseRels(textOf(lower))) {
      if (!r.external) usedElsewhere.add(resolveTarget(lower, r.target));
    }
  }
  ours = ours.filter((n) => !usedElsewhere.has(n));
  if (!ours.length) return unchanged;
  const oursSet = new Set(ours);

  const deleted = new Set(); // lower-case names
  const edits = new Map(); // lower-case name -> new text
  for (const n of ours) {
    deleted.add(n);
    if (byName.has(relsPartFor(n))) deleted.add(relsPartFor(n));
  }

  // 2. taskpanes.xml.rels: drop relationships to our parts; taskpanes.xml: drop their panes.
  const ourRelIds = new Set();
  const tpRels = textOf(TASKPANES_RELS);
  if (tpRels !== null) {
    let next = tpRels;
    for (const r of parseRels(tpRels)) {
      if (!r.external && oursSet.has(resolveTarget(TASKPANES_RELS, r.target))) {
        if (r.id) ourRelIds.add(r.id);
        next = next.replace(r.raw, '');
      }
    }
    if (next !== tpRels) edits.set(TASKPANES_RELS, next);
  }

  const tp = textOf(TASKPANES);
  let taskpanesGone = false;
  if (tp !== null) {
    const paneRe = /<([\w.-]+:)?taskpane\b[^>]*?(?:\/>|>[\s\S]*?<\/\1taskpane\s*>)/g;
    const next = tp.replace(paneRe, (pane) => {
      const ref = /<(?:[\w.-]+:)?webextensionref\b([^>]*)>/.exec(pane);
      const id = ref ? attr(ref[1], '[\\w.-]+:id') : null;
      return id !== null && ourRelIds.has(id) ? '' : pane;
    });
    for (const id of ourRelIds) {
      if (new RegExp(`:id\\s*=\\s*["']${id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}["']`).test(next)) {
        throw new Error('taskpanes.xml still refers to a removed add-in entry');
      }
    }
    if (!/<(?:[\w.-]+:)?taskpane\b/.test(next)) {
      taskpanesGone = true;
      deleted.add(TASKPANES);
      edits.delete(TASKPANES_RELS);
      if (byName.has(TASKPANES_RELS)) deleted.add(TASKPANES_RELS);
    } else if (next !== tp) {
      edits.set(TASKPANES, next);
    }
  }

  // 3. Root relationship to taskpanes.xml, when that part goes.
  if (taskpanesGone) {
    const rootRels = textOf(ROOT_RELS);
    if (rootRels !== null) {
      let next = rootRels;
      for (const r of parseRels(rootRels)) {
        if (TASKPANES_REL_TYPE.test(r.type) && resolveTarget(ROOT_RELS, r.target) === TASKPANES) next = next.replace(r.raw, '');
      }
      if (next !== rootRels) edits.set(ROOT_RELS, next);
    }
  }

  // 4. [Content_Types].xml overrides of every deleted part.
  const ct = textOf(CONTENT_TYPES.toLowerCase());
  if (ct !== null) {
    const next = ct.replace(/<(?:[\w.-]+:)?Override\b([^>]*?)(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?Override\s*>)/g, (el, attrs) => {
      const part = (attr(attrs, 'PartName') || '').replace(/^\/+/, '').toLowerCase();
      return deleted.has(part) ? '' : el;
    });
    if (next !== ct) edits.set(CONTENT_TYPES.toLowerCase(), next);
  }

  // 5. Rewrite.
  const realName = (lower) => byName.get(lower).entryName;
  for (const lower of deleted) zip.deleteEntry(realName(lower));
  const editBuffers = new Map();
  for (const [lower, text] of edits) {
    const b = Buffer.from(text, 'utf8');
    editBuffers.set(realName(lower), b);
    zip.updateFile(realName(lower), b);
  }
  const out = zip.toBuffer();

  verify({ out, original, deleted: new Set([...deleted].map(realName)), editBuffers, deletedLower: deleted });
  return { changed: true, buffer: out, removed: [...deleted].map(realName) };
}

/** Re-open the rewritten package and check it; throws on any mismatch. */
function verify({ out, original, deleted, editBuffers, deletedLower }) {
  let entries;
  try {
    entries = new AdmZip(out, { noSort: true }).getEntries();
  } catch (err) {
    throw new Error(`verification failed: rewritten file does not open (${err.message})`);
  }
  const expected = [...original.keys()].filter((n) => !deleted.has(n));
  if (entries.length !== expected.length) {
    throw new Error(`verification failed: ${entries.length} entries, expected ${expected.length}`);
  }
  const seen = new Set();
  for (const e of entries) {
    const name = e.entryName;
    if (!original.has(name) || deleted.has(name) || seen.has(name)) throw new Error(`verification failed: unexpected entry ${name}`);
    seen.add(name);
    const data = e.getData(); // also checks the CRC
    if (editBuffers.has(name)) {
      if (!data.equals(editBuffers.get(name))) throw new Error(`verification failed: ${name} differs from the intended edit`);
      const text = data.toString('utf8');
      if (!looksLikeXmlWithRoot(text, rootElement(original.get(name).toString('utf8')))) {
        throw new Error(`verification failed: ${name} is no longer well-formed`);
      }
    } else if (!data.equals(original.get(name))) {
      throw new Error(`verification failed: ${name} changed`);
    }
  }
  // Nothing may still point at a deleted part.
  for (const e of entries) {
    const lower = e.entryName.toLowerCase();
    if (lower.endsWith('.rels')) {
      for (const r of parseRels(e.getData().toString('utf8'))) {
        if (!r.external && deletedLower.has(resolveTarget(lower, r.target))) throw new Error(`verification failed: ${e.entryName} still refers to a removed part`);
      }
    } else if (lower === CONTENT_TYPES.toLowerCase()) {
      for (const m of e.getData().toString('utf8').matchAll(/PartName\s*=\s*["']\/?([^"']*)["']/g)) {
        if (deletedLower.has(m[1].toLowerCase())) throw new Error('verification failed: [Content_Types].xml still lists a removed part');
      }
    }
  }
}

// ---------------------------------------------------------------------------
// One file on disk
// ---------------------------------------------------------------------------

function isDocPath(p) {
  return DOC_EXTENSIONS.includes(path.extname(p).toLowerCase());
}

/** Word keeps "~$<name>" (first two characters replaced for longer names) while a file is open. */
async function ownerFileExists(filePath) {
  const base = path.basename(filePath).toLowerCase();
  let names;
  try {
    names = await fsp.readdir(path.dirname(filePath));
  } catch {
    return true; // cannot tell: treat as open
  }
  return names.some((n) => {
    if (!n.startsWith('~$')) return false;
    const rest = n.slice(2).toLowerCase();
    return rest.length > 0 && base.endsWith(rest);
  });
}

async function openableForWrite(filePath) {
  try {
    const fh = await fsp.open(filePath, 'r+');
    await fh.close();
    return true;
  } catch (err) {
    if (BUSY_CODES.has(err.code)) return false;
    throw err;
  }
}

/**
 * Clean one document in place. Resolves 'cleaned' | 'already-clean' | 'busy' | 'missing' |
 * 'skipped'. The original is replaced only by a fully written, verified file in the same
 * folder (rename), so it is never left truncated, and no temp file is left behind.
 */
export async function cleanFile(filePath, addinId) {
  if (!isDocPath(filePath)) return 'skipped';
  let st;
  try {
    st = await fsp.stat(filePath);
  } catch (err) {
    if (err.code === 'ENOENT' || err.code === 'ENOTDIR') return 'missing';
    throw err;
  }
  if (!st.isFile()) return 'skipped';
  if (await ownerFileExists(filePath)) return 'busy';
  if (!(await openableForWrite(filePath))) return 'busy';

  let buf;
  try {
    buf = await fsp.readFile(filePath);
  } catch (err) {
    if (BUSY_CODES.has(err.code)) return 'busy';
    throw err;
  }
  let result;
  try {
    result = stripAddinReference(buf, addinId);
  } catch (err) {
    if (err.code === 'NOT_A_ZIP') return 'skipped';
    throw err;
  }
  if (!result.changed) return 'already-clean';

  // Opened or saved again while we worked: try again later.
  if (await ownerFileExists(filePath)) return 'busy';
  const st2 = await fsp.stat(filePath).catch(() => null);
  if (!st2) return 'missing';
  if (st2.size !== st.size || st2.mtimeMs !== st.mtimeMs) return 'busy';

  const dir = path.dirname(filePath);
  const tmp = path.join(dir, `.${path.basename(filePath)}.${crypto.randomBytes(4).toString('hex')}.tmp`);
  let renamed = false;
  try {
    const fh = await fsp.open(tmp, 'wx');
    try {
      await fh.writeFile(result.buffer);
      await fh.sync();
    } finally {
      await fh.close();
    }
    await fsp.utimes(tmp, st.atime, st.mtime);
    try {
      await fsp.rename(tmp, filePath);
      renamed = true;
    } catch (err) {
      if (BUSY_CODES.has(err.code)) return 'busy';
      throw err;
    }
    return 'cleaned';
  } finally {
    if (!renamed) await fsp.rm(tmp, { force: true }).catch(() => {});
  }
}

// ---------------------------------------------------------------------------
// Tracker
// ---------------------------------------------------------------------------

function scrub(message, filePath) {
  const base = path.basename(filePath);
  return String(message)
    .split(filePath).join(base)
    .split(path.dirname(filePath)).join('...')
    .replace(/[\r\n]+/g, ' ');
}

/** Absolute local path from a Windows path or file:// URL, or null. */
function toLocalPath(input) {
  let p;
  if (/^file:/i.test(input)) {
    try {
      p = fileURLToPath(input);
    } catch {
      return null;
    }
  } else {
    p = input;
  }
  if (process.platform === 'win32' ? !/^([a-z]:[\\/]|[\\/]{2}[^\\/])/i.test(p) : !path.isAbsolute(p)) return null;
  return path.normalize(p);
}

/**
 * @param {object} opts
 * @param {string} opts.addinId
 * @param {string} [opts.statePath]  JSON list of tracked documents (survives restarts)
 * @param {number} [opts.intervalMs]
 * @param {number} [opts.maxAgeMs]   missing / failing documents are dropped after this long
 * @param {Console} [opts.log]
 * @param {() => number} [opts.now]
 */
export function createDocCleaner({
  addinId,
  statePath = DEFAULT_STATE_PATH,
  intervalMs = 3000,
  maxAgeMs = 14 * DAY_MS,
  log = console,
  now = Date.now,
} = {}) {
  const keyOf = (p) => (process.platform === 'win32' ? p.toLowerCase() : p);
  const tracked = new Map(); // key -> { path, since, last }
  const remoteHosts = new Set();
  let timer = null;
  let started = false;
  let running = null;

  // Load persisted state.
  try {
    const data = JSON.parse(fs.readFileSync(statePath, 'utf8'));
    for (const f of Array.isArray(data?.files) ? data.files : []) {
      if (!f || typeof f.path !== 'string' || !isDocPath(f.path) || !toLocalPath(f.path)) continue;
      const p = toLocalPath(f.path);
      tracked.set(keyOf(p), { path: p, since: Number.isFinite(f.since) ? f.since : now(), last: null });
    }
  } catch (err) {
    if (err.code !== 'ENOENT') log.warn(`[cleaner] could not read the saved document list (${err.code || err.name}); starting empty`);
  }

  function save() {
    const files = [...tracked.values()].map(({ path: p, since }) => ({ path: p, since }));
    const tmp = `${statePath}.${process.pid}.tmp`;
    try {
      fs.mkdirSync(path.dirname(statePath), { recursive: true });
      fs.writeFileSync(tmp, JSON.stringify({ version: 1, files }, null, 2));
      fs.renameSync(tmp, statePath);
    } catch (err) {
      log.warn(`[cleaner] could not save the document list (${err.code || err.name})`);
      try { fs.rmSync(tmp, { force: true }); } catch { /* ignore */ }
    }
  }

  function track(urlOrPath) {
    if (typeof urlOrPath !== 'string') return 'ignored';
    const input = urlOrPath.trim();
    if (!input || input.length > MAX_URL_CHARS) return 'ignored';
    if (/^https?:\/\//i.test(input)) {
      let host = '?';
      try { host = new URL(input).host; } catch { /* keep "?" */ }
      if (!remoteHosts.has(host)) {
        remoteHosts.add(host);
        log.info(`[cleaner] documents stored online (${host}) cannot be cleaned; ignored`);
      }
      return 'remote';
    }
    const p = toLocalPath(input);
    if (!p) return 'ignored';
    if (!isDocPath(p) || path.basename(p).startsWith('~$')) return 'unsupported';
    const key = keyOf(p);
    const known = tracked.has(key);
    tracked.set(key, { path: p, since: now(), last: null });
    save();
    if (!known) log.info(`[cleaner] watching ${path.basename(p)}`);
    return known ? 'refreshed' : 'tracked';
  }

  async function runPass() {
    let changed = false;
    const summary = {};
    for (const [key, entry] of [...tracked]) {
      const base = path.basename(entry.path);
      let result;
      let detail = '';
      try {
        result = await cleanFile(entry.path, addinId);
      } catch (err) {
        result = 'error';
        detail = scrub(err?.message || err, entry.path);
      }
      summary[result] = (summary[result] || 0) + 1;
      if (tracked.get(key) !== entry) continue; // re-reported meanwhile: keep the new entry
      const state = `${result}:${detail}`;
      const firstTime = entry.last !== state;
      entry.last = state;
      const old = now() - entry.since > maxAgeMs;

      if (result === 'cleaned') log.info(`[cleaner] removed the add-in reference from ${base}`);
      else if (result === 'busy' && firstTime) log.info(`[cleaner] ${base} is open; will clean it once it is closed`);
      else if (result === 'error' && firstTime) log.warn(`[cleaner] ${base}: could not clean (${detail})`);

      if (result === 'cleaned' || result === 'already-clean' || result === 'skipped') {
        tracked.delete(key);
        changed = true;
      } else if ((result === 'missing' || result === 'error') && old) {
        tracked.delete(key);
        changed = true;
        log.info(`[cleaner] stopped watching ${base} (${result === 'missing' ? 'not found' : 'still failing'} after ${Math.round(maxAgeMs / DAY_MS)} days)`);
      }
    }
    if (changed) save();
    return summary;
  }

  /** One pass over the tracked documents. Concurrent calls share the running pass. */
  function runOnce() {
    if (!running) running = runPass().finally(() => { running = null; });
    return running;
  }

  function schedule() {
    if (!started) return;
    timer = setTimeout(() => {
      timer = null;
      runOnce()
        .catch((err) => log.warn(`[cleaner] pass failed (${err?.name || 'error'})`))
        .finally(schedule);
    }, intervalMs);
    timer.unref?.();
  }

  return {
    track,
    start() {
      if (started) return;
      started = true;
      schedule();
    },
    stop() {
      started = false;
      if (timer) clearTimeout(timer);
      timer = null;
    },
    /** Paths still waiting to be cleaned. */
    pending: () => [...tracked.values()].map((e) => e.path),
    runOnce,
  };
}

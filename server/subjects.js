// Subject "training" lives on disk under subjects/. This module loads it and
// re-loads automatically when any file changes (cheap mtime signature check,
// at most once per `checkIntervalMs`), so edits take effect without a restart.
import fs from 'node:fs';
import path from 'node:path';

export const DEFAULT_ID = '_default';
const ID_RE = /^[a-z0-9][a-z0-9_-]{0,63}$/i;
const KNOWLEDGE_EXT = new Set(['.md', '.txt']);

const BUILTIN_DEFAULT = {
  id: DEFAULT_ID,
  name: 'General',
  description: 'General questions that do not fit any specific subject.',
  instructions: 'Answer the question concisely and accurately in an exam-style format.',
  knowledge: '',
  knowledgeFiles: [],
  knowledgeTokens: 0,
};

/** Rough token estimate (~4 chars per token for English prose). */
export function estimateTokens(text) {
  return Math.ceil(String(text ?? '').length / 4);
}

function safeStat(p) {
  try {
    return fs.statSync(p);
  } catch {
    return null;
  }
}

function readText(p) {
  return fs.readFileSync(p, 'utf8').replace(/^﻿/, '').replace(/\r\n/g, '\n');
}

function listDirs(dir) {
  try {
    return fs
      .readdirSync(dir, { withFileTypes: true })
      .filter((d) => d.isDirectory())
      .map((d) => d.name)
      .sort();
  } catch {
    return [];
  }
}

function knowledgeFilesOf(subjectDir) {
  const kdir = path.join(subjectDir, 'knowledge');
  try {
    return fs
      .readdirSync(kdir, { withFileTypes: true })
      .filter((d) => d.isFile() && KNOWLEDGE_EXT.has(path.extname(d.name).toLowerCase()))
      .map((d) => path.join(kdir, d.name))
      .sort();
  } catch {
    return [];
  }
}

/** A string that changes whenever any relevant file is added, removed or edited. */
export function computeSignature(dir) {
  const parts = [];
  for (const name of listDirs(dir)) {
    const sdir = path.join(dir, name);
    for (const f of ['subject.json', 'instructions.md']) {
      const st = safeStat(path.join(sdir, f));
      parts.push(`${name}/${f}:${st ? `${st.mtimeMs}:${st.size}` : '-'}`);
    }
    for (const f of knowledgeFilesOf(sdir)) {
      const st = safeStat(f);
      parts.push(`${name}/k/${path.basename(f)}:${st ? `${st.mtimeMs}:${st.size}` : '-'}`);
    }
  }
  return parts.join('|');
}

function loadSubject(dir, id, log) {
  const sdir = path.join(dir, id);
  let meta = {};
  const metaPath = path.join(sdir, 'subject.json');
  if (safeStat(metaPath)) {
    try {
      meta = JSON.parse(readText(metaPath));
      if (!meta || typeof meta !== 'object' || Array.isArray(meta)) throw new Error('not an object');
    } catch (err) {
      log.warn(`[subjects] ${id}/subject.json is invalid (${err.message}); using defaults`);
      meta = {};
    }
  } else if (id !== DEFAULT_ID) {
    log.warn(`[subjects] ${id}/subject.json missing; using folder name`);
  }

  let instructions = '';
  const instrPath = path.join(sdir, 'instructions.md');
  // HTML comments are editor notes and are not sent to the model.
  if (safeStat(instrPath)) instructions = readText(instrPath).replace(/<!--[\s\S]*?-->/g, '').trim();
  else log.warn(`[subjects] ${id}/instructions.md missing`);

  const files = knowledgeFilesOf(sdir);
  const chunks = [];
  for (const f of files) {
    try {
      const body = readText(f).trim();
      if (body) chunks.push(`<document name="${path.basename(f)}">\n${body}\n</document>`);
    } catch (err) {
      log.warn(`[subjects] could not read ${id}/knowledge/${path.basename(f)}: ${err.message}`);
    }
  }
  const knowledge = chunks.join('\n\n');

  const maxTokens = Number.isInteger(meta.maxTokens) && meta.maxTokens > 0 ? meta.maxTokens : undefined;
  return {
    id,
    name: typeof meta.name === 'string' && meta.name.trim() ? meta.name.trim() : id,
    description: typeof meta.description === 'string' ? meta.description.trim() : '',
    model: typeof meta.model === 'string' && meta.model.trim() ? meta.model.trim() : undefined,
    maxTokens,
    instructions,
    knowledge,
    knowledgeFiles: files.map((f) => path.basename(f)),
    knowledgeTokens: estimateTokens(knowledge),
  };
}

/** Load every subject folder in `dir`. Always returns a `_default`. */
export function loadSubjects(dir, { log = console, knowledgeWarnTokens = 100000 } = {}) {
  const subjects = new Map();
  if (!safeStat(dir)) log.warn(`[subjects] folder not found: ${dir} (using built-in default only)`);
  for (const name of listDirs(dir)) {
    if (name !== DEFAULT_ID && (name.startsWith('_') || name.startsWith('.'))) continue;
    if (name !== DEFAULT_ID && !ID_RE.test(name)) {
      log.warn(`[subjects] skipping folder with unsupported name: ${name}`);
      continue;
    }
    const subject = loadSubject(dir, name, log);
    if (subject.knowledgeTokens > knowledgeWarnTokens) {
      log.warn(
        `[subjects] WARNING: ${name} knowledge is very large (~${subject.knowledgeTokens.toLocaleString('en-US')} tokens est., ` +
          `threshold ${knowledgeWarnTokens.toLocaleString('en-US')}). Answers will be slower and costlier; ` +
          `requests may fail if it exceeds the model's context window.`,
      );
    }
    subjects.set(name, subject);
  }
  if (!subjects.has(DEFAULT_ID)) {
    log.warn(`[subjects] ${DEFAULT_ID}/ not found; using built-in default instructions`);
    subjects.set(DEFAULT_ID, { ...BUILTIN_DEFAULT });
  }
  return subjects;
}

export class SubjectStore {
  constructor(dir, { log = console, knowledgeWarnTokens = 100000, checkIntervalMs = 1000 } = {}) {
    this.dir = dir;
    this.log = log;
    this.knowledgeWarnTokens = knowledgeWarnTokens;
    this.checkIntervalMs = checkIntervalMs;
    this.signature = null;
    this.lastCheck = 0;
    this.subjects = new Map();
    this.reload();
  }

  reload() {
    this.signature = computeSignature(this.dir);
    this.subjects = loadSubjects(this.dir, { log: this.log, knowledgeWarnTokens: this.knowledgeWarnTokens });
    this.lastCheck = Date.now();
    return this.subjects;
  }

  /** Current subjects, re-read from disk if anything changed. */
  getAll() {
    const now = Date.now();
    if (now - this.lastCheck >= this.checkIntervalMs) {
      this.lastCheck = now;
      const sig = computeSignature(this.dir);
      if (sig !== this.signature) {
        this.log.info?.('[subjects] change detected, reloading');
        this.reload();
      }
    }
    return this.subjects;
  }

  get(id) {
    return this.getAll().get(id);
  }

  ids() {
    return [...this.getAll().keys()];
  }
}

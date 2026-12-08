// Subject selection. Provider-independent; the optional `provider.route` does
// the actual classification. Any router failure falls back to _default.
import { DEFAULT_ID } from './subjects.js';

const escapeRe = (s) => s.replace(/[.*+?^${}()|[\]\\-]/g, '\\$&');
const slug = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');

/**
 * Turn a free-text router reply into one of the known subject ids, or null.
 * Models asked for "the id only" sometimes answer with the subject's name or a
 * shortened id ("economics" for "example-economics"); accept those when exactly
 * one subject fits, so a correct choice is not thrown away.
 * @param {string} reply
 * @param {Array<{id: string, name?: string}>} subjects
 * @returns {string|null}
 */
export function matchSubjectId(reply, subjects) {
  const text = String(reply ?? '');
  const ids = subjects.map((s) => s.id);
  const cleaned = text.trim().replace(/^[`"'{\s]+|[`"'}\s.]+$/g, '').replace(/^subject\s*[:=]\s*["']?/i, '');
  if (!cleaned) return null;

  const exact = ids.find((id) => id.toLowerCase() === cleaned.toLowerCase());
  if (exact) return exact;

  const mentioned = ids.filter((id) => new RegExp(`(^|[^a-z0-9_-])${escapeRe(id)}([^a-z0-9_-]|$)`, 'i').test(text));
  if (mentioned.length === 1) return mentioned[0];
  if (mentioned.length > 1) return null;

  const wanted = slug(cleaned);
  if (!wanted) return null;
  const only = (list) => (list.length === 1 ? list[0].id : null);
  const byName = only(subjects.filter((s) => slug(s.name) === wanted));
  if (byName) return byName;
  // "economics" for "example-economics": whole hyphen-separated parts of one id only.
  return only(subjects.filter((s) => `-${slug(s.id)}-`.includes(`-${wanted}-`)));
}

/**
 * @param {object} args
 * @param {string|null|undefined} args.requested  subject id from the request
 * @param {Map<string, object>} args.subjects
 * @param {{route?: Function}} args.provider
 * @param {string} args.question
 * @param {AbortSignal} [args.signal]
 * @param {Console} [args.log]
 * @returns {Promise<{subject: object, via: 'requested'|'only-default'|'router'|'no-router'|'router-failed'}>}
 */
export async function chooseSubject({ requested, subjects, provider, question, signal, log = console }) {
  if (requested && subjects.has(requested)) return { subject: subjects.get(requested), via: 'requested' };

  const candidates = [...subjects.values()].filter((s) => s.id !== DEFAULT_ID);
  const fallback = subjects.get(DEFAULT_ID);
  if (candidates.length === 0) return { subject: fallback, via: 'only-default' };
  if (typeof provider?.route !== 'function') return { subject: fallback, via: 'no-router' };

  try {
    const catalogue = [...subjects.values()].map(({ id, name, description }) => ({ id, name, description }));
    const id = await provider.route({ subjects: catalogue, question, signal });
    if (subjects.has(id)) return { subject: subjects.get(id), via: 'router' };
    throw new Error(`unknown subject id from router: ${id}`);
  } catch (err) {
    if (signal?.aborted) throw err; // overall deadline/disconnect: don't keep going
    log.warn(`[router] falling back to ${DEFAULT_ID}: ${err?.detail || err?.message || err}`);
    return { subject: fallback, via: 'router-failed' };
  }
}

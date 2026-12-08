// Markdown -> HTML -> sanitized HTML (Word-safe subset) -> plain text.
import { Marked } from 'marked';
import sanitizeHtml from 'sanitize-html';

export const ALLOWED_TAGS = [
  'p', 'br', 'strong', 'em', 'u', 'sub', 'sup',
  'ul', 'ol', 'li', 'h3', 'h4',
  'table', 'thead', 'tbody', 'tr', 'th', 'td',
];

const marked = new Marked({ gfm: true, breaks: false, async: false });

const SANITIZE_OPTIONS = {
  allowedTags: ALLOWED_TAGS,
  allowedAttributes: {},
  allowedSchemes: [],
  allowProtocolRelative: false,
  // Content of these is dropped entirely (not just the tags).
  nonTextTags: ['script', 'style', 'textarea', 'option', 'noscript', 'iframe', 'object', 'embed', 'svg', 'math', 'head', 'title'],
  disallowedTagsMode: 'discard', // keep inner text of other disallowed tags (e.g. <a>, <code>)
  transformTags: {
    h1: 'h3',
    h2: 'h3',
    h5: 'h4',
    h6: 'h4',
    b: 'strong',
    i: 'em',
    ins: 'u',
    pre: 'p',
    blockquote: 'p',
    caption: 'p',
  },
  exclusiveFilter: (frame) =>
    // Drop empty paragraphs/headings/cells-free wrappers that Word would render as blank lines.
    ['p', 'h3', 'h4', 'li'].includes(frame.tag) && !frame.text.trim() && !frame.mediaChildren?.length,
};

const BLOCK_TAGS = 'p|ul|ol|li|h3|h4|table|thead|tbody|tr|th|td|br';

/** Sanitize arbitrary HTML down to the allowed subset. */
export function sanitize(html) {
  let out = sanitizeHtml(String(html ?? ''), SANITIZE_OPTIONS);
  // Nested <p> (from blockquote/pre transforms) is invalid; flatten.
  out = out.replace(/<p>\s*<p>/g, '<p>').replace(/<\/p>\s*<\/p>/g, '</p>');
  // Normalize whitespace: drop newlines adjacent to block tags, others become spaces.
  out = out
    .replace(new RegExp(`\\s*\\n\\s*(?=<\\/?(?:${BLOCK_TAGS})\\b)`, 'g'), '')
    .replace(new RegExp(`(<\\/?(?:${BLOCK_TAGS})\\s*\\/?>)\\s*\\n\\s*`, 'g'), '$1')
    .replace(/\s*\n\s*/g, ' ')
    .replace(/\s+<\/(p|li|h3|h4|th|td)>/g, '</$1>')
    .replace(/<(p|li|h3|h4|th|td)>\s+/g, '<$1>')
    .trim();
  return out;
}

/** Convert model Markdown to sanitized HTML. */
export function markdownToHtml(markdown) {
  const raw = marked.parse(String(markdown ?? ''));
  return sanitize(raw);
}

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };
function decodeEntities(s) {
  return s.replace(/&(#x[0-9a-f]+|#[0-9]+|[a-z]+);/gi, (m, e) => {
    if (e[0] === '#') {
      const cp = e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : m;
    }
    return ENTITIES[e.toLowerCase()] ?? m;
  });
}

/**
 * Convert sanitized HTML (allowed subset only, no attributes) to plain text.
 * Lists become "- item" / "1. item", table cells are separated by " | ".
 */
export function htmlToText(html) {
  const lists = []; // stack of { ordered, n }
  let out = '';
  let cellIndex = 0;
  const tokenRe = /<(\/?)([a-z0-9]+)\s*\/?>|([^<]+)/gi;
  let m;
  const newline = () => {
    out = out.replace(/[ \t]+$/, '');
    if (out && !out.endsWith('\n')) out += '\n';
  };
  const blankLine = () => {
    newline();
    if (out && !out.endsWith('\n\n')) out += '\n';
  };
  while ((m = tokenRe.exec(html)) !== null) {
    if (m[3] !== undefined) {
      out += decodeEntities(m[3]);
      continue;
    }
    const closing = m[1] === '/';
    const tag = m[2].toLowerCase();
    switch (tag) {
      case 'p':
      case 'h3':
      case 'h4':
        if (lists.length) newline();
        else blankLine();
        break;
      case 'br':
        newline();
        break;
      case 'ul':
      case 'ol':
        if (closing) {
          lists.pop();
          if (!lists.length) blankLine();
        } else {
          if (lists.length) newline();
          else blankLine();
          lists.push({ ordered: tag === 'ol', n: 0 });
        }
        break;
      case 'li':
        if (!closing) {
          newline();
          const top = lists[lists.length - 1];
          const indent = '  '.repeat(Math.max(0, lists.length - 1));
          if (top) {
            top.n += 1;
            out += indent + (top.ordered ? `${top.n}. ` : '- ');
          }
        }
        break;
      case 'table':
        blankLine();
        break;
      case 'tr':
        if (!closing) {
          newline();
          cellIndex = 0;
        }
        break;
      case 'th':
      case 'td':
        if (!closing) {
          if (cellIndex > 0) out += ' | ';
          cellIndex += 1;
        }
        break;
      default:
        break;
    }
  }
  return out
    .split('\n')
    .map((line) => line.replace(/[ \t]+$/, ''))
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Full pipeline used for every answer, mock or live. */
export function renderAnswer(markdown) {
  const html = markdownToHtml(markdown);
  const text = htmlToText(html);
  return { html, text };
}

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { sanitize, markdownToHtml, htmlToText, renderAnswer, ALLOWED_TAGS } from '../render.js';

function tagsIn(html) {
  return [...html.matchAll(/<\/?([a-z0-9]+)/gi)].map((m) => m[1].toLowerCase());
}

test('sanitizer removes <script> tags and their content', () => {
  const out = sanitize('<p>Hello</p><script>alert("x")</script><p>World</p>');
  assert.equal(out, '<p>Hello</p><p>World</p>');
});

test('sanitizer strips <a href> but keeps the link text', () => {
  const out = sanitize('<p>See <a href="javascript:alert(1)">this page</a> now</p>');
  assert.equal(out, '<p>See this page now</p>');
  assert.doesNotMatch(out, /href|javascript/);
});

test('sanitizer strips inline styles and event handlers (no attributes at all)', () => {
  const out = sanitize('<p style="color:red" onclick="evil()" class="x">Text <strong style="font-size:40px">bold</strong></p>');
  assert.equal(out, '<p>Text <strong>bold</strong></p>');
  assert.doesNotMatch(out, /=/);
});

test('sanitizer drops images, iframes and styles', () => {
  const out = sanitize('<p>a<img src="x" onerror="alert(1)">b</p><iframe src="https://x"></iframe><style>p{}</style>');
  assert.equal(out, '<p>ab</p>');
});

test('sanitizer maps h1/h2 -> h3 and b/i -> strong/em', () => {
  assert.equal(sanitize('<h1>A</h1><h2>B</h2><b>c</b><i>d</i>'), '<h3>A</h3><h3>B</h3><strong>c</strong><em>d</em>');
});

test('markdown output only ever contains allowed tags', () => {
  const md = [
    '# Big heading',
    '',
    'Para with **bold**, *italic*, `code`, [link](https://example.com) and ![img](https://example.com/a.png).',
    '',
    '- one',
    '- two',
    '',
    '1. first',
    '2. second',
    '',
    '| A | B |',
    '|---|---|',
    '| 1 | 2 |',
    '',
    '> quoted',
    '',
    '```',
    'block',
    '```',
    '',
    '---',
    '',
    '<div style="x"><script>bad()</script>raw html</div>',
  ].join('\n');
  const html = markdownToHtml(md);
  for (const tag of tagsIn(html)) assert.ok(ALLOWED_TAGS.includes(tag), `unexpected tag <${tag}> in ${html}`);
  assert.doesNotMatch(html, /script|bad\(\)|href|src=|style=/);
  assert.match(html, /<h3>Big heading<\/h3>/);
  assert.match(html, /<table><thead><tr><th>A<\/th><th>B<\/th><\/tr><\/thead><tbody><tr><td>1<\/td><td>2<\/td><\/tr><\/tbody><\/table>/);
});

test('htmlToText produces readable plain text', () => {
  const text = htmlToText('<p>Intro &amp; <strong>key</strong> idea.</p><ul><li>one</li><li>two</li></ul><ol><li>a</li><li>b</li></ol>');
  assert.equal(text, 'Intro & key idea.\n\n- one\n- two\n\n1. a\n2. b');
});

test('renderAnswer keeps Unicode maths intact', () => {
  const { html, text } = renderAnswer('Solve x² + 3x − 4 = 0 so x = 1 or x = −4.');
  assert.equal(html, '<p>Solve x² + 3x − 4 = 0 so x = 1 or x = −4.</p>');
  assert.equal(text, 'Solve x² + 3x − 4 = 0 so x = 1 or x = −4.');
});

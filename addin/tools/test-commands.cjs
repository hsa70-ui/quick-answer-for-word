// Quick checks of the pure helpers in addin/commands.js.  Run: node addin/tools/test-commands.cjs
"use strict";
const assert = require("assert");
const fs = require("fs");
const path = require("path");
const vm = require("vm");

// commands.js is a classic browser script (the repo root package.json says "type":"module",
// so require() would treat it as ESM). Evaluate it in a sandbox that offers `module`.
const SOURCE = fs.readFileSync(path.join(__dirname, "..", "commands.js"), "utf8");
function loadQa(extra) {
  const sb = Object.assign({ module: { exports: {} }, console: { log() {} }, setTimeout, clearTimeout, Promise, Uint8Array }, extra || {});
  sb.globalThis = sb;
  sb.crypto = require("crypto").webcrypto;
  vm.createContext(sb);
  vm.runInContext(SOURCE, sb, { filename: "commands.js" });
  return { sb, qa: sb.module.exports };
}
const { sb: sandbox, qa } = loadQa();
const plain = (v) => JSON.parse(JSON.stringify(v)); // cross-realm objects -> local

let passed = 0;
function test(name, fn) {
  try { fn(); passed++; } catch (e) { console.error("FAIL:", name, "\n ", e.message); process.exitCode = 1; }
}

test("normalize: Word paragraph/line/cell markers and trimming", () => {
  assert.strictEqual(qa.normalizeQuestion("  What is 2+2?\r"), "What is 2+2?");
  assert.strictEqual(qa.normalizeQuestion("Line one\vLine two\rPara two\r"), "Line one\nLine two\nPara two");
  assert.strictEqual(qa.normalizeQuestion("Cell\u0007"), "Cell");
  assert.strictEqual(qa.normalizeQuestion("a\r\r\r\r\rb"), "a\n\nb");
  assert.strictEqual(qa.normalizeQuestion("x\u0013 field \u0015y"), "x field y");
  assert.strictEqual(qa.normalizeQuestion(" \r\t" + String.fromCharCode(0xa0) + " "), "");
  assert.strictEqual(qa.normalizeQuestion(null), "");
});

test("truncate: no split surrogate pair", () => {
  const long = "a".repeat(qa.MAX_QUESTION_CHARS + 1000);
  assert.strictEqual(qa.normalizeQuestion(long).length, qa.MAX_QUESTION_CHARS);
  const emoji = "a".repeat(7999) + "\u{1F600}" + "bbb";
  const t = qa.truncateQuestion(emoji, 8000);
  assert.strictEqual(t, "a".repeat(7999));
  assert.strictEqual(qa.truncateQuestion("short", 8000), "short");
});

test("chooseQuestion falls back to paragraph", () => {
  assert.strictEqual(qa.chooseQuestion("", "Para text\r"), "Para text");
  assert.strictEqual(qa.chooseQuestion("  ", "  "), "");
  assert.strictEqual(qa.chooseQuestion("Sel", "Para"), "Sel");
});

test("pickAnchorIndex", () => {
  assert.strictEqual(qa.pickAnchorIndex(["Q1"], false), 0);
  assert.strictEqual(qa.pickAnchorIndex(["Q1", "Q1 cont"], false), 1);
  assert.strictEqual(qa.pickAnchorIndex(["Q1", "next para"], true), 0);
  assert.strictEqual(qa.pickAnchorIndex(["Q1", "", "  "], false), 0);
  assert.strictEqual(qa.pickAnchorIndex(["", ""], false), -1);
  assert.strictEqual(qa.pickAnchorIndex([], false), -1);
  assert.strictEqual(qa.pickAnchorIndex(["only"], true), 0);
});

test("ids, bookmark names, tags", () => {
  const seen = new Set();
  for (let i = 0; i < 1000; i++) {
    const id = qa.makeId();
    assert.match(id, /^[0-9a-f]{32}$/);
    assert.ok(!seen.has(id)); seen.add(id);
    const bm = qa.makeBookmarkName(id);
    assert.ok(qa.isValidHiddenBookmarkName(bm), bm);
    assert.ok(bm.length <= 40);
    assert.ok(qa.isOurBookmark(bm) && qa.isOurBookmark(bm.toUpperCase()));
    assert.match(qa.toRequestId(id), /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/);
  }
  assert.ok(!qa.isOurBookmark("_Toc12345"));
  assert.ok(!qa.isValidHiddenBookmarkName("_" + "a".repeat(40)));
  assert.strictEqual(qa.makeAnchorTag("ab"), "qa-anchor:ab");
  assert.strictEqual(qa.makeSlotTag("ab"), "qa-slot:ab");
});

test("font pickers handle mixed/empty values", () => {
  assert.strictEqual(qa.pickFontName("", null, "Calibri"), "Calibri");
  assert.strictEqual(qa.pickFontName(null, undefined), null);
  assert.strictEqual(qa.pickFontSize(null, NaN, 0, 11.5), 11.5);
  assert.strictEqual(qa.pickFontSize(null), null);
  assert.ok(qa.isHeadingStyle("Heading1") && qa.isHeadingStyle("Title") && qa.isHeadingStyle("Subtitle"));
  assert.ok(!qa.isHeadingStyle("Normal") && !qa.isHeadingStyle("ListParagraph") && !qa.isHeadingStyle(null));
});

test("interpretResponse", () => {
  assert.deepStrictEqual(plain(qa.interpretResponse(200, { html: "<p>x</p>", text: "x" })), { ok: true, html: "<p>x</p>", text: "x" });
  assert.strictEqual(qa.interpretResponse(200, { html: "", text: "" }).ok, false);
  assert.strictEqual(qa.interpretResponse(200, null).ok, false);
  const e = qa.interpretResponse(429, { error: { code: "rate_limited", message: "Slow down." } });
  assert.strictEqual(e.ok, false); assert.strictEqual(e.code, "rate_limited");
  assert.strictEqual(qa.interpretResponse(502, null).reason, "HTTP 502");
});

test("text helpers", () => {
  assert.deepStrictEqual(plain(qa.textToParagraphs("a\r\n\r\nb  \n\n c")), ["a", "b", " c"]);
  assert.deepStrictEqual(plain(qa.textToParagraphs(undefined)), []);
  assert.strictEqual(qa.htmlToPlainText("<p>A &amp; B</p><ul><li>x</li></ul>").trim(), "A & B\nx");
  assert.ok(qa.htmlHasTag("<p><em>x</em></p>", ["em"]));
  assert.ok(!qa.htmlHasTag("<p>emphasis</p>", ["em"]));
  assert.ok(qa.htmlHasTag("<h3>T</h3>", ["strong", "h3"]));
});

test("body-paragraph classification", () => {
  assert.ok(qa.isBodyParagraph({ styleBuiltIn: "Other", isListItem: false, tableNestingLevel: 0 }, 0)); // Normal (Web)
  assert.ok(qa.isBodyParagraph({ styleBuiltIn: "Normal", isListItem: false, tableNestingLevel: 1 }, 1)); // answer inside a cell
  assert.ok(!qa.isBodyParagraph({ styleBuiltIn: "Heading3", isListItem: false, tableNestingLevel: 0 }, 0));
  assert.ok(!qa.isBodyParagraph({ styleBuiltIn: "Other", isListItem: true, tableNestingLevel: 0 }, 0));
  assert.ok(!qa.isBodyParagraph({ styleBuiltIn: "Other", isListItem: false, tableNestingLevel: 1 }, 0)); // table in answer
  assert.ok(!qa.isBodyParagraph(null, 0));
});

test("switch to Normal only without uniform character formatting", () => {
  const plainInfo = { styleBuiltIn: "Other", bold: false, italic: false, underline: "None", superscript: false, subscript: false };
  assert.ok(qa.canSwitchToNormal(plainInfo));
  assert.ok(!qa.canSwitchToNormal({ ...plainInfo, styleBuiltIn: "Normal" })); // already Normal
  assert.ok(!qa.canSwitchToNormal({ ...plainInfo, bold: null }));   // mixed bold
  assert.ok(!qa.canSwitchToNormal({ ...plainInfo, bold: true }));
  assert.ok(!qa.canSwitchToNormal({ ...plainInfo, italic: null }));
  assert.ok(!qa.canSwitchToNormal({ ...plainInfo, underline: "Mixed" }));
  assert.ok(!qa.canSwitchToNormal({ ...plainInfo, superscript: null }));
  assert.ok(!qa.canSwitchToNormal(null));
});

test("paragraph layout capture keeps only sane values", () => {
  const l = plain(qa.pickParagraphLayout({
    spaceBefore: 0, spaceAfter: 10, lineSpacing: 13.8, lineUnitBefore: 0, lineUnitAfter: 0.5,
    alignment: "Left", leftIndent: 0, rightIndent: NaN, firstLineIndent: 0, extra: 1
  }));
  assert.deepStrictEqual(l, { spaceBefore: 0, spaceAfter: 10, lineSpacing: 13.8, leftIndent: 0, firstLineIndent: 0, lineUnitAfter: 0.5, alignment: "Left" });
  assert.deepStrictEqual(plain(qa.pickParagraphLayout({ lineSpacing: 0, alignment: "Mixed" })), {});
  assert.deepStrictEqual(plain(qa.pickParagraphLayout(null)), {});
});

test("manifest: both buttons call answerQuestion; no shortcut file", () => {
  // Word registered nothing from a shortcuts file for this add-in (seen live), so the
  // keyboard route is Word's own Quick Access Toolbar shortcut (Alt+number) instead.
  const dir = path.join(__dirname, "..");
  const manifest = fs.readFileSync(path.join(dir, "manifest.xml"), "utf8");
  const fns = [...manifest.matchAll(/<FunctionName>([^<]+)<\/FunctionName>/g)].map((m) => m[1]);
  assert.ok(fns.length >= 2 && fns.every((f) => f === "answerQuestion"), "ribbon + context menu both call answerQuestion");
  assert.ok(!/ExtendedOverrides/.test(manifest));
  assert.ok(!fs.existsSync(path.join(dir, "shortcuts.json")));
});

test("table helpers", () => {
  const html = "<p>x</p><table><thead><tr><th>A</th><th>B</th></tr></thead><tbody><tr><td>1</td><td>2</td></tr></tbody></table>" +
    "<table><tr><td>n</td></tr><tr><th>late</th></tr></table>";
  assert.deepStrictEqual(plain(qa.tableHeaderFlags(html)), [true, false]);
  assert.deepStrictEqual(plain(qa.tableHeaderFlags("<p>none</p>")), []);
  const d = qa.decorateTablesHtml(html);
  assert.strictEqual((d.match(/<table style="/g) || []).length, 2);
  assert.strictEqual((d.match(/<(td|th) style="border:solid windowtext 0.5pt;/g) || []).length, 6);
  assert.ok(!/<(table|td|th)>/.test(d));
  assert.deepStrictEqual(plain(qa.tableHeaderFlags(d)), [true, false]); // still works after decoration
  assert.strictEqual(qa.decorateTablesHtml("<p>plain</p>"), "<p>plain</p>");
});

test("answer paragraphs import as Normal with the document's spacing", () => {
  const P = '<p class="MsoNormal" style="margin-top:0pt;margin-bottom:10pt">';
  const lay = { spaceBefore: 0, spaceAfter: 10 };
  assert.strictEqual(qa.decorateParagraphsHtml("<p>one</p><p><strong>Two.</strong> more</p>", lay),
    P + "one</p>" + P + "<strong>Two.</strong> more</p>");
  // Paragraphs inside list items and table cells are left alone; later ones still change.
  const mixed = "<ul><li><p>a</p></li><li>b<br>c</li></ul><table><tr><td><p>x</p></td></tr></table><p>after</p>";
  assert.strictEqual(qa.decorateParagraphsHtml(mixed, lay),
    "<ul><li><p>a</p></li><li>b<br>c</li></ul><table><tr><td><p>x</p></td></tr></table>" + P + "after</p>");
  // Tables already carrying our styles are untouched.
  const withTable = qa.decorateTablesHtml("<table><tr><th>h</th></tr></table><p>z</p>");
  assert.ok(qa.decorateParagraphsHtml(withTable, lay).endsWith(P + "z</p>"));
  assert.ok(qa.decorateParagraphsHtml(withTable, lay).startsWith(withTable.slice(0, withTable.indexOf("<p>"))));
  // No usable spacing: class only, never "NaN"/"undefined" in the markup.
  assert.strictEqual(qa.decorateParagraphsHtml("<p>q</p>", {}), '<p class="MsoNormal">q</p>');
  assert.strictEqual(qa.decorateParagraphsHtml("<p>q</p>", { spaceBefore: NaN, spaceAfter: 8 }), '<p class="MsoNormal">q</p>');
  assert.strictEqual(qa.decorateParagraphsHtml("<h3>t</h3>", lay), "<h3>t</h3>");
  assert.strictEqual(qa.decorateParagraphsHtml(null, lay), "");
});

test("location relation", () => {
  assert.ok(qa.isSameLocation("Equal"));
  ["Before", "After", "Inside", "Contains", "AdjacentAfter", undefined].forEach((v) => assert.ok(!qa.isSameLocation(v)));
});

test("log formatting: errors, truncation, no crash on odd values", () => {
  const err = { name: "RichApi.Error", code: "GeneralException", message: "boom", debugInfo: { errorLocation: "Paragraph.insertParagraph" } };
  assert.strictEqual(qa.formatLogMessage(["#1", "failed", err]),
    "Quick Answer: #1 failed RichApi.Error code=GeneralException boom at=Paragraph.insertParagraph");
  const long = qa.formatLogMessage(["x".repeat(5000)]);
  assert.strictEqual(long.length, 2000);
  const circ = {}; circ.self = circ;
  assert.ok(typeof qa.describeLogArg(circ) === "string");
  assert.strictEqual(qa.describeLogArg(null), "null");
  assert.strictEqual(qa.formatLogMessage([]), "Quick Answer: ");
});

test("no forbidden branding in user-facing files", () => {
  const dir = path.join(__dirname, "..");
  for (const f of ["manifest.xml", "blank.html", "commands.html", "commands.js"]) {
    const src = fs.readFileSync(path.join(dir, f), "utf8");
    assert.ok(!/\b(claude|anthropic)\b/i.test(src), f + " mentions a forbidden name");
    assert.ok(!/\bAI\b/.test(src), f + " mentions AI");
  }
});

async function asyncTest(name, fn) {
  try { await fn(); passed++; } catch (e) { console.error("FAIL:", name, "\n ", e.message); process.exitCode = 1; }
}

(async () => {
  // completed() exactly once when the environment check throws.
  await asyncTest("completed exactly once (isSetSupported throws)", async () => {
    let calls = 0;
    sandbox.Office = { onReady: () => Promise.resolve(), context: { requirements: { isSetSupported: () => { throw new Error("boom"); } } } };
    await qa.answerQuestion({ completed: () => { calls++; } });
    await new Promise((r) => setTimeout(r, 20));
    delete sandbox.Office;
    assert.strictEqual(calls, 1);
  });

  await asyncTest("shortcut-style call without an event resolves", async () => {
    await qa.answerQuestion(undefined);
  });

  // Watchdog: Office.onReady never settles (stuck cold start) -> completed() still called.
  await asyncTest("watchdog completes a stuck invocation exactly once", async () => {
    const posted = [];
    const env = loadQa({
      Office: { onReady: () => new Promise(() => {}), context: {} },
      fetch: (url, init) => { posted.push({ url, body: JSON.parse(init.body) }); return Promise.resolve({ status: 204 }); }
    });
    let calls = 0;
    const t0 = Date.now();
    await env.qa.answerQuestion({ completed: () => { calls++; }, source: { id: "QuickAnswer.RibbonAnswer" } });
    const ms = Date.now() - t0;
    assert.strictEqual(calls, 1);
    assert.ok(ms >= env.qa.WATCHDOG_MS - 50 && ms < env.qa.WATCHDOG_MS + 1000, "took " + ms + " ms");
    await new Promise((r) => setTimeout(r, 50));
    assert.strictEqual(calls, 1, "never twice");
    // Diagnostics went to /api/client-log, as {message} strings <= 2000 chars.
    assert.ok(posted.length >= 2);
    posted.forEach((p) => {
      assert.strictEqual(p.url, "/api/client-log");
      assert.deepStrictEqual(Object.keys(p.body), ["message"]);
      assert.ok(typeof p.body.message === "string" && p.body.message.length <= 2000);
    });
    assert.ok(posted.some((p) => /invoked source=QuickAnswer\.RibbonAnswer/.test(p.body.message)));
    assert.ok(posted.some((p) => /watchdog completed the invocation/.test(p.body.message)));
  });

  // A failing log endpoint must never break the command.
  await asyncTest("client-log failures are ignored", async () => {
    const env = loadQa({
      Office: { onReady: () => Promise.resolve(), context: { requirements: { isSetSupported: () => false } } },
      fetch: () => { throw new Error("offline"); }
    });
    let calls = 0;
    await env.qa.answerQuestion({ completed: () => { calls++; } });
    assert.strictEqual(calls, 1);
  });

  // Document report: POST {url} to /api/doc once per distinct URL, never throws.
  const tick = () => new Promise((r) => setTimeout(r, 10));
  function docEnv(doc, extra) {
    const posted = [];
    const env = loadQa(Object.assign({
      Office: { onReady: () => Promise.resolve({}), context: { document: doc, requirements: { isSetSupported: () => false } } },
      fetch: (url, init) => { posted.push({ url, body: JSON.parse(init.body) }); return Promise.resolve({ status: 204 }); }
    }, extra || {}));
    return { env, docPosts: () => posted.filter((p) => p.url === "/api/doc").map((p) => plain(p.body)) };
  }

  await asyncTest("reportDocument posts once per distinct URL", async () => {
    let url = "C:\\Docs\\Report.docx";
    const { env, docPosts } = docEnv({ getFilePropertiesAsync: (cb) => cb({ status: "succeeded", value: { url } }) });
    await tick(); // runtime load already reported once
    env.qa.reportDocument(); env.qa.reportDocument();
    await tick();
    assert.deepStrictEqual(docPosts(), [{ url: "C:\\Docs\\Report.docx" }]);
    url = "C:\\Docs\\Report v2.docx"; // Save As
    env.qa.reportDocument(); env.qa.reportDocument();
    await tick();
    assert.deepStrictEqual(docPosts(), [{ url: "C:\\Docs\\Report.docx" }, { url: "C:\\Docs\\Report v2.docx" }]);
  });

  await asyncTest("reportDocument falls back to document.url and skips unsaved documents", async () => {
    const doc = { url: "" };
    const { env, docPosts } = docEnv(doc);
    await tick();
    assert.deepStrictEqual(docPosts(), []); // new document, never saved
    doc.url = "C:\\Docs\\New.docx";
    env.qa.reportDocument();
    await tick();
    assert.deepStrictEqual(docPosts(), [{ url: "C:\\Docs\\New.docx" }]);
    const failing = docEnv({ url: "C:\\Docs\\B.docx", getFilePropertiesAsync: (cb) => cb({ status: "failed", error: {} }) });
    await tick();
    assert.deepStrictEqual(failing.docPosts(), [{ url: "C:\\Docs\\B.docx" }]);
  });

  await asyncTest("reportDocument is silent without a document and survives errors", async () => {
    const none = docEnv(undefined);
    none.env.qa.reportDocument();
    await tick();
    assert.deepStrictEqual(none.docPosts(), []);
    const throwing = docEnv({ getFilePropertiesAsync: () => { throw new Error("boom"); } });
    throwing.env.qa.reportDocument();
    await tick();
    assert.deepStrictEqual(throwing.docPosts(), []);
    qa.reportDocument(); // first sandbox: no Office at all
    const offline = loadQa({
      Office: { onReady: () => Promise.resolve({}), context: { document: { url: "C:\\x.docx" } } },
      fetch: () => { throw new Error("offline"); }
    });
    offline.qa.reportDocument();
    await tick();
  });

  await asyncTest("reportDocument retries after a failed post; runs on a 5 s interval and per invocation", async () => {
    const timers = [];
    let status = 503;
    const posted = [];
    const env = loadQa({
      Office: { onReady: () => Promise.resolve({}), context: { document: { url: "C:\\Docs\\R.docx" }, requirements: { isSetSupported: () => false } } },
      fetch: (url, init) => { posted.push(url); return Promise.resolve({ status: url === "/api/doc" ? status : 204 }); },
      setInterval: (fn, ms) => { timers.push({ fn, ms }); return 1; }
    });
    await tick();
    assert.strictEqual(timers.length, 1);
    assert.strictEqual(timers[0].ms, env.qa.DOC_REPORT_INTERVAL_MS);
    assert.strictEqual(env.qa.DOC_REPORT_INTERVAL_MS, 5000);
    const docCount = () => posted.filter((u) => u === "/api/doc").length;
    assert.strictEqual(docCount(), 1); // on load; helper answered 503
    status = 204;
    timers[0].fn();
    await tick();
    assert.strictEqual(docCount(), 2); // retried
    timers[0].fn();
    await tick();
    assert.strictEqual(docCount(), 2); // unchanged URL: not sent again
    env.sb.Office.context.document.url = "C:\\Docs\\R2.docx";
    let calls = 0;
    await env.qa.answerQuestion({ completed: () => { calls++; } });
    await tick();
    assert.strictEqual(calls, 1);
    assert.strictEqual(docCount(), 3);
  });

  console.log(passed + " checks passed" + (process.exitCode ? " (with failures)" : ""));
})();

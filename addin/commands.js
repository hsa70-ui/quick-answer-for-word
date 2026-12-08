/*
 * Quick Answer - function file for the "Answer this question" context-menu command.
 *
 * Behaviour
 *  - Nothing visible is added to the document while the answer is being generated.
 *    The end of the question is marked with an invisible anchor:
 *      preferred: a hidden bookmark ("_qa_<32 hex>", WordApi 1.4);
 *      fallback:  a content control with appearance "Hidden" wrapping the question's
 *                 last paragraph (WordApi 1.1/1.3) - only if bookmarks are unsupported
 *                 or the bookmark call fails.
 *  - On success the answer is inserted as normal body paragraphs directly after the
 *    anchored paragraph, then the anchor is removed.
 *  - On failure the anchor is removed and nothing is written (console log only).
 *
 * Runtime model: the manifest declares a SHARED runtime (<Runtime lifetime="long">,
 * SharedRuntime 1.1). The page stays loaded until the document closes, so
 * event.completed() is called as soon as the anchor is placed and the request finishes
 * in the background. Office queues further invocations of a function command until the
 * previous one calls completed(), so completing early is what allows several questions
 * to be in flight at once. If the shared runtime is unavailable we keep the invocation
 * open until the work is done (classic function-command behaviour, capped by Office at
 * 5 minutes; our network timeout is 120 s).
 *
 * Word.js rules followed: every property read is load()ed and synced first; proxy
 * objects never cross Word.run boundaries - each step re-finds the anchor by name/tag.
 */
(function (root) {
  "use strict";

  // ---------------------------------------------------------------------------
  // Constants
  // ---------------------------------------------------------------------------
  var MAX_QUESTION_CHARS = 40000; // room for a case study selected with its question(s)
  var REQUEST_TIMEOUT_MS = 120000;
  var API_URL = "/api/answer";

  var BOOKMARK_PREFIX = "_qa_";        // hidden bookmark (leading underscore = hidden)
  var ANCHOR_TAG_PREFIX = "qa-anchor:"; // fallback hidden content control around question
  var SLOT_TAG_PREFIX = "qa-slot:";     // short-lived wrapper used while writing the answer
  var MAX_BOOKMARK_NAME = 40;

  var AUTO_TEXT_COLOR_FALLBACK = "#000000";

  // completed() is always called within this time, even if a Word/Office call hangs.
  var WATCHDOG_MS = 5000;
  // Without a shared runtime Office keeps the function alive at most 5 minutes.
  var NON_SHARED_WATCHDOG_MS = 290000;

  // The manifest without a shared runtime loads this page as "commands.html?rt=fn". Office
  // then keeps the page alive only until completed() is called, so the invocation must stay
  // open until the answer is written (isSetSupported("SharedRuntime") is true either way).
  var FUNCTION_RUNTIME = (function () {
    try { return /[?&]rt=fn(&|$)/.test(String((root.location && root.location.search) || "")); }
    catch (e) { return false; }
  })();

  var CLIENT_LOG_URL = "/api/client-log";
  var MAX_LOG_CHARS = 2000;

  // The document's path is reported to the helper, which removes the add-in's hidden
  // reference from the saved file once Word has closed it.
  var DOC_URL = "/api/doc";
  var DOC_REPORT_INTERVAL_MS = 5000;

  var ALLOWED_TAGS = {
    p: 1, br: 1, strong: 1, em: 1, u: 1, sub: 1, sup: 1, ul: 1, ol: 1, li: 1,
    h3: 1, h4: 1, table: 1, thead: 1, tbody: 1, tr: 1, th: 1, td: 1
  };
  var DROP_WITH_CONTENT = {
    script: 1, style: 1, iframe: 1, object: 1, embed: 1, template: 1, head: 1,
    title: 1, meta: 1, link: 1, svg: 1, math: 1, noscript: 1, img: 1, video: 1,
    audio: 1, form: 1, input: 1, button: 1, select: 1, textarea: 1
  };

  // ---------------------------------------------------------------------------
  // Pure helpers (exercised by tools/test-commands.js under Node)
  // ---------------------------------------------------------------------------

  /** Truncate to max UTF-16 units without splitting a surrogate pair. */
  function truncateQuestion(text, max) {
    if (typeof max !== "number") max = MAX_QUESTION_CHARS;
    if (text.length <= max) return text;
    var cut = text.slice(0, max);
    var last = cut.charCodeAt(cut.length - 1);
    if (last >= 0xd800 && last <= 0xdbff) cut = cut.slice(0, -1);
    return cut.replace(/\s+$/, "");
  }

  /**
   * Turn Word's range text into a clean question string.
   * Word uses \r for paragraph breaks, \v for manual line breaks, \u0007 for table
   * cell markers and other C0 controls for fields etc.
   */
  function normalizeQuestion(raw) {
    if (raw === null || raw === undefined) return "";
    var s = String(raw)
      .replace(/\r\n?/g, "\n")
      .replace(/[\u000b\u000c]/g, "\n")
      .replace(new RegExp("[\\u2028\\u2029]", "g"), "\n")
      .replace(/\u0007/g, "\n")
      .replace(/[\u0000-\u0008\u000e-\u001f\u007f]/g, "")
      .replace(/\xa0/g, " ")
      .replace(/[ \t]+\n/g, "\n")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
    return truncateQuestion(s, MAX_QUESTION_CHARS);
  }

  /** Pick the question: selection text first, else the cursor's paragraph. */
  function chooseQuestion(selectionText, paragraphText) {
    var q = normalizeQuestion(selectionText);
    if (q) return q;
    return normalizeQuestion(paragraphText);
  }

  /**
   * Index of the paragraph the answer goes under: the last paragraph with text.
   * If the selection merely touches the start of its final paragraph (drag-selecting
   * past a paragraph mark), endsAtStartOfLast=true makes us ignore that paragraph.
   */
  function pickAnchorIndex(paragraphTexts, endsAtStartOfLast) {
    var n = paragraphTexts.length;
    if (!n) return -1;
    var end = n - 1;
    if (endsAtStartOfLast && n > 1) end = n - 2;
    for (var i = end; i >= 0; i--) {
      if (normalizeQuestion(paragraphTexts[i])) return i;
    }
    return -1;
  }

  function randomHex(len) {
    var out = "";
    try {
      if (root.crypto && typeof root.crypto.getRandomValues === "function") {
        var bytes = new Uint8Array(Math.ceil(len / 2));
        root.crypto.getRandomValues(bytes);
        for (var i = 0; i < bytes.length; i++) out += ("0" + bytes[i].toString(16)).slice(-2);
        return out.slice(0, len);
      }
    } catch (e) { /* fall through */ }
    while (out.length < len) out += Math.floor(Math.random() * 0x100000000).toString(16);
    return out.slice(0, len);
  }

  /** 32 lowercase hex chars; safe inside bookmark names and tags. */
  function makeId() { return randomHex(32); }

  /** requestId sent to the backend: UUID-formatted view of the same id. */
  function toRequestId(id) {
    return id.slice(0, 8) + "-" + id.slice(8, 12) + "-" + id.slice(12, 16) + "-" +
      id.slice(16, 20) + "-" + id.slice(20, 32);
  }

  /** Hidden bookmark name: letters/digits/underscore only, <= 40 chars, leading "_". */
  function makeBookmarkName(id) {
    var name = BOOKMARK_PREFIX + String(id).replace(/[^A-Za-z0-9_]/g, "");
    return name.slice(0, MAX_BOOKMARK_NAME);
  }

  function isValidHiddenBookmarkName(name) {
    return typeof name === "string" && name.length <= MAX_BOOKMARK_NAME &&
      /^_[A-Za-z0-9_]+$/.test(name);
  }

  function isOurBookmark(name) {
    return typeof name === "string" && name.toLowerCase().indexOf(BOOKMARK_PREFIX) === 0;
  }

  function makeAnchorTag(id) { return ANCHOR_TAG_PREFIX + id; }
  function makeSlotTag(id) { return SLOT_TAG_PREFIX + id; }
  function isOurAnchorTag(tag) { return typeof tag === "string" && tag.indexOf(ANCHOR_TAG_PREFIX) === 0; }

  /** First non-empty font name; Word returns "" or null for mixed fonts. */
  function pickFontName() {
    for (var i = 0; i < arguments.length; i++) {
      var v = arguments[i];
      if (typeof v === "string" && v.trim()) return v.trim();
    }
    return null;
  }

  /** First positive finite font size; Word returns null (or 0/NaN) for mixed sizes. */
  function pickFontSize() {
    for (var i = 0; i < arguments.length; i++) {
      var v = arguments[i];
      if (typeof v === "number" && isFinite(v) && v > 0) return v;
    }
    return null;
  }

  function isHeadingStyle(styleBuiltIn) {
    return typeof styleBuiltIn === "string" && /^(heading\d+|title|subtitle)$/i.test(styleBuiltIn);
  }

  /**
   * For each <table> in the (sanitised) answer HTML, in document order: does its first
   * row consist of header cells? Used to mark the header row bold / as a header row.
   */
  function tableHeaderFlags(html) {
    if (typeof html !== "string") return [];
    var tables = html.match(/<table[\s>][\s\S]*?<\/table>/gi) || [];
    return tables.map(function (t) {
      var firstRow = /<tr[\s>][\s\S]*?<\/tr>/i.exec(t);
      return !!firstRow && /<th[\s>]/i.test(firstRow[0]);
    });
  }

  /**
   * Belt and braces for answer tables: give the attribute-free tables produced by
   * sanitizeHtml thin single borders and modest padding directly in the HTML, so they have
   * a grid even if the Word API styling pass afterwards fails. Only our own attributes.
   */
  var TABLE_STYLE = "border-collapse:collapse;width:100%";
  var CELL_STYLE = "border:solid windowtext 0.5pt;padding:2pt 5.4pt;vertical-align:top";
  function decorateTablesHtml(html) {
    if (typeof html !== "string") return "";
    return html
      .replace(/<table>/gi, '<table style="' + TABLE_STYLE + '">')
      .replace(/<(td|th)>/gi, '<$1 style="' + CELL_STYLE + '">');
  }

  /**
   * Make answer paragraphs import as the document's own Normal style.
   * Word's HTML import turns a bare <p> into "Normal (Web)" (Times New Roman 12, single
   * line spacing, automatic 5 pt spacing); <p class="MsoNormal"> with explicit margins
   * imports as Normal with exactly that spacing, whatever bold/italic it contains
   * (measured with Word's importer). Paragraphs inside list items and table cells are
   * left alone. layout: {spaceBefore, spaceAfter} in points, from the slot paragraph.
   */
  function decorateParagraphsHtml(html, layout) {
    if (typeof html !== "string") return "";
    var before = layout && typeof layout.spaceBefore === "number" && isFinite(layout.spaceBefore) ? layout.spaceBefore : null;
    var after = layout && typeof layout.spaceAfter === "number" && isFinite(layout.spaceAfter) ? layout.spaceAfter : null;
    var attrs = ' class="MsoNormal"';
    if (before !== null && after !== null && before >= 0 && after >= 0) {
      attrs += ' style="margin-top:' + before + "pt;margin-bottom:" + after + 'pt"';
    }
    var stack = [];
    return html.replace(/<(\/?)([a-z][a-z0-9]*)([^>]*)>/gi, function (whole, slash, name, rest) {
      var tag = name.toLowerCase();
      if (tag === "br") return whole;
      if (slash) {
        var at = stack.lastIndexOf(tag);
        if (at >= 0) stack.length = at;
        return whole;
      }
      var nested = stack.indexOf("li") >= 0 || stack.indexOf("td") >= 0 || stack.indexOf("th") >= 0;
      stack.push(tag);
      if (tag === "p" && !nested && !/\S/.test(rest)) return "<p" + attrs + ">";
      return whole;
    });
  }

  /** Word.LocationRelation value meaning "the same place". */
  function isSameLocation(relation) {
    return relation === "Equal";
  }

  /** Describe one log argument; Office errors carry name/code/message/debugInfo. */
  function describeLogArg(a) {
    if (a === null || a === undefined) return String(a);
    if (typeof a === "string") return a;
    if (typeof a === "number" || typeof a === "boolean") return String(a);
    if (typeof a === "object" && (a.message !== undefined || a.code !== undefined || a.name !== undefined)) {
      var parts = [];
      if (a.name) parts.push(String(a.name));
      if (a.code) parts.push("code=" + a.code);
      if (a.message) parts.push(String(a.message));
      var dbg = a.debugInfo;
      if (dbg && typeof dbg === "object") {
        if (dbg.errorLocation) parts.push("at=" + dbg.errorLocation);
        if (dbg.statement) parts.push("stmt=" + String(dbg.statement).slice(0, 200));
      }
      return parts.join(" ") || "[error]";
    }
    try { return JSON.stringify(a); } catch (e) { return Object.prototype.toString.call(a); }
  }

  /** "Quick Answer: ..." line, at most MAX_LOG_CHARS characters. */
  function formatLogMessage(args) {
    var s = "Quick Answer: " + [].slice.call(args || []).map(describeLogArg).join(" ");
    return s.length > MAX_LOG_CHARS ? s.slice(0, MAX_LOG_CHARS - 1) + "\u2026" : s;
  }

  /**
   * Is this answer paragraph ordinary body text (as opposed to a heading, a list item or
   * table content)? Only body paragraphs get the document's Normal spacing.
   * info: {styleBuiltIn, isListItem, tableNestingLevel}; baseLevel: the slot's nesting level.
   */
  function isBodyParagraph(info, baseLevel) {
    return !!info && !isHeadingStyle(info.styleBuiltIn) && info.isListItem !== true &&
      info.tableNestingLevel === baseLevel;
  }

  /**
   * May we switch a body paragraph to the Normal style? Applying a paragraph style can
   * strip direct character formatting covering most of the paragraph, so only do it when
   * the paragraph uniformly carries none (Word reports mixed values as null / "Mixed").
   * info: {styleBuiltIn, bold, italic, underline, superscript, subscript}
   */
  function canSwitchToNormal(info) {
    return !!info && info.styleBuiltIn !== "Normal" &&
      info.bold === false && info.italic === false &&
      info.underline === "None" &&
      info.superscript === false && info.subscript === false;
  }

  /**
   * Paragraph layout to copy from the empty Normal slot paragraph onto body paragraphs.
   * Returns only finite numeric values / known alignments so a bad read never throws.
   */
  function pickParagraphLayout(src) {
    var out = {};
    if (!src) return out;
    ["spaceBefore", "spaceAfter", "lineSpacing", "leftIndent", "rightIndent", "firstLineIndent"]
      .forEach(function (k) {
        if (typeof src[k] === "number" && isFinite(src[k]) && (k !== "lineSpacing" || src[k] > 0)) out[k] = src[k];
      });
    ["lineUnitBefore", "lineUnitAfter"].forEach(function (k) {
      if (typeof src[k] === "number" && isFinite(src[k]) && src[k] > 0) out[k] = src[k];
    });
    if (typeof src.alignment === "string" && /^(left|centered|right|justified)$/i.test(src.alignment)) {
      out.alignment = src.alignment;
    }
    return out;
  }

  /**
   * Interpret the backend response. Returns {ok:true, html, text} or {ok:false, reason}.
   * body is the parsed JSON (or null when it wasn't JSON). `reason` is for the console.
   */
  function interpretResponse(status, body) {
    var b = body && typeof body === "object" ? body : null;
    if (status === 200 && b) {
      var html = typeof b.html === "string" ? b.html.trim() : "";
      var text = typeof b.text === "string" ? b.text.trim() : "";
      if (html || text) return { ok: true, html: html, text: text };
      return { ok: false, reason: "empty answer" };
    }
    if (b && b.error && typeof b.error === "object") {
      return {
        ok: false,
        reason: (b.error.code || "error") + ": " + (b.error.message || ""),
        code: b.error.code || null,
        message: typeof b.error.message === "string" ? b.error.message : null
      };
    }
    return { ok: false, reason: "HTTP " + status };
  }

  /** Split plain text into non-empty paragraph strings. */
  function textToParagraphs(text) {
    if (typeof text !== "string") return [];
    return text.replace(/\r\n?/g, "\n").split("\n")
      .map(function (l) { return l.replace(/\s+$/, ""); })
      .filter(function (l) { return l.trim().length > 0; });
  }

  /** Plain text from the answer HTML (used only when `text` is missing). */
  function htmlToPlainText(html) {
    if (typeof html !== "string" || !html) return "";
    var marked = html.replace(/<\s*br\s*\/?>/gi, "\n")
      .replace(/<\/(p|li|h3|h4|tr)\s*>/gi, "$&\n")
      .replace(/<\/(td|th)\s*>/gi, "$&\t");
    if (typeof root.DOMParser === "function") {
      var doc = new root.DOMParser().parseFromString("<body>" + marked + "</body>", "text/html");
      return (doc.body && doc.body.textContent) || "";
    }
    return marked.replace(/<[^>]*>/g, "")
      .replace(/&nbsp;/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
      .replace(/&quot;/g, "\"").replace(/&#39;/g, "'").replace(/&amp;/g, "&");
  }

  function htmlHasTag(html, names) {
    if (typeof html !== "string") return false;
    return new RegExp("<\\s*(" + names.join("|") + ")[\\s>/]", "i").test(html);
  }

  /**
   * Defence in depth: keep only whitelisted tags, strip every attribute, drop dangerous
   * elements with their content, unwrap anything else, remove empty paragraphs.
   * Without DOMParser (Node tests) the input is returned trimmed.
   */
  function sanitizeHtml(html) {
    if (typeof html !== "string" || !html.trim()) return "";
    if (typeof root.DOMParser !== "function") return html.trim();
    var doc = new root.DOMParser().parseFromString("<body>" + html + "</body>", "text/html");
    var body = doc.body;
    if (!body) return "";
    cleanChildren(body);
    return body.innerHTML.trim();

    function cleanChildren(node) {
      var child = node.firstChild;
      while (child) {
        var next = child.nextSibling;
        if (child.nodeType === 1) {
          var tag = child.nodeName.toLowerCase();
          if (DROP_WITH_CONTENT[tag]) {
            node.removeChild(child);
          } else if (ALLOWED_TAGS[tag]) {
            while (child.attributes.length) child.removeAttribute(child.attributes[0].name);
            cleanChildren(child);
            // An empty <p></p> would become a stray empty paragraph in Word.
            if (tag === "p" && !child.textContent.trim() && !child.querySelector("br")) {
              node.removeChild(child);
            }
          } else {
            cleanChildren(child);
            while (child.firstChild) node.insertBefore(child.firstChild, child);
            node.removeChild(child);
          }
        } else if (child.nodeType !== 3) {
          node.removeChild(child); // comments, processing instructions
        }
        child = next;
      }
    }
  }

  // ---------------------------------------------------------------------------
  // Office plumbing
  // ---------------------------------------------------------------------------
  var pendingAnchors = {}; // bookmark name (lower case) or anchor tag -> true while in flight
  var readyPromise = null;

  function log() {
    var args = [].slice.call(arguments);
    try {
      if (root.console && root.console.log) {
        root.console.log.apply(root.console, ["Quick Answer:"].concat(args));
      }
    } catch (e) { /* ignore */ }
    sendClientLog(formatLogMessage(args));
  }

  /** Fire-and-forget diagnostics to the backend. Never awaited, never throws. */
  function sendClientLog(message) {
    try {
      if (typeof fetch !== "function" || !message) return;
      fetch(CLIENT_LOG_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ message: message }),
        cache: "no-store",
        credentials: "same-origin",
        keepalive: true
      }).catch(function () { /* ignored */ });
    } catch (e) { /* ignored */ }
  }

  // ---- Document report -------------------------------------------------------
  var lastReportedUrl = null;
  var docReportTimer = null;

  /** Calls back with the document's URL/path, or null when unknown. Never throws. */
  function readDocumentUrl(callback) {
    var done = false;
    function finish(v) {
      if (done) return;
      done = true;
      try { callback(typeof v === "string" && v ? v : null); } catch (e) { /* ignored */ }
    }
    try {
      var doc = (typeof Office !== "undefined" && Office.context) ? Office.context.document : null;
      if (!doc) { finish(null); return; }
      var fallback = function () { try { return doc.url; } catch (e) { return null; } };
      if (typeof doc.getFilePropertiesAsync !== "function") { finish(fallback()); return; }
      doc.getFilePropertiesAsync(function (result) {
        var url = null;
        try {
          if (result && result.status !== "failed" && result.value) url = result.value.url;
        } catch (e) { /* ignored */ }
        finish(url || fallback());
      });
    } catch (e) {
      finish(null);
    }
  }

  /**
   * Fire-and-forget: POST {url} to the helper when the document's URL differs from the
   * last one sent (new document saved for the first time, Save As...). Never throws.
   */
  function reportDocument() {
    try {
      readDocumentUrl(function (url) {
        if (!url || url === lastReportedUrl || typeof fetch !== "function") return;
        lastReportedUrl = url;
        var forget = function () { if (lastReportedUrl === url) lastReportedUrl = null; };
        try {
          fetch(DOC_URL, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ url: url }),
            cache: "no-store",
            credentials: "same-origin",
            keepalive: true
          }).then(function (res) {
            if (!res || res.status < 200 || res.status >= 300) forget(); // retried next time
          }, forget);
        } catch (e) {
          forget();
        }
      });
    } catch (e) { /* ignored */ }
  }

  /** Report now and then every DOC_REPORT_INTERVAL_MS for as long as the page lives. */
  function startDocumentReports() {
    reportDocument();
    if (docReportTimer || typeof setInterval !== "function") return;
    try { docReportTimer = setInterval(reportDocument, DOC_REPORT_INTERVAL_MS); } catch (e) { /* ignored */ }
  }

  function officeReady() {
    if (!readyPromise) {
      readyPromise = (typeof Office !== "undefined" && typeof Office.onReady === "function")
        ? Office.onReady()
        : Promise.resolve();
    }
    return readyPromise;
  }

  function isSetSupported(name, version) {
    try {
      return !!(Office.context && Office.context.requirements &&
        Office.context.requirements.isSetSupported(name, version));
    } catch (e) {
      return false;
    }
  }

  function anchorKey(anchor) {
    return anchor.kind === "bookmark" ? anchor.name.toLowerCase() : anchor.tag;
  }

  function findByTag(context, tag) {
    return context.document.contentControls.getByTag(tag).getFirstOrNullObject();
  }

  function setAutomaticColor(font) {
    // colorIndex "Auto" restores Word's automatic colour (WordApiDesktop 1.3).
    if (isSetSupported("WordApiDesktop", "1.3")) font.colorIndex = "Auto";
    else font.color = AUTO_TEXT_COLOR_FALLBACK;
  }

  // ---- Step 1: read the question and place the invisible anchor -------------

  /**
   * Reads the selection and returns {question, fmt, anchorPara} or null.
   * Must be called inside a Word.run; returns proxies valid only in that run.
   */
  async function readQuestion(context) {
    var selection = context.document.getSelection();
    selection.load("text,isEmpty");
    selection.font.load("name,size,color");
    var paragraphs = selection.paragraphs;
    paragraphs.load("items/text,items/styleBuiltIn,items/font/name,items/font/size");
    var selectionEnd = selection.getRange("End");
    await context.sync();

    var items = paragraphs.items;
    if (!items.length) return null;

    var question = chooseQuestion(selection.text, items[0].text);
    if (!question) return null;

    var endsAtStartOfLast = false;
    if (!selection.isEmpty && items.length > 1) {
      var relation = items[items.length - 1].getRange("Start").compareLocationWith(selectionEnd);
      await context.sync();
      endsAtStartOfLast = relation.value === "Equal";
    }
    var texts = items.map(function (p) { return p.text; });
    var idx = pickAnchorIndex(texts, endsAtStartOfLast);
    if (idx < 0) return null;

    var first = items[0];
    var anchorPara = items[idx];
    var heading = isHeadingStyle(first.styleBuiltIn) || isHeadingStyle(anchorPara.styleBuiltIn);
    var fmt = {
      // A heading's font/size (theme "Headings" font, large size) would make the answer
      // look like a heading: leave both null so the document's Normal font is used.
      name: heading ? null : pickFontName(selection.font.name, first.font.name, anchorPara.font.name),
      size: heading ? null : pickFontSize(selection.font.size, first.font.size, anchorPara.font.size),
      heading: heading,
      questionColor: typeof selection.font.color === "string" ? selection.font.color.toUpperCase() : null
    };
    return { question: question, fmt: fmt, anchorPara: anchorPara };
  }

  /** Preferred anchor: hidden bookmark over the question's last paragraph text. */
  function placeBookmarkAnchor(id) {
    return Word.run(async function (context) {
      var q = await readQuestion(context);
      if (!q) return null;

      var content = q.anchorPara.getRange("Content");
      var existing = content.getBookmarks(true, false);
      await context.sync();

      var names = existing.value || [];
      for (var i = 0; i < names.length; i++) {
        if (!isOurBookmark(names[i])) continue;
        if (pendingAnchors[names[i].toLowerCase()]) {
          log("already answering this question; ignoring repeat click");
          return { skip: true };
        }
        context.document.deleteBookmark(names[i]); // stale (e.g. saved while pending)
      }

      var name = makeBookmarkName(id);
      content.insertBookmark(name);
      await context.sync();
      return { question: q.question, fmt: q.fmt, anchor: { kind: "bookmark", name: name } };
    });
  }

  /** Fallback anchor: hidden content control wrapping the question's last paragraph. */
  function placeContentControlAnchor(id) {
    return Word.run(async function (context) {
      var q = await readQuestion(context);
      if (!q) return null;

      var parent = q.anchorPara.parentContentControlOrNullObject;
      parent.load("tag");
      await context.sync();
      if (!parent.isNullObject && isOurAnchorTag(parent.tag)) {
        if (pendingAnchors[parent.tag]) {
          log("already answering this question; ignoring repeat click");
          return { skip: true };
        }
        parent.tag = makeAnchorTag(id); // stale wrapper: adopt it
        await context.sync();
        return { question: q.question, fmt: q.fmt, anchor: { kind: "cc", tag: makeAnchorTag(id) } };
      }

      var tag = makeAnchorTag(id);
      var cc = q.anchorPara.insertContentControl();
      cc.tag = tag;
      cc.appearance = "Hidden";
      await context.sync();
      return { question: q.question, fmt: q.fmt, anchor: { kind: "cc", tag: tag } };
    });
  }

  async function placeAnchor(id) {
    if (isSetSupported("WordApi", "1.4")) {
      try {
        return await placeBookmarkAnchor(id);
      } catch (e) {
        log("bookmark anchor failed, trying fallback", e);
      }
    }
    return placeContentControlAnchor(id);
  }

  /**
   * Inside a Word.run: the paragraph the answer goes after, or null if the anchor is gone.
   */
  async function resolveAnchorParagraph(context, anchor) {
    if (anchor.kind === "bookmark") {
      var range = context.document.getBookmarkRangeOrNullObject(anchor.name);
      range.load("text");
      await context.sync();
      if (range.isNullObject || !normalizeQuestion(range.text)) return null;
      return range.paragraphs.getLast();
    }
    var cc = findByTag(context, anchor.tag);
    cc.load("text");
    await context.sync();
    if (cc.isNullObject || !normalizeQuestion(cc.text)) return null;
    return cc.paragraphs.getLast();
  }

  async function removeAnchorIn(context, anchor) {
    if (anchor.kind === "bookmark") {
      context.document.deleteBookmark(anchor.name);
      await context.sync();
      return;
    }
    var cc = findByTag(context, anchor.tag);
    cc.load("tag");
    await context.sync();
    if (!cc.isNullObject) {
      cc.delete(true); // keep the question, drop the wrapper
      await context.sync();
    }
  }

  function removeAnchor(anchor) {
    return Word.run(function (context) { return removeAnchorIn(context, anchor); })
      .catch(function (e) { log("could not remove anchor", e); });
  }

  // ---- Step 2: backend -----------------------------------------------------

  /** Never throws; returns interpretResponse()'s shape. */
  async function callBackend(question, requestId) {
    var controller = typeof AbortController === "function" ? new AbortController() : null;
    var timedOut = false;
    var timer = setTimeout(function () {
      timedOut = true;
      if (controller) controller.abort();
    }, REQUEST_TIMEOUT_MS);

    var init = {
      method: "POST",
      headers: { "Content-Type": "application/json", "Accept": "application/json" },
      body: JSON.stringify({ question: question, subject: null, requestId: requestId }),
      cache: "no-store",
      credentials: "same-origin"
    };
    if (controller) init.signal = controller.signal;

    try {
      var res = await fetch(API_URL, init);
      var raw = await res.text();
      var body = null;
      try { body = raw ? JSON.parse(raw) : null; } catch (e) { body = null; }
      return interpretResponse(res.status, body);
    } catch (e) {
      return { ok: false, reason: timedOut ? "timeout after " + REQUEST_TIMEOUT_MS + " ms" : "network: " + e };
    } finally {
      clearTimeout(timer);
    }
  }

  // ---- Step 3: write the answer ---------------------------------------------

  /**
   * Insert an empty Normal-style paragraph after the anchored paragraph and wrap it in a
   * temporary hidden content control (the "slot") so the answer can be replaced/formatted
   * as one block. Resolves {state:"gone"} or {state:"ok", layout, normalFont} where
   * layout/normalFont describe this empty Normal paragraph (the document's body look).
   */
  function createSlot(anchor, slotTag, fmt) {
    return Word.run(async function (context) {
      var anchorPara = await resolveAnchorParagraph(context, anchor);
      if (!anchorPara) return { state: "gone" };

      // Paragraph.insertParagraph("After") on the LAST paragraph of a table cell lands in
      // the NEXT cell (seen live). When the question ends its cell, append to that cell's
      // body instead (TableCell.body / Body.insertParagraph "End" stay inside the cell).
      // parentTableCellOrNullObject returns the innermost cell, so nested tables work too.
      var para = null;
      var sentinel = false;
      var cell = anchorPara.parentTableCellOrNullObject;
      cell.load("rowIndex,cellIndex");
      await context.sync();
      if (!cell.isNullObject) {
        var lastInCell = cell.body.paragraphs.getLast();
        var relWhole = anchorPara.getRange("Whole").compareLocationWith(lastInCell.getRange("Whole"));
        var relEnd = anchorPara.getRange("End").compareLocationWith(lastInCell.getRange("End"));
        await context.sync();
        if (isSameLocation(relWhole.value) || isSameLocation(relEnd.value)) {
          // A content control on the LAST paragraph of a cell becomes a control over the
          // whole cell, and replacing it wipes the question too (seen live, twice). So add
          // two empty paragraphs: the first is the slot, the second (the "sentinel") keeps
          // the slot from being last and is removed again once the answer is in.
          cell.body.insertParagraph("", "End");
          cell.body.insertParagraph("", "End");
          var cellParas = cell.body.paragraphs;
          cellParas.load("items/text");
          await context.sync();
          var cp = cellParas.items;
          if (cp.length >= 3 && !normalizeQuestion(cp[cp.length - 1].text) && !normalizeQuestion(cp[cp.length - 2].text)) {
            para = cp[cp.length - 2];
            sentinel = true;
          } else {
            return { state: "unsafe", where: "cell-end" };
          }
        }
      }
      var where = para ? "cell-end" : (cell.isNullObject ? "after" : "after-in-cell");
      if (!para) para = anchorPara.insertParagraph("", "After");
      // The slot is about to be replaced by the answer: it must be a paragraph we created,
      // never existing text. If it is not empty, stop without changing anything else.
      para.load("text");
      await context.sync();
      if (normalizeQuestion(para.text)) return { state: "unsafe", where: where };
      para.styleBuiltIn = "Normal"; // never continue a heading style
      para.load("isListItem");
      await context.sync();
      if (para.isListItem) {
        para.detachFromList(); // never continue the question's numbering/bullets
        para.leftIndent = 0;
        para.firstLineIndent = 0;
      }
      // Capture what an ordinary body paragraph looks like here, before we touch fonts.
      para.load("spaceBefore,spaceAfter,lineSpacing,lineUnitBefore,lineUnitAfter," +
        "alignment,leftIndent,rightIndent,firstLineIndent");
      para.font.load("name,size");
      await context.sync();
      var layout = pickParagraphLayout(para);
      var normalFont = { name: pickFontName(para.font.name), size: pickFontSize(para.font.size) };

      var cc = para.insertContentControl();
      cc.tag = slotTag;
      cc.appearance = "Hidden";
      // Neutral character formatting so nothing of the question (bold, colour,
      // highlight...) is inherited by the answer.
      var f = cc.font;
      f.bold = false;
      f.italic = false;
      f.underline = "None";
      f.strikeThrough = false;
      f.highlightColor = null;
      setAutomaticColor(f);
      if (fmt.name) f.name = fmt.name;
      if (fmt.size) f.size = fmt.size;
      await context.sync();
      return { state: "ok", layout: layout, normalFont: normalFont, where: where, sentinel: sentinel };
    });
  }

  /**
   * Inside a Word.run, before the slot wrapper is removed: the empty sentinel paragraph
   * right after the slot (the last paragraph of the slot's table cell), or null.
   */
  async function findSentinel(context, cc) {
    var after = cc.getRange("After").paragraphs.getFirst();
    after.load("text,tableNestingLevel");
    var cell = after.parentTableCellOrNullObject;
    cell.load("rowIndex");
    await context.sync();
    if (cell.isNullObject || normalizeQuestion(after.text)) return null;
    var tail = cell.body.paragraphs.getLast();
    var relTail = after.getRange("Whole").compareLocationWith(tail.getRange("Whole"));
    var relSlot = after.getRange("Whole").compareLocationWith(cc.getRange("Whole"));
    await context.sync();
    if (!isSameLocation(relTail.value)) return null;
    if (/^(Inside|Contains|Equal|InsideStart|InsideEnd)$/.test(String(relSlot.value))) return null;
    return { para: after, cell: cell };
  }

  /**
   * Remove the sentinel so the cell ends with the answer's last paragraph. Word may not
   * delete a cell's final paragraph directly; then the paragraph mark before it is removed
   * instead, which has the same visible result. Never touches a paragraph with text.
   */
  async function removeSentinel(context, found) {
    var prev = found.para.getPreviousOrNullObject();
    prev.load("text,tableNestingLevel");
    await context.sync();
    // Answer ended with a table: the empty paragraph after it is required. Keep it.
    if (prev.isNullObject || prev.tableNestingLevel !== found.para.tableNestingLevel) return "kept";
    try {
      found.para.delete();
      await context.sync();
    } catch (e) {
      log("sentinel delete refused", e);
    }
    var tail = found.cell.body.paragraphs.getLast();
    tail.load("text");
    await context.sync();
    if (normalizeQuestion(tail.text)) return "deleted";
    var prev2 = tail.getPreviousOrNullObject();
    prev2.load("text,tableNestingLevel");
    tail.load("tableNestingLevel");
    await context.sync();
    if (prev2.isNullObject || prev2.tableNestingLevel !== tail.tableNestingLevel) return "kept";
    var mark = prev2.getRange("Content").getRange("End").expandTo(tail.getRange("Start"));
    mark.delete();
    await context.sync();
    return "joined";
  }

  function fillSlotWithHtml(slotTag, html) {
    return Word.run(async function (context) {
      var cc = findByTag(context, slotTag);
      cc.load("tag");
      await context.sync();
      if (cc.isNullObject) return "gone";
      cc.insertHtml(html, "Replace");
      await context.sync();
      return "ok";
    });
  }

  function fillSlotWithText(slotTag, lines) {
    return Word.run(async function (context) {
      var cc = findByTag(context, slotTag);
      cc.load("tag");
      await context.sync();
      if (cc.isNullObject) return "gone";
      cc.insertText(lines[0], "Replace");
      for (var i = 1; i < lines.length; i++) cc.insertParagraph(lines[i], "End");
      await context.sync();
      return "ok";
    });
  }

  /**
   * Apply the question's font, undo leaked character formatting, remove empty
   * paragraphs at either end of the answer, then unwrap the slot.
   */
  function finishSlot(slotTag, fmt, html, slot) {
    var layout = (slot && slot.layout) || {};
    var normalFont = (slot && slot.normalFont) || {};
    var fontName = fmt.name || normalFont.name || null;
    var fontSize = fmt.size || normalFont.size || null;

    return Word.run(async function (context) {
      var cc = findByTag(context, slotTag);
      cc.load("tag");
      await context.sync();
      if (cc.isNullObject) return;
      var paras = cc.paragraphs;
      paras.load("items/text,items/styleBuiltIn,items/isListItem,items/tableNestingLevel," +
        "items/font/color,items/font/italic,items/font/bold,items/font/underline," +
        "items/font/superscript,items/font/subscript,items/font/highlightColor");
      await context.sync();

      var items = paras.items;
      var baseLevel = items.length
        ? Math.min.apply(null, items.map(function (p) { return p.tableNestingLevel; }))
        : 0;
      var allBold = items.length > 0, allItalic = items.length > 0;
      items.forEach(function (p) {
        if (p.font.bold !== true) allBold = false;
        if (p.font.italic !== true) allItalic = false;
      });
      var answerHasBold = htmlHasTag(html, ["strong", "b", "h3", "h4", "th"]);
      var answerHasItalic = htmlHasTag(html, ["em", "i"]);

      items.forEach(function (p) {
        // insertHtml gives most paragraphs "Normal (Web)" (auto 5 pt spacing, single line
        // spacing). Make plain body paragraphs look like the document's Normal text:
        // switch the style only when that can't strip character formatting, and copy the
        // Normal paragraph's spacing/indents directly in every case.
        if (isBodyParagraph(p, baseLevel)) {
          if (canSwitchToNormal({
            styleBuiltIn: p.styleBuiltIn, bold: p.font.bold, italic: p.font.italic,
            underline: p.font.underline, superscript: p.font.superscript, subscript: p.font.subscript
          })) {
            p.styleBuiltIn = "Normal";
          }
          Object.keys(layout).forEach(function (k) { p[k] = layout[k]; });
        } else if (p.tableNestingLevel > baseLevel) {
          // Cell text in answer tables: no Normal (Web) auto spacing; padding gives room.
          p.spaceBefore = 0;
          p.spaceAfter = 0;
        }
        if (fontName) p.font.name = fontName;
        if (fontSize && !isHeadingStyle(p.styleBuiltIn)) p.font.size = fontSize;
        var color = typeof p.font.color === "string" ? p.font.color.toUpperCase() : null;
        if (!isHeadingStyle(p.styleBuiltIn) && color && fmt.questionColor &&
            color === fmt.questionColor && color !== AUTO_TEXT_COLOR_FALLBACK) {
          setAutomaticColor(p.font); // question's colour leaked into the answer
        }
        if (p.font.highlightColor) p.font.highlightColor = null;
        if (allBold && !answerHasBold) p.font.bold = false;
        if (allItalic && !answerHasItalic) p.font.italic = false;
      });
      await context.sync();

      // insertHtml can leave an empty paragraph at the start or end. Only paragraphs at
      // the slot's own nesting level are removed (never an empty table cell).
      if (items.length > 1) {
        var level = Math.min.apply(null, items.map(function (p) { return p.tableNestingLevel; }));
        var keepFrom = 0, keepTo = items.length - 1;
        while (keepFrom < keepTo && !items[keepFrom].text.trim() && items[keepFrom].tableNestingLevel === level) keepFrom++;
        while (keepTo > keepFrom && !items[keepTo].text.trim() && items[keepTo].tableNestingLevel === level) keepTo--;
        var doomed = items.slice(0, keepFrom).concat(items.slice(keepTo + 1));
        if (doomed.length) {
          doomed.forEach(function (p) { p.delete(); });
          try { await context.sync(); } catch (e) { log("empty-paragraph cleanup skipped", e); }
        }
      }
    }).catch(function (e) {
      log("formatting skipped", e);
    }).then(function () {
      return Word.run(async function (context) {
        var cc = findByTag(context, slotTag);
        cc.load("tag");
        await context.sync();
        if (cc.isNullObject) return;
        // An answer that ends with a table keeps an empty paragraph after it: Word refuses
        // to delete it while it is the last thing inside the wrapper (seen live). Remember
        // it, drop the wrapper, then remove it if something follows it.
        var paras = cc.paragraphs;
        paras.load("items/text,items/tableNestingLevel");
        await context.sync();
        var items = paras.items;
        var last = items.length > 1 ? items[items.length - 1] : null;
        var trailingEmpty = false;
        var next = null;
        if (last && !last.text.trim()) {
          var level = Math.min.apply(null, items.map(function (p) { return p.tableNestingLevel; }));
          var prev = items[items.length - 2];
          if (last.tableNestingLevel === level && prev.tableNestingLevel > level) {
            next = last.getNextOrNullObject();
            next.load("tableNestingLevel");
            await context.sync();
            trailingEmpty = !next.isNullObject && next.tableNestingLevel === level;
          }
        }
        var found = null;
        if (slot && slot.sentinel) {
          try { found = await findSentinel(context, cc); }
          catch (e) { log("sentinel lookup failed", e); }
        }
        cc.delete(true); // keep the answer, drop the wrapper
        await context.sync();
        if (trailingEmpty) {
          try { last.delete(); await context.sync(); }
          catch (e) { log("blank line after the answer table kept", e); }
        }
        if (found) {
          try { log("cell sentinel " + (await removeSentinel(context, found))); }
          catch (e) { log("cell sentinel kept", e); }
        }
      });
    });
  }

  /**
   * Give tables inside the answer the plain "Table Grid" look: built-in TableGrid style,
   * explicit thin single borders on every edge (in case the HTML import set direct
   * "no border" formatting that would override the style), modest padding, header row
   * bold, and columns autofitted to the available width (page column, or the cell when
   * the answer sits in a table cell). All WordApi 1.3. Resolves the number of tables.
   */
  function styleSlotTables(slotTag, headerFlags) {
    return Word.run(async function (context) {
      var cc = findByTag(context, slotTag);
      cc.load("tag");
      await context.sync();
      if (cc.isNullObject) return 0;
      var tables = cc.tables;
      tables.load("items/rowCount");
      await context.sync();
      tables.items.forEach(function (t, i) {
        t.styleBuiltIn = "TableGrid";
        ["Top", "Left", "Bottom", "Right", "InsideHorizontal", "InsideVertical"].forEach(function (loc) {
          var b = t.getBorder(loc);
          b.type = "Single";
          b.width = 0.5;
          b.color = AUTO_TEXT_COLOR_FALLBACK;
        });
        t.setCellPadding("Top", 2);
        t.setCellPadding("Bottom", 2);
        t.setCellPadding("Left", 5.4);
        t.setCellPadding("Right", 5.4);
        if (headerFlags[i] && t.rowCount > 1) {
          t.headerRowCount = 1;
          t.rows.getFirst().font.bold = true;
        }
        t.autoFitWindow();
      });
      await context.sync();
      return tables.items.length;
    });
  }

  /** Remove the slot and the paragraph(s) it created, leaving the document as before. */
  function discardSlot(slotTag, slot) {
    return Word.run(async function (context) {
      var cc = findByTag(context, slotTag);
      cc.load("tag");
      await context.sync();
      if (cc.isNullObject) return;
      var paras = cc.paragraphs;
      paras.load("items");
      await context.sync();
      var found = null;
      if (slot && slot.sentinel) {
        try { found = await findSentinel(context, cc); }
        catch (e) { log("sentinel lookup failed", e); }
      }
      var items = paras.items.slice();
      cc.delete(true);
      items.forEach(function (p) { p.delete(); });
      await context.sync();
      if (found) {
        try { await removeSentinel(context, found); }
        catch (e) { log("cell sentinel kept", e); }
      }
    }).catch(function (e) { log("could not discard slot", e); });
  }

  async function writeAnswer(anchor, id, result, fmt) {
    var slotTag = makeSlotTag(id);
    var html = decorateTablesHtml(sanitizeHtml(result.html));
    var lines = textToParagraphs(result.text || htmlToPlainText(result.html));
    if (!html && !lines.length) { log("empty answer"); return "failed:empty"; }

    var slot = await createSlot(anchor, slotTag, fmt);
    if (slot.state === "gone") { log("question was deleted; answer dropped"); return "dropped:deleted"; }
    if (slot.state !== "ok") { log("no safe place for the answer (" + slot.where + "); nothing written"); return "failed:slot:" + slot.where; }

    var state = "failed";
    var usedHtml = false;
    if (html) {
      // Only what goes into Word carries the paragraph attributes; `html` stays as is for
      // the checks in finishSlot.
      var wordHtml = decorateParagraphsHtml(html, slot.layout);
      try { state = await fillSlotWithHtml(slotTag, wordHtml); usedHtml = state === "ok"; }
      catch (e) { log("insertHtml failed, using plain text", e); }
    }
    if (state !== "ok" && state !== "gone") {
      if (!lines.length) { await discardSlot(slotTag, slot); return "failed:insert"; }
      try { state = await fillSlotWithText(slotTag, lines); }
      catch (e) { log("plain-text insert failed", e); await discardSlot(slotTag, slot); return "failed:insert"; }
    }
    if (state === "gone") return "dropped:deleted"; // student deleted it meanwhile
    var flags = usedHtml ? tableHeaderFlags(html) : [];
    if (flags.length) {
      // Before the paragraph pass, so fonts/spacing set there win over the table style.
      try { await styleSlotTables(slotTag, flags); }
      catch (e) { log("table styling skipped", e); }
    }
    await finishSlot(slotTag, fmt, usedHtml ? html : "", slot);
    return "answered:" + (usedHtml ? "html" : "text") + ":" + (slot.where || "?");
  }

  /** Returns a short outcome string for diagnostics (no question/answer text). */
  async function fetchAndFill(question, id, anchor, fmt) {
    var outcome = "error";
    try {
      var result = await callBackend(question, toRequestId(id));
      if (!result.ok) {
        log("answer not available -", result.reason);
        outcome = "failed:backend";
      } else {
        outcome = await writeAnswer(anchor, id, result, fmt);
      }
    } catch (e) {
      log("background step failed", e);
    } finally {
      await removeAnchor(anchor);
      delete pendingAnchors[anchorKey(anchor)];
    }
    return outcome;
  }

  // ---- Command handler -----------------------------------------------------

  /**
   * Registered (via Office.actions.associate) for both the context-menu button
   * (<FunctionName>answerQuestion) and the keyboard shortcut (shortcuts.json action
   * "answerQuestion"). A context-menu call passes an event with completed(); a shortcut
   * call may pass nothing. The returned promise settles when the invocation is "done"
   * from Office's point of view - right after the anchor is placed in the shared runtime -
   * so Office never waits for the network request before running the next invocation.
   */
  var invocationCount = 0;

  function triggerSource(event) {
    try {
      if (event && event.source && event.source.id) return String(event.source.id);
    } catch (e) { /* ignore */ }
    return event ? "unknown" : "no-event(shortcut?)";
  }

  function answerQuestion(event) {
    var n = ++invocationCount;
    var t0 = Date.now();
    var source = triggerSource(event);
    var completed = false;
    var settle;
    var settled = new Promise(function (resolve) { settle = resolve; });
    var watchdog = null;

    function complete(reason) {
      if (completed) return;
      completed = true;
      if (watchdog) { clearTimeout(watchdog); watchdog = null; }
      try {
        if (event && typeof event.completed === "function") event.completed();
      } catch (e) {
        log("#" + n, "completed() threw", e);
      }
      if (reason === "watchdog") log("#" + n, "watchdog completed the invocation after", Date.now() - t0, "ms");
      settle();
    }
    function armWatchdog(ms) {
      if (watchdog) clearTimeout(watchdog);
      watchdog = setTimeout(function () { complete("watchdog"); }, ms);
    }

    // Whatever happens below (a Word call that never settles, Office.onReady stuck on a
    // cold start...), Office gets its completed() within WATCHDOG_MS so this command is
    // never left queued behind a dead invocation. Work that settles later carries on.
    armWatchdog(WATCHDOG_MS);
    log("#" + n, "invoked source=" + source);

    async function run() {
      await officeReady();
      reportDocument();
      if (!isSetSupported("WordApi", "1.3")) { log("#" + n, "outcome=unsupported(WordApi 1.3)"); return; }
      var background = !FUNCTION_RUNTIME && isSetSupported("SharedRuntime", "1.1");
      if (!background && !completed) armWatchdog(NON_SHARED_WATCHDOG_MS);
      var id = makeId();

      var started = null;
      try {
        started = await placeAnchor(id);
      } catch (e) {
        // Read-only / protected document, locked region, etc.: fail quietly.
        log("#" + n, "could not read the question", e);
        log("#" + n, "outcome=no-anchor ms=" + (Date.now() - t0));
        return;
      }
      var late = completed ? " (after watchdog)" : "";
      if (!started) { log("#" + n, "outcome=nothing-selected ms=" + (Date.now() - t0) + late); return; }
      if (started.skip) { log("#" + n, "outcome=skipped-duplicate" + late); return; }

      pendingAnchors[anchorKey(started.anchor)] = true;
      log("#" + n, "anchor=" + started.anchor.kind + " heading=" + !!started.fmt.heading +
        " chars=" + started.question.length + " ms=" + (Date.now() - t0) + late);
      var work = fetchAndFill(started.question, id, started.anchor, started.fmt);
      if (background) complete(); // shared runtime keeps running; free Office's queue now
      var outcome = await work;
      log("#" + n, "outcome=" + outcome + " ms=" + (Date.now() - t0));
    }

    var p;
    try { p = run(); } catch (e) { log("#" + n, "unexpected error", e); p = Promise.resolve(); }
    p.catch(function (e) { log("#" + n, "unexpected error", e); })
      .then(function () { complete(); }, function () { complete(); });
    p.then(reportDocument, reportDocument); // after the outcome (e.g. a first save meanwhile)
    return settled;
  }

  // ---------------------------------------------------------------------------
  // Registration
  // ---------------------------------------------------------------------------
  if (typeof Office !== "undefined") {
    // associate() runs synchronously at script load, before Office.onReady resolves, so the
    // action is registered as early as possible for the menu, ribbon and shortcut.
    var associated = false;
    try {
      if (Office.actions && typeof Office.actions.associate === "function") {
        Office.actions.associate("answerQuestion", answerQuestion);
        associated = true;
      }
    } catch (e) {
      log("associate failed", e);
    }
    officeReady().then(function (info) {
      var d = Office.context && Office.context.diagnostics;
      log("runtime loaded",
        "associated=" + associated,
        "host=" + (info && info.host), "platform=" + (info && info.platform),
        "version=" + (d && d.version),
        "SharedRuntime1.1=" + isSetSupported("SharedRuntime", "1.1"),
        "WordApi1.4=" + isSetSupported("WordApi", "1.4"),
        "KeyboardShortcuts1.1=" + isSetSupported("KeyboardShortcuts", "1.1"),
        "mode=" + (FUNCTION_RUNTIME ? "function" : "shared"));
      startDocumentReports();
    }, function (e) { log("Office.onReady failed", e); });
    if (root.addEventListener) {
      root.addEventListener("unhandledrejection", function (ev) {
        log("unhandled rejection", ev && ev.reason);
        if (ev && typeof ev.preventDefault === "function") ev.preventDefault();
      });
    }
  }
  // Legacy global registration (harmless when associate() is used).
  root.answerQuestion = answerQuestion;

  if (typeof module !== "undefined" && module.exports) {
    module.exports = {
      MAX_QUESTION_CHARS: MAX_QUESTION_CHARS,
      truncateQuestion: truncateQuestion,
      normalizeQuestion: normalizeQuestion,
      chooseQuestion: chooseQuestion,
      pickAnchorIndex: pickAnchorIndex,
      makeId: makeId,
      toRequestId: toRequestId,
      makeBookmarkName: makeBookmarkName,
      isValidHiddenBookmarkName: isValidHiddenBookmarkName,
      isOurBookmark: isOurBookmark,
      makeAnchorTag: makeAnchorTag,
      makeSlotTag: makeSlotTag,
      pickFontName: pickFontName,
      pickFontSize: pickFontSize,
      isHeadingStyle: isHeadingStyle,
      isBodyParagraph: isBodyParagraph,
      canSwitchToNormal: canSwitchToNormal,
      pickParagraphLayout: pickParagraphLayout,
      tableHeaderFlags: tableHeaderFlags,
      decorateTablesHtml: decorateTablesHtml,
      decorateParagraphsHtml: decorateParagraphsHtml,
      isSameLocation: isSameLocation,
      describeLogArg: describeLogArg,
      formatLogMessage: formatLogMessage,
      WATCHDOG_MS: WATCHDOG_MS,
      interpretResponse: interpretResponse,
      textToParagraphs: textToParagraphs,
      htmlToPlainText: htmlToPlainText,
      htmlHasTag: htmlHasTag,
      sanitizeHtml: sanitizeHtml,
      reportDocument: reportDocument,
      DOC_REPORT_INTERVAL_MS: DOC_REPORT_INTERVAL_MS,
      answerQuestion: answerQuestion
    };
  }
})(typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : this));

// DocKick simulator: in-memory Word document (paragraphs + tables + comments)
// used to exercise the Word task pane in a regular browser. Same interface as
// window.SimDeck (SlideKick) so the pane boot code does not change.
(function () {
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]; }); }
  "use strict";

  var images = [];
  var initial = function () {
    return [
      { text: "Threat hunting with AI", style: "Heading 1" },
      { text: "Hunters collect signals across the environment and reason about them before an intrusion detonates.", style: "Normal" },
      { text: "This document is a working draft - it demonstrates DocKick's simulator.", style: "Normal" },
    ];
  };

  var paras = [];
  var tables = [];
  var header = '';
  var footer = '';
  var links = [];
  var comments = [];
  var templateBlocks = [];
  var trackChanges = false;

  function reset() {
    paras = initial();
    tables = [];
    comments = [];
    header = '';
    footer = '';
    images = [];
    templateBlocks = [];
    trackChanges = false;
  }
  reset();

  class FriendlyError extends Error { constructor(m) { super(m); this.friendly = true; } }

  function parseSimListMarker(t) {
    // 0.9.301: mirror the pane - [L2]..[L9] item prefixes become list levels
    let txt = String(t == null ? "" : t);
    const m = /^\s*\[L(\d+)\]\s*/.exec(txt);
    let lv = 0;
    if (m) {
      const d = parseInt(m[1], 10);
      lv = d <= 1 ? 0 : (d >= 9 ? 8 : d - 1);
      txt = txt.slice(m[0].length);
    }
    return { txt, lv };
  }
  function simParaText(p) {
    // bake list levels back into the outline/read exactly like the real read
    if (p.level > 0 && typeof p.text === "string") return "[L" + (p.level + 1) + "] " + p.text;
    return p.text == null ? "" : p.text;
  }

  function styleName(kind) {
    if (!kind) return "Normal";
    var k = String(kind).toLowerCase();
    if (k.indexOf("title") === 0) return "Title";
    if (k === "heading1" || k === "heading 1") return "Heading 1";
    if (k === "heading2" || k === "heading 2") return "Heading 2";
    if (k === "heading3" || k === "heading 3") return "Heading 3";
    if (k.indexOf("quote") === 0) return "Quote";
    if (k === "list" || k === "listparagraph" || k.indexOf("bullet") === 0) return "List Paragraph";
    return "Normal";
  }

  var SimAPI = {
    sim: true,
    word: true,
    capabilities: function () {
      return { text: true, comments: true, tables: true, selection: true, host: "DocKick simulator" };
    },
    getContext: async function () {
      // 0.9.371: [TOC] marker parity with WordDeck.getContext - sim
      // paragraphs styled TOC n are Table-of-Contents lines.
      // 0.9.372: byte-parallel twin of outlineSelectTwin - TOC field runs
      // collapse to one line, ALL headings stay listed, body paragraphs fill
      // the window; the outline never silently caps a document.
      const raws = paras.map(function (p, i) {
        const st = String(p.style || "");
        const t0 = /^toc/i.test(st) ? "[TOC] " + simParaText(p) : simParaText(p);
        return { idx: i, text: t0, style: p.style, toc: /^toc/i.test(st),
                 head: !/^toc/i.test(st) && /^(title|heading\s*[1-3])\b/i.test(st) };
      });
      const maxLines = 500, maxChars = 36000;   // wordpane twin defaults (ollama tightens via outlineCharBudget pane-side)
      const runs = [], bodyK = [], headSet = {};
      let headTotal = 0;
      raws.forEach(function (it, k) {
        if (it.toc) {
          const last = runs.length ? runs[runs.length - 1] : null;
          if (last && last.endIdx === k - 1) { last.endIdx = k; last.n++; }
          else runs.push({ startIdx: k, endIdx: k, n: 1 });
          return;
        }
        if (it.head) { headSet[k] = true; headTotal++; return; }
        if (!String(it.text || "").trim()) return;
        bodyK.push(k);
      });
      const out = [];
      let chars = 0, headShown = 0, bodyShown = 0;
      const emit = function (idx, style, text, kind) {
        if (out.length >= maxLines || chars + text.length > maxChars) return false;
        out.push({ idx: idx, text: text, style: style });
        chars += text.length;
        if (kind === "head") headShown++;
        else if (kind === "body") bodyShown++;
        return true;
      };
      let k = 0;
      while (k < raws.length) {
        const it = raws[k];
        if (it.toc) {
          const runStart = k; let n = 1;
          while (k + 1 < raws.length && raws[k + 1].toc) { k++; n++; }
          emit(raws[runStart].idx, raws[runStart].style,
            "[TOC] Table of Contents field - " + n + " entr" + (n === 1 ? "y" : "ies") +
            (n > 1 ? " (paragraphs " + (runStart + 1) + "-" + (k + 1) + " not listed)" : " (not listed)"), "toc");
        } else if (headSet[k]) {
          emit(it.idx, it.style, it.text, "head");
        } else if (bodyK.indexOf(k) >= 0) {
          emit(it.idx, it.style, it.text, "body");
        }
        k++;
      }
      return {
        documentName: "DocKick simulator document",
        paragraphCount: paras.length,
        paragraphs: out,
        tables: tables.map(function (t, i) { return { idx: i, values: t.values }; }),
        comments: comments.slice(),
        selected: "",
        host: "DocKick simulator",
        outlineStats: { headTotal: headTotal, headShown: headShown, headSkipped: headTotal - headShown,
          bodyShown: bodyShown, bodySkipped: bodyK.length - bodyShown,
          tocRuns: runs.length, tocParas: runs.reduce(function (a, r) { return a + r.n; }, 0),
          chars: chars, lines: out.length },
      };
    },
    readParagraphs: async function (idxs) {
      // 0.9.355 full reads; 0.9.360: STRUCTURE-aware like the outline -
      // [L2]..[L9] level markers and [image xN] markers ride along
      const total = paras.length;
      const parts = [];
      (Array.isArray(idxs) ? idxs : []).forEach((n) => {
        if (!Number.isInteger(n) || n < 1 || n > total) return;
        const p = paras[n - 1];
        let t = simParaText(p);
        if (p.image) t = (t ? t + " " : "") + "[image x1]";
        if (/^toc/i.test(String(p.style || ""))) t = "[TOC] " + t;   // 0.9.371 parity
        parts.push("PARAGRAPH " + n + " (" + (p.style || "Normal") + '): "' +
          String(t).replace(/\r|\n/g, " | ") + '"');
      });
      return parts.join("\n");
    },
    createToc: async function (op) {
      const title = (op.title || "Table of Contents").trim();
      const lvl = String(op.levels || "1-3");
      paras.push({ text: title, style: "Title" });
      paras.push({ text: "[TOC field " + lvl + " - in Word this fills when fields update (F9)]", style: "Normal" });
      return { ok: true };
    },
    insertParagraphs: async function (op) {
      // 0.9.371: surface the anchor in `how` so the action row proves the
      // validator's [TOC]-strip (the sim stub still appends at END - it never
      // runs Word.js insert paths)
      const p0 = String(op.place == null ? "" : op.place).trim();
      const how = (!p0 || p0 === "end") ? "end of document"
        : (p0 === "cursor" ? "at caret/selection"
        : "after '" + p0.slice(0, 40) + "' (sim: appended at end)");
      (op.items || []).forEach(function (it) {
        const pl = parseSimListMarker(String(it.text == null ? "" : it.text).replace(/^\s*\[TOC\]\s*/i, ""));   // 0.9.371 marker strip parity
        const kind = styleName(it.style);
        paras.push({
          text: pl.txt,
          style: pl.lv > 0 ? "List Paragraph" : kind,   // markered items are list lines
          level: pl.lv > 0 ? pl.lv : null,
        });
      });
      return { ok: true, where: p0 === "cursor" ? "cursor" : "end", how: how };
    },
    editParagraph: async function (index, text) {
      if (!paras[index]) throw new FriendlyError("Paragraph " + (index + 1) + " does not exist");   // 0.9.307: 1-based
      paras[index].text = String(text);
      return { ok: true };
    },
    replaceText: async function (find, replace, all) {
      var hits = 0;
      for (var i = 0; i < paras.length && (all || hits === 0); i++) {
        if (paras[i].text.toLowerCase().indexOf(String(find).toLowerCase()) >= 0) {
          paras[i].text = paras[i].text.split(find).join(replace);
          hits++;
        }
      }
      return { ok: true, hits: hits };
    },
    insertTable: async function (op) {
      tables.push({ values: op.values });
      return { ok: true, index: tables.length - 1 };
    },
    insertComment: async function (find, text) {
      var target = null;
      for (var i = 0; i < paras.length; i++) {
        if (paras[i].text.toLowerCase().indexOf(String(find).toLowerCase()) >= 0) { target = i; break; }
      }
      comments.push({ anchor: target == null ? "(start)" : "para " + target + " (\"" + find + "\")", text: text });
      return { ok: true, anchor: target };
    },
    deleteParagraph: async function (index) {
      if (!paras[index]) throw new FriendlyError("Paragraph " + (index + 1) + " does not exist");   // 0.9.307: 1-based
      paras.splice(index, 1);
      return { ok: true };
    },
    createTemplateBlock: async function (title, fields) {
      templateBlocks.push({ title: title, fields: fields.map(function (f) { return f.label + ":" + f.type; }) });
      paras.push({ text: "[" + title + " template] " + fields.map(function (f) {
          return f.label + ": " + (f.options ? "{" + f.options.join("/") + "}" : "");
        }).join(" | "), style: "Normal" });
      return { ok: true, notes: [] };
    },
    setTrackChanges: async function (on) {
      trackChanges = !!on;
      try { window.SimDeck.lastTracking = !!on; } catch (e) { /* test observability */ }
      return { ok: true };
    },
    acceptChanges: async function () {
      // the sim does not model revision entries; accepting just finalizes
      var accepted = trackChanges ? 1 : 0;
      trackChanges = false;
      return { ok: true, count: accepted, simulated: true };
    },
    rejectChanges: async function () {
      var rejected = trackChanges ? 1 : 0;
      trackChanges = false;
      return { ok: true, count: rejected, simulated: true };
    },
    setHeaderFooter: async function (text, isFooter) {
      if (isFooter) footer = String(text); else header = String(text);
      return { ok: true };
    },
    formatTextFind: async function (index, findText, font) {
      const para = paras[index];
      if (!para) throw new FriendlyError("Paragraph " + (index + 1) + " does not exist");   // 0.9.307: 1-based
      const t = String(para.text || "");
      const lower = t.toLowerCase();
      const needle = String(findText).toLowerCase();
      let hits = 0, pos = 0;
      while ((pos = lower.indexOf(needle, pos)) !== -1) {
        para.fontRuns = para.fontRuns || [];
        para.fontRuns.push({ from: pos, len: findText.length, font: Object.assign({}, font) });
        hits++; pos += needle.length;
      }
      if (!hits) throw new FriendlyError('"' + findText + '" not found in that paragraph.');
      return { ok: true, count: hits };
    },
    formatText: async function (index, font, style) {
      if (!paras[index]) throw new FriendlyError("Paragraph " + (index + 1) + " does not exist");   // 0.9.307: 1-based
      paras[index].font = Object.assign(paras[index].font || {}, font);
      if (style) {
        var label = String(style).replace(/([a-z])([A-Z])/g, "$1 $2").replace(/^./, function (c) { return c.toUpperCase(); });
        paras[index].style = label;
      }
      return { ok: true };
    },
    addHyperlink: async function (findText, url) {
      var hit = paras.find((pp) => String(pp.text).toLowerCase().indexOf(String(findText).toLowerCase()) !== -1);
      if (!hit) throw new FriendlyError('"' + findText + '" not found in the document.');
      links.push({ find: String(findText), url: String(url) });
      return { ok: true, count: 1 };
    },
    formatSelection: async function (font) {
      // the sim has no real selection: format the middle paragraph as the
      // "simulated selection"
      const target = paras[Math.min(1, paras.length - 1)];
      if (!target) throw new FriendlyError("nothing to format");
      target.font = Object.assign(target.font || {}, font);
      target.simSelection = true;
      return { ok: true };
    },
    addImage: async function (payload) {
      // the sim has no caret: 'at cursor' just marks the line
      var img = { text: payload && payload.atCursor ? "[IMAGE at cursor]" : "[IMAGE]", style: images.length % 2 ? "Normal" : "Heading 3", image: true };
      paras.push(img);
      images.push({ b64: payload.b64 });
      return { ok: true };
    },
    rewriteDoc: async function (items) {
      paras = (items || []).map(function (it) {
        const pl = parseSimListMarker(it.text);
        return { text: pl.txt, style: pl.lv > 0 ? "List Paragraph" : styleName(it.style), level: pl.lv > 0 ? pl.lv : null };
      });
      tables = [];
      return { ok: true };
    },
    resetAll: function () { images = []; reset(); },
    renderDebug: function (el) {
      var rows = [];
      rows.push("<h3>Simulator document</h3>");
      if (header || footer) {
        rows.push('<div class="simrow"><b>HEADER</b> ' + esc(header || "(none)") + ' - <b>FOOTER</b> ' + esc(footer || "(none)") + "</div>");
      }
      rows.push('<div class="opnote">' + paras.length + " paragraphs - " + tables.length +
        " table(s) - " + comments.length + " comment(s)</div>");
      paras.forEach(function (p, i) {
        var fontMark = "";
        if (p.font && Object.keys(p.font).length) {
          fontMark = " <u>[font: " + Object.keys(p.font).map(function (k2) { return k2 + "=" + p.font[k2]; }).join(", ") + "]";
          if (p.fontRuns && p.fontRuns.length) fontMark += " runs:" + p.fontRuns.length;
          fontMark += "</u>";
        }
        rows.push('<div class="simrow"><b>[' + (i + 1) + "]</b> <i>" + esc(p.style) + "</i> " +
          esc(String(p.text).slice(0, 120)) + fontMark + "</div>");
      });
      tables.forEach(function (t, i) {
        rows.push('<div class="simrow"><b>table ' + (i + 1) + "</b>: " +
          (t.values || []).map(function (r) { return r.join(" | "); }).join(" // ") + "</div>");
      });
      links.forEach(function (l, i) {
        rows.push('<div class="simrow"><b>link ' + (i + 1) + "</b>: '" + esc(l.find.slice(0, 60)) + "' -> " + esc(l.url) + "</div>");
      });
      comments.forEach(function (c) {
        rows.push('<div class="simrow"><b>comment</b> on ' + esc(c.anchor) + ": " + esc(String(c.text).slice(0, 100)) + "</div>");
      });
      el.innerHTML = rows.join("");
    },
  };
  // constructor that returns the singleton (boot does `new window.SimDeck()`)
  window.SimDeck = function () { return SimAPI; };
  window.SimAPI = SimAPI;
  window.__DK_GET = function () { return paras; };
  window.__DOCKICK_SIM__ = true;
  window.__SK_SIM__ = true;  // the shared pane boot checks this flag
  window.__SimData = { paras: function () { return paras; }, tables: function () { return tables; }, comments: function () { return comments; } };
})();
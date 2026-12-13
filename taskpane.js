/*
 * Pop: PowerPoint alignment toolkit
 * ---------------------------------
 * 1. Copy & Apply (position, size, text style; block move; all slides)
 * 2. Equal Spacing (horizontal, vertical, grid; edge or centre mode)
 * 3. Swap Positions (smart anchoring)
 * 4. Straighten Lines (midpoint pivot, 10° tolerance)
 * 5. Reset Padding & Auto-Fit
 *
 * All positions are in points (pt). 72 pt = 1 inch.
 */
"use strict";

/* ============================================================
 * PART A: pure geometry (no Office dependency; unit-tested)
 * ============================================================ */
const PopGeo = (function () {
  const TOL = 1;        // pt: "lined up" tolerance and band-overlap tolerance
  const EPS = 0.01;     // pt: numeric noise
  const STRAIGHTEN_MAX_DEG = 10;

  const r2 = (x) => Math.round(x * 100) / 100;

  /** Move a set of objects as one block so its top-left lands on (L, T). */
  function blockMove(items, L, T) {
    const minL = Math.min(...items.map((i) => i.left));
    const minT = Math.min(...items.map((i) => i.top));
    const dx = L - minL, dy = T - minT;
    return items.map((i) => ({ left: r2(i.left + dx), top: r2(i.top + dy) }));
  }

  /**
   * Equal spacing along one axis. First and last (by on-slide position) stay fixed.
   * @returns {ok, moves:{idx:newPos}, prop, value} or {ok:false, reason}
   */
  function planDistribute(items, axis, mode) {
    const P = axis === "h" ? "left" : "top";
    const S = axis === "h" ? "width" : "height";
    if (items.length < 3) return { ok: false, reason: "Select at least 3 objects." };

    const order = items
      .map((it, idx) => ({ idx, p: it[P], z: it[S] }))
      .sort((a, b) => (a.p + a.z / 2) - (b.p + b.z / 2));
    const n = order.length, first = order[0], last = order[n - 1];
    const moves = {};

    if (mode === "edge") {
      const total = order.reduce((s, o) => s + o.z, 0);
      const gap = (last.p + last.z - first.p - total) / (n - 1);
      if (gap < -EPS) {
        return { ok: false, reason: "The objects don't fit between the first and last without overlapping. Nothing moved. (Check the direction: Horizontal for a row, Vertical for a column.)" };
      }
      let x = first.p + first.z + gap;
      for (let i = 1; i < n - 1; i++) {
        moves[order[i].idx] = r2(x);
        x += order[i].z + gap;
      }
      return { ok: true, moves, prop: P, value: gap };
    }

    // centre-to-centre
    const c0 = first.p + first.z / 2;
    const c1 = last.p + last.z / 2;
    const step = (c1 - c0) / (n - 1);
    const newP = order.map((o, i) => (i === 0 || i === n - 1 ? o.p : c0 + i * step - o.z / 2));
    for (let i = 1; i < n; i++) {
      if (newP[i] < newP[i - 1] + order[i - 1].z - EPS) {
        return { ok: false, reason: "At equal centre spacing these objects would overlap. Nothing moved. (Check the direction: Horizontal for a row, Vertical for a column.)" };
      }
    }
    for (let i = 1; i < n - 1; i++) moves[order[i].idx] = r2(newP[i]);
    return { ok: true, moves, prop: P, value: step };
  }

  /** Group objects into rows (P='top') or columns (P='left') by overlapping extents. */
  function clusterBands(items, P, S) {
    const sorted = items
      .map((it, idx) => ({ idx, s: it[P], e: it[P] + it[S] }))
      .sort((a, b) => a.s - b.s);
    const bands = [];
    for (const it of sorted) {
      const b = bands[bands.length - 1];
      if (b && it.s < b.e - TOL) {
        b.members.push(it.idx);
        b.e = Math.max(b.e, it.e);
      } else {
        bands.push({ s: it.s, e: it.e, members: [it.idx] });
      }
    }
    return bands;
  }

  /** Shift per band so bands are evenly spaced; first and last band fixed. */
  function spaceBands(bands, mode) {
    const k = bands.length;
    if (k < 3) return { ok: true, deltas: bands.map(() => 0), value: k === 2 ? bands[1].s - bands[0].e : 0 };
    if (mode === "edge") {
      const total = bands.reduce((s, b) => s + (b.e - b.s), 0);
      const gap = (bands[k - 1].e - bands[0].s - total) / (k - 1);
      if (gap < -EPS) return { ok: false };
      const deltas = [];
      let x = bands[0].s;
      for (const b of bands) {
        deltas.push(x - b.s);
        x += (b.e - b.s) + gap;
      }
      deltas[0] = 0; deltas[k - 1] = 0;
      return { ok: true, deltas, value: gap };
    }
    const c = bands.map((b) => (b.s + b.e) / 2);
    const step = (c[k - 1] - c[0]) / (k - 1);
    const deltas = c.map((ci, i) => (i === 0 || i === k - 1 ? 0 : c[0] + i * step - ci));
    return { ok: true, deltas, value: step };
  }

  /** Grid spacing: even gaps between columns and between rows. */
  function planGrid(items, mode) {
    if (items.length < 3) return { ok: false, reason: "Select at least 3 objects arranged in rows and columns." };
    const cols = clusterBands(items, "left", "width");
    const rows = clusterBands(items, "top", "height");
    if (cols.length < 2 || rows.length < 2) {
      return { ok: false, reason: "These objects form a single row or column. Use Horizontal or Vertical instead." };
    }
    const cs = spaceBands(cols, mode);
    const rs = spaceBands(rows, mode);
    if (!cs.ok || !rs.ok) return { ok: false, reason: "Rows or columns would overlap at equal spacing. Nothing moved." };

    const colOf = {}, rowOf = {};
    cols.forEach((b, i) => b.members.forEach((m) => (colOf[m] = i)));
    rows.forEach((b, i) => b.members.forEach((m) => (rowOf[m] = i)));
    const moves = {};
    items.forEach((it, idx) => {
      moves[idx] = { left: r2(it.left + cs.deltas[colOf[idx]]), top: r2(it.top + rs.deltas[rowOf[idx]]) };
    });
    return { ok: true, moves, cols: cols.length, rows: rows.length, colValue: cs.value, rowValue: rs.value };
  }

  /** One axis of a smart swap. Keeps a shared start/centre/end; otherwise swaps centres. */
  function swapAxis(pa, za, pb, zb) {
    const anchors = [
      ["start", pa, pb, 0],
      ["centre", pa + za / 2, pb + zb / 2, 0.5],
      ["end", pa + za, pb + zb, 1],
    ];
    for (const [name, va, vb, f] of anchors) {
      if (Math.abs(va - vb) <= TOL) return { anchor: name, a: r2(vb - f * za), b: r2(va - f * zb) };
    }
    return { anchor: "centre", a: r2(pb + zb / 2 - za / 2), b: r2(pa + za / 2 - zb / 2) };
  }

  function planSwap(a, b) {
    const x = swapAxis(a.left, a.width, b.left, b.width);
    const y = swapAxis(a.top, a.height, b.top, b.height);
    const xName = { start: "left edges", centre: "centres", end: "right edges" }[x.anchor];
    const yName = { start: "tops", centre: "middles", end: "bottoms" }[y.anchor];
    return { a: { left: x.a, top: y.a }, b: { left: x.b, top: y.b }, xName, yName };
  }

  /** Straighten one line through its midpoint if within tolerance. */
  function planStraighten(l) {
    const w = l.width, h = l.height;
    if (w < EPS || h < EPS) return { action: "already" };
    const deg = Math.atan(Math.min(w, h) / Math.max(w, h)) * 180 / Math.PI;
    if (deg > STRAIGHTEN_MAX_DEG) return { action: "skip", deg };
    if (w >= h) return { action: "h", set: { top: r2(l.top + h / 2), height: 0 } };
    return { action: "v", set: { left: r2(l.left + w / 2), width: 0 } };
  }

  return { TOL, EPS, STRAIGHTEN_MAX_DEG, r2, blockMove, planDistribute, clusterBands, spaceBands, planGrid, planSwap, planStraighten };
})();

if (typeof module !== "undefined" && module.exports) module.exports = PopGeo;

/* ============================================================
 * PART B: PowerPoint wiring
 * ============================================================ */
if (typeof Office !== "undefined") {
  (function () {
    const TEXT_TYPES = new Set(["GeometricShape", "TextBox", "Placeholder", "Callout"]);
    const GEO_PROPS = ["id", "name", "type", "left", "top", "width", "height"];
    const STORE = { pad: "pop.padding", mode: "pop.spacingMode" };

    let clip = null;          // the temporary clipboard
    let spacingMode = "edge"; // "edge" | "centre"
    let busy = false;
    let has18 = false;

    class PopError extends Error {}

    /* ---------- small helpers ---------- */
    const $ = (id) => document.getElementById(id);
    const fmt = (n) => (Math.round(n * 10) / 10).toString();
    const isNum = (v) => typeof v === "number" && isFinite(v);

    function store(key, val) { try { localStorage.setItem(key, String(val)); } catch (e) { /* storage unavailable */ } }
    function recall(key) { try { return localStorage.getItem(key); } catch (e) { return null; } }

    function status(msg, kind) {
      const el = $("status");
      el.textContent = msg;
      el.className = "status " + (kind || "ok");
    }

    function setBusy(on) {
      busy = on;
      document.querySelectorAll("button, select, input").forEach((b) => (b.disabled = on));
    }

    function errText(e) {
      if (!e) return "unknown error";
      if (e.debugInfo && e.debugInfo.message) return e.debugInfo.message;
      return e.message || e.code || String(e);
    }

    async function run(label, fn) {
      if (busy) return;
      setBusy(true);
      status(label + "…", "busy");
      try {
        await PowerPoint.run(fn);
      } catch (e) {
        if (e instanceof PopError) status(e.message, "warn");
        else { console.error(e); status(label + " failed: " + errText(e), "err"); }
      } finally {
        setBusy(false);
      }
    }

    function loadGeo(coll) {
      coll.load(GEO_PROPS.map((p) => "items/" + p).join(","));
    }

    async function selectedShapes(ctx) {
      const sel = ctx.presentation.getSelectedShapes();
      loadGeo(sel);
      await ctx.sync();
      return sel.items.slice();
    }

    /** Open groups (PowerPointApi 1.8+) so their inner shapes can be processed. */
    async function expandGroups(ctx, shapes, depth) {
      if (!has18 || depth > 4) return shapes;
      const groups = shapes.filter((s) => s.type === "Group");
      if (!groups.length) return shapes;
      const out = shapes.filter((s) => s.type !== "Group");
      try {
        const colls = groups.map((g) => { const c = g.group.shapes; loadGeo(c); return c; });
        await ctx.sync();
        const kids = [];
        colls.forEach((c) => kids.push(...c.items));
        out.push(...(await expandGroups(ctx, kids, depth + 1)));
      } catch (e) {
        out.push(...groups); // could not open groups; leave them untouched
      }
      return out;
    }

    /** scope: "selected" | "slide" | "all" */
    async function collectShapes(ctx, scope) {
      let list = [];
      if (scope === "selected") {
        list = await selectedShapes(ctx);
        if (!list.length) throw new PopError("Select something first.");
      } else if (scope === "slide") {
        const slides = ctx.presentation.getSelectedSlides();
        slides.load("items/id");
        await ctx.sync();
        if (!slides.items.length) throw new PopError("Click on a slide first.");
        const c = slides.items[0].shapes;
        loadGeo(c);
        await ctx.sync();
        list = c.items.slice();
      } else {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const colls = slides.items.map((s) => { const c = s.shapes; loadGeo(c); return c; });
        await ctx.sync();
        colls.forEach((c) => list.push(...c.items));
      }
      return expandGroups(ctx, list, 0);
    }

    /**
     * Apply fn to every item and sync. If the batch fails, split it in halves
     * until the failing items are isolated. fn must write ABSOLUTE values so a
     * retry is harmless.
     */
    async function applyEach(ctx, list, fn) {
      if (!list.length) return { ok: 0, fail: 0 };
      try {
        list.forEach(fn);
        await ctx.sync();
        return { ok: list.length, fail: 0 };
      } catch (e) {
        if (list.length === 1) return { ok: 0, fail: 1, err: e };
        const mid = Math.floor(list.length / 2);
        const a = await applyEach(ctx, list.slice(0, mid), fn);
        const b = await applyEach(ctx, list.slice(mid), fn);
        return { ok: a.ok + b.ok, fail: a.fail + b.fail, err: a.err || b.err };
      }
    }

    const scopeWord = (scope) => ({ selected: "in the selection", slide: "on this slide", all: "in the presentation" }[scope]);
    const plural = (n, one, many) => n + " " + (n === 1 ? one : many || one + "s");

    /* ============ 1. COPY & APPLY ============ */

    // PowerPoint for Mac can report alignment as an index ("1") instead of a name.
    const ALIGNS = ["Left", "Center", "Right", "Justify", "JustifyLow", "Distributed", "ThaiDistributed"];
    function normAlign(v) {
      if (v === null || v === undefined || v === "") return null;
      if (typeof v === "string" && isNaN(+v)) {
        const hit = ALIGNS.find((a) => a.toLowerCase() === v.toLowerCase());
        return hit || null;
      }
      const n = +v;
      return Number.isInteger(n) && ALIGNS[n] ? ALIGNS[n] : null;
    }

    async function readTextStyle(ctx, shape) {
      if (!TEXT_TYPES.has(shape.type)) return null;
      try {
        const tf = shape.textFrame;
        tf.load("leftMargin,rightMargin,topMargin,bottomMargin,verticalAlignment");
        const tr = tf.textRange;
        tr.font.load("name,size,color,bold,italic");
        tr.paragraphFormat.load("horizontalAlignment");
        await ctx.sync();
        return {
          leftMargin: tf.leftMargin, rightMargin: tf.rightMargin,
          topMargin: tf.topMargin, bottomMargin: tf.bottomMargin,
          verticalAlignment: tf.verticalAlignment,
          fontName: tr.font.name, fontSize: tr.font.size, color: tr.font.color,
          bold: tr.font.bold, italic: tr.font.italic,
          align: normAlign(tr.paragraphFormat.horizontalAlignment),
        };
      } catch (e) {
        return null;
      }
    }

    function writeTextStyle(shape, t) {
      const tf = shape.textFrame;
      ["leftMargin", "rightMargin", "topMargin", "bottomMargin"].forEach((k) => { if (isNum(t[k])) tf[k] = t[k]; });
      if (t.verticalAlignment) tf.verticalAlignment = t.verticalAlignment;
      const tr = tf.textRange;
      // null means "mixed" in the source: leave that property alone
      if (t.fontName) tr.font.name = t.fontName;
      if (isNum(t.fontSize)) tr.font.size = t.fontSize;
      if (t.color) tr.font.color = t.color;
      if (typeof t.bold === "boolean") tr.font.bold = t.bold;
      if (typeof t.italic === "boolean") tr.font.italic = t.italic;
    }

    /** Text style + alignment; alignment goes in its own pass so a refusal can't block the rest. */
    async function applyTextStyle(ctx, targets, t) {
      const r = await applyEach(ctx, targets, (s) => writeTextStyle(s, t));
      if (t.align) {
        await applyEach(ctx, targets, (s) => { s.textFrame.textRange.paragraphFormat.horizontalAlignment = t.align; });
      }
      return r;
    }

    function renderClip() {
      const el = $("clip");
      if (!clip) { el.className = "clip empty"; el.textContent = "Nothing copied yet"; return; }
      el.className = "clip";
      const t = clip.text;
      const textLine = t
        ? [t.fontName, isNum(t.fontSize) ? fmt(t.fontSize) + " pt" : null, t.align, t.bold ? "bold" : null]
            .filter(Boolean).join(" · ") + " · margins " + [t.leftMargin, t.topMargin, t.rightMargin, t.bottomMargin].map((m) => (isNum(m) ? fmt(m) : "–")).join("/")
        : "no text style (not a text shape)";
      el.innerHTML = "";
      const name = document.createElement("b");
      name.textContent = clip.name + (clip.phType ? "  [" + clip.phType + " placeholder]" : "");
      el.appendChild(name);
      el.appendChild(document.createElement("br"));
      el.appendChild(document.createTextNode(
        "L " + fmt(clip.left) + " · T " + fmt(clip.top) + " · W " + fmt(clip.width) + " · H " + fmt(clip.height) + " pt"));
      el.appendChild(document.createElement("br"));
      el.appendChild(document.createTextNode("Text: " + textLine));
    }

    async function doCopy() {
      await run("Copy", async (ctx) => {
        const sel = await selectedShapes(ctx);
        if (sel.length !== 1) throw new PopError("Select exactly one element to copy.");
        const s = sel[0];
        const text = await readTextStyle(ctx, s);

        let phType = null;
        if (s.type === "Placeholder" && has18) {
          try { s.placeholderFormat.load("type"); await ctx.sync(); phType = s.placeholderFormat.type; } catch (e) { phType = null; }
        }
        let slideId = null;
        try {
          const slides = ctx.presentation.getSelectedSlides();
          slides.load("items/id");
          await ctx.sync();
          slideId = slides.items.length ? slides.items[0].id : null;
        } catch (e) { slideId = null; }

        clip = { left: s.left, top: s.top, width: s.width, height: s.height, text, phType, name: s.name, slideId };
        renderClip();
        status('Copied "' + s.name + '".', "ok");
      });
    }

    const MODE = {
      position: { pos: true, size: false, text: false, label: "position" },
      size: { pos: false, size: true, text: false, label: "size" },
      both: { pos: true, size: true, text: false, label: "position and size" },
      text: { pos: false, size: false, text: true, label: "text style" },
      all: { pos: true, size: true, text: true, label: "position, size and text style" },
    };

    function requireClip(m) {
      if (!clip) throw new PopError("Copy an element first.");
      if (m.text && !m.pos && !m.size && !clip.text) throw new PopError("The copied element has no text style to apply.");
    }

    async function applyToSelection(modeKey) {
      const m = MODE[modeKey];
      await run("Apply " + m.label, async (ctx) => {
        requireClip(m);
        const sel = await selectedShapes(ctx);
        if (!sel.length) throw new PopError("Select the element(s) to fix first.");

        // 1) geometry: resize each, then move the selection as one block
        const geo = sel.map((s) => ({
          left: s.left, top: s.top,
          width: m.size ? clip.width : s.width,
          height: m.size ? clip.height : s.height,
        }));
        if (m.pos) {
          const moved = PopGeo.blockMove(geo, clip.left, clip.top);
          moved.forEach((p, i) => { geo[i].left = p.left; geo[i].top = p.top; });
        }
        let g = { ok: sel.length, fail: 0 };
        if (m.pos || m.size) {
          const pairs = sel.map((s, i) => [s, geo[i]]);
          g = await applyEach(ctx, pairs, ([s, p]) => {
            if (m.size) { s.width = p.width; s.height = p.height; }
            if (m.pos) { s.left = p.left; s.top = p.top; }
          });
        }

        // 2) text style
        let textNote = "";
        let textOk = 0;
        if (m.text) {
          if (!clip.text) textNote = " Text style skipped (copied element has none).";
          else {
            const targets = sel.filter((s) => TEXT_TYPES.has(s.type));
            const r = await applyTextStyle(ctx, targets, clip.text);
            textOk = r.ok;
            const skipped = sel.length - targets.length + r.fail;
            if (skipped) textNote = " Skipped " + plural(skipped, "object") + " without text.";
          }
        }

        const count = (m.pos || m.size) ? g.ok : textOk;
        const what = plural(count, "object") + (m.pos && sel.length > 1 ? " (moved as a block)" : "");
        const failNote = g.fail ? " " + plural(g.fail, "object") + " could not be changed." : "";
        status("Applied " + m.label + " to " + what + "." + failNote + textNote, g.fail ? "warn" : "ok");
      });
    }

    async function applyAllSlides() {
      const modeKey = $("allSlidesMode").value;
      const m = MODE[modeKey];
      await run("Apply to All Slides", async (ctx) => {
        requireClip(m);
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const colls = slides.items.map((s) => { const c = s.shapes; loadGeo(c); return c; });
        await ctx.sync();

        let usePh = !!clip.phType && has18;
        if (usePh) {
          try {
            colls.forEach((c) => c.items.filter((s) => s.type === "Placeholder").forEach((s) => s.placeholderFormat.load("type")));
            await ctx.sync();
          } catch (e) { usePh = false; }
        }

        const targets = [];
        let noMatch = 0;
        slides.items.forEach((slide, i) => {
          if (clip.slideId && slide.id === clip.slideId) return;
          const items = colls[i].items;
          let match = null;
          if (usePh) {
            const cands = items.filter((s) => s.type === "Placeholder" && s.placeholderFormat.type === clip.phType);
            match = cands.find((s) => s.name === clip.name) || cands[0] || null;
          }
          if (!match) match = items.find((s) => s.name === clip.name) || null;
          if (match) targets.push(match); else noMatch++;
        });
        if (!targets.length) {
          throw new PopError('No matching "' + clip.name + '" found on other slides. Tip: give the element the same name on every slide (Selection Pane).');
        }

        let g = { ok: targets.length, fail: 0 };
        if (m.pos || m.size) {
          g = await applyEach(ctx, targets, (s) => {
            if (m.size) { s.width = clip.width; s.height = clip.height; }
            if (m.pos) { s.left = clip.left; s.top = clip.top; }
          });
        }
        if (m.text && clip.text) {
          await applyTextStyle(ctx, targets.filter((s) => TEXT_TYPES.has(s.type)), clip.text);
        }

        const how = usePh ? "matched by " + clip.phType + " placeholder" : 'matched by name "' + clip.name + '"';
        let msg = "Applied " + m.label + " on " + plural(targets.length - g.fail, "slide") + " (" + how + ").";
        if (noMatch) msg += " Skipped " + plural(noMatch, "slide") + " with no match.";
        if (g.fail) msg += " " + plural(g.fail, "element") + " could not be changed.";
        status(msg, noMatch || g.fail ? "warn" : "ok");
      });
    }

    /* ============ 2. EQUAL SPACING ============ */

    function setSpacingMode(mode) {
      spacingMode = mode === "centre" ? "centre" : "edge";
      store(STORE.mode, spacingMode);
      $("modeEdge").classList.toggle("on", spacingMode === "edge");
      $("modeCentre").classList.toggle("on", spacingMode === "centre");
      $("modeEdge").setAttribute("aria-checked", String(spacingMode === "edge"));
      $("modeCentre").setAttribute("aria-checked", String(spacingMode === "centre"));
    }

    async function distribute(axis) {
      await run(axis === "h" ? "Horizontal spacing" : "Vertical spacing", async (ctx) => {
        const sel = await selectedShapes(ctx);
        const plan = PopGeo.planDistribute(sel, axis, spacingMode);
        if (!plan.ok) throw new PopError(plan.reason);
        const list = Object.keys(plan.moves).map((k) => [sel[+k], plan.moves[k]]);
        const r = await applyEach(ctx, list, ([s, v]) => { s[plan.prop] = v; });
        const label = spacingMode === "edge" ? "gap " : "centre step ";
        status("Spaced " + sel.length + " objects · " + label + fmt(plan.value) + " pt." + (r.fail ? " " + plural(r.fail, "object") + " could not move." : ""), r.fail ? "warn" : "ok");
      });
    }

    async function gridSpacing() {
      await run("Grid spacing", async (ctx) => {
        const sel = await selectedShapes(ctx);
        const plan = PopGeo.planGrid(sel, spacingMode);
        if (!plan.ok) throw new PopError(plan.reason);
        const list = Object.keys(plan.moves).map((k) => [sel[+k], plan.moves[k]]);
        const r = await applyEach(ctx, list, ([s, p]) => { s.left = p.left; s.top = p.top; });
        status("Grid " + plan.rows + " rows × " + plan.cols + " columns · column " + (spacingMode === "edge" ? "gap " : "step ") + fmt(plan.colValue) +
          " pt · row " + (spacingMode === "edge" ? "gap " : "step ") + fmt(plan.rowValue) + " pt." +
          (r.fail ? " " + plural(r.fail, "object") + " could not move." : ""), r.fail ? "warn" : "ok");
      });
    }

    /* ============ 3. SWAP ============ */

    async function swap() {
      await run("Swap", async (ctx) => {
        const sel = await selectedShapes(ctx);
        if (sel.length !== 2) throw new PopError("Select exactly two shapes to swap.");
        const [a, b] = sel;
        const p = PopGeo.planSwap(a, b);
        a.left = p.a.left; a.top = p.a.top;
        b.left = p.b.left; b.top = p.b.top;
        await ctx.sync();
        status('Swapped "' + a.name + '" and "' + b.name + '" · lined up by ' + p.yName + " (vertical) and " + p.xName + " (horizontal).", "ok");
      });
    }

    /* ============ 4. STRAIGHTEN LINES ============ */

    async function straighten(scope) {
      await run("Straighten lines", async (ctx) => {
        const shapes = await collectShapes(ctx, scope);
        const lines = shapes.filter((s) => s.type === "Line");
        if (!lines.length) throw new PopError("No lines found " + scopeWord(scope) + ".");
        let already = 0, skipped = 0;
        const fix = [];
        lines.forEach((l) => {
          const p = PopGeo.planStraighten(l);
          if (p.action === "already") already++;
          else if (p.action === "skip") skipped++;
          else fix.push([l, p.set]);
        });
        const r = await applyEach(ctx, fix, ([l, set]) => { Object.keys(set).forEach((k) => (l[k] = set[k])); });
        let msg = "Straightened " + plural(r.ok, "line") + ".";
        if (already) msg += " " + already + " already straight.";
        if (skipped) msg += " Skipped " + skipped + " diagonal (more than " + PopGeo.STRAIGHTEN_MAX_DEG + "°).";
        if (r.fail) msg += " " + plural(r.fail, "line") + " could not be changed.";
        status(msg, r.fail ? "warn" : "ok");
      });
    }

    /* ============ 5. RESET PADDING & AUTO-FIT ============ */

    function readPad() {
      const v = parseFloat($("padValue").value);
      if (!isFinite(v) || v < 0) return 0;
      return Math.min(v, 72);
    }

    async function resetPadding(scope) {
      const pad = readPad();
      await run("Reset padding", async (ctx) => {
        const shapes = await collectShapes(ctx, scope);
        const texts = shapes.filter((s) => TEXT_TYPES.has(s.type));
        if (!texts.length) throw new PopError("No text boxes found " + scopeWord(scope) + ".");
        const r = await applyEach(ctx, texts, (s) => {
          const tf = s.textFrame;
          tf.autoSizeSetting = "AutoSizeNone";
          tf.wordWrap = true;
          tf.leftMargin = pad; tf.rightMargin = pad; tf.topMargin = pad; tf.bottomMargin = pad;
        });
        let msg = "Reset " + plural(r.ok, "text box", "text boxes") + " · padding " + fmt(pad) + " pt, word wrap on, auto-shrink off.";
        if (r.fail) msg += " Skipped " + r.fail + " without a text frame.";
        status(msg, "ok");
      });
    }

    /* ============ tooltips ============ */

    function wireTooltips() {
      const tip = $("tip");
      let timer = null;
      const show = (el) => {
        const text = el.getAttribute("data-tip");
        if (!text) return;
        tip.textContent = text;
        tip.hidden = false;
        const r = el.getBoundingClientRect();
        const tw = tip.offsetWidth, th = tip.offsetHeight;
        let x = r.left + r.width / 2 - tw / 2;
        x = Math.max(6, Math.min(x, window.innerWidth - tw - 6));
        let y = r.bottom + 6;
        if (y + th > window.innerHeight - 40) y = r.top - th - 6;
        tip.style.left = x + "px";
        tip.style.top = Math.max(6, y) + "px";
      };
      const hide = () => { clearTimeout(timer); tip.hidden = true; };
      document.querySelectorAll("[data-tip]").forEach((el) => {
        el.addEventListener("mouseenter", () => { clearTimeout(timer); timer = setTimeout(() => show(el), 350); });
        el.addEventListener("mouseleave", hide);
        el.addEventListener("focus", () => show(el));
        el.addEventListener("blur", hide);
        el.addEventListener("click", hide);
      });
    }

    /* ============ start-up ============ */

    function on(id, fn) { $(id).addEventListener("click", fn); }

    Office.onReady((info) => {
      if (info.host !== Office.HostType.PowerPoint) {
        status("Pop runs in PowerPoint only.", "err");
        return;
      }
      const req = Office.context.requirements;
      if (!req.isSetSupported("PowerPointApi", "1.5")) {
        const b = $("banner");
        b.hidden = false;
        b.textContent = "This version of PowerPoint is too old for Pop. Update Microsoft 365 (Help → Check for Updates) and reopen Pop.";
        setBusy(true);
        status("PowerPoint update needed.", "err");
        return;
      }
      has18 = req.isSetSupported("PowerPointApi", "1.8");
      if (!has18) {
        const b = $("banner");
        b.hidden = false;
        b.textContent = "Older PowerPoint detected: Apply to All Slides matches by shape name only, and shapes inside groups are skipped. Update Microsoft 365 for full features.";
      }

      const savedPad = recall(STORE.pad);
      if (savedPad !== null && isFinite(parseFloat(savedPad))) $("padValue").value = savedPad;
      $("padValue").addEventListener("change", () => { $("padValue").value = readPad(); store(STORE.pad, readPad()); });
      setSpacingMode(recall(STORE.mode) || "edge");

      on("btnCopy", doCopy);
      on("btnApplyPos", () => applyToSelection("position"));
      on("btnApplySize", () => applyToSelection("size"));
      on("btnApplyBoth", () => applyToSelection("both"));
      on("btnApplyText", () => applyToSelection("text"));
      on("btnApplyAll", () => applyToSelection("all"));
      on("btnAllSlides", applyAllSlides);

      on("modeEdge", () => setSpacingMode("edge"));
      on("modeCentre", () => setSpacingMode("centre"));
      on("btnDistH", () => distribute("h"));
      on("btnDistV", () => distribute("v"));
      on("btnGrid", gridSpacing);

      on("btnSwap", swap);

      on("btnStrSel", () => straighten("selected"));
      on("btnStrSlide", () => straighten("slide"));
      on("btnStrAll", () => straighten("all"));

      on("btnPadSel", () => resetPadding("selected"));
      on("btnPadSlide", () => resetPadding("slide"));
      on("btnPadAll", () => resetPadding("all"));

      wireTooltips();
      renderClip();
      status("Ready.", "ok");
    });
  })();
}

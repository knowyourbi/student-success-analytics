/* Student Success Analytics - tiny SVG chart helpers for the wireframes (no libraries). */
(function () {
  const NS = "http://www.w3.org/2000/svg";
  const COL = { s1: "#257de0", s2: "#f47230", s3: "#00b894", s4: "#f2a600", s5: "#ee7fac", grid: "#e8ebef", axis: "#5f6670",
    ink: "#191919", high: "#c93a3a", med: "#e0a106", low: "#2a8a3e", ref: "#c93a3a" };
  const DEPT_COLOR = { CSE: COL.s1, CSM: COL.s2, ECE: COL.s3, EEE: COL.s4, MECH: COL.s5 };

  // ---------- tooltip
  const tip = document.createElement("div"); tip.id = "tip"; document.addEventListener("DOMContentLoaded", () => document.body.appendChild(tip));
  document.addEventListener("mousemove", e => {
    const t = e.target.closest && e.target.closest("[data-tip]");
    if (!t) { tip.style.opacity = 0; return; }
    tip.innerHTML = t.getAttribute("data-tip"); tip.style.opacity = 1;
    const x = Math.min(e.clientX + 14, window.innerWidth - tip.offsetWidth - 8);
    tip.style.left = x + "px"; tip.style.top = (e.clientY + 14) + "px";
  });

  function el(tag, a, p) { const n = document.createElementNS(NS, tag); for (const k in a) n.setAttribute(k, a[k]); if (p) p.appendChild(n); return n; }
  function txt(p, x, y, s, a = {}) { const t = el("text", Object.assign({ x, y, "font-size": 11, fill: COL.axis }, a), p); t.textContent = s; return t; }
  function svgIn(host) { host.innerHTML = ""; const r = host.getBoundingClientRect(); const W = Math.max(220, r.width), H = Math.max(110, r.height);
    const s = el("svg", { viewBox: `0 0 ${W} ${H}`, role: "img" }, host); return [s, W, H]; }
  function nice(v) { const p = Math.pow(10, Math.floor(Math.log10(v))); const f = v / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p; }
  // bar with 4px rounded data-end, square at baseline
  function vbar(x, y, w, h, r = 4) { r = Math.min(r, h, w / 2); return `M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z`; }
  function hbar(x, y, w, h, r = 4) { r = Math.min(r, w, h / 2); return `M${x},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h - r}Q${x + w},${y + h} ${x + w - r},${y + h}H${x}Z`; }
  function legend(host, items) { const d = document.createElement("div"); d.className = "legend";
    d.innerHTML = items.map(([n, c]) => `<span><i style="background:${c}"></i>${n}</span>`).join(""); host.parentNode.insertBefore(d, host); }

  // ---------- vertical columns
  function columns(host, labels, values, o = {}) {
    const [s, W, H] = svgIn(host); const m = { t: 16, r: 8, b: 22, l: o.noAxis ? 8 : 34 };
    const max = o.max || nice(Math.max(...values) * 1.08), min = o.min || 0, pw = W - m.l - m.r, ph = H - m.t - m.b;
    const y = v => m.t + ph - (v - min) / (max - min) * ph, step = pw / labels.length, bw = Math.min(56, step * 0.58);
    if (!o.noAxis) for (let i = 0; i <= 4; i++) { const v = min + (max - min) * i / 4; el("line", { x1: m.l, x2: W - m.r, y1: y(v), y2: y(v), stroke: COL.grid }, s);
      txt(s, m.l - 5, y(v) + 4, (o.axisFmt || o.fmt || String)(v), { "text-anchor": "end", "font-size": 10 }); }
    labels.forEach((lab, i) => {
      const v = values[i], x = m.l + step * i + (step - bw) / 2, c = (o.colors && o.colors[i]) || o.color || COL.s1;
      el("path", { d: vbar(x, y(v), bw, y(min) - y(v)), fill: c, class: "mark" }, s);
      el("rect", { x: m.l + step * i, y: m.t, width: step, height: ph, fill: "transparent", class: "hit", "data-tip": `<b>${lab}</b><br>${o.name || "Value"}: ${(o.fmt || String)(v)}${o.extra ? "<br>" + o.extra(i) : ""}` }, s);
      if (o.labels !== false) txt(s, x + bw / 2, y(v) - 4, (o.fmt || String)(v), { "text-anchor": "middle", fill: COL.ink, "font-size": 10.5, "font-weight": 600 });
      txt(s, m.l + step * i + step / 2, H - 6, lab, { "text-anchor": "middle", "font-size": 10.5 });
    });
    if (o.ref != null) { el("line", { x1: m.l, x2: W - m.r, y1: y(o.ref), y2: y(o.ref), stroke: COL.ref, "stroke-dasharray": "4 3", "stroke-width": 1.5 }, s);
      txt(s, W - m.r, y(o.ref) - 4, o.refLabel || "", { "text-anchor": "end", fill: COL.ref, "font-size": 10 }); }
  }

  // ---------- horizontal bars
  function bars(host, labels, values, o = {}) {
    const [s, W, H] = svgIn(host); const lw = o.lw || 150, m = { t: 4, r: 44, b: 4, l: lw };
    const max = o.max || Math.max(...values), min = o.min || 0, pw = W - m.l - m.r, step = (H - m.t - m.b) / labels.length, bh = Math.min(20, step * 0.62);
    labels.forEach((lab, i) => {
      const v = values[i], yy = m.t + step * i + (step - bh) / 2, w = Math.max(2, (v - min) / (max - min) * pw), c = (o.colors && o.colors[i]) || o.color || COL.s1;
      txt(s, lw - 6, yy + bh / 2 + 4, lab.length > 34 ? lab.slice(0, 33) + "…" : lab, { "text-anchor": "end", fill: COL.ink });
      el("path", { d: hbar(m.l, yy, w, bh), fill: c, class: "mark" }, s);
      txt(s, m.l + w + 5, yy + bh / 2 + 4, (o.fmt || String)(v), { fill: COL.ink, "font-weight": 600, "font-size": 10.5 });
      el("rect", { x: 0, y: m.t + step * i, width: W, height: step, fill: "transparent", class: "hit", "data-tip": `<b>${lab}</b><br>${o.name || "Value"}: ${(o.fmt || String)(v)}${o.extra ? "<br>" + o.extra(i) : ""}` }, s);
    });
    if (o.ref != null) { const x = m.l + (o.ref - min) / (max - min) * pw; el("line", { x1: x, x2: x, y1: 0, y2: H, stroke: COL.ref, "stroke-dasharray": "4 3", "stroke-width": 1.5 }, s); }
  }

  // ---------- 100% / stacked horizontal bars (2px surface gap between segments)
  function stack(host, labels, series, o = {}) {
    legend(host, series.map(x => [x.name, x.color]));
    const [s, W, H] = svgIn(host); const lw = o.lw || 50, m = { t: 4, r: 10, b: 4, l: lw };
    const totals = labels.map((_, i) => series.reduce((a, x) => a + x.values[i], 0)), max = Math.max(...totals);
    const pw = W - m.l - m.r, step = (H - m.t - m.b) / labels.length, bh = Math.min(24, step * 0.62);
    labels.forEach((lab, i) => {
      const yy = m.t + step * i + (step - bh) / 2; let x = m.l;
      txt(s, lw - 6, yy + bh / 2 + 4, lab, { "text-anchor": "end", fill: COL.ink, "font-weight": 600 });
      series.forEach((sr, k) => { const v = sr.values[i]; if (!v) return; const w = v / max * pw;
        el("rect", { x, y: yy, width: Math.max(1, w - 2), height: bh, rx: k === series.length - 1 ? 3 : 0, fill: sr.color, class: "mark",
          "data-tip": `<b>${lab} · ${sr.name}</b><br>${v} students (${(100 * v / totals[i]).toFixed(1)}%)` }, s);
        if (w > 24) txt(s, x + w / 2 - 1, yy + bh / 2 + 4, v, { "text-anchor": "middle", fill: "#fff", "font-size": 10.5, "font-weight": 600, "pointer-events": "none" });
        x += w; });
    });
  }

  // ---------- line chart with markers + hover per category
  function line(host, labels, series, o = {}) {
    if (series.length > 1) legend(host, series.map(x => [x.name, x.color]));
    const [s, W, H] = svgIn(host); const m = { t: 12, r: o.endLabels ? 74 : 14, b: 22, l: 34 };
    const all = series.flatMap(x => x.values), min = o.min ?? Math.floor(Math.min(...all)), max = o.max ?? Math.ceil(Math.max(...all));
    const pw = W - m.l - m.r, ph = H - m.t - m.b, step = labels.length > 1 ? pw / (labels.length - 1) : 0;
    const X = i => m.l + step * i, Y = v => m.t + ph - (v - min) / (max - min) * ph;
    for (let i = 0; i <= 4; i++) { const v = min + (max - min) * i / 4; el("line", { x1: m.l, x2: W - m.r, y1: Y(v), y2: Y(v), stroke: COL.grid }, s);
      txt(s, m.l - 5, Y(v) + 4, (o.axisFmt || (v => v.toFixed(1)))(v), { "text-anchor": "end", "font-size": 10 }); }
    const every = Math.ceil(labels.length / 10);
    labels.forEach((l, i) => { if (i % every === 0) txt(s, X(i), H - 6, l, { "text-anchor": "middle", "font-size": 10.5 }); });
    if (o.ref != null) { el("line", { x1: m.l, x2: W - m.r, y1: Y(o.ref), y2: Y(o.ref), stroke: COL.ref, "stroke-dasharray": "4 3", "stroke-width": 1.5 }, s);
      txt(s, W - m.r, Y(o.ref) - 4, o.refLabel || "", { "text-anchor": "end", fill: COL.ref, "font-size": 10 }); }
    series.forEach(sr => {
      el("polyline", { points: sr.values.map((v, i) => `${X(i)},${Y(v)}`).join(" "), fill: "none", stroke: sr.color, "stroke-width": 2, "stroke-linejoin": "round", "stroke-dasharray": sr.dash || "" }, s);
      sr.values.forEach((v, i) => el("circle", { cx: X(i), cy: Y(v), r: labels.length > 8 ? 3 : 4, fill: sr.color, stroke: "#fff", "stroke-width": 2 }, s));
      if (o.endLabels) txt(s, X(labels.length - 1) + 8, Y(sr.values.at(-1)) + 4, sr.name, { fill: COL.ink, "font-size": 10.5, "font-weight": 600 });
      if (o.pointLabels) sr.values.forEach((v, i) => txt(s, X(i), Y(v) - 9, (o.fmt || String)(v), { "text-anchor": "middle", fill: COL.ink, "font-size": 10.5, "font-weight": 600 }));
    });
    const guide = el("line", { y1: m.t, y2: m.t + ph, stroke: "#9aa3ae", "stroke-width": 1, opacity: 0 }, s);
    labels.forEach((l, i) => { const r = el("rect", { x: X(i) - Math.max(step, 20) / 2, y: m.t, width: Math.max(step, 20), height: ph, fill: "transparent", class: "hit",
      "data-tip": `<b>${l}</b><br>` + series.map(sr => `<i style="display:inline-block;width:8px;height:8px;background:${sr.color};border-radius:2px"></i> ${sr.name}: ${(o.fmt || String)(sr.values[i])}`).join("<br>") }, s);
      r.addEventListener("mouseenter", () => { guide.setAttribute("x1", X(i)); guide.setAttribute("x2", X(i)); guide.setAttribute("opacity", 1); });
      r.addEventListener("mouseleave", () => guide.setAttribute("opacity", 0)); });
  }

  // ---------- donut (<= 4 slices), direct-labelled legend
  function donut(host, items, o = {}) {
    const [s, W, H] = svgIn(host); const R = Math.min(H / 2 - 6, W / 4), r0 = R * 0.62, cx = R + 8, cy = H / 2;
    const tot = items.reduce((a, x) => a + x[1], 0); let a0 = -Math.PI / 2;
    items.forEach(([lab, v, c]) => { const a1 = a0 + v / tot * 2 * Math.PI, gap = 0.012, A = a0 + gap, B = a1 - gap, lg = B - A > Math.PI ? 1 : 0;
      const p = (rad, a) => `${cx + rad * Math.cos(a)},${cy + rad * Math.sin(a)}`;
      el("path", { d: `M${p(R, A)}A${R},${R} 0 ${lg} 1 ${p(R, B)}L${p(r0, B)}A${r0},${r0} 0 ${lg} 0 ${p(r0, A)}Z`, fill: c, class: "mark",
        "data-tip": `<b>${lab}</b><br>${v.toLocaleString()} (${(100 * v / tot).toFixed(1)}%)` }, s); a0 = a1; });
    txt(s, cx, cy + 2, o.center || tot.toLocaleString(), { "text-anchor": "middle", fill: COL.ink, "font-size": 18, "font-weight": 700 });
    txt(s, cx, cy + 17, o.centerSub || "total", { "text-anchor": "middle", "font-size": 10 });
    items.forEach(([lab, v, c], i) => { const y = cy - (items.length - 1) * 13 + i * 26;
      el("rect", { x: cx + R + 18, y: y - 9, width: 10, height: 10, rx: 2, fill: c }, s);
      txt(s, cx + R + 34, y, lab, { fill: COL.ink, "font-size": 11.5 });
      txt(s, cx + R + 34, y + 13, `${v.toLocaleString()} · ${(100 * v / tot).toFixed(1)}%`, { "font-size": 10.5 }); });
  }

  // ---------- scatter (single colour) with reference lines / quadrants
  function scatter(host, pts, o = {}) {
    const [s, W, H] = svgIn(host); const m = { t: 10, r: 12, b: 30, l: 36 };
    const [x0, x1] = o.x, [y0, y1] = o.y, pw = W - m.l - m.r, ph = H - m.t - m.b;
    const X = v => m.l + (v - x0) / (x1 - x0) * pw, Y = v => m.t + ph - (v - y0) / (y1 - y0) * ph;
    if (o.xRef != null && o.yRef != null) el("rect", { x: m.l, y: Y(o.yRef), width: X(o.xRef) - m.l, height: m.t + ph - Y(o.yRef), fill: "#fdeeee" }, s);
    for (let i = 0; i <= 5; i++) { const v = y0 + (y1 - y0) * i / 5; el("line", { x1: m.l, x2: W - m.r, y1: Y(v), y2: Y(v), stroke: COL.grid }, s); txt(s, m.l - 5, Y(v) + 4, v, { "text-anchor": "end", "font-size": 10 }); }
    for (let i = 0; i <= 6; i++) { const v = x0 + (x1 - x0) * i / 6; txt(s, X(v), m.t + ph + 14, v + "%", { "text-anchor": "middle", "font-size": 10 }); }
    txt(s, m.l + pw / 2, H - 2, o.xTitle || "", { "text-anchor": "middle", "font-size": 10.5, fill: COL.ink });
    txt(s, 10, m.t + ph / 2, o.yTitle || "", { "text-anchor": "middle", "font-size": 10.5, fill: COL.ink, transform: `rotate(-90 10 ${m.t + ph / 2})` });
    if (o.xRef != null) el("line", { x1: X(o.xRef), x2: X(o.xRef), y1: m.t, y2: m.t + ph, stroke: COL.ref, "stroke-dasharray": "4 3", "stroke-width": 1.5 }, s);
    if (o.yRef != null) el("line", { x1: m.l, x2: W - m.r, y1: Y(o.yRef), y2: Y(o.yRef), stroke: COL.ref, "stroke-dasharray": "4 3", "stroke-width": 1.5 }, s);
    if (o.zoneLabel) txt(s, m.l + 6, m.t + ph - 6, o.zoneLabel, { fill: COL.high, "font-size": 10.5, "font-weight": 600 });
    pts.forEach(p => el("circle", { cx: X(p[0]), cy: Y(p[1]), r: 4.5, fill: o.color || COL.s1, "fill-opacity": .62, stroke: "#fff", "stroke-width": 1, class: "mark",
      "data-tip": (o.tip ? o.tip(p) : `${p[0]}, ${p[1]}`) }, s));
  }

  // ---------- matrix heatmap (sequential blue, one hue light->dark)
  function heat(v, lo, hi) { const ramp = ["#e6f0fd", "#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac"];
    const t = Math.max(0, Math.min(.999, (v - lo) / (hi - lo))); return ramp[Math.floor(t * ramp.length)]; }

  function table(host, cols, rows) {
    host.innerHTML = `<div class="scroll"><table class="t"><thead><tr>${cols.map(c => `<th class="${c.num ? "num" : ""}">${c.h}</th>`).join("")}</tr></thead><tbody>${
      rows.map(r => `<tr>${cols.map(c => `<td class="${c.num ? "num" : ""}" ${c.style ? `style="${c.style(r)}"` : ""}>${c.f ? c.f(r) : r[c.k]}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
  }

  window.WF = { columns, bars, stack, line, donut, scatter, table, heat, COL, DEPT_COLOR,
    fmt: { pct: v => v.toFixed(1) + "%", gpa: v => v.toFixed(2), int: v => Math.round(v).toLocaleString() } };

  // shared navigation pane
  window.WF.nav = function (active) {
    const pages = [["index.html", "⌂", "Home"], ["p2_overview.html", "▦", "Executive Overview"], ["p3_department_course.html", "▤", "Department & Course"],
      ["p4_attendance_engagement.html", "◷", "Attendance & Engagement"], ["p5_at_risk.html", "⚠", "At-Risk Students"],
      ["p6_demographics.html", "◑", "Demographics & Admission"], ["p7_student360.html", "☺", "Student 360 (Drill-through)"]];
    document.querySelector(".nav").innerHTML = `<div class="brand">Student Success Analytics<small>B.Tech Batch 2024 · Sem I-I to II-II</small></div>` +
      pages.map(([h, i, n], k) => `<a href="${h}" class="${k === active ? "on" : ""}"><span class="ico">${i}</span>${n}</a>`).join("") +
      `<div class="foot">Wireframe · Data: synthetic, results up to II-II (Jun 2026)</div>`;
  };
})();

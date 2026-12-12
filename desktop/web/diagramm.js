// Liniendiagramm ohne Fremdbibliothek: Tagesbestpreise je Route ueber die Zeit.
// serien: [{name, farbe?, punkte: [{x: "YYYY-MM-DD", y: Zahl, info?: Text}]}]
// opt: {schwelle?: Zahl, hoehe?: px}
const FARBEN = ["#0b5fa5", "#d9480f", "#2b8a3e", "#862e9c", "#c2255c", "#0c8599", "#e67700", "#5c7cfa",
                "#495057", "#a61e4d", "#087f5b", "#364fc7"];

function linienDiagramm(el, serien, opt = {}) {
  const aus = new Set();
  const B = 900, H = opt.hoehe || 300, L = 58, R = 16, O = 14, U = 30;
  serien.forEach((s, i) => s.farbe = s.farbe || FARBEN[i % FARBEN.length]);

  function zeichne() {
    const sicht = serien.filter(s => !aus.has(s.name) && s.punkte.length);
    const tage = [...new Set(serien.flatMap(s => s.punkte.map(p => p.x)))].sort();
    if (!tage.length) { el.innerHTML = '<p class="leer">Noch keine Verlaufsdaten.</p>'; return; }
    const ys = sicht.flatMap(s => s.punkte.map(p => p.y)).concat(opt.schwelle != null ? [opt.schwelle] : []);
    let ymin = Math.min(...ys), ymax = Math.max(...ys);
    if (!isFinite(ymin)) { ymin = 0; ymax = 1; }
    const pad = Math.max(20, (ymax - ymin) * 0.12);
    ymin = Math.max(0, Math.floor((ymin - pad) / 50) * 50); ymax = Math.ceil((ymax + pad) / 50) * 50;
    const x = i => tage.length === 1 ? L + (B - L - R) / 2 : L + i * (B - L - R) / (tage.length - 1);
    const y = v => O + (H - O - U) * (1 - (v - ymin) / (ymax - ymin || 1));
    const ix = Object.fromEntries(tage.map((t, i) => [t, i]));
    let svg = `<svg viewBox="0 0 ${B} ${H}" role="img">`;
    const schritte = 5;
    for (let k = 0; k <= schritte; k++) {
      const v = ymin + (ymax - ymin) * k / schritte, yy = y(v);
      svg += `<line x1="${L}" x2="${B - R}" y1="${yy}" y2="${yy}" stroke="var(--linie)"/>` +
             `<text x="${L - 8}" y="${yy + 4}" text-anchor="end" font-size="11" fill="var(--mut)">${Math.round(v).toLocaleString("de-DE")} €</text>`;
    }
    const jede = Math.max(1, Math.ceil(tage.length / 10));
    tage.forEach((t, i) => {
      if (i % jede === 0 || i === tage.length - 1)
        svg += `<text x="${x(i)}" y="${H - 8}" text-anchor="middle" font-size="11" fill="var(--mut)">${t.slice(8, 10)}.${t.slice(5, 7)}.</text>`;
    });
    if (opt.schwelle != null) {
      const ys2 = y(opt.schwelle);
      svg += `<line x1="${L}" x2="${B - R}" y1="${ys2}" y2="${ys2}" stroke="var(--gut)" stroke-dasharray="6 4" stroke-width="1.5"/>` +
             `<text x="${B - R}" y="${ys2 - 5}" text-anchor="end" font-size="11" fill="var(--gut)">Schwelle ${opt.schwelle.toLocaleString("de-DE")} €</text>`;
    }
    sicht.forEach(s => {
      const pts = s.punkte.slice().sort((a, b) => a.x < b.x ? -1 : 1);
      svg += `<polyline fill="none" stroke="${s.farbe}" stroke-width="2.2" stroke-linejoin="round" points="${pts.map(p => x(ix[p.x]) + "," + y(p.y)).join(" ")}"/>`;
      pts.forEach(p => svg += `<circle cx="${x(ix[p.x])}" cy="${y(p.y)}" r="3" fill="${s.farbe}"/>`);
    });
    svg += `<line class="cursor" x1="0" x2="0" y1="${O}" y2="${H - U}" stroke="var(--mut)" stroke-dasharray="3 3" visibility="hidden"/>`;
    svg += `<rect x="${L}" y="${O}" width="${B - L - R}" height="${H - O - U}" fill="transparent" class="fang"/></svg>`;
    el.innerHTML = `<div class="diagramm">${svg}<div class="tip"></div></div>` +
      `<div class="legende">${serien.map(s => `<span data-n="${esc(s.name)}" class="${aus.has(s.name) ? "aus" : ""}"><i style="background:${s.farbe}"></i>${esc(s.name)}</span>`).join("")}</div>`;
    el.querySelectorAll(".legende span").forEach(sp => sp.onclick = () => {
      const n = sp.dataset.n; aus.has(n) ? aus.delete(n) : aus.add(n); zeichne();
    });
    const root = el.querySelector(".diagramm"), svgEl = root.querySelector("svg"), tip = root.querySelector(".tip"),
          cur = svgEl.querySelector(".cursor");
    svgEl.querySelector(".fang").addEventListener("mousemove", ev => {
      const r = svgEl.getBoundingClientRect(), mx = (ev.clientX - r.left) * B / r.width;
      let best = 0; tage.forEach((t, i) => { if (Math.abs(x(i) - mx) < Math.abs(x(best) - mx)) best = i; });
      const t = tage[best];
      const zeilen = sicht.map(s => [s, s.punkte.find(p => p.x === t)]).filter(z => z[1]).sort((a, b) => a[1].y - b[1].y);
      cur.setAttribute("x1", x(best)); cur.setAttribute("x2", x(best)); cur.setAttribute("visibility", "visible");
      tip.innerHTML = `<b>${t.slice(8, 10)}.${t.slice(5, 7)}.${t.slice(0, 4)}</b><br>` + (zeilen.map(([s, p]) =>
        `<span style="color:${s.farbe}">●</span> ${esc(s.name)}: <b>${eur(p.y)}</b>${p.info ? ' <span class="mut">' + esc(p.info) + "</span>" : ""}`).join("<br>") || "keine Werte");
      tip.style.display = "block";
      const px = x(best) * r.width / B;
      tip.style.left = Math.min(px + 12, r.width - tip.offsetWidth - 4) + "px";
      tip.style.top = "8px";
    });
    svgEl.querySelector(".fang").addEventListener("mouseleave", () => { tip.style.display = "none"; cur.setAttribute("visibility", "hidden"); });
  }
  zeichne();
}

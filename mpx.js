/* Exportador del Mapa de Procesos al formato GCEO-MP-001 (Excel).
   Usa la plantilla mapa_template.xlsx + ExcelJS; el organigrama se dibuja con formas (JSZip). */
(function (root) {
  const EMU = 9525; // 1 px = 9525 EMU
  const clone = o => JSON.parse(JSON.stringify(o || {}));
  const colN = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const colL = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const parseA = a => { const m = /^([A-Z]+)(\d+)$/.exec(a); return { c: colN(m[1]), r: +m[2] }; };
  const xml = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  function mergesOf(ws) { return Object.values(ws._merges || {}).map(m => { const a = m.model || m; return { t: a.top, l: a.left, b: a.bottom, r: a.right, addr: colL(a.left) + a.top + ':' + colL(a.right) + a.bottom }; }); }
  function unmergeIn(ws, r1, r2, c1, c2) { for (const m of mergesOf(ws)) if (m.t >= r1 && m.b <= r2 && m.l >= c1 && m.r <= c2) { try { ws.unMergeCells(m.addr); } catch (e) {} } }
  function snap(ws, r, c1, c2) { const o = {}; for (let c = c1; c <= c2; c++) o[c] = clone(ws.getCell(r, c).style); return o; }
  function applyRow(ws, r, st) { for (const c in st) ws.getCell(r, +c).style = clone(st[c]); }
  function clearCells(ws, r, c1, c2, keepStyle) { for (let c = c1; c <= c2; c++) { const cell = ws.getCell(r, c); cell.value = null; if (!keepStyle) cell.style = {}; } }
  function colW(ws, c1, c2) { let w = 0; for (let c = c1; c <= c2; c++) w += (ws.getColumn(c).width || 9); return w; }
  function lines(txt, w) { if (!txt) return 1; return String(txt).split('\n').reduce((n, p) => n + Math.max(1, Math.ceil(p.length / Math.max(4, w * 1.05))), 0); }
  function fitH(ws, r, parts, min) { let n = 1; for (const [t, c1, c2] of parts) n = Math.max(n, lines(t, colW(ws, c1, c2))); ws.getRow(r).height = Math.max(min || 15, n * 12.5 + 6); }
  const dateV = s => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ''); return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], 12)) : (s || null); };

  function spCode(acts) { // SP.x.y por actividad genérica dentro de cada subproceso
    const seen = {}; return acts.map(a => { const k = a.sp; seen[k] = seen[k] || []; let i = seen[k].indexOf(a.ag.trim().toLowerCase()); if (i < 0) { seen[k].push(a.ag.trim().toLowerCase()); i = seen[k].length - 1; } return 'SP.' + (k + 1) + '.' + (i + 1); });
  }

  function sortActs(acts) { // por subproceso y, dentro, por orden de aparición de la actividad genérica (orden estable)
    const first = {}; acts.forEach((a, i) => { const k = a.sp + '|' + String(a.ag || '').trim().toLowerCase(); if (!(k in first)) first[k] = i; });
    return acts.map((a, i) => ({ a, i })).sort((x, y) => (x.a.sp - y.a.sp) || (first[x.a.sp + '|' + String(x.a.ag || '').trim().toLowerCase()] - first[y.a.sp + '|' + String(y.a.ag || '').trim().toLowerCase()]) || (x.i - y.i)).map(o => o.a);
  }
  function fillMapa(ws, d) {
    const h = d.header || {};
    ws.getCell('AK2').value = h.area || null; ws.getCell('AK4').value = h.codigo || null; ws.getCell('AK6').value = h.version || null;
    ws.getCell('G14').value = h.centro || null; ws.getCell('Q14').value = h.gerencia || null; ws.getCell('AC14').value = h.superintendencia || null;
    ws.getCell('AM14').value = dateV(h.fecha); ws.getCell('G15').value = h.nombre || null; ws.getCell('AC15').value = h.dueno || null;
    ws.getCell('B18').value = h.objetivo || null;
    const mk = (d.macro && d.macro.sel) || []; ['G', 'M', 'S', 'Y', 'AE', 'AK', 'AR'].forEach((c, i) => ws.getCell(c + '11').value = !!mk[i]);
    ws.getCell('AR10').value = !!(d.macro && d.macro.todos);
    const E = d.entradas || [], S = d.salidas || [], SP = d.subprocesos || [];
    const stE = snap(ws, 24, 2, 11), stS = snap(ws, 24, 29, 44);
    const box = []; for (let i = 0; i < 2; i++) box.push(snap(ws, 24 + i, 13, 19));
    const nRows = Math.max(E.length, S.length, SP.length ? 3 * Math.ceil(SP.length / 2) - 1 : 0, 1);
    const R2 = Math.max(60, 23 + nRows);
    unmergeIn(ws, 24, R2, 2, 11); unmergeIn(ws, 24, R2, 29, 44); unmergeIn(ws, 24, R2, 13, 27);
    for (let r = 24; r <= R2; r++) {
      const i = r - 24;
      if (i < E.length) { applyRow(ws, r, stE); ws.getCell(r, 2).value = E[i].origen || null; ws.getCell(r, 6).value = 'E' + (i + 1); ws.getCell(r, 7).value = E[i].entrada || null; ws.mergeCells(r, 2, r, 5); ws.mergeCells(r, 7, r, 11); }
      else clearCells(ws, r, 2, 11);
      if (i < S.length) { applyRow(ws, r, stS); ws.getCell(r, 29).value = 'S' + (i + 1); ws.getCell(r, 30).value = S[i].salida || null; ws.getCell(r, 37).value = S[i].destino || null; ws.mergeCells(r, 30, r, 36); ws.mergeCells(r, 37, r, 44); }
      else clearCells(ws, r, 29, 44);
      clearCells(ws, r, 13, 27);
      const hh = Math.max(E[i] ? lines(E[i].entrada, colW(ws, 7, 11)) : 1, E[i] ? lines(E[i].origen, colW(ws, 2, 5)) : 1, S[i] ? lines(S[i].salida, colW(ws, 30, 36)) : 1, S[i] ? lines(S[i].destino, colW(ws, 37, 44)) : 1);
      const inBox = SP.length && i < 3 * Math.ceil(SP.length / 2) - 1, gap = inBox && i % 3 === 2;
      ws.getRow(r).height = (i < Math.max(E.length, S.length)) ? Math.max(30, hh * 12.5 + 8) : (inBox ? (gap ? 12 : 30) : 18);
    }
    SP.forEach((s, k) => {
      const r = 24 + 3 * Math.floor(k / 2), c = k % 2 ? 21 : 13;
      for (let i = 0; i < 2; i++) for (let j = 0; j < 7; j++) ws.getCell(r + i, c + j).style = clone(box[i][13 + j]);
      ws.getCell(r, c).value = s.nombre || null; ws.mergeCells(r, c, r + 1, c + 6);
      const need = lines(s.nombre, colW(ws, c, c + 6)) * 16 + 12; const cur = (ws.getRow(r).height || 15) + (ws.getRow(r + 1).height || 15);
      if (cur < need) ws.getRow(r + 1).height = (ws.getRow(r + 1).height || 15) + need - cur;
    });
    ws.getCell('L25').value = '►';
  }

  function fillActs(ws, d, acts) {
    const A = sortActs(acts);
    const codes = spCode(A), SP = d.subprocesos || [];
    const first = snap(ws, 10, 2, 14), other = snap(ws, 11, 2, 14);
    const CAP = 122; let extra = Math.max(0, A.length - CAP);
    if (extra) { ws.spliceRows(132, 0, ...Array.from({ length: extra }, () => [])); }
    const last = 131 + extra;
    let prev = -1;
    for (let r = 10; r <= last; r++) {
      const i = r - 10, a = A[i];
      if (a) {
        const isF = a.sp !== prev; prev = a.sp;
        applyRow(ws, r, isF ? first : other);
        ws.getCell(r, 2).value = isF ? 'SP' + (a.sp + 1) : null;
        ws.getCell(r, 3).value = isF ? ((SP[a.sp] && SP[a.sp].nombre) || null) : null;
        ws.getCell(r, 4).value = codes[i]; ws.getCell(r, 5).value = a.ag || null; ws.getCell(r, 6).value = a.esp || null; ws.getCell(r, 7).value = a.tarea || null;
        ws.getCell(r, 8).value = a.rnr || null; ws.getCell(r, 9).value = a.cargo || null; ws.getCell(r, 10).value = a.lugar || null;
        ['m', 'f', 'nb'].forEach((k, j) => { const v = a[k]; ws.getCell(r, 12 + j).value = (v === '' || v == null || isNaN(+v)) ? null : +v; });
        fitH(ws, r, [[a.tarea, 7, 7], [a.esp, 6, 6], [a.ag, 5, 5], [a.cargo, 9, 9], [a.lugar, 10, 10]], 28);
      } else { applyRow(ws, r, other); for (let c = 2; c <= 14; c++) if (c !== 11) ws.getCell(r, c).value = null; ws.getRow(r).height = 18; }
      ws.getCell(r, 11).value = { formula: `IF(COUNT(L${r}:N${r})=0,"",SUM(L${r}:N${r}))` };
    }
    const tr = last + 1;
    ['K', 'L', 'M', 'N'].forEach(c => ws.getCell(c + tr).value = { formula: `SUM(${c}10:${c}${last})` });
    { const dm = ws.dataValidations.model; let vH = null, vL = null;
      for (const k of Object.keys(dm)) { const m = /^([A-Z]+)(\d+)/.exec(k); if (!m || +m[2] < 10) continue;
        if (m[1] === 'H') { vH = vH || dm[k]; delete dm[k]; } else if (['L', 'M', 'N'].includes(m[1])) { vL = vL || dm[k]; delete dm[k]; } }
      if (vH) dm[`H10:H${last}`] = vH; if (vL) dm[`L10:N${last}`] = vL; }
    const T = d.traz || [];
    for (let i = 0; i < 3; i++) { const r = tr + 4 + i, t = T[i] || {}; ws.getCell('D' + r).value = t.nombre || '[Nombre]'; ws.getCell('G' + r).value = t.cargo || null; ws.getCell('H' + r).value = t.fecha || '[dd-mm-aaaa]'; }
  }

  function fillKpi(ws, d) {
    const K = d.kpis || [], st = snap(ws, 21, 2, 16), CAP = 11; const last = Math.max(21, 10 + K.length);
    unmergeIn(ws, 11, last, 2, 16);
    for (let r = 11; r <= last; r++) {
      const k = K[r - 11]; applyRow(ws, r, st); ws.mergeCells(r, 2, r, 5); ws.mergeCells(r, 6, r, 16);
      ws.getCell(r, 2).value = k ? (k.tipo || null) : null; ws.getCell(r, 6).value = k ? (k.indicador || null) : null;
      if (k) fitH(ws, r, [[k.indicador, 6, 16], [k.tipo, 2, 5]], 30); else ws.getRow(r).height = 22;
    }
  }

  function fillCasa(ws, d) {
    const c = d.casa || {}; (c.std || []).slice(0, 9).forEach((x, i) => { ws.getCell('B' + (10 + i)).value = x.origen || null; ws.getCell('F' + (10 + i)).value = x.entrada || null; });
    (c.te || []).slice(0, 2).forEach((x, i) => { ws.getCell('B' + (21 + i)).value = x.origen || null; ws.getCell('F' + (21 + i)).value = x.codigo || null; ws.getCell('G' + (21 + i)).value = x.entrada || null; });
    (c.ts || []).slice(0, 2).forEach((x, i) => { ws.getCell('AC' + (21 + i)).value = x.codigo || null; ws.getCell('AD' + (21 + i)).value = x.salida || null; ws.getCell('AK' + (21 + i)).value = x.destino || null; });
  }

  // ---------- Organigrama ----------
  function orgLayout(people) {
    const ids = new Set(people.map(p => p.id));
    const kids = {}; people.forEach(p => { const j = p.jefe && ids.has(p.jefe) && p.jefe !== p.id ? p.jefe : null; (kids[j || '__root'] = kids[j || '__root'] || []).push(p); });
    const W = 240, H = 70, GX = 25, GY = 50; const pos = {}; let maxX = 0, maxD = 0;
    const width = p => { const k = kids[p.id] || []; return k.length ? Math.max(W, k.reduce((s, c) => s + width(c), 0) + GX * (k.length - 1)) : W; };
    const place = (p, x, d, seen) => { if (seen.has(p.id)) return; seen.add(p.id); const w = width(p); pos[p.id] = { x: x + (w - W) / 2, y: d * (H + GY), w: W, h: H, d }; maxD = Math.max(maxD, d); maxX = Math.max(maxX, x + w);
      let cx = x; (kids[p.id] || []).forEach(c => { place(c, cx, d + 1, seen); cx += width(c) + GX; }); };
    let x = 0; const seen = new Set(); (kids.__root || []).forEach(r => { place(r, x, 0, seen); x += width(r) + GX * 2; });
    return { pos, kids, W, H, GY, w: maxX, h: (maxD + 1) * (H + GY) };
  }
  function orgShapes(people, ox, oy) {
    const L = orgLayout(people), out = []; let id = 200; const P = Object.fromEntries(people.map(p => [p.id, p]));
    const line = (x, y, cx, cy, inc) => out.push(`<xdr:absoluteAnchor><xdr:pos x="${Math.round(x * EMU)}" y="${Math.round(y * EMU)}"/><xdr:ext cx="${Math.round(cx * EMU)}" cy="${Math.round(cy * EMU)}"/><xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id++}" name="Conector ${id}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="${Math.round(x * EMU)}" y="${Math.round(y * EMU)}"/><a:ext cx="${Math.round(cx * EMU)}" cy="${Math.round(cy * EMU)}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="28575"><a:solidFill><a:srgbClr val="${inc ? 'C38700' : 'A6A6A6'}"/></a:solidFill>${inc ? '' : '<a:prstDash val="dash"/>'}</a:ln></xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:absoluteAnchor>`);
    for (const pid in L.kids) { if (pid === '__root') continue; const p = L.pos[pid]; if (!p) continue; const ks = L.kids[pid].filter(k => L.pos[k.id]); if (!ks.length) continue;
      const px = ox + p.x + p.w / 2, py = oy + p.y + p.h, my = py + L.GY / 2; const allInc = ks.every(k => P[k.id].incluido !== false);
      line(px, py, 0, L.GY / 2, true);
      const xs = ks.map(k => ox + L.pos[k.id].x + L.pos[k.id].w / 2); const x1 = Math.min(px, ...xs), x2 = Math.max(px, ...xs);
      if (x2 > x1) { const incX = ks.filter(k => P[k.id].incluido !== false).map(k => ox + L.pos[k.id].x + L.pos[k.id].w / 2);
        if (allInc) line(x1, my, x2 - x1, 0, true); else { ks.forEach((k, i) => { const kx = xs[i], a = Math.min(px, kx), b = Math.max(px, kx); if (b > a) line(a, my, b - a, 0, P[k.id].incluido !== false); }); } }
      ks.forEach((k, i) => line(xs[i], my, 0, L.GY / 2, P[k.id].incluido !== false));
    }
    people.forEach(p => { const q = L.pos[p.id]; if (!q) return; const inc = p.incluido !== false; const x = Math.round((ox + q.x) * EMU), y = Math.round((oy + q.y) * EMU), cx = Math.round(q.w * EMU), cy = Math.round(q.h * EMU);
      const fc = inc ? 'FFFFFF' : '595959';
      const run = (t, b, sz) => `<a:r><a:rPr lang="es-CL" sz="${sz}" b="${b ? 1 : 0}"><a:solidFill><a:srgbClr val="${fc}"/></a:solidFill><a:latin typeface="Calibri"/><a:cs typeface="Calibri"/></a:rPr><a:t>${xml(t)}</a:t></a:r>`;
      const paras = []; if (p.nombre) paras.push(`<a:p><a:pPr algn="ctr"/>${run(p.nombre, true, 1100)}</a:p>`);
      paras.push(`<a:p><a:pPr algn="ctr"/>${run(p.cargo || '', !p.nombre, p.nombre ? 1000 : 1100)}</a:p>`);
      if (!inc) paras.push(`<a:p><a:pPr algn="ctr"/>${run('No incluido en este mapa de procesos', false, 900)}</a:p>`);
      out.push(`<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${cx}" cy="${cy}"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id++}" name="Cargo ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${inc ? 'F4AA00' : 'D0D0D0'}"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="72000" tIns="36000" rIns="72000" bIns="36000" rtlCol="0" anchor="ctr"/><a:lstStyle/>${paras.join('')}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`); });
    return out.join('');
  }

  async function injectOrg(JSZip, buf, sheetName, people) {
    if (!people || !people.length) return buf;
    const z = await JSZip.loadAsync(buf);
    const wbx = await z.file('xl/workbook.xml').async('string');
    const esc = sheetName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const m = new RegExp(`<sheet [^>]*name="${xml(sheetName).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*r:id="(rId\\d+)"`).exec(wbx) || new RegExp(`<sheet [^>]*name="${esc}"[^>]*r:id="(rId\\d+)"`).exec(wbx);
    if (!m) return buf;
    const rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
    const t = new RegExp(`Id="${m[1]}"[^>]*Target="([^"]+)"`).exec(rels) || new RegExp(`Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(rels);
    const sheetPath = 'xl/' + t[1].replace(/^\/?xl\//, '');
    const srel = z.file(sheetPath.replace('worksheets/', 'worksheets/_rels/') + '.rels');
    if (!srel) return buf;
    const sr = await srel.async('string'); const dm = /Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(sr); if (!dm) return buf;
    const dp = 'xl/drawings/' + dm[1]; let dx = await z.file(dp).async('string');
    if (!/xmlns:a=/.test(dx)) dx = dx.replace('<xdr:wsDr ', '<xdr:wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ');
    dx = dx.replace('</xdr:wsDr>', orgShapes(people, 40, 110) + '</xdr:wsDr>');
    z.file(dp, dx);
    return await z.generateAsync({ type: root.Blob && !root.process ? 'blob' : 'nodebuffer', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  async function build(ExcelJS, JSZip, tpl, d) {
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(tpl);
    const g = n => wb.worksheets.find(w => w.name.trim() === n);
    const n = g('Notas y trazabilidad'); if (n) wb.removeWorksheet(n.id);
    fillMapa(g('Mapa Proceso'), d);
    fillActs(g('Actividades'), d, d.actividades || []);
    fillKpi(g('Plantilla KPIS Actividades'), d);
    fillCasa(g('Detalle Entradas Casa Matriz'), d);
    const og = g('Organigrama del Proceso'); og.getCell('A1').value = 'Organigrama del proceso ' + ((d.header && d.header.nombre) || '') + ' – División Ventanas';
    wb.creator = 'Mapa de Procesos DVEN'; wb.modified = new Date();
    const buf = await wb.xlsx.writeBuffer();
    return injectOrg(JSZip, buf, og.name, d.org || []);
  }

  const api = { build, orgLayout, spCode, sortActs };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.MPX = api;
})(typeof window !== 'undefined' ? window : globalThis);

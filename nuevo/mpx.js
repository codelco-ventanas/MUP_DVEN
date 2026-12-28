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
  function boxBorder(ws, r1, c1, r2, c2, b) { // borde exterior de un rango (respetando los lados interiores)
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      if (r !== r1 && r !== r2 && c !== c1 && c !== c2) continue;
      const cell = ws.getCell(r, c), cur = clone(cell.border);
      if (r === r1) cur.top = clone(b); if (r === r2) cur.bottom = clone(b); if (c === c1) cur.left = clone(b); if (c === c2) cur.right = clone(b);
      cell.border = cur;
    }
  }
  function headerBanner(ws) { // banner superior: bordes, título centrado y logo GRC centrado
    const b = { style: 'thin', color: { argb: 'FF8FB3C7' } };
    boxBorder(ws, 2, 2, 7, 11, b); boxBorder(ws, 2, 12, 7, 30, b); boxBorder(ws, 2, 2, 7, 44, b);
    const t = ws.getCell('L2'); t.alignment = { ...(t.alignment || {}), horizontal: 'center', vertical: 'middle', wrapText: true };
    const st = ws.getCell('L6'); st.alignment = { ...(st.alignment || {}), horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getCell('B2').value = null;
    const imgs = (ws._media || []).filter(m => m.type === 'image'); if (!imgs.length) return;
    const id = imgs[0].imageId; ws._media = ws._media.filter(m => m !== imgs[0]);
    let W = 0; for (let c = 2; c <= 11; c++) W += (ws.getColumn(c).width || 8.43) * 7;
    let H = 0; for (let r = 2; r <= 7; r++) H += (ws.getRow(r).height || 15) * 96 / 72;
    const ratio = 868 / 340; let h = H * 0.74, w = h * ratio; if (w > W * 0.9) { w = W * 0.9; h = w / ratio; }
    const ox = (W - w) / 2, oy = (H - h) / 2;
    let col = 1, rem = ox; while (col < 11 && rem > (ws.getColumn(col + 1).width || 8.43) * 7) { rem -= (ws.getColumn(col + 1).width || 8.43) * 7; col++; }
    let row = 1, remY = oy; while (row < 7 && remY > (ws.getRow(row + 1).height || 15) * 96 / 72) { remY -= (ws.getRow(row + 1).height || 15) * 96 / 72; row++; }
    ws.addImage(id, { tl: { nativeCol: col, nativeColOff: Math.round(rem * EMU), nativeRow: row, nativeRowOff: Math.round(remY * EMU) }, ext: { width: Math.round(w), height: Math.round(h) }, editAs: 'oneCell' });
  }
  function fillMapa(ws, d) {
    headerBanner(ws);
    const h = d.header || {};
    ws.getCell('AK2').value = h.area || null; ws.getCell('AK4').value = h.codigo || null; ws.getCell('AK6').value = h.version || null;
    ws.getCell('G14').value = h.centro || null; ws.getCell('Q14').value = h.gerencia || null; ws.getCell('AC14').value = h.superintendencia || null;
    ws.getCell('AM14').value = dateV(h.fecha); ws.getCell('G15').value = h.nombre || null; ws.getCell('AC15').value = h.dueno || null;
    ws.getCell('B18').value = h.objetivo || null;
    const mk = (d.macro && d.macro.sel) || []; ['G', 'M', 'S', 'Y', 'AE', 'AK', 'AR'].forEach((c, i) => ws.getCell(c + '11').value = !!mk[i]);
    ws.getCell('AR10').value = !!(d.macro && d.macro.todos);
    { const t9 = ws.getCell('B9'); if (typeof t9.value === 'string') t9.value = t9.value.replace(/^A\.\s+MACROPROCESO/, 'A.1  MACROPROCESO CADENA DE VALOR'); }
    if (d.macro && d.macro.habTxt) {
      ws.getRow(12).height = 46;
      try { ws.mergeCells('B12:K12'); } catch (e) {}
      try { ws.mergeCells('L12:AR12'); } catch (e) {}
      const lb = ws.getCell('B12'), vb = ws.getCell('L12'), b10 = ws.getCell('B10');
      lb.value = 'A.2  Macroproceso habilitador  ▸';
      lb.style = JSON.parse(JSON.stringify(b10.style || {}));
      lb.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true, indent: 1 };
      vb.value = d.macro.habTxt;
      vb.font = { name: 'Calibri', size: 9, color: { argb: 'FF13324F' } };
      vb.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true, indent: 1 };
      const bd = { style: 'thin', color: { argb: 'FFBFC9CE' } };
      vb.border = { top: bd, bottom: bd, left: bd, right: bd }; lb.border = { top: bd, bottom: bd, left: bd, right: bd };
    }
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

  function fillKpi(ws, d) { // 3 columnas: N° · Nombre · Indicador
    const K = (d.kpis || []).filter(k => k.nombre || k.indicador), last = Math.max(21, 10 + K.length);
    const hd = clone(ws.getCell('B10').style), num = clone(ws.getCell('B11').style), txt = clone(ws.getCell('F11').style);
    unmergeIn(ws, 10, last, 2, 16);
    for (let c = 2; c <= 16; c++) { ws.getCell(10, c).value = null; ws.getCell(10, c).style = clone(hd); }
    ws.getCell('B9').value = 'E.  INDICADORES DEL PROCESO  —  ¿Cómo se mide el desempeño del proceso?';
    ws.getCell('B10').value = 'N°'; ws.getCell('C10').value = 'Nombre del indicador'; ws.getCell('G10').value = 'Indicador (fórmula de cálculo y meta)';
    ws.mergeCells(10, 3, 10, 6); ws.mergeCells(10, 7, 10, 16);
    for (let r = 11; r <= last; r++) {
      const k = K[r - 11];
      for (let c = 2; c <= 16; c++) ws.getCell(r, c).value = null;
      ws.getCell(r, 2).style = clone(num); for (let c = 3; c <= 16; c++) ws.getCell(r, c).style = clone(txt);
      ws.getCell(r, 3).font = { ...(txt.font || {}), bold: true };
      ws.mergeCells(r, 3, r, 6); ws.mergeCells(r, 7, r, 16);
      ws.getCell(r, 2).value = k ? (r - 10) : null; ws.getCell(r, 3).value = k ? (k.nombre || null) : null; ws.getCell(r, 7).value = k ? (k.indicador || null) : null;
      if (k) fitH(ws, r, [[k.indicador, 7, 16], [k.nombre, 3, 6]], 30); else ws.getRow(r).height = 22;
    }
  }

  function fillCasa(ws) { // contenido corporativo fijo; se eliminan las «Salidas transversales»
    unmergeIn(ws, 20, 22, 29, 44); for (let r = 20; r <= 22; r++) clearCells(ws, r, 29, 44);
  }

  // ---------- Organigrama divisional (hojas apiladas, línea de sucesión destacada) ----------
  function orgLayout(people, o) {
    o = Object.assign({ W: 160, HP: 56, HL: 42, GX: 14, GY: 26, IND: 14, GS: 6 }, o || {});
    const ids = new Set(people.map(p => p.id)), kids = {};
    people.forEach(p => { const j = p.jefe && ids.has(p.jefe) && p.jefe !== p.id ? p.jefe : '__root'; (kids[j] = kids[j] || []).push(p); });
    const hOf = p => p.nombre ? o.HP : o.HL, K = p => kids[p.id] || [];
    const stacked = p => K(p).length && K(p).every(k => !K(k).length);
    const memo = {};
    const size = p => { if (memo[p.id]) return memo[p.id]; let r;
      if (!K(p).length) r = { w: o.W, h: hOf(p) };
      else if (stacked(p)) r = { w: o.W, h: hOf(p) + o.GY / 2 + K(p).reduce((t, k) => t + hOf(k) + o.GS, 0) };
      else { const ss = K(p).map(size); r = { w: Math.max(o.W, ss.reduce((t, x) => t + x.w, 0) + o.GX * (ss.length - 1)), h: hOf(p) + o.GY + Math.max(...ss.map(x => x.h)) }; }
      return memo[p.id] = r; };
    const pos = {}, edges = [];
    const place = (p, x, y) => { const w = size(p).w, px = x + (w - o.W) / 2, h = hOf(p); pos[p.id] = { x: px, y, w: o.W, h };
      const ks = K(p); if (!ks.length) return;
      if (stacked(p)) { let cy = y + h + o.GY / 2; const lx = px + o.IND / 2; let lastC = cy;
        ks.forEach(k => { const hk = hOf(k); pos[k.id] = { x: px + o.IND, y: cy, w: o.W - o.IND, h: hk }; const c = cy + hk / 2; lastC = c;
          edges.push({ x1: lx, y1: c, x2: px + o.IND, y2: c, hl: !!(p.hl && k.hl), a: p.id, b: k.id }); cy += hk + o.GS; });
        ks.forEach(k => { const q = pos[k.id], c = q.y + q.h / 2; edges.push({ x1: lx, y1: y + h, x2: lx, y2: c, hl: !!(p.hl && k.hl), a: p.id, b: k.id }); });
        return; }
      const by = y + h + o.GY / 2, cyk = y + h + o.GY; let cx = x; const pc = px + o.W / 2;
      ks.forEach(k => { const sw = size(k).w; place(k, cx, cyk); const q = pos[k.id], kc = q.x + q.w / 2, hl = !!(p.hl && k.hl);
        edges.push({ x1: pc, y1: y + h, x2: pc, y2: by, hl, a: p.id, b: k.id });
        edges.push({ x1: Math.min(pc, kc), y1: by, x2: Math.max(pc, kc), y2: by, hl, a: p.id, b: k.id });
        edges.push({ x1: kc, y1: by, x2: kc, y2: q.y, hl, a: p.id, b: k.id }); cx += sw + o.GX; }); };
    let x = 0; (kids.__root || []).forEach(r => { place(r, x, 0); x += size(r).w + o.GX * 2; });
    const W = Math.max(0, ...Object.values(pos).map(q => q.x + q.w)), H = Math.max(0, ...Object.values(pos).map(q => q.y + q.h));
    edges.sort((a, b) => (a.hl ? 1 : 0) - (b.hl ? 1 : 0));
    return { pos, edges, w: W, h: H, o };
  }
  function orgShapes(people, ox, oy) {
    const L = orgLayout(people), out = []; let id = 200; const E = v => Math.round(v * EMU);
    const line = (x, y, cx, cy, hl) => out.push(`<xdr:absoluteAnchor><xdr:pos x="${E(x)}" y="${E(y)}"/><xdr:ext cx="${E(cx)}" cy="${E(cy)}"/><xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id++}" name="Conector ${id}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="${E(x)}" y="${E(y)}"/><a:ext cx="${E(cx)}" cy="${E(cy)}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${hl ? 28575 : 12700}"><a:solidFill><a:srgbClr val="${hl ? 'C38700' : 'BFBFBF'}"/></a:solidFill></a:ln></xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:absoluteAnchor>`);
    const rect = (x, y, w, h, fill, lnc, txt, color, sz, bold) => out.push(`<xdr:absoluteAnchor><xdr:pos x="${E(x)}" y="${E(y)}"/><xdr:ext cx="${E(w)}" cy="${E(h)}"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id++}" name="Cargo ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${E(x)}" y="${E(y)}"/><a:ext cx="${E(w)}" cy="${E(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="${lnc}"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="36000" tIns="18000" rIns="36000" bIns="18000" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="es-CL" sz="${sz}" b="${bold ? 1 : 0}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="Calibri"/><a:cs typeface="Calibri"/></a:rPr><a:t>${xml(txt)}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`);
    L.edges.forEach(e => line(ox + e.x1, oy + e.y1, e.x2 - e.x1, e.y2 - e.y1, e.hl));
    people.forEach(p => { const q = L.pos[p.id]; if (!q) return; const hl = !!p.hl, x = ox + q.x, y = oy + q.y;
      const band = hl ? 'F4AA00' : 'BFBFBF', brd = hl ? 'C38700' : 'BFBFBF';
      if (p.nombre) { const bh = 22; rect(x, y, q.w, bh, band, brd, p.nombre, 'FFFFFF', 850, true); rect(x, y + bh, q.w, q.h - bh, 'FFFFFF', brd, p.cargo || '', hl ? '37424A' : '9A9A9A', 750, false); }
      else { rect(x, y, 6, q.h, band, brd, '', 'FFFFFF', 600, false); rect(x + 6, y, q.w - 6, q.h, 'FFFFFF', brd, p.cargo || '', hl ? '37424A' : '9A9A9A', 750, hl); } });
    return out.join('');
  }

  const FPB = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>';
  async function sheetPathOf(z, sheetName) {
    const wbx = await z.file('xl/workbook.xml').async('string');
    const m = [...wbx.matchAll(/<sheet [^>]*>/g)].map(x => x[0]).find(t => (/name="([^"]*)"/.exec(t) || [])[1] === xml(sheetName));
    if (!m) return null; const rid = /r:id="([^"]+)"/.exec(m)[1];
    const rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
    const t = [...rels.matchAll(/<Relationship [^>]*>/g)].map(x => x[0]).find(r => r.includes('Id="' + rid + '"'));
    return 'xl/' + /Target="([^"]+)"/.exec(t)[1].replace(/^\/?xl\//, '');
  }
  async function addCheckboxes(z, sheetName, cells) { // casillas de verificación nativas de Excel (como en el formato original)
    const sp = await sheetPathOf(z, sheetName); if (!sp) return;
    let sx = await z.file(sp).async('string'); let st = await z.file('xl/styles.xml').async('string');
    const cm = /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/.exec(st); if (!cm) return;
    const xfs = cm[2].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || []; const map = {}; let add = '';
    for (const a of cells) {
      const re = new RegExp('<c r="' + a + '"([^>]*?)(/?)>'); const m = re.exec(sx); if (!m) continue;
      const si = +((/ s="(\d+)"/.exec(m[1]) || [0, 0])[1]);
      if (!(si in map)) { let x = xfs[si] || '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
        const ext = '<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><xfpb:xfComplement i="0"/></ext></extLst>';
        x = x.replace(/<extLst>[\s\S]*?<\/extLst>/, ''); x = x.endsWith('/>') ? x.slice(0, -2) + '>' + ext + '</xf>' : x.replace('</xf>', ext + '</xf>');
        map[si] = xfs.length + Object.keys(map).length; add += x; }
      const attrs = / s="\d+"/.test(m[1]) ? m[1].replace(/ s="\d+"/, ' s="' + map[si] + '"') : m[1] + ' s="' + map[si] + '"';
      sx = sx.replace(m[0], '<c r="' + a + '"' + attrs + m[2] + '>');
    }
    if (!add) return;
    st = st.replace(cm[0], '<cellXfs count="' + (xfs.length + Object.keys(map).length) + '">' + cm[2] + add + '</cellXfs>');
    z.file('xl/styles.xml', st); z.file(sp, sx);
    z.file('xl/featurePropertyBag/featurePropertyBag.xml', FPB);
    let ct = await z.file('[Content_Types].xml').async('string');
    if (!ct.includes('featurePropertyBag')) ct = ct.replace('</Types>', '<Override PartName="/xl/featurePropertyBag/featurePropertyBag.xml" ContentType="application/vnd.ms-excel.featurepropertybag+xml"/></Types>');
    z.file('[Content_Types].xml', ct);
    let rl = await z.file('xl/_rels/workbook.xml.rels').async('string');
    if (!rl.includes('featurePropertyBag')) rl = rl.replace('</Relationships>', '<Relationship Id="rIdFpb1" Type="http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag" Target="featurePropertyBag/featurePropertyBag.xml"/></Relationships>');
    z.file('xl/_rels/workbook.xml.rels', rl);
  }
  async function post(JSZip, buf, mapaName, orgName, people) {
    const z = await JSZip.loadAsync(buf);
    await addCheckboxes(z, mapaName, ['G11', 'M11', 'S11', 'Y11', 'AE11', 'AK11', 'AR11', 'AR10']);
    if (people && people.length) await injectOrg(z, orgName, people);
    return await z.generateAsync({ type: root.Blob && !root.process ? 'blob' : 'nodebuffer', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  async function injectOrg(z, sheetName, people) {
    const sheetPath = await sheetPathOf(z, sheetName); if (!sheetPath) return;
    const srel = z.file(sheetPath.replace('worksheets/', 'worksheets/_rels/') + '.rels'); if (!srel) return;
    const sr = await srel.async('string'); const dm = /Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(sr); if (!dm) return;
    const dp = 'xl/drawings/' + dm[1]; let dx = await z.file(dp).async('string');
    if (!/xmlns:a=/.test(dx)) dx = dx.replace('<xdr:wsDr ', '<xdr:wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ');
    z.file(dp, dx.replace('</xdr:wsDr>', orgShapes(people, 40, 110) + '</xdr:wsDr>'));
  }

  async function build(ExcelJS, JSZip, tpl, d) {
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(tpl);
    const g = n => wb.worksheets.find(w => w.name.trim() === n);
    const n = g('Notas y trazabilidad'); if (n) wb.removeWorksheet(n.id);
    fillMapa(g('Mapa Proceso'), d);
    fillActs(g('Actividades'), d, d.actividades || []);
    fillKpi(g('Plantilla KPIS Actividades'), d);
    fillCasa(g('Detalle Entradas Casa Matriz'));
    const og = g('Organigrama del Proceso'); og.getCell('A1').value = 'Organigrama del proceso ' + ((d.header && d.header.nombre) || '') + ' – División Ventanas';
    wb.creator = 'Mapa de Procesos DVEN'; wb.modified = new Date();
    const buf = await wb.xlsx.writeBuffer();
    return post(JSZip, buf, g('Mapa Proceso').name, og.name, d.org || []);
  }

  const api = { build, orgLayout, spCode, sortActs };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.MPX = api;
})(typeof window !== 'undefined' ? window : globalThis);

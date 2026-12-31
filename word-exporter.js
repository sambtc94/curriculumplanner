/**
 * Builds scope, unit overview, program and mapping Word documents from the
 * current plan. The template supplies page settings, styles and headers;
 * planner callbacks supply the current data without copying it between views.
 */
class WordExporter {
  /**
   * @param {Object} options - Plan, library and presentation dependencies.
   * @param {function(): Object} options.getPlan - Read the current plan.
   * @param {function(): Uint8Array|null} options.getLogoBytes - Read the optional logo.
   * @param {function(): Promise<Uint8Array>} options.templateBytes - Load the Word template.
   * @param {Map<string, string>} options.IMG - Program image data by ID.
   * @param {string[]} options.PGF - Program teaching-row field names.
   * @param {function(): Object} options.W - Access the optional docx library.
   * @param {function(string): string} options.hex - Format a colour for Word.
   * @param {function(string): number} options.lum - Calculate colour brightness.
   * @param {function(string): number[]} options.famYears - Visible years for a course.
   * @param {function(number): Object[]} options.yTopics - A year's topics in order.
   * @param {function(string): number} options.nCols - Mapping-sheet column count.
   * @param {function(string, string): Object[]} options.rows - Mapping outcomes.
   * @param {function(Object): string} options.groupName - Outcome group label.
   * @param {function(string): string} options.stmt - Current outcome wording.
   * @param {function(): number[]} options.offs - Term start offsets.
   * @param {function(number, number): string} options.wkDate - Week date label.
   * @param {function(): number[]} options.visY - Visible year indexes.
   * @param {function(): Object[]} options.visEvents - Visible planner events.
   * @param {function(Object): string} options.evColour - Event colour.
   * @param {function(number): string} options.famOfY - Course ID for a year.
   * @param {function(string): string} options.famName - Course display name.
   * @param {function(number): Object[]} options.ypw - Pathways for a year.
   * @param {function(Object, string): string[]} options.tOut - Topic outcome codes.
   * @param {Object} options.WM - Working Mathematically outcome.
   * @param {Object} options.BY - Outcomes indexed by code.
   * @param {function(string): boolean} options.hasPW - Whether a course has pathways.
   * @param {function(string): string} options.pwName - Pathway display name.
   * @param {function(Object): Object} options.ovOf - Get or create an overview.
   * @param {function(Object): string} options.evalURL - Topic evaluation link.
   * @param {function(): Object[]} options.overData - Data for the overview section.
   * @param {function(number, number): string} options.span - Topic week-range label.
   * @param {Object} options.COURSES - Courses indexed by ID.
   * @param {function(): string[]} options.famsUsed - Visible course IDs.
   * @param {function(string): string[]} options.levels - Used pathway IDs.
   * @param {function(string, string): string} options.sheetTitle - Mapping title.
   */
  constructor(options) {
    const { getPlan, getLogoBytes, templateBytes, IMG, PGF, W, hex, lum,
      famYears, yTopics, nCols, rows, groupName, stmt, offs, wkDate, visY,
      visEvents, evColour, famOfY, famName, ypw, tOut, WM, BY, hasPW,
      pwName, ovOf, evalURL, overData, span, COURSES, famsUsed, levels,
      sheetTitle } = options;
      /* ---------- Word export (A3, matches the faculty mapping sheet) ---------- */
      const b64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
      /* logo cell for the A3 sheets: scaled to 143pt wide from the PNG's own size; blank when no logo.png was found */
      function logoPara(D) {
        if (!getLogoBytes()) return P(''); const v = new DataView(getLogoBytes().buffer, getLogoBytes().byteOffset), w = v.getUint32(16), hh = v.getUint32(20);
        return P(new D.ImageRun({ type: 'png', data: getLogoBytes(), transformation: { width: 143, height: Math.round(143 * hh / w) || 136 } }), { al: D.AlignmentType.CENTER })
      }
      /* ===== Word document palette: hex without '#', as Word wants it. The scope/unit/program layouts follow the faculty's own documents. ===== */
      const DOC = {
        navy: '041E42',   /* unit overview and program bands, evaluation box */
        slate: '44546A',  /* scope term tables: year/term/week label cells (the faculty scope uses this blue-grey, not the brand navy) */
        red: 'C60C30', blue: '0089C4', orange: 'FFA100',
        white: 'FFFFFF', black: '000000',
        muted: '595959',  /* small secondary text */
        band: 'D9D9D9',   /* mapping sheet group rows, overview table header */
        grey: 'E7E6E6',   /* scope unit-title row, alternate pathway rows */
        bandSC: 'D0CECE', /* program success-criterion band */
        tiers: ['C0EBFF', 'FBC6D0', 'FFECCC'], /* key terms tiers 1-3; outcome rows on the scope cycle through them */
        border: '808080', borderLight: 'A3A3A3',
        link: '0563C1'
      };
      const tint = (c, p) => { const n = parseInt(hex(c), 16), m = x => Math.round(x + (255 - x) * (1 - p)).toString(16).padStart(2, '0'); return m(n >> 16) + m((n >> 8) & 255) + m(n & 255) };
      /* text run / paragraph / cell helpers. sizes in points */
      const run = (t, o = {}) => new (W().TextRun)({ text: t, bold: o.b, size: Math.round((o.pt || 11) * 2), color: o.color, font: o.font || 'Arial' });
      const P = (kids, o = {}) => new (W().Paragraph)({ alignment: o.al, spacing: { before: o.before || 0, after: o.after || 0, line: 240, lineRule: W().LineRuleType.AUTO }, children: [].concat(kids).map(k => typeof k === 'string' ? run(k, o) : k) });
      function C(kids, o = {}) {
        const D = W(); return new D.TableCell({
          children: [].concat(kids).map(k => k instanceof D.Paragraph || k instanceof D.Table ? k : P(k ?? '', o)), columnSpan: o.span, rowSpan: o.rows, width: o.w ? { size: o.w, type: D.WidthType.DXA } : undefined,
          shading: o.fill ? { fill: hex(o.fill), type: D.ShadingType.CLEAR, color: 'auto' } : undefined, verticalAlign: o.v || D.VerticalAlign.CENTER, margins: o.m
        })
      }
      const BORD = () => { const D = W(), b = { style: D.BorderStyle.SINGLE, size: 4, color: DOC.black }; return { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b } };
      const PAGE = () => { const D = W(); return { size: { width: 16838, height: 23811, orientation: D.PageOrientation.LANDSCAPE }, margin: { top: 720, bottom: 720, left: 720, right: 720, header: 709, footer: 709 } } };
      const TW = 22371;
      /* mapping sheet: grid widths taken from the faculty sheet (1843 / 2503 / 1891 / topics) */
      function mappingTable(f, pw) {
        const D = W(), Y = famYears(f), YT = Y.map(i => yTopics(i)), n = nCols(f), R = rows(pw, f);
        const cw = Math.floor((TW - 1843 - 2503 - 1891) / n), grid = [1843, 2503, 1891, ...Array(n).fill(cw)];
        const AN = (t, o = {}) => run(t, { font: 'Arial Narrow', pt: 15, ...o });
        const trs = [];
        trs.push(new D.TableRow({
          tableHeader: true, height: { value: 440, rule: D.HeightRule.ATLEAST }, children: [
            C(logoPara(D), { span: 2, rows: 1 + Y.length, fill: DOC.white }),
            C('', { fill: DOC.white }), ...Array.from({ length: n }, (_, i) => C(P(AN(`Topic ${i + 1}`), { al: D.AlignmentType.CENTER }), { fill: DOC.white }))]
        }));
        Y.forEach((yi, j) => {
          const y = getPlan().years[yi]; trs.push(new D.TableRow({
            tableHeader: true, children: [
              C(P([AN(y.label + ' - '), run('●', { font: 'Arial Narrow', pt: 19, color: hex(y.color) })], { al: D.AlignmentType.RIGHT })),
              ...Array.from({ length: n }, (_, c) => YT[j][c] ? C(P(AN(YT[j][c].name, { color: lum(y.color) < 90 ? DOC.white : undefined }), { al: D.AlignmentType.CENTER }), { fill: y.color }) : C(''))]
          }))
        });
        let last = '';
        for (const o of R) {
          const g = groupName(o);
          if (g !== last) { trs.push(new D.TableRow({ cantSplit: true, height: { value: 737, rule: D.HeightRule.ATLEAST }, children: [C(P(run(g, { b: true, pt: o.shared ? 13 : 12 })), { span: 3, fill: DOC.band }), ...Array.from({ length: n }, () => C('', { fill: DOC.band }))] })); last = g }
          trs.push(new D.TableRow({
            cantSplit: true, height: { value: 737, rule: D.HeightRule.ATLEAST }, children: [
              C(P(run(o.code, { b: true, pt: 11 }))), C(P(run(stmt(o.code), { pt: 10, color: DOC.black })), { span: 2 }),
              ...Array.from({ length: n }, (_, c) => { const k = []; Y.forEach((yi, j) => { const t = YT[j][c]; if (t && (t.out[pw] || []).includes(o.code)) k.push(run((k.length ? '   ' : '') + '●', { font: 'Arial Narrow', pt: 26, color: hex(getPlan().years[yi].color) })) }); return C(P(k.length ? k : '', { al: D.AlignmentType.CENTER })) })]
          }))
        }
        return new D.Table({ width: { size: TW, type: D.WidthType.DXA }, columnWidths: grid, layout: D.TableLayoutType.FIXED, borders: BORD(), rows: trs })
      }
      function packLanes(items) { const lanes = []; for (const it of [...items].sort((a, b) => a.start - b.start)) { let l = lanes.find(L => L.every(x => x.start + x.len <= it.start || it.start + it.len <= x.start)); if (!l) lanes.push(l = []); l.push(it) } return lanes.length ? lanes : [[]] }
      function calendarKids() {
        const D = W(), o = offs(), maxW = Math.max(...getPlan().terms.map(t => +t.weeks || 0)), labW = 2400, wkW = Math.floor((TW - labW) / maxW);
        const AN = (t, o = {}) => run(t, { font: 'Arial Narrow', pt: 13, ...o });
        const kids = [P(run(`${getPlan().faculty} - SCOPE AND SEQUENCE${getPlan().yt ? ' ' + getPlan().yt : ''}`, { b: true, pt: 12 }), { after: 160 })];
        getPlan().terms.forEach((tm, ti) => {
          const Wk = +tm.weeks; if (!Wk) return; const off = o[ti], trs = [];
          trs.push(new D.TableRow({ tableHeader: true, height: { value: 440, rule: D.HeightRule.ATLEAST }, children: [C(P(run(`Term ${ti + 1}`, { b: true, pt: 12 })), { fill: DOC.band }), ...Array.from({ length: Wk }, (_, w) => C([P(AN(`Week ${w + 1}`, { b: true }), { al: D.AlignmentType.CENTER }), ...(tm.start ? [P(AN(wkDate(ti, w), { pt: 10 }), { al: D.AlignmentType.CENTER })] : [])], { fill: DOC.band }))] }));
          const lane = (label, items, fillOf, txtOf, colOf, small) => packLanes(items.filter(it => it.start < off + Wk && it.start + it.len > off)).forEach((L, li) => {
            const cells = [C(P(li ? '' : AN(label, { pt: small ? 11 : 15, color: small ? DOC.muted : undefined }), { al: D.AlignmentType.RIGHT }))]; let w = 0;
            for (const sg of L.map(it => ({ it, s: Math.max(it.start, off) - off, e: Math.min(it.start + it.len, off + Wk) - off })).sort((a, b) => a.s - b.s)) {
              while (w < sg.s) { cells.push(C('')); w++ }
              cells.push(C(P(AN((sg.it.start < off ? '↳ ' : '') + txtOf(sg.it), { color: colOf(sg.it) }), { al: D.AlignmentType.CENTER }), { span: sg.e - sg.s, fill: fillOf(sg.it) })); w = sg.e
            }
            while (w < Wk) { cells.push(C('')); w++ } trs.push(new D.TableRow({ cantSplit: true, height: { value: small ? 420 : 470, rule: D.HeightRule.ATLEAST }, children: cells }))
          });
          const evFill = e => { const c = evColour(e); return e.kind === 'assess' || e.y < 0 ? c : '#' + tint(c, .4) }, evCol = e => e.y < 0 || lum(evColour(e)) < 90 && e.kind === 'assess' ? DOC.white : DOC.black;
          visY().forEach(yi => { const y = getPlan().years[yi], T = yTopics(yi); lane(y.label, T, t => '#' + tint(y.color, T.indexOf(t) % 2 ? .55 : 1), t => t.name, () => lum(y.color) < 90 ? DOC.white : DOC.black) });
          lane('Assessments & events', visEvents(), evFill, e => `${e.name} (${e.y < 0 ? 'whole school' : getPlan().years[e.y]?.label || ''})`, evCol, true);
          kids.push(new D.Table({ width: { size: labW + wkW * Wk, type: D.WidthType.DXA }, columnWidths: [labW, ...Array(Wk).fill(wkW)], layout: D.TableLayoutType.FIXED, borders: BORD(), rows: trs }), P('', { after: 100 }))
        });
        return kids
      }
      /* Scope: one A3 table in the faculty template style (logo top-left, Arial Narrow headings, grey bands, coloured cells, black borders) */
      function scopeTable() {
        const D = W(), o = offs(), Y = visY(), maxW = Math.max(1, ...getPlan().terms.map(t => +t.weeks || 0)), labW = 3700, wkW = Math.floor((TW - labW) / maxW), grid = [labW, ...Array(maxW).fill(wkW)];
        const AN = (t, x = {}) => run(t, { font: 'Arial Narrow', pt: 15, ...x }), H = v => ({ value: v, rule: D.HeightRule.ATLEAST }), trs = [];
        trs.push(new D.TableRow({
          tableHeader: true, height: H(440), children: [
            C(logoPara(D), { fill: DOC.white }),
            ...Array.from({ length: maxW }, (_, w) => C(P(AN(`Week ${w + 1}`), { al: D.AlignmentType.CENTER }), { fill: DOC.white }))]
        }));
        getPlan().terms.forEach((tm, ti) => {
          const Wk = +tm.weeks || 0; if (!Wk) return; const off = o[ti];
          trs.push(new D.TableRow({
            cantSplit: true, height: H(560), children: [C(P([run(`Term ${ti + 1}`, { b: true, pt: 13 }), ...(tm.start ? [run(`   from Mon ${wkDate(ti, 0)}`, { pt: 10 })] : [])])),
            ...Array.from({ length: maxW }, (_, w) => C(P(w < Wk && tm.start ? AN(wkDate(ti, w), { pt: 12 }) : '', { al: D.AlignmentType.CENTER }), { fill: DOC.band }))]
          }));
          const lane = (label, items, fillOf, txtOf, colOf, pt = 15) => packLanes(items.filter(it => it.start < off + Wk && it.start + it.len > off)).forEach((L, li) => {
            const cells = [C(P(li ? '' : label, { al: D.AlignmentType.RIGHT }))]; let w = 0;
            for (const sg of L.map(it => ({ it, s: Math.max(it.start, off) - off, e: Math.min(it.start + it.len, off + Wk) - off })).sort((a, b) => a.s - b.s)) {
              while (w < sg.s) { cells.push(C('')); w++ }
              cells.push(C(P(AN((sg.it.start < off ? '↳ ' : '') + txtOf(sg.it), { color: colOf(sg.it), pt }), { al: D.AlignmentType.CENTER }), { span: sg.e - sg.s, fill: fillOf(sg.it) })); w = sg.e
            }
            while (w < maxW) { cells.push(C('', { fill: w >= Wk ? DOC.band : undefined })); w++ }
            trs.push(new D.TableRow({ cantSplit: true, height: H(pt < 15 ? 560 : 640), children: cells }))
          });
          Y.forEach(yi => { const y = getPlan().years[yi], T = yTopics(yi); lane([AN(y.label + ' - '), run('●', { font: 'Arial Narrow', pt: 19, color: hex(y.color) })], T, () => y.color, t => t.name, () => lum(y.color) < 90 ? DOC.white : DOC.black) });
          const evFill = e => { const c = evColour(e); return e.kind === 'assess' || e.y < 0 ? c : '#' + tint(c, .4) };
          lane([AN('Assessments & events')], visEvents(), evFill, e => `${e.name}${e.y < 0 ? '' : ` (${getPlan().years[e.y]?.label || ''})`}`, e => e.y < 0 || lum(evColour(e)) < 90 && e.kind === 'assess' ? DOC.white : DOC.black, 11)
        });
        return new D.Table({ width: { size: TW, type: D.WidthType.DXA }, columnWidths: grid, layout: D.TableLayoutType.FIXED, borders: BORD(), rows: trs })
      }
      function scopeOnlyDoc() {
        const D = W(), F = [...new Set(visY().map(famOfY))], mid = F.length === 1 ? famName(F[0]).toUpperCase() + ' ' : '';
        return new D.Document({
          creator: 'Curriculum Planner', title: `${getPlan().faculty} scope and sequence ${getPlan().yt}`, styles: { default: { document: { run: { font: 'Arial', size: 22 } } } },
          sections: [{ properties: { page: PAGE() }, children: [P(run(` ${getPlan().faculty} - ${mid}SCOPE AND SEQUENCE${getPlan().yt ? ' ' + getPlan().yt : ''}`, { b: true, pt: 12 }), { after: 160 }), scopeTable()] }]
        })
      }
      /* ===== Scope in the faculty template (A3, one year group per page) ===== */
      const X = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
      const xr = (t, o = {}) => `<w:r><w:rPr>${o.b ? '<w:b/><w:bCs/>' : ''}${o.i ? '<w:i/><w:iCs/>' : ''}${o.caps ? '<w:caps/>' : ''}${o.color ? `<w:color w:val="${o.color}"/>` : ''}${o.sz ? `<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>` : ''}</w:rPr><w:t xml:space="preserve">${X(t)}</w:t></w:r>`;
      const xp = (runs, jc = 'center') => `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr>${runs}</w:p>`;
      const xc = (w, body, o = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.span > 1 ? `<w:gridSpan w:val="${o.span}"/>` : ''}${o.vm === 'r' ? '<w:vMerge w:val="restart"/>' : o.vm ? '<w:vMerge/>' : ''}${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>${body || '<w:p/>'}</w:tc>`;
      const xtr = (cells, h) => `<w:tr><w:trPr><w:cantSplit/>${h ? `<w:trHeight w:val="${h}"/>` : ''}</w:trPr>${cells}</w:tr>`;
      /* outcome rows take the Key Terms tier colours in turn: blue, pink, peach */
      const TWX = 22713, LAB = [1423, 1048, 1435, 1466];
      /* which outcome rows a year group shows: one per ability level that has outcomes; identical levels share a row */
      function outcomeRowsFor(yi) {
        const f = famOfY(yi), T = yTopics(yi), strip = a => a.filter(c => c !== WM.code); const rows = [];
        for (const pw of ypw(yi).map(p => p.id)) {
          const lists = T.map(t => strip(tOut(t, pw))); if (!lists.some(l => l.length)) continue; const key = JSON.stringify(lists); const same = rows.find(r => r.key === key);
          if (same) same.labels.push(pwName(pw, f)); else rows.push({ key, labels: [pwName(pw, f)], pw, lists })
        }
        if (!rows.length) rows.push({ labels: [hasPW(f) ? 'Core' : 'Outcomes'], pw: 'core', lists: T.map(() => []) }); return rows
      }
      function termTable(yi, ti) {
        const Wk = +getPlan().terms[ti].weeks || 0, off = offs()[ti], y = getPlan().years[yi], T = yTopics(yi);
        const ww = Math.floor((TWX - 5372) / Wk), W = Array.from({ length: Wk }, (_, i) => i < Wk - 1 ? ww : TWX - 5372 - ww * (Wk - 1)), grid = [...LAB, ...W];
        const segs = (items, fill, body) => {
          const out = []; let w = 0; for (const sg of items.map(it => ({ it, s: Math.max(it.start, off) - off, e: Math.min(it.start + it.len, off + Wk) - off })).sort((a, b) => a.s - b.s)) {
            while (w < sg.s) { out.push(xc(W[w], '', { fill })); w++ } const wid = W.slice(sg.s, sg.e).reduce((a, b) => a + b, 0); out.push(xc(wid, body(sg.it, sg.it.start < off), { span: sg.e - sg.s, fill })); w = sg.e
          }
          while (w < Wk) { out.push(xc(W[w], '', { fill })); w++ } return out.join('')
        };
        const inTerm = a => a.filter(it => it.start < off + Wk && it.start + it.len > off);
        const tl = packLanes(inTerm(T)), ORows = outcomeRowsFor(yi), evL = packLanes(inTerm(getPlan().events.filter(e => e.y === yi || e.y < 0)));
        const yNum = (y.label.match(/\d+/) || [y.label])[0], big = (t) => xp(xr(t, { b: true, color: DOC.white, sz: t.length > 1 ? 72 : 96 }));
        let first = true; const lead = () => { const r = first ? xc(LAB[0], big(yNum), { vm: 'r', fill: DOC.slate }) + xc(LAB[1], big(String(ti + 1)), { vm: 'r', fill: DOC.slate }) : xc(LAB[0], '', { vm: 'c', fill: DOC.slate }) + xc(LAB[1], '', { vm: 'c', fill: DOC.slate }); first = false; return r };
        const label = (t, fill, o = {}) => xc(LAB[2] + LAB[3], o.body ?? xp(xr(t, { b: true, caps: true, color: o.color })), { span: 2, fill, vm: o.vm });
        const focusH = Math.max(900, 1984 - 300 * (ORows.length - 1));
        let rows = xtr(xc(LAB[0], xp(xr('Year', { b: true, caps: true, color: DOC.white })), { fill: DOC.slate }) + xc(LAB[1], xp(xr('Term', { b: true, caps: true, color: DOC.white })), { fill: DOC.slate }) + xc(LAB[2] + LAB[3], '', { span: 2, fill: DOC.slate }) + W.map((w, i) => xc(w, xp(xr(`Week ${i + 1}`, { b: true, color: DOC.white })), { fill: DOC.slate })).join(''));
        tl.forEach(L => {
          rows += xtr(lead() + label('Unit title', DOC.grey) + segs(L, DOC.grey, (t, cont) => xp(xr((cont ? '↳ ' : '') + t.name, { b: true }))));
          rows += xtr(lead() + label('Subtopic focus', DOC.white) + segs(L, DOC.white, t => (t.focus || '').split('\n').filter(x => x.trim()).map(x => xp(xr(x, { sz: 18 }))).join('') || '<w:p/>'), focusH);
          ORows.forEach((o, j) => {
            const OC = DOC.tiers[j % 3]; rows += xtr(lead() + xc(LAB[2], j ? '' : xp(xr('Outcomes', { b: true, caps: true, color: DOC.white })), { vm: ORows.length > 1 ? (j ? 'c' : 'r') : undefined, fill: DOC.slate }) + xc(LAB[3], xp(xr(o.labels.join(' / '), { b: true, caps: true, sz: 16 })), { fill: OC }) +
              segs(L, OC, t => { const codes = o.lists[T.indexOf(t)] || []; return xp(xr(codes.join(', '), { caps: true, sz: 16 })) }))
          })
        });
        evL.forEach((L, li) => { rows += xtr(lead() + label('Assessment & Events', DOC.white, { vm: evL.length > 1 ? (li ? 'c' : 'r') : undefined, body: li ? '<w:p/>' : undefined }) + segs(L, DOC.white, e => xp(xr(e.name + (e.y < 0 ? ' (whole school)' : ''), { b: e.kind === 'assess', i: e.kind !== 'assess' }))), 454) });
        return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${TWX}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${grid.map(g => `<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`
      }
      /* template.docx: page 1 holds {{SCOPE}} (the A3 scope pages, scope header) and page 2 holds {{UNIT}} (A4 unit overview and program pages, program header).
         Page settings and header files are read from the template itself, so it survives being edited and re-saved in Word, which renumbers
         relationship ids, renames parts and splits text into several runs. {{T1}} and {{T2}} in the headers become the document titles. */
      const fillPh = (xml, map) => WordTemplate.fillPlaceholders(xml, map);
      async function openTemplate() {
        if (!window.JSZip) throw new Error('zip library not loaded');
        return WordTemplate.open(await templateBytes(), window.JSZip)
      }
      const setDoc = (T, body, sect) => T.setDocument(body, sect);
      /* titles into every header part; parts the output doesn't show are harmless */
      const setTitles = (T, t1, t2) => T.setTitles(t1, t2);
      const withHeader = (sect, rid) => WordTemplate.withHeader(sect, rid);
      const addRels = (T, xml) => T.addRelationships(xml);
      const outBlob = T => T.toBlob();
      const docTitle = () => `${getPlan().school} ${titleCase(getPlan().faculty)}`.trim();
      const scopeTitles = () => [docTitle() + ' Scope', visY().map(i => getPlan().years[i].label).join(' – ') + (getPlan().yt ? ` (${getPlan().yt})` : '')];
      /* ===== Unit overview (A4 landscape), laid out like the faculty unit overview page ===== */
      function unitTable(t) {
        const y = getPlan().years[t.y], ov = ovOf(t), P = ypw(t.y), UG = [1696, 9756, 2291, 2291], UW = 16034;
        const codes = [...new Set(P.flatMap(p => (t.out[p.id] || [])))].filter(c => c !== WM.code && BY[c]);
        const tag = c => { const o = BY[c], w = P.filter(p => tOut(t, p.id).includes(c)).map(p => p.name), bits = []; if (o?.k === 'P') bits.push(o.tags.join(', ')); if (P.length > 1 && w.length < P.length) bits.push(w.join(' / ')); return bits.join(' · ') };
        const cellW = (w, body, o = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="${o.pct ? 'pct' : 'dxa'}"/>${o.span > 1 ? `<w:gridSpan w:val="${o.span}"/>` : ''}${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}${o.mar0 ? '<w:tcMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tcMar>' : ''}${o.vc ? '<w:vAlign w:val="center"/>' : ''}</w:tcPr>${body || '<w:p/>'}</w:tc>`;
        const P_ = (runs, jc) => `<w:p>${jc ? `<w:pPr><w:jc w:val="${jc}"/></w:pPr>` : ''}${runs}</w:p>`;
        const lab = (t, fill, o = {}) => cellW(o.w || UG[0], P_(xr(t, { b: true, color: o.ink || DOC.white }), o.jc || 'right'), { fill, vc: true, span: o.span });
        const tr = c => `<w:tr>${c}</w:tr>`, navy = () => tr(cellW(UW, '', { span: 4, fill: DOC.navy }));
        const tail = '<w:p><w:pPr><w:spacing w:after="0" w:line="120" w:lineRule="exact"/><w:rPr><w:sz w:val="4"/></w:rPr></w:pPr></w:p>';
        const ntbl = (style, grid, rows, extra = '') => `<w:tbl><w:tblPr><w:tblStyle w:val="${style}"/><w:tblW w:w="5000" w:type="pct"/>${extra}<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${grid.map(g => `<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
        /* outcomes */
        const OG = [2338, 10649, 1341];
        const orows = tr(cellW(816, '<w:p/>', { pct: 1 }) + cellW(3716, P_(xr('A student:')), { pct: 1 }) + cellW(468, '<w:p/>', { pct: 1 })) + codes.map((c, i) => tr(cellW(816, P_(xr(`${i + 1}.) `) + xr(c, { b: true })), { pct: 1 }) + cellW(3716, P_(xr(stmt(c))), { pct: 1 }) + cellW(468, P_(xr(tag(c), { sz: 16 })), { pct: 1 }))).join('');
        /* pathway descriptions: the group's pathways that have text (all of them if none do) */
        let PD = P.filter(p => (ov.desc[p.id] || '').trim()); if (!PD.length) PD = P;
        const prow = PD.map((p, i) => tr(lab(p.name, DOC.orange, { ink: DOC.black }) + cellW(UW - UG[0], (ov.desc[p.id] || '').split('\n').map(l => P_(xr(l, { sz: 18 }))).join('') || '<w:p/>', { span: 3, fill: i % 2 ? undefined : DOC.grey }))).join('');
        /* background knowledge, four across with bullets */
        const bg = ov.bg.split('\n').map(x => x.trim()).filter(Boolean), nR = Math.max(1, Math.ceil(bg.length / 4));
        const bul = x => `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr><w:ind w:left="306"/><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:pPr>${xr(x, { sz: 18 })}</w:p>`;
        const brows = Array.from({ length: nR }, (_, r) => tr([0, 1, 2, 3].map(k => cellW(1250, bg[r * 4 + k] ? bul(bg[r * 4 + k]) : '<w:p/>', { pct: 1 })).join(''))).join('');
        /* key terms */
        const KG = [978, UW - 978], krows = [['Tier 1:', ov.t1, DOC.tiers[0]], ['Tier 2:', ov.t2, DOC.tiers[1]], ['Tier 3:', ov.t3, DOC.tiers[2]]].map(([l, v, f]) => tr(cellW(KG[0], P_(xr(l, { b: true, sz: 18 }), 'right'), { fill: f, vc: true }) + cellW(KG[1], P_(xr(v || '', { sz: 18 })), { fill: f, vc: true }))).join('');
        const noB = '<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>';
        const rows = [
          tr(lab('Unit:', DOC.blue) + cellW(UG[1], P_(xr(t.name, { b: true })), { fill: DOC.grey, vc: true }) + lab('Year:', DOC.blue, { w: UG[2] }) + cellW(UG[3], P_(xr((y.label.match(/\d+/) || [y.label])[0])), { fill: DOC.grey, vc: true })),
          navy(),
          tr(lab('Outcomes:', DOC.red) + cellW(UW - UG[0], ntbl('CCOutcomes', OG, orows) + tail, { span: 3, mar0: true })),
          navy(),
          tr(lab('Pathway', DOC.orange, { ink: DOC.black, jc: 'center' }) + cellW(UW - UG[0], P_(xr('Description', { b: true })), { span: 3, fill: DOC.orange })),
          prow, navy(),
          tr(lab('Background Knowledge', DOC.blue, { w: UW, span: 4, jc: 'center' })),
          tr(cellW(UW, ntbl('CCBackgroundKnowledge', [3958, 3958, 3959, 3959], brows) + tail, { span: 4, mar0: true })),
          tr(lab('Key Terms', DOC.red, { w: UW, span: 4, jc: 'center' })),
          tr(cellW(UW, ntbl('TableGrid', KG, krows, noB).replace('<w:tblW w:w="5000" w:type="pct"/>', `<w:tblW w:w="${UW}" w:type="dxa"/>`) + tail, { span: 4, mar0: true }))].join('');
        return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${UW}" w:type="dxa"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${UG.map(g => `<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>${rows}</w:tbl><w:p/>`
      }
      /* ===== Program .docx: unit overview page, then the teaching table and evaluation, like the faculty program ===== */
      const PG_W = [1761, 2130, 10264, 1879];
      const imgDims = url => new Promise(ok => { const im = new Image(); im.onload = () => ok({ w: im.naturalWidth, h: im.naturalHeight }); im.onerror = () => ok({ w: 600, h: 400 }); im.src = url });
      function pgCellXml(w, text, pics, opt = {}) {
        const ps = String(text || '').split('\n').map(l => `<w:p><w:pPr><w:spacing w:after="40"/>${opt.jc ? `<w:jc w:val="${opt.jc}"/>` : ''}</w:pPr>${l ? `<w:r>${opt.rpr || ''}<w:t xml:space="preserve">${X(l)}</w:t></w:r>` : ''}</w:p>`);
        if (!(text || '').trim()) ps.length = 0;
        for (const p of pics || []) ps.push(`<w:p><w:pPr><w:spacing w:after="60"/></w:pPr><w:r>${p}</w:r></w:p>`);
        if (!ps.length) ps.push('<w:p/>');
        return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${opt.shd ? `<w:shd w:val="clear" w:color="auto" w:fill="${opt.shd}"/>` : ''}${opt.v ? '<w:vAlign w:val="center"/>' : ''}</w:tcPr>${ps.join('')}</w:tc>`
      }
      function pgWide(text, fill, white) { return `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${PG_W.reduce((a, b) => a + b)}" w:type="dxa"/><w:gridSpan w:val="4"/><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr><w:p><w:pPr><w:keepNext/><w:spacing w:after="40"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/>${white ? `<w:color w:val="${DOC.white}"/>` : ''}</w:rPr><w:t xml:space="preserve">${X(text)}</w:t></w:r></w:p></w:tc></w:tr>` }
      let DOCPR = 2000;
      async function progParts(t, tag = '') {
        const P = ypw(t.y), pr = t.prog || [], media = []; let n = 0; const evRid = 'rIdEval' + tag;
        const pic = async (id, colW) => {
          const url = IMG.get(id); if (!url) return null; const { w, h } = await imgDims(url), max = Math.min((colW - 220) * 635, 5 * 914400), k = Math.min(1, max / (w * 9525), (3.5 * 914400) / (h * 9525)), cx = Math.round(w * 9525 * k), cy = Math.round(h * 9525 * k);
          n++; const pid = ++DOCPR, rid = 'rIdPg' + tag + '_' + n, ext = /^data:image\/png/.test(url) ? 'png' : 'jpeg', name = 'pg' + tag + '_' + n + '.' + ext; media.push({ rid, name, b64: url.split(',')[1] });
          return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${pid}" name="Picture ${pid}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${pid}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`
        };
        const W = `<w:rPr><w:b/><w:bCs/><w:color w:val="${DOC.white}"/></w:rPr>`, hd = ['Sign off (Registration)', 'Teaching Content', 'Teaching Examples', 'Resources/ Extension Activities/ Adjustments'];
        let rows = `<w:tr><w:trPr><w:trHeight w:val="653"/><w:tblHeader/></w:trPr>${hd.map((x, i) => pgCellXml(PG_W[i], x, [], { shd: DOC.navy, jc: 'center', rpr: W, v: 1 })).join('')}</w:tr>`;
        const known = new Set(P.map(p => p.id)), groups = [...P.map(p => [p.name, pr.filter(b => b.pw === p.id)]), ['Other pathways', pr.filter(b => !known.has(b.pw))]].filter(g => g[1].length);
        for (const [name, blocks] of groups) {
          rows += pgWide(name, DOC.blue, true);
          for (const b of blocks) {
            rows += pgWide((b.sc || 'Success criterion') + (b.code ? ` (${b.code})` : ''), DOC.bandSC);
            for (const r of b.rows) {
              const cells = [pgCellXml(PG_W[0], '', [])];
              for (const [i, k] of PGF.entries()) { const pics = []; for (const id of r.im?.[k] || []) { const x = await pic(id, PG_W[i + 1]); if (x) pics.push(x) } cells.push(pgCellXml(PG_W[i + 1], r[k], pics)) }
              rows += `<w:tr>${cells.join('')}</w:tr>`
            }
          }
        }
        if (!groups.length) rows += `<w:tr>${PG_W.map(w => pgCellXml(w, '', [])).join('')}</w:tr>`;
        const teach = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${PG_W.reduce((a, b) => a + b)}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(e => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="${DOC.border}"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${PG_W.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
        const B = '<w:tcBorders>' + ['top', 'left', 'bottom', 'right'].map(e => `<w:${e} w:val="single" w:sz="8" w:space="0" w:color="${DOC.borderLight}"/>`).join('') + '</w:tcBorders>', TW = PG_W.reduce((a, b) => a + b);
        const evalT = `<w:tbl><w:tblPr><w:tblW w:w="${TW}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="${TW}"/></w:tblGrid>
 <w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${TW}" w:type="dxa"/>${B}<w:shd w:val="clear" w:color="auto" w:fill="${DOC.navy}"/></w:tcPr><w:p><w:pPr><w:keepNext/><w:spacing w:before="40" w:after="40"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/><w:color w:val="${DOC.white}"/></w:rPr><w:t>Evaluation</w:t></w:r></w:p></w:tc></w:tr>
 <w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="1357"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${TW}" w:type="dxa"/>${B}</w:tcPr><w:p><w:pPr><w:spacing w:before="60"/></w:pPr>${evalURL(t) ? `<w:hyperlink r:id="${evRid}" w:history="1"><w:r><w:rPr><w:color w:val="${DOC.link}"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">${X(getPlan().eval.text || 'Program evaluation')}</w:t></w:r></w:hyperlink>` : ''}</w:p><w:p/></w:tc></w:tr></w:tbl>`;
        const SW = [2600, 7434, 1200, 4800], lab = (w, x) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${B}<w:shd w:val="clear" w:color="auto" w:fill="${DOC.navy}"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/><w:color w:val="${DOC.white}"/></w:rPr><w:t>${x}</w:t></w:r></w:p></w:tc>`, blank = w => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${B}</w:tcPr><w:p/></w:tc>`;
        const sign = `<w:tbl><w:tblPr><w:tblW w:w="${TW}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>${SW.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${['Teacher sign off', 'Head Teacher sign off'].map(x => `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="680"/></w:trPr>${lab(SW[0], x)}${blank(SW[1])}${lab(SW[2], 'Date')}${blank(SW[3])}</w:tr>`).join('')}</w:tbl>`;
        const body = unitTable(t) + '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>' + teach + '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>' + evalT + '<w:p><w:pPr><w:keepNext/><w:spacing w:after="0"/></w:pPr></w:p>' + sign;
        return { body, media, evRid, evURL: evalURL(t) }
      }
      const partRels = parts => parts.map(p => p.media.map(m => `<Relationship Id="${m.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.name}"/>`).join('') + (p.evURL ? `<Relationship Id="${p.evRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${X(p.evURL)}" TargetMode="External"/>` : '')).join('');
      async function progBlob(t) {
        const T = await openTemplate(), p = await progParts(t);
        setDoc(T, p.body, T.unitSect); for (const m of p.media) T.zip.file('word/media/' + m.name, m.b64, { base64: true });
        await addRels(T, partRels([p])); await setTitles(T, docTitle(), 'Program – ' + t.name); return outBlob(T)
      }
      async function unitBlob(t) {
        const T = await openTemplate(); setDoc(T, unitTable(t), T.unitSect);
        await setTitles(T, docTitle(), 'Unit Overview' + (getPlan().yt ? ` (${getPlan().yt})` : '')); return outBlob(T)
      }
      const spacerP = '<w:p><w:pPr><w:spacing w:after="0" w:line="160" w:lineRule="exact"/><w:rPr><w:sz w:val="4"/></w:rPr></w:pPr></w:p>';
      function scopeBody() { const Y = visY(); return Y.map((yi, k) => getPlan().terms.map((t, ti) => +t.weeks ? termTable(yi, ti) : '').filter(Boolean).join(spacerP) + (k < Y.length - 1 ? '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>' : spacerP)).join('') }
      const titleCase = t => t.toLowerCase().replace(/(^|\s)\S/g, c => c.toUpperCase());
      /* ===== Pack: A3 scope first, then for each topic its unit overview and program (A4 landscape, own header) ===== */
      const packTopics = () => visY().flatMap(yi => getPlan().topics.filter(t => t.y === yi).sort((a, b) => a.start - b.start || a.name.localeCompare(b.name)));
      const sectP = sect => `<w:p><w:pPr><w:spacing w:after="0"/>${sect}</w:pPr></w:p>`;
      async function packBlob() {
        const T = await openTemplate(), topics = packTopics(), parts = []; for (const [k, t] of topics.entries()) parts.push(await progParts(t, 'k' + k));
        /* one copy of the program header per topic so each carries its own title */
        const hName = T.unitHeader || T.scopeHeader, hFile = hName && T.zip.file(hName), sectU = k => hFile ? withHeader(T.unitSect, 'rIdHP' + k) : T.unitSect;
        let body = scopeBody(), last = T.scopeSect;
        if (topics.length) { body += sectP(T.scopeSect); parts.forEach((p, k) => { body += p.body + (k < topics.length - 1 ? sectP(sectU(k)) : '') }); last = sectU(topics.length - 1) }
        setDoc(T, body, last);
        for (const p of parts) for (const m of p.media) T.zip.file('word/media/' + m.name, m.b64, { base64: true });
        let rels = partRels(parts);
        if (hFile && topics.length) {
          const hx = await hFile.async('string'), hr = T.zip.file(hName.replace(/^word\//, 'word/_rels/') + '.rels'), hrx = hr ? await hr.async('string') : null;
          topics.forEach((t, k) => { T.zip.file(`word/headerP${k}.xml`, fillPh(hx, { T1: X(docTitle()), T2: X('Program – ' + t.name) })); if (hrx) T.zip.file(`word/_rels/headerP${k}.xml.rels`, hrx) });
          rels += topics.map((t, k) => `<Relationship Id="rIdHP${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="headerP${k}.xml"/>`).join('');
          T.zip.file('[Content_Types].xml', (await T.zip.file('[Content_Types].xml').async('string')).replace('</Types>', topics.map((t, k) => `<Override PartName="/word/headerP${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join('') + '</Types>'))
        }
        await addRels(T, rels); await setTitles(T, ...scopeTitles());
        return { blob: await outBlob(T), n: topics.length }
      }
      async function scopeTemplateBlob() { const T = await openTemplate(); setDoc(T, scopeBody(), T.scopeSect); await setTitles(T, ...scopeTitles()); return outBlob(T) }
      function overviewKids() {
        const D = W(), kids = [P(run(`${getPlan().faculty} - TOPIC OVERVIEW${getPlan().yt ? ' ' + getPlan().yt : ''}`, { b: true, pt: 12 }), { after: 160 })];
        const list = cs => cs.length ? cs.map(c => P([run(c + '  ', { b: true, pt: 10 }), run(stmt(c), { pt: 10 })], { after: 60 })) : [P('')];
        const asCore = [P(run('As Core', { pt: 10, color: DOC.muted }))];
        overData().forEach(({ y, used, rows: r, ev }) => {
          const cw = Math.floor((TW - 4800) / used.length), cols = [3000, 1800, ...used.map(() => cw)];
          const head = ['Topic', 'When', ...used.map(p => p.name)];
          kids.push(P([run(y.label, { b: true, pt: 13 }), run('   ' + (COURSES[y.course]?.name || y.course), { pt: 11, color: DOC.muted })], { before: 200, after: 100 }));
          kids.push(new D.Table({
            width: { size: TW, type: D.WidthType.DXA }, columnWidths: cols, layout: D.TableLayoutType.FIXED, borders: BORD(), rows: [
              new D.TableRow({ tableHeader: true, height: { value: 440, rule: D.HeightRule.ATLEAST }, children: head.map(h => C(P(run(h, { b: true, pt: 11 })), { fill: DOC.band })) }),
              ...r.map(x => new D.TableRow({ cantSplit: true, children: [C(P(run(`${x.i + 1}. ${x.t.name}`, { font: 'Arial Narrow', pt: 14, color: lum(y.color) < 90 ? DOC.white : DOC.black })), { fill: y.color }), C([P(run(span(x.t.start, x.t.len), { pt: 10 })), P(run(`${x.t.len} weeks`, { pt: 9, color: DOC.muted }))]), ...used.map(p => C(x.by[p.id].length || p.id === 'core' || p.id === 'LS' ? list(x.by[p.id]) : asCore, { v: D.VerticalAlign.TOP }))] }))]
          }));
          if (ev.length) kids.push(P([run('Assessments and events: ', { b: true, pt: 10 }), run(ev.map(e => `${e.name} (${span(e.start, e.len)})`).join('   ·   '), { pt: 10 })], { before: 100 }))
        });
        return kids
      }
      function exportParts() {
        const parts = []; for (const f of famsUsed()) for (const pw of levels(f)) { if (pw !== 'core' && !getPlan().topics.some(t => famOfY(t.y) === f && tOut(t, pw).length)) continue; parts.push({ id: `m|${f}|${pw}`, label: `Mapping sheet – ${famName(f)}${hasPW(f) ? ' · ' + pwName(pw, f) : ''}`, f, pw }) }
        parts.push({ id: 'cal', label: 'Term calendar (all year groups)' }, { id: 'over', label: 'Topic overview' }); return parts
      }
      function scopeDoc(sel) {
        const D = W(), parts = exportParts().filter(p => !sel || sel.includes(p.id)), sections = [];
        /* paths identical to Core share one sheet */
        const sig = (f, pw) => getPlan().topics.filter(t => famOfY(t.y) === f).map(t => t.id + ':' + tOut(t, pw).join(',')).join('|');
        for (const p of parts) {
          if (p.f) {
            if (p.pw !== 'core') { if (sig(p.f, p.pw) === sig(p.f, 'core') && parts.some(q => q.f === p.f && q.pw === 'core')) continue }
            let tag = ''; if (hasPW(p.f)) { const same = p.pw === 'core' ? getPlan().pathways.map(x => x.id).filter(k => k !== 'core').filter(k => parts.some(q => q.id === `m|${p.f}|${k}`) && sig(p.f, k) === sig(p.f, 'core')) : []; tag = p.pw === 'core' ? (same.length ? ['CORE', ...same.map(k => pwName(k).toUpperCase())].join(' / ') : '') : pwName(p.pw).toUpperCase() }
            sections.push({ properties: { page: PAGE() }, children: [P(run(sheetTitle(p.f, tag), { b: true, pt: 12 }), { after: 160 }), mappingTable(p.f, p.pw)] })
          }
          else sections.push({ properties: { page: PAGE() }, children: p.id === 'cal' ? calendarKids() : overviewKids() })
        }
        return new D.Document({ creator: 'Curriculum Planner', title: `${getPlan().faculty} scope and sequence ${getPlan().yt}`, styles: { default: { document: { run: { font: 'Arial', size: 22 } } } }, sections })
      }

    /** Opens the current faculty template. @type {function(): Promise<WordTemplate>} */
    this.openTemplate = openTemplate;
    /** Replaces split or unsplit template placeholders. @type {function(string, Object): string} */
    this.fillPh = fillPh;
    /** Builds a unit overview table. @type {function(Object): string} */
    this.unitTable = unitTable;
    /** Builds the scope body XML. @type {function(): string} */
    this.scopeBody = scopeBody;
    /** Builds a scope document from the faculty template. @type {function(): Promise<Blob>} */
    this.scopeTemplateBlob = scopeTemplateBlob;
    /** Builds one unit overview document. @type {function(Object): Promise<Blob>} */
    this.unitBlob = unitBlob;
    /** Builds one teaching program document. @type {function(Object): Promise<Blob>} */
    this.progBlob = progBlob;
    /** Builds a scope and program pack. @type {function(): Promise<{blob: Blob, n: number}>} */
    this.packBlob = packBlob;
    /** Lists the selectable mapping and overview sections. @type {function(): Array<Object>} */
    this.exportParts = exportParts;
    /** Builds the selected mapping, calendar and overview sections. @type {function(Array<string>=): Object} */
    this.scopeDoc = scopeDoc;
    /** Formats a faculty title. @type {function(string): string} */
    this.titleCase = titleCase;
  }
}

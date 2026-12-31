/**
 * Manages the topic and assessment editor dialog, including its outcome and
 * unit-overview controls. Edits use the shared plan and are grouped into one
 * undo snapshot when the dialog is saved.
 */
class TopicEditor {
  /**
   * @param {Object} options - Planner state, outcome data and UI callbacks.
   * @param {function(): Object} options.getPlan - Read the current live plan.
   * @param {function(Object): void} options.replacePlan - Restore a plan on cancel.
   * @param {function(string, string): Object|undefined} options.find - Find the item to edit.
   * @param {function(string): HTMLElement} options.$ - Find a planner element by ID.
   * @param {function(): number[]} options.offs - Term start offsets.
   * @param {Object} options.KINDS - Available assessment and event kinds.
   * @param {function(*): string} options.esc - Escape text for HTML.
   * @param {Object[]} options.ALL - All outcomes, including imported outcomes.
   * @param {Object[]} options.SHARED - Outcomes shared by courses.
   * @param {string} options.SHARED_NAME - Label for the shared outcomes.
   * @param {Object[]} options.CLIST - Courses and their outcomes.
   * @param {Object} options.COURSES - Courses indexed by ID.
   * @param {Object} options.FA - Outcome focus-area names.
   * @param {string[]} options.GROUP_ORDER - Course filter order.
   * @param {Object} options.WM - Working Mathematically outcome.
   * @param {Object} options.BY - Outcomes indexed by code.
   * @param {function(number): string} options.famOfY - Course ID for a year group.
   * @param {function(number): Object[]} options.ypw - Pathways for a year group.
   * @param {function(string): string} options.stmt - Current outcome wording.
   * @param {function(string): string} options.famName - Course display name.
   * @param {function(Object, string): string[]} options.tOut - Topic outcome codes.
   * @param {function(Object): Object} options.ovOf - Get or create an overview.
   * @param {function(): Object} options.blankOut - Create empty outcome selections.
   * @param {function(Object): number} options.suggest - Suggest outcomes from a name.
   * @param {function(): void} options.save - Schedule persistence after an edit.
   * @param {function(): void} options.renderPlan - Refresh the planner view.
   * @param {Array<string>} options.hist - Shared undo snapshots.
   * @param {function(string): void} options.status - Show a status message.
   * @param {function(Object): Promise<Blob>} options.unitBlob - Build a unit overview.
   * @param {function(string, Blob): Promise<boolean>} options.saveFile - Save a Word file.
   * @param {function(Error): void} options.docErr - Report a Word-export error.
   * @param {function(): number} options.total - Number of weeks in the plan.
   * @param {function(): void} options.render - Refresh the active view.
   */
  constructor(options) {
    const { $, getPlan, replacePlan, find, offs, KINDS, esc, ALL, SHARED,
      SHARED_NAME, CLIST, famOfY, ypw, COURSES, stmt, FA, GROUP_ORDER,
      famName, tOut, WM, BY, ovOf, blankOut, suggest, save, renderPlan, hist,
      status, unitBlob, saveFile, docErr, total, render } = options;
      /* editor */
      let ED = null;
      function weekOpts(sel) { const o = offs(); return getPlan().terms.map((t, ti) => Array.from({ length: +t.weeks }, (_, w) => `<option value="${o[ti] + w}" ${o[ti] + w === sel ? 'selected' : ''}>Term ${ti + 1} Week ${w + 1}</option>`).join('')).join('') }
      let ETAB = 'd';
      /* editor text boxes grow with their text, up to about half the screen, then scroll */
      const grow = el => { if (!el || el.tagName !== 'TEXTAREA' || !el.offsetParent) return; el.style.height = 'auto'; el.style.height = Math.min(el.scrollHeight + 2, Math.round(innerHeight * 0.45)) + 'px' };
      const growAll = () => document.querySelectorAll('#edin textarea').forEach(grow);
      $('edin').addEventListener('input', e => grow(e.target)); addEventListener('resize', () => { if ($('ed').open) growAll() });
      function openEd(k, id, isNew, initialTab) {
        if (initialTab) ETAB = initialTab;
        const it = find(k, id); if (!it) return; OQ = ''; OF = 'mine'; if (isNew) ETAB = 'd'; ED = { k, id, isNew, before: JSON.stringify(getPlan()) }; let h;
        const top = t => `<div class="edtop"><h2>${t}</h2><div class="row">${k === 't' ? '<button id="e-dl">Download unit overview</button>' : ''}<button class="hot" id="e-del">Delete</button><button id="e-cancel">Cancel</button><button class="go" id="e-done">Save</button></div></div>`;
        if (k === 't') {
          h = top(isNew ? 'New topic' : 'Edit topic') + `<div class="etabs" role="tablist">${[['d', 'Details'], ['o', 'Outcomes'], ['u', 'Unit overview']].map(([v, l]) => `<button role="tab" data-et="${v}" aria-selected="${v === ETAB}">${l}</button>`).join('')}</div><div class="epan" data-p="d" ${ETAB === 'd' ? '' : 'hidden'}><div class="f3 topic-details">
  <div style="grid-column:1/-1"><label for="e-name">Topic name</label><input id="e-name" data-f="name" value="${esc(it.name)}" placeholder="e.g. Equations"></div>
  <div><label for="e-y">Year group</label><select id="e-y" data-f="y">${getPlan().years.map((y, i) => `<option value="${i}" ${i === it.y ? 'selected' : ''}>${esc(y.label)}</option>`).join('')}</select></div>
  <div class="topic-start"><label for="e-s">Starts</label><select id="e-s" data-f="start">${weekOpts(it.start)}</select></div>
  <div><label for="e-l">Weeks</label><input id="e-l" type="number" min="1" max="40" data-f="len" value="${it.len}"></div>
  <div style="grid-column:1/-1"><label for="e-focus">Subtopic focus <span class="note">(shown on the scope)</span></label><textarea id="e-focus" data-f="focus" style="min-height:70px" placeholder="e.g. Students will recognise prime numbers and compute square and cube roots…">${esc(it.focus || '')}</textarea></div></div>
  </div><div class="epan" data-p="o" ${ETAB === 'o' ? '' : 'hidden'}><div class="row" style="justify-content:space-between"><h3 style="margin:0;font-size:17px">Outcomes <span class="note" id="e-course"></span></h3><button id="e-sug">Suggest from name</button></div>
  <div id="e-out" style="margin-top:8px"></div></div>
  <div class="epan" data-p="u" ${ETAB === 'u' ? '' : 'hidden'} id="e-ov"></div>`
        }
        else {
          h = top(isNew ? 'New assessment or event' : 'Edit assessment or event') + `<div class="f3">
  <div style="grid-column:1/-1"><label for="e-name">Name</label><input id="e-name" data-f="name" value="${esc(it.name)}" placeholder="e.g. Assessment Task 2, Athletics carnival"></div>
  <div><label for="e-kind">Type</label><select id="e-kind" data-f="kind">${Object.entries(KINDS).map(([k, v]) => `<option value="${k}" ${k === it.kind ? 'selected' : ''}>${v.name}</option>`).join('')}</select></div>
  <div><label for="e-y">Year group</label><select id="e-y" data-f="y"><option value="-1" ${it.y < 0 ? 'selected' : ''}>Whole school (all year groups)</option>${getPlan().years.map((y, i) => `<option value="${i}" ${i === it.y ? 'selected' : ''}>${esc(y.label)}</option>`).join('')}</select></div>
  <div><label for="e-s">Week</label><select id="e-s" data-f="start">${weekOpts(it.start)}</select></div>
  <div><label for="e-l">Weeks</label><input id="e-l" type="number" min="1" max="40" data-f="len" value="${it.len}"></div></div>`
        }

        $('edin').innerHTML = h; if (k === 't') { outCols(it); ovPanel(it) }
        const d = $('ed'); try { d.showModal() } catch (x) { d.setAttribute('open', '') } setTimeout(growAll, 0); setTimeout(() => { if (k !== 't' || ETAB === 'd') $('e-name').focus(); else document.querySelector('.etabs [aria-selected=true]')?.focus() }, 30)
      }
      /* every outcome, grouped by stage/course; the topic's own course first */
      const impList = () => { const g = new Map(); for (const o of ALL) if (o.imp) { if (!g.has(o.faName)) g.set(o.faName, []); g.get(o.faName).push(o) } return [...g].map(([n, l]) => ({ key: 'imp:' + n, fam: 'IMP', name: n, list: l.sort((a, b) => a.code.localeCompare(b.code)) })) };
      /* groups shown in the editor: shared outcomes, each course from outcomes.json, then anything imported by older plans */
      const GROUPS = () => [...(SHARED.length ? [{ key: 'shared', fam: 'shared', name: SHARED_NAME, list: SHARED }] : []), ...CLIST.map(c => ({ key: c.id, fam: c.id, name: c.name, list: c.list, course: c })), ...impList()];
      /* does this group belong with the topic's course: shared outcomes, the course itself, or a pathway course offered inside it */
      const mine = (g, f) => g.fam === 'shared' || g.fam === f || !!(g.course && g.course.pathwayFor.includes(f));
      let OQ = '', OF = 'mine';
      function outCols(t) {
        const f = famOfY(t.y), PWs = ypw(t.y); $('e-course').textContent = '· ' + (COURSES[getPlan().years[t.y].course]?.name || getPlan().years[t.y].course);
        const ticked = c => PWs.some(p => (t.out[p.id] || []).includes(c));
        const q = OQ.trim().toLowerCase(), match = o => !q || (o.code + ' ' + stmt(o.code) + ' ' + (FA[o.fa] || o.faName || '')).toLowerCase().includes(q);
        let G = GROUPS().filter(g => OF === 'all' || OF === 'ticked' || (OF === 'mine' ? mine(g, f) : g.fam === OF));
        const own = g => !!(g.course && g.fam === f); G.sort((a, b) => own(b) - own(a) || mine(b, f) - mine(a, f));
        const sum = PWs.map(p => { const a = tOut(t, p.id).filter(c => c !== WM.code); return `<div><b>${esc(p.name)}</b><span class="cl">${a.length ? a.map(c => `<span class="cd">${c}</span>`).join('') : '<span class="note">none</span>'}</span></div>` }).join('');
        let body = ''; for (const { name, list } of G) {
          const L = list.filter(o => match(o) && (OF !== 'ticked' || ticked(o.code))); if (!L.length) continue;
          body += `<tr class="og"><td colspan="${PWs.length + 1}">${esc(name)}</td></tr>` + L.map(o => `<tr class="${ticked(o.code) ? 'on' : ''}"><td><b>${o.code}</b>${o.k === 'P' ? ` <span class="tag">${esc(o.tags.join(' '))}</span>` : ''}<span>${esc(stmt(o.code))}</span></td>${PWs.map(p => `<td class="ck1"><input type="checkbox" aria-label="${esc(o.code)} ${esc(p.name)}" data-pw="${p.id}" data-c="${o.code}" ${(t.out[p.id] || []).includes(o.code) ? 'checked' : ''}></td>`).join('')}</tr>`).join('')
        }
        $('e-out').innerHTML = `<div class="osum">${sum}</div>
  <div class="ofilt"><input id="e-q" type="search" placeholder="Search code, words or focus area, e.g. INT, fractions, probability" value="${esc(OQ)}"><select id="e-of" aria-label="Show">${[['mine', 'This course'], ['all', 'All stages and courses'], ['ticked', 'Ticked only'], ...GROUP_ORDER.map(g => [g, famName(g)]), ...(ALL.some(o => o.imp) ? [['IMP', 'Imported from older plans']] : [])].map(([v, l]) => `<option value="${esc(v)}" ${v === OF ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select><button id="e-copy" title="Tick every Core outcome in every other pathway">Copy Core to all pathways</button></div>
  <div class="otab"><table><thead><tr><th>Outcome</th>${PWs.map(p => `<th>${esc(p.name)}</th>`).join('')}</tr></thead><tbody>${body || `<tr><td colspan="${PWs.length + 1}" class="note">No outcomes match.</td></tr>`}</tbody></table></div>`;
        const qi = $('e-q'); if (document.activeElement?.id !== 'e-q' && OQ) qi.setSelectionRange(OQ.length, OQ.length)
      }
      /* unit overview: outcomes (from ticks), a description per pathway, background knowledge, key terms */
      const ovListInfo = {
        bg: { label: 'Background knowledge item', placeholder: 'e.g. Rounding numbers to a specified degree of accuracy', add: 'Add background item', delimiter: '\n', separator: '\n' },
        t1: { label: 'Tier 1 key term', placeholder: 'e.g. adjacent', add: 'Add key term', delimiter: ',', separator: ', ' },
        t2: { label: 'Tier 2 key term', placeholder: 'e.g. ratio', add: 'Add key term', delimiter: ',', separator: ', ' },
        t3: { label: 'Tier 3 key term', placeholder: 'e.g. hypotenuse', add: 'Add key term', delimiter: ',', separator: ', ' }
      };
      const ovListValues = (ov, key) => String(ov[key] || '').split(ovListInfo[key].delimiter).map(x => x.trim()).filter(Boolean);
      const ovItemSize = value => Math.max(12, Math.min(40, value.length + 2));
      const ovListItems = (key, values, startIndex = 0) => values.map((value, i) => {
        const index = startIndex + i;
        return `<div class="ovitem"><input data-ov-item="${key}" data-index="${index}" aria-label="${ovListInfo[key].label} ${index + 1}" value="${esc(value)}" size="${ovItemSize(value)}" placeholder="${ovListInfo[key].placeholder}"><button type="button" data-ov-remove="${key}" data-index="${index}" aria-label="Remove ${ovListInfo[key].label.toLowerCase()} ${index + 1}">&times;</button></div>`
      }).join('');
      const ovListEditor = (ov, key) => `<div class="ovlist-control"><div class="ovitems" data-ov-list="${key}">${ovListItems(key, ovListValues(ov, key))}</div><button type="button" class="mini ov-add" data-ov-add="${key}">+ ${ovListInfo[key].add}</button></div>`;
      const setOvListValues = (ov, key, values) => { ov[key] = values.map(x => x.trim()).filter(Boolean).join(ovListInfo[key].separator) };
      function ovPanel(t) {
        const ov = ovOf(t), P = ypw(t.y), codes = [...new Set(P.flatMap(p => (t.out[p.id] || [])))].filter(c => c !== WM.code && BY[c]);
        const tag = c => { const w = P.filter(p => tOut(t, p.id).includes(c)).map(p => p.name); return w.join(' / ') }, nesa = c => BY[c]?.k === 'P' ? BY[c].tags.join(', ') : '';
        $('e-ov').innerHTML = `<div class="ovh" style="background:var(--red)">Outcomes</div>
  <div class="ovout">${codes.length ? `<div class="orow oh"><span></span><span>A student:</span><span></span><span>Pathway</span></div>${codes.map((c, i) => `<div class="orow"><span class="n">${i + 1}.</span><b>${c}</b><span class="s">${esc(stmt(c))}${nesa(c) ? ` <em>(${esc(nesa(c))})</em>` : ''}</span><span class="pw">${esc(tag(c))}</span></div>`).join('')}` : '<p class="note" style="margin:0">No outcomes ticked yet: tick them on the Outcomes tab.</p>'}</div>
  <div class="ovh" style="background:var(--orange);color:var(--ink-on-colour)">Pathway descriptions</div>
  ${P.map((p, i) => `<div class="ovpw"><label for="ovd${i}">${esc(p.name)}</label><div><textarea id="ovd${i}" data-ov="desc" data-pid="${p.id}" placeholder="${i ? 'e.g. In addition to the above, students… or Same as above.' : 'e.g. Students demonstrate and explain…'}">${esc(ov.desc[p.id] || '')}</textarea>${i ? `<button class="mini" data-same="${p.id}">Same as above</button>` : ''}</div></div>`).join('')}
  <div class="ovh" style="background:var(--blue)">Background knowledge</div>
  <p class="note" style="margin:0 0 6px">One item per box; press Enter to add another. Background items print as dot points, four across.</p>
  ${ovListEditor(ov, 'bg')}
  <div class="ovh" style="background:var(--red)">Key terms</div>
  ${[['t1', 'Tier 1', 'Everyday words'], ['t2', 'Tier 2', 'General academic words'], ['t3', 'Tier 3', 'Subject-specific terms']].map(([k, l, description]) => `<div class="ovt" data-tier="${k}"><span class="ovtier-label"><b>${l}</b><span>${description}</span></span>${ovListEditor(ov, k)}</div>`).join('')}`
      }
      $('edin').addEventListener('input', e => {
        const t = e.target; if (!ED) return;
        if (t.dataset.ovItem) {
          t.size = ovItemSize(t.value);
          const key = t.dataset.ovItem, values = [...$('e-ov').querySelectorAll('[data-ov-item]')].filter(x => x.dataset.ovItem === key).map(x => x.value);
          setOvListValues(ovOf(find('t', ED.id)), key, values); save(); return
        }
        if (!t.dataset.ov) return; const it = find('t', ED.id), ov = ovOf(it); if (t.dataset.ov === 'desc') ov.desc[t.dataset.pid] = t.value; else ov[t.dataset.ov] = t.value; save()
      });
      $('edin').addEventListener('keydown', e => {
        const t = e.target; if (!ED || !t.dataset.ovItem || e.key !== 'Enter' || e.isComposing || e.keyCode === 229) return;
        e.preventDefault(); if (t.value.trim()) t.closest('.ovlist-control').querySelector('[data-ov-add]').click()
      });
      $('edin').addEventListener('click', e => {
        const b = e.target.closest('[data-et],[data-same],[data-ov-add],[data-ov-remove]'); if (!b || !ED) return;
        if (b.dataset.et) { ETAB = b.dataset.et; for (const x of document.querySelectorAll('.etabs button')) x.setAttribute('aria-selected', x.dataset.et === ETAB); for (const p of document.querySelectorAll('.epan')) p.hidden = p.dataset.p !== ETAB; if (ETAB === 'u') ovPanel(find('t', ED.id)); setTimeout(growAll, 0); return }
        if (b.dataset.ovAdd) {
          const key = b.dataset.ovAdd, list = $('e-ov').querySelector(`[data-ov-list="${key}"]`), i = list.querySelectorAll('[data-ov-item]').length;
          list.insertAdjacentHTML('beforeend', ovListItems(key, [''], i)); const fields = list.querySelectorAll('[data-ov-item]'); fields[fields.length - 1].focus(); return
        }
        if (b.dataset.ovRemove) {
          const key = b.dataset.ovRemove, list = $('e-ov').querySelector(`[data-ov-list="${key}"]`), values = [...list.querySelectorAll('[data-ov-item]')].map(x => x.value);
          values.splice(+b.dataset.index, 1); setOvListValues(ovOf(find('t', ED.id)), key, values); list.innerHTML = ovListItems(key, values); save();
          const fields = list.querySelectorAll('[data-ov-item]'); if (fields.length) fields[Math.min(+b.dataset.index, fields.length - 1)].focus(); else list.parentElement.querySelector('[data-ov-add]').focus(); return
        }
        const it = find('t', ED.id), ov = ovOf(it); ov.desc[b.dataset.same] = 'Same as above.'; save(); ovPanel(it); setTimeout(growAll, 0)
      });
      function outRefresh(t) { const st = $('e-out').querySelector('.otab')?.scrollTop || 0, had = document.activeElement?.id === 'e-q'; outCols(t); const o = $('e-out').querySelector('.otab'); if (o) o.scrollTop = st; if (had) { const q = $('e-q'); q.focus(); q.setSelectionRange(q.value.length, q.value.length) } }
      $('edin').addEventListener('input', e => { if (e.target.id === 'e-q') { OQ = e.target.value; outRefresh(find('t', ED.id)); return } });
      $('edin').addEventListener('input', e => {
        const t = e.target, f = t.dataset.f; if (!ED || !f || t.tagName === 'SELECT' && f === 'y') return; const it = find(ED.k, ED.id);
        if (f === 'name' || f === 'focus') it[f] = t.value; else if (f === 'len') it.len = Math.max(1, Math.min(total() - it.start, parseInt(t.value) || 1)); else if (f === 'kind') it.kind = t.value; else it[f] = +t.value;
        if (f === 'start') it.len = Math.min(it.len, total() - it.start); save(); renderPlan()
      });
      $('edin').addEventListener('change', e => {
        const t = e.target; if (!ED) return;
        if (t.dataset.f === 'y') { const it = find(ED.k, ED.id), was = ED.k === 't' ? famOfY(it.y) : null; it.y = +t.value; if (ED.k === 't' && famOfY(it.y) !== was) { it.out = blankOut(); suggest(it) } if (ED.k === 't') outCols(it); save(); renderPlan(); return }
        if (t.id === 'e-of') { OF = t.value; outRefresh(find('t', ED.id)); return }
        if (!t.dataset.pw) return; const it = find('t', ED.id), a = it.out[t.dataset.pw] || (it.out[t.dataset.pw] = []);
        if (t.checked) { if (!a.includes(t.dataset.c)) a.push(t.dataset.c) } else a.splice(a.indexOf(t.dataset.c), 1); save(); outRefresh(it); renderPlan()
      });
      $('edin').addEventListener('click', e => {
        const id = e.target.id; if (!ED) return; const it = find(ED.k, ED.id);
        if (id === 'e-dl') { if (!window.JSZip) { status('The Word builder is still loading'); return } unitBlob(it).then(b => saveFile(`Unit Overview ${it.name} ${getPlan().years[it.y].label}`.replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').trim() + '.docx', b)).catch(docErr); return }
        if (id === 'e-copy') { let n = 0; for (const p of ypw(it.y)) { if (p.id === 'core') continue; const a = it.out[p.id] || (it.out[p.id] = []); for (const c of it.out.core || []) if (!a.includes(c)) { a.push(c); n++ } } save(); outRefresh(it); status(`Copied ${n} ticks`); return }
        if (id === 'e-sug') { const n = suggest(it); save(); outRefresh(it); status(n ? `Added ${n} outcomes` : 'Nothing matched this name: tick outcomes by hand') }
        else if (id === 'e-del') { if (e.target.dataset.arm) { const arr = ED.k === 't' ? getPlan().topics : getPlan().events; if (!ED.isNew) { hist.push(ED.before); $('undo').disabled = false } arr.splice(arr.indexOf(it), 1); closeEd(true); status('Deleted. Undo brings it back.') } else { e.target.dataset.arm = 1; e.target.textContent = 'Tap again to delete' } }
        else if (id === 'e-cancel') { replacePlan(JSON.parse(ED.isNew ? hist.pop() : ED.before)); $('undo').disabled = !hist.length; closeEd(true) }
        else if (id === 'e-done') closeEd()
      });
      $('ed').addEventListener('cancel', e => { e.preventDefault(); closeEd() });
      function closeEd(skip) {
        if (!ED) return; const it = find(ED.k, ED.id);
        if (!skip && it) {
          if (ED.isNew && ED.k === 't' && !it.name.trim()) { getPlan().topics.splice(getPlan().topics.indexOf(it), 1); hist.pop(); $('undo').disabled = !hist.length }
          else if (ED.k === 't' && !Object.values(it.out).some(a => a.length)) suggest(it);
          if (!ED.isNew && JSON.stringify(getPlan()) !== ED.before) { hist.push(ED.before); $('undo').disabled = false }
        }
        ED = null; save(); const d = $('ed'); try { d.close() } catch (x) { d.removeAttribute('open') } render()
      }


    /** Opens the editor, optionally selecting a tab. @type {function(string, string, boolean=, string=): void} */
    this.open = openEd;
    /** Resizes a visible editor or program textarea. @type {function(HTMLElement): void} */
    this.grow = grow;
  }
}

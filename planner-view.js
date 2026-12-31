/**
 * Renders the term planner and handles its visibility, drag and keyboard UI.
 * The supplied callbacks connect the view to the current plan and editor.
 */
class PlannerView {
  /**
   * @param {Object} options - Planner data and interaction callbacks.
   * @param {HTMLElement} options.calendarElement - Container for term rows.
   * @param {HTMLElement} options.filtersElement - Year-group visibility controls.
   * @param {TermCalendar} options.calendar - Week and date calculations.
   * @param {function(): Object} options.getPlan - Returns the current plan.
   * @param {function(number): boolean} options.isVisible - Tests a year group's visibility.
   * @param {function(): number[]} options.visibleYears - Returns visible year indexes.
   * @param {function(number): Object[]} options.topicsForYear - Returns sorted topics.
   * @param {function(): Object[]} options.visibleEvents - Returns sorted visible events.
   * @param {function(Object, string): string[]} options.topicOutcomes - Returns outcome codes.
   * @param {string} options.sharedCode - Shared outcome omitted from block summaries.
   * @param {Object} options.kinds - Event-kind labels.
   * @param {function(Object): string} options.eventStyle - Returns an event's CSS.
   * @param {function(*): string} options.escape - Escapes text for HTML.
   * @param {function(string, string): Object} options.find - Finds a topic or event.
   * @param {function(number, number): void} options.addTopic - Adds a topic.
   * @param {function(string, number, number): void} options.addEvent - Adds an event.
   * @param {function(string, string): void} options.openEditor - Opens an item.
   * @param {function(number): string} options.courseForYear - Finds a year group's course.
   * @param {function(): Object} options.blankOutcomes - Creates empty outcome mappings.
   * @param {function(Object): void} options.suggest - Suggests outcomes for a topic.
   * @param {function(): void} options.snapshot - Records an undo snapshot.
   * @param {function(): void} options.save - Marks the plan changed.
   * @param {function(string): void} options.status - Shows a status message.
   */
  constructor(options) {
    this.options = options;
    this.drag = null;
    this.bindEvents();
  }

  /** Renders the current plan, including clipped blocks crossing term boundaries. @returns {void} */
  render() {
    const o = this.options, plan = o.getPlan(), esc = o.escape, calendar = o.calendar;
    o.filtersElement.innerHTML = '<span class="note" style="font-weight:600">Show:</span>' + plan.years.map((y, i) => `<button class="yf" data-yf="${i}" aria-pressed="${o.isVisible(i)}"><i style="background:${esc(y.color)}"></i>${esc(y.label)}</button>`).join('') + (plan.years.length > 1 ? '<button class="yf all" data-yf="all">Show all</button>' : '');
    const offsets = calendar.offsets(); let html = '';
    plan.terms.forEach((term, ti) => {
      const weeks = +term.weeks || 0; if (!weeks) return;
      html += `<div class="term"><h3>Term ${ti + 1}<span>${weeks} weeks${term.start ? ' · week 1 begins Mon ' + calendar.weekDate(ti, 0) : ''}</span></h3><div class="scroll"><div class="tg" style="--w:${weeks}"><div class="lab"></div><div class="wk">${Array.from({ length: weeks }, (_, w) => `<div><b>Wk ${w + 1}</b>${calendar.weekDate(ti, w)}</div>`).join('')}</div>`;
      const background = `<div class="bgc">${'<div></div>'.repeat(weeks)}</div>`;
      o.visibleYears().forEach(yi => {
        const year = plan.years[yi];
        html += `<div class="lab"><i style="background:${esc(year.color)}"></i>${esc(year.label)}</div><div class="lane" data-k="t" data-y="${yi}" data-term="${ti}">${background}${this.segments(o.topicsForYear(yi), offsets[ti], weeks, 't')}</div>`
      });
      html += `<div class="lab" style="font-size:12px">Assessments &amp; events</div><div class="lane evl" data-k="e" data-y="-1" data-term="${ti}">${background}${this.segments(o.visibleEvents(), offsets[ti], weeks, 'e')}</div>`;
      html += '</div></div></div>'
    });
    o.calendarElement.innerHTML = html;
  }

  /**
   * Finds overlapping items in the same year-group lane.
   * @param {Object[]} items - Topics with start, len and id fields.
   * @returns {Set<string>} IDs belonging to an overlap.
   */
  clashes(items) {
    const bad = new Set();
    for (let i = 0; i < items.length; i++) for (let j = i + 1; j < items.length; j++) {
      const a = items[i], b = items[j];
      if (a.start < b.start + b.len && b.start < a.start + a.len) { bad.add(a.id); bad.add(b.id) }
    }
    return bad;
  }

  /**
   * Builds block markup for the portion of each item in one term.
   * @param {Object[]} items - Topics or events.
   * @param {number} offset - First plan week in the term.
   * @param {number} weeks - Number of weeks in the term.
   * @param {string} kind - "t" for topics or "e" for events.
   * @returns {string} Escaped HTML for the term's blocks.
   */
  segments(items, offset, weeks, kind) {
    const o = this.options, plan = o.getPlan(), esc = o.escape, bad = kind === 't' ? this.clashes(items) : new Set();
    return items.map(it => {
      const start = Math.max(it.start, offset), end = Math.min(it.start + it.len, offset + weeks); if (end <= start) return '';
      const first = it.start >= offset, last = it.start + it.len <= offset + weeks; let style, cls = 'blk', sub;
      if (kind === 't') {
        const year = plan.years[it.y], index = o.topicsForYear(it.y).indexOf(it);
        style = `background:color-mix(in srgb,${year.color} ${index % 2 ? 60 : 100}%,#fff)`;
        sub = `${it.len} wk · ${o.topicOutcomes(it, 'core').filter(c => c !== o.sharedCode).join(', ') || 'no outcomes yet'}`;
        cls += bad.has(it.id) ? ' clash' : '';
      } else {
        style = o.eventStyle(it); cls += ' ev';
        sub = (it.y < 0 ? 'Whole school' : plan.years[it.y]?.label || '') + (it.kind === 'assess' ? '' : ' · ' + (o.kinds[it.kind]?.name.split(' ')[0] || ''));
      }
      if (!first) cls += ' cont'; if (!last) cls += ' more';
      return `<div class="${cls}" style="grid-column:${start - offset + 1}/span ${end - start};${style}" data-id="${it.id}" data-k="${kind}" tabindex="0" role="button" aria-label="${esc(it.name)}, ${o.calendar.span(it.start, it.len)}">${first ? '' : '↳ '}${esc(it.name) || '<em>untitled</em>'}<small>${esc(sub)}</small>${last ? '<span class="rz" data-rz="1"></span>' : ''}</div>`
    }).join('');
  }

  /** Registers planner interaction handlers once. @returns {void} */
  bindEvents() {
    const o = this.options;
    o.filtersElement.addEventListener('click', e => {
      const button = e.target.closest('[data-yf]'); if (!button) return;
      const plan = o.getPlan(), key = button.dataset.yf;
      if (key === 'all') plan.years.forEach(y => delete y.hidden);
      else { const year = plan.years[+key]; year.hidden = !year.hidden; if (!year.hidden) delete year.hidden }
      o.save(); this.render()
    });
    o.calendarElement.addEventListener('pointerdown', e => {
      if (e.button) return; const block = e.target.closest('.blk'), lane = e.target.closest('.lane'); if (!lane) return;
      const week = this.weekAt(lane, e.clientX);
      if (!block) { this.drag = { tap: 'empty', lane, g: week, x: e.clientX, y: e.clientY }; return }
      const it = o.find(block.dataset.k, block.dataset.id);
      this.drag = { it, k: block.dataset.k, mode: e.target.dataset.rz ? 'rz' : 'mv', grab: week - it.start, x: e.clientX, y: e.clientY, moved: false }; e.preventDefault()
    });
    window.addEventListener('pointermove', e => {
      const drag = this.drag; if (!drag || drag.tap) return;
      if (!drag.moved && Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < 5) return;
      if (!drag.moved) { drag.moved = true; for (const el of document.querySelectorAll(`.blk[data-id="${drag.it.id}"]`)) el.classList.add('drag') }
      const el = document.elementFromPoint(e.clientX, e.clientY), lane = el && el.closest('.lane');
      if (!lane || lane.dataset.k !== drag.k) return;
      const week = this.weekAt(lane, e.clientX), total = o.calendar.total();
      if (drag.mode === 'rz') { drag.ns = drag.it.start; drag.nl = Math.max(1, Math.min(total - drag.it.start, week - drag.it.start + 1)); drag.ny = drag.it.y }
      else { drag.nl = drag.it.len; drag.ns = Math.max(0, Math.min(total - drag.nl, week - drag.grab)); drag.ny = drag.k === 't' ? +lane.dataset.y : drag.it.y }
      this.renderGhost()
    });
    window.addEventListener('pointerup', e => {
      if (!this.drag) return; const drag = this.drag; this.drag = null;
      if (drag.tap) {
        if (Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < 6) {
          const yi = +drag.lane.dataset.y;
          drag.lane.dataset.k === 't' ? o.addTopic(yi, drag.g) : o.addEvent('assess', drag.g, o.visibleYears()[0] ?? -1)
        }
        return
      }
      if (!drag.moved) { o.openEditor(drag.k, drag.it.id); return }
      document.querySelectorAll('.ghost').forEach(x => x.remove());
      if (drag.ns === undefined) { this.render(); return }
      o.snapshot(); drag.it.start = drag.ns; drag.it.len = drag.nl;
      if (drag.k === 't' && drag.it.y !== drag.ny) {
        const was = o.courseForYear(drag.it.y); drag.it.y = drag.ny;
        if (o.courseForYear(drag.ny) !== was) { drag.it.out = o.blankOutcomes(); o.suggest(drag.it) }
      }
      o.save(); this.render(); o.status(`${drag.it.name || 'Item'}: ${o.calendar.span(drag.it.start, drag.it.len)}`)
    });
    window.addEventListener('pointercancel', () => { if (this.drag) { this.drag = null; this.render() } });
    o.calendarElement.addEventListener('keydown', e => {
      const block = e.target.closest('.blk'); if (!block) return; const it = o.find(block.dataset.k, block.dataset.id);
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); o.openEditor(block.dataset.k, it.id); return }
      const dx = { ArrowLeft: -1, ArrowRight: 1 }[e.key]; if (!dx) return; e.preventDefault(); o.snapshot();
      if (e.shiftKey) it.len = Math.max(1, Math.min(o.calendar.total() - it.start, it.len + dx));
      else it.start = Math.max(0, Math.min(o.calendar.total() - it.len, it.start + dx));
      o.save(); this.render(); document.querySelector(`.blk[data-id="${it.id}"]`)?.focus(); o.status(`${it.name}: ${o.calendar.span(it.start, it.len)}`)
    });
  }

  /**
   * Finds the plan week under a pointer in a term lane.
   * @param {HTMLElement} lane - Term lane.
   * @param {number} x - Pointer's horizontal viewport coordinate.
   * @returns {number} Zero-based plan week.
   */
  weekAt(lane, x) {
    const rect = lane.getBoundingClientRect(), weeks = +this.options.getPlan().terms[lane.dataset.term].weeks;
    const week = Math.max(0, Math.min(weeks - 1, Math.floor((x - rect.left) / (rect.width || 1) * weeks)));
    return this.options.calendar.offsets()[lane.dataset.term] + week;
  }

  /** Draws the drag preview across affected term lanes. @returns {void} */
  renderGhost() {
    document.querySelectorAll('.ghost').forEach(x => x.remove());
    const drag = this.drag, offsets = this.options.calendar.offsets();
    this.options.getPlan().terms.forEach((term, ti) => {
      const weeks = +term.weeks, start = Math.max(drag.ns, offsets[ti]), end = Math.min(drag.ns + drag.nl, offsets[ti] + weeks); if (end <= start) return;
      const lane = document.querySelector(`.lane[data-k="${drag.k}"][data-term="${ti}"][data-y="${drag.k === 't' ? drag.ny : -1}"]`); if (!lane) return;
      const ghost = document.createElement('div'); ghost.className = 'ghost'; ghost.style.gridColumn = `${start - offsets[ti] + 1}/span ${end - start}`; ghost.style.gridRow = '1'; lane.appendChild(ghost)
    });
  }
}

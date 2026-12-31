/**
 * Owns the current plan, compact browser autosave and undo snapshots.
 */
class PlanStore {
  /**
   * @param {string} key - Browser storage key.
   * @param {string[]} programFields - Teaching-row fields retained when compacting.
   * @param {function(): Storage} getStorage - Supplies browser storage for autosave.
   */
  constructor(key, programFields, getStorage) {
    this.key = key;
    this.programFields = programFields;
    this.getStorage = getStorage;
    this.history = [];
    this.plan = null;
    this.saveTimer = 0;
    this.fileTimer = 0;
    this.files = null;
  }

  /**
   * Replaces the live plan after loading, undoing or cancelling an edit.
   * @param {Object} plan - Normalized plan to use.
   * @returns {Object} The supplied plan.
   */
  replace(plan) { this.plan = plan; return plan }

  /**
   * Connects file autosave to the current plan's browser autosave.
   * @param {PlanFileService} files - Current plan file service.
   * @returns {void}
   */
  connectFiles(files) { this.files = files }

  /**
   * Marks the plan dirty and schedules coalesced browser and file writes.
   * @returns {void}
   */
  save() {
    this.files.markDirty();
    if (!this.saveTimer) this.saveTimer = setTimeout(() => this.writeNow(), 300);
    if (this.files.handle) {
      clearTimeout(this.fileTimer);
      this.fileTimer = setTimeout(() => this.flushFile(), 1500);
    }
  }

  /** Writes the current plan immediately, reporting storage failures. @returns {void} */
  writeNow() {
    this.saveTimer = 0;
    try { this.write(this.plan) } catch (error) { console.error(error) }
  }

  /** Flushes a scheduled browser-storage write. @returns {void} */
  flush() {
    if (this.saveTimer) { clearTimeout(this.saveTimer); this.writeNow() }
  }

  /** Writes a dirty plan to its current file when no write is in progress. @returns {void} */
  flushFile() {
    if (this.files.handle && this.files.dirty && !this.files.busy) this.files.write(this.files.handle, true);
  }

  /**
   * Restores and removes the latest undo snapshot.
   * @returns {Object|null} Restored plan, or null when history is empty.
   */
  undo() { return this.history.length ? this.replace(JSON.parse(this.history.pop())) : null }

  /**
   * Reads the autosaved plan.
   * @returns {Object|null} Parsed plan, or null if no plan is stored.
   * @throws {Error} If storage cannot be read or contains invalid JSON.
   */
  read() { return JSON.parse(this.getStorage().getItem(this.key)) }

  /**
   * Serializes a compact plan to browser storage.
   * @param {Object} plan - Current normalized plan.
   * @returns {void}
   * @throws {Error} If serialization or storage fails.
   */
  write(plan) { this.getStorage().setItem(this.key, JSON.stringify(this.compact(plan))) }

  /**
   * Omits fields that plan normalization restores when the plan is reloaded.
   * Image data is stored separately and is not included in the compact plan.
   * @param {Object} plan - Current normalized plan.
   * @returns {Object} Compact copy suitable for autosave.
   */
  compact(plan) {
    const skip = ['fresh', 'sampleNote', 's4p', 'paths', '$schema', 'images'], o = {};
    for (const k in plan) if (!skip.includes(k)) o[k] = plan[k];
    const keep = (obj, keys) => { const r = {}; for (const k of keys) if (obj[k] !== undefined && obj[k] !== '' && obj[k] !== null) r[k] = obj[k]; return r };
    o.terms = plan.terms.map(t => keep(t, ['weeks', 'start', 'end']));
    o.topics = plan.topics.map(t => {
      const c = { id: t.id, y: t.y, name: t.name, start: t.start, len: t.len }; if (t.focus) c.focus = t.focus;
      const out = Object.fromEntries(Object.entries(t.out || {}).filter(([, v]) => v && v.length)); if (Object.keys(out).length) c.out = out;
      const ov = t.ov || {}, desc = Object.fromEntries(Object.entries(ov.desc || {}).filter(([, v]) => v)), o2 = keep(ov, ['bg', 't1', 't2', 't3']); if (Object.keys(desc).length) o2.desc = desc; if (Object.keys(o2).length) c.ov = o2;
      if (t.prog && t.prog.length) c.prog = t.prog.map(b => ({ id: b.id, pw: b.pw, ...keep(b, ['sc', 'code']), rows: (b.rows || []).map(r => { const x = keep(r, this.programFields); const im = Object.fromEntries(Object.entries(r.im || {}).filter(([, v]) => v && v.length)); if (Object.keys(im).length) x.im = im; return x }) }));
      return c
    });
    o.events = plan.events.map(e => { const c = { id: e.id, name: e.name, kind: e.kind, y: e.y, start: e.start }; if (e.len !== 1) c.len = e.len; return c });
    for (const k of ['lib', 'custom']) if (!Object.keys(plan[k] || {}).length) delete o[k];
    return o;
  }

  /**
   * Records a snapshot, keeping at most 40 snapshots from regular edits.
   * @param {Object} plan - Plan before the edit.
   * @returns {void}
   */
  snapshot(plan) {
    this.history.push(JSON.stringify(plan));
    if (this.history.length > 40) this.history.shift();
  }
}

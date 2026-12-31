/**
 * Opens and saves plan files, tracking the current file and unsaved state.
 * The planner supplies serialization, loading and presentation callbacks so
 * the file operations do not own or replace the live plan themselves.
 */
class PlanFileService {
  /**
   * @param {Object} options - Planner integration callbacks.
   * @param {function(): string} options.getPlanJSON - Serialize the current plan.
   * @param {function(Object): void} options.loadPlan - Load parsed plan data.
   * @param {function(): void} options.flushAutosave - Flush pending browser autosave.
   * @param {function(string, string): Promise<boolean>} options.download - Download a plan.
   * @param {function(string): void} options.status - Show a status message.
   * @param {function(): void} options.onChange - Update the filename and dirty-state display.
   * @param {function(): void} options.onLoaded - Refresh the settings after opening.
   * @param {function(): void} options.requestOpenFile - Open the fallback file input.
   */
  constructor(options) {
    this.options = options;
    this.handle = null;
    this.name = 'Curriculum Planner plan.json';
    this.dirty = false;
    this.busy = false;
  }

  /** Marks the current plan as changed and updates its display. @returns {void} */
  markDirty() {
    this.dirty = true;
    this.options.onChange();
  }

  /**
   * Writes the current plan to a file-system handle after requesting access.
   * @param {FileSystemFileHandle} handle - File to write.
   * @param {boolean} [automatic=false] - Suppress routine status messages.
   * @returns {Promise<boolean>} Whether the write succeeded.
   */
  async write(handle, automatic = false) {
    this.busy = true;
    try {
      if (handle.queryPermission) {
        let permission = await handle.queryPermission({ mode: 'readwrite' });
        if (permission !== 'granted' && handle.requestPermission) permission = await handle.requestPermission({ mode: 'readwrite' });
        if (permission !== 'granted') {
          this.busy = false;
          this.options.status('Permission to write to this file was not granted');
          return false;
        }
      }
      this.options.flushAutosave();
      const writable = await handle.createWritable();
      await writable.write(this.options.getPlanJSON());
      await writable.close();
      this.name = handle.name || this.name;
      this.dirty = false;
      this.options.onChange();
      if (!automatic) this.options.status('Saved ' + this.name);
      this.busy = false;
      return true;
    } catch (e) {
      this.busy = false;
      if (e?.name !== 'AbortError') console.error(e);
      if (!automatic) this.options.status(e?.name === 'AbortError' ? 'Save cancelled' : 'Could not save the plan file');
      return false;
    }
  }

  /** @returns {Promise<boolean>} Saves to the current file, or opens Save As. */
  async save() { return this.handle ? this.write(this.handle) : this.saveAs() }

  /** @returns {Promise<boolean>} Opens Save As or downloads a copy of the plan. */
  async saveAs() {
    if (window.showSaveFilePicker) {
      try {
        const handle = await window.showSaveFilePicker({
          suggestedName: this.name,
          types: [{ description: 'Curriculum Planner plan', accept: { 'application/json': ['.json'] } }]
        });
        if (!(await this.write(handle))) return false;
        this.handle = handle; this.name = handle.name || this.name; this.options.onChange();
        return true;
      } catch (e) {
        if (e?.name === 'AbortError') return false;
        console.error(e); this.options.status('Could not open the Save As picker'); return false;
      }
    }
    const name = this.name.replace(/[\\/:*?"<>|]/g, ' ').trim() || 'Curriculum Planner plan.json';
    if (await this.options.download(name, this.options.getPlanJSON())) {
      this.name = name; this.dirty = false; this.options.onChange(); return true
    }
    return false;
  }

  /** Opens a plan with the native picker, or requests the fallback file input. @returns {Promise<void>} */
  async open() {
    if (window.showOpenFilePicker) {
      try {
        const [handle] = await window.showOpenFilePicker({
          multiple: false,
          types: [{ description: 'Curriculum Planner plan', accept: { 'application/json': ['.json'] } }]
        });
        const file = await handle.getFile();
        this.openText(await file.text(), handle, file.name);
        return;
      } catch (e) {
        if (e?.name === 'AbortError') return;
        console.error(e); this.options.status('Could not open the plan picker');
      }
    }
    this.options.requestOpenFile();
  }

  /**
   * Parses and loads a selected file, preserving its handle when available.
   * @param {string} text - Plan JSON.
   * @param {FileSystemFileHandle|null} handle - Handle for later saves, if available.
   * @param {string} name - Selected filename.
   * @returns {void}
   */
  openText(text, handle, name) {
    try {
      this.options.loadPlan(JSON.parse(text));
      this.handle = handle || null;
      this.name = name || this.name;
      this.dirty = false;
      this.options.onChange();
      this.options.onLoaded();
    } catch (e) {
      console.error(e); this.options.status('That file is not a plan the planner can read');
    }
  }
}

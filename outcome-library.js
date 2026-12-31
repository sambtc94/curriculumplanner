/**
 * An outcome as written in outcomes.json.
 * @typedef {Object} LibraryOutcomeData
 * @property {string} code - Unique syllabus code.
 * @property {string} statement - Wording of the outcome.
 * @property {string} [focusArea] - Key in the library's focusAreas map.
 * @property {'C'|'P'} [pathway] - Core or pathway marker, where applicable.
 * @property {string[]} [tags] - Short labels displayed with the outcome.
 * @property {string[]} [keywords] - Topic-name matches used for suggestions.
 */

/**
 * A course as written in outcomes.json.
 * @typedef {Object} LibraryCourseData
 * @property {string} id - Stable identifier used by saved plans.
 * @property {string} name - Display name.
 * @property {LibraryOutcomeData[]} outcomes - Outcomes in display order.
 * @property {boolean} [pathways] - Whether the course uses ability pathways.
 * @property {string[]} [pathwayFor] - Courses that offer this pathway course.
 * @property {string} [pathway] - Plan pathway ID used with pathwayFor.
 * @property {string[]} [aliases] - Former IDs accepted when loading a plan.
 */

/**
 * The parts of outcomes.json used by the planner. The full file format is
 * described in outcomes.schema.json.
 * @typedef {Object} OutcomeLibraryData
 * @property {Object<string, string>} focusAreas - Focus-area codes and names.
 * @property {LibraryOutcomeData[]} [shared] - Outcomes shared by all courses.
 * @property {LibraryCourseData[]} courses - Courses in display order.
 */

/**
 * An outcome in the planner's compact internal format.
 * @typedef {Object} PlannerOutcome
 * @property {string} code - Unique syllabus code.
 * @property {string} fa - Focus-area code, or an empty string.
 * @property {string} s - Outcome statement.
 * @property {string[]} kw - Lower-case suggestion keywords.
 * @property {'C'|'P'} [k] - Core or pathway marker.
 * @property {string[]} [tags] - Labels for a marked outcome.
 * @property {string} [course] - Owning course ID, if not shared or imported.
 * @property {number} [shared] - Set to 1 for shared outcomes.
 * @property {number} [imp] - Set to 1 for outcomes imported from older plans.
 * @property {string} [faName] - Display group for an imported outcome.
 */

/**
 * A course in the planner's internal format.
 * @typedef {Object} PlannerCourse
 * @property {string} id - Course ID.
 * @property {string} name - Display name.
 * @property {boolean} pw - Whether ability pathways apply.
 * @property {string[]} pathwayFor - Parent course IDs; empty for ordinary courses.
 * @property {string|null} pathway - Plan pathway ID for a pathway course.
 * @property {number} order - Position in outcomes.json.
 * @property {PlannerOutcome[]} list - The course's outcomes.
 */

/**
 * Validates and indexes the outcome library for the planner.
 *
 * The indexes share outcome objects so that imported outcomes can be added
 * without rebuilding the course lists. Course IDs and aliases remain separate
 * from pathway IDs: only ordinary courses can be assigned to year groups.
 *
 * @property {Object<string, string>} focusAreas - Focus-area names by code.
 * @property {PlannerOutcome[]} shared - Outcomes shared across courses.
 * @property {PlannerOutcome} workingMathematically - First shared outcome, or an empty placeholder.
 * @property {string} sharedName - Display name for the shared outcomes.
 * @property {Object<string, PlannerCourse>} courses - Courses indexed by ID.
 * @property {PlannerCourse[]} courseList - All courses in display order.
 * @property {PlannerCourse[]} selectableCourses - Courses assignable to year groups.
 * @property {string} defaultCourse - S4 when available, otherwise the first selectable course.
 * @property {Object<string, string>} aliases - Former course IDs mapped to current IDs.
 * @property {string[]} groupOrder - Course IDs in display order.
 * @property {PlannerOutcome[]} all - Shared, course and imported outcomes.
 * @property {Object<string, PlannerOutcome>} byCode - Outcomes indexed by syllabus code.
 * @property {Map<string, number>} order - Sort positions for outcome codes.
 */
class OutcomeLibrary {
  /**
   * Builds the planner indexes from parsed library data.
   * @param {OutcomeLibraryData} data - Parsed contents of outcomes.json.
   * @throws {Error} If the data fails library validation.
   */
  constructor(data) {
    OutcomeLibrary.validate(data);
    this.focusAreas = data.focusAreas;
    const makeOutcome = (o, extra) => ({
      code: o.code, fa: o.focusArea || '', s: o.statement,
      kw: (o.keywords || []).map(w => w.toLowerCase()),
      ...(o.pathway ? { k: o.pathway, tags: o.tags || [] } : {}), ...extra
    });
    this.shared = (data.shared || []).map(o => makeOutcome(o, { shared: 1 }));
    this.workingMathematically = this.shared[0] || { code: '', fa: '', s: '', kw: [], shared: 1 };
    this.sharedName = this.focusAreas[this.workingMathematically.fa] || 'Shared outcomes';
    this.courses = {};
    data.courses.forEach((c, i) => {
      this.courses[c.id] = {
        id: c.id, name: c.name, pw: !!c.pathways, pathwayFor: c.pathwayFor || [],
        pathway: c.pathway || null, order: i, list: c.outcomes.map(o => makeOutcome(o, { course: c.id }))
      }
    });
    this.courseList = Object.values(this.courses);
    this.selectableCourses = this.courseList.filter(c => !c.pathwayFor.length);
    this.defaultCourse = this.courses.S4 ? 'S4' : this.selectableCourses[0].id;
    this.aliases = Object.fromEntries(data.courses.flatMap(c => (c.aliases || []).map(a => [a, c.id])));
    this.groupOrder = this.courseList.map(c => c.id);
    this.all = [...this.shared, ...this.courseList.flatMap(c => c.list)];
    this.byCode = Object.fromEntries(this.all.map(o => [o.code, o]));
    this.order = new Map(this.all.map((o, i) => [o.code, i]));
  }

  /**
   * Fetches outcomes.json relative to the page and creates a library.
   * Direct file openings use the file picker instead because browsers cannot
   * fetch neighbouring files through the file protocol.
   * @returns {Promise<OutcomeLibrary>} The validated library.
   * @throws {Error} If the request, JSON parsing or library validation fails.
   */
  static async load() {
    const response = await fetch('outcomes.json', { cache: 'no-store' });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return new OutcomeLibrary(await response.json());
  }

  /**
   * Checks the fields and cross-references required by the planner. This is
   * not a complete JSON Schema validation; see outcomes.schema.json for the
   * full file format.
   * @param {*} data - Parsed JSON to check.
   * @returns {OutcomeLibraryData} The original data when valid.
   * @throws {Error} With a description of the first invalid field or reference.
   */
  static validate(data) {
    const fail = message => { throw new Error(message) };
    const text = v => typeof v === 'string' && v.trim().length > 0, code = v => typeof v === 'string' && /^[A-Z0-9]+(?:-[A-Z0-9]+)+$/.test(v), key = v => typeof v === 'string' && /^[A-Za-z0-9_-]+$/.test(v);
    if (!data || typeof data !== 'object' || Array.isArray(data)) fail('The library must be a JSON object.');
    if (!data.focusAreas || typeof data.focusAreas !== 'object' || Array.isArray(data.focusAreas)) fail('focusAreas must be an object of code to name.');
    for (const [k, name] of Object.entries(data.focusAreas)) if (!/^[A-Z0-9-]+$/.test(k) || !text(name)) fail(`Focus area ${k} needs a code of capitals, digits or hyphens and a name.`);
    if (!Array.isArray(data.courses) || !data.courses.length) fail('courses must be a non-empty array.');
    if (data.shared !== undefined && !Array.isArray(data.shared)) fail('shared must be an array of outcomes.');
    const seen = new Set(), ids = new Set();
    function outcome(o, where) {
      if (!o || typeof o !== 'object' || Array.isArray(o) || !code(o.code) || !text(o.statement)) fail(`Invalid outcome in ${where}: each needs a code like MA4-ALG-C-01 and a statement.`);
      if (seen.has(o.code)) fail(`Duplicate outcome code: ${o.code}.`); seen.add(o.code);
      if (o.focusArea !== undefined && !Object.prototype.hasOwnProperty.call(data.focusAreas, o.focusArea)) fail(`Unknown focus area for ${o.code}: ${o.focusArea}. Add it to focusAreas.`);
      if (o.pathway !== undefined && !['C', 'P'].includes(o.pathway)) fail(`pathway for ${o.code} must be C or P.`);
      if (o.tags !== undefined && (!Array.isArray(o.tags) || !o.tags.every(text))) fail(`tags for ${o.code} must be a list of short labels.`);
      if (o.keywords !== undefined && (!Array.isArray(o.keywords) || !o.keywords.every(text))) fail(`keywords for ${o.code} must be a list of words.`);
    }
    (data.shared || []).forEach(o => outcome(o, 'shared'));
    for (const c of data.courses) {
      if (!c || typeof c !== 'object' || !key(c.id) || !text(c.name) || !Array.isArray(c.outcomes)) fail('Each course needs an id, name and outcomes list.');
      if (ids.has(c.id)) fail(`Duplicate course id: ${c.id}.`); ids.add(c.id);
      if (c.pathwayFor !== undefined && (!Array.isArray(c.pathwayFor) || !c.pathwayFor.length || !c.pathwayFor.every(key) || !key(c.pathway))) fail(`Course ${c.id}: pathwayFor must list course ids and pathway must name the plan pathway id it appears under.`);
      if (c.aliases !== undefined && (!Array.isArray(c.aliases) || !c.aliases.every(key))) fail(`Course ${c.id}: aliases must be a list of former course ids.`);
      c.outcomes.forEach(o => outcome(o, 'course ' + c.id))
    }
    for (const c of data.courses) for (const a of c.aliases || []) { if (ids.has(a)) fail(`Course ${c.id}: alias ${a} is also a course id.`); ids.add(a) }
    for (const c of data.courses) for (const t of c.pathwayFor || []) if (!ids.has(t)) fail(`Course ${c.id}: pathwayFor refers to an unknown course ${t}.`);
    if (!data.courses.some(c => !c.pathwayFor)) fail('At least one course must be assignable to a year group (no pathwayFor).');
    return data;
  }

  /**
   * Resolves a selectable course ID or an old alias to its current ID.
   * Pathway-only courses and unknown IDs cannot be assigned to a year group.
   * @param {string} id - Current or former course ID.
   * @returns {string|null} Current course ID, or null if not selectable.
   */
  courseId(id) {
    return this.selectableCourses.some(c => c.id === id) ? id : this.selectableCourses.some(c => c.id === this.aliases[id]) ? this.aliases[id] : null;
  }

  /**
   * Gets a course's display name, falling back to the ID if it is unknown.
   * @param {string} id - Course ID.
   * @returns {string} Display name or the supplied ID.
   */
  familyName(id) { return this.courses[id]?.name || id }

  /**
   * Checks whether a course maps topics by ability pathway.
   * @param {string} id - Course ID.
   * @returns {boolean} Whether the course uses ability pathways.
   */
  hasPathways(id) { return !!this.courses[id]?.pw }

  /**
   * Finds the course whose outcomes are offered for a parent's pathway.
   * @param {string} pathway - Plan pathway ID, such as LS.
   * @param {string} id - Parent course ID.
   * @returns {PlannerCourse|undefined} The first matching pathway course.
   */
  pathwayCourse(pathway, id) { return this.courseList.find(c => c.pathway === pathway && c.pathwayFor.includes(id)) }

  /**
   * Adds an outcome retained by an older plan to the shared lookup indexes.
   * Existing codes are left unchanged. Imported outcomes are grouped by their
   * code prefix and remain separate from the courses in outcomes.json.
   * @param {string} code - Outcome code from the saved plan.
   * @param {string} statement - Wording stored in the saved plan.
   * @returns {void}
   */
  addImported(code, statement) {
    if (this.byCode[code]) return;
    const groups = [[/^MAE-/, 'Early Stage 1'], [/^MA1-/, 'Stage 1'], [/^MA2-/, 'Stage 2'], [/^MA3-/, 'Stage 3'], [/^MA4-/, 'Stage 4 (imported)'], [/^MA5-/, 'Stage 5 (imported)'], [/^MALS-/, 'Life Skills 7–10 (imported)'], [/^MA-LS-/, 'Life Skills 11–12 (imported)'], [/^MST-/, 'Standard (imported)'], [/^MAV-/, 'Advanced (imported)'], [/^ME1-/, 'Extension 1 (imported)'], [/^ME2-/, 'Extension 2 (imported)']];
    const o = { code, fa: '', faName: (groups.find(([re]) => re.test(code)) || [0, 'Imported'])[1], s: statement, kw: [], imp: 1 };
    this.all.push(o); this.byCode[code] = o;
    this.order.set(code, (/^MA[E123]-/.test(code) ? -1000 : 0) + this.all.length);
  }
}

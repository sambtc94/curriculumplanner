/**
 * Calculates week positions and labels for a plan's terms.
 *
 * The supplied function reads the current terms each time, so replacing a plan
 * or changing term lengths does not leave the calendar with stale data.
 */
class TermCalendar {
  /**
   * @param {function(): Array<{weeks: number, start?: string}>} getTerms - Current plan terms.
   */
  constructor(getTerms) {
    this.getTerms = getTerms;
  }

  /** @returns {number[]} Zero-based starting week of each term. */
  offsets() {
    let offset = 0;
    return this.getTerms().map(term => {
      const start = offset;
      offset += +term.weeks || 0;
      return start;
    });
  }

  /** @returns {number} Total number of weeks in the plan. */
  total() { return this.getTerms().reduce((sum, term) => sum + (+term.weeks || 0), 0) }

  /**
   * Finds the term and week containing a zero-based plan week.
   * @param {number} week - Zero-based week across all terms.
   * @returns {{t: number, w: number}} Zero-based term and week within that term.
   */
  locate(week) {
    const offsets = this.offsets();
    for (let term = offsets.length - 1; term >= 0; term--) {
      if (week >= offsets[term]) return { t: term, w: week - offsets[term] };
    }
    return { t: 0, w: 0 };
  }

  /**
   * Formats a plan week as a short term/week label.
   * @param {number} week - Zero-based week across all terms.
   * @returns {string} Label such as "T1 W2".
   */
  label(week) {
    const { t, w } = this.locate(week);
    return `T${t + 1} W${w + 1}`;
  }

  /**
   * Formats the first and last weeks of a topic or event.
   * @param {number} start - Zero-based starting week.
   * @param {number} length - Duration in weeks.
   * @returns {string} A single week or a range, including both terms if needed.
   */
  span(start, length) {
    return length > 1 ? `${this.label(start)}–${this.locate(start + length - 1).t === this.locate(start).t ? 'W' + (this.locate(start + length - 1).w + 1) : this.label(start + length - 1)}` : this.label(start);
  }

  /**
   * Formats the Monday of a term week using Australian date conventions.
   * @param {number} term - Zero-based term index.
   * @param {number} week - Zero-based week within the term.
   * @returns {string} Date label, or an empty string when the term has no start date.
   */
  weekDate(term, week) {
    const start = this.getTerms()[term].start;
    if (!start) return '';
    const [year, month, day] = start.split('-').map(Number);
    if (!year) return '';
    const date = new Date(year, month - 1, day);
    const monday = day - ((date.getDay() + 6) % 7);
    return new Date(year, month - 1, monday + 7 * week).toLocaleDateString('en-AU', { day: 'numeric', month: 'short' });
  }

  /**
   * Counts Monday-based weeks covered by two ISO dates.
   * @param {string} start - First day in YYYY-MM-DD format.
   * @param {string} end - Last day in YYYY-MM-DD format.
   * @returns {number} Number of weeks, or zero for malformed or out-of-range dates.
   */
  static weeksBetween(start, end) {
    const okDate = value => /^(19|20)\d\d-\d\d-\d\d$/.test(value);
    if (!okDate(start) || !okDate(end)) return 0;
    const monday = value => {
      const [year, month, day] = value.split('-').map(Number);
      const date = new Date(year, month - 1, day);
      return new Date(date.getFullYear(), date.getMonth(), date.getDate() - ((date.getDay() + 6) % 7));
    };
    const weeks = Math.round((monday(end) - monday(start)) / 6048e5) + 1;
    return weeks > 0 && weeks <= 20 ? weeks : 0;
  }
}

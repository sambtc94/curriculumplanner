/**
 * Reads and edits the Word template's document, header and relationship parts.
 * The planner builds the content XML separately and supplies it to this class.
 */
class WordTemplate {
  /**
   * @param {Object} zip - JSZip archive containing the Word template.
   * @param {string} documentXml - Original word/document.xml.
   * @param {string} scopeSection - Page settings for the scope.
   * @param {string} unitSection - Page settings for unit documents.
   * @param {string|null} scopeHeader - Scope header part name.
   * @param {string|null} unitHeader - Unit header part name.
   */
  constructor(zip, documentXml, scopeSection, unitSection, scopeHeader, unitHeader) {
    this.zip = zip;
    this.head = documentXml.slice(0, documentXml.indexOf('<w:body>') + '<w:body>'.length);
    this.tail = '</w:body></w:document>';
    this.scopeSect = scopeSection;
    this.unitSect = unitSection;
    this.scopeHeader = scopeHeader;
    this.unitHeader = unitHeader;
  }

  /**
   * Opens a template and discovers page settings and headers using its
   * placeholders and relationships, whose IDs may change when Word saves it.
   * @param {Uint8Array} bytes - Template DOCX bytes.
   * @param {Object} zipLibrary - JSZip implementation.
   * @returns {Promise<WordTemplate>} Parsed template.
   * @throws {Error} If ZIP loading fails or page settings cannot be found.
   */
  static async open(bytes, zipLibrary) {
    const zip = await zipLibrary.loadAsync(bytes);
    const xml = await zip.file('word/document.xml').async('string');
    const rels = await zip.file('word/_rels/document.xml.rels').async('string');
    const text = s => s.replace(/<[^>]+>/g, '');
    const section = s => (s.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/) || [])[0] || null;
    const paras = [...xml.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)].map(m => m[0]);
    const after = i => { for (let k = i + 1; k < paras.length; k++) { const s = section(paras[k]); if (s) return s } return null };
    const bi = xml.lastIndexOf('<w:sectPr');
    const bodySection = bi > xml.lastIndexOf('</w:p>') ? xml.slice(bi, xml.indexOf('</w:sectPr>', bi) + '</w:sectPr>'.length) : null;
    const scopeIndex = paras.findIndex(p => /\{\{(SCOPE|BODY)\}\}/.test(text(p)));
    const unitIndex = paras.findIndex(p => text(p).includes('{{UNIT}}'));
    const scopeSection = (scopeIndex >= 0 && after(scopeIndex)) || bodySection;
    const unitSection = (unitIndex >= 0 && after(unitIndex)) || bodySection;
    if (!scopeSection) {
      const e = new Error('template has no section');
      e.userMessage = 'template.docx has no page settings. Start again from the original template.';
      throw e;
    }
    const header = sect => {
      const id = (sect.match(/<w:headerReference w:type="default" r:id="([^"]+)"/) || [])[1]; if (!id) return null;
      const rel = (rels.match(new RegExp('<Relationship\\b[^>]*\\bId="' + id + '"[^>]*>')) || [])[0];
      const target = rel && (rel.match(/Target="([^"]+)"/) || [])[1];
      return target ? 'word/' + target.replace(/^\/?(word\/)?/, '') : null;
    };
    return new WordTemplate(zip, xml, scopeSection, unitSection, header(scopeSection), header(unitSection));
  }

  /**
   * Replaces named placeholders, including those split across XML runs.
   * Values should already be escaped for their intended XML context.
   * @param {string} xml - XML containing placeholders.
   * @param {Object<string, string>} values - Placeholder names and replacements.
   * @returns {string} XML with placeholders replaced.
   */
  static fillPlaceholders(xml, values) {
    for (const [key, value] of Object.entries(values)) {
      const pattern = new RegExp([...('{{' + key + '}}')].map(c => c.replace(/[{}]/g, '\\$&')).join('(?:<[^>]+>)*'), 'g');
      xml = xml.replace(pattern, () => value);
    }
    return xml;
  }

  /**
   * Changes a section's default header relationship.
   * @param {string} section - Section properties XML.
   * @param {string} id - Header relationship ID.
   * @returns {string} Updated section XML.
   */
  static withHeader(section, id) {
    return /<w:headerReference w:type="default"/.test(section) ? section.replace(/(<w:headerReference w:type="default" r:id=")[^"]+/, '$1' + id) : section.replace(/<w:sectPr\b[^>]*>/, m => m + '<w:headerReference w:type="default" r:id="' + id + '"/>');
  }

  /** @param {string} body - Document body XML. @param {string} section - Final section XML. @returns {void} */
  setDocument(body, section) { this.zip.file('word/document.xml', this.head + body + section + this.tail) }

  /**
   * Replaces title placeholders in all header parts.
   * @param {string} title - First header title.
   * @param {string} subtitle - Second header title.
   * @returns {Promise<void>}
   */
  async setTitles(title, subtitle) {
    const escape = value => String(value ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    for (const file of Object.keys(this.zip.files)) {
      if (/^word\/header[^/]*\.xml$/.test(file)) this.zip.file(file, WordTemplate.fillPlaceholders(await this.zip.file(file).async('string'), { T1: escape(title), T2: escape(subtitle) }));
    }
  }

  /** @param {string} xml - Relationship elements to append. @returns {Promise<void>} */
  async addRelationships(xml) {
    const path = 'word/_rels/document.xml.rels';
    this.zip.file(path, (await this.zip.file(path).async('string')).replace('</Relationships>', xml + '</Relationships>'));
  }

  /** @returns {Promise<Blob>} The modified template as a Word document. */
  toBlob() {
    return this.zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
  }
}

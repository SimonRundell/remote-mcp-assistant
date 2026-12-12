import JSZip from 'jszip';

/**
 * Extracts searchable text from Office Open XML documents (.docx/.xlsx/.pptx
 * and their macro-enabled/template variants) for search_files. These are
 * zip archives of XML parts, not plain text, so the generic binary-sniff
 * check in searchService.js would (correctly) flag them as binary and skip
 * them - this module is the dedicated path for them instead.
 *
 * Not supported: legacy pre-2007 binary formats (.doc/.xls/.ppt) - those are
 * OLE Compound File Binary Format, not zip/XML, and need an entirely
 * different parser. Files with those extensions are simply skipped, same as
 * any other unrecognised binary.
 */

const WORD_RULE = {
  entryPattern: /^word\/(document|comments|header\d*|footer\d*)\.xml$/,
  blockPattern: /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g,
  textTagPattern: /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g,
};

const SHEET_RULES = [
  {
    // Shared strings table - covers the vast majority of real cell text content.
    entryPattern: /^xl\/sharedStrings\.xml$/,
    blockPattern: /<si>[\s\S]*?<\/si>/g,
    textTagPattern: /<t(?:\s[^>]*)?>([^<]*)<\/t>/g,
  },
  {
    // Inline strings written directly in a worksheet (less common, but cheap to also cover).
    entryPattern: /^xl\/worksheets\/sheet\d+\.xml$/,
    blockPattern: /<is>[\s\S]*?<\/is>/g,
    textTagPattern: /<t(?:\s[^>]*)?>([^<]*)<\/t>/g,
  },
];

const SLIDE_RULE = {
  entryPattern: /^ppt\/(slides\/slide\d+|notesSlides\/notesSlide\d+)\.xml$/,
  blockPattern: /<a:p\b[^>]*>[\s\S]*?<\/a:p>/g,
  textTagPattern: /<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g,
};

const RULES_BY_EXTENSION = {
  '.docx': [WORD_RULE], '.docm': [WORD_RULE], '.dotx': [WORD_RULE], '.dotm': [WORD_RULE],
  '.xlsx': SHEET_RULES, '.xlsm': SHEET_RULES, '.xltx': SHEET_RULES, '.xltm': SHEET_RULES,
  '.pptx': [SLIDE_RULE], '.pptm': [SLIDE_RULE], '.potx': [SLIDE_RULE], '.potm': [SLIDE_RULE],
};

/** @returns {boolean} True if this extension is a supported Office Open XML format. */
export function isSupportedOfficeExtension(extension) {
  return extension.toLowerCase() in RULES_BY_EXTENSION;
}

const XML_ENTITY_MAP = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function unescapeXmlEntities(text) {
  return text.replace(/&(#x?[0-9a-fA-F]+|[a-z]+);/g, (full, body) => {
    if (body[0] === '#') {
      const codePoint = body[1] === 'x' || body[1] === 'X' ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      return Number.isFinite(codePoint) ? String.fromCodePoint(codePoint) : full;
    }
    return XML_ENTITY_MAP[body] ?? full;
  });
}

/** Extracts one "line" of text per block (paragraph / string entry) from a single XML part. */
function extractLines(xml, { blockPattern, textTagPattern }) {
  const lines = [];
  for (const block of xml.match(blockPattern) ?? []) {
    const runs = [...block.matchAll(textTagPattern)].map(m => unescapeXmlEntities(m[1]));
    const line = runs.join('');
    if (line.trim()) lines.push(line);
  }
  return lines;
}

/**
 * @param {Buffer} buffer Raw file bytes.
 * @param {string} extension Lowercase, with leading dot, e.g. ".docx".
 * @returns {Promise<string | null>} Extracted text (one logical line per paragraph/entry,
 *   newline-joined), or null if this isn't a supported/valid Office Open XML file.
 */
export async function extractOfficeText(buffer, extension) {
  const rules = RULES_BY_EXTENSION[extension.toLowerCase()];
  if (!rules) return null;

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    return null; // not a valid zip - e.g. corrupt file, or an unrelated file sharing this extension
  }

  const lines = [];
  for (const rule of rules) {
    for (const [name, entry] of Object.entries(zip.files)) {
      if (entry.dir || !rule.entryPattern.test(name)) continue;
      let xml;
      try {
        xml = await entry.async('string');
      } catch {
        continue; // corrupt member - skip just that part, not the whole document
      }
      lines.push(...extractLines(xml, rule));
    }
  }

  return lines.join('\n');
}

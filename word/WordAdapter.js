/**
 * CaptionWise for Word: reads a Word document into the same "blocks" the Google Docs add-on uses
 * (see core/CaptionPlan.js), so the same caption rules plan the changes.
 *
 * Two layers, as in the Docs add-on:
 * - blocksFromParagraphs (pure, tested in Node): plain paragraph records -> blocks, plus where each block starts
 *   in Word's paragraph list (for Go to and, later, for applying edits).
 * - readDocument (Word only): loads the paragraphs with Word's JavaScript API and calls the pure layer.
 *
 * Not yet handled (milestone 2 and later): floating (wrapped) pictures, which Word's API reports only as shapes in
 * newer versions; caption tags (content controls); lists of tables and figures.
 */

// ---- Tunables -------------------------------------------------------------------------------------------------
var WORD_ALIGN = { Left: 'LEFT', Centered: 'CENTER', Right: 'RIGHT', Justified: 'JUSTIFY' };
var WORD_BODY_TAB = 'body';          // Word has no document tabs; every block belongs to one "tab"
var WORD_HEADING1 = 'Heading1';      // styleBuiltIn value of Heading 1
var WORD_FALLBACK_NORMAL = { fontFamily: 'Aptos', fontSize: 12, color: '#000000' }; // Word's current default

/**
 * paras: [{ text, inTable, pictures, heading1, style: {fontFamily, fontSize, bold, italic, color, alignment} }]
 * in Word's paragraph order. Consecutive paragraphs inside a table are one table block: Word always keeps a
 * paragraph between two tables, otherwise they merge into one.
 * Returns { blocks, paraOf } where paraOf[i] is the paragraph index where block i starts.
 */
function blocksFromParagraphs(paras, settings) {
  if (!Array.isArray(paras)) throw new Error('blocksFromParagraphs: paras must be a list');
  var blocks = [];
  var paraOf = [];
  var inTable = false;
  paras.forEach(function (p, i) {
    if (typeof p.text !== 'string') throw new Error('Paragraph ' + i + ' has no text field');
    if (p.inTable) {
      if (!inTable) { blocks.push({ type: 'table', tab: WORD_BODY_TAB }); paraOf.push(i); }
      inTable = true;
      return;
    }
    inTable = false;
    if (p.pictures > 0 && !p.text.trim()) {
      blocks.push({ type: 'figure', tab: WORD_BODY_TAB, wrapped: false, pageBreakAfter: false });
      paraOf.push(i);
      return;
    }
    var b = { type: 'paragraph', tab: WORD_BODY_TAB, text: p.text, tag: null, list: null,
      heading: p.heading1 ? 'HEADING1' : 'OTHER', style: null };
    if (parseCaption(p.text, settings, true)) b.style = p.style;
    blocks.push(b);
    paraOf.push(i);
  });
  return { blocks: blocks, paraOf: paraOf };
}

/** Word's font and paragraph values -> the caption style shape used by the rules. */
function styleFromWord(font, alignment) {
  return {
    fontFamily: font.name, fontSize: font.size, bold: !!font.bold, italic: !!font.italic,
    color: /^#[0-9a-fA-F]{6}$/.test(font.color || '') ? font.color.toUpperCase() : '#000000',
    alignment: WORD_ALIGN[alignment] || 'LEFT',
  };
}

/* global Word, Office */
/**
 * Reads the open document. Returns { paras (Word paragraph proxies), records, normal }.
 * Two round trips: paragraphs with their fonts, then picture counts for the empty paragraphs only.
 */
async function readDocument(context) {
  var ps = context.document.body.paragraphs;
  ps.load('items/text,items/tableNestingLevel,items/styleBuiltIn,items/alignment,' +
    'items/font/name,items/font/size,items/font/bold,items/font/italic,items/font/color');
  var normal = null;
  var normalStyle = null;
  if (Office.context.requirements.isSetSupported('WordApi', '1.5')) {
    normalStyle = context.document.getStyles().getByNameOrNullObject('Normal');
    normalStyle.load('isNullObject,font/name,font/size,font/color');
  }
  await context.sync();
  var pics = {};
  ps.items.forEach(function (p, i) {
    if (!p.tableNestingLevel && !p.text.trim()) { pics[i] = p.inlinePictures; pics[i].load('items'); }
  });
  await context.sync();
  var records = ps.items.map(function (p, i) {
    return {
      text: p.text, inTable: p.tableNestingLevel > 0, pictures: pics[i] ? pics[i].items.length : 0,
      heading1: p.styleBuiltIn === WORD_HEADING1, style: styleFromWord(p.font, p.alignment),
    };
  });
  if (normalStyle && !normalStyle.isNullObject && normalStyle.font.name) {
    normal = { fontFamily: normalStyle.font.name, fontSize: normalStyle.font.size, color: normalStyle.font.color, source: 'style' };
  } else {
    normal = Object.assign({ source: 'fallback' }, WORD_FALLBACK_NORMAL);
  }
  return { paras: ps.items, records: records, normal: normal };
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = { blocksFromParagraphs: blocksFromParagraphs, styleFromWord: styleFromWord, WORD_ALIGN: WORD_ALIGN };
}

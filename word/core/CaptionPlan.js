/**
 * Caption planning. Pure: works on a plain snapshot of the document body and returns a plan of edits.
 * No Apps Script calls, so all of it runs under Node tests.
 *
 * Block (one per top-level body child of every document tab, tabs in reading order, made by DocAdapter.js).
 * Indices below are positions in this combined list; each block and op also carries its tab id (`tab`), and
 * DocAdapter turns (tab, index) into a position in that tab's body:
 *   { type: 'paragraph' | 'table' | 'figure' | 'other',
 *     pageBreakAfter: boolean,           // figures only: a page break shares the image's paragraph
 *     text: string,                      // paragraphs only
 *     heading: 'NORMAL' | 'HEADING1' ...,
 *     tag: kind id | null,               // caption tag (named range) left by this add-on, e.g. table, figure, k_map
 *     list: kind id | null,              // part of a generated list (List of Tables, Figures, Maps ...)
 *     style: { fontFamily, fontSize, bold, italic, color, alignment } | null }  // caption candidates only
 *
 * Op (body indices refer to the snapshot; executeOps_ applies them bottom-up):
 *   { op: 'update', at, prefixLength, prefix, kind }  replace the label prefix, keep the title, restyle, tag
 *   { op: 'insert', at, text, kind }                  insert a caption paragraph before index `at`
 *   { op: 'delete', at }                              remove a caption paragraph (it is re-inserted elsewhere)
 *   { op: 'styleSource', at }                         restyle a "Source: ..." line
 */

// ---- Tunables -------------------------------------------------------------------------------------------
var STRICT_SEPARATORS = ':.\\-–—|'; // an untagged paragraph needs one of these after the number
var CHAPTER_HEADING = 'HEADING1';

// ---- Parsing --------------------------------------------------------------------------------------------

function escapeRegex_(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Reads "Table 5.3: Title" style text. Returns { kind, number, title, prefixLength } or null.
 * strict = true needs a separator after the number (used for untagged paragraphs, so that a body sentence such
 * as "Table 2 shows ..." is never taken for a caption). strict = false also accepts a missing separator.
 */
function parseCaption(text, settings, strict) {
  var sep = escapeRegex_(settings.separator.trim());
  var sepPart = '(?:[' + STRICT_SEPARATORS + ']|' + sep + ')\\s*';
  if (!strict) sepPart = '(?:' + sepPart + ')?';
  // Every kind's label and aliases ("Figure", "Fig.", "Fig"); a match is rewritten to the label by Fix all.
  for (var k = 0; k < settings.kinds.length; k++) {
    var kind = settings.kinds[k].id;
    var re = new RegExp('^\\s*(?:' + labelWords_(settings, kind) + ')\\s+(\\d+(?:\\.\\d+)*)\\s*' + sepPart, 'i');
    var m = re.exec(text);
    if (m) {
      return { kind: kind, number: m[1], title: text.slice(m[0].length), prefixLength: m[0].length };
    }
  }
  return null;
}

/**
 * Prefix of a caption this add-on tagged. Tries the current labels, then any "Word 3:" prefix (labels may have
 * been renamed since tagging), then treats the whole text as the title.
 */
function parseTaggedCaption_(text, settings) {
  var p = parseTaggedOnce_(text, settings);
  // A run cut off in the middle of an update leaves "Table 1: Table 3: title" (DocAdapter writes the new prefix
  // before removing the old). Read past the doubled prefix; keep the inner, original number for mention checks.
  var inner = p.kind ? parseCaption(p.title, settings, true) : null;
  if (inner && inner.kind === p.kind) {
    return { kind: p.kind, number: inner.number, title: inner.title, prefixLength: p.prefixLength + inner.prefixLength };
  }
  return p;
}

function parseTaggedOnce_(text, settings) {
  var p = parseCaption(text, settings, false);
  if (p) return p;
  var m = new RegExp('^\\s*[A-Za-z][A-Za-z.]*\\s+(\\d+(?:\\.\\d+)*)\\s*[' + STRICT_SEPARATORS + ']\\s*').exec(text);
  if (m) return { kind: null, number: m[1], title: text.slice(m[0].length), prefixLength: m[0].length };
  return { kind: null, number: null, title: text.replace(/^\s+/, ''), prefixLength: text.length - text.replace(/^\s+/, '').length };
}

function formatPrefix(kind, number, settings) {
  return settings.labels[kind].trim() + ' ' + number + settings.separator;
}

function styleDiffers_(have, want) {
  if (!have) return true;
  return have.fontFamily !== want.fontFamily || have.fontSize !== want.fontSize ||
    !!have.bold !== !!want.bold || !!have.italic !== !!want.italic ||
    String(have.color || '').toLowerCase() !== String(want.color).toLowerCase() ||
    have.alignment !== want.alignment;
}

// ---- Planning -------------------------------------------------------------------------------------------

/**
 * options: { fixPlacement: true, insertMissing: false }
 * Returns { entries, ops, errors, warnings, summary }. When errors is not empty the plan must not be applied.
 */
function planCaptions(blocks, settings, options) {
  options = options || {};
  var fixPlacement = options.fixPlacement !== false;
  var insertMissing = !!options.insertMissing;

  var perTab = settings.tabNumbering === 'perTab';
  var chapterAt = [];
  var chapter = 0;
  blocks.forEach(function (b, i) {
    if (perTab && i > 0 && b.tab !== blocks[i - 1].tab) chapter = 0; // a new tab restarts chapters too
    if (b.type === 'paragraph' && b.heading === CHAPTER_HEADING) chapter++;
    chapterAt[i] = chapter;
  });

  var targetOf = {};
  settings.kinds.forEach(function (k) { targetOf[k.id] = k.target; });
  // A tag of a kind that no longer exists (the user removed it) counts as no tag: the text decides.
  blocks = blocks.map(function (b) {
    if (!b.tag || targetOf[b.tag]) return b;
    var c = {};
    Object.keys(b).forEach(function (k) { c[k] = b[k]; });
    c.tag = null;
    return c;
  });

  var claimed = {};
  /** Kind of the caption at j for the item at itemIndex, or null if j holds no caption for that item. */
  function captionKind(j, itemIndex) {
    var b = blocks[j];
    if (!b || b.type !== 'paragraph' || b.list || claimed[j]) return null;
    if (b.tab !== blocks[itemIndex].tab) return null; // never pair a caption with an item in another tab
    var kind = b.tag;
    if (!kind) {
      var p = parseCaption(b.text || '', settings, true);
      kind = p ? p.kind : null;
    }
    return kind && targetOf[kind] === blocks[itemIndex].type ? kind : null;
  }

  // Pass 1: captions on their kind's side (by default tables above, figures below). Pass 2: on the wrong side.
  // A missing caption takes the built-in kind of its item (Table for tables, Figure for pictures).
  var entryByItem = {};
  function claim(i, j, kind, placed) {
    claimed[j] = true;
    entryByItem[i].captionIndex = j;
    entryByItem[i].kind = kind;
    entryByItem[i].placed = placed;
  }
  blocks.forEach(function (b, i) {
    if (b.type !== 'table' && b.type !== 'figure') return;
    entryByItem[i] = { kind: b.type, itemIndex: i, captionIndex: null, placed: true };
    var up = captionKind(i - 1, i);
    if (up && settings.position[up] === 'above') return claim(i, i - 1, up, true);
    var down = captionKind(i + 1, i);
    if (down && settings.position[down] === 'below') claim(i, i + 1, down, true);
  });
  blocks.forEach(function (b, i) {
    var e = entryByItem[i];
    if (!e || e.captionIndex !== null) return;
    var up = captionKind(i - 1, i);
    if (up && settings.position[up] === 'below') return claim(i, i - 1, up, false);
    var down = captionKind(i + 1, i);
    if (down && settings.position[down] === 'above') claim(i, i + 1, down, false);
  });

  var entries = Object.keys(entryByItem).map(function (k) { return entryByItem[k]; });
  blocks.forEach(function (b, j) {
    if (b.type === 'paragraph' && b.tag && !b.list && !claimed[j]) {
      entries.push({ kind: b.tag, itemIndex: null, captionIndex: j, placed: true, orphan: true });
    }
  });
  entries.sort(function (a, b) { return anchor_(a) - anchor_(b); });

  var errors = [];
  var warnings = [];
  var ops = [];
  var counters = {};
  var renumbered = {};
  settings.kinds.forEach(function (k) { counters[k.id] = {}; renumbered[k.id] = {}; });
  var seq = 0;
  function noun(kind) { return settings.labels[kind].trim().toLowerCase(); }

  entries.forEach(function (e) {
    var anchor = anchor_(e);
    var b = e.captionIndex !== null ? blocks[e.captionIndex] : null;
    e.reasons = [];
    e.chapter = chapterAt[anchor];
    e.oldText = b ? b.text : null;

    if (!b && !insertMissing) {
      e.status = 'missing';
      e.reasons.push('missing');
      return;
    }

    if (settings.numbering === 'chapter' && e.chapter === 0) {
      errors.push({ at: anchor, message: 'A ' + noun(e.kind) + ' (body position ' + (anchor + 1) + ') comes before the ' +
        'first Heading 1, but this profile numbers by chapter. Add a Heading 1 above it, or switch numbering to flat.' });
    }
    var key = (perTab ? blocks[anchor].tab + '|' : '') + (settings.numbering === 'chapter' ? e.chapter : 0);
    counters[e.kind][key] = (counters[e.kind][key] || 0) + 1;
    e.tab = blocks[anchor].tab;
    e.number = settings.numbering === 'chapter' ? e.chapter + '.' + counters[e.kind][key] : String(counters[e.kind][key]);
    var prefix = formatPrefix(e.kind, e.number, settings);

    if (!b) {
      e.newText = prefix + settings.placeholderTitle;
      e.status = 'fix';
      e.reasons.push('missing');
      ops.push({ op: 'insert', at: insertAt_(e, settings), tab: e.tab, text: e.newText, kind: e.kind, seq: seq++ });
      return;
    }

    var parsed = b.tag ? parseTaggedCaption_(b.text, settings) : parseCaption(b.text, settings, true);
    e.newText = prefix + parsed.title;
    if (parsed.number !== null && parsed.number !== e.number) renumbered[e.kind][parsed.number] = e.number;

    if (b.text.slice(0, parsed.prefixLength) !== prefix) e.reasons.push('number');
    if (styleDiffers_(b.style, settings.style[e.kind])) e.reasons.push('style');
    if (!b.tag) e.reasons.push('untagged');
    if (e.orphan) e.reasons.push('orphan');
    if (!e.placed) {
      e.reasons.push(fixPlacement ? 'placement' : 'placement-kept');
      if (!fixPlacement) {
        warnings.push({ at: e.captionIndex, message: e.newText + ' is on the wrong side of its ' + itemNoun_(blocks[e.itemIndex]) +
          ' (' + settings.labels[e.kind].trim() + ' captions go ' + settings.position[e.kind] + '); left in place.' });
      }
    }
    if (e.orphan) {
      warnings.push({ at: e.captionIndex, message: '"' + e.newText + '" is tagged as a caption but has no ' + (targetOf[e.kind] === 'table' ? 'table' : 'picture') +
        ' next to it. It is numbered in sequence; move it next to its ' + (targetOf[e.kind] === 'table' ? 'table' : 'picture') +
        ' or delete it.' });
    }
    e.status = e.orphan ? 'orphan' : (e.reasons.length ? 'fix' : 'ok');

    if (!e.placed && fixPlacement) {
      // One op, so a run can never stop between removing the old caption and writing the new one. Sorted by the
      // higher of its two positions; nothing else has an op between them (only the item itself).
      var to = insertAt_(e, settings);
      ops.push({ op: 'move', at: Math.max(e.captionIndex, to), from: e.captionIndex, to: to, tab: e.tab,
        text: e.newText, kind: e.kind, seq: seq++ });
    } else if (needsUpdate_(e, b)) {
      // Captions already right (prefix, style, tag) get no op at all: on large documents most captions are
      // unchanged, and every Docs call is slow.
      ops.push({ op: 'update', at: e.captionIndex, tab: e.tab, prefixLength: parsed.prefixLength, prefix: prefix,
        kind: e.kind, seq: seq++ });
    }

    if (settings.sourceLine && targetOf[e.kind] === 'table' && e.itemIndex !== null) {
      var s = e.itemIndex + 1;
      if (s === e.captionIndex) s++;
      var sb = blocks[s];
      var srcRe = new RegExp('^\\s*' + escapeRegex_(settings.sourceLine.prefix) + '\\s*[:.]', 'i');
      if (sb && sb.type === 'paragraph' && !sb.list && sb.tab === e.tab && srcRe.test(sb.text || '')) {
        ops.push({ op: 'styleSource', at: s, tab: e.tab, seq: seq++ });
      }
    }
  });

  entries.forEach(function (e) {
    var item = e.itemIndex !== null ? blocks[e.itemIndex] : null;
    if (item && item.type === 'figure' && item.pageBreakAfter && (e.captionIndex !== null || e.newText)) {
      warnings.push({ at: e.itemIndex, message: (e.newText || 'A figure') + ': a page break sits right after this ' +
        'figure, so its caption starts the next page. Move the page break below the caption.' });
    }
  });
  warnings = warnings.concat(findStaleMentions_(blocks, claimed, settings, renumbered));

  // summary.table / summary.figure count items by what they are; summary.kinds counts captions by kind
  var summary = { table: 0, figure: 0, ok: 0, fix: 0, missing: 0, orphan: 0, kinds: {} };
  settings.kinds.forEach(function (k) { summary.kinds[k.id] = 0; });
  entries.forEach(function (e) {
    summary[targetOf[e.kind]]++;
    summary.kinds[e.kind]++;
    summary[e.status]++;
  });

  return { entries: entries, ops: sortOps(ops), errors: errors, warnings: warnings, summary: summary };
}

/** An existing caption needs an edit when its text, style or tag is not yet right. */
function needsUpdate_(e, block) {
  return e.reasons.some(function (r) { return r === 'number' || r === 'style' || r === 'untagged'; }) ||
    block.tag !== e.kind;
}

function anchor_(e) {
  return e.itemIndex !== null ? e.itemIndex : e.captionIndex;
}

/** Where the caption of entry e belongs: before its item (kind captioned above) or after it. */
function insertAt_(e, settings) {
  return settings.position[e.kind] === 'above' ? e.itemIndex : e.itemIndex + 1;
}

function itemNoun_(block) {
  return block && block.type === 'table' ? 'table' : 'picture';
}

/** Label and aliases of a kind as one regex alternation, e.g. "Figure|Fig\.|Fig". */
function labelWords_(settings, kind) {
  return [settings.labels[kind]].concat(settings.aliases[kind] || []).map(function (w) {
    return escapeRegex_(String(w).trim());
  }).join('|');
}

/** Text such as "see Table 3" whose caption is being renumbered. Reported only, never changed. */
function findStaleMentions_(blocks, claimed, settings, renumbered) {
  var out = [];
  settings.kinds.forEach(function (k) {
    var kind = k.id;
    if (!Object.keys(renumbered[kind]).length) return;
    var re = new RegExp('\\b(' + labelWords_(settings, kind) + ')\\s+(\\d+(?:\\.\\d+)*)\\b', 'gi');
    blocks.forEach(function (b, j) {
      if (b.type !== 'paragraph' || claimed[j] || b.tag || b.list) return;
      var m;
      re.lastIndex = 0;
      while ((m = re.exec(b.text || '')) !== null) {
        var to = renumbered[kind][m[2]];
        if (to) {
          out.push({ at: j, message: 'Text mentions "' + m[0] + '", which becomes ' +
            settings.labels[kind].trim() + ' ' + to + '. Update the text by hand.' });
        }
      }
    });
  });
  return out;
}

/**
 * Order in which ops are applied: highest index first, so earlier indices stay valid. At the same index,
 * non-inserts go first (they do not shift anything), then inserts in reverse document order, so that two
 * captions inserted at one spot end up in document order.
 */
function sortOps(ops) {
  return ops.slice().sort(function (a, b) {
    if (a.at !== b.at) return b.at - a.at;
    var ai = a.op === 'insert' ? 1 : 0;
    var bi = b.op === 'insert' ? 1 : 0;
    if (ai !== bi) return ai - bi;
    return b.seq - a.seq;
  });
}

/**
 * Plan for adding one caption to the table or figure at body index itemIndex. Throws if that item is not a
 * table or figure, or already has a caption.
 */
function planInsertCaption(blocks, itemIndex, title, settings, kind) {
  var b = blocks[itemIndex];
  if (!b || (b.type !== 'table' && b.type !== 'figure')) {
    throw new Error('Put the cursor inside a table, or click an image, before adding a caption.');
  }
  kind = kind || b.type;
  var k = settings.kinds.filter(function (x) { return x.id === kind; })[0];
  if (!k) throw new Error('Unknown caption type "' + kind + '". Choose one from the list.');
  if (k.target !== b.type) {
    throw new Error(k.label.trim() + ' captions are for ' + (k.target === 'table' ? 'tables' : 'pictures') +
      ', but the cursor is on a ' + itemNoun_(b) + '.');
  }
  var plan = planCaptions(blocks, settings, { fixPlacement: false, insertMissing: false });
  var e = plan.entries.filter(function (x) { return x.itemIndex === itemIndex; })[0];
  if (e && e.captionIndex !== null) {
    throw new Error('This ' + itemNoun_(b) + ' already has a caption: "' + e.oldText + '". Edit that text in place.');
  }
  // With no title the caption is just "Table 4: ", and the cursor is left after it to type the title there.
  var text = formatPrefix(kind, '0', settings) + String(title || '').trim();
  return { op: 'insert', at: k.position === 'above' ? itemIndex : itemIndex + 1, tab: b.tab, text: text, kind: kind, seq: 0 };
}

/** Tagged captions of one kind, in document order: [{ at, text }]. Used for the List of Tables / Figures. */
function collectCaptions(blocks, kind) {
  var out = [];
  blocks.forEach(function (b, i) {
    if (b.type === 'paragraph' && b.tag === kind && !b.list) out.push({ at: i, text: b.text });
  });
  return out;
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = { parseCaption: parseCaption, formatPrefix: formatPrefix, planCaptions: planCaptions,
    planInsertCaption: planInsertCaption, collectCaptions: collectCaptions, sortOps: sortOps };
}

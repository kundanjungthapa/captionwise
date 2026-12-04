/**
 * Caption kinds, style profiles and settings validation. Pure: no Apps Script calls.
 *
 * A caption kind is a label with its own numbering, position, style and list. Table and Figure are built in;
 * the user can add more (Map, Chart or any label) that caption pictures or tables (owner, 2026-11-20).
 *
 * Profiles:
 * - "document" (default): the caption style is derived from the document's Normal text (font, size − 1, italic;
 *   tables above and left, figures below and centred), so a new user needs no settings at all;
 * - presets from the owner's house-styles skill (dev-bank, Purbanchal thesis, heat-and-health client).
 * A variant lists only what differs from the base, as the skill does. Values marked PROPOSED stay proposed until
 * the owner confirms them (see DECISIONS.md).
 */

// ---- Tunables -------------------------------------------------------------------------------------------
var DEFAULT_PROFILE_ID = 'document';
var ALIGNMENTS = ['LEFT', 'CENTER', 'RIGHT', 'JUSTIFY'];
var NUMBERING_MODES = ['flat', 'chapter']; // 'chapter' = "Table 5.3", chapter = count of Heading 1 above
var TAB_NUMBERING_MODES = ['continuous', 'perTab']; // across document tabs: one sequence, or restart per tab
var POSITIONS = ['above', 'below'];
var KIND_TARGETS = ['table', 'figure']; // what a kind captions: tables, or pictures (images, charts, drawings)
var BUILT_IN_KINDS = ['table', 'figure'];
var MAX_EXTRA_KINDS = 6;
var FONT_SIZE_MIN = 6;
var FONT_SIZE_MAX = 72;
var DOCUMENT_SIZE_STEP = 1; // caption size = Normal text size minus this
/** Offered under "Add caption type" so users learn these exist; each is a picture kind like Figure. */
var KIND_SUGGESTIONS = [{ label: 'Map', target: 'figure' }, { label: 'Chart', target: 'figure' }];

var BASE_PROFILE = {
  separator: ': ', // PROPOSED (only "Table 5.3: ..." is attested, in the client variant)
  numbering: 'flat', // PROPOSED (dev-bank says "numbered" only)
  tabNumbering: 'continuous', // a document's tabs are usually parts of one report
  placeholderTitle: '[Add caption title]', // used only where Fix all inserts many captions at once
  labels: { table: 'Table', figure: 'Figure' }, // 'Figure' wording: PROPOSED
  aliases: { table: ['Tab.'], figure: ['Fig.', 'Fig'] }, // also recognised, rewritten to the label
  position: { table: 'above', figure: 'below' },
  listTitles: { table: 'List of Tables', figure: 'List of Figures' },
  extraKinds: [], // [{ id, label, target, position, listTitle, style? }]
  sourceLine: null, // no source-line rule by default: source lines are left untouched
};

var DEVBANK_PROFILE = {
  name: 'Dev-bank report',
  style: {
    table: { fontFamily: 'Calibri', fontSize: 10, bold: false, italic: true, color: '#000000',
      alignment: 'CENTER', spaceBefore: 0, spaceAfter: 6 },
    figure: { fontFamily: 'Calibri', fontSize: 10, bold: false, italic: true, color: '#000000',
      alignment: 'CENTER', spaceBefore: 0, spaceAfter: 6 },
  },
};

var PROFILE_VARIANTS = {
  thesis: {
    name: 'Purbanchal University thesis',
    numbering: 'chapter',
    style: {
      table: { fontFamily: 'Times New Roman', bold: true, italic: false },
      figure: { fontFamily: 'Times New Roman', bold: true, italic: false },
    },
  },
  heatHealth: {
    name: 'Client: heat and health study',
    numbering: 'chapter', // "Table 5.3: ..."
    style: {
      table: { bold: true, italic: true },
      figure: { bold: false, italic: true },
    },
    sourceLine: { prefix: 'Source', italic: true, alignment: 'RIGHT' },
  },
};

// ---- Helpers --------------------------------------------------------------------------------------------

function deepMerge_(base, extra) {
  if (extra === undefined || extra === null) return clone_(base);
  if (typeof base !== 'object' || base === null || Array.isArray(base)) return clone_(extra);
  var out = clone_(base);
  Object.keys(extra).forEach(function (k) {
    out[k] = (k in out) ? deepMerge_(out[k], extra[k]) : clone_(extra[k]);
  });
  return out;
}

function clone_(v) {
  return v === undefined ? undefined : JSON.parse(JSON.stringify(v));
}

/** Ids and names of every profile, default first. */
function listProfiles() {
  var out = [{ id: 'document', name: 'Match this document (default)' }, { id: 'devbank', name: DEVBANK_PROFILE.name }];
  Object.keys(PROFILE_VARIANTS).forEach(function (id) {
    out.push({ id: id, name: PROFILE_VARIANTS[id].name });
  });
  return out;
}

/**
 * Caption style derived from the document's Normal text: same font and colour, one size smaller, italic.
 * normal = { fontFamily, fontSize, color } as read by DocAdapter.readNormalStyle_.
 */
function documentStyle_(normal) {
  if (!normal || !normal.fontFamily || typeof normal.fontSize !== 'number') {
    throw new Error('The document\'s Normal text style was not read, so "Match this document" cannot be used.');
  }
  var size = Math.max(FONT_SIZE_MIN, normal.fontSize - DOCUMENT_SIZE_STEP);
  var color = /^#[0-9a-fA-F]{6}$/.test(normal.color || '') ? normal.color : '#000000';
  function st(alignment, before, after) {
    return { fontFamily: normal.fontFamily, fontSize: size, bold: false, italic: true, color: color,
      alignment: alignment, spaceBefore: before, spaceAfter: after };
  }
  return { table: st('LEFT', 6, 3), figure: st('CENTER', 3, 6) };
}

/**
 * The full profile for an id. normal is the document's Normal text style; only the "document" profile needs it.
 * Throws on an unknown id.
 */
function getProfile(profileId, normal) {
  if (profileId === 'document') {
    return deepMerge_(BASE_PROFILE, { name: 'Match this document (default)', style: documentStyle_(normal) });
  }
  var devbank = deepMerge_(BASE_PROFILE, DEVBANK_PROFILE);
  if (profileId === 'devbank') return devbank;
  if (!PROFILE_VARIANTS[profileId]) {
    throw new Error('Unknown caption profile "' + profileId + '". Known: ' +
      listProfiles().map(function (p) { return p.id; }).join(', ') + '.');
  }
  return deepMerge_(devbank, PROFILE_VARIANTS[profileId]);
}

/** A new kind id from a label: lower-case letters and digits, unique among taken ids. */
function makeKindId(label, takenIds) {
  var base = 'k_' + (String(label).toLowerCase().replace(/[^a-z0-9]+/g, '').slice(0, 20) || 'kind');
  var id = base;
  for (var n = 2; (takenIds || []).indexOf(id) >= 0; n++) id = base + n;
  return id;
}

/**
 * Settings in use = profile + the document's own overrides, with every kind expanded:
 * s.kinds = [{ id, label, target, position, aliases, listTitle, builtIn }], and s.labels / s.style /
 * s.position / s.aliases / s.listTitles keyed by kind id (built-in and extra alike).
 * Validates the result and throws a clear message on any bad value, so a broken setting never reaches the
 * document. normal: the document's Normal text style (needed by the "document" profile).
 */
function resolveSettings(saved, normal) {
  saved = saved || {};
  var profileId = saved.profileId || DEFAULT_PROFILE_ID;
  var s = deepMerge_(getProfile(profileId, normal), saved.overrides || {});
  s.profileId = profileId;
  s.kinds = BUILT_IN_KINDS.map(function (id) {
    return { id: id, label: s.labels[id], target: id, position: s.position[id], aliases: s.aliases[id] || [],
      listTitle: s.listTitles[id], builtIn: true };
  });
  (s.extraKinds || []).forEach(function (k) {
    var id = k && k.id;
    s.kinds.push({ id: id, label: k.label, target: k.target, position: k.position, aliases: [],
      listTitle: k.listTitle, builtIn: false });
    if (!id) return; // reported by validateSettings
    s.labels[id] = k.label;
    s.position[id] = k.position;
    s.aliases[id] = [];
    s.listTitles[id] = k.listTitle;
    // an extra kind looks like the built-in kind it resembles, unless it has its own style
    s.style[id] = deepMerge_(s.style[KIND_TARGETS.indexOf(k.target) >= 0 ? k.target : 'figure'], k.style || {});
  });
  validateSettings(s);
  return s;
}

/** The kind ids that caption items of block type target ('table' or 'figure'), built-in kind first. */
function kindsFor(settings, target) {
  return settings.kinds.filter(function (k) { return k.target === target; }).map(function (k) { return k.id; });
}

function validateSettings(s) {
  var problems = [];
  var seenWords = {};
  if (!Array.isArray(s.extraKinds)) problems.push('Extra caption types must be a list.');
  else if (s.extraKinds.length > MAX_EXTRA_KINDS) problems.push('At most ' + MAX_EXTRA_KINDS + ' extra caption types are allowed.');
  (s.kinds || []).forEach(function (k) {
    var name = k.label && String(k.label).trim() ? '"' + String(k.label).trim() + '"' : 'a caption type';
    if (!k.builtIn) {
      if (typeof k.id !== 'string' || !/^k_[a-z0-9]{1,24}$/.test(k.id)) problems.push('The id of ' + name + ' is not valid.');
      if (KIND_TARGETS.indexOf(k.target) < 0) problems.push(name + ' must caption tables or pictures.');
    }
    var hasLabel = typeof k.label === 'string' && !!k.label.trim();
    if (!hasLabel) problems.push('A caption label is empty.');
    else if (/[\d:]/.test(k.label)) problems.push('The label ' + name + ' must not contain digits or ":".');
    var own = {}; // a kind may list its own label among its aliases (e.g. label "Fig.")
    (hasLabel ? [k.label] : []).concat(k.aliases || []).forEach(function (w) {
      var key = String(w).trim().toLowerCase();
      if (own[key]) return;
      own[key] = true;
      if (seenWords[key]) problems.push('The label "' + String(w).trim() + '" is used twice. Each caption type needs its own label.');
      seenWords[key] = true;
    });
    if (POSITIONS.indexOf(k.position) < 0) problems.push(name + ' captions must go above or below.');
    if (typeof k.listTitle !== 'string' || !k.listTitle.trim()) problems.push('The list title for ' + name + ' is empty.');
    var st = s.style && s.style[k.id];
    if (!st) { problems.push('No style for ' + name + ' captions.'); return; }
    if (typeof st.fontFamily !== 'string' || !st.fontFamily.trim()) problems.push('The font for ' + name + ' is empty.');
    if (typeof st.fontSize !== 'number' || st.fontSize < FONT_SIZE_MIN || st.fontSize > FONT_SIZE_MAX) {
      problems.push('The font size for ' + name + ' must be a number from ' + FONT_SIZE_MIN + ' to ' + FONT_SIZE_MAX + '.');
    }
    if (!/^#[0-9a-fA-F]{6}$/.test(st.color || '')) problems.push('The colour for ' + name + ' must look like #1B3A5C.');
    if (ALIGNMENTS.indexOf(st.alignment) < 0) problems.push('The alignment for ' + name + ' must be one of ' + ALIGNMENTS.join(', ') + '.');
  });
  var ids = (s.kinds || []).map(function (k) { return k.id; });
  if (ids.some(function (id, i) { return ids.indexOf(id) !== i; })) problems.push('Two caption types share an id.');
  if (typeof s.separator !== 'string' || !s.separator.trim()) problems.push('The separator must contain a visible character, such as ": ".');
  if (NUMBERING_MODES.indexOf(s.numbering) < 0) problems.push('Numbering must be one of ' + NUMBERING_MODES.join(', ') + '.');
  if (TAB_NUMBERING_MODES.indexOf(s.tabNumbering) < 0) {
    problems.push('Numbering across tabs must be one of ' + TAB_NUMBERING_MODES.join(', ') + '.');
  }
  if (problems.length) throw new Error('Caption settings are not valid:\n- ' + problems.join('\n- '));
  return true;
}

// ---- Sidebar preferences (per user, all documents) ------------------------------------------------------
// Day or night look, whether the captions list follows the cursor, and the two Fix all options.
var DEFAULT_PREFS = { theme: 'light', followCursor: true, fixPlacement: true, insertMissing: false };
var THEMES = ['light', 'dark'];

/** Saved preferences merged over the defaults. Throws on an unknown key or a wrong value. */
function resolvePrefs(saved) {
  var out = JSON.parse(JSON.stringify(DEFAULT_PREFS));
  if (saved === null || saved === undefined) return out;
  if (typeof saved !== 'object' || Array.isArray(saved)) throw new Error('Sidebar preferences must be an object.');
  Object.keys(saved).forEach(function (key) {
    if (!Object.prototype.hasOwnProperty.call(DEFAULT_PREFS, key)) throw new Error('Unknown sidebar preference "' + key + '".');
    var v = saved[key];
    if (key === 'theme' ? THEMES.indexOf(v) < 0 : typeof v !== 'boolean') {
      throw new Error('Sidebar preference "' + key + '" has a wrong value: ' + JSON.stringify(v) + '.');
    }
    out[key] = v;
  });
  return out;
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = { listProfiles: listProfiles, getProfile: getProfile, resolveSettings: resolveSettings,
    validateSettings: validateSettings, kindsFor: kindsFor, makeKindId: makeKindId,
    DEFAULT_PROFILE_ID: DEFAULT_PROFILE_ID, KIND_SUGGESTIONS: KIND_SUGGESTIONS,
    resolvePrefs: resolvePrefs, DEFAULT_PREFS: DEFAULT_PREFS };
}

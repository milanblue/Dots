/**
 * DOTS — tap when you catch yourself pulled out of non-judgmental awareness.
 *
 * Add this file to the same Apps Script project as Code.gs, plus the HTML file "DotsApp".
 * Then: Deploy → New deployment → Web app (Execute as: Me, Who has access: Only myself).
 *
 * Tabs it creates in your sheet (run "Dots: set up tabs" from the Dots menu once):
 *   Dots      — one row per dot: when, area, activity, tag, note, gap since the last dot
 *   Revision  — tonight's moments to replay: ones you starred, plus ones suggested automatically
 *   Dot review — this week by area and tag, and the notes digest
 */

const DOTS = {
  tags: [
    { key: 'Worry',   short: 'Wo', color: '#BA7517' },
    { key: 'Fear',    short: 'F',  color: '#E24B4A' },
    { key: 'Desire',  short: 'D',  color: '#D85A30' },
    { key: 'Need',    short: 'N',  color: '#D4537E' },
    { key: 'Default', short: 'Df', color: '#878787' },
    { key: 'Energy',  short: 'E',  color: '#7F77DD' },
  ],
  areas: ['Freelance', 'Own business', 'State Mastery', 'Golf', 'Family'],
  // A tag repeating this many times in one area on one day becomes a suggested revision.
  repeatTrigger: 3,
  // Quick picks: at most this many per tag in an area, each at most chipMax characters.
  chips: 6,
  chipMax: 12,
  // A note written this many times for a tag becomes a quick pick on its own.
  chipAuto: 3,
  // This many dots (any tag) within this many minutes is a "burst" and also becomes a suggestion.
  burstCount: 3,
  burstMinutes: 20,
  head: ['Timestamp', 'Date', 'Time', 'Area', 'Activity', 'Tag', 'Note', 'Gap (min)', 'Session', 'Revisit'],
  revHead: ['Date', 'Key', 'Moment', 'Source', 'What happened', 'Replayed', 'If-then for tomorrow', 'Added'],
  font: 'Inter',
};

// ---------- web app ----------

function doGet(e) {
  // Once the app has a private key, this page only opens with it (…/exec?k=KEY). The installed app uses the API instead.
  const key = PropertiesService.getScriptProperties().getProperty('DOTS_KEY');
  if (key && (!e || !e.parameter || e.parameter.k !== key)) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Dots lives in the app now.</p>').setTitle('Dots');
  }
  return HtmlService.createTemplateFromFile('DotsApp').evaluate()
    .setTitle('Dots')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

/** Everything the page needs when it opens. */
function dotsInit() {
  const ss = SpreadsheetApp.getActive();
  return dotsMemoRun_(() => {
    dotsEnsure_(ss);
    dotsRemoveToward_(ss);
    dotsTagRules_(ss, dotsConfig_(ss));
    if (typeof boardSync_ === 'function') {
      const dp = PropertiesService.getDocumentProperties(), sig = dp.getProperty('boardSig');
      try { boardSync_(ss); } catch (e) {}
      if (dp.getProperty('boardSig') !== sig) DOTS_MEMO = {};   // the board was rebuilt: read fresh
    }
    return dotsInitData_(ss);
  });
}

function dotsInitData_(ss) {
  const cfg = dotsConfig_(ss), areas = dotsAreas_(ss);
  return {
    tags: cfg.tags,
    areas,
    area: dotsUPGet_('dotsArea') || areas[0],
    activity: dotsUPGet_('dotsActivity') || '',
    session: dotsSession_(),
    today: dotsToday_(ss),
    chips: dotsChips_(ss, cfg),
    doing: dotsDoing_(ss),
    doingNotes: dotsDoingNotes_(ss),
    chipSecs: dotsChipSecs_(),
    detail: dotsUPGet_('dotsDetail') || '',
    kinds: dotsKinds_(), plans: dotsJSON_('dotsPlans'), mantras: dotsJSON_('dotsMantras'), goals: dotsJSON_('dotsGoals'), tagDesc: dotsJSON_('dotsTagDesc'), milestones: dotsJSON_('dotsMilestones'), mchecks: dotsJSON_('dotsMChecks'), words: dotsAnchorWords_(ss).slice(0, 8), rules: getRules(),
    garden: getGarden(),
    day: dotsDay_(ss),
    boost: dotsBoost_(ss),
  };
}

/** One tap: time, area, activity and tag in one row. Returns the dot plus any new suggestion. */
function logDot(area, activity, tag, ts, note) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = dotsEnsure_(ss);
    const tz = ss.getSpreadsheetTimeZone();
    const now = ts ? new Date(Number(ts)) : new Date();   // ts: a dot tapped while offline, sent later
    const p = PropertiesService.getUserProperties();
    p.setProperty('dotsArea', area || '');
    p.setProperty('dotsActivity', activity || '');
    const sess = dotsSession_();
    const today = dotsToday_(ss);
    // Gap: minutes since the last dot in this session, or since the session started.
    let since = null;
    const prev = today.filter(d => sess.id ? d.session === sess.id : true).pop();
    if (prev) since = new Date(prev.ts);
    else if (sess.id && sess.start) since = new Date(sess.start);
    let gap = since ? Math.round((now - since) / 60000 - (prev ? 0 : sess.pausedMs / 60000)) : '';
    if (gap !== '' && gap < 0) gap = 0;
    const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd');   // the sheet reads this as a date in its own time zone
    // How far into the current session (pauses taken out).
    const into = sess.id && sess.start ? Math.max(0, Math.round((now.getTime() - sess.start - (sess.pausedMs || 0) - (sess.pausedAt ? now.getTime() - sess.pausedAt : 0)) / 60000)) : '';
    sh.appendRow([now, day, Utilities.formatDate(now, tz, 'h:mm a'), area || '', activity || '', tag || '', String(note || '').trim(), gap, sess.id || '', false, into]);
    if (sh.getRange('K1').getValue() === '') sh.getRange('K1').setValue('Into session (min)').setFontWeight('bold').setBackground('#f3f3f3');
    const row = sh.getLastRow();
    sh.getRange(row, 1).setNumberFormat('yyyy-mm-dd h:mm:ss');
    sh.getRange(row, 2).setNumberFormat('ddd mmm d');
    sh.getRange(row, 10).insertCheckboxes();
    const dot = { row, ts: now.getTime(), time: Utilities.formatDate(now, tz, 'h:mm a'), area, activity, tag, note: String(note || '').trim(), gap, session: sess.id || '', into };
    const suggestion = dotsSuggest_(ss, today.concat([dot]), dot);
    dotsBoard_(ss);
    return { dot, suggestion };
  } finally {
    lock.releaseLock();
  }
}

/** Adds or replaces the note on a dot. */
function addNote(row, text) {
  const sh = dotsEnsure_(SpreadsheetApp.getActive());
  if (row < 2 || row > sh.getLastRow()) throw new Error('That dot is no longer there.');
  sh.getRange(row, 7).setValue(String(text || '').trim());
  dotsBoard_(SpreadsheetApp.getActive());
  return true;
}

/** Stars a dot so it shows up in tonight's revision. */
function markRevisit(row) {
  const ss = SpreadsheetApp.getActive();
  const sh = dotsEnsure_(ss);
  const v = dotsRead_(sh, row, 1, 1, 11)[0];
  sh.getRange(row, 10).setValue(true);
  const tz = ss.getSpreadsheetTimeZone();
  const t = Utilities.formatDate(new Date(v[0]), tz, 'h:mm a');
  const moment = [t, v[3], v[4], v[10] !== '' && v[10] != null ? v[10] + ' min in' : '', v[5]].filter(String).join(' · ');
  dotsAddRevision_(ss, 'dot:' + row, moment, 'Starred', v[6]);
  return true;
}

/** Removes the most recent dot (a mis-tap). */
function undoLastDot() {
  const sh = dotsEnsure_(SpreadsheetApp.getActive());
  if (sh.getLastRow() < 2) return false;
  sh.deleteRow(sh.getLastRow());
  dotsBoard_(SpreadsheetApp.getActive());
  return true;
}

// ---------- session timer ----------

function sessionStart() {
  const p = PropertiesService.getUserProperties();
  const s = dotsSession_();
  if (s.id && s.pausedAt) {          // resume
    s.pausedMs += Date.now() - s.pausedAt;
    s.pausedAt = 0;
  } else if (!s.id) {
    s.id = Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'MMdd-HHmm');
    s.start = Date.now(); s.pausedMs = 0; s.pausedAt = 0;
  }
  p.setProperty('dotsSession', JSON.stringify(s));
  return s;
}

function sessionPause() {
  const s = dotsSession_();
  if (s.id && !s.pausedAt) {
    s.pausedAt = Date.now();
    PropertiesService.getUserProperties().setProperty('dotsSession', JSON.stringify(s));
  }
  return s;
}

/**
 * Stops the timer and records the block on the Sessions tab:
 * date, start, end, active minutes (pauses left out), area, what you were doing, and its dots.
 * Then clears "what you're doing" so the next block starts empty.
 */
function sessionStop(area, activity) {
  const p = PropertiesService.getUserProperties();
  const s = dotsSession_();
  if (s.id && s.start) {
    const ss = SpreadsheetApp.getActive();
    dotsEnsure_(ss);
    const tz = ss.getSpreadsheetTimeZone();
    const end = s.pausedAt || Date.now();
    const mins = Math.max(0, Math.round((end - s.start - s.pausedMs) / 60000));
    if ((end - s.start - s.pausedMs) < dotsMinSession_() * 60000) {
      // Too short to keep (picked the wrong task): no session row, no water. Weeds tapped stay.
      p.deleteProperty('dotsSession');
      return Object.assign(dotsSession_(), { loggedRow: 0, mins: 0, short: dotsMinSession_() });
    }
    const dots = ss.getSheetByName('Dots');
    let count = 0;
    if (dots.getLastRow() > 1) {
      count = dotsRead_(dots, 2, 9, dots.getLastRow() - 1, 1).filter(r => String(r[0]) === s.id).length;
    }
    const sh = ss.getSheetByName('Sessions');
    sh.appendRow([Utilities.formatDate(new Date(s.start), tz, 'yyyy-MM-dd'),
      Utilities.formatDate(new Date(s.start), tz, 'h:mm a'), Utilities.formatDate(new Date(end), tz, 'h:mm a'),
      mins, area || p.getProperty('dotsArea') || '', activity || '', count, s.id]);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('ddd mmm d');
    var loggedRow = sh.getLastRow();
  }
  p.deleteProperty('dotsSession');
  p.setProperty('dotsActivity', '');
  p.setProperty('dotsDetail', '');
  return Object.assign(dotsSession_(), { loggedRow: loggedRow || 0, mins: s.id ? Math.max(0, Math.round(((s.pausedAt || Date.now()) - s.start - s.pausedMs) / 60000)) : 0 });
}

function dotsSession_() {
  try {
    const s = JSON.parse(dotsUPGet_('dotsSession') || '{}');
    return { id: s.id || '', start: s.start || 0, pausedMs: s.pausedMs || 0, pausedAt: s.pausedAt || 0 };
  } catch (e) {
    return { id: '', start: 0, pausedMs: 0, pausedAt: 0 };
  }
}

// ---------- tonight ----------

/** Tonight's revision list, today's dots and the notes digest. */
function getTonight() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const rv = ss.getSheetByName('Revision');
  const tz = ss.getSpreadsheetTimeZone();
  const key = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const out = [];
  if (rv.getLastRow() > 1) {
    dotsRead_(rv, 2, 1, rv.getLastRow() - 1, 12).forEach((r, i) => {
      const d = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]);
      // Today's moments, plus earlier ones not yet replayed.
      if (d === key || r[5] !== true) {
        out.push({ row: i + 2, key: String(r[1] || ''), date: d, today: d === key, moment: r[2], source: r[3], what: r[4], replayed: r[5] === true, ifthen: r[6],
          replay: String(r[8] || ''), weed: String(r[9] || ''), anchors: dotsWords_(r[10]), felt: String(r[11] || '') });
      }
    });
  }
  // Which area each moment came from, so the card can lead with it.
  const dsh = ss.getSheetByName('Dots');
  out.forEach(m => {
    const k = m.key, mm = /^(?:dot|burst):(\d+)$/.exec(k), rp = /^rep:([^|]*)\|/.exec(k);
    if (rp) m.area = rp[1];
    else if (mm && dsh && Number(mm[1]) <= dsh.getLastRow()) m.area = String(dotsRead_(dsh, Number(mm[1]), 4, 1, 1)[0][0] || '');
  });
  out.sort((a, b) => (a.replayed - b.replayed) || (a.source === 'Suggested' ? -1 : 1) - (b.source === 'Suggested' ? -1 : 1));
  return { moments: out, today: dotsToday_(ss), digest: dotsDigest_(ss, 7), words: dotsAnchorWords_(ss), areas: dotsAreas_(ss) };
}

/** Saves one revision moment. */
function saveRevision(row, what, replayed, ifthen, replay) {
  const rv = SpreadsheetApp.getActive().getSheetByName('Revision');
  if (replay) replayed = replay === 'Yes';
  rv.getRange(row, 5, 1, 3).setValues([[String(what || ''), !!replayed, String(ifthen || '')]]);
  if (replay) {
    if (rv.getRange('I1').getValue() === '') rv.getRange('I1').setValue('Replay').setFontWeight('bold').setBackground('#f3f3f3');
    rv.getRange(row, 9).setValue(replay);
  }
  return true;
}

function dotsReplay_(rv, row) {
  if (rv.getLastColumn() < 9) return '';
  return String(rv.getRange(row, 9).getValue() || '');
}

/** Moments from the last few weeks, newest first, for the History tab. */
function getRevisionHistory(days) {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const rv = ss.getSheetByName('Revision'), tz = ss.getSpreadsheetTimeZone();
  const since = Utilities.formatDate(new Date(Date.now() - (days || 21) * 86400000), tz, 'yyyy-MM-dd');
  const out = [];
  if (rv.getLastRow() > 1) {
    dotsRead_(rv, 2, 1, rv.getLastRow() - 1, 12).forEach((r, i) => {
      const d = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]);
      if (d < since || !r[2]) return;
      out.push({ row: i + 2, date: d, moment: r[2], source: r[3], what: r[4], replayed: r[5] === true, ifthen: r[6], replay: String(r[8] || (r[5] === true ? 'Yes' : '')), weed: String(r[9] || ''), anchors: dotsWords_(r[10]), felt: String(r[11] || '') });
    });
  }
  return out.reverse();
}

/** Adds your own moment (typed or picked from today's dots). */
function addMoment(text) {
  const ss = SpreadsheetApp.getActive();
  dotsAddRevision_(ss, 'me:' + Date.now(), String(text || '').trim(), 'Me', '');
  return true;
}

// ---------- suggestions ----------

function dotsSuggest_(ss, today, dot) {
  const cfg = dotsConfig_(ss);
  const made = [];
  if (dot.tag) {
    const same = today.filter(d => d.tag === dot.tag && d.area === dot.area);
    if (same.length >= cfg.repeatTrigger) {
      const times = same.map(d => d.time).join(', ');
      const notes = same.map(d => d.note).filter(String);
      const moment = `${dot.tag} ×${same.length} in ${dot.area || 'no area'} (${times})`;
      dotsAddRevision_(ss, `rep:${dot.area}|${dot.tag}`, moment, 'Suggested', notes.join(' / '));
      made.push(moment);
    }
  }
  const win = today.filter(d => dot.ts - d.ts <= cfg.burstMinutes * 60000);
  if (win.length >= cfg.burstCount) {
    const span = Math.max(1, Math.round((dot.ts - win[0].ts) / 60000));
    const what = [...new Set(win.map(d => d.activity || d.area).filter(String))].join(', ');
    const tags = [...new Set(win.map(d => d.tag).filter(String))].join(', ') || 'untagged';
    const moment = `Burst: ${win.length} dots in ${span} min · ${what} · ${tags}`;
    dotsAddRevision_(ss, `burst:${win[0].row}`, moment, 'Suggested', '');
    made.push(moment);
  }
  return made.length ? made[made.length - 1] : null;
}

/** Adds a revision moment, or updates the text of one with the same key today. */
function dotsAddRevision_(ss, key, moment, source, what) {
  const rv = ss.getSheetByName('Revision');
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();
  const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  if (rv.getLastRow() > 1) {
    const vals = dotsRead_(rv, 2, 1, rv.getLastRow() - 1, 2);
    for (let i = 0; i < vals.length; i++) {
      const d = vals[i][0] instanceof Date ? Utilities.formatDate(vals[i][0], tz, 'yyyy-MM-dd') : String(vals[i][0]);
      if (d === day && vals[i][1] === key) {
        rv.getRange(i + 2, 3).setValue(moment);
        if (what && !rv.getRange(i + 2, 5).getValue()) rv.getRange(i + 2, 5).setValue(what);
        return i + 2;
      }
    }
  }
  rv.appendRow([day, key, moment, source, what || '', false, '', now]);
  const r = rv.getLastRow();
  rv.getRange(r, 1).setNumberFormat('ddd mmm d');
  rv.getRange(r, 6).insertCheckboxes();
  rv.getRange(r, 8).setNumberFormat('h:mm a');
  return r;
}

// ---------- digest ----------

/**
 * Notes from the last `days` days.
 * repeated: notes you keep writing (same words), most frequent first.
 * byTag: each tag, most frequent first, with its notes in time order.
 */
function dotsDigest_(ss, days) {
  const sh = ss.getSheetByName('Dots');
  const tz = ss.getSpreadsheetTimeZone();
  const since = Date.now() - days * 86400000;
  const rows = sh.getLastRow() > 1 ? dotsRead_(sh, 2, 1, sh.getLastRow() - 1, DOTS.head.length) : [];
  const dots = rows.filter(r => r[0] instanceof Date && r[0].getTime() >= since).map(r => ({
    ts: r[0].getTime(), when: Utilities.formatDate(r[0], tz, 'EEE h:mm a'), area: r[3], activity: r[4], tag: r[5], note: String(r[6] || '').trim(),
  }));
  const norm = s => s.toLowerCase().replace(/[^\p{L}\p{N} ]/gu, '').replace(/\s+/g, ' ').trim();
  const rep = {};
  dots.filter(d => d.note).forEach(d => {
    const k = norm(d.note);
    if (!k) return;
    rep[k] = rep[k] || { note: d.note, count: 0, tags: new Set(), areas: new Set(), last: '' };
    rep[k].count++; rep[k].tags.add(d.tag || 'untagged'); rep[k].areas.add(d.area || '—'); rep[k].last = d.when;
  });
  const repeated = Object.values(rep).filter(x => x.count > 1).sort((a, b) => b.count - a.count)
    .map(x => ({ note: x.note, count: x.count, tags: [...x.tags].join(', '), areas: [...x.areas].join(', '), last: x.last }));
  const byTag = {};
  dots.forEach(d => {
    const t = d.tag || 'Untagged';
    byTag[t] = byTag[t] || { tag: t, count: 0, notes: [] };
    byTag[t].count++;
    if (d.note) byTag[t].notes.push({ when: d.when, area: d.area, activity: d.activity, note: d.note });
  });
  const tags = Object.values(byTag).sort((a, b) => b.count - a.count);
  return { days, total: dots.length, noted: dots.filter(d => d.note).length, repeated, byTag: tags };
}

/** Writes the digest to a Google Doc (one doc, refreshed each time) and returns its link. */
function makeDigestDoc() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const g = dotsDigest_(ss, 7);
  const p = PropertiesService.getDocumentProperties();
  let doc;
  try { doc = DocumentApp.openById(p.getProperty('dotsDigestDoc')); } catch (e) { doc = null; }
  if (!doc) { doc = DocumentApp.create('Dot notes digest'); p.setProperty('dotsDigestDoc', doc.getId()); }
  const b = doc.getBody();
  b.clear();
  const tz = ss.getSpreadsheetTimeZone();
  b.appendParagraph('Dot notes · last 7 days').setHeading(DocumentApp.ParagraphHeading.TITLE);
  b.appendParagraph(`${g.total} dots, ${g.noted} with notes. Updated ${Utilities.formatDate(new Date(), tz, 'EEE MMM d, h:mm a')}.`);
  b.appendParagraph('Notes you keep writing').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  if (!g.repeated.length) b.appendParagraph('No repeated notes yet.');
  g.repeated.forEach(r => b.appendListItem(`×${r.count}  ${r.note}  (${r.tags} · ${r.areas} · last ${r.last})`));
  b.appendParagraph('By tag, in time order').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  g.byTag.forEach(t => {
    b.appendParagraph(`${t.tag} · ${t.count} dots`).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    if (!t.notes.length) b.appendParagraph('No notes yet. Next time this one shows up, say a line about what happened.');
    t.notes.forEach(n => b.appendListItem(`${n.when} · ${[n.area, n.activity].filter(String).join(' · ')} — ${n.note}`));
  });
  b.appendParagraph('Tonight\'s revision').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  getTonight().moments.filter(m => m.today).forEach(m =>
    b.appendListItem(`${m.replayed ? '✓ ' : ''}${m.moment}${m.what ? ' — ' + m.what : ''}${m.ifthen ? ' → ' + m.ifthen : ''}`));
  doc.saveAndClose();
  return doc.getUrl();
}

// ---------- sheet setup ----------

/** Menu: creates or tidies the Dots, Revision and Dot review tabs. Safe to re-run. */
function dotsSetup() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  PropertiesService.getDocumentProperties().deleteProperty('dotsTagRules');
  dotsTagRules_(ss, dotsConfig_(ss));
  if (typeof buildBoard === 'function') buildBoard();
  else dotsReview_(ss);
}

function dotsMenu_() {
  SpreadsheetApp.getUi().createMenu('Dots')
    .addItem('Build / refresh Today (apply settings)', 'dotsSetup')
    .addItem('Make notes digest (Google Doc)', 'dotsDigestMenu')
    .addToUi();
}

function dotsDigestMenu() {
  const url = makeDigestDoc();
  const html = HtmlService.createHtmlOutput(`<p style="font-family:sans-serif">Digest ready: <a href="${url}" target="_blank">open the document</a></p>`).setWidth(320).setHeight(80);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Dot notes digest');
}

function dotsEnsure_(ss) {
  let sh = ss.getSheetByName('Dots');
  if (!sh) {
    sh = ss.insertSheet('Dots');
    sh.getRange(1, 1, 1, DOTS.head.length).setValues([DOTS.head]).setFontWeight('bold').setBackground('#f3f3f3');
    sh.setFrozenRows(1);
    [150, 90, 70, 110, 200, 80, 300, 70, 90, 60].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.getRange('G:G').setWrap(true);
  }
  if (!ss.getSheetByName('Dot settings')) dotsSettingsTab_(ss);
  if (!ss.getSheetByName('Areas')) dotsAreasTab_(ss);
  if (!ss.getSheetByName('Sessions')) {
    const se = ss.insertSheet('Sessions');
    se.getRange(1, 1, 1, 8).setValues([['Date', 'Start', 'End', 'Active min', 'Area', 'What you were doing', 'Dots', 'Session']])
      .setFontWeight('bold').setBackground('#f3f3f3');
    se.setFrozenRows(1);
    [100, 80, 80, 80, 120, 280, 60, 90].forEach((w, i) => se.setColumnWidth(i + 1, w));
    se.hideColumns(8);
  }
  let rv = ss.getSheetByName('Revision');
  if (!rv) {
    rv = ss.insertSheet('Revision');
    rv.getRange(1, 1, 1, DOTS.revHead.length).setValues([DOTS.revHead]).setFontWeight('bold').setBackground('#f3f3f3');
    rv.setFrozenRows(1);
    [90, 10, 320, 90, 280, 80, 280, 70].forEach((w, i) => rv.setColumnWidth(i + 1, w));
    rv.hideColumns(2);
    rv.getRange('C:G').setWrap(true);
    rv.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Suggested').setFontColor('#854F0B').setBackground('#FAEEDA').setRanges([rv.getRange('D2:D')]).build()]);
  }
  return sh;
}

/** Dot review: this week's tags by area, and the busiest hours. Formulas read the Dots tab. */
function dotsReview_(ss) {
  let s = ss.getSheetByName('Dot review');
  if (!s) s = ss.insertSheet('Dot review');
  s.clear();
  s.setHiddenGridlines(true);
  s.setColumnWidth(1, 24);
  const wk = 'Dots!$B$2:$B';
  const start = '(TODAY()-WEEKDAY(TODAY(),3))';
  s.getRange('B2').setValue('Dot review · this week').setFontSize(18).setFontWeight('bold');
  s.getRange('B3').setValue('Share of each tag by area. Darker means that pull shows up more there.').setFontColor('#6b6b6b');
  const tags = dotsConfig_(ss).tags.map(t => t.key);
  s.getRange(5, 2, 1, tags.length + 2).setValues([['Area', 'Dots'].concat(tags)]).setFontWeight('bold').setBackground('#f3f3f3');
  const areas = dotsAreas_(ss).concat(['All areas']);
  areas.forEach((a, i) => {
    const r = 6 + i;
    s.getRange(r, 2).setValue(a);
    const cond = a === 'All areas' ? '' : `,Dots!$D$2:$D,$B${r}`;
    s.getRange(r, 3).setFormula(`=COUNTIFS(${wk},">="&${start}${cond})`);
    tags.forEach((t, j) => {
      const c = 4 + j;
      const col = String.fromCharCode(64 + c);
      s.getRange(r, c).setFormula(`=IF($C${r}=0,"",COUNTIFS(${wk},">="&${start}${cond},Dots!$F$2:$F,${col}$5)/$C${r})`);
    });
  });
  const last = 5 + areas.length;
  s.getRange(6, 4, areas.length, tags.length).setNumberFormat('0%;;""').setHorizontalAlignment('center');
  s.getRange(6, 3, areas.length, 1).setHorizontalAlignment('center');
  s.getRange(last, 2, 1, tags.length + 2).setFontWeight('bold').setBorder(true, null, null, null, null, null);
  s.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpointWithValue('#ffffff', SpreadsheetApp.InterpolationType.NUMBER, '0')
    .setGradientMaxpointWithValue('#F0997B', SpreadsheetApp.InterpolationType.NUMBER, '1')
    .setRanges([s.getRange(6, 4, areas.length, tags.length)]).build()]);
  // Average gap between dots, per area (longer is better).
  const g0 = last + 2;
  s.getRange(g0, 2).setValue('Space between dots · this week').setFontWeight('bold');
  s.getRange(g0 + 1, 2, 1, 3).setValues([['Area', 'Avg gap (min)', 'Longest (min)']]).setFontWeight('bold').setBackground('#f3f3f3');
  dotsAreas_(ss).forEach((a, i) => {
    const r = g0 + 2 + i;
    s.getRange(r, 2).setValue(a);
    s.getRange(r, 3).setFormula(`=IFERROR(ROUND(AVERAGEIFS(Dots!$H$2:$H,${wk},">="&${start},Dots!$D$2:$D,$B${r},Dots!$H$2:$H,">0")),"")`);
    s.getRange(r, 4).setFormula(`=IFERROR(MAXIFS(Dots!$H$2:$H,${wk},">="&${start},Dots!$D$2:$D,$B${r}),"")`);
  });
  s.getRange(g0 + 2, 3, dotsAreas_(ss).length, 2).setHorizontalAlignment('center');
  s.setColumnWidth(2, 140);
  for (let c = 3; c <= tags.length + 3; c++) s.setColumnWidth(c, 90);
}

// ---------- helpers ----------

function dotsAreas_(ss) {
  if (DOTS_MEMO) return DOTS_MEMO.areas || (DOTS_MEMO.areas = dotsAreasRaw_(ss));
  return dotsAreasRaw_(ss);
}

function dotsAreasRaw_(ss) {
  const own = dotsConfig_(ss).areas;
  if (own.length) return own;
  const g = ss.getSheetByName('Goals');
  const set = [];
  if (g && g.getLastRow() > 1) {
    dotsRead_(g, 2, 1, g.getLastRow() - 1, 1).forEach(([a]) => {
      a = String(a).trim();
      if (a && set.indexOf(a) < 0) set.push(a);
    });
  }
  DOTS.areas.forEach(a => { if (set.indexOf(a) < 0) set.push(a); });
  return set;
}

function dotsToday_(ss) {
  const sh = ss.getSheetByName('Dots');
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const key = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const n = Math.min(sh.getLastRow() - 1, 400);           // today's dots are always near the bottom
  const first = sh.getLastRow() - n + 1;
  return dotsRead_(sh, first, 1, n, 11)
    .map((r, i) => ({ r, row: first + i }))
    .filter(x => x.r[0] instanceof Date && Utilities.formatDate(x.r[0], tz, 'yyyy-MM-dd') === key)
    .map(({ r, row }) => ({
      row, ts: r[0].getTime(), time: Utilities.formatDate(r[0], tz, 'h:mm a'), area: r[3], activity: r[4],
      tag: r[5], note: r[6], gap: r[7], session: String(r[8] || ''), revisit: r[9] === true, into: r[10] === '' ? null : r[10],
    }));
}

// ---------- Dot settings tab ----------

/**
 * Reads the Dot settings tab. Tags: name, letters on the button, and the colour you fill the
 * third cell with. Areas: one per row. Rules: the numbers that make a suggestion.
 * The web app reads this each time it opens, so no redeploy is needed after an edit.
 */
function dotsConfig_(ss) {
  if (DOTS_MEMO) return DOTS_MEMO.cfg || (DOTS_MEMO.cfg = dotsConfigRaw_(ss));
  return dotsConfigRaw_(ss);
}

function dotsConfigRaw_(ss) {
  const s = ss.getSheetByName('Dot settings');
  const cfg = { tags: DOTS.tags, areas: [], repeatTrigger: DOTS.repeatTrigger, burstCount: DOTS.burstCount, burstMinutes: DOTS.burstMinutes };
  if (!s) return cfg;
  const vals = dotsRead_(s, 'B5:E16');
  const fills = s.getRange('D5:D16').getBackgrounds();
  const tags = [];
  vals.forEach((r, i) => {
    const key = String(r[0]).trim();
    if (!key) return;
    let color = String(fills[i][0] || '').toLowerCase();
    if (!color || color === '#ffffff') color = String(r[2]).trim() || '#878787';
    tags.push({ key, short: String(r[1]).trim() || key.slice(0, 2), color, side: /^toward/i.test(String(r[3]).trim()) ? 'Toward' : 'Away' });
  });
  // The Toward side was retired: only the patterns you notice (weeds) are buttons.
  const away = tags.filter(t => t.side !== 'Toward');
  if (away.length) cfg.tags = away;
  const at = ss.getSheetByName('Areas');
  cfg.areas = at && at.getLastRow() > 1
    ? dotsRead_(at, 2, 1, at.getLastRow() - 1, 1).map(r => String(r[0]).trim()).filter(String)
    : dotsRead_(s, 'F5:F20').map(r => String(r[0]).trim()).filter(String);
  const J = dotsRead_(s, 'J5:J7'), n = (i, d) => { const v = Number(J[i][0]); return v > 0 ? v : d; };
  cfg.repeatTrigger = n(0, DOTS.repeatTrigger);
  cfg.burstCount = n(1, DOTS.burstCount);
  cfg.burstMinutes = n(2, DOTS.burstMinutes);
  return cfg;
}

/** Creates the Dot settings tab with the current buttons, areas and rules. */
function dotsSettingsTab_(ss) {
  const areas = dotsAreas_(ss);
  const s = ss.insertSheet('Dot settings');
  s.setHiddenGridlines(true);
  s.setColumnWidth(1, 24);
  s.getRange('B2').setValue('Dot settings').setFontSize(18).setFontWeight('bold');
  s.getRange('B3').setValue('Edit here, then reload the Dots page. To change a colour, fill the Colour cell (paint bucket). Run Dots → Set up tabs / apply settings to recolour the Dots tab.')
    .setFontColor('#6b6b6b');
  s.getRange('B4:E4').setValues([['Tag (button name)', 'Letters on button', 'Colour', 'Side']]).setFontWeight('bold').setBackground('#f3f3f3');
  s.getRange(5, 2, DOTS.tags.length, 2).setValues(DOTS.tags.map(t => [t.key, t.short]));
  s.getRange(5, 4, DOTS.tags.length, 1).setBackgrounds(DOTS.tags.map(t => [t.color]));
  s.getRange('B5:D16').setBorder(null, null, true, null, null, true, '#e5e5e5', SpreadsheetApp.BorderStyle.SOLID);
  s.getRange('F4').setValue('Areas').setFontWeight('bold').setBackground('#f3f3f3');
  s.getRange(5, 6, areas.length, 1).setValues(areas.map(a => [a]));
  s.getRange('H4:J4').setValues([['Suggest a revision when…', '', 'Number']]).setFontWeight('bold').setBackground('#f3f3f3');
  s.getRange('H5:J7').setValues([
    ['Same tag, same area, same day', '', DOTS.repeatTrigger],
    ['Dots close together (count)', '', DOTS.burstCount],
    ['…within this many minutes', '', DOTS.burstMinutes]]);
  s.getRange('B19').setValue('Up to 12 tags. Leave a row blank to remove a button. Areas show in the page\'s area menu; leave them all blank to use your Goals areas.')
    .setFontColor('#6b6b6b').setFontSize(9);
  [160, 120, 80, 24, 160, 24, 220, 10, 70].forEach((w, i) => s.setColumnWidth(i + 2, w));
}

/** Colours the Tag column on the Dots tab and keeps its dropdown in step with the settings. */
function dotsTagRules_(ss, cfg) {
  const sh = ss.getSheetByName('Dots');
  if (!sh) return;
  const key = cfg.tags.map(t => t.key + t.color).join('|');
  const p = PropertiesService.getDocumentProperties();
  if (p.getProperty('dotsTagRules') === key) return;
  sh.setConditionalFormatRules(cfg.tags.map(t => SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(t.key).setFontColor(t.color).setBold(true).setRanges([sh.getRange('F2:F')]).build()));
  sh.getRange('F2:F').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(cfg.tags.map(t => t.key), true).setAllowInvalid(true).build());
  p.setProperty('dotsTagRules', key);
}

/** Refreshes the Today log if the Board file is in the project. */
function dotsBoard_(ss) {
  if (typeof boardFillLog_ === 'function') { try { boardFillLog_(ss); } catch (e) {} }
}

// ---------- quick picks ----------

/**
 * Quick picks for each area and tag: { area: { tag: [..] } }.
 * Yours from the Areas tab first, then any note you've written at least three times
 * for that area and tag in the last 30 days (12 characters or fewer).
 */
function dotsChips_(ss, cfg) {
  const out = {};
  dotsPicks_(ss).forEach(p => {
    out[p.area] = out[p.area] || {};
    (out[p.area][p.tag] = out[p.area][p.tag] || []).push(p.pick);
  });
  const sh = ss.getSheetByName('Dots');
  const since = Date.now() - 30 * 86400000, counts = {};
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(sh.getLastRow() - 1, 3000);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 7).forEach(r => {
      if (!(r[0] instanceof Date) || r[0].getTime() < since) return;
      const area = String(r[3] || ''), tag = String(r[5] || ''), note = String(r[6] || '').trim();
      if (!tag || !note || note.length > DOTS.chipMax) return;
      const k = area + '|' + tag + '|' + note.toLowerCase();
      counts[k] = counts[k] || { area, tag, note, n: 0 };
      counts[k].n++;
    });
  }
  Object.values(counts).filter(x => x.n >= DOTS.chipAuto).sort((a, b) => b.n - a.n).forEach(x => {
    out[x.area] = out[x.area] || {};
    const list = out[x.area][x.tag] = out[x.area][x.tag] || [];
    if (!list.some(y => y.toLowerCase() === x.note.toLowerCase())) list.push(x.note);
  });
  Object.keys(out).forEach(a => Object.keys(out[a]).forEach(t => { out[a][t] = out[a][t].slice(0, DOTS.chips); }));
  return out;
}

// ---------- stats ----------

/** Dots for the Stats page: today, this week (from Monday) or this cycle (last 12 weeks). */
function getStats(range) {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();
  const todayKey = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  let back = 0;
  if (range === 'week') back = Number(Utilities.formatDate(now, tz, 'u')) - 1;
  if (range === 'cycle') back = 83;
  const startKey = Utilities.formatDate(new Date(now.getTime() - back * 86400000), tz, 'yyyy-MM-dd');
  const sh = ss.getSheetByName('Dots');
  const dots = [];
  if (sh.getLastRow() > 1) {
    dotsRead_(sh, 2, 1, sh.getLastRow() - 1, DOTS.head.length).forEach((r, i) => {
      if (!(r[0] instanceof Date)) return;
      const key = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
      if (key < startKey || key > todayKey) return;
      const hm = Utilities.formatDate(r[0], tz, 'H:m').split(':');
      dots.push({ row: i + 2, activity: String(r[4] || ''), day: key, time: Utilities.formatDate(r[0], tz, 'h:mm a'), min: Number(hm[0]) * 60 + Number(hm[1]),
        area: String(r[3] || ''), tag: String(r[5] || ''), note: String(r[6] || '').trim(), gap: typeof r[7] === 'number' ? r[7] : '' });
    });
  }
  // Notes and quick picks used at least twice in this range.
  const rep = {};
  dots.filter(d => d.note).forEach(d => {
    const k = d.note.toLowerCase();
    rep[k] = rep[k] || { note: d.note, count: 0, tags: {} };
    rep[k].count++; rep[k].tags[d.tag] = (rep[k].tags[d.tag] || 0) + 1;
  });
  const repeated = Object.values(rep).filter(x => x.count > 1).sort((a, b) => b.count - a.count).slice(0, 6)
    .map(x => ({ note: x.note, count: x.count, tag: Object.keys(x.tags).sort((a, b) => x.tags[b] - x.tags[a])[0] }));
  // Moments waiting for tonight's revision.
  let revisit = 0;
  const rv = ss.getSheetByName('Revision');
  if (rv.getLastRow() > 1) {
    dotsRead_(rv, 2, 1, rv.getLastRow() - 1, 6).forEach(r => {
      const d = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]);
      if (r[2] && r[5] !== true && (d === todayKey || d < todayKey)) revisit++;
    });
  }
  // The same stretch just before, for "Toward ↑ from …".
  const prevTags = [];
  if (range !== 'cycle' && sh.getLastRow() > 1) {
    const len = range === 'week' ? 7 : 1;
    const pEnd = Utilities.formatDate(new Date(new Date(startKey + 'T12:00:00').getTime() - 86400000), tz, 'yyyy-MM-dd');
    const pStart = Utilities.formatDate(new Date(new Date(startKey + 'T12:00:00').getTime() - len * 86400000), tz, 'yyyy-MM-dd');
    const n = Math.min(sh.getLastRow() - 1, 4000);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 6).forEach(r => {
      if (!(r[0] instanceof Date)) return;
      const k = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
      if (k >= pStart && k <= pEnd && r[5]) prevTags.push(String(r[5]));
    });
  }
  return { range: range || 'today', dots, repeated, revisit, prevTags };
}

// ---------- setup page ----------
// The Areas tab holds three small tables the Setup page edits:
//   A:C  Area | Goal | Goal date        E:G  Area | Tag | Quick pick        I:J  Cycle starts | Cycle ends

function dotsAreasTab_(ss) {
  const old = ss.getSheetByName('Dot settings');
  const areas = old ? old.getRange('F5:F20').getValues().map(r => String(r[0]).trim()).filter(String) : [];
  const list = areas.length ? areas : dotsAreas_(ss);
  const t = ss.insertSheet('Areas');
  t.getRange('A1:C1').setValues([['Area', 'Goal', 'Goal date']]);
  t.getRange('E1:G1').setValues([['Area', 'Tag', 'Quick pick']]);
  t.getRange('I1:J1').setValues([['Cycle starts', 'Cycle ends']]);
  t.getRange('L1:M1').setValues([['Area', 'What I\'m doing']]);
  t.getRange('A1:M1').setFontWeight('bold').setBackground('#f3f3f3');
  ['D1', 'H1', 'K1'].forEach(a => t.getRange(a).setBackground(null));
  if (list.length) t.getRange(2, 1, list.length, 1).setValues(list.map(a => [a]));
  const tz = ss.getSpreadsheetTimeZone(), now = new Date();
  const back = Number(Utilities.formatDate(now, tz, 'u')) - 1;           // this Monday
  const start = new Date(now.getTime() - back * 86400000);
  t.getRange('I2:J2').setValues([[Utilities.formatDate(start, tz, 'yyyy-MM-dd'),
    Utilities.formatDate(new Date(start.getTime() + 83 * 86400000), tz, 'yyyy-MM-dd')]]);
  t.getRange('C2:C').setNumberFormat('mmm d, yyyy');
  t.getRange('I2:J2').setNumberFormat('mmm d, yyyy');
  [140, 300, 100, 20, 140, 110, 140, 20, 110, 110, 20, 140, 220].forEach((w, i) => t.setColumnWidth(i + 1, w));
  dotsSeedDoing_(ss, t);
  t.setFrozenRows(1);
  try { ss.setNamedRange('CycleStart', t.getRange('I2')); } catch (e) {}
  if (old && areas.length) {
    old.getRange('F5:F20').clearContent();
    old.getRange('F4').setValue('Areas → now on the Areas tab');
  }
  return t;
}

function dotsAreasSheet_(ss) {
  if (DOTS_MEMO && DOTS_MEMO.areasSheet) return DOTS_MEMO.areasSheet;
  const t = ss.getSheetByName('Areas') || dotsAreasTab_(ss);
  if (DOTS_MEMO) { DOTS_MEMO.areasSheet = t; delete DOTS_MEMO['all:Areas']; }
  if (t.getRange('L1').getValue() === '') {                 // tabs made before the task list existed
    t.getRange('L1:M1').setValues([['Area', 'What I\'m doing']]).setFontWeight('bold').setBackground('#f3f3f3');
    t.setColumnWidth(12, 140); t.setColumnWidth(13, 220);
    dotsSeedDoing_(ss, t);
  }
  if (t.getRange('N1').getValue() === '') {
    t.getRange('N1').setValue('Exactly what I\'m practising').setFontWeight('bold').setBackground('#f3f3f3');
    t.setColumnWidth(14, 320);
  }
  return t;
}

function dotsPicks_(ss) {
  const t = dotsAreasSheet_(ss), n = t.getLastRow() - 1;
  if (n < 1) return [];
  return dotsRead_(t, 2, 5, n, 3)
    .map(r => ({ area: String(r[0]).trim(), tag: String(r[1]).trim(), pick: String(r[2]).trim() }))
    .filter(p => p.area && p.tag && p.pick);
}

function dotsDateKey_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v || '').trim();
}

/** Everything the Setup page shows. */
function getSetup() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const t = dotsAreasSheet_(ss), tz = ss.getSpreadsheetTimeZone(), n = t.getLastRow() - 1;
  const areas = n < 1 ? [] : dotsRead_(t, 2, 1, n, 3)
    .filter(r => String(r[0]).trim())
    .map(r => ({ name: String(r[0]).trim(), goal: String(r[1] || ''), date: dotsDateKey_(r[2], tz) }));
  const picks = {};
  dotsPicks_(ss).forEach(p => {
    picks[p.area] = picks[p.area] || {};
    (picks[p.area][p.tag] = picks[p.area][p.tag] || []).push(p.pick);
  });
  const c = dotsRead_(t, 'I2:J2')[0];
  return { tags: dotsConfig_(ss).tags, areas, picks, cycle: { start: dotsDateKey_(c[0], tz), end: dotsDateKey_(c[1], tz) }, chipSecs: dotsChipSecs_(), dailyGoal: dotsDailyGoal_(), minSession: dotsMinSession_(), kinds: dotsKinds_(), plans: dotsJSON_('dotsPlans'), mantras: dotsJSON_('dotsMantras'), goals: dotsJSON_('dotsGoals'), tagDesc: dotsJSON_('dotsTagDesc'), milestones: dotsJSON_('dotsMilestones'), mchecks: dotsJSON_('dotsMChecks'), rules: getRules(), doing: dotsDoing_(ss),
    sheet: { name: ss.getName(), url: ss.getUrl() },
    today: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd') };
}

/** Cycle dates as yyyy-MM-dd. */
function saveCycle(start, end) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  t.getRange('I2:J2').setValues([[start || '', end || '']]);
  try { ss.setNamedRange('CycleStart', t.getRange('I2')); } catch (e) {}
  return getSetup();
}

/**
 * Adds an area (oldName empty) or updates one. Renaming also renames it in your quick picks
 * and in the dot log, so its history and stats stay together.
 */
function saveArea(oldName, name, goal, date) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  const lock = LockService.getDocumentLock(); lock.waitLock(10000);
  try {
    name = String(name || '').trim();
    if (!name) throw new Error('Give the area a name.');
    const n = Math.max(t.getLastRow() - 1, 0);
    const names = n ? dotsRead_(t, 2, 1, n, 1).map(r => String(r[0]).trim()) : [];
    if (name !== oldName && names.indexOf(name) >= 0) throw new Error(name + ' is already an area.');
    let i = oldName ? names.indexOf(oldName) : -1;
    if (i < 0) { i = names.indexOf(''); if (i < 0) i = names.length; }
    t.getRange(i + 2, 1, 1, 3).setValues([[name, goal || '', date || '']]);
    if (oldName && oldName !== name) {
      dotsReplaceIn_(t.getRange('E2:E'), oldName, name);
      const d = ss.getSheetByName('Dots');
      if (d) dotsReplaceIn_(d.getRange('D2:D'), oldName, name);
      const p = PropertiesService.getUserProperties();
      if (p.getProperty('dotsArea') === oldName) p.setProperty('dotsArea', name);
      const k = dotsKinds_();
      if (k[oldName]) { k[name] = k[oldName]; delete k[oldName]; p.setProperty('dotsKinds', JSON.stringify(k)); }
      const tr = dotsTrees_();
      if (tr[oldName]) { tr[name] = tr[oldName]; delete tr[oldName]; p.setProperty('dotsTrees', JSON.stringify(tr)); }
      ['dotsMantras', 'dotsGoals'].forEach(key => { const o = dotsJSON_(key); if (o[oldName] != null) { o[name] = o[oldName]; delete o[oldName]; p.setProperty(key, JSON.stringify(o)); } });
      const pl = dotsJSON_('dotsPlans'), npl = {};
      Object.keys(pl).forEach(k => { const i = k.indexOf('|'); npl[k.slice(0, i) === oldName ? name + k.slice(i) : k] = pl[k]; });
      p.setProperty('dotsPlans', JSON.stringify(npl));
    }
  } finally { lock.releaseLock(); }
  dotsAfterSetup_(ss);
  return getSetup();
}

/** Removes an area and its quick picks. Dots already logged under it are kept. */
function deleteArea(name) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  dotsDeleteRows_(t, 1, 3, r => String(r[0]).trim() === name);
  dotsDeleteRows_(t, 5, 3, r => String(r[0]).trim() === name);
  dotsAfterSetup_(ss);
  return getSetup();
}

function addPick(area, tag, pick) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  pick = String(pick || '').trim().slice(0, DOTS.chipMax);
  if (!pick) return getSetup();
  const have = dotsPicks_(ss).filter(p => p.area === area && p.tag === tag);
  if (have.some(p => p.pick.toLowerCase() === pick.toLowerCase())) return getSetup();
  if (have.length >= DOTS.chips) throw new Error('Up to ' + DOTS.chips + ' quick picks per tag. Remove one first.');
  const col = t.getRange('E2:E' + Math.max(t.getLastRow(), 2)).getValues();
  let r = col.findIndex(x => !String(x[0]).trim());
  r = r < 0 ? col.length + 2 : r + 2;
  t.getRange(r, 5, 1, 3).setValues([[area, tag, pick]]);
  return getSetup();
}

function deletePick(area, tag, pick) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  dotsDeleteRows_(t, 5, 3, r => String(r[0]).trim() === area && String(r[1]).trim() === tag && String(r[2]).trim() === pick);
  return getSetup();
}

/**
 * Adds a tag (oldKey empty) or changes one: name, letters and colour.
 * Renaming also renames it in your quick picks and in the dot log.
 */
function saveTag(oldKey, key, short, color, side, desc) {
  const ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Dot settings');
  key = String(key || '').trim();
  if (!key) throw new Error('Give the tag a name.');
  const vals = dotsRead_(s, 'B5:B16').map(r => String(r[0]).trim());
  if (key !== oldKey && vals.indexOf(key) >= 0) throw new Error(key + ' is already a tag.');
  let i = oldKey ? vals.indexOf(oldKey) : -1;
  if (i < 0) i = vals.indexOf('');
  if (i < 0) throw new Error('You have 12 tags already. Remove one first.');
  s.getRange(5 + i, 2, 1, 2).setValues([[key, String(short || '').trim().slice(0, 8) || key.slice(0, 2)]]);
  if (desc != null) { const T = dotsJSON_('dotsTagDesc'); if (oldKey && oldKey !== key) delete T[oldKey]; T[key] = String(desc || '').trim().slice(0, 1500); dotsPutJSON_('dotsTagDesc', T); }
  s.getRange(5 + i, 4).setValue('').setBackground(color || '#878787');
  if (side || !oldKey) s.getRange(5 + i, 5).setValue(side === 'Toward' ? 'Toward' : 'Away');
  if (oldKey && oldKey !== key) {
    dotsReplaceIn_(dotsAreasSheet_(ss).getRange('F2:F'), oldKey, key);
    const d = ss.getSheetByName('Dots');
    if (d) dotsReplaceIn_(d.getRange('F2:F'), oldKey, key);
  }
  dotsAfterSetup_(ss);
  return getSetup();
}

/** Removes a tag button and its quick picks. Dots already logged with it are kept. */
function deleteTag(key) {
  const ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Dot settings');
  const r = s.getRange('B5:E16'), v = r.getValues(), bg = r.getBackgrounds();
  const keep = v.map((row, i) => ({ row, bg: bg[i] })).filter(x => String(x.row[0]).trim() && String(x.row[0]).trim() !== key);
  r.clearContent().setBackground(null);
  if (keep.length) {
    s.getRange(5, 2, keep.length, 4).setValues(keep.map(x => x.row));
    s.getRange(5, 2, keep.length, 4).setBackgrounds(keep.map(x => x.bg));
  }
  dotsDeleteRows_(dotsAreasSheet_(ss), 5, 3, row => String(row[1]).trim() === key);
  dotsAfterSetup_(ss);
  return getSetup();
}

// Keeps one block of the Areas tab packed after a delete (other blocks on the tab aren't touched).
function dotsDeleteRows_(t, col, width, drop) {
  const n = t.getLastRow() - 1;
  if (n < 1) return;
  const r = t.getRange(2, col, n, width), v = r.getValues();
  const keep = v.filter(row => row.some(String) && !drop(row));
  r.clearContent();
  if (keep.length) t.getRange(2, col, keep.length, width).setValues(keep);
}

function dotsReplaceIn_(range, from, to) {
  const v = range.getValues();
  let hit = false;
  v.forEach(r => { if (String(r[0]).trim() === from) { r[0] = to; hit = true; } });
  if (hit) range.setValues(v);
}

function dotsAfterSetup_(ss) {
  PropertiesService.getDocumentProperties().deleteProperty('dotsTagRules');
  dotsTagRules_(ss, dotsConfig_(ss));
  if (typeof boardSync_ === 'function') { try { boardSync_(ss); } catch (e) {} }
}

// ---------- what I'm doing (saved per area, Areas tab L:M) ----------

/** Starts the list with what you've typed in the last 30 days, so the dropdown isn't empty. */
function dotsSeedDoing_(ss, t) {
  const sh = ss.getSheetByName('Dots');
  if (!sh || sh.getLastRow() < 2) return;
  const since = Date.now() - 30 * 86400000, seen = {}, rows = [];
  const n = Math.min(sh.getLastRow() - 1, 3000);
  dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 5).reverse().forEach(r => {
    if (!(r[0] instanceof Date) || r[0].getTime() < since) return;
    const area = String(r[3] || '').trim(), act = String(r[4] || '').trim();
    const k = area + '|' + act.toLowerCase();
    if (!area || !act || seen[k]) return;
    seen[k] = 1; rows.push([area, act]);
  });
  if (rows.length) t.getRange(2, 12, Math.min(rows.length, 60), 2).setValues(rows.slice(0, 60));
}

/** { area: [task, …] } newest first. */
function dotsDoing_(ss) {
  const t = dotsAreasSheet_(ss), n = t.getLastRow() - 1, out = {};
  if (n < 1) return out;
  dotsRead_(t, 2, 12, n, 2).forEach(r => {
    const a = String(r[0]).trim(), x = String(r[1]).trim();
    if (a && x) (out[a] = out[a] || []).push(x);
  });
  return out;
}

/** Saves a task to an area's list (moves it to the top if it's already there). */
function addDoing(area, text) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  text = String(text || '').trim().slice(0, 60);
  if (!area || !text) return dotsDoing_(ss);
  const n = Math.max(t.getLastRow() - 1, 0);
  const all = (n ? dotsRead_(t, 2, 12, n, 3) : []).filter(r => String(r[0]).trim() && String(r[1]).trim());
  const same = r => String(r[0]).trim() === area && String(r[1]).trim().toLowerCase() === text.toLowerCase();
  const old = all.find(same);
  const rows = all.filter(r => !same(r));
  rows.unshift([area, text, old ? old[2] : '']);
  if (n) t.getRange(2, 12, n, 3).clearContent();
  t.getRange(2, 12, rows.length, 3).setValues(rows);
  PropertiesService.getUserProperties().setProperty('dotsActivity', text);
  return dotsDoing_(ss);
}

function removeDoing(area, text) {
  const ss = SpreadsheetApp.getActive();
  dotsDeleteRows_(dotsAreasSheet_(ss), 12, 3, r => String(r[0]).trim() === area && String(r[1]).trim() === text);
  return dotsDoing_(ss);
}

// ---------- fix a dot ----------

function dotsRowCheck_(sh, row) {
  row = Number(row);
  if (!(row >= 2 && row <= sh.getLastRow()) || !(sh.getRange(row, 1).getValue() instanceof Date)) throw new Error('That dot is no longer there. Reload the page.');
  return row;
}

/** Changes a dot's tag and note. */
function editDot(row, tag, note) {
  const ss = SpreadsheetApp.getActive(), sh = dotsEnsure_(ss);
  row = dotsRowCheck_(sh, row);
  sh.getRange(row, 6, 1, 2).setValues([[tag || '', String(note || '').trim()]]);
  dotsBoard_(ss);
  return { today: dotsToday_(ss) };
}

/** Deletes any dot. The next dot's gap is recounted from the one before it. */
function deleteDot(row) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActive(), sh = dotsEnsure_(ss);
    row = dotsRowCheck_(sh, row);
    const W = DOTS.head.length, last = sh.getLastRow();
    const me = dotsRead_(sh, row, 1, 1, W)[0];
    if (row < last && row > 2) {
      const prev = dotsRead_(sh, row - 1, 1, 1, W)[0], next = dotsRead_(sh, row + 1, 1, 1, W)[0];
      const same = r => r[0] instanceof Date && String(r[1]) === String(next[1]) && String(r[8]) === String(next[8]);
      if (next[0] instanceof Date && typeof next[7] === 'number' && same(me)) {
        const g = same(prev) ? Math.max(0, Math.round((next[0] - prev[0]) / 60000)) : next[7] + (typeof me[7] === 'number' ? me[7] : 0);
        sh.getRange(row + 1, 8).setValue(g);
      }
    }
    sh.deleteRow(row);
    dotsBoard_(ss);
    return { today: dotsToday_(ss) };
  } finally { lock.releaseLock(); }
}

// ---------- quick-pick time ----------

function dotsChipSecs_() {
  const raw = dotsUPGet_('dotsChipSecs');
  const v = Number(raw);
  if (raw === null || raw === '' || isNaN(v)) return 8;
  return v < 0 ? 0 : v;
}

/** How long the quick picks stay up after a tap, in seconds. 0 means until your next tap. */
function saveChipSecs(n) {
  n = Math.max(0, Math.min(120, Math.round(Number(n) || 0)));
  PropertiesService.getUserProperties().setProperty('dotsChipSecs', String(n === 0 ? -1 : n));
  return n;
}

/** { area: { task: description } } for tasks that have one. */
function dotsDoingNotes_(ss) {
  const t = dotsAreasSheet_(ss), n = t.getLastRow() - 1, out = {};
  if (n < 1) return out;
  dotsRead_(t, 2, 12, n, 3).forEach(r => {
    const a = String(r[0]).trim(), x = String(r[1]).trim(), d = String(r[2]).trim();
    if (a && x && d) (out[a] = out[a] || {})[x] = d;
  });
  return out;
}

/** Saves exactly what you're practising in a task (adds the task if it isn't saved yet). */
function setDoingNote(area, task, text) {
  const ss = SpreadsheetApp.getActive(), t = dotsAreasSheet_(ss);
  task = String(task || '').trim();
  if (!area || !task) return dotsDoingNotes_(ss);
  const n = Math.max(t.getLastRow() - 1, 0);
  const v = n ? dotsRead_(t, 2, 12, n, 2) : [];
  let i = v.findIndex(r => String(r[0]).trim() === area && String(r[1]).trim() === task);
  if (i < 0) { addDoing(area, task); i = 0; }
  t.getRange(i + 2, 14).setValue(String(text || '').trim());
  return dotsDoingNotes_(ss);
}

// ---------- after a session ----------

/** Answers to "did I execute it?" and "did presence hold?" on the Sessions row just written. */
function saveCheckin(row, executed, presence, note, count) {
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Sessions');
  if (sh.getRange('I1').getValue() === '') {
    sh.getRange('I1:K1').setValues([['Executed', 'Presence', 'Notes']]).setFontWeight('bold').setBackground('#f3f3f3');
    sh.setColumnWidth(9, 80); sh.setColumnWidth(10, 80); sh.setColumnWidth(11, 320);
  }
  row = Number(row);
  if (!(row >= 2 && row <= sh.getLastRow())) throw new Error('That session is no longer there.');
  sh.getRange(row, 9, 1, 3).setValues([[executed || '', presence || '', String(note || '').trim()]]);
  if (count != null && count !== '') {
    if (sh.getRange('L1').getValue() === '') sh.getRange('L1').setValue('Count').setFontWeight('bold').setBackground('#f3f3f3');
    sh.getRange(row, 12).setValue(Number(count) || 0);
  }
  return true;
}

// ---------- tag order ----------

/** Moves a tag one place left (-1) or right (+1) on the button grid. */
function moveTag(key, dir) {
  const ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Dot settings');
  const r = s.getRange('B5:E16'), v = r.getValues(), bg = r.getBackgrounds();
  const sideOf = x => /^toward/i.test(String(x[3]).trim()) ? 'T' : 'A';
  const me = v.find(x => String(x[0]).trim() === key);
  const idx = v.map((x, i) => String(x[0]).trim() && me && sideOf(x) === sideOf(me) ? i : -1).filter(i => i >= 0);
  const at = idx.findIndex(i => String(v[i][0]).trim() === key), to = at + (dir < 0 ? -1 : 1);
  if (at < 0 || to < 0 || to >= idx.length) return getSetup();
  const a = idx[at], b = idx[to];
  [v[a], v[b]] = [v[b], v[a]]; [bg[a], bg[b]] = [bg[b], bg[a]];
  r.setValues(v); r.setBackgrounds(bg);
  dotsAfterSetup_(ss);
  return getSetup();
}

// ---------- Away / Toward ----------

/**
 * Once: marks existing tags as Away and adds four starter Toward tags (rename them in Setup).
 * Returns true if it changed anything.
 */
function dotsSeedToward_(ss, cfg) {
  const dp = PropertiesService.getDocumentProperties();
  if (dp.getProperty('dotsTowardSeeded')) return false;
  dp.setProperty('dotsTowardSeeded', '1');
  const s = ss.getSheetByName('Dot settings');
  if (!s) return false;
  s.getRange('E4').setValue('Side').setFontWeight('bold').setBackground('#f3f3f3');
  s.setColumnWidth(5, 70);
  const v = dotsRead_(s, 'B5:E16');
  if (v.some(r => /^toward/i.test(String(r[3]).trim()))) return false;
  v.forEach((r, i) => { if (String(r[0]).trim()) s.getRange(5 + i, 5).setValue('Away'); });
  const starters = [['Present', 'Pr', '#8FD9B6'], ['In body', 'Bo', '#8CCFDB'], ['Felt goal', 'Fg', '#9DBBEF'], ['Returned', 'Rt', '#C2E09A']];
  let k = 0;
  v.forEach((r, i) => {
    if (k >= starters.length || String(r[0]).trim()) return;
    const t = starters[k++];
    s.getRange(5 + i, 2, 1, 2).setValues([[t[0], t[1]]]);
    s.getRange(5 + i, 4).setBackground(t[2]);
    s.getRange(5 + i, 5).setValue('Toward');
  });
  return true;
}

/** Details for right now, when no task is picked (a task keeps its own details). */
function setDetail(text) {
  PropertiesService.getUserProperties().setProperty('dotsDetail', String(text || '').trim().slice(0, 140));
  return true;
}

/** Remembers the area and task you picked, so reopening the page shows them. */
function rememberPick(area, task) {
  const p = PropertiesService.getUserProperties();
  if (area != null) p.setProperty('dotsArea', String(area));
  if (task != null) p.setProperty('dotsActivity', String(task));
  return true;
}

// ---------- app API (for the installed app) ----------
// Run setupApiKey() once from the editor. It makes a private key and shows it in the log.
// Then deploy a NEW web app deployment: Execute as Me, Who has access: Anyone.
// The app sends {k, fn, args} to that URL; only the functions below can be called, and only with the key.

const DOTS_API = ['dotsInit', 'logDot', 'addNote', 'markRevisit', 'undoLastDot', 'sessionStart', 'sessionPause', 'sessionStop',
  'getTonight', 'saveRevision', 'addMoment', 'makeDigestDoc', 'getStats', 'getSetup', 'saveCycle', 'saveArea', 'deleteArea',
  'addPick', 'deletePick', 'saveTag', 'deleteTag', 'addDoing', 'removeDoing', 'editDot', 'deleteDot', 'saveChipSecs',
  'setDoingNote', 'saveCheckin', 'moveTag', 'setDetail', 'rememberPick', 'dotsPing', 'getRevisionHistory', 'getBalance', 'getGarden', 'getDay', 'saveDailyGoal', 'getRevisionEffect', 'editMoment', 'deleteMoment', 'swapMoment', 'getDetails', 'saveMinSession', 'saveAreaKind', 'saveMeet', 'getPulls', 'savePlan', 'saveMantra', 'saveGoalCheck', 'saveRules', 'resetRules', 'getRules', 'saveMilestones', 'saveMilestoneCheck'];

function setupApiKey() {
  const p = PropertiesService.getScriptProperties();
  let key = p.getProperty('DOTS_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    p.setProperty('DOTS_KEY', key);
  }
  Logger.log('Your Dots key (keep it private): ' + key);
  return key;
}

/** Makes a new key. Every device will need to connect again with the new one. */
function resetApiKey() {
  PropertiesService.getScriptProperties().deleteProperty('DOTS_KEY');
  return setupApiKey();
}

function dotsPing() { return { ok: true, sheet: SpreadsheetApp.getActive().getName() }; }

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('DOTS_KEY');
    if (!key || req.k !== key) throw new Error('This device is not connected. Check the key.');
    if (DOTS_API.indexOf(req.fn) < 0) throw new Error('Unknown action: ' + req.fn);
    const call = () => globalThis[req.fn].apply(null, req.args || []);
    out = { result: DOTS_READ_ONLY.indexOf(req.fn) >= 0 && req.fn !== 'dotsInit' ? dotsMemoRun_(call) : call() };
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- balance ----------

/** Check-in answers (Yes / Partial / No) for sessions in this cycle, oldest first. */
function getBalance() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const tz = ss.getSpreadsheetTimeZone(), sh = ss.getSheetByName('Sessions');
  const c = dotsAreasSheet_(ss).getRange('I2:J2').getValues()[0];
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const start = dotsDateKey_(c[0], tz) || Utilities.formatDate(new Date(Date.now() - 83 * 86400000), tz, 'yyyy-MM-dd');
  const out = [];
  if (sh.getLastRow() > 1 && sh.getLastColumn() >= 9) {
    dotsRead_(sh, 2, 1, sh.getLastRow() - 1, 9).forEach(r => {
      const d = dotsDateKey_(r[0], tz), ex = String(r[8] || '').trim();
      if (!d || d < start || !/^(Yes|Partial|No)$/.test(ex)) return;
      out.push({ date: d, area: String(r[4] || ''), task: String(r[5] || '').split(' — ')[0], ex, mins: Number(r[3]) || 0 });
    });
  }
  return { start, today, sessions: out };
}

// ---------- garden ----------
// Focused time (the timer) waters each area's plant. Every weed (dot) in that area costs 10 minutes of water.
// 3 hours of clean watering in a week = one full week of growth. Two full weeks grow the plant one stage:
// seed → sprout → seedling → leafy → budding → bloom → full bloom (6 stages over a 12-week cycle).

const GARDEN = { weedCost: 10, rootStep: 2, spreadFrom: 3, spreadExtra: 5, fullBloom: 85, lush: 95,
  fullWeek: 180, weeksPerStage: 2, names: ['seed', 'sprout', 'seedling', 'leafy', 'budding', 'bloom', 'full bloom'] };

/**
 * How many drops one day's weeds drink, in the order they came.
 * Each weed drinks 10. The same weed again that day drinks 2 more than last time (deep roots: 10, 12, 14…).
 * From the 3rd different kind of weed in a day, each new kind drinks 5 extra (spreading).
 */
function dotsDrink_(tags) {
  dotsRulesApply_();
  const count = {}, kinds = [];
  let total = 0;
  tags.forEach(t => {
    t = t || '(no name)';
    count[t] = (count[t] || 0) + 1;
    let d = GARDEN.weedCost + GARDEN.rootStep * (count[t] - 1);
    if (count[t] === 1) { kinds.push(t); if (kinds.length >= GARDEN.spreadFrom) d += GARDEN.spreadExtra; }
    total += d;
  });
  return total * (GARDEN.scale == null ? 100 : GARDEN.scale) / 100;
}

// ---------- measurement settings ----------
// One set for everything: a master scale for how much slips count, plus each value on its own.
const DOTS_RULE_KEYS = ['scale', 'weedCost', 'rootStep', 'spreadFrom', 'spreadExtra', 'missed', 'fullBloom', 'lush'];
const DOTS_RULE_DEFAULTS = { scale: 100, weedCost: 10, rootStep: 2, spreadFrom: 3, spreadExtra: 5, missed: 0, fullBloom: 85, lush: 95 };

function dotsRulesApply_() {
  if (dotsRulesApply_.done) return GARDEN;
  dotsRulesApply_.done = true;
  let r = {};
  try { r = JSON.parse(dotsUPGet_('dotsRules') || '{}'); } catch (e) {}
  DOTS_RULE_KEYS.forEach(k => { GARDEN[k] = r[k] != null && !isNaN(r[k]) ? Number(r[k]) : DOTS_RULE_DEFAULTS[k]; });
  return GARDEN;
}

function getRules() {
  dotsRulesApply_();
  const o = {};
  DOTS_RULE_KEYS.forEach(k => { o[k] = GARDEN[k]; });
  o.minSession = dotsMinSession_();
  return o;
}

function saveRules(r) {
  const o = {};
  DOTS_RULE_KEYS.forEach(k => { if (r && r[k] != null && !isNaN(r[k])) o[k] = Math.max(0, Math.min(k === 'scale' ? 200 : 1000, Number(r[k]))); });
  PropertiesService.getUserProperties().setProperty('dotsRules', JSON.stringify(o));
  if (r && r.minSession != null) saveMinSession(r.minSession);
  dotsRulesApply_.done = false;
  return getRules();
}

function resetRules() {
  PropertiesService.getUserProperties().deleteProperty('dotsRules');
  dotsRulesApply_.done = false;
  return getRules();
}

// ---------- plans, mantras, goal checks ----------
function dotsJSON_(k) { try { return JSON.parse(dotsUPGet_(k) || '{}'); } catch (e) { return {}; } }
function dotsPutJSON_(k, v) { PropertiesService.getUserProperties().setProperty(k, JSON.stringify(v)); return v; }

/** A task's practice plan: how often (per day or week), each time as minutes or a count with your own unit. */
function savePlan(area, task, plan) {
  const P = dotsJSON_('dotsPlans'), k = String(area) + '|' + String(task);
  if (!plan) delete P[k];
  else P[k] = {
    kind: DOTS_KINDS[plan.kind] ? plan.kind : 'flower',
    n: Math.max(0, Math.min(50, Math.round(Number(plan.n) || 0))),
    per: plan.per === 'day' ? 'day' : 'week',
    type: plan.type === 'count' ? 'count' : 'time',
    amt: Math.max(0, Math.min(1000, Number(plan.amt) || 0)),
    unit: String(plan.unit || '').trim().slice(0, 20),
    desc: String(plan.desc || '').trim().slice(0, 400)
  };
  return dotsPutJSON_('dotsPlans', P);
}

function saveMantra(area, text) {
  const M = dotsJSON_('dotsMantras');
  M[String(area)] = String(text || '').trim().slice(0, 140);
  return dotsPutJSON_('dotsMantras', M);
}

/** Milestones: how many check-ins between now and the goal date, spaced evenly. */
function saveMilestones(area, n) {
  const M = dotsJSON_('dotsMilestones'), tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  n = Math.max(0, Math.min(52, Math.round(Number(n) || 0)));
  const was = M[String(area)] || {};
  M[String(area)] = { n, from: was.from && was.n ? was.from : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd') };
  if (!n) delete M[String(area)];
  return dotsPutJSON_('dotsMilestones', M);
}

/** A milestone check-in: on track? continue or pivot? and a note. */
function saveMilestoneCheck(area, i, track, path, note) {
  const C = dotsJSON_('dotsMChecks'), a = String(area);
  C[a] = C[a] || {};
  C[a][String(i)] = { track: String(track || ''), path: String(path || ''), note: String(note || '').trim(), at: new Date().toISOString() };
  return dotsPutJSON_('dotsMChecks', C);
}

/** How a goal went, and whether it was done as the state. */
function saveGoalCheck(area, outcome, state, note) {
  const G = dotsJSON_('dotsGoals');
  G[String(area)] = { outcome: String(outcome || ''), state: String(state || ''), note: String(note || '').trim(), at: new Date().toISOString() };
  return dotsPutJSON_('dotsGoals', G);
}

function getGarden() {
  dotsRulesApply_();
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const tz = ss.getSpreadsheetTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const c = dotsAreasSheet_(ss).getRange('I2:J2').getValues()[0];
  let start = dotsDateKey_(c[0], tz), end = dotsDateKey_(c[1], tz);
  if (!start) { start = Utilities.formatDate(new Date(Date.now() - 6 * 86400000), tz, 'yyyy-MM-dd'); end = ''; }
  const dayN = k => Math.round((new Date(k + 'T12:00:00') - new Date(start + 'T12:00:00')) / 86400000);
  const weeks = end ? Math.max(1, Math.ceil((dayN(end) + 1) / 7)) : 12;
  const nowWeek = Math.max(0, Math.min(weeks - 1, Math.floor(dayN(today) / 7)));
  const areas = dotsAreas_(ss), A = {};
  areas.forEach(a => { A[a] = { name: a, water: Array(nowWeek + 1).fill(0), weeds: Array(nowWeek + 1).fill(0), todayWeeds: [], dayTags: {}, weekTags: Array.from({ length: nowWeek + 1 }, () => ({})), last7: {}, prev7: {}, lastSeen: {} }; });
  const todayN = dayN(today);
  const sess = ss.getSheetByName('Sessions');
  if (sess && sess.getLastRow() > 1) {
    dotsRead_(sess, 2, 1, sess.getLastRow() - 1, 5).forEach(r => {
      const d = dotsDateKey_(r[0], tz), w = d ? Math.floor(dayN(d) / 7) : -1, a = A[String(r[4] || '')];
      if (a && w >= 0 && w <= nowWeek) a.water[w] += Number(r[3]) || 0;
      if (a && d === today) a.todayWater = (a.todayWater || 0) + (Number(r[3]) || 0);
    });
  }
  const sh = ss.getSheetByName('Dots');
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(sh.getLastRow() - 1, 6000);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 6).forEach(r => {
      if (!(r[0] instanceof Date)) return;
      const d = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), w = Math.floor(dayN(d) / 7), a = A[String(r[3] || '')];
      if (!a || w < 0 || w > nowWeek) return;
      a.weeds[w]++;
      const tag = String(r[5] || '');
      (a.dayTags[d] = a.dayTags[d] || []).push(tag);
      if (d === today) a.todayWeeds.push(tag);
      if (!tag) return;
      a.weekTags[w][tag] = (a.weekTags[w][tag] || 0) + 1;
      const ago = todayN - dayN(d);                       // rolling windows: last 7 days and the 7 before
      if (ago >= 0 && ago < 7) a.last7[tag] = (a.last7[tag] || 0) + 1;
      else if (ago >= 7 && ago < 14) a.prev7[tag] = (a.prev7[tag] || 0) + 1;
      if (!a.lastSeen[tag] || d > a.lastSeen[tag]) a.lastSeen[tag] = d;
    });
  }
  // A session still running waters too.
  const s = dotsSession_(), live = s.id ? Math.max(0, Math.round(((s.pausedAt || Date.now()) - s.start - s.pausedMs) / 60000)) : 0;
  const liveArea = dotsUPGet_('dotsArea') || '';
  if (live && A[liveArea]) { A[liveArea].water[nowWeek] += live; A[liveArea].todayWater = (A[liveArea].todayWater || 0) + live; }
  const plot = dotsPlot_(ss, { tz, start, dayN, nowWeek, today, areas, live, liveArea });
  const at = dotsAreasSheet_(ss), info = {};
  if (at.getLastRow() > 1) dotsRead_(at, 2, 1, at.getLastRow() - 1, 3).forEach(r => { if (String(r[0]).trim()) info[String(r[0]).trim()] = { goal: String(r[1] || ''), date: dotsDateKey_(r[2], tz) }; });
  const kinds = dotsKinds_(), trees = dotsTrees_();
  let treesDirty = false;
  const out = areas.map(a => {
    const x = A[a], pa = plot[a] || { drink: x.water.map(() => 0), kept: x.water.map(() => null), tasks: [] };
    const drink = pa.drink;
    // Each week: presence (clean share of the time the timer ran) × practice kept (or time against a full week when nothing is planned).
    const g = x.water.map((m, i) => {
      if (!m) return 0;
      const presence = Math.max(0, m - drink[i]) / m, kept = pa.kept[i];
      return Math.max(0, Math.min(1, presence * (kept == null ? Math.min(1, m / GARDEN.fullWeek) : kept)));
    });
    const kind = DOTS_KINDS[kinds[a]] ? kinds[a] : 'tree', K = DOTS_KINDS[kind];
    let total = g.reduce((p, q) => p + q, 0);
    if (kind === 'tree') {                                   // a tree keeps last cycle's growth
      const r = trees[a] || { cycle: start, base: 0, last: 0 };
      if (r.cycle !== start) { r.base = (r.base || 0) + (r.last || 0); r.cycle = start; }
      if (r.last !== total) { r.last = total; treesDirty = true; }
      trees[a] = r;
      total += r.base || 0;
    }
    const per = GARDEN.weeksPerStage * K.per;
    const stage = Math.min(6, Math.floor(total / per));
    return { name: a, kind, water: x.water, weeds: x.weeds, drink, growth: g, total: Math.round(total * 100) / 100, stage,
      stageName: K.names[stage], toNext: stage >= 6 ? 1 : Math.round(((total % per) / per) * 100) / 100,
      todayWeeds: x.todayWeeds, weekTags: x.weekTags, tasks: pa.tasks, todayWater: x.todayWater || 0, goal: (info[a] || {}).goal || '', goalDate: (info[a] || {}).date || '',
      presence: x.water[nowWeek] ? Math.round(Math.max(0, x.water[nowWeek] - drink[nowWeek]) / x.water[nowWeek] * 100) : null,
      kept: pa.kept[nowWeek] == null ? null : Math.round(pa.kept[nowWeek] * 100),
      weedTags: Object.keys(Object.assign({}, x.last7, x.prev7)).map(t => {
        const now = x.last7[t] || 0, prev = x.prev7[t] || 0;
        return { tag: t, now, prev, state: dotsWeedState_(now, prev), lastSeen: x.lastSeen[t] || '' };
      }) };
  });
  if (treesDirty) PropertiesService.getUserProperties().setProperty('dotsTrees', JSON.stringify(trees));
  return { week: nowWeek + 1, weeks, start, areas: out, rule: GARDEN };
}

/**
 * The plot of each area: one plant per task. Only time with the timer running counts, and only slips
 * tapped during a session cost water. A task with a plan is measured against it: how often (per day or
 * week) and how much each time (minutes, or a count in your own unit from the Session done check-in).
 */
function dotsPlot_(ss, c) {
  const P = dotsJSON_('dotsPlans'), doing = dotsDoing_(ss), W = c.nowWeek + 1, out = {};
  const taskOf = v => String(v || '').split(' — ')[0].trim();
  const T = {};
  const get = (a, t) => {
    T[a] = T[a] || {};
    return T[a][t] = T[a][t] || { mins: Array(W).fill(0), count: Array(W).fill(0), sess: Array(W).fill(0), dayTags: {} };
  };
  c.areas.forEach(a => { (doing[a] || []).forEach(t => get(a, t)); });
  Object.keys(P).forEach(k => { const i = k.indexOf('|'), a = k.slice(0, i); if (c.areas.indexOf(a) >= 0) get(a, k.slice(i + 1)); });
  const se = ss.getSheetByName('Sessions');
  if (se && se.getLastRow() > 1) {
    dotsRead_(se, 2, 1, se.getLastRow() - 1, 12).forEach(r => {
      const d = dotsDateKey_(r[0], c.tz), w = d ? Math.floor(c.dayN(d) / 7) : -1, a = String(r[4] || '');
      if (w < 0 || w >= W || c.areas.indexOf(a) < 0) return;
      const x = get(a, taskOf(r[5]) || '(no task)');
      x.mins[w] += Number(r[3]) || 0; x.sess[w]++; x.count[w] += Number(r[11]) || 0;
    });
  }
  if (c.live && c.liveArea) { const x = get(c.liveArea, taskOf(dotsUPGet_('dotsActivity')) || '(no task)'); x.mins[c.nowWeek] += c.live; x.sess[c.nowWeek]++; }
  const sh = ss.getSheetByName('Dots');
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(sh.getLastRow() - 1, 6000);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 9).forEach(r => {
      if (!(r[0] instanceof Date) || !String(r[8] || '')) return;          // only slips during a session
      const d = Utilities.formatDate(r[0], c.tz, 'yyyy-MM-dd'), w = Math.floor(c.dayN(d) / 7), a = String(r[3] || '');
      if (w < 0 || w >= W || c.areas.indexOf(a) < 0) return;
      const x = get(a, taskOf(r[4]) || '(no task)');
      (x.dayTags[d] = x.dayTags[d] || []).push(String(r[5] || ''));
    });
  }
  const elapsed = Math.min(7, c.dayN(c.today) - c.nowWeek * 7 + 1) / 7;   // this week so far
  c.areas.forEach(a => {
    const drink = Array(W).fill(0), keptSum = Array(W).fill(0), keptN = Array(W).fill(0), tasks = [];
    Object.keys(T[a] || {}).forEach(t => {
      const x = T[a][t], plan = P[a + '|' + t] || null, K = DOTS_KINDS[plan && plan.kind] || DOTS_KINDS.flower;
      const dr = Array(W).fill(0);
      Object.keys(x.dayTags).forEach(d => { const w = Math.floor(c.dayN(d) / 7); if (w >= 0 && w < W) dr[w] += dotsDrink_(x.dayTags[d]); });
      const kept = x.mins.map((m, w) => {
        if (!plan || !plan.n || !plan.amt) return null;
        const target = plan.n * (plan.per === 'day' ? 7 : 1) * plan.amt * (w === c.nowWeek ? elapsed : 1);
        const done = plan.type === 'count' ? x.count[w] : m;
        return target ? Math.min(1, done / target) : null;
      });
      const g = x.mins.map((m, w) => {
        if (!m) return 0;
        const pres = Math.max(0, m - dr[w]) / m;
        const k = kept[w] == null ? Math.min(1, m / GARDEN.fullWeek) : kept[w];
        return Math.max(0, Math.min(1, pres * k - (kept[w] != null && kept[w] < 1 ? (GARDEN.missed || 0) / 100 : 0)));
      });
      const total = g.reduce((p, q) => p + q, 0), per = GARDEN.weeksPerStage * K.per, stage = Math.min(6, Math.floor(total / per));
      x.mins.forEach((m, w) => { drink[w] += dr[w]; if (kept[w] != null) { keptSum[w] += kept[w]; keptN[w]++; } });
      const m = x.mins[c.nowWeek];
      tasks.push({ name: t, plan, kind: plan ? plan.kind : 'flower', stage, stageName: K.names[stage],
        mins: m, sessions: x.sess[c.nowWeek], count: x.count[c.nowWeek], slips: Object.keys(x.dayTags).filter(d => Math.floor(c.dayN(d) / 7) === c.nowWeek).reduce((p, d) => p + x.dayTags[d].length, 0),
        presence: m ? Math.round(Math.max(0, m - dr[c.nowWeek]) / m * 100) : null,
        kept: kept[c.nowWeek] == null ? null : Math.round(kept[c.nowWeek] * 100) });
    });
    tasks.sort((p, q) => (q.plan ? 1 : 0) - (p.plan ? 1 : 0) || q.mins - p.mins);
    out[a] = { drink, kept: keptSum.map((v, w) => keptN[w] ? v / keptN[w] : null), tasks: tasks.filter(t => t.name !== '(no task)' || t.mins) };
  });
  return out;
}

/** Once: takes the retired Toward tags off the button list (dots already logged with them stay). */
function dotsRemoveToward_(ss) {
  const dp = PropertiesService.getDocumentProperties();
  if (dp.getProperty('dotsTowardGone')) return;
  dp.setProperty('dotsTowardGone', '1');
  const s = ss.getSheetByName('Dot settings');
  if (!s) return;
  const r = s.getRange('B5:E16'), v = r.getValues(), bg = r.getBackgrounds();
  const keep = v.map((row, i) => ({ row, bg: bg[i] })).filter(x => String(x.row[0]).trim() && !/^toward/i.test(String(x.row[3]).trim()));
  if (keep.length === v.filter(x => String(x[0]).trim()).length) return;
  r.clearContent().setBackground(null);
  if (keep.length) {
    s.getRange(5, 2, keep.length, 4).setValues(keep.map(x => x.row));
    s.getRange(5, 2, keep.length, 4).setBackgrounds(keep.map(x => x.bg));
  }
  dp.deleteProperty('dotsTagRules');
}

/** A weed's life: gone (none in 7 days), dying (1–2), growing (more than the 7 days before), wilting (fewer), steady. */
function dotsWeedState_(now, prev) {
  if (!now) return 'gone';
  if (now <= 2) return 'dying';
  if (now > prev) return 'growing';
  if (now < prev) return 'wilting';
  return 'steady';
}

// ---------- today ----------
// Today's growth = (minutes watered today − 10 min per weed today) ÷ the daily goal. One goal for the whole day.


// ---------- fast reads ----------
// While the app is loading, each sheet is read once and every lookup slices that copy,
// instead of asking Sheets again for each range (each call to Sheets costs real time).
// Only used by calls that read; anything that writes reads the sheet directly.
let DOTS_MEMO = null;

function dotsMemoRun_(fn) {
  if (DOTS_MEMO) return fn();
  DOTS_MEMO = {};
  try { return fn(); } finally { DOTS_MEMO = null; }
}

function dotsRead_(sh, a, b, nr, nc) {
  if (!DOTS_MEMO || !sh) return (typeof a === 'string' ? sh.getRange(a) : sh.getRange(a, b, nr || 1, nc || 1)).getValues();
  const name = sh.getName();
  if (typeof a === 'string') {
    const k = name + '!' + a;
    if (!(k in DOTS_MEMO)) DOTS_MEMO[k] = sh.getRange(a).getValues();
    return DOTS_MEMO[k];
  }
  const k = 'all:' + name;
  if (!(k in DOTS_MEMO)) DOTS_MEMO[k] = sh.getDataRange().getValues();
  const all = DOTS_MEMO[k], out = [];
  nr = nr || 1; nc = nc || 1;
  for (let i = 0; i < nr; i++) {
    const row = all[a - 1 + i] || [], x = [];
    for (let j = 0; j < nc; j++) { const v = row[b - 1 + j]; x.push(v === undefined ? '' : v); }
    out.push(x);
  }
  return out;
}

function dotsUPGet_(k) {
  if (!DOTS_MEMO) return PropertiesService.getUserProperties().getProperty(k);
  if (!DOTS_MEMO.up) DOTS_MEMO.up = PropertiesService.getUserProperties().getProperties();
  return k in DOTS_MEMO.up ? DOTS_MEMO.up[k] : null;
}

const DOTS_READ_ONLY = ['dotsInit', 'getGarden', 'getDay', 'getDetails', 'getTonight', 'getStats', 'getBalance', 'getRevisionEffect', 'getRevisionHistory', 'getSetup', 'dotsPing', 'getPulls'];

// ---------- goal plants ----------
// Each area is a flower (short goal), sunflower (medium, needs twice the water) or apple tree
// (long, grows three times slower and keeps its growth from one cycle to the next).
const DOTS_KINDS = {
  flower: { per: 1, names: ['seed', 'sprout', 'seedling', 'leafy', 'budding', 'bloom', 'full bloom'] },
  sunflower: { per: 2, names: ['seed', 'sprout', 'stalk', 'tall', 'head', 'opening', 'sunflower'] },
  tree: { per: 3, names: ['seed', 'sprout', 'sapling', 'young tree', 'leafy', 'blossom', 'fruit'] }
};

function dotsTrees_() {
  try { return JSON.parse(dotsUPGet_('dotsTrees') || '{}'); } catch (e) { return {}; }
}

function dotsKinds_() {
  try { return JSON.parse(dotsUPGet_('dotsKinds') || '{}'); } catch (e) { return {}; }
}

function saveAreaKind(area, kind) {
  if (!DOTS_KINDS[kind]) throw new Error('Unknown plant.');
  const k = dotsKinds_();
  k[String(area)] = kind;
  PropertiesService.getUserProperties().setProperty('dotsKinds', JSON.stringify(k));
  return k;
}

function dotsMinSession_() {
  const v = dotsUPGet_('dotsMinSession');
  return v === null || v === '' ? 1 : Math.max(0, Number(v) || 0);
}

function saveMinSession(mins) {
  mins = Math.max(0, Math.min(30, Math.round(Number(mins) || 0)));
  PropertiesService.getUserProperties().setProperty('dotsMinSession', String(mins));
  return mins;
}

function dotsDailyGoal_() {
  const v = Number(dotsUPGet_('dotsDailyGoal'));
  return v > 0 ? v : 120;
}

function saveDailyGoal(mins) {
  mins = Math.max(15, Math.min(720, Math.round(Number(mins) || 120)));
  PropertiesService.getUserProperties().setProperty('dotsDailyGoal', String(mins));
  return mins;
}

/** Minutes watered in finished sessions today (a running session is added on the page), and the goal. */
function dotsDay_(ss, opts) {
  dotsRulesApply_();
  const tz = ss.getSpreadsheetTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), goal = dotsDailyGoal_();
  const since = Utilities.formatDate(new Date(Date.now() - 40 * 86400000), tz, 'yyyy-MM-dd');
  const water = {}, tags = {};
  const sh = ss.getSheetByName('Sessions');
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(sh.getLastRow() - 1, 600);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 4).forEach(r => { const d = dotsDateKey_(r[0], tz); if (d >= since) water[d] = (water[d] || 0) + (Number(r[3]) || 0); });
  }
  const dt = ss.getSheetByName('Dots');
  if (dt && dt.getLastRow() > 1) {
    const n = Math.min(dt.getLastRow() - 1, 4000);
    dotsRead_(dt, dt.getLastRow() - n + 1, 1, n, 6).forEach(r => {
      if (!(r[0] instanceof Date)) return;
      const d = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
      if (d >= since) (tags[d] = tags[d] || []).push(String(r[5] || ''));
    });
  }
  const pct = d => Math.max(0, Math.round(((water[d] || 0) - dotsDrink_(tags[d] || [])) / goal * 100));
  if (opts && opts.scores) { const out = {}; Object.keys(water).forEach(d => { if (water[d] > 0) out[d] = pct(d); }); return { scores: out, tags }; }
  // Bloom streak: days in a row at full bloom or better, counting today only once it gets there.
  let streak = 0;
  for (let i = 0; i < 40; i++) {
    const d = Utilities.formatDate(new Date(Date.now() - i * 86400000), tz, 'yyyy-MM-dd');
    if (pct(d) >= GARDEN.fullBloom) streak++;
    else if (i > 0) break;
  }
  const days = [];
  for (let i = 13; i >= 1; i--) { const d = Utilities.formatDate(new Date(Date.now() - i * 86400000), tz, 'yyyy-MM-dd'); days.push({ date: d, pct: pct(d) }); }
  return { water: water[today] || 0, goal, streak, days, rule: GARDEN };
}

function getDay() { return dotsDay_(SpreadsheetApp.getActive()); }

// ---------- revision effect ----------
// Revision adds no water. It is measured: how the day after a revision night goes,
// and how the weeds you revised come back over the next 7 days.

function dotsRevisions_(ss) {
  const rv = ss.getSheetByName('Revision'), tz = ss.getSpreadsheetTimeZone(), tags = dotsConfig_(ss).tags.map(t => t.key);
  const out = [];
  if (!rv || rv.getLastRow() < 2) return out;
  const w = Math.min(Math.max(rv.getLastColumn(), 8), 10);
  dotsRead_(rv, 2, 1, rv.getLastRow() - 1, w).forEach(r => {
    const replay = String(r[8] || '') || (r[5] === true ? 'Yes' : '');
    const plan = String(r[6] || '').trim();
    if (!replay && !plan) return;
    if (replay === 'Not yet' && !plan) return;
    const text = String(r[2] || '');
    out.push({ date: dotsDateKey_(r[0], tz), tag: String(r[9] || '') || tags.find(t => text.indexOf(t) >= 0) || '', replay, plan: !!plan });
  });
  return out;
}

function dotsShift_(key, days) {
  const d = new Date(key + 'T12:00:00'); d.setDate(d.getDate() + days);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/** Everything the Grow → Revision page shows. */
function getRevisionEffect() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const tz = ss.getSpreadsheetTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const R = dotsRevisions_(ss), nights = {};
  R.forEach(x => { nights[x.date] = true; });
  const nightList = Object.keys(nights).sort();
  const sc = dotsDay_(ss, { scores: true });
  // The next day: average Today's growth after a revision night vs after none (days with any watering).
  const after = [], without = [];
  Object.keys(sc.scores).forEach(d => { if (d === today) return; (nights[dotsShift_(d, -1)] ? after : without).push(sc.scores[d]); });
  const avg = a => a.length ? Math.round(a.reduce((p, q) => p + q, 0) / a.length) : null;
  // Weeds you worked on: each revised weed, 7 days before its first revision vs the days since (scaled to 7).
  const first = {};
  R.forEach(x => { if (x.tag && (!first[x.tag] || x.date < first[x.tag])) first[x.tag] = x.date; });
  const count = (tag, from, to) => { let n = 0; Object.keys(sc.tags).forEach(d => { if (d >= from && d <= to) sc.tags[d].forEach(t => { if (t === tag) n++; }); }); return n; };
  const daysBetween = (a, b) => Math.round((new Date(b + 'T12:00:00') - new Date(a + 'T12:00:00')) / 86400000);
  const weeds = Object.keys(first).map(tag => {
    const r = first[tag], before = count(tag, dotsShift_(r, -6), r), seen = Math.min(7, daysBetween(r, today));
    if (seen < 3) return null;
    const aft = Math.round(count(tag, dotsShift_(r, 1), dotsShift_(r, seen)) * 7 / seen);
    return { tag, before, after: aft, since: r };
  }).filter(Boolean);
  const others = dotsConfig_(ss).tags.map(t => t.key).filter(t => !first[t]).map(tag => ({ tag, before: count(tag, dotsShift_(today, -13), dotsShift_(today, -7)), after: count(tag, dotsShift_(today, -6), today) })).filter(x => x.before || x.after);
  const change = L => { const b = L.reduce((p, x) => p + x.before, 0), a = L.reduce((p, x) => p + x.after, 0); return b ? Math.round((1 - a / b) * 100) : null; };
  return { nights: nightList.length, need: 5, nextDay: { after: avg(after), without: avg(without), afterDays: after.length, withoutDays: without.length },
    weeds, revisedChange: change(weeds), otherChange: change(others) };
}

/** For the Garden page: was last night a revision night, and which weeds have been revised lately. */
function dotsBoost_(ss) {
  const tz = ss.getSpreadsheetTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const yest = dotsShift_(today, -1), since = dotsShift_(today, -14);
  const R = dotsRevisions_(ss), last = R.filter(x => x.date === yest);
  const recent = {};
  R.forEach(x => { if (x.tag && x.date >= since) recent[x.tag] = true; });
  let lift = null;
  try { const e = getRevisionEffect(); if (e.nights >= e.need && e.nextDay.after != null && e.nextDay.without != null) lift = e.nextDay.after - e.nextDay.without; } catch (err) {}
  return { yesterday: last.length > 0, moments: last.length, plans: last.filter(x => x.plan).length, revisedTags: Object.keys(recent), lift };
}

// ---------- revision: edit, remove, swap ----------

function dotsRevHeaders_(rv) {
  const h = rv.getRange('I1:L1').getValues()[0], want = ['Replay', 'Weed', 'Anchors', 'How it felt'];
  if (want.some((x, i) => h[i] === '')) rv.getRange('I1:L1').setValues([want.map((x, i) => h[i] || x)]).setFontWeight('bold').setBackground('#f3f3f3');
}

// ---------- anchors ----------
// The words you choose in revision for the state you met a moment as. Kept per moment in Revision
// column K (comma separated) with a short "how it felt" note in column L.

function dotsWords_(v) {
  return String(v || '').split(',').map(x => x.trim()).filter(String);
}

/** Every anchor word you've used, most used first. */
function dotsAnchorWords_(ss) {
  const rv = ss.getSheetByName('Revision'), n = {};
  if (rv && rv.getLastRow() > 1) dotsRead_(rv, 2, 11, rv.getLastRow() - 1, 1).forEach(r => dotsWords_(r[0]).forEach(w => {
    const k = w.toLowerCase(); n[k] = n[k] || { word: w, n: 0 }; n[k].n++;
  }));
  return Object.values(n).sort((a, b) => b.n - a.n);
}

/** Saves what took over (weed), the anchor words you chose and how it felt. */
function saveMeet(row, weed, anchors, felt) {
  const rv = SpreadsheetApp.getActive().getSheetByName('Revision');
  row = dotsRevRow_(rv, row); dotsRevHeaders_(rv);
  const words = (Array.isArray(anchors) ? anchors : dotsWords_(anchors)).map(x => String(x).replace(/,/g, ' ').trim().slice(0, 40)).filter(String);
  rv.getRange(row, 10, 1, 3).setValues([[String(weed || ''), words.join(', '), String(felt || '').trim()]]);
  return true;
}

/** Grow → Revision: what pulls you (this week vs last) and the anchor words you choose instead. */
function getPulls() {
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), w1 = dotsShift_(today, -6), w0 = dotsShift_(today, -13);
  const now = {}, prev = {};
  const sh = ss.getSheetByName('Dots');
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(sh.getLastRow() - 1, 4000);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 6).forEach(r => {
      if (!(r[0] instanceof Date)) return;
      const d = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), t = String(r[5] || '') || 'No name';
      if (d >= w1 && d <= today) now[t] = (now[t] || 0) + 1;
      else if (d >= w0 && d < w1) prev[t] = (prev[t] || 0) + 1;
    });
  }
  const pulls = Object.keys(Object.assign({}, now, prev)).map(t => ({ tag: t, now: now[t] || 0, prev: prev[t] || 0 }))
    .sort((a, b) => (b.now - a.now) || (b.prev - a.prev)).slice(0, 8);
  return { pulls, anchors: dotsAnchorWords_(ss).slice(0, 10) };
}

function dotsRevRow_(rv, row) {
  row = Number(row);
  if (!(row >= 2 && row <= rv.getLastRow())) throw new Error('That moment is no longer there. Reload the page.');
  return row;
}

/** Changes a moment's words, its weed and what actually happened. */
function editMoment(row, moment, weed, what) {
  const rv = SpreadsheetApp.getActive().getSheetByName('Revision');
  row = dotsRevRow_(rv, row); dotsRevHeaders_(rv);
  rv.getRange(row, 3).setValue(String(moment || '').trim());
  rv.getRange(row, 5).setValue(String(what || '').trim());
  rv.getRange(row, 10).setValue(String(weed || ''));
  return true;
}

function deleteMoment(row) {
  const rv = SpreadsheetApp.getActive().getSheetByName('Revision');
  rv.deleteRow(dotsRevRow_(rv, row));
  return true;
}

/** Puts another moment in this one's place: one of today's dots (dotRow) or your own words (text). Answers start fresh. */
function swapMoment(row, dotRow, text) {
  const ss = SpreadsheetApp.getActive(), rv = ss.getSheetByName('Revision'), tz = ss.getSpreadsheetTimeZone();
  row = dotsRevRow_(rv, row); dotsRevHeaders_(rv);
  let key, moment, what = '', weed = '';
  if (dotRow) {
    const v = ss.getSheetByName('Dots').getRange(Number(dotRow), 1, 1, DOTS.head.length).getValues()[0];
    key = 'dot:' + dotRow;
    moment = [Utilities.formatDate(new Date(v[0]), tz, 'h:mm a'), v[3], v[4], v[5]].filter(String).join(' · ');
    what = String(v[6] || ''); weed = String(v[5] || '');
  } else { key = 'me:' + Date.now(); moment = String(text || '').trim(); }
  if (!moment) throw new Error('Pick a moment or write one.');
  rv.getRange(row, 2, 1, 6).setValues([[key, moment, dotRow ? 'Swapped' : 'Me', what, false, '']]);
  rv.getRange(row, 9, 1, 2).setValues([['', weed]]);
  return true;
}

// ---------- details ----------
// Grow → Details. Today: a few quiet numbers and weeds by area.
// Week: each day of this cycle week as a flower beside its weeds. Cycle: the same, one per week.

function dotsStage_(pct) {
  if (pct == null) return -1;
  if (pct >= GARDEN.lush) return 6;
  if (pct >= GARDEN.fullBloom) return 5;
  return pct <= 0 ? 0 : Math.min(4, 1 + Math.floor(pct / 22));
}

function dotsHm_(s) {
  const m = String(s || '').trim().match(/^(\d{1,2}):(\d{2})\s*([ap])?/i);
  if (!m) return null;
  let h = Number(m[1]) % 12;
  if (!m[3]) h = Number(m[1]);
  else if (/p/i.test(m[3])) h += 12;
  return h * 60 + Number(m[2]);
}

function dotsHmLabel_(min) {
  const h = Math.floor(min / 60), m = Math.round(min % 60);
  return (h % 12 || 12) + ':' + (m < 10 ? '0' : '') + m;
}

function getDetails(range) {
  range = range || 'today';
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const tz = ss.getSpreadsheetTimeZone(), now = new Date(), today = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), goal = dotsDailyGoal_();
  const c = dotsAreasSheet_(ss).getRange('I2:J2').getValues()[0];
  let start = dotsDateKey_(c[0], tz), end = dotsDateKey_(c[1], tz);
  if (!start) { start = Utilities.formatDate(new Date(now.getTime() - 6 * 86400000), tz, 'yyyy-MM-dd'); end = ''; }
  const dayN = k => Math.round((new Date(k + 'T12:00:00') - new Date(start + 'T12:00:00')) / 86400000);
  const keyOf = n => dotsShift_(start, n);
  const weeks = end ? Math.max(1, Math.ceil((dayN(end) + 1) / 7)) : 12;
  const todayN = dayN(today), nowWeek = Math.max(0, Math.min(weeks - 1, Math.floor(todayN / 7)));
  const from = range === 'today' ? today : range === 'week' ? keyOf(nowWeek * 7) : start;

  // Sessions: water per day, and today's sessions for the clean stretch.
  const water = {}, todaySess = [];
  const se = ss.getSheetByName('Sessions');
  if (se && se.getLastRow() > 1) {
    const n = se.getLastRow() - 1, v = dotsRead_(se, 2, 1, n, 8), dv = se.getRange(2, 2, n, 2).getDisplayValues();
    v.forEach((r, i) => {
      const d = dotsDateKey_(r[0], tz);
      if (!d || d < from || d > today) return;
      water[d] = (water[d] || 0) + (Number(r[3]) || 0);
      if (d === today) todaySess.push({ id: String(r[7] || ''), a: dotsHm_(dv[i][0]), b: dotsHm_(dv[i][1]) });
    });
  }
  const live = dotsSession_();
  if (live.id && live.start && Utilities.formatDate(new Date(live.start), tz, 'yyyy-MM-dd') === today) {
    const hm = d => { const p = Utilities.formatDate(d, tz, 'H:m').split(':'); return Number(p[0]) * 60 + Number(p[1]); };
    todaySess.push({ id: live.id, a: hm(new Date(live.start)), b: hm(new Date(live.pausedAt || Date.now())), live: true });
  }

  // Dots: weeds per day and kind.
  const tags = {}, todayDots = [];
  const sh = ss.getSheetByName('Dots');
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(sh.getLastRow() - 1, 8000);
    dotsRead_(sh, sh.getLastRow() - n + 1, 1, n, 9).forEach(r => {
      if (!(r[0] instanceof Date)) return;
      const d = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
      if (d < from || d > today) return;
      const tag = String(r[5] || '');
      (tags[d] = tags[d] || []).push(tag);
      if (d === today) {
        const p = Utilities.formatDate(r[0], tz, 'H:m').split(':');
        todayDots.push({ min: Number(p[0]) * 60 + Number(p[1]), area: String(r[3] || ''), tag, sess: String(r[8] || '') });
      }
    });
  }
  const pct = d => water[d] ? Math.max(0, Math.round(((water[d] || 0) - dotsDrink_(tags[d] || [])) / goal * 100)) : (tags[d] ? 0 : null);

  if (range === 'today') {
    // Longest clean stretch: the longest run of watering with no weed noticed.
    let best = null;
    todaySess.forEach(s => {
      if (s.a == null || s.b == null) return;
      const b = s.b < s.a ? s.b + 1440 : s.b;
      const pts = [s.a].concat(todayDots.filter(d => d.sess && d.sess === s.id).map(d => d.min).filter(m => m >= s.a && m <= b)).concat([b]).sort((x, y) => x - y);
      for (let i = 1; i < pts.length; i++) {
        const len = pts[i] - pts[i - 1];
        if (!best || len > best.min) best = { min: len, from: dotsHmLabel_(pts[i - 1]), to: dotsHmLabel_(pts[i] % 1440) };
      }
    });
    let revisit = 0;
    const rv = ss.getSheetByName('Revision');
    if (rv && rv.getLastRow() > 1) {
      dotsRead_(rv, 2, 1, rv.getLastRow() - 1, 9).forEach(r => {
        const d = dotsDateKey_(r[0], tz);
        if (r[2] && d <= today && r[5] !== true && !String(r[8] || '')) revisit++;
      });
    }
    const byArea = {};
    todayDots.forEach(d => { const a = d.area || 'No area'; byArea[a] = (byArea[a] || 0) + 1; });
    const kinds = {};
    todayDots.forEach(d => { const t = d.tag || 'No name'; kinds[t] = (kinds[t] || 0) + 1; });
    const main = Object.keys(kinds).filter(k => k !== 'No name').sort((a, b) => kinds[b] - kinds[a])[0] || '';
    return { range, water: water[today] || 0, liveId: live.id || '', goal, weeds: todayDots.length, clean: best, revisit,
      main, mainN: main ? kinds[main] : 0,
      areas: Object.keys(byArea).sort((a, b) => byArea[b] - byArea[a]).map(a => ({ area: a, n: byArea[a] })) };
  }

  // Week or cycle: one column per day (week) or per week (cycle).
  const cols = [], slots = range === 'week' ? 7 : weeks;
  for (let i = 0; i < slots; i++) {
    const days = range === 'week' ? [nowWeek * 7 + i] : [0, 1, 2, 3, 4, 5, 6].map(k => i * 7 + k);
    const keys = days.filter(n => n <= todayN).map(keyOf);
    const label = range === 'week' ? Utilities.formatDate(new Date(keyOf(days[0]) + 'T12:00:00'), tz, 'EEE').charAt(0) : 'W' + (i + 1);
    if (!keys.length) { cols.push({ label, pct: null, stage: -1, weeds: 0, future: true, now: false }); continue; }
    const ps = keys.map(pct).filter(p => p != null);
    const p = ps.length ? Math.round(ps.reduce((a, b) => a + b, 0) / (range === 'week' ? ps.length : keys.length)) : null;
    const w = keys.reduce((a, k) => a + (tags[k] || []).length, 0);
    cols.push({ label, pct: p, stage: dotsStage_(p), weeds: w, future: false, now: range === 'week' ? keys[0] === today : i === nowWeek, blooms: keys.filter(k => (pct(k) || 0) >= GARDEN.fullBloom).length });
  }
  // Weeds by kind, one count per column up to now.
  const per = {};
  cols.forEach((col, i) => {
    if (col.future) return;
    const days = range === 'week' ? [nowWeek * 7 + i] : [0, 1, 2, 3, 4, 5, 6].map(k => i * 7 + k);
    days.filter(n => n <= todayN).map(keyOf).forEach(k => (tags[k] || []).forEach(t => {
      t = t || 'No name';
      per[t] = per[t] || cols.filter(c => !c.future).map(() => 0);
      per[t][i]++;
    }));
  });
  const kinds = Object.keys(per).map(k => {
    const v = per[k], L = v.length, half = Math.max(1, Math.min(3, Math.floor(L / 2)));
    const nowS = v.slice(L - half).reduce((a, b) => a + b, 0), prevS = v.slice(Math.max(0, L - 2 * half), L - half).reduce((a, b) => a + b, 0);
    let state = dotsWeedState_(nowS, prevS);
    if (L < 2) state = 'new';
    return { tag: k, counts: v, total: v.reduce((a, b) => a + b, 0), state };
  }).sort((a, b) => b.total - a.total).slice(0, 6);
  const day = dotsDay_(ss);
  return { range, cols, kinds, blooms: cols.reduce((a, c) => a + (c.blooms || 0), 0), streak: day.streak, week: nowWeek + 1, weeks };
}

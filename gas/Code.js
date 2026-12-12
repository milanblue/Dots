/**
 * BOARD — the "Today" dashboard, laid out like the Dot and Revise mockup.
 * Everything on it reads from the Dots, Revision and Dot settings tabs.
 * The few cells you type in (focus, pattern notes, outcomes) are kept when you rebuild.
 *
 * Menu: Dots → Build dashboard. Re-run it after changing tags or areas in Dot settings.
 */

const BOARD = {
  name: 'Today',
  logRows: 30,       // dots shown in today's log
  tonightRows: 8,    // revision moments shown
  outcomeRows: 6,
  widths: [24, 120, 220, 90, 150, 110, 280, 90, 90, 90, 90, 90, 90, 90, 90],
  font: 'Inter',
  ink: '#1d1d1f', sub: '#6e6e73', head: '#f3f3f3', card: '#f5f5f7', line: '#e5e5ea',
  focusFill: '#e8f0fb', captureFill: '#f2f2f4', tonightFill: '#efedfb',
  feels: {
    Worry: 'Running ahead to what might go wrong → back to the next small action',
    Fear: 'Bracing against an outcome → feel the end, then act from it',
    Desire: 'Pulled toward something else → feel the finished thing again',
    Need: 'Grasping for reassurance or a result → assume it is already yours',
    Default: 'Autopilot, the old groove → pause and choose again',
    Energy: 'Too much charge, rushing → one slow exhale, one thing',
  },
};

function onOpen() {
  if (typeof dotsMenu_ === 'function') dotsMenu_();
  try { boardFillLog_(SpreadsheetApp.getActive()); } catch (e) {}
}

/**
 * Edits in the sheet:
 *  - Today's log: a changed Tag or Note is written back to that dot on the Dots tab.
 *  - Dots tab: Today's log refreshes.
 *  - Dot settings: Today rebuilds when the tags or areas change (your typed cells are kept).
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet(), name = sh.getName(), ss = e.source;
  if (name === BOARD.name) {
    const L = boardLayout_();
    if (!L) return;
    const r = e.range.getRow(), c = e.range.getColumn();
    if (r < L.d0 || r >= L.d0 + BOARD.logRows || (c !== 6 && c !== 7) || e.range.getNumRows() > 1) return;
    const map = JSON.parse(PropertiesService.getDocumentProperties().getProperty('boardLogRows') || '[]');
    const dotRow = map[r - L.d0];
    if (!dotRow) return;
    ss.getSheetByName('Dots').getRange(dotRow, c).setValue(e.range.getValue());
  } else if (name === 'Dots') {
    boardFillLog_(ss);
  } else if (name === 'Dot settings' || name === 'Areas') {
    boardSync_(ss);
  }
}

/** Rebuilds Today when the tags or areas in Dot settings have changed. Cheap when nothing changed. */
function boardSync_(ss) {
  const cfg = dotsConfig_(ss), areas = dotsAreas_(ss);
  const dp = PropertiesService.getDocumentProperties();
  if (!ss.getSheetByName(BOARD.name)) return;
  if (dp.getProperty('boardSig') !== boardSig_(cfg, areas)) buildBoard();
}

function boardSig_(cfg, areas) {
  return cfg.tags.map(t => t.key + t.short + t.color + (t.side || '')).join('|') + '#' + areas.join('|');
}

function boardLayout_() {
  try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty('boardLayout') || 'null'); } catch (e) { return null; }
}

/** Writes today's dots into the Today log as real cells, with a tag dropdown on each. */
function boardFillLog_(ss) {
  const s = ss.getSheetByName(BOARD.name), L = boardLayout_();
  if (!s || !L) return;
  const cfg = dotsConfig_(ss);
  const dots = dotsToday_(ss).slice(-BOARD.logRows);
  const n = BOARD.logRows;
  const rows = [];
  for (let i = 0; i < n; i++) {
    const d = dots[i];
    if (!d) { rows.push(['', '', '', '', '', '']); continue; }
    const gap = typeof d.gap === 'number' && d.gap > 0 ? d.gap : '';
    rows.push([d.time, [d.area, d.activity].filter(String).join(' · '), gap,
      gap === '' ? '' : '■'.repeat(Math.min(20, Math.round(gap / 10) + 1)), d.tag || '', d.note || '']);
  }
  const block = s.getRange(L.d0, 2, n, 6);
  block.clearDataValidations();
  block.setValues(rows);
  if (dots.length) {
    s.getRange(L.d0, 6, dots.length, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(cfg.tags.map(t => t.key), true).setAllowInvalid(true).build());
  }
  PropertiesService.getDocumentProperties().setProperty('boardLogRows', JSON.stringify(dots.map(d => d.row)));
}

/** Builds (or rebuilds) the Today tab and tidies the workbook. */
function buildBoard() {
  const ss = SpreadsheetApp.getActive();
  dotsEnsure_(ss);
  const cfg = dotsConfig_(ss);
  const keep = boardKeep_(ss);
  let s = ss.getSheetByName(BOARD.name);
  if (s) { s.clear(); s.clearConditionalFormatRules(); s.getDataRange().clearDataValidations(); s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).breakApart(); }
  else s = ss.insertSheet(BOARD.name, 0);
  const tags = cfg.tags.filter(t => t.side !== 'Toward').concat(cfg.tags.filter(t => t.side === 'Toward')), areas = dotsAreas_(ss), nT = tags.length;
  const nAway = Math.max(1, tags.filter(t => t.side !== 'Toward').length);
  const lastCol = Math.max(7, 3 + nT);
  if (s.getMaxColumns() < lastCol + 1) s.insertColumnsAfter(s.getMaxColumns(), lastCol + 1 - s.getMaxColumns());
  s.setHiddenGridlines(true);
  s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).setFontFamily(BOARD.font).setFontSize(10).setFontColor(BOARD.ink).setVerticalAlignment('middle');
  BOARD.widths.forEach((w, i) => { if (i < s.getMaxColumns()) s.setColumnWidth(i + 1, w); });
  const L = c => String.fromCharCode(64 + c);
  const sec = (r, t) => s.getRange(r, 2).setValue(t).setFontSize(9).setFontWeight('bold').setFontColor(BOARD.sub);
  const header = (r, vals) => s.getRange(r, 2, 1, vals.length).setValues([vals]).setBackground(BOARD.head).setFontWeight('bold').setFontColor(BOARD.sub);
  const box = (r1, r2, c2) => s.getRange(r1, 2, r2 - r1 + 1, c2 - 1).setBorder(true, true, true, true, false, true, BOARD.line, SpreadsheetApp.BorderStyle.SOLID);
  const D = 'Dots!', today = 'TODAY()';

  // Title and headline numbers
  s.getRange('B2').setValue('Dots').setFontSize(22).setFontWeight('bold');
  s.getRange('B3').setFormula('=TEXT(TODAY(),"dddd, mmmm d")').setFontColor(BOARD.sub).setFontSize(11);
  const kp = [['B', 'Dots today', `=COUNTIF(${D}B2:B,${today})`],
    ['C', 'Avg gap', `=IFERROR(ROUND(AVERAGEIFS(${D}H2:H,${D}B2:B,${today},${D}H2:H,">0"))&" min","—")`],
    ['E', 'Longest stretch', `=IFERROR(IF(MAXIFS(${D}H2:H,${D}B2:B,${today})=0,"—",MAXIFS(${D}H2:H,${D}B2:B,${today})&" min"),"—")`],
    ['G', 'Main pull', '']];
  kp.forEach(([c, lab, f]) => { s.getRange(c + '5').setValue(lab).setFontSize(9).setFontColor(BOARD.sub); if (f) s.getRange(c + '6').setFormula(f); });
  s.getRange('B6:G6').setFontSize(20).setFontWeight('bold').setHorizontalAlignment('left');

  // Focus
  sec(8, "THIS WEEK'S FOCUS");
  s.getRange('B9:C10').setValues([['Focus', keep.focus || 'Being'], ['Now doing', '']]);
  s.getRange('C9').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Being', 'Presence', 'State', 'Execution'], true).build());
  s.getRange('C10').setFormula(`=IFERROR(ARRAYFORMULA(LOOKUP(2,1/(${D}D2:D<>""),${D}D2:D&IF(${D}E2:E="",""," · "&${D}E2:E))),"")`);
  s.getRange('D9').setValue('Before each block: Who am I being? What does that person do next?');
  s.getRange('D9:G9').merge(); s.getRange('C10:G10').merge();
  s.getRange('B9:G10').setBackground(BOARD.focusFill); s.getRange('B9:B10').setFontWeight('bold');
  s.getRange('C9').setFontWeight('bold').setFontColor('#185fa5');

  // Capture
  sec(12, 'CAPTURE · THREE SECONDS');
  s.getRange('B13:C15').setValues([
    ['1 · Tap', "Stamps the time and what you're doing. That alone is a dot. A catch, not a failure."],
    ['2 · Tag', ''],
    ['3 · Speak', 'Optional. Dictate a line when something stands out. Then straight back to the work.']]);
  s.getRange('C14').setFormula(`="Optional. One word for what pulled you: "&TEXTJOIN(", ",TRUE,'Dot settings'!B5:B16)&"."`);
  ['C13:G13', 'C14:G14', 'C15:G15'].forEach(a => s.getRange(a).merge());
  s.getRange('B13:G15').setBackground(BOARD.captureFill); s.getRange('B13:B15').setFontWeight('bold');

  // Today's dot log
  const r0 = 17, h0 = 18, d0 = 19, d1 = d0 + BOARD.logRows - 1;
  sec(r0, 'DOT LOG · TODAY');
  header(h0, ['Time', 'Activity', 'Gap (min)', 'Spacing', 'Tag', 'Note']);
  // The log is filled by the script (boardFillLog_), so its Tag and Note cells can be edited.
  s.getRange(d0, 2, BOARD.logRows, 1).setHorizontalAlignment('right').setFontColor(BOARD.sub);
  s.getRange(d0, 4, BOARD.logRows, 1).setHorizontalAlignment('center');
  s.getRange(d0, 6, BOARD.logRows, 1).setHorizontalAlignment('center').setFontWeight('bold');
  s.getRange(d0, 5, BOARD.logRows, 1).setFontSize(9).setWrap(false).setHorizontalAlignment('left');
  s.getRange(d0, 7, BOARD.logRows, 1).setWrap(true);
  s.getRange(d0, 2, BOARD.logRows, 6).setBorder(null, null, null, null, null, true, BOARD.line, SpreadsheetApp.BorderStyle.SOLID);
  box(h0, d1, 7);

  // By area
  const a0 = d1 + 2, ah = a0 + 1, ar = ah + 1, aEnd = ar + areas.length - 1;
  sec(a0, 'BY AREA · WHAT PULLS YOU WHERE');
  s.getRange(a0, 6).setValue('Show').setFontSize(9).setFontColor(BOARD.sub).setHorizontalAlignment('right');
  s.getRange(a0, 7).setValue(keep.period || 'Today')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Today', 'This week', 'This cycle'], true).build()).setFontWeight('bold');
  const start = `IF($G$${a0}="Today",TODAY(),IF($G$${a0}="This week",TODAY()-WEEKDAY(TODAY(),3),IFERROR(CycleStart,TODAY()-83)))`;
  header(ah, ['Area', 'Dots'].concat(tags.map(t => t.key)));
  areas.forEach((a, i) => {
    const r = ar + i;
    s.getRange(r, 2).setValue(a);
    s.getRange(r, 3).setFormula(`=COUNTIFS(${D}D2:D,$B${r},${D}B2:B,">="&${start})`);
    tags.forEach((t, j) => {
      const c = 4 + j;
      s.getRange(r, c).setFormula(`=IF($C${r}=0,"",COUNTIFS(${D}D2:D,$B${r},${D}B2:B,">="&${start},${D}F2:F,${L(c)}$${ah})/$C${r})`);
    });
  });
  s.getRange(ar, 3, areas.length, 1 + nT).setHorizontalAlignment('center');
  s.getRange(ar, 4, areas.length, nT).setNumberFormat('0%;;""');
  s.getRange(ar, 2, areas.length, 2 + nT).setBorder(null, null, null, null, null, true, BOARD.line, SpreadsheetApp.BorderStyle.SOLID);
  box(ah, aEnd, 3 + nT);

  // Patterns
  const p0 = aEnd + 2, ph = p0 + 1, pr = ph + 1, pEnd = pr + nT - 1;
  sec(p0, 'PATTERNS · WHEN A TAG REPEATS, WRITE WHAT YOU SEE');
  header(ph, ['Tag', 'Feels like → the return', 'Today', 'This week', 'Note it?', 'Pattern note']);
  tags.forEach((t, i) => {
    const r = pr + i;
    s.getRange(r, 2, 1, 2).setValues([[t.key, keep.feels[t.key] || BOARD.feels[t.key] || '']]);
    s.getRange(r, 4).setFormula(`=COUNTIFS(${D}F2:F,$B${r},${D}B2:B,TODAY())`);
    s.getRange(r, 5).setFormula(`=COUNTIFS(${D}F2:F,$B${r},${D}B2:B,">="&(TODAY()-WEEKDAY(TODAY(),3)))`);
    s.getRange(r, 6).setFormula(`=IF(AND(E${r}>='Dot settings'!$J$5,G${r}=""),"Write one","")`);
    s.getRange(r, 7).setValue(keep.notes[t.key] || '');
  });
  s.getRange(pr, 3, nT, 1).setWrap(true).setFontColor(BOARD.sub);
  s.getRange(pr, 4, nT, 3).setHorizontalAlignment('center');
  s.getRange(pr, 6, nT, 1).setFontWeight('bold').setFontColor('#d85a30');
  s.getRange(pr, 7, nT, 1).setWrap(true);
  s.getRange(pr, 2, nT, 1).setFontWeight('bold').setHorizontalAlignment('center');
  s.getRange(pr, 2, nT, 6).setBorder(null, null, null, null, null, true, BOARD.line, SpreadsheetApp.BorderStyle.SOLID);
  box(ph, pEnd, 7);

  // Tonight
  const t0 = pEnd + 2, th = t0 + 1, tr = th + 1, tEnd = tr + BOARD.tonightRows - 1;
  sec(t0, 'TONIGHT · FIVE-MINUTE REVISION');
  s.getRange(t0, 6, 1, 2).merge().setValue('Edit these on the Tonight page').setFontSize(9).setFontColor(BOARD.sub).setHorizontalAlignment('right');
  header(th, ['Added', 'Moment', 'Source', 'What happened', 'Replayed', 'If-then']);
  s.getRange(tr, 2).setFormula(
    `=IFERROR(ARRAY_CONSTRAIN(FILTER({TEXT(Revision!H2:H,"h:mm AM/PM"),Revision!C2:C,Revision!D2:D,Revision!E2:E,IF(Revision!F2:F=TRUE,"✓",""),Revision!G2:G},` +
    `Revision!C2:C<>"",(Revision!A2:A=TODAY())+(Revision!F2:F<>TRUE)),${BOARD.tonightRows},6),"")`);
  s.getRange(tr, 2, BOARD.tonightRows, 6).setBackground(BOARD.tonightFill).setWrap(true)
    .setBorder(null, null, null, null, null, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID);
  s.getRange(tr, 2, BOARD.tonightRows, 1).setFontColor(BOARD.sub);
  s.getRange(tr, 4, BOARD.tonightRows, 1).setFontColor(BOARD.sub).setFontSize(9);
  s.getRange(tr, 6, BOARD.tonightRows, 1).setHorizontalAlignment('center').setFontWeight('bold').setFontColor('#534ab7');
  box(th, tEnd, 7);

  // This week
  const w0 = tEnd + 2, wh = w0 + 1, wr = wh + 1;
  sec(w0, 'THIS WEEK · SPACE BETWEEN DOTS');
  header(wh, ['Day', 'Dots', 'Avg gap', 'Longest stretch', 'Revised']);
  for (let i = 0; i < 7; i++) {
    const r = wr + i, day = `(TODAY()-WEEKDAY(TODAY(),3)+${i})`;
    s.getRange(r, 2).setFormula(`=TEXT(${day},"ddd")`);
    s.getRange(r, 3).setFormula(`=IF(${day}>TODAY(),"",COUNTIF(${D}B2:B,${day}))`);
    s.getRange(r, 4).setFormula(`=IF(${day}>TODAY(),"",IFERROR(ROUND(AVERAGEIFS(${D}H2:H,${D}B2:B,${day},${D}H2:H,">0"))&" min","—"))`);
    s.getRange(r, 5).setFormula(`=IF(${day}>TODAY(),"",IFERROR(IF(MAXIFS(${D}H2:H,${D}B2:B,${day})=0,"—",MAXIFS(${D}H2:H,${D}B2:B,${day})&" min"),"—"))`);
    s.getRange(r, 6).setFormula(`=IF(${day}>TODAY(),"",IF(COUNTIFS(Revision!A2:A,${day},Revision!F2:F,TRUE)>0,"✓",""))`);
  }
  s.getRange(wr, 3, 7, 4).setHorizontalAlignment('center');
  s.getRange(wr, 6, 7, 1).setFontColor('#185fa5').setFontWeight('bold');
  s.getRange(wr, 2, 7, 5).setBorder(null, null, null, null, null, true, BOARD.line, SpreadsheetApp.BorderStyle.SOLID);
  box(wh, wr + 6, 6);

  // Outcomes
  const o0 = wr + 8, oh = o0 + 1, orr = oh + 1, oEnd = orr + BOARD.outcomeRows - 1;
  sec(o0, 'OUTCOMES · THIS WEEK · THE HONEST CHECK');
  header(oh, ['Goal', 'Hard evidence', 'Target', 'This week', 'Felt', 'Read']);
  const outs = keep.outcomes.length ? keep.outcomes : [
    ['Freelance', 'Shots approved by the client', 3, '', ''],
    ['Own business', 'Outreach messages sent', 10, '', ''],
    ['State Mastery', 'Meditation sessions', 7, '', ''],
    ['Golf', 'Practice sessions with a scored round', 2, '', '']];
  for (let i = 0; i < BOARD.outcomeRows; i++) {
    const r = orr + i, v = outs[i] || ['', '', '', '', ''];
    s.getRange(r, 2, 1, 5).setValues([v.slice(0, 5)]);
    s.getRange(r, 7).setFormula(`=IF(OR(B${r}="",E${r}=""),"",IF(E${r}>=D${r}*0.8,IF(F${r}="Lost","Moving despite the noise","Moving"),IF(F${r}="Fully","Feels good, not moving: check for comfort","Not moving: change the method")))`);
  }
  s.getRange(orr, 6, BOARD.outcomeRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Fully', 'Partly', 'Lost'], true).build())
    .setHorizontalAlignment('center').setFontWeight('bold');
  s.getRange(orr, 4, BOARD.outcomeRows, 2).setHorizontalAlignment('center');
  s.getRange(orr, 3, BOARD.outcomeRows, 1).setWrap(true);
  s.getRange(orr, 2, BOARD.outcomeRows, 6).setBorder(null, null, null, null, null, true, BOARD.line, SpreadsheetApp.BorderStyle.SOLID);
  box(oh, oEnd, 7);

  // Colours that follow the data
  const rules = [];
  const add = (range, f, font, fill, bold) => {
    const b = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setRanges([range]);
    if (font) b.setFontColor(font); if (fill) b.setBackground(fill); if (bold) b.setBold(true);
    rules.push(b.build());
  };
  tags.forEach(t => {
    const tint = boardTint_(t.color, 0.82);
    add(s.getRange(d0, 6, BOARD.logRows, 1), `=$F${d0}="${t.key}"`, t.color, tint, true);
    add(s.getRange(d0, 5, BOARD.logRows, 1), `=$F${d0}="${t.key}"`, t.color);
    add(s.getRange(pr, 2, nT, 1), `=$B${pr}="${t.key}"`, t.color, tint, true);
    add(s.getRange(ah, 4 + tags.indexOf(t), 1, 1), '=TRUE', t.color, null, true);
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpointWithValue('#ffffff', SpreadsheetApp.InterpolationType.NUMBER, '0')
    .setGradientMaxpointWithValue('#f0997b', SpreadsheetApp.InterpolationType.NUMBER, '1')
    .setRanges([s.getRange(ar, 4, areas.length, nT)]).build());
  const fr = s.getRange(orr, 6, BOARD.outcomeRows, 1), rd = s.getRange(orr, 7, BOARD.outcomeRows, 1);
  add(fr, `=$F${orr}="Fully"`, '#27500a', '#eaf3de', true);
  add(fr, `=$F${orr}="Partly"`, '#633806', '#faeeda', true);
  add(fr, `=$F${orr}="Lost"`, '#791f1f', '#fcebeb', true);
  add(rd, `=ISNUMBER(SEARCH("comfort",$G${orr}))`, '#712b13', '#faece7');
  add(rd, `=LEFT($G${orr},10)="Not moving"`, '#791f1f', '#fcebeb');
  add(rd, `=LEFT($G${orr},6)="Moving"`, '#27500a', '#eaf3de');
  // Main pull: the tag with the most dots today.
  const pA = pr + nAway - 1;   // Main pull looks at Away tags only
  s.getRange('G6').setFormula(`=IF(MAX($D$${pr}:$D$${pA})=0,"—",INDEX($B$${pr}:$B$${pA},MATCH(MAX($D$${pr}:$D$${pA}),$D$${pr}:$D$${pA},0)))`);
  tags.forEach(t => add(s.getRange('G6'), `=$G$6="${t.key}"`, t.color));
  s.setConditionalFormatRules(rules);

  // Remember where the typed cells are, so a rebuild keeps them.
  const dp = PropertiesService.getDocumentProperties();
  dp.setProperty('boardLayout', JSON.stringify({ a0, pr, nT, orr, rows: BOARD.outcomeRows, d0 }));
  dp.setProperty('boardSig', boardSig_(cfg, areas));
  boardFillLog_(ss);
  s.setFrozenRows(0);
  ss.setActiveSheet(s);
  boardTidy_(ss);
  ss.toast('Today is ready.', 'Dots', 4);
}

/** Reads what you typed on the old Today tab before it is rebuilt. */
function boardKeep_(ss) {
  const keep = { focus: '', period: '', feels: {}, notes: {}, outcomes: [] };
  const s = ss.getSheetByName(BOARD.name);
  let L;
  try { L = JSON.parse(PropertiesService.getDocumentProperties().getProperty('boardLayout') || 'null'); } catch (e) { L = null; }
  if (!s || !L) return keep;
  keep.focus = String(s.getRange('C9').getValue() || '');
  keep.period = String(s.getRange(L.a0, 7).getValue() || '');
  s.getRange(L.pr, 2, L.nT, 6).getValues().forEach(r => {
    if (!r[0]) return;
    if (r[1]) keep.feels[r[0]] = r[1];
    if (r[5]) keep.notes[r[0]] = r[5];
  });
  keep.outcomes = s.getRange(L.orr, 2, L.rows, 5).getValues().filter(r => r.some(String));
  return keep;
}

/** Puts the tabs in a clean order and hides the working tabs you don't need to look at. */
function boardTidy_(ss) {
  const order = [BOARD.name, 'Dots', 'Sessions', 'Revision', 'Areas', 'Dot settings'];
  order.forEach((n, i) => {
    const sh = ss.getSheetByName(n);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  const old = ss.getSheetByName('Dot review');
  if (old) ss.deleteSheet(old);           // replaced by Today
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  ss.setActiveSheet(ss.getSheetByName(BOARD.name));
}

/** A pale version of a colour, for the tag chips. */
function boardTint_(hex, amt) {
  const n = parseInt(String(hex).replace('#', ''), 16);
  if (isNaN(n)) return '#f2f2f4';
  const ch = [n >> 16 & 255, n >> 8 & 255, n & 255].map(c => Math.round(c + (255 - c) * amt));
  return '#' + ch.map(c => c.toString(16).padStart(2, '0')).join('');
}

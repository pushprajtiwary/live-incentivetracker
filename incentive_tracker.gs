/**
 * LIVE INCENTIVE TRACKER - builds two sheets in this spreadsheet:
 *   1. "Config"            -> cohort ARR targets + slab thresholds/multipliers (editable)
 *   2. "Incentive Tracker" -> one row per GL, all live formulas
 *
 * HOW TO RUN: open the spreadsheet -> Extensions > Apps Script -> paste this file ->
 * Save -> select buildIncentiveTracker -> Run (authorise once).
 * Re-running rebuilds both sheets (any manual edits to them are overwritten).
 */

// ---- Theme (change these to match your brand) ----
var THEME = {
  header: '#1F2A44',      // dark navy
  headerText: '#FFFFFF',
  group: '#0F9D8A',       // teal accent for group labels
  groupText: '#FFFFFF',
  band: '#F4F7FA',
  good: '#D9F2E6',
  bad: '#FBE3E1',
  font: 'Inter'
};

var MAX_GL_ROWS = 60;      // supports up to 60 GLs listed in the Target sheet
var FIRST_ROW = 5;         // first data row on tracker
var RANGE_END = 3000;      // how many source rows the formulas scan

function buildIncentiveTracker() {
  var ss = SpreadsheetApp.getActive();
  buildConfig_(ss);
  buildTracker_(ss);
  SpreadsheetApp.flush();
  ss.setActiveSheet(ss.getSheetByName('Incentive Tracker'));
}

function buildConfig_(ss) {
  var sh = ss.getSheetByName('Config') || ss.insertSheet('Config');
  sh.clear();
  sh.clearConditionalFormatRules();

  sh.getRange('A1').setValue('Incentive Config').setFontSize(14).setFontWeight('bold');

  var params = [
    ['Parameter', 'Value', 'Multiplier'],
    ['Incentive month (any date in the month; default = today)', '=TODAY()', ''],
    ['Meta incentive at 100% of Hits target', 0.25, ''],
    ['Min Hits achievement to unlock incentive', 0.5, ''],
    ['ARR qualifier (% of ARR target)', 0.85, ''],
    ['ARR tier 1 (x of target)', 1.5, 1.25],
    ['ARR tier 2 (x of target)', 2, 2],
    ['Spend/Live qualifier (%) - below this = 0', 60, ''],
    ['Spend/Live high (%) - above this gets the multiplier', 80, 1.25],
    ['NPS high - above this gets the multiplier', 10, 1.25],
    ['NPS low - below this gets the multiplier', 0, 0.5],
    ['Default (middle band) multiplier', 1, '']
  ];
  // Rows 2..13  -> B3 = month, B4 = rate, B5 = hits min, B6 = ARR qualifier,
  // B7/C7 tier1, B8/C8 tier2, B9 spend min, B10/C10 spend high, B11/C11 NPS high, B12/C12 NPS low, B13 default mult
  // params[0] is the header on row 2, params[1] lands on row 3 etc.
  sh.getRange(2, 1, params.length, 3).setValues(params);

  // Cohort ARR target table
  var cohorts = [['Cohort', 'ARR target (INR)']];
  var vals = [1859, 4035, 4960, 5824, 6647, 6971, 7435];
  for (var i = 0; i <= 12; i++) {
    cohorts.push(['M' + i, i < vals.length ? vals[i] : '=F9']);
  }
  sh.getRange(2, 5, cohorts.length, 2).setValues(cohorts);
  sh.getRange('G2').setValue('Note: M7 and above were not in the screenshot - they default to the M6 value. Overwrite F10:F15 with the real targets.')
    .setFontStyle('italic').setFontColor('#B45F06');

  // formatting
  [sh.getRange('A2:C2'), sh.getRange('E2:F2')].forEach(function (r) {
    r.setBackground(THEME.header).setFontColor(THEME.headerText).setFontWeight('bold');
  });
  sh.getRange('B3').setNumberFormat('dd mmm yyyy');
  sh.getRange('B4:B6').setNumberFormat('0%');
  sh.getRange('B7:B8').setNumberFormat('0.0"x"');
  sh.getRange('C4:C13').setNumberFormat('0.00"x"');
  sh.getRange('B13').setNumberFormat('0.00"x"');
  sh.getRange('F3:F15').setNumberFormat('#,##0');
  sh.getRange('B3:C13').setBackground('#FFF9E5'); // editable inputs
  sh.getRange('F3:F15').setBackground('#FFF9E5');
  sh.setColumnWidth(1, 380);
  sh.setColumnWidth(2, 110);
  sh.setColumnWidth(3, 100);
  sh.setColumnWidth(4, 30);
  sh.setColumnWidth(5, 80);
  sh.setColumnWidth(6, 130);
  sh.getRange('A1:F15').setFontFamily(THEME.font);
}

function buildTracker_(ss) {
  var sh = ss.getSheetByName('Incentive Tracker') || ss.insertSheet('Incentive Tracker', 0);
  sh.clear();
  sh.clearConditionalFormatRules();
  sh.setFrozenRows(4);
  sh.setFrozenColumns(1);

  var E = RANGE_END;
  var HIT_B = "'HIT 2 Handover'!$B$2:$B$" + E;
  var HIT_E = "'HIT 2 Handover'!$E$2:$E$" + E;
  var MAIN_D = "'main sheet - refined'!$D$2:$D$" + E;
  var MAIN_E = "'main sheet - refined'!$E$2:$E$" + E;
  var MAIN_F = "'main sheet - refined'!$F$2:$F$" + E;
  var ARR_B = "'ARR Achieved'!$B$2:$B$" + E;
  var ARR_E = "'ARR Achieved'!$E$2:$E$" + E;

  // HIT Date key (yyyymm) - works for real dates and for text like "Nov 20 2026"
  var hitKey = 'IFERROR(IF(ISNUMBER(' + HIT_B + '),TEXT(' + HIT_B + ',"yyyymm"),' +
    'RIGHT(TRIM(' + HIT_B + '),4)&TEXT(DATEVALUE("1 "&LEFT(TRIM(' + HIT_B + '),3)&" 2000"),"mm")),"")';

  // title + group labels + headers
  sh.getRange('A1').setValue('LIVE INCENTIVE TRACKER').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setFormula('="Incentive month: "&TEXT(Config!$B$3,"mmmm yyyy")&"   |   Last refreshed: "&TEXT(NOW(),"dd mmm yyyy hh:mm")')
    .setFontColor('#5F6B7A');

  var groups = [['B3:E3', 'HITS'], ['F3:J3', 'ARR (OUTPUT QUALIFIER)'], ['K3:N3', 'INPUT METRICS'], ['O3:P3', 'RESULT']];
  groups.forEach(function (g) {
    var r = sh.getRange(g[0]);
    r.merge().setValue(g[1]).setBackground(THEME.group).setFontColor(THEME.groupText)
      .setFontWeight('bold').setHorizontalAlignment('center');
  });

  var headers = ['GL', 'Hits Target', 'Hits Achieved', 'Hits Ach %', 'Meta Incentive %',
    'ARR Target', 'ARR Achieved', 'ARR Ach %', 'ARR Qualified?', 'ARR Multiplier',
    'Spend / Live %', 'Spend/Live Multiplier', 'NPS', 'NPS Multiplier',
    'Final Incentive %', 'Status'];
  sh.getRange(4, 1, 1, headers.length).setValues([headers])
    .setBackground(THEME.header).setFontColor(THEME.headerText).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.setRowHeight(4, 44);

  var rows = [];
  for (var i = 0; i < MAX_GL_ROWS; i++) {
    var r = FIRST_ROW + i;        // tracker row
    var t = 2 + i;                // Target sheet row
    var blank = '$A' + r + '=""';
    rows.push([
      // A GL
      '=IF(Target!A' + t + '="","",TRIM(Target!A' + t + '))',
      // B Hits target
      '=IF(' + blank + ',"",Target!B' + t + ')',
      // C Hits achieved: HIT 2 Handover rows for this GL in the incentive month
      '=IF(' + blank + ',"",ARRAYFORMULA(SUMPRODUCT(--(TRIM(' + HIT_E + ')=TRIM($A' + r + ')),--(' + hitKey + '=TEXT(Config!$B$3,"yyyymm")))))',
      // D Hits %
      '=IF(' + blank + ',"",IFERROR(C' + r + '/B' + r + ',0))',
      // E Meta incentive %
      '=IF(' + blank + ',"",IF(D' + r + '<Config!$B$5,0,Config!$B$4*D' + r + '))',
      // F ARR target (cohort-wise, Hit in progress sellers owned by this GL)
      '=IF(' + blank + ',"",ARRAYFORMULA(SUMPRODUCT(--(TRIM(' + MAIN_E + ')="Hit in progress"),--(TRIM(' + MAIN_F + ')=TRIM($A' + r + ')),' +
        'IFERROR(VLOOKUP(TRIM(' + MAIN_D + '),Config!$E$3:$F$15,2,FALSE),0))))',
      // G ARR achieved
      '=IF(' + blank + ',"",ARRAYFORMULA(SUMPRODUCT(--(TRIM(' + ARR_B + ')=TRIM($A' + r + ')),' + ARR_E + ')))',
      // H ARR %
      '=IF(' + blank + ',"",IFERROR(G' + r + '/F' + r + ',0))',
      // I ARR qualified
      '=IF(' + blank + ',"",IF(H' + r + '>=Config!$B$6,"Yes","No"))',
      // J ARR multiplier
      '=IF(' + blank + ',"",IF(H' + r + '>=Config!$B$8,Config!$C$8,IF(H' + r + '>=Config!$B$7,Config!$C$7,IF(H' + r + '>=Config!$B$6,Config!$B$13,0))))',
      // K Spend / Live %
      '=IF(' + blank + ',"",IFERROR(INDEX(SpendbyLive!$D$2:$D$' + E + ',MATCH(TRIM($A' + r + '),ARRAYFORMULA(TRIM(SpendbyLive!$A$2:$A$' + E + ')),0)),""))',
      // L Spend multiplier
      '=IF(' + blank + ',"",IF(K' + r + '="",0,IF(K' + r + '<Config!$B$9,0,IF(K' + r + '>Config!$B$10,Config!$C$10,Config!$B$13))))',
      // M NPS (blank when the GL has no ratings)
      '=IF(' + blank + ',"",IFERROR(IF(INDEX(NPS!$G$2:$G$' + E + ',MATCH(TRIM($A' + r + '),ARRAYFORMULA(TRIM(NPS!$A$2:$A$' + E + ')),0))="","",' +
        'INDEX(NPS!$G$2:$G$' + E + ',MATCH(TRIM($A' + r + '),ARRAYFORMULA(TRIM(NPS!$A$2:$A$' + E + ')),0))),""))',
      // N NPS multiplier
      '=IF(' + blank + ',"",IF(M' + r + '="",Config!$B$13,IF(M' + r + '>Config!$B$11,Config!$C$11,IF(M' + r + '<Config!$B$12,Config!$C$12,Config!$B$13))))',
      // O Final incentive %
      '=IF(' + blank + ',"",IF(OR(E' + r + '=0,I' + r + '="No",L' + r + '=0),0,E' + r + '*J' + r + '*L' + r + '*N' + r + '))',
      // P Status
      '=IF(' + blank + ',"",IF(E' + r + '=0,"Hits below 50%",IF(I' + r + '="No","ARR below 85%",IF(L' + r + '=0,"Spend/Live below 60%","Eligible"))))'
    ]);
  }
  var last = FIRST_ROW + MAX_GL_ROWS - 1;
  sh.getRange(FIRST_ROW, 1, MAX_GL_ROWS, 16).setFormulas(rows);

  // number formats
  sh.getRange('B5:C' + last).setNumberFormat('0');
  sh.getRange('D5:E' + last).setNumberFormat('0.0%');
  sh.getRange('F5:G' + last).setNumberFormat('#,##0');
  sh.getRange('H5:H' + last).setNumberFormat('0.0%');
  sh.getRange('J5:J' + last).setNumberFormat('0.00"x"');
  sh.getRange('K5:K' + last).setNumberFormat('0.0');
  sh.getRange('L5:L' + last).setNumberFormat('0.00"x"');
  sh.getRange('M5:M' + last).setNumberFormat('0');
  sh.getRange('N5:N' + last).setNumberFormat('0.00"x"');
  sh.getRange('O5:O' + last).setNumberFormat('0.0%').setFontWeight('bold');
  sh.getRange('B5:O' + last).setHorizontalAlignment('center');

  // banding + borders
  sh.getRange('A5:P' + last).setFontFamily(THEME.font);
  sh.getRange('A1:P4').setFontFamily(THEME.font);
  sh.getRange('A4:P' + last).setBorder(true, true, true, true, true, true, '#DDE3EA', SpreadsheetApp.BorderStyle.SOLID);

  // column widths
  sh.setColumnWidth(1, 170);
  for (var c = 2; c <= 15; c++) sh.setColumnWidth(c, 105);
  sh.setColumnWidth(16, 160);

  // conditional formatting
  var rules = [];
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A5<>"",$P5="Eligible")')
    .setBackground(THEME.good).setRanges([sh.getRange('O5:P' + last)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A5<>"",$P5<>"Eligible")')
    .setBackground(THEME.bad).setRanges([sh.getRange('O5:P' + last)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$I5="No"')
    .setFontColor('#B3261E').setRanges([sh.getRange('I5:I' + last)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A5<>"",ISEVEN(ROW()))')
    .setBackground(THEME.band).setRanges([sh.getRange('A5:N' + last)]).build());
  sh.setConditionalFormatRules(rules);
}

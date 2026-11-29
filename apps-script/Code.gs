var SPREADSHEET_ID = '1HeuQr7P22N33fdPrRV3fyNtVnyb467S-mSYIERRJb7o';
var SHEET_NAME = '일일수확량';
var SHEET_HARVEST = SHEET_NAME;
var SHEET_FERT = '급액배액';
var FERT_HEADER = ['날짜', '동', '생육단계', '급액량(mL)', '급액EC', '급액pH', '배액량(mL)', '배액EC', '배액pH', '배액률(%)', 'EC편차', '진단요약', '비고'];
var FERT_HOUSES = ['1', '3', '6'];
var SHEET_MARKET = '공판장시세';
var MARKET_HEADER = ['연월', '대전오정_1~3등평균', '대전노은_1~3등평균', '오정_1등(특)', '오정_2등(상)', '오정_3등(보통)', '노은_1등(특)', '노은_2등(상)', '노은_3등(보통)', '비고'];

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    try {
      var action = e.parameter.action;
      var dateStr = e.parameter.date || getTodayStr_();
      var res;
      if (action === 'get') {
        res = getDayData(dateStr);
      } else if (action === 'save') {
        var boxes = e.parameter.boxes;
        if (boxes === undefined || boxes === '' || boxes === 'null') boxes = null;
        res = saveHouseBoxes(dateStr, e.parameter.house, boxes);
      } else if (action === 'note') {
        res = saveNote(dateStr, e.parameter.note || '');
      } else if (action === 'fert_get') {
        res = fertGetData(dateStr);
      } else if (action === 'fert_save') {
        res = fertSave(e.parameter);
      } else if (action === 'fert_clear') {
        res = fertClear(dateStr, e.parameter.house);
      } else if (action === 'env_get') {
        res = envGetData(dateStr);
      } else if (action === 'env_save') {
        res = envSave(e.parameter);
      } else if (action === 'env_clear') {
        res = envClear(dateStr, e.parameter.house);
      } else if (action === 'growth_get') {
        res = growthGetData(dateStr);
      } else if (action === 'growth_save') {
        res = growthSave(e.parameter);
      } else if (action === 'growth_clear') {
        res = growthClear(dateStr, e.parameter.house, e.parameter.kind);
      } else if (action === 'pest_list') {
        res = pestList(e.parameter.limit);
      } else if (action === 'pest_add') {
        res = pestAdd(e.parameter);
      } else if (action === 'pest_delete') {
        res = pestDelete(e.parameter.row);
      } else if (action === 'finance_month') {
        res = financeMonth(e.parameter.month || dateStr.slice(0, 7));
      } else if (action === 'finance_add') {
        res = financeAdd(e.parameter);
      } else if (action === 'finance_delete') {
        res = financeDelete(e.parameter.row);
      } else if (action === 'work_list') {
        res = workList(dateStr);
      } else if (action === 'work_add') {
        res = workAdd(e.parameter);
      } else if (action === 'work_toggle') {
        res = workToggle(e.parameter.row);
      } else if (action === 'work_delete') {
        res = workDelete(e.parameter.row);
      } else if (action === 'market') {
        res = marketData(e.parameter.year);
      } else if (action === 'chart') {
        res = chartGet(e.parameter.days, e.parameter.end);
      } else if (action === 'info') {
        res = appInfo();
      } else {
        throw new Error('Unknown action: ' + action);
      }
      return ContentService.createTextOutput(JSON.stringify({ ok: true, data: res }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('스마트팜 1~6동 수확량 입력')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function getTodayStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
}

function formatCellDate_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  return String(val).trim().slice(0, 10);
}

function parseDateLocal_(dateStr) {
  var parts = String(dateStr).split('-');
  return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
}

function addDaysStr_(dateStr, days) {
  var d = parseDateLocal_(dateStr);
  d.setDate(d.getDate() + Number(days || 0));
  return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
}

function getSpreadsheet_() {
  var ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    ss = null;
  }
  if (!ss) ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return ss;
}

function getSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_HARVEST);
  if (!sheet) throw new Error(SHEET_HARVEST + ' 시트를 찾을 수 없습니다.');
  return sheet;
}

function findOrCreateDateRow_(sheet, dateStr, createIfMissing) {
  var lastRow = Math.max(sheet.getLastRow(), 2);
  var colA = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var firstEmptyRow = null;

  for (var i = 0; i < colA.length; i++) {
    var cellStr = formatCellDate_(colA[i][0]);
    if (cellStr === dateStr) {
      return i + 2;
    }
    if (!cellStr && firstEmptyRow === null) {
      firstEmptyRow = i + 2;
    }
  }

  if (!createIfMissing) return null;

  var targetRow = firstEmptyRow !== null ? firstEmptyRow : (lastRow + 1);
  var dateCell = sheet.getRange(targetRow, 1);
  dateCell.setValue(parseDateLocal_(dateStr));
  dateCell.setNumberFormat('yyyy-mm-dd');
  return targetRow;
}

function getDayData(dateStr) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getSheet_();

  var row = findOrCreateDateRow_(sheet, dateStr, false);
  if (!row) {
    return {
      date: dateStr,
      row: null,
      houses: [null, null, null, null, null, null],
      total: 0,
      note: ''
    };
  }

  var vals = sheet.getRange(row, 2, 1, 8).getValues()[0];
  var houses = [];
  var total = 0;
  for (var i = 0; i < 6; i++) {
    var v = vals[i];
    if (v === '' || v === null || v === undefined) {
      houses.push(null);
    } else {
      var n = Number(v);
      houses.push(n);
      total += n;
    }
  }
  var note = vals[7] ? String(vals[7]) : '';
  return {
    date: dateStr,
    row: row,
    houses: houses,
    total: total,
    note: note
  };
}

function saveHouseBoxes(dateStr, houseNum, boxes) {
  if (!dateStr) dateStr = getTodayStr_();
  var h = Number(houseNum);
  if (h < 1 || h > 6) throw new Error('동 번호는 1~6 사이여야 합니다.');

  var sheet = getSheet_();
  var row = findOrCreateDateRow_(sheet, dateStr, true);
  var cell = sheet.getRange(row, h + 1);
  if (boxes === '' || boxes === null || boxes === undefined) {
    cell.clearContent();
  } else {
    cell.setValue(Number(boxes));
  }
  SpreadsheetApp.flush();
  return getDayData(dateStr);
}

function saveNote(dateStr, note) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getSheet_();
  var row = findOrCreateDateRow_(sheet, dateStr, true);
  sheet.getRange(row, 9).setValue(note || '');
  SpreadsheetApp.flush();
  return getDayData(dateStr);
}

/* ===================== 급액·배액 (fertigation) ===================== */

function getFertSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_FERT);
  var created = false;
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_FERT);
    created = true;
  }
  ensureFertHeader_(sheet, created);
  return sheet;
}

function ensureFertHeader_(sheet, created) {
  var headerRange = sheet.getRange(1, 1, 1, FERT_HEADER.length);
  var first = headerRange.getValues()[0];
  var current = first && first[0] !== undefined ? String(first[0]).trim() : '';
  if (current !== FERT_HEADER[0]) {
    headerRange.setValues([FERT_HEADER]);
    created = true;
  }
  if (created) {
    headerRange.setFontWeight('bold').setBackground('#e8f5e9').setHorizontalAlignment('center');
    headerRange.setFontSize(10);
    try {
      sheet.setFrozenRows(1);
    } catch (e2) {}
    try {
      sheet.setColumnWidth(1, 90);
      sheet.setColumnWidth(2, 45);
      sheet.setColumnWidth(3, 100);
      sheet.setColumnWidth(12, 260);
      sheet.setColumnWidth(13, 140);
    } catch (e3) {}
  }
}

function numOrNull_(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === 'string' && v.trim() === '') return null;
  var n = Number(String(v).replace(',', '.'));
  if (isNaN(n)) return null;
  return n;
}

function strOrEmpty_(v) {
  return (v === null || v === undefined) ? '' : String(v).trim();
}

function round1_(n) {
  return Math.round(Number(n) * 10) / 10;
}

function round2_(n) {
  return Math.round(Number(n) * 100) / 100;
}

function fertRowToObject_(rowNum, dateStr, house, vals) {
  return {
    date: dateStr,
    house: house,
    row: rowNum,
    stage: strOrEmpty_(vals[2]),
    supply_ml: numOrNull_(vals[3]),
    supply_ec: numOrNull_(vals[4]),
    supply_ph: numOrNull_(vals[5]),
    drain_ml: numOrNull_(vals[6]),
    drain_ec: numOrNull_(vals[7]),
    drain_ph: numOrNull_(vals[8]),
    drain_rate: numOrNull_(vals[9]),
    ec_diff: numOrNull_(vals[10]),
    advice: strOrEmpty_(vals[11]),
    note: strOrEmpty_(vals[12])
  };
}

function fertGetData(dateStr) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getFertSheet_();
  var houses = {};
  for (var k = 0; k < FERT_HOUSES.length; k++) houses[FERT_HOUSES[k]] = null;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var vals = sheet.getRange(2, 1, lastRow - 1, FERT_HEADER.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var r = vals[i];
      if (formatCellDate_(r[0]) !== dateStr) continue;
      var h = String(r[1]).replace(/[^0-9]/g, '');
      if (houses[h] === undefined) continue;
      houses[h] = fertRowToObject_(i + 2, dateStr, h, r);
    }
  }
  return { date: dateStr, houses: houses };
}

function fertFindRow_(sheet, dateStr, house) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var vals = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (formatCellDate_(vals[i][0]) !== dateStr) continue;
    var h = String(vals[i][1]).replace(/[^0-9]/g, '');
    if (h === String(house)) return i + 2;
  }
  return null;
}

function fertFindOrCreateRow_(sheet, dateStr, house) {
  var found = fertFindRow_(sheet, dateStr, house);
  if (found) return found;
  var targetRow = Math.max(sheet.getLastRow(), 1) + 1;
  var dateCell = sheet.getRange(targetRow, 1);
  dateCell.setValue(parseDateLocal_(dateStr));
  dateCell.setNumberFormat('yyyy-mm-dd');
  sheet.getRange(targetRow, 2).setValue(Number(house)).setNumberFormat('0');
  return targetRow;
}

function fertSave(p) {
  var dateStr = p.date || getTodayStr_();
  var house = String(p.house || '').replace(/[^0-9]/g, '');
  if (FERT_HOUSES.indexOf(house) < 0) throw new Error('동 번호는 1, 3, 6 중 하나여야 합니다.');

  var supplyMl = numOrNull_(p.supply_ml);
  var supplyEc = numOrNull_(p.supply_ec);
  var supplyPh = numOrNull_(p.supply_ph);
  var drainMl = numOrNull_(p.drain_ml);
  var drainEc = numOrNull_(p.drain_ec);
  var drainPh = numOrNull_(p.drain_ph);

  var drainRate = numOrNull_(p.drain_rate);
  if (drainRate === null && supplyMl !== null && drainMl !== null && supplyMl > 0) {
    drainRate = round1_(drainMl / supplyMl * 100);
  }
  var ecDiff = numOrNull_(p.ec_diff);
  if (ecDiff === null && supplyEc !== null && drainEc !== null) {
    ecDiff = round2_(drainEc - supplyEc);
  }

  var sheet = getFertSheet_();
  var row = fertFindOrCreateRow_(sheet, dateStr, house);

  var values = [[
    parseDateLocal_(dateStr),
    Number(house),
    strOrEmpty_(p.stage),
    supplyMl === null ? '' : supplyMl,
    supplyEc === null ? '' : supplyEc,
    supplyPh === null ? '' : supplyPh,
    drainMl === null ? '' : drainMl,
    drainEc === null ? '' : drainEc,
    drainPh === null ? '' : drainPh,
    drainRate === null ? '' : drainRate,
    ecDiff === null ? '' : ecDiff,
    strOrEmpty_(p.advice),
    strOrEmpty_(p.note)
  ]];

  var range = sheet.getRange(row, 1, 1, FERT_HEADER.length);
  range.setValues(values);
  sheet.getRange(row, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();
  return fertGetData(dateStr);
}

function fertClear(dateStr, houseNum) {
  if (!dateStr) dateStr = getTodayStr_();
  var house = String(houseNum || '').replace(/[^0-9]/g, '');
  if (FERT_HOUSES.indexOf(house) < 0) throw new Error('동 번호는 1, 3, 6 중 하나여야 합니다.');
  var sheet = getFertSheet_();
  var row = fertFindRow_(sheet, dateStr, house);
  if (row) {
    sheet.getRange(row, 1, 1, FERT_HEADER.length).clearContent();
  }
  SpreadsheetApp.flush();
  return fertGetData(dateStr);
}

/* ===== v3 신규 탭 ===== */
var SHEET_ENV = '환경난방';
var ENV_HEADER = ['날짜', '동', '주간온도', '야간온도', '주간습도', '야간습도', 'VPD(kPa)', 'CO2(ppm)', '일사량', '배지함수율(%)', '배지EC', '보일러(h)', '등유(L)', '진단요약', '비고'];
var ENV_WIDTHS = [90, 45, 75, 75, 75, 75, 80, 80, 70, 95, 70, 70, 70, 320, 150];

var SHEET_GROWTH = '생육조사';
/* 앞 11열(A~K)은 기존 순서·의미 그대로 두고, 표준 생육조사 항목을 L~Y열에 덧붙입니다. */
var GROWTH_HEADER = ['날짜', '동', '신장량(cm)', '엽수', '경경(mm)', '마디길이(cm)', '개화위치(cm)', '착과수', '초장(cm)', '진단요약', '비고',
  '구분', '생장점길이(cm)', '마디수', '엽장(cm)', '엽폭(cm)', '엽록소(SPAD)', '꽃(암1/수0)', '성숙과', '미성숙과', '비품·기형',
  '과장-직선(cm)', '과장-곡선(cm)', '과폭(cm)', '수확과중(g)'];
var GROWTH_WIDTHS = [90, 60, 85, 55, 75, 95, 90, 60, 70, 340, 150, 80, 95, 65, 70, 70, 85, 85, 65, 75, 70, 90, 95, 70, 85];

var SHEET_PEST = '방제이력';
var PEST_HEADER = ['날짜', '대상동', '병해충', '약제명', '작용기작', '희석배수', '살포량(L)', '수확제한일(일)', '출하가능일', '비고'];
var PEST_WIDTHS = [90, 70, 90, 130, 90, 80, 80, 110, 100, 220];

var SHEET_FIN = '출하손익';
var FIN_HEADER = ['날짜', '구분(출하/지출)', '항목·출하처', '특(박스)', '상(박스)', '보통(박스)', '평균단가', '금액(원)', '메모'];
var FIN_WIDTHS = [90, 105, 130, 70, 70, 70, 85, 105, 220];

var SHEET_WORK = '작업설비';
var WORK_HEADER = ['날짜', '구분(작업/점검)', '대상동', '내용', '인원', '시간(h)', '다음점검일', '완료여부', '비고'];
var WORK_WIDTHS = [90, 90, 70, 220, 55, 70, 105, 80, 180];

/* ===================== v3 공통 유틸 ===================== */

function getDataSheet_(name, header, widths) {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(name);
  var created = false;
  if (!sheet) {
    sheet = ss.insertSheet(name);
    created = true;
  }
  var headerRange = sheet.getRange(1, 1, 1, header.length);
  var first = headerRange.getValues()[0];
  var same = true;
  for (var h = 0; h < header.length; h++) {
    var cur = first[h] === undefined || first[h] === null ? '' : String(first[h]).trim();
    if (cur !== String(header[h])) { same = false; break; }
  }
  if (!same) {
    headerRange.setValues([header]);
    created = true;
  }
  if (created) {
    headerRange.setFontWeight('bold').setBackground('#e8f5e9').setHorizontalAlignment('center').setFontSize(10);
    try { sheet.setFrozenRows(1); } catch (e2) {}
    try {
      if (widths) {
        for (var i = 0; i < widths.length; i++) {
          if (widths[i]) sheet.setColumnWidth(i + 1, widths[i]);
        }
      }
    } catch (e3) {}
  }
  return sheet;
}

function readRows_(sheet, colCount) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
}

function normHouse_(v) {
  var s = strOrEmpty_(v).replace(/\s/g, '');
  if (!s) return '';
  var digits = s.replace(/[^0-9]/g, '');
  if (digits && s.replace(/[0-9]/g, '').match(/^(동|번동|호)?$/)) return digits;
  if (s === '전체' || s === '전' || s === 'all') return '전체';
  return s.replace(/동$/, '') || s;
}

function sameHouse_(a, b) {
  var x = normHouse_(a);
  var y = normHouse_(b);
  if (!x || !y) return false;
  return x === y;
}

function findRowByDateHouse_(sheet, dateStr, house, colCount) {
  var rows = readRows_(sheet, colCount);
  for (var i = 0; i < rows.length; i++) {
    if (formatCellDate_(rows[i][0]) !== dateStr) continue;
    if (sameHouse_(rows[i][1], house)) return i + 2;
  }
  return null;
}

function blankRow_(vals) {
  var blank = true;
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    if (v instanceof Date) return false;
    if (v !== '' && v !== null && v !== undefined) { blank = false; break; }
  }
  return blank;
}

function writeRow_(sheet, row, values, headerLen) {
  var out = [];
  for (var i = 0; i < headerLen; i++) {
    var v = values[i];
    out.push(v === undefined || v === null ? '' : v);
  }
  var range = sheet.getRange(row, 1, 1, headerLen);
  range.setValues([out]);
  sheet.getRange(row, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();
}

function appInfo() {
  var ss = getSpreadsheet_();
  var sheets = ss.getSheets();
  var list = [];
  for (var i = 0; i < sheets.length; i++) {
    list.push({ name: sheets[i].getName(), rows: sheets[i].getLastRow(), cols: sheets[i].getLastColumn() });
  }
  return {
    version: 'v6-api',
    serverTime: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
    spreadsheet: ss.getName(),
    sheets: list
  };
}

/* ===================== 1) 환경·난방 ===================== */

function envRowToObject_(rowNum, vals) {
  return {
    row: rowNum,
    date: formatCellDate_(vals[0]),
    house: normHouse_(vals[1]),
    day_temp: numOrNull_(vals[2]),
    night_temp: numOrNull_(vals[3]),
    day_hum: numOrNull_(vals[4]),
    night_hum: numOrNull_(vals[5]),
    vpd: numOrNull_(vals[6]),
    co2: numOrNull_(vals[7]),
    solar: numOrNull_(vals[8]),
    sub_wc: numOrNull_(vals[9]),
    sub_ec: numOrNull_(vals[10]),
    boiler_h: numOrNull_(vals[11]),
    kerosene_l: numOrNull_(vals[12]),
    advice: strOrEmpty_(vals[13]),
    note: strOrEmpty_(vals[14])
  };
}

function envGetData(dateStr) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getDataSheet_(SHEET_ENV, ENV_HEADER, ENV_WIDTHS);
  var rows = readRows_(sheet, ENV_HEADER.length);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    if (blankRow_(rows[i])) continue;
    if (formatCellDate_(rows[i][0]) !== dateStr) continue;
    out.push(envRowToObject_(i + 2, rows[i]));
  }
  return { date: dateStr, records: out };
}

function envSave(p) {
  var dateStr = p.date || getTodayStr_();
  var house = normHouse_(p.house);
  if (!house) throw new Error('동을 선택하세요.');
  var sheet = getDataSheet_(SHEET_ENV, ENV_HEADER, ENV_WIDTHS);

  var dayTemp = numOrNull_(p.day_temp);
  var nightTemp = numOrNull_(p.night_temp);
  var dayHum = numOrNull_(p.day_hum);
  var nightHum = numOrNull_(p.night_hum);
  var vpd = numOrNull_(p.vpd);
  if (vpd === null && dayTemp !== null && dayHum !== null) {
    var svp = 0.6108 * Math.exp(17.27 * dayTemp / (dayTemp + 237.3));
    vpd = round2_(svp * (1 - dayHum / 100));
  }
  var values = [
    parseDateLocal_(dateStr),
    Number(house) || house,
    dayTemp === null ? '' : round1_(dayTemp),
    nightTemp === null ? '' : round1_(nightTemp),
    dayHum === null ? '' : Math.round(dayHum),
    nightHum === null ? '' : Math.round(nightHum),
    vpd === null ? '' : round2_(vpd),
    numOrNull_(p.co2) === null ? '' : Math.round(numOrNull_(p.co2)),
    numOrNull_(p.solar) === null ? '' : round1_(numOrNull_(p.solar)),
    numOrNull_(p.sub_wc) === null ? '' : Math.round(numOrNull_(p.sub_wc)),
    numOrNull_(p.sub_ec) === null ? '' : round2_(numOrNull_(p.sub_ec)),
    numOrNull_(p.boiler_h) === null ? '' : round1_(numOrNull_(p.boiler_h)),
    numOrNull_(p.kerosene_l) === null ? '' : round1_(numOrNull_(p.kerosene_l)),
    strOrEmpty_(p.advice),
    strOrEmpty_(p.note)
  ];

  var row = findRowByDateHouse_(sheet, dateStr, house, ENV_HEADER.length);
  if (!row) row = Math.max(sheet.getLastRow(), 1) + 1;
  writeRow_(sheet, row, values, ENV_HEADER.length);
  return envGetData(dateStr);
}

function envClear(dateStr, houseNum) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getDataSheet_(SHEET_ENV, ENV_HEADER, ENV_WIDTHS);
  var row = findRowByDateHouse_(sheet, dateStr, houseNum, ENV_HEADER.length);
  if (row) sheet.getRange(row, 1, 1, ENV_HEADER.length).clearContent();
  SpreadsheetApp.flush();
  return envGetData(dateStr);
}

/* ===================== 2) 생육조사 ===================== */

/* 구분: 본주 / 아들주(측지). 비어 있으면 본주로 본다(기존 행 호환). */
function normGrowthKind_(v) {
  var s = strOrEmpty_(v).replace(/\s/g, '');
  if (s.indexOf('아들') >= 0 || s === '측지' || s === '아들가지' || s === 'side') return '아들주';
  return '본주';
}

function growthNumCell_(v, digits) {
  var n = numOrNull_(v);
  if (n === null) return '';
  if (digits === 2) return round2_(n);
  if (digits === 0) return Math.round(n);
  return round1_(n);
}

function growthRowToObject_(rowNum, vals) {
  return {
    row: rowNum,
    date: formatCellDate_(vals[0]),
    house: normHouse_(vals[1]),
    stem: numOrNull_(vals[2]),
    leaves: numOrNull_(vals[3]),
    stem_dia: numOrNull_(vals[4]),
    internode: numOrNull_(vals[5]),
    flower_pos: numOrNull_(vals[6]),
    fruit_set: numOrNull_(vals[7]),
    plant_h: numOrNull_(vals[8]),
    advice: strOrEmpty_(vals[9]),
    note: strOrEmpty_(vals[10]),
    kind: normGrowthKind_(vals[11]),
    tip_len: numOrNull_(vals[12]),
    node_cnt: numOrNull_(vals[13]),
    leaf_len: numOrNull_(vals[14]),
    leaf_w: numOrNull_(vals[15]),
    spad: numOrNull_(vals[16]),
    flower_sex: numOrNull_(vals[17]),
    ripe_cnt: numOrNull_(vals[18]),
    unripe_cnt: numOrNull_(vals[19]),
    cull_cnt: numOrNull_(vals[20]),
    fruit_len: numOrNull_(vals[21]),
    fruit_curve: numOrNull_(vals[22]),
    fruit_width: numOrNull_(vals[23]),
    fruit_wt: numOrNull_(vals[24])
  };
}

function findGrowthRow_(sheet, dateStr, house, kind) {
  var rows = readRows_(sheet, GROWTH_HEADER.length);
  for (var i = 0; i < rows.length; i++) {
    if (formatCellDate_(rows[i][0]) !== dateStr) continue;
    if (!sameHouse_(rows[i][1], house)) continue;
    if (normGrowthKind_(rows[i][11]) !== normGrowthKind_(kind)) continue;
    return i + 2;
  }
  return null;
}

function growthGetData(dateStr) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getDataSheet_(SHEET_GROWTH, GROWTH_HEADER, GROWTH_WIDTHS);
  var rows = readRows_(sheet, GROWTH_HEADER.length);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    if (blankRow_(rows[i])) continue;
    if (formatCellDate_(rows[i][0]) !== dateStr) continue;
    out.push(growthRowToObject_(i + 2, rows[i]));
  }
  return { date: dateStr, records: out };
}

function growthSave(p) {
  var dateStr = p.date || getTodayStr_();
  var house = normHouse_(p.house) || '전체';
  var kind = normGrowthKind_(p.kind);
  var sheet = getDataSheet_(SHEET_GROWTH, GROWTH_HEADER, GROWTH_WIDTHS);

  var values = [
    parseDateLocal_(dateStr),
    Number(house) ? Number(house) : house,
    growthNumCell_(p.stem, 1),
    growthNumCell_(p.leaves, 1),
    growthNumCell_(p.stem_dia, 2),
    growthNumCell_(p.internode, 1),
    growthNumCell_(p.flower_pos, 1),
    growthNumCell_(p.fruit_set, 1),
    growthNumCell_(p.plant_h, 1),
    strOrEmpty_(p.advice),
    strOrEmpty_(p.note),
    kind,
    growthNumCell_(p.tip_len, 1),
    growthNumCell_(p.node_cnt, 0),
    growthNumCell_(p.leaf_len, 1),
    growthNumCell_(p.leaf_w, 1),
    growthNumCell_(p.spad, 1),
    growthNumCell_(p.flower_sex, 0),
    growthNumCell_(p.ripe_cnt, 0),
    growthNumCell_(p.unripe_cnt, 0),
    growthNumCell_(p.cull_cnt, 0),
    growthNumCell_(p.fruit_len, 1),
    growthNumCell_(p.fruit_curve, 1),
    growthNumCell_(p.fruit_width, 2),
    growthNumCell_(p.fruit_wt, 0)
  ];

  var row = findGrowthRow_(sheet, dateStr, house, kind);
  if (!row) row = Math.max(sheet.getLastRow(), 1) + 1;
  writeRow_(sheet, row, values, GROWTH_HEADER.length);
  return growthGetData(dateStr);
}

function growthClear(dateStr, houseNum, kind) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getDataSheet_(SHEET_GROWTH, GROWTH_HEADER, GROWTH_WIDTHS);
  var row = findGrowthRow_(sheet, dateStr, houseNum, kind);
  if (row) sheet.getRange(row, 1, 1, GROWTH_HEADER.length).clearContent();
  SpreadsheetApp.flush();
  return growthGetData(dateStr);
}

/* ===================== 3) 병해충·방제 ===================== */

var PEST_HOUSES = ['전체', '1', '2', '3', '4', '5', '6'];

function pestRowToObject_(rowNum, vals) {
  return {
    row: rowNum,
    date: formatCellDate_(vals[0]),
    target: strOrEmpty_(vals[1]),
    pest: strOrEmpty_(vals[2]),
    chemical: strOrEmpty_(vals[3]),
    moi: strOrEmpty_(vals[4]),
    dilution: numOrNull_(vals[5]),
    volume: numOrNull_(vals[6]),
    phi: numOrNull_(vals[7]),
    harvest_date: formatCellDate_(vals[8]),
    note: strOrEmpty_(vals[9])
  };
}

function pestAllRows_(sheet) {
  var rows = readRows_(sheet, PEST_HEADER.length);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    if (blankRow_(rows[i])) continue;
    out.push(pestRowToObject_(i + 2, rows[i]));
  }
  return out;
}

function pestList(limit) {
  var n = Number(limit || 30);
  if (isNaN(n) || n <= 0) n = 30;
  var sheet = getDataSheet_(SHEET_PEST, PEST_HEADER, PEST_WIDTHS);
  var all = pestAllRows_(sheet);
  all.sort(function (a, b) {
    if (a.date === b.date) return b.row - a.row;
    return a.date < b.date ? 1 : -1;
  });
  var list = all.slice(0, n);
  return {
    today: getTodayStr_(),
    count: list.length,
    total: all.length,
    records: list
  };
}

function pestAdd(p) {
  var dateStr = p.date || getTodayStr_();
  var pestName = strOrEmpty_(p.pest);
  if (!pestName) throw new Error('병해충을 선택하세요.');
  var sheet = getDataSheet_(SHEET_PEST, PEST_HEADER, PEST_WIDTHS);

  var phi = numOrNull_(p.phi);
  var harvestDate = strOrEmpty_(p.harvest_date);
  if (!harvestDate && phi !== null) harvestDate = addDaysStr_(dateStr, phi);

  var values = [
    parseDateLocal_(dateStr),
    strOrEmpty_(p.target) || '전체',
    pestName,
    strOrEmpty_(p.chemical),
    strOrEmpty_(p.moi),
    numOrNull_(p.dilution) === null ? '' : numOrNull_(p.dilution),
    numOrNull_(p.volume) === null ? '' : round1_(numOrNull_(p.volume)),
    phi === null ? '' : phi,
    harvestDate ? parseDateLocal_(harvestDate) : '',
    strOrEmpty_(p.note)
  ];

  var row = Math.max(sheet.getLastRow(), 1) + 1;
  writeRow_(sheet, row, values, PEST_HEADER.length);
  try { sheet.getRange(row, 9).setNumberFormat('yyyy-mm-dd'); } catch (e) {}
  return pestList(30);
}

function pestDelete(rowNum) {
  var row = Number(rowNum);
  var sheet = getDataSheet_(SHEET_PEST, PEST_HEADER, PEST_WIDTHS);
  if (row >= 2 && row <= sheet.getLastRow()) {
    sheet.getRange(row, 1, 1, PEST_HEADER.length).clearContent();
  }
  SpreadsheetApp.flush();
  return pestList(30);
}

/* ===================== 4) 출하·손익 ===================== */

function finRowToObject_(rowNum, vals) {
  return {
    row: rowNum,
    date: formatCellDate_(vals[0]),
    kind: strOrEmpty_(vals[1]),
    item: strOrEmpty_(vals[2]),
    box_special: numOrNull_(vals[3]),
    box_high: numOrNull_(vals[4]),
    box_normal: numOrNull_(vals[5]),
    unit_price: numOrNull_(vals[6]),
    amount: numOrNull_(vals[7]),
    memo: strOrEmpty_(vals[8])
  };
}

function financeMonth(month) {
  var m = strOrEmpty_(month).slice(0, 7);
  if (!/^\d{4}-\d{2}$/.test(m)) m = getTodayStr_().slice(0, 7);
  var sheet = getDataSheet_(SHEET_FIN, FIN_HEADER, FIN_WIDTHS);
  var rows = readRows_(sheet, FIN_HEADER.length);
  var records = [];
  var revenue = 0;
  var expense = 0;
  for (var i = 0; i < rows.length; i++) {
    if (blankRow_(rows[i])) continue;
    var d = formatCellDate_(rows[i][0]);
    if (d.slice(0, 7) !== m) continue;
    var rec = finRowToObject_(i + 2, rows[i]);
    var amt = rec.amount === null ? 0 : rec.amount;
    if (rec.kind.indexOf('지출') >= 0) expense += amt;
    else revenue += amt;
    records.push(rec);
  }
  records.sort(function (a, b) {
    if (a.date === b.date) return b.row - a.row;
    return a.date < b.date ? 1 : -1;
  });
  return {
    month: m,
    records: records,
    totals: {
      revenue: Math.round(revenue),
      expense: Math.round(expense),
      net: Math.round(revenue - expense)
    }
  };
}

function financeAdd(p) {
  var dateStr = p.date || getTodayStr_();
  var kind = strOrEmpty_(p.kind);
  if (kind.indexOf('지출') >= 0) kind = '지출';
  else kind = '출하';
  var item = strOrEmpty_(p.item);
  if (!item) throw new Error('항목 또는 출하처를 입력하세요.');

  var special = numOrNull_(p.box_special);
  var high = numOrNull_(p.box_high);
  var normal = numOrNull_(p.box_normal);
  var totalBoxes = (special || 0) + (high || 0) + (normal || 0);
  var unitPrice = numOrNull_(p.unit_price);
  var amount = numOrNull_(p.amount);
  if (amount === null && unitPrice !== null && totalBoxes > 0) {
    amount = Math.round(unitPrice * totalBoxes);
  }
  if (amount === null) amount = 0;

  var sheet = getDataSheet_(SHEET_FIN, FIN_HEADER, FIN_WIDTHS);
  var values = [
    parseDateLocal_(dateStr),
    kind,
    item,
    kind === '출하' && special !== null ? special : '',
    kind === '출하' && high !== null ? high : '',
    kind === '출하' && normal !== null ? normal : '',
    kind === '출하' && unitPrice !== null ? Math.round(unitPrice) : '',
    Math.round(amount),
    strOrEmpty_(p.memo)
  ];
  var row = Math.max(sheet.getLastRow(), 1) + 1;
  writeRow_(sheet, row, values, FIN_HEADER.length);
  return financeMonth(dateStr.slice(0, 7));
}

function financeDelete(rowNum) {
  var row = Number(rowNum);
  var sheet = getDataSheet_(SHEET_FIN, FIN_HEADER, FIN_WIDTHS);
  var month = getTodayStr_().slice(0, 7);
  if (row >= 2 && row <= sheet.getLastRow()) {
    var d = formatCellDate_(sheet.getRange(row, 1).getValue());
    if (d) month = d.slice(0, 7);
    sheet.getRange(row, 1, 1, FIN_HEADER.length).clearContent();
  }
  SpreadsheetApp.flush();
  return financeMonth(month);
}

/* ===================== 5) 작업·설비 ===================== */

function workRowToObject_(rowNum, vals) {
  return {
    row: rowNum,
    date: formatCellDate_(vals[0]),
    kind: strOrEmpty_(vals[1]),
    target: strOrEmpty_(vals[2]),
    content: strOrEmpty_(vals[3]),
    people: numOrNull_(vals[4]),
    hours: numOrNull_(vals[5]),
    next_date: formatCellDate_(vals[6]),
    done: strOrEmpty_(vals[7]),
    note: strOrEmpty_(vals[8])
  };
}

function workAllRows_(sheet) {
  var rows = readRows_(sheet, WORK_HEADER.length);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    if (blankRow_(rows[i])) continue;
    out.push(workRowToObject_(i + 2, rows[i]));
  }
  return out;
}

function workList(dateStr) {
  if (!dateStr) dateStr = getTodayStr_();
  var sheet = getDataSheet_(SHEET_WORK, WORK_HEADER, WORK_WIDTHS);
  var all = workAllRows_(sheet);
  var tasks = [];
  var checks = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (r.kind.indexOf('점검') >= 0) checks.push(r);
    if (r.date === dateStr && r.kind.indexOf('작업') >= 0) tasks.push(r);
  }
  checks.sort(function (a, b) {
    if (a.date === b.date) return b.row - a.row;
    return a.date < b.date ? 1 : -1;
  });
  return {
    date: dateStr,
    today: getTodayStr_(),
    tasks: tasks,
    checks: checks.slice(0, 20)
  };
}

function workAdd(p) {
  var dateStr = p.date || getTodayStr_();
  var kind = strOrEmpty_(p.kind);
  if (kind.indexOf('점검') >= 0) kind = '점검';
  else kind = '작업';
  var content = strOrEmpty_(p.content);
  if (!content) throw new Error('내용을 입력하세요.');

  var nextDate = strOrEmpty_(p.next_date);
  var sheet = getDataSheet_(SHEET_WORK, WORK_HEADER, WORK_WIDTHS);
  var values = [
    parseDateLocal_(dateStr),
    kind,
    strOrEmpty_(p.target) || (kind === '점검' ? '-' : '전체'),
    content,
    numOrNull_(p.people) === null ? '' : numOrNull_(p.people),
    numOrNull_(p.hours) === null ? '' : round1_(numOrNull_(p.hours)),
    nextDate ? parseDateLocal_(nextDate) : '',
    strOrEmpty_(p.done) || (kind === '작업' ? '완료' : '미완료'),
    strOrEmpty_(p.note)
  ];
  var row = Math.max(sheet.getLastRow(), 1) + 1;
  writeRow_(sheet, row, values, WORK_HEADER.length);
  try { sheet.getRange(row, 7).setNumberFormat('yyyy-mm-dd'); } catch (e) {}
  return workList(dateStr);
}

function workToggle(rowNum) {
  var row = Number(rowNum);
  var sheet = getDataSheet_(SHEET_WORK, WORK_HEADER, WORK_WIDTHS);
  var dateStr = getTodayStr_();
  if (row >= 2 && row <= sheet.getLastRow()) {
    var d = formatCellDate_(sheet.getRange(row, 1).getValue());
    if (d) dateStr = d;
    var cell = sheet.getRange(row, 8);
    var cur = strOrEmpty_(cell.getValue());
    cell.setValue(cur.indexOf('완료') >= 0 && cur.indexOf('미완료') !== 0 ? '미완료' : '완료');
  }
  SpreadsheetApp.flush();
  return workList(dateStr);
}

function workDelete(rowNum) {
  var row = Number(rowNum);
  var sheet = getDataSheet_(SHEET_WORK, WORK_HEADER, WORK_WIDTHS);
  var dateStr = getTodayStr_();
  if (row >= 2 && row <= sheet.getLastRow()) {
    var d = formatCellDate_(sheet.getRange(row, 1).getValue());
    if (d) dateStr = d;
    sheet.getRange(row, 1, 1, WORK_HEADER.length).clearContent();
  }
  SpreadsheetApp.flush();
  return workList(dateStr);
}

/* ===================== v5: 차트용 기간 조회 ===================== */
function chartGet(daysParam, endParam) {
  var days = Number(daysParam || 14);
  if (!isFinite(days) || days < 1) days = 14;
  if (days > 90) days = 90;

  var ss = getSpreadsheet_();
  var maxDate = '';

  function noteMax_(d) { if (d && d > maxDate) maxDate = d; }

  /* 1) 수확량 (동별 개수) */
  var harvest = [];
  var hSheet = ss.getSheetByName(SHEET_HARVEST);
  if (hSheet) {
    var hr = readRows_(hSheet, 9);
    for (var i = 0; i < hr.length; i++) {
      if (blankRow_(hr[i])) continue;
      var hd = formatCellDate_(hr[i][0]);
      if (!hd) continue;
      var houses = [];
      var total = 0;
      for (var h = 0; h < 6; h++) {
        var hv = numOrNull_(hr[i][1 + h]);
        if (hv === null) hv = 0;
        houses.push(hv);
        total += hv;
      }
      if (total <= 0) continue;
      harvest.push({ date: hd, houses: houses, total: total });
      noteMax_(hd);
    }
  }

  /* 2) 급액·배액 (1·3·6동) */
  var fert = [];
  var fSheet = ss.getSheetByName(SHEET_FERT);
  if (fSheet) {
    var fr = readRows_(fSheet, FERT_HEADER.length);
    for (var j = 0; j < fr.length; j++) {
      if (blankRow_(fr[j])) continue;
      var fd = formatCellDate_(fr[j][0]);
      if (!fd) continue;
      var supplyMl = numOrNull_(fr[j][3]);
      var drainMl = numOrNull_(fr[j][6]);
      if (supplyMl === null && drainMl === null) continue;
      var rate = numOrNull_(fr[j][9]);
      if (rate === null && supplyMl && drainMl !== null) rate = round1_(drainMl / supplyMl * 100);
      fert.push({
        date: fd,
        house: normHouse_(fr[j][1]),
        supply_ml: supplyMl,
        drain_ml: drainMl,
        supply_ec: numOrNull_(fr[j][4]),
        drain_ec: numOrNull_(fr[j][7]),
        drain_rate: rate,
        ec_diff: numOrNull_(fr[j][10])
      });
      noteMax_(fd);
    }
  }

  /* 3) 환경·난방 */
  var env = [];
  var eSheet = ss.getSheetByName(SHEET_ENV);
  if (eSheet) {
    var er = readRows_(eSheet, ENV_HEADER.length);
    for (var k = 0; k < er.length; k++) {
      if (blankRow_(er[k])) continue;
      var ed = formatCellDate_(er[k][0]);
      if (!ed) continue;
      if (numOrNull_(er[k][2]) === null && numOrNull_(er[k][3]) === null && numOrNull_(er[k][12]) === null) continue;
      env.push({
        date: ed,
        house: normHouse_(er[k][1]),
        day_temp: numOrNull_(er[k][2]),
        night_temp: numOrNull_(er[k][3]),
        day_hum: numOrNull_(er[k][4]),
        night_hum: numOrNull_(er[k][5]),
        vpd: numOrNull_(er[k][6]),
        co2: numOrNull_(er[k][7]),
        solar: numOrNull_(er[k][8]),
        boiler_h: numOrNull_(er[k][11]),
        kerosene_l: numOrNull_(er[k][12])
      });
      noteMax_(ed);
    }
  }

  /* 4) 생육조사 */
  var growth = [];
  var gSheet = ss.getSheetByName(SHEET_GROWTH);
  if (gSheet) {
    var gr = readRows_(gSheet, GROWTH_HEADER.length);
    for (var m = 0; m < gr.length; m++) {
      if (blankRow_(gr[m])) continue;
      var gd = formatCellDate_(gr[m][0]);
      if (!gd) continue;
      if (numOrNull_(gr[m][2]) === null && numOrNull_(gr[m][5]) === null) continue;
      growth.push({
        date: gd,
        house: normHouse_(gr[m][1]),
        stem: numOrNull_(gr[m][2]),
        leaves: numOrNull_(gr[m][3]),
        stem_dia: numOrNull_(gr[m][4]),
        internode: numOrNull_(gr[m][5]),
        plant_h: numOrNull_(gr[m][8])
      });
      noteMax_(gd);
    }
  }

  /* 5) 출하·손익 (날짜별 집계) */
  var fin = [];
  var nSheet = ss.getSheetByName(SHEET_FIN);
  if (nSheet) {
    var nr = readRows_(nSheet, FIN_HEADER.length);
    var map = {};
    var order = [];
    for (var p = 0; p < nr.length; p++) {
      if (blankRow_(nr[p])) continue;
      var nd = formatCellDate_(nr[p][0]);
      if (!nd) continue;
      var amt = numOrNull_(nr[p][7]);
      if (amt === null) amt = 0;
      var kind = strOrEmpty_(nr[p][1]);
      var boxSum = (numOrNull_(nr[p][3]) || 0) + (numOrNull_(nr[p][4]) || 0) + (numOrNull_(nr[p][5]) || 0);
      if (!map[nd]) {
        map[nd] = { date: nd, revenue: 0, expense: 0, boxes: 0, priceAmount: 0, priceBoxes: 0 };
        order.push(nd);
      }
      var rec = map[nd];
      if (kind.indexOf('지출') >= 0) {
        rec.expense += amt;
      } else {
        rec.revenue += amt;
        rec.boxes += boxSum;
        var up = numOrNull_(nr[p][6]);
        if (up !== null && boxSum > 0) {
          rec.priceAmount += amt;
          rec.priceBoxes += boxSum;
        }
      }
      noteMax_(nd);
    }
    for (var q = 0; q < order.length; q++) {
      var r = map[order[q]];
      fin.push({
        date: r.date,
        revenue: Math.round(r.revenue),
        expense: Math.round(r.expense),
        net: Math.round(r.revenue - r.expense),
        boxes: r.boxes,
        unit_price: r.priceBoxes > 0 ? Math.round(r.priceAmount / r.priceBoxes) : null
      });
    }
  }

  /* 기간 결정: 요청 end 없으면 데이터가 있는 마지막 날, 오늘을 넘지 않게 */
  var today = getTodayStr_();
  var to = strOrEmpty_(endParam);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(to)) to = maxDate || today;
  if (to > today) to = today;
  var from = addDaysStr_(to, -(days - 1));

  function inRange_(d) { return d >= from && d <= to; }
  function byDate_(a, b) { return a.date < b.date ? -1 : (a.date > b.date ? 1 : 0); }

  harvest = harvest.filter(function (x) { return inRange_(x.date); }).sort(byDate_);
  fert = fert.filter(function (x) { return inRange_(x.date); }).sort(function (a, b) {
    if (a.date !== b.date) return byDate_(a, b);
    return String(a.house) < String(b.house) ? -1 : 1;
  });
  env = env.filter(function (x) { return inRange_(x.date); }).sort(byDate_);
  growth = growth.filter(function (x) { return inRange_(x.date); }).sort(byDate_);
  fin = fin.filter(function (x) { return inRange_(x.date); }).sort(byDate_);

  return {
    from: from,
    to: to,
    days: days,
    counts: {
      harvest: harvest.length,
      fert: fert.length,
      env: env.length,
      growth: growth.length,
      finance: fin.length
    },
    harvest: harvest,
    fert: fert,
    env: env,
    growth: growth,
    finance: fin,
    marketMonthly: marketMonths_()
  };
}

/* ===================== 🏛️ 공판장 시세 (월별) ===================== */

function formatYm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM');
  var s = strOrEmpty_(v);
  if (!s) return '';
  var m = s.match(/(\d{4})\s*[-.년\/]?\s*(\d{1,2})/);
  if (!m) return '';
  var mm = Number(m[2]);
  if (!mm || mm < 1 || mm > 12) return '';
  return m[1] + '-' + (mm < 10 ? '0' + mm : String(mm));
}

function marketMonths_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_MARKET);
  var out = [];
  if (!sheet || sheet.getLastRow() < 2) return out;
  var rows = readRows_(sheet, MARKET_HEADER.length);
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (blankRow_(r)) continue;
    var ym = formatYm_(r[0]);
    if (!ym) continue;
    out.push({
      ym: ym,
      oj_all: numOrNull_(r[1]),
      ne_all: numOrNull_(r[2]),
      oj_g1: numOrNull_(r[3]),
      oj_g2: numOrNull_(r[4]),
      oj_g3: numOrNull_(r[5]),
      ne_g1: numOrNull_(r[6]),
      ne_g2: numOrNull_(r[7]),
      ne_g3: numOrNull_(r[8]),
      note: strOrEmpty_(r[9])
    });
  }
  out.sort(function (a, b) { return a.ym < b.ym ? -1 : (a.ym > b.ym ? 1 : 0); });
  return out;
}

function marketData(yearParam) {
  var all = marketMonths_();
  var year = strOrEmpty_(yearParam);
  var months = all;
  if (year && year !== 'all') months = all.filter(function (m) { return m.ym.slice(0, 4) === year; });
  var years = [];
  for (var i = 0; i < all.length; i++) {
    var y = all[i].ym.slice(0, 4);
    if (years.indexOf(y) < 0) years.push(y);
  }
  years.sort();
  return {
    year: year || 'all',
    years: years,
    from: months.length ? months[0].ym : '',
    to: months.length ? months[months.length - 1].ym : '',
    count: months.length,
    total: all.length,
    months: months
  };
}

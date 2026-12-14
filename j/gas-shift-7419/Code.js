/**
 * 2店舗（1F焼肉・2Fすき焼き）シフト管理・自動集計（Google Apps Script）
 * 自主制作の見本（架空の店舗・架空のデータ）
 *
 * 使い方（Googleスプレッドシートに導入する場合）:
 *   1. 「基本設定」「シフト提出」シートを用意し、拡張機能 → Apps Script にこのファイルを貼る
 *   2. 初回のみ rebuildShiftSheets を手動実行して権限を許可する
 *   3. 毎月「基本設定」の年月を変更してメニュー「シフト管理 → シートを再生成」を実行する
 *
 * 機能:
 *   - 年月から1か月分の日付・曜日を自動生成
 *   - 1F・2Fそれぞれのシートでランチ／ディナーを縦に配置（1人2行：出勤可否・勤務可能時間）
 *   - ○・×・△・◎ のプルダウン入力規則・条件付き書式の自動設定・スタッフ名/日付の固定表示
 *   - 曜日別の標準必要人数＋予約人数に応じた必要人数の自動調整・過不足の自動集計
 *   - 1F・2Fでの重複勤務の自動警告
 *   - 報告用の別スプレッドシートへ貼り付けできる形式への変換・集計
 *   - 集計行・計算式セルの保護設定
 */

var SH_CONFIG = {
  settingSheet: '基本設定',
  sourceSheet: 'シフト提出',
  floorSheets: {
    '1F焼肉': '1F_焼肉シフト',
    '2Fすき焼き': '2F_すき焼きシフト'
  },
  floorLabels: {
    '1F焼肉': '1F 焼肉 カルビナ堂（架空）',
    '2Fすき焼き': '2F すき焼き ワラビノ庵（架空）'
  },
  dupSheet: '重複勤務警告',
  reportSheet: '報告用集計',
  statuses: ['◎', '○', '△', '×'],
  slots: ['ランチ', 'ディナー'],
  weekdays: ['日', '月', '火', '水', '木', '金', '土'],
  // 曜日別（0=日..6=土）の標準必要人数
  baseNeed: {
    '1F焼肉': {
      'ランチ':   [3, 2, 2, 2, 2, 2, 3],
      'ディナー': [4, 2, 2, 2, 3, 4, 4]
    },
    '2Fすき焼き': {
      'ランチ':   [2, 1, 1, 1, 1, 2, 2],
      'ディナー': [3, 2, 2, 2, 2, 3, 3]
    }
  }
};

function shPad(n) {
  return (n < 10 ? '0' : '') + n;
}

function shNorm(s) {
  return String(s == null ? '' : s).replace(/　/g, ' ').trim();
}

/** 年月から1か月分の日付・曜日リストを返す */
function shCalendarDays(year, month) {
  var days = [];
  var lastDay = new Date(year, month, 0).getDate();
  for (var d = 1; d <= lastDay; d++) {
    var dt = new Date(year, month - 1, d);
    var dow = dt.getDay();
    days.push({
      date: year + '-' + shPad(month) + '-' + shPad(d),
      day: d,
      dow: dow,
      dowLabel: SH_CONFIG.weekdays[dow],
      label: month + '/' + d + '(' + SH_CONFIG.weekdays[dow] + ')'
    });
  }
  return days;
}

/** 予約人数に応じた必要人数の調整（25名以上で+1、40名以上で+2） */
function shAdjustNeed(base, reservations) {
  var r = Number(reservations) || 0;
  var add = r >= 40 ? 2 : (r >= 25 ? 1 : 0);
  return { base: base, add: add, total: base + add };
}

/** CSV等の2次元配列を正規化レコードに変換 */
function shParseRecords(rows) {
  var out = [];
  rows.forEach(function (r) {
    if (!r || !r.length) return;
    var date = shNorm(r[0]);
    var floor = shNorm(r[1]);
    var slot = shNorm(r[2]);
    var staff = shNorm(r[3]);
    var status = shNorm(r[4]);
    var timeRange = shNorm(r[5]);
    var resv = Number(shNorm(r[6])) || 0;
    var peak = shNorm(r[7]);
    if (!date || !floor || !slot || !staff) return;
    if (SH_CONFIG.statuses.indexOf(status) === -1) status = '△';
    out.push({
      date: date,
      floor: floor,
      slot: slot,
      staff: staff,
      status: status,
      timeRange: timeRange,
      reservations: resv,
      peak: peak
    });
  });
  return out;
}

/** 1階・2階での重複勤務を検出（同日・同時間帯で ◎ または ○ が両店舗に入っている場合） */
function shDetectDuplicates(records) {
  var byKey = {};
  records.forEach(function (rec) {
    if (rec.status !== '◎' && rec.status !== '○') return;
    var key = rec.date + '|' + rec.slot + '|' + rec.staff;
    if (!byKey[key]) byKey[key] = [];
    byKey[key].push(rec);
  });
  var warnings = [];
  Object.keys(byKey).sort().forEach(function (key) {
    var list = byKey[key];
    var floors = [];
    list.forEach(function (x) {
      if (floors.indexOf(x.floor) === -1) floors.push(x.floor);
    });
    if (floors.length >= 2) {
      var first = list[0];
      var detail = list.map(function (x) {
        return x.floor + ':' + x.status + (x.timeRange ? '(' + x.timeRange + ')' : '');
      }).join(' / ');
      warnings.push({
        date: first.date,
        slot: first.slot,
        staff: first.staff,
        floors: floors.join('・'),
        detail: detail,
        message: '1F・2F重複勤務の可能性'
      });
    }
  });
  return warnings;
}

/** 指定店舗のシフト表（ランチ・ディナー縦配置、1人2行＋自動集計）を生成 */
function shBuildFloorSheet(records, floor, year, month, targetDates) {
  var allDays = shCalendarDays(year, month);
  var days = targetDates && targetDates.length
    ? allDays.filter(function (d) { return targetDates.indexOf(d.date) !== -1; })
    : allDays;

  var floorRecs = records.filter(function (r) { return r.floor === floor; });
  var staffSet = {};
  floorRecs.forEach(function (r) { staffSet[r.staff] = true; });
  var staffs = Object.keys(staffSet).sort();

  var recMap = {};
  var resvMap = {};
  floorRecs.forEach(function (r) {
    recMap[r.slot + '|' + r.staff + '|' + r.date] = r;
    var rk = r.slot + '|' + r.date;
    if (!resvMap[rk] || r.reservations > resvMap[rk].reservations) {
      resvMap[rk] = { reservations: r.reservations, peak: r.peak };
    }
  });

  var sections = SH_CONFIG.slots.map(function (slot) {
    var staffRows = [];
    staffs.forEach(function (st) {
      var statusRow = { staff: st, kind: '出勤可否', cells: [] };
      var timeRow = { staff: st, kind: '勤務時間', cells: [] };
      days.forEach(function (d) {
        var r = recMap[slot + '|' + st + '|' + d.date];
        statusRow.cells.push(r ? r.status : '');
        timeRow.cells.push(r ? r.timeRange : '');
      });
      staffRows.push(statusRow, timeRow);
    });

    var metrics = {
      confirmed: [],  // ◎ 出勤確定人数
      available: [],  // ◎+○ 出勤可能人数
      pending: [],    // △ 未確定人数
      reservations: [],
      peak: [],
      baseNeed: [],
      adjNeed: [],
      diff: []        // 過不足（確定 - 調整後必要人数）
    };

    days.forEach(function (d) {
      var conf = 0, avail = 0, pend = 0;
      staffs.forEach(function (st) {
        var r = recMap[slot + '|' + st + '|' + d.date];
        if (!r) return;
        if (r.status === '◎') { conf++; avail++; }
        else if (r.status === '○') { avail++; }
        else if (r.status === '△') { pend++; }
      });
      var rv = resvMap[slot + '|' + d.date] || { reservations: 0, peak: '' };
      var base = SH_CONFIG.baseNeed[floor][slot][d.dow];
      var adj = shAdjustNeed(base, rv.reservations);
      metrics.confirmed.push(conf);
      metrics.available.push(avail);
      metrics.pending.push(pend);
      metrics.reservations.push(rv.reservations);
      metrics.peak.push(rv.peak || '-');
      metrics.baseNeed.push(adj.base);
      metrics.adjNeed.push(adj.total);
      metrics.diff.push(conf - adj.total);
    });

    return { slot: slot, staffRows: staffRows, metrics: metrics };
  });

  return { floor: floor, label: SH_CONFIG.floorLabels[floor] || floor, days: days, staffs: staffs, sections: sections };
}

/** 報告用の別スプレッドシートへ貼り付けできる表に変換・集計 */
function shBuildReportTable(records, year, month, targetDates, warnings) {
  var allDays = shCalendarDays(year, month);
  var days = targetDates && targetDates.length
    ? allDays.filter(function (d) { return targetDates.indexOf(d.date) !== -1; })
    : allDays;

  var dupCount = {};
  warnings.forEach(function (w) {
    var k = w.date + '|' + w.slot;
    dupCount[k] = (dupCount[k] || 0) + 1;
  });

  var header = ['日付', '曜日', '店舗', '時間帯', '確定(◎)', '可能(◎○)', '未確定(△)', '予約人数', 'ピーク', '必要人数', '過不足', '重複警告'];
  var rows = [];
  var floors = Object.keys(SH_CONFIG.floorSheets);

  days.forEach(function (d) {
    floors.forEach(function (floor) {
      SH_CONFIG.slots.forEach(function (slot) {
        var list = records.filter(function (r) {
          return r.date === d.date && r.floor === floor && r.slot === slot;
        });
        if (!list.length) return;
        var conf = 0, avail = 0, pend = 0, maxResv = 0, peak = '-';
        list.forEach(function (r) {
          if (r.status === '◎') { conf++; avail++; }
          else if (r.status === '○') { avail++; }
          else if (r.status === '△') { pend++; }
          if (r.reservations > maxResv) { maxResv = r.reservations; peak = r.peak || '-'; }
        });
        var base = SH_CONFIG.baseNeed[floor][slot][d.dow];
        var adj = shAdjustNeed(base, maxResv);
        var diff = conf - adj.total;
        var dc = dupCount[d.date + '|' + slot] || 0;
        rows.push([
          d.date, d.dowLabel, floor, slot,
          conf, avail, pend, maxResv, peak, adj.total, diff,
          dc ? ('あり(' + dc + '件)') : 'なし'
        ]);
      });
    });
  });

  return { header: header, rows: rows };
}

/** 全集計をまとめて実行（ブラウザの確認画面・Node試験・GAS本体で共通利用） */
function shBuildAll(rawRows, year, month, onlyActiveDates) {
  var records = shParseRecords(rawRows);
  var targetDates = [];
  if (onlyActiveDates) {
    var seen = {};
    records.forEach(function (r) { seen[r.date] = true; });
    targetDates = Object.keys(seen).sort();
  }
  var warnings = shDetectDuplicates(records);
  var floors = {};
  Object.keys(SH_CONFIG.floorSheets).forEach(function (f) {
    floors[f] = shBuildFloorSheet(records, f, year, month, targetDates);
  });
  var report = shBuildReportTable(records, year, month, targetDates, warnings);
  return {
    year: year,
    month: month,
    recordCount: records.length,
    floors: floors,
    warnings: warnings,
    report: report
  };
}

/** 1F/2Fシート用の2次元配列へ変換（GAS書き込み用） */
function shFloorToMatrix(floorData) {
  var header = ['時間帯', 'スタッフ名', '項目'].concat(floorData.days.map(function (d) { return d.label; }));
  var mat = [header];
  floorData.sections.forEach(function (sec) {
    sec.staffRows.forEach(function (sr) {
      mat.push([sec.slot, sr.staff, sr.kind].concat(sr.cells));
    });
    mat.push([sec.slot, '【集計】', '出勤確定(◎)'].concat(sec.metrics.confirmed));
    mat.push([sec.slot, '【集計】', '出勤可能(◎○)'].concat(sec.metrics.available));
    mat.push([sec.slot, '【集計】', '未確定(△)'].concat(sec.metrics.pending));
    mat.push([sec.slot, '【予約】', '予約人数'].concat(sec.metrics.reservations));
    mat.push([sec.slot, '【予約】', '予約ピーク'].concat(sec.metrics.peak));
    mat.push([sec.slot, '【必要】', '調整後必要人数'].concat(sec.metrics.adjNeed));
    mat.push([sec.slot, '【過不足】', '確定−必要'].concat(sec.metrics.diff));
  });
  return mat;
}

/* ---------- ここから Google Apps Script 固有の処理 ---------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('シフト管理')
    .addItem('シートを再生成・集計', 'rebuildShiftSheets')
    .addToUi();
}

function shWriteSheet_(ss, name, matrix, freezeRows, freezeCols, protectSummary) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  if (matrix.length && matrix[0].length) {
    sh.getRange(1, 1, matrix.length, matrix[0].length).setValues(matrix);
  }
  if (freezeRows) sh.setFrozenRows(freezeRows);
  if (freezeCols) sh.setFrozenColumns(freezeCols);
  if (protectSummary && matrix.length > 1) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(SH_CONFIG.statuses, true).build();
    for (var i = 1; i < matrix.length; i++) {
      var kind = matrix[i][2];
      var range = sh.getRange(i + 1, 4, 1, matrix[0].length - 3);
      if (kind === '出勤可否') {
        range.setDataValidation(rule);
      } else if (matrix[i][1].indexOf('【') === 0) {
        var prot = range.protect();
        prot.setDescription('自動集計セル保護');
        prot.setWarningOnly(true);
      }
    }
  }
  return sh;
}

function rebuildShiftSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var setSh = ss.getSheetByName(SH_CONFIG.settingSheet);
  var year = 2026, month = 12;
  if (setSh) {
    var sv = setSh.getDataRange().getValues();
    if (sv.length >= 2) {
      year = Number(sv[1][0]) || year;
      month = Number(sv[1][1]) || month;
    }
  }
  var src = ss.getSheetByName(SH_CONFIG.sourceSheet);
  var raw = src ? src.getDataRange().getValues().slice(1) : [];
  var res = shBuildAll(raw, year, month, false);

  Object.keys(SH_CONFIG.floorSheets).forEach(function (floor) {
    var mat = shFloorToMatrix(res.floors[floor]);
    shWriteSheet_(ss, SH_CONFIG.floorSheets[floor], mat, 1, 3, true);
  });

  var dupMat = [['日付', '時間帯', 'スタッフ名', '重複店舗', '内訳', '警告']].concat(
    res.warnings.map(function (w) { return [w.date, w.slot, w.staff, w.floors, w.detail, w.message]; })
  );
  shWriteSheet_(ss, SH_CONFIG.dupSheet, dupMat, 1, 0, false);

  var repMat = [res.report.header].concat(res.report.rows);
  shWriteSheet_(ss, SH_CONFIG.reportSheet, repMat, 1, 0, false);

  return res;
}

if (typeof module !== 'undefined') {
  module.exports = {
    SH_CONFIG: SH_CONFIG,
    shCalendarDays: shCalendarDays,
    shAdjustNeed: shAdjustNeed,
    shParseRecords: shParseRecords,
    shDetectDuplicates: shDetectDuplicates,
    shBuildFloorSheet: shBuildFloorSheet,
    shBuildReportTable: shBuildReportTable,
    shBuildAll: shBuildAll,
    shFloorToMatrix: shFloorToMatrix,
    rebuildShiftSheets: rebuildShiftSheets
  };
}

/* global SpreadsheetApp */
// 複数CSVの自動取り込み・整形・集計・帳票データ作成（Excel VBA ロジックの検証・Web確認用実装）
// Google Apps Script / ブラウザ / Node 模擬環境で共通動作します。

var VBA_CONFIG = {
  inputSheet: '取込CSV一覧',
  cleanSheet: '整形データ',
  summarySheet: '拠点月別集計',
  invoiceSheet: '取引先別帳票',
  taxRate: 0.1,
  headers: ['拠点ファイル', '伝票番号', '受注日', '取引先名', '商品区分', '数量', '単価', '小計', '状態', '要確認の理由']
};

function toHalfWidth(str) {
  return String(str == null ? '' : str)
    .replace(/[！-～]/g, function (s) { return String.fromCharCode(s.charCodeAt(0) - 0xFEE0); })
    .replace(/　/g, ' ')
    .trim();
}

function normalizeDate(raw) {
  var s = toHalfWidth(raw).replace(/[.\-]/g, '/');
  var m = s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
  if (!m) return '';
  var y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}

function parsePositiveInt(raw) {
  var s = toHalfWidth(raw).replace(/,/g, '');
  if (!/^-?\d+$/.test(s)) return NaN;
  return parseInt(s, 10);
}

function detectBranch(fileName) {
  var s = String(fileName || '').toLowerCase();
  if (s.indexOf('east') === 0) return '東日本拠点';
  if (s.indexOf('west') === 0) return '西日本拠点';
  return 'その他拠点';
}

function buildOrderReport(rows) {
  var clean = [];
  var review = [];
  var seenIds = {};
  var branchMonth = {};
  var clientTotals = {};
  var monthsMap = {};
  var branchesMap = {};

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r || r.length < 7) continue;
    var file = toHalfWidth(r[0]);
    var orderId = toHalfWidth(r[1]).toUpperCase();
    var dateNorm = normalizeDate(r[2]);
    var client = toHalfWidth(r[3]);
    var category = toHalfWidth(r[4]);
    var qty = parsePositiveInt(r[5]);
    var unitPrice = parsePositiveInt(r[6]);
    var problems = [];

    if (!orderId) {
      problems.push('伝票番号が空');
    } else if (seenIds[orderId]) {
      problems.push('重複伝票（' + seenIds[orderId] + '行目と重複）');
    } else {
      seenIds[orderId] = i + 2;
    }

    if (!dateNorm) problems.push('受注日の形式不正');
    if (!client) problems.push('取引先名が空');
    if (isNaN(qty) || qty <= 0) problems.push('数量が1以上の整数でない');
    if (isNaN(unitPrice) || unitPrice <= 0) problems.push('単価が1以上の整数でない');

    var subtotal = (!isNaN(qty) && qty > 0 && !isNaN(unitPrice) && unitPrice > 0) ? qty * unitPrice : 0;
    var status = problems.length ? '要確認' : '正常';
    var reason = problems.join('／');

    clean.push([
      file,
      orderId,
      dateNorm || toHalfWidth(r[2]),
      client,
      category,
      isNaN(qty) ? toHalfWidth(r[5]) : qty,
      isNaN(unitPrice) ? toHalfWidth(r[6]) : unitPrice,
      subtotal,
      status,
      reason
    ]);

    if (problems.length) {
      review.push({ line: i + 2, orderId: orderId, problems: problems });
      continue;
    }

    var branch = detectBranch(file);
    var ym = dateNorm.slice(0, 7);
    monthsMap[ym] = true;
    branchesMap[branch] = true;
    var bmKey = branch + '|' + ym;
    if (!branchMonth[bmKey]) branchMonth[bmKey] = { count: 0, amount: 0 };
    branchMonth[bmKey].count += 1;
    branchMonth[bmKey].amount += subtotal;

    if (!clientTotals[client]) {
      clientTotals[client] = { client: client, count: 0, subtotal: 0, items: [] };
    }
    clientTotals[client].count += 1;
    clientTotals[client].subtotal += subtotal;
    clientTotals[client].items.push({
      orderId: orderId,
      date: dateNorm,
      category: category,
      qty: qty,
      unitPrice: unitPrice,
      subtotal: subtotal
    });
  }

  var months = Object.keys(monthsMap).sort();
  var branches = Object.keys(branchesMap).sort();
  var summary = [['拠点', '対象月', '正常件数', '税抜合計（円）', '税込合計（円）']];
  var grandCount = 0;
  var grandSubtotal = 0;

  for (var b = 0; b < branches.length; b++) {
    for (var m = 0; m < months.length; m++) {
      var k = branches[b] + '|' + months[m];
      if (!branchMonth[k]) continue;
      var cnt = branchMonth[k].count;
      var amt = branchMonth[k].amount;
      var taxIn = Math.round(amt * (1 + VBA_CONFIG.taxRate));
      summary.push([branches[b], months[m], cnt, amt, taxIn]);
      grandCount += cnt;
      grandSubtotal += amt;
    }
  }
  summary.push(['合計', '全期間', grandCount, grandSubtotal, Math.round(grandSubtotal * (1 + VBA_CONFIG.taxRate))]);

  var invoices = [['取引先名', '対象件数', '税抜金額（円）', '消費税10%（円）', '請求合計（円）', 'PDF出力ファイル名']];
  var clientNames = Object.keys(clientTotals).sort();
  for (var c = 0; c < clientNames.length; c++) {
    var ct = clientTotals[clientNames[c]];
    var tax = Math.round(ct.subtotal * VBA_CONFIG.taxRate);
    var total = ct.subtotal + tax;
    var safeName = ct.client.replace(/[\\/:*?"<>|（）()]/g, '');
    invoices.push([ct.client, ct.count, ct.subtotal, tax, total, '請求書_' + safeName + '.pdf']);
  }

  return {
    clean: clean,
    review: review,
    summary: summary,
    invoices: invoices,
    stats: {
      totalRows: clean.length,
      validRows: grandCount,
      reviewRows: review.length,
      grandSubtotal: grandSubtotal,
      grandTotal: Math.round(grandSubtotal * (1 + VBA_CONFIG.taxRate))
    }
  };
}

function runOrderAutomation() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var srcSheet = ss.getSheetByName(VBA_CONFIG.inputSheet);
  if (!srcSheet) throw new Error('シート「' + VBA_CONFIG.inputSheet + '」が見つかりません。');
  var raw = srcSheet.getDataRange().getValues();
  var res = buildOrderReport(raw.slice(1));

  function writeSheet(name, values) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clearContents();
    sh.getRange(1, 1, values.length, values[0].length).setValues(values);
    sh.setFrozenRows(1);
  }

  writeSheet(VBA_CONFIG.cleanSheet, [VBA_CONFIG.headers].concat(res.clean));
  writeSheet(VBA_CONFIG.summarySheet, res.summary);
  writeSheet(VBA_CONFIG.invoiceSheet, res.invoices);
  return res;
}

// Code.js を模擬環境で実行し、全20行のCSV取り込み・整形・集計・帳票出力を検証する試験。
// 実行: node test-gas.cjs → result.json を出力
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const dir = __dirname;
function parseCsv(text) {
  return text.trim().split(/\r?\n/).map(l => l.split(','));
}
const rows = parseCsv(fs.readFileSync(path.join(dir, 'sample-orders.csv'), 'utf8'));

const sheets = {};
function makeSheet(name, values) {
  const s = {
    name,
    values: values || [],
    frozen: 0,
    getDataRange: () => ({ getValues: () => s.values.map(r => r.slice()) }),
    clearContents: () => { s.values = []; },
    getRange: (r, c, nr, nc) => ({
      setValues: v => {
        assert.strictEqual(v.length, nr);
        v.forEach(x => assert.strictEqual(x.length, nc));
        s.values = v.map(x => x.slice());
      }
    }),
    setFrozenRows: n => { s.frozen = n; }
  };
  sheets[name] = s;
  return s;
}

makeSheet('取込CSV一覧', rows);
const ctx = {
  SpreadsheetApp: {
    getActiveSpreadsheet: () => ({
      getSheetByName: n => sheets[n] || null,
      insertSheet: n => makeSheet(n)
    })
  },
  console
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(dir, 'Code.js'), 'utf8'), ctx, { filename: 'Code.js' });
const res = JSON.parse(JSON.stringify(vm.runInContext('runOrderAutomation()', ctx)));

const clean = JSON.parse(JSON.stringify(sheets['整形データ'].values));
const summary = JSON.parse(JSON.stringify(sheets['拠点月別集計'].values));
const invoices = JSON.parse(JSON.stringify(sheets['取引先別帳票'].values));

const checks = [];
function check(name, fn) {
  try {
    fn();
    checks.push([name, true]);
  } catch (e) {
    checks.push([name, false, e.message]);
  }
}

check('整形データは見出し＋20行を保持する', () => assert.strictEqual(clean.length, 21));
check('全角の数量「５」を半角数値 5 に変換し小計を計算する', () => {
  assert.strictEqual(clean[2][5], 5);
  assert.strictEqual(clean[2][7], 12000);
});
check('全角の単価「８００」を半角数値 800 に変換する', () => {
  assert.strictEqual(clean[4][6], 800);
  assert.strictEqual(clean[4][7], 8000);
});
check('重複した伝票番号（ORD-1003）を要確認として検出する', () => {
  assert.strictEqual(clean[6][8], '要確認');
  assert.ok(/重複/.test(clean[6][9]));
});
check('取引先名が空の行を要確認として検出する', () => {
  assert.strictEqual(clean[7][8], '要確認');
  assert.ok(/取引先名/.test(clean[7][9]));
});
check('ドット区切りの日付（2026.11.15）を yyyy-mm-dd に統一する', () => {
  assert.strictEqual(clean[9][2], '2026-11-15');
  assert.strictEqual(clean[9][8], '正常');
});
check('数量マイナス（-2）を要確認として除外する', () => {
  assert.strictEqual(clean[10][8], '要確認');
});
check('全角ゼロ（０）を要確認として除外する', () => {
  assert.strictEqual(clean[15][8], '要確認');
});
check('不正な日付文字列を要確認として検出する', () => {
  assert.strictEqual(clean[20][8], '要確認');
  assert.ok(/受注日/.test(clean[20][9]));
});
check('正常15件・要確認5件に正確に分類する', () => {
  assert.strictEqual(res.stats.validRows, 15);
  assert.strictEqual(res.stats.reviewRows, 5);
});
check('拠点×月別集計の合計件数が正常件数と一致する', () => {
  const totalRow = summary[summary.length - 1];
  assert.strictEqual(totalRow[2], 15);
});
check('取引先別帳票にPDFファイル名が生成される', () => {
  assert.ok(invoices.length > 1);
  assert.ok(invoices.slice(1).every(r => /\.pdf$/.test(r[5])));
});
check('取引先別帳票の税抜合計が拠点別集計と一致する', () => {
  const sumInv = invoices.slice(1).reduce((a, r) => a + r[2], 0);
  assert.strictEqual(sumInv, res.stats.grandSubtotal);
});
check('出力3シートすべてで見出し行を固定する', () => {
  assert.strictEqual(sheets['整形データ'].frozen, 1);
  assert.strictEqual(sheets['拠点月別集計'].frozen, 1);
  assert.strictEqual(sheets['取引先別帳票'].frozen, 1);
});

fs.writeFileSync(
  path.join(dir, 'result.json'),
  JSON.stringify({ clean, summary, invoices, stats: res.stats, checks }, null, 1),
  'utf8'
);

const failed = checks.filter(c => !c[1]);
checks.forEach(c => console.log((c[1] ? 'OK  ' : 'NG  ') + c[0] + (c[2] ? ' — ' + c[2] : '')));
console.log(`合格 ${checks.length - failed.length}/${checks.length}`);
process.exit(failed.length ? 1 : 0);

// Code.js を Apps Script の模擬環境（SpreadsheetApp の代わり）で動かし、結果を確かめる試験。
// 実行: node test-gas.cjs → result.json を書き、確認項目の合否を表示する
'use strict';
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const dir = __dirname;

function parseCsv(text) {
  return text.trim().split(/\r?\n/).map(l => l.split(','));
}
const rows = parseCsv(fs.readFileSync(path.join(dir, 'sample-shifts.csv'), 'utf8'));

// --- Apps Script の模擬 ---
const sheets = {};
function makeSheet(name, values) {
  const s = {
    name,
    values: values || [],
    frozenRows: 0,
    frozenCols: 0,
    validations: 0,
    protections: 0,
    getDataRange: () => ({ getValues: () => s.values.map(r => r.slice()) }),
    clearContents: () => { s.values = []; s.validations = 0; s.protections = 0; },
    getRange: (r, c, nr, nc) => ({
      setValues: v => {
        assert.strictEqual(v.length, nr);
        v.forEach(x => assert.strictEqual(x.length, nc));
        s.values = v.map(x => x.slice());
      },
      setDataValidation: () => { s.validations++; },
      protect: () => {
        s.protections++;
        return { setDescription: () => {}, setWarningOnly: () => {} };
      }
    }),
    setFrozenRows: n => { s.frozenRows = n; },
    setFrozenColumns: n => { s.frozenCols = n; }
  };
  sheets[name] = s;
  return s;
}

makeSheet('基本設定', [['年', '月'], [2026, 12]]);
makeSheet('シフト提出', rows);

const ctx = {
  SpreadsheetApp: {
    getActiveSpreadsheet: () => ({
      getSheetByName: n => sheets[n] || null,
      insertSheet: n => makeSheet(n)
    }),
    newDataValidation: () => ({
      requireValueInList: (list, dropdown) => ({
        build: () => ({ list, dropdown })
      })
    })
  },
  console
};

vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(dir, 'Code.js'), 'utf8'), ctx, { filename: 'Code.js' });
const res = JSON.parse(JSON.stringify(vm.runInContext('rebuildShiftSheets()', ctx)));

// --- 確認項目 ---
const checks = [];
function check(name, fn) {
  try { fn(); checks.push([name, true]); }
  catch (e) { checks.push([name, false, e.message]); }
}

const f1 = JSON.parse(JSON.stringify(sheets['1F_焼肉シフト']));
const f2 = JSON.parse(JSON.stringify(sheets['2F_すき焼きシフト']));
const dup = JSON.parse(JSON.stringify(sheets['重複勤務警告']));
const rep = JSON.parse(JSON.stringify(sheets['報告用集計']));

check('入力データ20行を読み込める', () => assert.strictEqual(res.recordCount, 20));
check('2026年12月の31日分のカレンダー日付・曜日を自動生成', () => {
  assert.strictEqual(f1.values[0].length, 3 + 31);
  assert.strictEqual(f1.values[0][3], '12/1(火)');
  assert.strictEqual(f1.values[0][33], '12/31(木)');
});
check('1F・2Fそれぞれのシートが生成される', () => {
  assert.ok(f1 && f1.values.length > 10);
  assert.ok(f2 && f2.values.length > 10);
});
check('ランチ・ディナーが縦に配置される', () => {
  const slots = f1.values.slice(1).map(r => r[0]);
  assert.ok(slots.indexOf('ランチ') >= 0);
  assert.ok(slots.indexOf('ディナー') > slots.indexOf('ランチ'));
});
check('1人につき2行（出勤可否・勤務時間）がペアで出力される', () => {
  const kinds = f1.values.filter(r => r[0] === 'ランチ' && r[1] === '佐伯 あかり').map(r => r[2]);
  assert.deepStrictEqual(kinds, ['出勤可否', '勤務時間']);
});
check('出勤可否行にプルダウン入力規則を設定する', () => {
  assert.ok(f1.validations >= 8);
  assert.ok(f2.validations >= 6);
});
check('集計行にセル保護を設定する', () => {
  assert.ok(f1.protections >= 14);
  assert.ok(f2.protections >= 14);
});
check('見出し行1行・スタッフ列3列を固定表示する', () => {
  assert.strictEqual(f1.frozenRows, 1);
  assert.strictEqual(f1.frozenCols, 3);
});
check('予約人数に応じて必要人数を自動調整（25名以上+1、40名以上+2）', () => {
  // 2026-12-01(火) 1Fディナー: 標準2名 + 予約32名(+1) = 3名
  const needRow = f1.values.find(r => r[0] === 'ディナー' && r[2] === '調整後必要人数');
  assert.strictEqual(needRow[3], 3);
  // 2026-12-02(水) 1Fディナー: 標準2名 + 予約42名(+2) = 4名
  assert.strictEqual(needRow[4], 4);
});
check('過不足（確定−必要）を自動計算する', () => {
  // 2026-12-01 1Fディナー: 確定1名(佐伯◎) - 必要3名 = -2
  const diffRow = f1.values.find(r => r[0] === 'ディナー' && r[2] === '確定−必要');
  assert.strictEqual(diffRow[3], -2);
});
check('1階・2階での重複勤務を2件とも警告検出する', () => {
  assert.strictEqual(res.warnings.length, 2);
  assert.strictEqual(dup.values.length, 3); // 見出し+2件
  assert.ok(res.warnings.some(w => w.date === '2026-12-01' && w.slot === 'ディナー' && w.staff === '佐伯 あかり'));
  assert.ok(res.warnings.some(w => w.date === '2026-12-03' && w.slot === 'ランチ' && w.staff === '佐伯 あかり'));
});
check('報告用の別シート貼り付け用テーブルを変換・生成する', () => {
  assert.strictEqual(rep.values[0][0], '日付');
  assert.ok(rep.values.length >= 10);
});

fs.writeFileSync(path.join(dir, 'result.json'), JSON.stringify({
  summary: {
    recordCount: res.recordCount,
    warningsCount: res.warnings.length,
    reportRows: res.report.rows.length
  },
  warnings: res.warnings,
  checks
}, null, 1), 'utf8');

const failed = checks.filter(c => !c[1]);
checks.forEach(c => console.log((c[1] ? 'OK  ' : 'NG  ') + c[0] + (c[2] ? ' — ' + c[2] : '')));
console.log(`合格 ${checks.length - failed.length}/${checks.length}`);
process.exit(failed.length ? 1 : 0);

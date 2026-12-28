/* 單元測試（只用虛構資料）：node --test tests/unit.test.js */
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const XLSX = require('../vendor/xlsx.full.min.js');
const JSZip = require('../vendor/jszip.min.js');
const D = require('../js/docread.js');
const X = require('../js/extract.js');
const Co = require('../js/core.js');
const CH = require('../js/chart.js');
const M = require('../js/moenv.js');

function tbl(rows, caption, sheet) { return { caption: caption || '', rows: rows, sheet: sheet }; }

test('民國日期判讀', () => {
  assert.equal(X.parseDate('114.10.28~29').iso, '2025-10-28');
  assert.equal(X.parseDate('114.10.28~29').label, '114.10.28~29');
  assert.equal(X.parseDate('111/09/05~06 施工前').rest, '施工前');
  assert.equal(X.parseDate('115年05月11日09時12分').iso, '2026-05-11');
  assert.equal(X.parseDate('2024-03-01').iso, '2024-03-01');
  assert.equal(X.parseDate('0.019'), null);
  assert.equal(X.parseDate('7.0~8.5'), null);
  assert.equal(X.parseDate('115.13.01'), null);
});

test('數值判讀：ND、<x、科學記號、空白', () => {
  assert.equal(X.parseVal('ND').kind, 'nd');
  assert.equal(X.parseVal('< 0.10').kind, 'lt');
  assert.equal(X.parseVal('1.2×105').num, 120000);
  assert.equal(X.parseVal('1,940').num, 1940);
  assert.equal(X.parseVal('－').kind, 'blank');
  assert.equal(X.parseVal('*').kind, 'blank');
  assert.equal(X.parseVal('西北').kind, 'text');
  assert.equal(X.parseVal('69.8*').num, 69.8);
});

test('標準值文字 → 畫線數值', () => {
  assert.deepEqual(X.stdLines('6.0 ∣ 9.0'), [6, 9]);
  assert.deepEqual(X.stdLines('6.0-9.0'), [6, 9]);
  assert.deepEqual(X.stdLines('≤6.0'), [6]);
  assert.deepEqual(X.stdLines('35/38'), [35, 38]);
  assert.deepEqual(X.stdLines('—'), []);
  assert.deepEqual(X.stdLines('5~9月38度，10~4月35度'), []);
});

test('一般結果表：測站欄、兩層表頭、單位、各站標準列', () => {
  const t = tbl([
    ['測站', '監測日期', '均能音量dB(A)', '均能音量dB(A)', '振動dB'],
    ['測站', '監測日期', 'L日 (6～20)', 'L夜 (22～翌日6)', 'LV10日'],
    ['甲站', '114.01.24~25', '63.9', '56.0', '33.2'],
    ['甲站', '114.02.25~26', '65.7', 'ND', '32.4'],
    ['第二類管制區標準', '第二類管制區標準', '74.0', '67.0', '65'],
    ['乙站', '114.01.24~25', '49.0', '36.7', '30.5'],
    ['第一類管制區標準', '第一類管制區標準', '71.0', '63.0', '65']
  ], '表2-2 環境噪音振動監測結果');
  const ds = X.extractTable(t, {});
  assert.equal(ds.engine, 'rows');
  assert.equal(ds.cat, '噪音振動');
  assert.deepEqual(ds.stations, ['甲站', '乙站']);
  const items = [...new Set(ds.recs.map(r => r.item))];
  assert.deepEqual(items, ['L日', 'L夜', 'LV10日']);
  assert.equal(ds.recs.find(r => r.item === 'L日').unit, 'dB(A)');
  assert.equal(ds.recs.find(r => r.st === '甲站' && r.item === 'L夜' && r.iso === '2025-02-25').raw, 'ND');
  const sA = ds.stds.find(s => s.st === '甲站' && s.item === 'L日'), sB = ds.stds.find(s => s.st === '乙站' && s.item === 'L日');
  assert.deepEqual(sA.lines, [74]); assert.deepEqual(sB.lines, [71]);
});

test('沒有測站欄時，從表名取得測站；施工前／平日假日當備註', () => {
  const t = tbl([
    ['管制區域類別', '管制區域類別', '管制區域類別', '均能音量dB(A)', '均能音量dB(A)'],
    ['第三類', '第三類', '第三類', '日間 (7-20)', '夜間 (23~翌日7)'],
    ['施工前', '111/09/11', '假日', '67.1', '60.8'],
    ['施工中', '112/03/17', '平日', '69.6', '62.4'],
    ['管制標準', '管制標準', '管制標準', '76', '72']
  ], '表2.2-4 虛構社區環境噪音監測結果分析');
  const ds = X.extractTable(t, {});
  assert.deepEqual(ds.stations, ['虛構社區']);
  assert.equal(ds.recs[0].note, '施工前 假日');
  assert.deepEqual([...new Set(ds.recs.map(r => r.item))], ['日間', '夜間']);
  assert.equal(ds.stds.length, 2);
});

test('同一測站有新舊兩列標準 → 各自帶適用期間', () => {
  const t = tbl([
    ['測站', '日期', 'PM10 (μg/m3)', 'PM2.5 (μg/m3)'],
    ['測站', '日期', '日平均值', '24小時值'],
    ['A站', '112/03/29~30', '51', '35'],
    ['A站', '113/02/29~113/03/01', '51', '31'],
    ['113年9月30日前適用之空氣品質標準', '113年9月30日前適用之空氣品質標準', '100', '35'],
    ['113年9月30日後適用之空氣品質標準', '113年9月30日後適用之空氣品質標準', '75', '30']
  ], '表2.1-1 空氣品質監測結果分析');
  const ds = X.extractTable(t, {});
  assert.deepEqual(ds.stations, ['A站']);
  assert.equal(ds.recs.length, 4);
  const pm = ds.stds.filter(s => s.item === 'PM10 日平均值');
  assert.equal(pm.length, 2);
  assert.deepEqual(pm.find(s => s.to === '2024-09-29').lines, [100]);
  assert.deepEqual(pm.find(s => s.from === '2024-09-30').lines, [75]);
  assert.equal(ds.recs[2].iso, '2024-02-29');
});

test('日期橫排（轉置）的海域表：測站＝各欄表頭，標準欄（上下限）', () => {
  const t = tbl([
    ['監測時間', '114.03.20', '114.03.20', '漲潮', '漲潮', '上限值', '下限值'],
    ['檢測項目', '單位', '偵測極限', 'P1', 'P2', '上限值', '下限值'],
    ['銅', 'mg/kg', '0.70', '8.49', '8.82', '157', '50.0'],
    ['鎘', 'mg/kg', '0.06', 'ND', '0.07', '2.49', '0.65']
  ], '表2.6-2 海域底質監測結果分析');
  const ds = X.extractTable(t, {});
  assert.equal(ds.engine, 'transposed');
  assert.equal(ds.cat, '海域底質');
  assert.deepEqual(ds.stations, ['P1', 'P2']);
  assert.equal(ds.recs.find(r => r.st === 'P1' && r.item === '銅').raw, '8.49');
  assert.equal(ds.recs[0].note, '漲潮');
  assert.equal(ds.recs[0].unit, 'mg/kg');
  assert.deepEqual(ds.stds.find(s => s.item === '銅').lines, [157, 50]);
});

test('單次檢驗報告（直式清單）：採樣地點、採樣時間、檢測值、法規值', () => {
  const t = tbl([
    ['水質檢測報告', '', '', '', ''],
    ['報告日期：', '115年05月29日', '', '', ''],
    ['採樣地點：', '虛構放流口', '', '', ''],
    ['採樣時間：', '115年04月21日09時12分', '', '', ''],
    ['樣品編號 檢驗項目', 'XX1150413-01', '偵測極限', '單位', '法規值'],
    ['樣品編號 檢驗項目', '檢測值', '偵測極限', '單位', '法規值'],
    ['水溫', '30.1', '--', '℃', '--'],
    ['pH值', '7.7', '--', '', '6.0~9.0'],
    ['懸浮固體', 'ND', '1.3', 'mg/L', '30'],
    ['以下空白', '', '', '', '']
  ], '01', '01');
  const ds = X.extractTable(t, { sheetBook: true });
  assert.equal(ds.engine, 'form');
  assert.deepEqual(ds.stations, ['虛構放流口']);
  assert.equal(ds.recs[0].iso, '2026-04-21');
  assert.deepEqual(ds.recs.map(r => r.item), ['水溫', 'pH值', '懸浮固體']);
  assert.equal(ds.recs[2].raw, 'ND');
  assert.deepEqual(ds.stds.find(s => s.item === 'pH值').lines, [6, 9]);
});

test('單次檢驗報告（橫式）：跳過逐時列，取統計列與標準列', () => {
  const t = tbl([
    ['空氣品質檢測報告', '', '', ''],
    ['監測地點：虛構國小', '', '', ''],
    ['監測日期：115.05.11', '', '', ''],
    ['監測項目', '', 'SO2', 'CO'],
    ['日期', '小時', 'ppm', 'ppm'],
    ['', '11 ~ 12', '0.002', '0.3'],
    ['', '12 ~ 13', '0.003', '0.4'],
    ['日平均值', '日平均值', '0.002', '0.3'],
    ['最大小時平均值', '最大小時平均值', '0.003', '0.4'],
    ['空氣品質標準', '小時平均值', '0.065', '31']
  ], '虛構(01)', '虛構(01)');
  const ds = X.extractTable(t, { sheetBook: true });
  assert.equal(ds.engine, 'form');
  assert.deepEqual(ds.stations, ['虛構國小']);
  const items = ds.recs.map(r => r.item);
  assert.ok(items.includes('SO2 日平均值') && items.includes('CO 最大小時平均值'));
  assert.ok(!ds.recs.some(r => r.raw === '0.4' && r.item === 'CO 日平均值'));
  assert.deepEqual(ds.stds.find(s => s.item === 'CO 最大小時平均值').lines, [31]);
  assert.ok(!ds.stds.some(s => s.item === 'CO 日平均值'));
});

test('Word 報告裡的方法、品保表（沒有日期）不當成監測結果', () => {
  const t = tbl([['分析項目', '檢測方法', '單位', '偵測極限'], ['懸浮固體', 'NIEA W210', 'mg/L', '0.5'], ['化學需氧量', 'NIEA W516', 'mg/L', '5.7']], '表1.5.4-3 水質分析方法');
  assert.equal(X.extractTable(t, {}), null);
});

test('.docx 表格：水平與垂直合併儲存格展開', async () => {
  const cell = (t, extra) => '<w:tc><w:tcPr>' + (extra || '') + '</w:tcPr><w:p><w:r><w:t>' + t + '</w:t></w:r></w:p></w:tc>';
  const xml = '<?xml version="1.0"?><w:document xmlns:w="w"><w:body><w:p><w:r><w:t>表2-1 本月測試監測結果</w:t></w:r></w:p><w:tbl>' +
    '<w:tr>' + cell('測站', '<w:vMerge w:val="restart"/>') + cell('項目', '<w:gridSpan w:val="2"/>') + '</w:tr>' +
    '<w:tr>' + cell('', '<w:vMerge/>') + cell('A') + cell('B') + '</w:tr>' +
    '<w:tr>' + cell('甲') + cell('1') + cell('2') + '</w:tr></w:tbl><w:p/></w:body></w:document>';
  const zip = new JSZip(); zip.file('word/document.xml', xml);
  const buf = await zip.generateAsync({ type: 'uint8array' });
  const r = await D.readFile('x.docx', buf, { XLSX, JSZip });
  assert.equal(r.kind, 'docx');
  assert.deepEqual(r.tables[0].rows, [['測站', '項目', '項目'], ['測站', 'A', 'B'], ['甲', '1', '2']]);
  assert.equal(r.tables[0].caption, '表2-1 本月測試監測結果');
});

test('.xlsx 工作表：合併儲存格展開', async () => {
  const ws = XLSX.utils.aoa_to_sheet([['測站', '日期', 'Leq'], ['甲', '114.01.08', 60.7], ['', '114.01.24', 58.9]]);
  ws['!merges'] = [{ s: { r: 1, c: 0 }, e: { r: 2, c: 0 } }];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, '甲');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  const r = await D.readFile('x.xlsx', buf, { XLSX, JSZip });
  assert.deepEqual(r.tables[0].rows[2], ['甲', '114.01.24', '58.9']);
  const buf2 = XLSX.write(wb, { type: 'array', bookType: 'xls' });
  const r2 = await D.readFile('x.xls', buf2, { XLSX, JSZip });
  assert.equal(r2.kind, 'xls');
  assert.equal(r2.tables[0].rows[1][2], '60.7');
});

test('不支援的檔案給出原因', async () => {
  await assert.rejects(D.readFile('a.pdf', new Uint8Array([37, 80, 68, 70]), { XLSX, JSZip }), /只支援/);
});

const REC = (st, iso, item, raw, extra) => Object.assign({ pid: 'p', cat: '噪音振動', st, iso, dl: Co.rocDate(iso), note: '', item, unit: 'dB(A)', raw, k: [st, iso, item].join('|') }, extra || {});

test('趨勢圖規格：期間篩選、ND 不畫、每站每測項／各站並列', () => {
  const recs = [REC('甲', '2025-01-10', 'L日', '60'), REC('甲', '2025-02-10', 'L日', 'ND'), REC('乙', '2025-01-12', 'L日', '65'), REC('甲', '2025-05-10', 'L日', '61')];
  const stds = [{ cat: '噪音振動', st: '*', item: 'L日', lines: [74], text: '74' }, { cat: '噪音振動', st: '乙', item: 'L日', lines: [71], text: '71' }];
  const o = { cat: '噪音振動', period: { from: '2025-01', to: '2025-03' }, stations: ['甲', '乙'], items: ['L日'], mode: 'station', xmode: 'orig' };
  const c = Co.buildCharts(recs, stds, o);
  assert.equal(c.length, 2);
  assert.deepEqual(c[0].cats, ['114.01.10', '114.02.10']);
  assert.equal(c[0].series[0].values[1].num, null);
  assert.equal(c[0].stdLines[0].v, 74); assert.equal(c[1].stdLines[0].v, 71);
  const c2 = Co.buildCharts(recs, stds, Object.assign({}, o, { mode: 'item', xmode: 'month' }));
  assert.equal(c2.length, 1);
  assert.deepEqual(c2[0].cats, ['114.01', '114.02']);
  assert.equal(c2[0].series.length, 2);
  assert.equal(c2[0].stdLines.length, 2);
});

test('同站同月多筆（月份軸）→ 加序號，不會互相覆蓋', () => {
  const recs = [REC('甲', '2025-01-08', 'Leq', '60'), REC('甲', '2025-01-24', 'Leq', '58')];
  const c = Co.buildCharts(recs, [], { cat: '噪音振動', stations: ['甲'], items: ['Leq'], mode: 'item', xmode: 'month' });
  assert.deepEqual(c[0].cats, ['114.01-1', '114.01-2']);
});

test('報告表格：依季分頁、標準值列', () => {
  const recs = [REC('甲', '2025-01-10', 'L日', '60.0'), REC('甲', '2025-04-10', 'L日', '61.5')];
  const t = Co.reportTables(recs, [{ cat: '噪音振動', st: '*', item: 'L日', lines: [74], text: '74' }], { cat: '噪音振動', stations: ['甲'], items: ['L日'], split: 'quarter' });
  assert.deepEqual(t.map(x => x.name), ['114Q1', '114Q2']);
  assert.equal(t[0].blocks[0].rows[0].vals['L日'], '60.0');
  assert.equal(t[0].blocks[0].std['L日'], '74');
});

test('異常檢查：文字數值、異常高值、名稱相近、單位不一致、數值衝突', () => {
  const recs = [];
  ['01', '02', '03', '04', '05', '06', '07'].forEach((m, i) => recs.push(REC('甲站', '2025-' + m + '-10', 'L日', String(60 + (i % 3)))));
  recs.push(REC('甲站', '2025-08-10', 'L日', '600'));
  recs.push(REC('甲站', '2025-09-10', 'L日', '6O.1'));
  recs.push(REC('甲站外', '2025-01-10', 'L日', '60', { unit: 'dB' }));
  recs.push(REC('P1', '2025-01-10', 'L日', '60')); recs.push(REC('P2', '2025-01-10', 'L日', '60'));
  const an = Co.anomalies(recs, [], { conflicts: [{ k: recs[0].k, cat: '噪音振動', old: '59', raw: '60' }] });
  const types = an.map(a => a.type);
  assert.ok(types.includes('text'));
  assert.ok(an.some(a => a.type === 'outlier' && a.rec.raw === '600'));
  assert.ok(!an.some(a => a.type === 'outlier' && a.rec.raw === '62'));
  assert.ok(an.some(a => a.type === 'similar' && a.names.includes('甲站外')));
  assert.ok(!an.some(a => a.type === 'similar' && a.names.includes('P1')));
  assert.ok(types.includes('unit'));
  assert.ok(types.includes('conflict'));
  const ok = {}; an.forEach(a => { ok[a.id] = 1; });
  assert.equal(Co.anomalies(recs, [], { ok, conflicts: [{ k: recs[0].k, cat: '噪音振動', old: '59', raw: '60' }] }).length, 0);
});

test('Excel 長條圖 XML：標準線引用儲存格、ND 不給數值', () => {
  const spec = { kind: 'station', station: '甲', title: 'Leq', unit: 'dB(A)', cats: ['a', 'b'], series: [{ name: '甲', values: [{ raw: '60', num: 60 }, { raw: 'ND', num: null }] }], stdLines: [{ v: 67 }] };
  const xml = CH.barChartXml({ spec, catRef: "'s'!$A$2:$A$3", series: [{ nameRef: "'s'!$B$1", valRef: "'s'!$B$2:$B$3" }], stdSeries: [{ name: '標準值 67 dB(A)', vals: [67, null], nameRef: "'s'!$Z$4", valRef: "'s'!$AA$4:$AB$4" }, { name: '', spare: true, vals: [null, null], nameRef: "'s'!$Z$5", valRef: "'s'!$AA$5:$AB$5" }] });
  assert.ok(xml.includes("<c:f>'s'!$AA$4:$AB$4</c:f>"));
  assert.ok(xml.includes('<c:legendEntry><c:idx val="2"/><c:delete val="1"/>'), '預留的標準值不放圖例');
  assert.ok(!xml.includes('<c:trendline>'), '有期間的標準線不可用趨勢線延伸到期間外');
  assert.ok(!/<c:pt idx="1"><c:v>0<\/c:v>/.test(xml.split('<c:lineChart>')[0]));
});

test('環境部 API 網址與整理', () => {
  const u = M.url('aqx_p_08', ['siteid,EQ,33', 'monitormonth,GR,202401'], 1000);
  assert.ok(u.includes('offset=1000') && u.includes('%7C') && u.includes('siteid%2CEQ%2C33'));
  assert.equal(M.ymAdd('2025-12', 1), '2026-01');
  const pv = M.pivotAir([{ siteid: '1', sitename: '甲', itemname: '懸浮微粒', itemengname: 'PM10', itemunit: 'μg/m3', monitormonth: '202501', concentration: '30' }, { siteid: '1', sitename: '甲', itemname: '懸浮微粒', itemengname: 'PM10', itemunit: 'μg/m3', monitormonth: '202502', concentration: '40' }]);
  assert.equal(pv.rows.length, 2);
  const q = M.quarterAvg(pv);
  assert.equal(q[0].vals['懸浮微粒(PM10)'], 35); assert.equal(q[0].months, 2); assert.equal(q[0].period, '114Q1');
  assert.ok(M.toCsv([{ a: '1,2', b: 'x' }]).includes('"1,2"'));
});

test('季節性標準（水溫 35/38）與判定方式', () => {
  const v = X.stdSeason('35/38', '水溫');
  assert.deepEqual(v.map(x => [x.text, x.m1, x.m2]), [['38', 5, 9], ['35', 10, 4]]);
  assert.equal(X.stdSeason('35/38', '懸浮固體'), null);
  assert.equal(X.stdMode('6~9'), 'range'); assert.equal(X.stdMode('2以上'), 'min'); assert.equal(X.stdMode('75'), 'max');
  const stds = v.map(x => Object.assign({ cat: '放流水', st: '*', item: '水溫', mode: 'max' }, x));
  assert.equal(Co.stdFor(stds, '放流水', '甲', '水溫', '2026-01-13').text, '35');
  assert.equal(Co.stdFor(stds, '放流水', '甲', '水溫', '2026-07-01').text, '38');
  assert.equal(Co.stdJudge(23.8, Co.stdFor(stds, '放流水', '甲', '水溫', '2026-01-13')), false);
  assert.equal(Co.stdJudge(36, Co.stdFor(stds, '放流水', '甲', '水溫', '2026-01-13')), true);
  assert.equal(Co.stdJudge(36, Co.stdFor(stds, '放流水', '甲', '水溫', '2026-07-13')), false);
  assert.equal(Co.stdJudge(1.5, { lines: [2], mode: 'min' }), true);
  assert.equal(Co.stdJudge(9.5, { lines: [6, 9], text: '6~9' }), true);
  assert.equal(Co.stdJudge(30, { lines: [35, 38], text: '35/38' }), false); // 未指定時不當成範圍
  assert.equal(Co.monthNote({ m1: 10, m2: 4 }), '10～翌年4月');
  // 異常檢查：冬天 23.8℃ 不算超標
  const recs = [3, 4, 5, 8, 11].map(m => ({ pid: 'p', cat: '放流水', st: '甲', iso: '2026-' + String(m).padStart(2, '0') + '-10', dl: '', note: '', item: '水溫', unit: '℃', raw: m === 8 ? '39' : '23.8', k: 'k' + m }));
  const an = Co.anomalies(recs, stds, { ok: {} }).filter(a => a.type === 'over');
  assert.equal(an.length, 1); assert.match(an[0].msg, /38/);
  // 趨勢圖：季節性標準分段畫，各段只在自己的月份
  const c = Co.buildCharts(recs, stds, { cat: '放流水', stations: ['甲'], items: ['水溫'], mode: 'station', xmode: 'orig' });
  const segs = c[0].stdLines.map(l => [l.v, l.i0, l.i1, l.lead]);
  assert.deepEqual(segs, [[38, 2, 3, true], [35, 0, 1, true], [35, 4, 4, false]]);
});

/* ---------- v1.0.6：水質分類與同名測站（虛構資料） ---------- */
function riverTable(caption) {
  return tbl([
    ['位置', '時間', '水溫', 'pH', '溶氧量', '懸浮固體'],
    ['單位', '單位', '℃', '－', 'mg/L', 'mg/L'],
    ['上游', '115.08.03', '29.0', '7.8', '4.7', '159'],
    ['下游', '115.08.03', '29.2', '7.7', '5.0', '128'],
    ['丁類陸域地面水體水質標準', '丁類陸域地面水體水質標準', '－', '6.0 ∣ 9.0', '>2.0', '100']
  ], caption);
}

test('#1 類別以表名為準：表名寫河川水，前後文提到工區放流水也不可以分到放流水', () => {
  const t = riverTable('表2-5 本季(7~9月)虛構溪河川水監測結果');
  t.ctx = ['本季工區放流水各監測項目皆符合標準，河川水超標項目應非受本工程影響'];
  const ds = X.extractTable(t, {});
  assert.equal(ds.cat, '河川水');
  // 表名本身沒有類別線索時，才看前後文
  const t2 = tbl(riverTable('').rows, '表2-4 北岸工區監測結果');
  t2.ctx = ['本月至工區放流口執行放流水採樣監測'];
  assert.equal(X.extractTable(t2, {}).cat, '工區放流水');
});

test('#2 上游／下游這類通用測站名，前面加上表名的河川名，不同河川不會混在一起', () => {
  const a = X.extractTable(riverTable('表2-5 本季(7~9月)虛構溪河川水監測結果'), {});
  const b = X.extractTable(riverTable('表2.5-2 假想溪歷次河川水監測結果'), {});
  assert.deepEqual(a.stations, ['虛構溪上游', '虛構溪下游']);
  assert.deepEqual(b.stations, ['假想溪上游', '假想溪下游']);
  assert.ok(a.recs.every(r => /^虛構溪/.test(r.st)));
  // 標準值仍是整張表共用（之後匯入時逐站存，所以兩條河的標準各自分開）
  assert.ok(a.stds.every(s => s.st === '*' || /^虛構溪/.test(s.st)));
  // 一般測站名不加
  const c = X.extractTable(tbl([
    ['位置', '時間', '水溫', 'pH'], ['單位', '單位', '℃', '－'],
    ['北岸工區', '115.08.03', '29.0', '7.8'], ['北岸工區', '115.09.03', '28.0', '7.6']
  ], '表2-4 虛構溪河川水監測結果'), {});
  assert.deepEqual(c.stations, ['北岸工區']);
});

test('#3 水質類別：地下水、飲用水、海域各自分類', () => {
  assert.equal(X.guessCat('表2-7 監測井地下水監測結果'), '地下水');
  assert.equal(X.guessCat('表2-8 飲用水水質檢測結果'), '飲用水');
  assert.equal(X.guessCat('表2-9 自來水水質檢驗結果'), '飲用水');
  assert.ok(X.CATS.indexOf('飲用水') >= 0);
});

test('#5 標準值寫「>2.0」「＞5.5」是下限（溶氧量），「<」「＜」是上限', () => {
  assert.equal(X.stdMode('>2.0', '溶氧量'), 'min');
  assert.equal(X.stdMode('＞5.5', '溶氧量'), 'min');
  assert.equal(X.stdMode('> 2', '溶氧量'), 'min');
  assert.equal(X.stdMode('<100', '懸浮固體'), 'max');
  assert.equal(X.stdMode('＜25', '懸浮固體'), 'max');
  assert.deepEqual(X.stdLines('>2.0'), [2]);
});

test('#6 只差上／下游、南／北岸的測站不列為「名稱很像」', () => {
  const mk = (st, iso, v) => ({ pid: 'p', cat: '河川水', st, iso, dl: iso, note: '', item: 'pH', unit: '', raw: v, src: 'x', k: st + iso });
  const recs = [mk('大安溪上游', '2026-01-01', '7.1'), mk('大安溪下游', '2026-01-01', '7.2'), mk('北岸工區', '2026-01-01', '7.0'), mk('南岸工區', '2026-01-01', '7.3'), mk('甲測站', '2026-01-01', '7'), mk('甲測站A', '2026-01-01', '7')];
  const sim = Co.anomalies(recs, [], {}).filter(a => a.type === 'similar').map(a => a.names.join('/'));
  assert.ok(!sim.includes('大安溪上游/大安溪下游'), sim.join(','));
  assert.ok(!sim.includes('北岸工區/南岸工區'), sim.join(','));
  assert.ok(sim.includes('甲測站/甲測站A'), '真的很像的仍要提醒：' + sim.join(','));
});

test('#7 「<2.0 (1.1)」＝低於定量極限 2.0（括號是實測參考值）', () => {
  assert.equal(X.parseVal('<2.0 (1.1)').kind, 'lt');
  assert.equal(X.parseVal('＜2.0（1.1）').kind, 'lt');
});

test('#9 測站歸入時同一天數值不同：異常檢查寫出兩站的值與保留哪一個', () => {
  const r = { pid: 'p', cat: '工區放流水', st: '甲站', iso: '2026-01-01', dl: '115.01.01', note: '', item: 'pH', unit: '', raw: '7.0', src: '季報', k: 'p|工區放流水|甲站|2026-01-01||pH' };
  const c = { k: r.k, cat: r.cat, old: '7.5', oldSrc: '月報', raw: '7.0', src: '季報', how: 'merge', from: '乙站', to: '甲站' };
  const a = Co.anomalies([r], [], { conflicts: [c] }).filter(x => x.type === 'conflict');
  assert.equal(a.length, 1);
  assert.match(a[0].msg, /「乙站」歸入「甲站」/);
  assert.match(a[0].msg, /目前用「甲站」的值/);
});

test('#17 兩站在相同日期的數值全部一樣：列入「數值完全一樣的測站」，不再重複列「名稱很像」', () => {
  const mk = (st, iso, item, v) => ({ pid: 'p', cat: '營建噪音振動', st, iso, dl: iso, note: '', item, unit: '', raw: v, src: 'x', k: st + iso + item });
  const recs = [];
  [['2026-09-01', '60.1', '73.2', '36.3'], ['2026-09-21', '60.3', '71.2', '35.2']].forEach(([d, a, b, c]) => {
    ['北岸工區周界', '工區周界(北岸)'].forEach(st => { recs.push(mk(st, d, 'Leq', a), mk(st, d, 'Lmax', b), mk(st, d, 'Lveq10', c)); });
  });
  recs.push(mk('工區周界', '2026-09-01', 'Leq', '60.1'), mk('工區周界', '2026-09-01', 'Lmax', '70'), mk('工區周界', '2026-09-01', 'Lveq10', '36.3'));
  const an = Co.anomalies(recs, [], {});
  const same = an.filter(a => a.type === 'sameval').map(a => a.names.join('/'));
  assert.deepEqual(same, ['北岸工區周界/工區周界(北岸)']);
  assert.match(an.find(a => a.type === 'sameval').msg, /115\.09\.01、115\.09\.21/);
  assert.ok(!an.some(a => a.type === 'similar' && a.names.join('/') === '北岸工區周界/工區周界(北岸)'));
  // 只有 1、2 個數值一樣不提醒（避免巧合）
  const few = [mk('甲', '2026-01-01', 'pH', '7.0'), mk('乙', '2026-01-01', 'pH', '7.0'), mk('甲', '2026-01-01', 'SS', 'ND'), mk('乙', '2026-01-01', 'SS', 'ND')];
  assert.equal(Co.anomalies(few, [], {}).filter(a => a.type === 'sameval').length, 0);
});

test('#18 沒有數值的格子：佔位文字與無測值分類、ND 同站同測項合成一則、等待補上不算異常', () => {
  ['－', '-', '—', '－－', '–'].forEach(s => assert.equal(X.parseVal(s).sym, '破折號', s));
  assert.equal(X.parseVal('/').cls, 'ph'); assert.equal(X.parseVal('＊').sym, '＊'); assert.equal(X.parseVal('無').cls, 'ph');
  assert.equal(X.parseVal('分析中').cls, 'ph'); assert.equal(X.parseVal('待補').cls, 'ph');
  assert.equal(X.parseVal('NA').cls, 'na'); assert.equal(X.parseVal('N/A').sym, 'NA'); assert.equal(X.parseVal('未檢測').sym, '未檢測');
  assert.equal(X.parseVal('ND').kind, 'nd'); assert.equal(X.parseVal('').cls, undefined);
  const mk = (st, iso, item, v, extra) => Object.assign({ pid: 'p', cat: '河川水', st, iso, dl: iso, note: '', item, unit: '', raw: v, src: 'x', k: [st, iso, item].join('|') }, extra || {});
  const recs = [mk('甲', '2026-07-01', 'SS', '分析中'), mk('甲', '2026-07-01', 'pH', 'NA'), mk('甲', '2026-07-01', '氨氮', 'ND'), mk('甲', '2026-08-01', '氨氮', 'ND'), mk('甲', '2026-08-01', 'SS', '/', { pending: 1 }), mk('甲', '2026-08-01', 'pH', '7.1')];
  const an = Co.anomalies(recs, [], {});
  assert.deepEqual(an.filter(a => a.type === 'ph').map(a => a.sym), ['分析中']);
  assert.deepEqual(an.filter(a => a.type === 'na').map(a => a.sym).sort(), ['NA', 'ND']);
  assert.equal(an.find(a => a.sym === 'ND').recs.length, 2);
  const p = an.filter(a => a.type === 'pending'); assert.equal(p.length, 1); assert.equal(p[0].level, 'info');
  const ok = {}; ok[an.find(a => a.sym === 'ND').id] = 1;
  const an2 = Co.anomalies(recs.concat([mk('甲', '2026-09-01', '氨氮', 'ND')]), [], { ok });
  assert.ok(!an2.some(a => a.sym === 'ND'), '確認一次後這站這測項之後的 ND 不再提醒');
});

test('#19 「備註」欄不是監測項目，不匯入', () => {
  const t = tbl([['位置', '時間', 'pH', '懸浮固體', '備註'], ['上游', '115.07.10', '7.8', '12', '－'], ['下游', '115.07.10', '7.7', '15', '雨天'], ['上游', '115.08.10', '7.6', '10', '－']], '表2-5 大安溪河川水監測結果');
  const ds = X.extractTable(t, {});
  assert.ok(ds);
  assert.ok(!ds.recs.some(r => r.item === '備註'), ds.recs.map(r => r.item).join(','));
  assert.equal(ds.recs.length, 6);
});

test('#28 浮動表格：標題段落寫在表格後面時，改用後面的「表 x-x」', () => {
  const P = t => '<w:p><w:r><w:t>' + t + '</w:t></w:r></w:p>';
  const T = (fl, c) => '<w:tbl><w:tblPr>' + (fl ? '<w:tblpPr w:vertAnchor="text" w:tblpY="500"/>' : '') + '</w:tblPr><w:tr><w:tc>' + P(c) + '</w:tc></w:tr></w:tbl>';
  const xml = '<w:document><w:body>' +
    P('表9-1 甲站噪音監測結果') + T(false, 'a') +            // 一般表格，標題在前
    P('說明文字') + T(true, 'b') + P('表9-2 乙站噪音監測結果') + // 浮動表格，標題在後
    P('表9-3 丙河川水質監測結果') + T(true, 'c') + P('表9-4 丁河川水質監測結果') + T(true, 'd') + // 浮動、標題在前（後面那段是下一張的）
    '</w:body></w:document>';
  const tabs = D.parseDocxXml(xml);
  assert.deepEqual(tabs.map(t => t.caption), ['表9-1 甲站噪音監測結果', '表9-2 乙站噪音監測結果', '表9-3 丙河川水質監測結果', '表9-4 丁河川水質監測結果']);
});

test('#29 標準值的註腳記號不當成數值', () => {
  assert.deepEqual(X.stdSeason('35/38註2', '水溫').map(v => [v.lines[0], v.m1, v.m2]), [[38, 5, 9], [35, 10, 4]]);
  assert.deepEqual(X.stdSeason('38/35 (註1)', '水溫').map(v => v.lines[0]), [38, 35]);
  assert.deepEqual(X.stdLines('30註3'), [30]);
  assert.deepEqual(X.stdLines('6.0~9.0註1'), [6, 9]);
  assert.equal(X.stdMode('6.0~9.0註1', 'pH'), 'range');
  assert.deepEqual(X.stdLines('100'), [100]);
});

test('#32 測站自己的季節性標準只取代重疊月份的全部測站標準', () => {
  const S = [{ cat: '放', st: '甲站', item: '水溫', lines: [38], m1: 5, m2: 9, text: '38' }, { cat: '放', st: '*', item: '水溫', lines: [35], m1: 10, m2: 4, text: '35' },
    { cat: '放', st: '甲站', item: '懸浮固體', lines: [30], text: '30' }, { cat: '放', st: '*', item: '懸浮固體', lines: [50], text: '50' }];
  assert.deepEqual(Co.stdsFor(S, '放', '甲站', '水溫', '2026-02-13').map(s => s.text), ['35']);
  assert.deepEqual(Co.stdsFor(S, '放', '甲站', '水溫', '2025-07-08').map(s => s.text), ['38']);
  assert.deepEqual(Co.stdsFor(S, '放', '甲站', '懸浮固體').map(s => s.text), ['30'], '全年都重疊：仍只用測站自己的');
  assert.deepEqual(Co.stdsFor(S, '放', '乙站', '水溫').map(s => s.text), ['35']);
});

test('#33 Y 軸範圍可依測項自訂（只填上限或下限也可以），Excel 圖表一起套用', () => {
  const spec = { kind: 'station', title: 'pH', item: 'pH', unit: '', cats: ['a', 'b'], series: [{ name: '甲', values: [{ num: 7.2, raw: '7.2' }, { num: 15, raw: '15' }] }], stdLines: [{ v: 6 }, { v: 9 }] };
  const auto = CH.range(spec, { std: true });
  assert.ok(auto.max >= 15 && !auto.fixed);
  const both = CH.range(spec, { std: true, yRange: { pH: { min: 0, max: 14 } } });
  assert.equal(both.min, 0); assert.equal(both.max, 14); assert.equal(both.ticks[0], 0); assert.equal(both.ticks[both.ticks.length - 1], 14);
  const onlyMax = CH.range(spec, { std: true, yRange: { pH: { min: null, max: 10 } } });
  assert.equal(onlyMax.min, 0); assert.equal(onlyMax.max, 10);
  const onlyMin = CH.range(spec, { std: true, zero: false, yRange: { pH: { min: 5, max: null } } });
  assert.equal(onlyMin.min, 5); assert.ok(onlyMin.max >= 15);
  const bad = CH.range(spec, { std: true, yRange: { pH: { min: 10, max: 5 } } });
  assert.ok(!bad.fixed, '下限 ≥ 上限：不套用');
  const other = CH.range(spec, { std: true, yRange: { 水溫: { min: 0, max: 50 } } });
  assert.ok(!other.fixed, '別的測項的設定不影響');
  const xml = CH.barChartXml({ spec, catRef: "'s'!$A$2:$A$3", series: [{ nameRef: "'s'!$B$1", valRef: "'s'!$B$2:$B$3" }], stdSeries: [], yRange: { pH: { min: 0, max: 14 } } });
  assert.ok(/<c:valAx><c:axId val="5002"\/><c:scaling><c:orientation val="minMax"\/><c:max val="14"\/><c:min val="0"\/><\/c:scaling>/.test(xml), xml.slice(xml.indexOf('<c:valAx>'), xml.indexOf('<c:valAx>') + 160));
  const xml2 = CH.barChartXml({ spec, catRef: "'s'!$A$2:$A$3", series: [{ nameRef: "'s'!$B$1", valRef: "'s'!$B$2:$B$3" }], stdSeries: [] });
  assert.ok(/<c:valAx><c:axId val="5002"\/><c:scaling><c:orientation val="minMax"\/><c:min val="0"\/><\/c:scaling>/.test(xml2), '沒設定時和以前一樣');
});

test('#33b 報告帶入的標準值依報告期間自動分段（A→B→A→C、亂序匯入、修正版、同一天兩份不同）', () => {
  const V = t => [{ text: t, lines: [+t], mode: 'max' }];
  const ob = (src, d1, d2, t, at) => ({ cat: '噪', st: '甲', item: 'Leq', d1, d2, at, src, vs: V(t) });
  let obs = [ob('三.doc', '2025-07-10', '2025-09-20', '72', 1), ob('一.doc', '2025-01-10', '2025-03-20', '72', 2), ob('二.doc', '2025-04-10', '2025-06-20', '67', 3), ob('四.doc', '2025-10-10', '2025-12-20', '70', 4)];
  let r = Co.deriveStds(obs);
  assert.deepEqual(r.stds.map(s => [s.text, s.from, s.to]), [['72', '', '2025-04-09'], ['67', '2025-04-10', '2025-07-09'], ['72', '2025-07-10', '2025-10-09'], ['70', '2025-10-10', '']]);
  assert.equal(r.conflicts.length, 0);
  const S = r.stds.map(s => Object.assign({ by: 'auto' }, s));
  assert.deepEqual(['2025-02-01', '2025-05-01', '2025-08-01', '2025-11-01'].map(d => Co.stdFor(S, '噪', '甲', 'Leq', d).text), ['72', '67', '72', '70']);
  obs = obs.concat([ob('二修正.doc', '2025-04-10', '2025-06-20', '70', 5)]);
  r = Co.deriveStds(obs);
  assert.deepEqual(r.stds.map(s => s.text), ['72', '70', '72', '70'], '後匯入的修正版取代');
  assert.equal(r.conflicts.length, 1); assert.equal(r.conflicts[0].old, '67'); assert.equal(r.conflicts[0].now, '70');
  // 相鄰同值合併
  r = Co.deriveStds([ob('a', '2025-01-01', '2025-01-01', '72', 1), ob('b', '2025-04-01', '2025-04-01', '72', 2)]);
  assert.deepEqual(r.stds.map(s => [s.text, s.from, s.to]), [['72', '', '']]);
  // 季節性（水溫 5～9 月 38、10～4 月 35）兩筆一起分段
  const W = [{ text: '38', lines: [38], mode: 'max', m1: 5, m2: 9 }, { text: '35', lines: [35], mode: 'max', m1: 10, m2: 4 }];
  r = Co.deriveStds([{ cat: '放', st: '甲', item: '水溫', d1: '2025-02-01', d2: '2025-02-01', at: 1, src: 'a', vs: W }]);
  assert.deepEqual(r.stds.map(s => [s.text, s.m1, s.m2]), [['38', 5, 9], ['35', 10, 4]]);
});

test('#34/#35 自己設定的優先於報告帶入；自己設定的兩筆期間重疊會提醒', () => {
  const auto = { cat: '噪', st: '甲', item: 'Leq', lines: [72], text: '72', by: 'auto', k: 'a' };
  const user = { cat: '噪', st: '甲', item: 'Leq', lines: [67], text: '67', by: 'user', from: '2025-04-01', k: 'u' };
  assert.deepEqual(Co.stdsFor([auto, user], '噪', '甲', 'Leq', '2025-02-01').map(s => s.text), ['72'], '自己設定的期間外仍用報告帶入');
  assert.deepEqual(Co.stdsFor([auto, user], '噪', '甲', 'Leq', '2025-06-01').map(s => s.text), ['67']);
  assert.equal(Co.stdOverlaps([auto, user]).length, 0, '自己設定取代報告帶入是預期的，不提醒');
  const user2 = { cat: '噪', st: '甲', item: 'Leq', lines: [70], text: '70', by: 'user', k: 'u2' };
  assert.equal(Co.stdOverlaps([auto, user, user2]).length, 1);
  const an = Co.anomalies([], [auto, user, user2], {});
  assert.equal(an.filter(a => a.type === 'stdover').length, 1);
});

test('#37 標準線依判定方式上色：上限紅、下限藍、範圍下藍上紅；Excel 一致', () => {
  const recs = ['2025-01-15', '2025-02-15'].map((d, i) => ({ k: 'r' + i, cat: '河', st: '甲', item: 'x', iso: d, dl: d, raw: '5', unit: '' }));
  const mk = (text, lines, mode) => [{ cat: '河', st: '甲', item: 'x', lines, text, mode, by: 'auto', k: 'k' + text }];
  const b = (stds) => Co.buildCharts(recs, stds, { cat: '河', stations: ['甲'], items: ['x'], mode: 'station', xmode: 'date' })[0].stdLines.map(l => l.v + ':' + l.bound);
  assert.deepEqual(b(mk('30', [30], 'max')), ['30:hi']);
  assert.deepEqual(b(mk('≧2', [2], 'min')), ['2:lo']);
  assert.deepEqual(b(mk('6~9', [6, 9], 'range')), ['6:lo', '9:hi']);
  assert.equal(CH.stdColor({ bound: 'lo' }), '#1238A6'); assert.equal(CH.stdColor({ bound: 'hi' }), '#E03131');
  const spec = { kind: 'station', title: 'x', item: 'x', unit: '', cats: ['a'], series: [{ name: '甲', values: [{ num: 5 }] }], stdLines: [] };
  const xml = CH.barChartXml({ spec, catRef: "'s'!$A$2:$A$2", series: [{ nameRef: "'s'!$B$1", valRef: "'s'!$B$2:$B$2" }], stdSeries: [{ name: '標準值 6', color: '1238A6', vals: [6], nameRef: "'s'!$Z$4", valRef: "'s'!$AA$4:$AA$4" }, { name: '標準值 9', vals: [9], nameRef: "'s'!$Z$5", valRef: "'s'!$AA$5:$AA$5" }] });
  assert.ok(/srgbClr val="1238A6"/.test(xml) && /srgbClr val="E03131"/.test(xml));
});

test('#39/#40 拼圖分頁：第 3 種依測站分組、第 4 種全部一組；放不下時分成第 2 張', () => {
  const sp = (st, it) => ({ kind: 'station', station: st, title: it });
  const specs = [];
  ['甲', '乙'].forEach(st => { for (let i = 0; i < 10; i++) specs.push(sp(st, 'i' + i)); });
  const pg = CH.gridPages(specs, 2, 4, s => s.station);
  assert.deepEqual(pg.map(p => [p.key, p.page, p.pages, p.idx.length]), [['甲', 1, 2, 8], ['甲', 2, 2, 2], ['乙', 1, 2, 8], ['乙', 2, 2, 2]]);
  assert.deepEqual(pg[1].idx, [8, 9]);
  const pg4 = CH.gridPages(specs.slice(0, 5), 3, 2, null);
  assert.deepEqual(pg4.map(p => [p.page, p.pages, p.idx.length]), [[1, 1, 5]]);
  assert.equal(CH.gridPages(specs, 1, 1, null).length, 20);
});

test('#52 上下標：PM、化學式、NOx 下標，m3 上標；測站名稱與非化學式不變', () => {
  const f = (t, pl) => CH.richSegs(t, pl).map(g => g.m === 'n' ? g.t : g.m === 'sub' ? '_{' + g.t + '}' : '^{' + g.t + '}').join('');
  assert.equal(f('PM2.5 24小時值'), 'PM_{2.5} 24小時值');
  assert.equal(f('SO2 小時平均值'), 'SO_{2} 小時平均值');
  assert.equal(f('NOx 日平均值'), 'NO_{x} 日平均值');
  assert.equal(f('O3 8小時平均值'), 'O_{3} 8小時平均值');
  assert.equal(f('NH3-N'), 'NH_{3}-N');
  assert.equal(f('PM10 (μg/m3)'), 'PM_{10} (μg/m^{3})');
  ['CO 8小時平均值', 'pH值', 'TSP 24小時值', 'A1', '水深10m第2點', 'LED', 'Lab'].forEach(t => assert.equal(f(t), t));
  // #55 噪音、振動、BOD5（使用者 2026-11-09 裁示）
  assert.equal(f('Leq'), 'L_{eq}'); assert.equal(f('Lmax夜'), 'L_{max}夜'); assert.equal(f('L日'), 'L_{日}');
  assert.equal(f('LV10日'), 'L_{V10}日'); assert.equal(f('L90'), 'L_{90}'); assert.equal(f('生化需氧量(BOD5)'), '生化需氧量(BOD_{5})');
  assert.equal(f('B2測站　PM10', ['B2測站']), 'B2測站　PM_{10}');
});

test('#49 各測站並列：顏色依測站在全部測站中的順序固定（某測項少一站時不往前移）', () => {
  const recs = [['甲', 'a'], ['乙', 'a'], ['丙', 'a'], ['甲', 'b'], ['丙', 'b']].map(([st, it], i) => ({ k: 'r' + i, cat: 'c', st, item: it, iso: '2025-01-15', dl: '114.01', raw: '5', unit: '' }));
  const ch = Co.buildCharts(recs, [], { cat: 'c', stations: ['甲', '乙', '丙'], items: ['a', 'b'], mode: 'item', xmode: 'date' });
  assert.deepEqual(ch[1].series.map(s => s.name + s.ci), ['甲0', '丙2']);
  const xml = CH.barChartXml({ spec: ch[1], catRef: "'s'!$A$2:$A$2", series: ch[1].series.map((s, i) => ({ nameRef: "'s'!$B$1", valRef: "'s'!$B$2:$B$2" })), stdSeries: [] });
  assert.ok(xml.indexOf(CH.PALETTE[2].slice(1)) > 0, '丙用第 3 個顏色');
});

test('#46/#47/#50 拼圖：圖例共用時取各格測站聯集、依顏色順序；隱藏選項不影響分頁', () => {
  const sp = (names) => ({ kind: 'item', title: 'x', series: names.map(([n, ci]) => ({ name: n, ci, values: [] })) });
  assert.deepEqual(CH.legendItems([sp([['甲', 0], ['丙', 2]]), sp([['乙', 1], ['甲', 0]])]).map(i => i.name), ['甲', '乙', '丙']);
  assert.deepEqual(CH.legendItems([{ kind: 'station', series: [{ name: 'a', values: [] }] }]), [], '第 3 種單一測站不畫圖例');
});

test('#59 折線圖：前 12 站實線、第 13 站起虛線；Excel 輸出 lineChart、標記與線型一致', () => {
  const st = (ci) => CH.lineStyleOf({ ci }, ci, true);
  assert.deepEqual([st(0).xlDash, st(11).xlDash, st(12).xlDash, st(18).xlDash], ['solid', 'solid', 'sysDash', 'sysDot']);
  assert.notEqual(st(0).marker, st(1).marker);
  const spec = { kind: 'item', title: 'x', item: 'x', unit: '', cats: ['a', 'b'], series: [{ name: '甲', ci: 0, values: [{ num: 5 }, null] }, { name: '乙', ci: 12, values: [{ num: 3 }, { num: 4 }] }], stdLines: [] };
  const ref = { nameRef: "'s'!$B$1", valRef: "'s'!$B$2:$B$3" };
  const xml = CH.barChartXml({ spec, catRef: "'s'!$A$2:$A$3", series: [ref, ref], stdSeries: [], type: 'line' });
  assert.ok(/<c:lineChart>/.test(xml) && !/<c:barChart>/.test(xml));
  assert.ok(/prstDash val="sysDash"/.test(xml) && /symbol val="circle"/.test(xml) && /dispBlanksAs val="gap"/.test(xml));
  const bar = CH.barChartXml({ spec, catRef: "'s'!$A$2:$A$3", series: [ref, ref], stdSeries: [] });
  assert.ok(/<c:barChart>/.test(bar), '預設仍是長條圖');
});

test('#60 離子：電荷上標、多原子離子最後一位是電荷；NO3-N 的 -N 不算電荷', () => {
  const f = (t) => CH.richSegs(t).map(g => g.m === 'n' ? g.t : g.m === 'sub' ? '_{' + g.t + '}' : '^{' + g.t + '}').join('');
  assert.equal(f('SO42-'), 'SO_{4}^{2-}');
  assert.equal(f('硫酸鹽(SO42-)'), '硫酸鹽(SO_{4}^{2-})');
  assert.equal(f('PO43-'), 'PO_{4}^{3-}');
  assert.equal(f('NO3-'), 'NO_{3}^{-}');
  assert.equal(f('NH4+'), 'NH_{4}^{+}');
  assert.equal(f('Ca2+'), 'Ca^{2+}');
  assert.equal(f('Cl-'), 'Cl^{-}');
  assert.equal(f('NO3-N'), 'NO_{3}-N');
  assert.equal(f('NH3-N'), 'NH_{3}-N');
  ['A-1站', 'B2-3', 'CO 8小時平均值'].forEach(t => assert.equal(f(t), t));
});

/* ---------- v1.0.21（#66）施工階段：備註拆分、區間、兩層類別軸 ---------- */

test('#66 備註拆成施工階段與其他；只有 8 個階段字樣會被拆出來', () => {
  assert.deepEqual(Co.splitNote('施工前 平日'), { phase: '施工前', rest: '平日' });
  assert.deepEqual(Co.splitNote('施工期間 假日'), { phase: '施工期間', rest: '假日' });
  assert.deepEqual(Co.splitNote('施工期間'), { phase: '施工期間', rest: '' });
  assert.deepEqual(Co.splitNote('假日'), { phase: '', rest: '假日' });
  assert.deepEqual(Co.splitNote(''), { phase: '', rest: '' });
  assert.deepEqual(Co.splitNote(null), { phase: '', rest: '' });
  assert.deepEqual(Co.splitNote('營運期間 漲潮'), { phase: '營運期間', rest: '漲潮' });
  assert.deepEqual(Co.splitNote('施工中、第 2 次'), { phase: '施工中', rest: '第 2 次' });
  // 「施工期間」要先於「施工前」比對到，不可以拆成「施工」＋「期間」
  assert.equal(Co.splitNote('施工期間').rest, '');
  // 不是階段的字不可被拆走
  assert.deepEqual(Co.splitNote('背景值'), { phase: '', rest: '背景值' });
});

test('#66 連續相同的階段併成一段；中斷後各自成段；完全沒有階段回傳空陣列', () => {
  assert.deepEqual(Co.phaseSpans(['施工前', '施工期間', '施工期間']),
    [{ txt: '施工前', i0: 0, i1: 0 }, { txt: '施工期間', i0: 1, i1: 2 }]);
  assert.deepEqual(Co.phaseSpans(['施工期間', '', '施工期間']),
    [{ txt: '施工期間', i0: 0, i1: 0 }, { txt: '施工期間', i0: 2, i1: 2 }]);
  assert.deepEqual(Co.phaseSpans(['', '', '']), []);
  assert.deepEqual(Co.phaseSpans([]), []);
});

test('#66 趨勢圖：階段不寫在日期後面、改成區間；其他備註照樣寫在括號裡', () => {
  const recs = [
    { cat: '噪音振動', st: 'A站', iso: '2024-10-25', dl: '113.10.25', note: '施工前 平日', item: 'L日', raw: '61.4', unit: 'dB(A)' },
    { cat: '噪音振動', st: 'A站', iso: '2024-10-26', dl: '113.10.26', note: '施工前 假日', item: 'L日', raw: '62.0', unit: 'dB(A)' },
    { cat: '噪音振動', st: 'A站', iso: '2025-09-29', dl: '114.09.29', note: '施工期間 假日', item: 'L日', raw: '60.3', unit: 'dB(A)' },
    { cat: '噪音振動', st: 'A站', iso: '2025-09-30', dl: '114.09.30', note: '施工期間 平日', item: 'L日', raw: '61.3', unit: 'dB(A)' }
  ];
  const o = { cat: '噪音振動', period: {}, stations: ['A站'], items: ['L日'], mode: 'station', xmode: 'date' };
  const c = Co.buildCharts(recs, [], Object.assign({ noteInLabel: 'auto' }, o))[0];
  assert.deepEqual(c.cats, ['113.10.25(平日)', '113.10.26(假日)', '114.09.29(假日)', '114.09.30(平日)']);
  assert.deepEqual(c.phases, [{ txt: '施工前', i0: 0, i1: 1 }, { txt: '施工期間', i0: 2, i1: 3 }]);
  // 關掉備註：日期後面什麼都不加，區間照舊
  const c2 = Co.buildCharts(recs, [], Object.assign({ noteInLabel: 'no' }, o))[0];
  assert.deepEqual(c2.cats, ['113.10.25', '113.10.26', '114.09.29', '114.09.30']);
  assert.deepEqual(c2.phases, c.phases);
});

test('#66 只有施工階段、沒有其他備註時，日期後面不會多出空括號', () => {
  const recs = [
    { cat: '空氣品質', st: 'A站', iso: '2024-10-24', dl: '113.10.24', note: '施工前', item: 'TSP', raw: '42' },
    { cat: '空氣品質', st: 'A站', iso: '2024-12-16', dl: '113.12.16', note: '施工期間', item: 'TSP', raw: '27' }
  ];
  const c = Co.buildCharts(recs, [], { cat: '空氣品質', period: {}, stations: ['A站'], items: ['TSP'], mode: 'station', xmode: 'date', noteInLabel: 'auto' })[0];
  assert.deepEqual(c.cats, ['113.10.24', '113.12.16']);
  assert.deepEqual(c.phases, [{ txt: '施工前', i0: 0, i1: 0 }, { txt: '施工期間', i0: 1, i1: 1 }]);
});

test('#66 各站並列（每測項一張）：同一格各站階段不同時不標那一段', () => {
  const recs = [
    { cat: '空氣品質', st: 'A站', iso: '2024-10-24', dl: '113.10.24', note: '施工前', item: 'TSP', raw: '42' },
    { cat: '空氣品質', st: 'B站', iso: '2024-10-24', dl: '113.10.24', note: '施工期間', item: 'TSP', raw: '40' },
    { cat: '空氣品質', st: 'A站', iso: '2024-12-16', dl: '113.12.16', note: '施工期間', item: 'TSP', raw: '27' },
    { cat: '空氣品質', st: 'B站', iso: '2024-12-16', dl: '113.12.16', note: '施工期間', item: 'TSP', raw: '28' }
  ];
  const c = Co.buildCharts(recs, [], { cat: '空氣品質', period: {}, stations: ['A站', 'B站'], items: ['TSP'], mode: 'item', xmode: 'date', noteInLabel: 'auto' })[0];
  assert.deepEqual(c.cats, ['113.10.24', '113.12.16']);
  assert.deepEqual(c.phases, [{ txt: '施工期間', i0: 1, i1: 1 }], '第一格兩站階段不同，不標');
});

test('#66 Excel：有階段用兩層類別軸、沒有階段維持單層', () => {
  const spec = { kind: 'station', title: 'TSP', unit: '', cats: ['113.10.24', '113.12.16', '114.02.15'], series: [{ name: 'A站', values: [{ raw: '42', num: 42 }, { raw: '27', num: 27 }, { raw: '29', num: 29 }] }], stdLines: [] };
  const ref = { nameRef: "'s'!$C$1", valRef: "'s'!$C$2:$C$4" };
  const two = CH.barChartXml({ spec: spec, catRef: "'s'!$A$2:$B$4", catPhases: ['施工前', '施工期間', ''], series: [ref], stdSeries: [] });
  assert.ok(/<c:multiLvlStrRef>/.test(two), '應使用兩層類別軸');
  assert.equal((two.match(/<c:lvl>/g) || []).length, 2 * 1, '內層日期＋外層階段共兩層');
  assert.ok(two.indexOf('113.10.24') < two.indexOf('施工前'), '內層（日期）要排在外層（階段）前面');
  assert.ok(/noMultiLvlLbl val="0"/.test(two), '類別軸要允許多層標籤');
  const one = CH.barChartXml({ spec: spec, catRef: "'s'!$A$2:$A$4", catPhases: null, series: [ref], stdSeries: [] });
  assert.ok(!/<c:multiLvlStrRef>/.test(one) && /<c:strRef>/.test(one), '沒有階段時維持單層');
  const none = CH.barChartXml({ spec: spec, catRef: "'s'!$A$2:$A$4", catPhases: ['', '', ''], series: [ref], stdSeries: [] });
  assert.ok(!/<c:multiLvlStrRef>/.test(none), '階段全為空白時也維持單層');
});

test('#69 測站順序：各測站並列時，系列與配色順序照 o.stations', () => {
  const recs = [];
  ['A站', 'B站', 'C站'].forEach(st => ['2024-10-24', '2024-12-16'].forEach((iso, i) =>
    recs.push({ cat: '空氣品質', st, iso, dl: iso, note: '', item: 'TSP', raw: String(30 + i) })));
  const o = { cat: '空氣品質', period: {}, items: ['TSP'], mode: 'item', xmode: 'date', noteInLabel: 'auto' };
  const a = Co.buildCharts(recs, [], Object.assign({ stations: ['A站', 'B站', 'C站'] }, o))[0];
  const b = Co.buildCharts(recs, [], Object.assign({ stations: ['C站', 'B站', 'A站'] }, o))[0];
  assert.deepEqual(a.series.map(s => s.name), ['A站', 'B站', 'C站']);
  assert.deepEqual(b.series.map(s => s.name), ['C站', 'B站', 'A站']);
  assert.deepEqual(a.series.map(s => s.ci), [0, 1, 2]);
  assert.deepEqual(b.series.map(s => s.ci), [0, 1, 2], '配色跟著順序走：排第一的拿第一個顏色');
  // 每站每測項各一張時，出圖先後也照順序
  const sa = Co.buildCharts(recs, [], Object.assign({}, o, { stations: ['C站', 'A站', 'B站'], mode: 'station' }));
  assert.deepEqual(sa.map(c => c.station), ['C站', 'A站', 'B站']);
});

test('#75 季節性標準：線分段正確，移到說明列的文字要寫出適用月份', () => {
  const recs = [];
  // 虛構：每月 1 筆，跨 113.05～114.04，夏季標準 38、冬季標準 35
  ['2024-05-10', '2024-07-10', '2024-09-10', '2024-10-10', '2024-12-10', '2025-02-10', '2025-04-10', '2025-06-10']
    .forEach((iso, i) => recs.push({ cat: '工區放流水', st: '甲站', iso, dl: iso, note: '', item: '水溫', raw: String(25 + i) }));
  const stds = [
    { cat: '工區放流水', st: '甲站', item: '水溫', text: '38', lines: [38], mode: 'max', m1: 5, m2: 9 },
    { cat: '工區放流水', st: '甲站', item: '水溫', text: '35', lines: [35], mode: 'max', m1: 10, m2: 4 }
  ];
  const ch = Co.buildCharts(recs, stds, { cat: '工區放流水', period: {}, stations: ['甲站'], items: ['水溫'], mode: 'station', xmode: 'date', noteInLabel: 'auto' })[0];
  // 每個日期只會被一條標準線蓋到，而且是正確的那一條（5～9 月＝38，10～翌年 4 月＝35）
  ch.series[0].values.forEach((v, i) => {
    const m = +v.iso.slice(5, 7), want = m >= 5 && m <= 9 ? 38 : 35;
    const got = ch.stdLines.filter(l => i >= l.i0 && i <= l.i1).map(l => l.v);
    assert.deepEqual(got, [want], v.iso + ' 應套用 ' + want);
  });
  // 線旁邊的文字不寫期間，但移到上方說明列時要寫出月份，否則分不出哪條是哪個月
  const p = {}; ch.stdLines.forEach(l => { p[l.v] = l.period; });
  assert.equal(p[38], '5～9月');
  assert.equal(p[35], '10～翌年4月');
  // 全年標準不受影響
  const all = Co.buildCharts(recs, [{ cat: '工區放流水', st: '甲站', item: '水溫', text: '40', lines: [40], mode: 'max' }],
    { cat: '工區放流水', period: {}, stations: ['甲站'], items: ['水溫'], mode: 'station', xmode: 'date', noteInLabel: 'auto' })[0];
  assert.equal(all.stdLines[0].period, '');
});

test('#77 季節性標準：Excel 圖例要連適用月份一起寫', async () => {
  global.self = global; global.window = global;
  const ExcelJS = require('../vendor/exceljs.min.js'), JSZip = require('../vendor/jszip.min.js');
  const XO = require('../js/xlsxout.js');
  const recs = [];
  ['2024-06-10', '2024-08-10', '2024-11-10', '2025-01-10'].forEach((iso, i) =>
    recs.push({ cat: '工區放流水', st: '甲站', iso, dl: iso, note: '', item: '水溫', raw: String(25 + i) }));
  const stds = [
    { cat: '工區放流水', st: '甲站', item: '水溫', text: '38', lines: [38], mode: 'max', m1: 5, m2: 9 },
    { cat: '工區放流水', st: '甲站', item: '水溫', text: '35', lines: [35], mode: 'max', m1: 10, m2: 4 }
  ];
  const ch = Co.buildCharts(recs, stds, { cat: '工區放流水', period: {}, stations: ['甲站'], items: ['水溫'], mode: 'station', xmode: 'date', noteInLabel: 'auto' });
  const blob = await XO.build(ExcelJS, JSZip, { project: 'T', cat: '工區放流水', periodText: '全部', tables: [], charts: ch, mode: 'station', std: true, zero: false, yRange: {}, stdSites: false, chartType: 'bar', phase: true });
  const buf = Buffer.isBuffer(blob) ? blob : Buffer.from(await new Response(blob).arrayBuffer());
  const z = await JSZip.loadAsync(buf);
  let xml = '';
  for (const f of Object.keys(z.files)) if (/worksheets\/sheet\d+\.xml$/.test(f)) xml += await z.file(f).async('string');
  assert.ok(/標準值 38（5～9月）/.test(xml), '圖例要寫出 5～9月');
  assert.ok(/標準值 35（10～翌年4月）/.test(xml), '圖例要寫出 10～翌年4月');
  assert.ok(/翌年/.test(xml) && /MONTH\(/.test(xml), '月份要用公式算，改標準值設定表會跟著變');
});

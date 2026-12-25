/**
 * 棚卸照合アプリの自動テスト（Node.js 18 以上。追加のインストールは不要）
 *
 *   node 棚卸し/test/tanaoroshi.test.js
 *
 * Tanaoroshi.gs をそのまま読み込み、スプレッドシート・Drive・Docs を模した環境で動かす。
 * 模擬環境は安全側に厳しくしてある：
 *   - = + - @ で始まる文字列は、セルの書式に関係なく数式として扱う（' が付いていれば文字列）
 *   - 書式なしテキストでないセルでは、数字だけの文字列を数値に変える（先頭の0が消える）
 *   - 末尾に追加した行は、上の行の書式を引き継がない
 */
'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');

const DIR = path.join(__dirname, '..');
const CODE = fs.readFileSync(path.join(DIR, 'Tanaoroshi.gs'), 'utf8');
const PANEL = fs.readFileSync(path.join(DIR, 'Panel.html'), 'utf8');
const MANIFEST = JSON.parse(fs.readFileSync(path.join(DIR, 'appsscript.json'), 'utf8'));
const file = rel => fs.readFileSync(path.join(DIR, rel));
const plain = v => JSON.parse(JSON.stringify(v)); // vm の中で作られた配列を比較できる形にする

// ───────────── スプレッドシートの模擬 ─────────────

const DANGEROUS = /^\s*[=+\-@＝＋－＠]/;

function parseInput(v, format) {
  if (typeof v !== 'string') return { value: v === null || v === undefined ? '' : v };
  if (v.startsWith("'")) return { value: v.slice(1) };
  if (DANGEROUS.test(v) && !/^[+-]?\d+(\.\d+)?$/.test(v)) return { value: '#ERROR!', formula: v };
  if (format !== '@' && /^-?\d+(\.\d+)?$/.test(v)) return { value: Number(v) };
  return { value: v };
}

class MockRange {
  constructor(sheet, row, col, nr, nc) {
    if (nr < 1 || nc < 1) throw new Error('行数と列数は1以上にしてください');
    if (row < 1 || col < 1 || row + nr - 1 > sheet.maxRows || col + nc - 1 > sheet.maxCols) {
      throw new Error(`範囲がシートの外です: ${sheet.name} R${row}C${col} ${nr}x${nc}（最大 ${sheet.maxRows} 行）`);
    }
    Object.assign(this, { sheet, row, col, nr, nc });
  }
  each(fn) {
    for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) fn(this.sheet.cell(this.row + i, this.col + j), i, j);
    return this;
  }
  checkShape(values) {
    if (values.length !== this.nr || values.some(r => r.length !== this.nc)) {
      throw new Error('データの行数または列数が範囲と一致しません');
    }
  }
  setValues(values) {
    this.checkShape(values);
    return this.each((c, i, j) => { Object.assign(c, { formula: null }, parseInput(values[i][j], c.format)); });
  }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      out.push([]);
      for (let j = 0; j < this.nc; j++) {
        const c = this.sheet.peek(this.row + i, this.col + j);
        out[i].push(c ? c.value : '');
      }
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  setNumberFormat(f) { return this.each(c => { c.format = f; }); }
  setFontWeight() { return this; }
  setBackgrounds(values) { this.checkShape(values); return this.each((c, i, j) => { c.background = values[i][j]; }); }
  setBackground(bg) { return this.each(c => { c.background = bg; }); }
  clearContent() { return this.each(c => { c.value = ''; c.formula = null; }); }
}

class MockSheet {
  constructor(ss, name) {
    Object.assign(this, { ss, name, maxRows: 1000, maxCols: 26, rows: [] });
  }
  cell(r, c) {
    this.rows[r] = this.rows[r] || [];
    return (this.rows[r][c] = this.rows[r][c] || { value: '', formula: null, format: '', background: null });
  }
  peek(r, c) { return this.rows[r] && this.rows[r][c]; }
  getRange(a, b, nr = 1, nc = 1) {
    if (typeof a === 'string') {
      const col = a.match(/^([A-Z]):\1$/)[1].charCodeAt(0) - 64;
      return new MockRange(this, 1, col, this.maxRows, 1);
    }
    return new MockRange(this, a, b, nr, nc);
  }
  getMaxRows() { return this.maxRows; }
  getMaxColumns() { return this.maxCols; }
  filled(c) { return c && (c.value !== '' || c.formula); }
  getLastRow() {
    let last = 0;
    this.rows.forEach((row, r) => { if (row && row.some(c => this.filled(c))) last = r; });
    return last;
  }
  getLastColumn() {
    let last = 0;
    this.rows.forEach(row => row && row.forEach((c, k) => { if (this.filled(c) && k > last) last = k; }));
    return last;
  }
  insertRowsAfter(after, n) {
    assert.equal(after, this.maxRows, '末尾以外への行の挿入は想定していません');
    this.maxRows += n; // 追加した行には書式を付けない（最悪の場合）
  }
  setColumnWidth() { return this; }
  setFrozenRows() { return this; }
  activate() { this.ss.active = this; return this; }
  copyTo(ss) {
    const s = ss.insertSheet('コピー ' + this.name + ' ' + ss.sheets.length);
    s.rows = this.rows.map(row => row && row.map(c => c && { ...c }));
    s.maxRows = this.maxRows;
    return s;
  }
  setName(name) {
    if (this.ss.getSheetByName(name)) throw new Error(`「${name}」という名前のシートはすでにあります`);
    this.name = name;
    return this;
  }
  getName() { return this.name; }
  /** 2行目以降の値 */
  data() {
    const last = this.getLastRow();
    return last < 2 ? [] : this.getRange(2, 1, last - 1, this.getLastColumn()).getValues();
  }
}

class MockSpreadsheet {
  constructor() { this.sheets = []; this.active = null; }
  getSheetByName(name) { return this.sheets.find(s => s.name === name) || null; }
  insertSheet(name) {
    if (this.getSheetByName(name)) throw new Error(`「${name}」という名前のシートはすでにあります`);
    const s = new MockSheet(this, name);
    this.sheets.push(s);
    return s;
  }
  deleteSheet(s) {
    if (this.sheets.length < 2) throw new Error('すべてのシートは削除できません');
    this.sheets.splice(this.sheets.indexOf(s), 1);
  }
  getSpreadsheetTimeZone() { return 'Asia/Tokyo'; }
  sheet(name) { return this.getSheetByName(name); }
  /** すべてのシートで数式になってしまったセル */
  formulas() {
    const out = [];
    this.sheets.forEach(s => s.rows.forEach((row, r) => row && row.forEach((c, k) => {
      if (c && c.formula) out.push(`${s.name}!R${r}C${k}: ${c.formula}`);
    })));
    return out;
  }
}

// ───────────── Utilities・Drive・Docs などの模擬 ─────────────

const toSigned = buf => Array.from(new Int8Array(buf.buffer, buf.byteOffset, buf.length));
const toBuf = bytes => Buffer.from(Uint8Array.from(bytes, b => b & 0xff));

function parseCsv(text, d = ',') {
  const rows = [];
  let row = [];
  let f = '';
  let q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"' && text[i + 1] === '"') { f += '"'; i++; } else if (ch === '"') q = false; else f += ch;
    } else if (ch === '"') q = true;
    else if (ch === d) { row.push(f); f = ''; }
    else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(f); rows.push(row); row = []; f = '';
    } else f += ch;
  }
  if (q) throw new Error('Could not parse text.');
  if (f !== '' || row.length) { row.push(f); rows.push(row); }
  return rows;
}

const Utilities = {
  base64Decode(s) {
    if (/[^A-Za-z0-9+/=]/.test(s)) throw new Error('Could not decode string.');
    return toSigned(Buffer.from(s, 'base64'));
  },
  base64Encode: bytes => toBuf(bytes).toString('base64'),
  newBlob: (bytes, mime, name) => ({
    getDataAsString: cs => new TextDecoder(/shift_jis/i.test(cs) ? 'shift_jis' : 'utf-8').decode(toBuf(bytes)),
    getName: () => name,
    getContentType: () => mime,
    getBytes: () => bytes,
  }),
  parseCsv,
  computeDigest: (alg, bytes) => toSigned(crypto.createHash(alg).update(toBuf(bytes)).digest()),
  DigestAlgorithm: { MD5: 'md5', SHA_1: 'sha1', SHA_256: 'sha256' },
  formatDate: () => '20261222_120000', // 同じ秒に2回押した場合を再現するため固定
};

// Docs API のドキュメントを組み立てる
const para = text => ({ paragraph: { elements: [{ textRun: { content: text + '\n' } }] } });
const table = rows => ({
  table: { tableRows: rows.map(cells => ({ tableCells: cells.map(t => ({ content: [para(t)] })) })) },
});
/** 検査数字を付けてJANコードにする */
const jan = body => body + (10 - [...body].reverse().reduce((n, d, i) => n + Number(d) * (i % 2 ? 1 : 3), 0) % 10) % 10;
const J = n => jan('4912345670' + String(n).padStart(2, '0')); // J(1) = 4912345670014
const J8 = '49123456';
const SAMPLE_ROWS = [
  ['JANコード', '品名', '数量'],
  [J(1), 'ボールペン（黒）', '120'],
  [J(2), 'A4コピー用紙 500枚', '30'],
  [J(3), 'ホッチキス針', '15'],
  [J(4), '付箋 75mm', '48'],
  [J(5), 'クリアファイル', '200'],
  [J(6), '油性マーカー', '36'],
  [J(7), '封筒 長形3号', '1,200'],
  [J8, '養生テープ', '24'],
];
const docOf = content => ({ body: { content: [{ sectionBreak: {} }, ...content] } });
const SAMPLE_AS_TABLE = () => docOf([para('入荷伝票（サンプル）'), para('発行日 2026/12/26 伝票番号 20261226'), table(SAMPLE_ROWS)]);
const SAMPLE_AS_LINES = () => docOf([para('入荷伝票（サンプル）'), para('発行日 2026/12/26 伝票番号 20261226'), ...SAMPLE_ROWS.map(r => para(r.join(' ')))]);

/** 模擬環境を作り、Tanaoroshi.gs を読み込んで初期設定まで済ませる */
function setup({ ocr = SAMPLE_AS_TABLE, advanced = true } = {}) {
  const ss = new MockSpreadsheet();
  const env = { ss, ocr, created: [], removed: [], trashed: [], failRemove: false, failUpdate: false, lockHeld: false };
  const ui = { createMenu: () => ui, addItem: () => ui, addSeparator: () => ui, addToUi: () => ui, showSidebar: () => {} };
  const ctx = {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      flush: () => {},
      getUi: () => ui, // newDataValidation は用意しない（プルダウンを作ろうとするとエラーになる）
    },
    HtmlService: { createHtmlOutputFromFile: () => ({ setTitle() { return this; } }) },
    LockService: {
      getDocumentLock: () => ({
        tryLock: () => (env.lockHeld ? false : (env.lockHeld = true)),
        releaseLock: () => { env.lockHeld = false; },
      }),
    },
    Utilities,
  };
  if (advanced) {
    ctx.Drive = {
      Files: {
        create(resource, blob, opts) {
          const id = 'doc' + (env.created.length + 1);
          env.created.push({ id, resource, mime: blob.getContentType(), opts });
          return { id };
        },
        remove(id) { if (env.failRemove) throw new Error('remove failed'); env.removed.push(id); },
        update(res, id) { if (env.failUpdate) throw new Error('update failed'); if (res.trashed) env.trashed.push(id); return { id }; },
      },
    };
    ctx.Docs = { Documents: { get: id => env.ocr(id) } };
  }
  vm.createContext(ctx);
  vm.runInContext(CODE, ctx, { filename: 'Tanaoroshi.gs' });
  ctx.initStocktake();
  const setConfig = (label, value) => {
    const s = ss.sheet('照合設定');
    const row = s.data().findIndex(r => r[0] === label) + 2;
    assert.ok(row >= 2, label);
    s.getRange(row, 2).setValues([[String(value)]]);
  };
  const send = (name, bytes) => ({ name, base64: Buffer.from(bytes).toString('base64') });
  const csv = (name, bytes = file(name)) => ctx.importHandyCsv(send(path.basename(name), bytes));
  const slip = (name, bytes = file(name)) => ctx.importSlipScan(send(path.basename(name), bytes));
  const result = () => ss.sheet('照合結果').data().map(r => ({ jan: r[0], name: r[1], stock: r[2], verdict: r[3], note: r[4] }));
  const byVerdict = () => {
    const out = {};
    result().forEach(r => { (out[r.verdict] = out[r.verdict] || []).push(r.jan); });
    return out;
  };
  return { ctx, ss, env, setConfig, send, csv, slip, result, byVerdict };
}

const SAMPLE_CSV = 'sample_ハンディ.csv';
const SAMPLE_PDF = 'sample_帳票.pdf';
const EXPECTED_ALL = {
  '帳票になし': [J(10)],
  'ハンディになし': [J(6)],
  '一致': [J8, J(1), J(2), J(3), J(4), J(5), J(7)],
};
const byJan = t => Object.fromEntries(t.result().map(x => [x.jan, x]));
const csvOf = (...lines) => Buffer.from(['JANコード,商品名,理論在庫数', ...lines].join('\n'));

// ───────────── 権限と外部通信 ─────────────

test('権限: マニフェストは最小限の3つのスコープだけを求める', () => {
  assert.deepEqual([...MANIFEST.oauthScopes].sort(), [
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/script.container.ui',
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
  ]);
  const services = MANIFEST.dependencies.enabledAdvancedServices.map(s => `${s.userSymbol}:${s.serviceId}:${s.version}`).sort();
  assert.deepEqual(services, ['Docs:docs:v1', 'Drive:drive:v3']);
});

test('権限: 広い権限が必要なサービスや外部通信を使っていない', () => {
  const code = CODE.replace(/\/\*[\s\S]*?\*\//g, '').replace(/\/\/.*$/gm, '');
  for (const word of ['DriveApp', 'DocumentApp', 'UrlFetchApp', 'GmailApp', 'MailApp', 'openById', 'openByUrl',
    'ScriptApp', 'PropertiesService', 'eval(', 'new Function', 'http://', 'https://']) {
    assert.ok(!code.includes(word), `${word} を使っています`);
  }
});

test('コード: 見えない文字（方向制御文字など）が入っていない', () => {
  // 見た目と実際の処理を食い違わせる攻撃（Trojan Source）や、貼り付け時の文字化けを防ぐ。必要な文字は \\uXXXX で書く
  const invisible = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f\u00ad\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff\ufff9-\ufffd]/u;
  for (const name of ['Tanaoroshi.gs', 'Panel.html', 'appsscript.json', 'test/tanaoroshi.test.js']) {
    const lines = fs.readFileSync(path.join(DIR, name), 'utf8').split('\n');
    const found = lines.map((l, i) => (invisible.test(l) ? i + 1 : 0)).filter(Boolean);
    assert.deepEqual(found, [], `${name} の ${found.join(', ')} 行目`);
  }
});

test('画面: 外部のファイルを読み込まず、innerHTML を使わない。スクリプトに構文エラーがない', () => {
  for (const word of ['innerHTML', 'outerHTML', 'insertAdjacentHTML', 'document.write', 'eval(', 'http://', 'https://', '<script src', '<link']) {
    assert.ok(!PANEL.includes(word), `${word} があります`);
  }
  const scripts = [...PANEL.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
  assert.equal(scripts.length, 1);
  assert.doesNotThrow(() => new vm.Script(scripts[0]));
});

// ───────────── 照合（JANコードだけで比べる） ─────────────

test('全件: OCRが表でも1行ずつの文章でも、READMEの表どおりになる', () => {
  for (const ocr of [SAMPLE_AS_TABLE, SAMPLE_AS_LINES]) {
    const t = setup({ ocr });
    assert.deepEqual(plain(t.csv(SAMPLE_CSV)), { name: SAMPLE_CSV, count: 8, warn: false, note: '' });
    assert.deepEqual(plain(t.slip(SAMPLE_PDF)), { name: SAMPLE_PDF, count: 8, warn: false, note: '' });
    const summary = plain(t.ctx.runReconcile());
    assert.deepEqual(t.byVerdict(), EXPECTED_ALL);
    assert.equal(summary.total, 9);
    assert.deepEqual(summary.targets, []);
    const r = byJan(t);
    assert.deepEqual(r[J(7)], { jan: J(7), name: '封筒 長形3号', stock: 1200, verdict: '一致', note: '' });
    assert.deepEqual(r[J(10)], { jan: J(10), name: '電卓', stock: 5, verdict: '帳票になし', note: '' });
    // 帳票の品名と数量は読み取らない
    assert.deepEqual(r[J(6)], { jan: J(6), name: '', stock: '', verdict: 'ハンディになし', note: '' });
  }
});

test('1つのJANコードで確認: 照合対象JANに入れたものだけを照合する。どちらにもなければ「照合不可」', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  t.setConfig('照合対象JAN', J(1));
  assert.deepEqual(plain(t.ctx.runReconcile()).targets, [J(1)]);
  assert.deepEqual(t.result(), [{ jan: J(1), name: 'ボールペン（黒）', stock: 120, verdict: '一致', note: '' }]);
  t.setConfig('照合対象JAN', `${J(1)}、${J(99)}`);
  t.ctx.runReconcile();
  assert.deepEqual(t.result().map(r => [r.jan, r.verdict]), [[J(99), '照合不可'], [J(1), '一致']]);
});

test('すべての行を照合: JANコードでない行、空欄の行、理論在庫数を読めない行にも、判定か備考が付く', () => {
  const t = setup();
  const r = t.csv('a.csv', csvOf(`${J(1)},ペン,`, `${J(2)},用紙,-3`, 'ABC,棚,1', ',不明,2', `${J(3)},針,1`, `${J(3)},針,1`, `${J(4)},付箋,10`, `${J(4)},付箋,12`));
  assert.equal(r.count, 8);
  assert.equal(r.warn, true);
  assert.equal(r.note, 'JANコードがあやしい行 2件。理論在庫数を読めない行 1件');
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  const x = byJan(t);
  assert.deepEqual([x[J(1)].verdict, x[J(1)].stock, x[J(1)].note], ['一致', '', '「ハンディ」シートの理論在庫数が、空欄か数字以外です']);
  assert.deepEqual([x[J(2)].stock, x[J(2)].note], [-3, '']);
  assert.deepEqual([x.ABC.verdict, x.ABC.stock], ['照合不可', 1]);
  assert.match(x.ABC.note, /ではありません/);
  assert.deepEqual([x[''].verdict, x[''].note], ['照合不可', '「ハンディ」シートに、JANコードが空欄の行が1行あります']);
  // 理論在庫数は商品ごとの値なので、同じJANコードが2行あっても足さない。違う値なら推測しない
  assert.deepEqual([x[J(3)].stock, x[J(3)].note], [1, 'ハンディに2行']);
  assert.deepEqual([x[J(4)].stock, x[J(4)].note], ['', '理論在庫数が行によって違います（10、12） / ハンディに2行']);
  assert.equal(t.result().length, 10); // 帳票の8件と、ABC、空欄
});

test('読み違い: 検査数字が合わないJANコードも照合し、似たJANコードを備考に出す。直せば一致する', () => {
  const wrong = J(1).slice(0, 6) + '9' + J(1).slice(7);
  const t = setup({ ocr: () => docOf([para(`${wrong} ペン 120`), para(J(2)), para(J(2))]) });
  const r = t.slip(SAMPLE_PDF);
  assert.deepEqual([r.count, r.warn, r.note], [3, true, 'JANコードがあやしい行 1件']);
  t.csv('a.csv', csvOf(`${J(1)},ペン,120`, `${J(2)},用紙,30`));
  t.ctx.runReconcile();
  const x = byJan(t);
  assert.equal(x[wrong].verdict, 'ハンディになし');
  assert.equal(x[wrong].note, `最後の1桁（検査数字）が合いません。読み違いかもしれません / 似たJANコード: ${J(1)}`);
  assert.deepEqual([x[J(1)].verdict, x[J(1)].note], ['帳票になし', `似たJANコード: ${wrong}`]);
  assert.deepEqual([x[J(2)].verdict, x[J(2)].note], ['一致', '帳票に2回']);

  t.ss.sheet('帳票').getRange(2, 1).setValues([[J(1)]]); // 備考は古いままでも、照合結果には出ない
  t.ctx.runReconcile();
  assert.deepEqual([byJan(t)[J(1)].verdict, byJan(t)[J(1)].note], ['一致', '']);

  t.ss.sheet('帳票').getRange(2, 1).setValues([['']]); // JANコードを消した行は照合しない
  t.ctx.runReconcile();
  assert.equal(byJan(t)[J(1)].verdict, '帳票になし');
  assert.equal(t.result().length, 2);
});

// ───────────── 帳票からJANコードだけを取り出す ─────────────

test('帳票: JANコードだけを取り出し、品名・数量・日付・電話番号・伝票番号は読まない', () => {
  const find = line => plain(vm.runInContext('stFindJans_', setup().ctx)(line));
  const [a, b] = [J(1), J(2)];
  for (const [line, expected] of [
    [`${a} ボールペン 120`, [a]],
    [`1\t${a}\tA4コピー用紙 500枚\t1,200\t${b}`, [a, b]],
    [`JAN${a}`, [a]],
    [`*${a}*`, [a]],
    [`T ${a}`, [a]], // バーコードの線が文字に化けた場合
    [`IIl${a}`, [a]],
    ['４９１２３４５６７００１４', [a]],
    [`10 4 912345 670014 >`, [a]],
    ['4912345-670014 3', [a]],
    ['49 12345 67001 4', [a]],
    ['4912 3456', [J8]],
    [`${J8} 養生テープ 24`, [J8]],
    ['5901234123457 輸入品', ['5901234123457']],
    ['4912345670013', ['4912345670013']], // 検査数字が合わなくても、13桁なら読み違いとして残す
    ['登録番号 T4912345670014', []],
    ['登録番号：T1234567890123', []],
    ['T1234567890123', []],
    ['法人番号 1234567890123', []],
    [`T1234567890123 ${a}`, [a]],
    ['発行日 20261226 2026/12/26 2026-12-26', []],
    ['TEL 03-1234-5678 090-1234-5678 〒491-2345', []],
    ['伝票番号 49123457', []], // 8桁は検査数字が合うものだけ
    ['14912345670014', []], // 14桁
    ['1,234,567,890,123円', []],
    ['A001 ボールペン 120', []],
    ['', []],
  ]) assert.deepEqual(find(line), expected, line);
});

test('帳票: JANコードがなければ、OCR原文を残して知らせ、取込み済みにはしない', () => {
  const t = setup({ ocr: () => docOf([para('A001 ボールペン 120')]) });
  const r = t.slip(SAMPLE_PDF);
  assert.equal(r.count, 0);
  assert.match(r.note, /JANコード（13桁、または45・49で始まる8桁の数字）が見つかりません/);
  assert.equal(t.ss.sheet('OCR原文').data().length, 1);
  assert.deepEqual(plain(t.ctx.getStocktakeStatus()).slip, []);
});

// ───────────── ハンディのCSVから3つの列を取り出す ─────────────

test('CSVの列: 見出しから探す。順番が違っても、余分な列や表題の行があってもよい', () => {
  const pick = (text, config = {}) => {
    const t = setup();
    Object.entries(config).forEach(([k, v]) => t.setConfig(k, v));
    t.csv('a.csv', Buffer.from(text));
    return t.ss.sheet('ハンディ').data().map(r => [r[0], r[1], r[2]]);
  };
  const want = [[J(1), 'ペン', 12]];
  for (const text of [
    `JANコード,商品名,理論在庫数\n${J(1)},ペン,12`,
    `\uFEFF"ＪＡＮ コード"\t品名\t理論在庫\n${J(1)}\tペン\t12`,
    `読取日時,棚番,実在庫数,理論在庫金額,理論在庫数,商品名カナ,商品名,JAN\n2026/12/26 9:01,1,9,1200,12,ﾍﾟﾝ,ペン,${J(1)}`,
    `理論在庫一覧（JAN別）\n出力日,20261226\n\n商品コード,JANコード,商品名,理論在庫数\n77,${J(1)},ペン,12\n`,
    `${J(1)},ペン,12`, // 見出しなし
    `JANコード,商品名,理論在庫数\n"=""${J(1)}""",ペン,12`, // Excel用の書き方
    `JANコード,商品名,理論在庫数\n4 912345 670014,ペン,"12.0"`,
  ]) assert.deepEqual(pick(text), want, text);

  const cols = (jan, name, stock) => ({ 'CSVのJANコード列': jan, 'CSVの商品名列': name, 'CSVの理論在庫数列': stock });
  assert.deepEqual(pick(`数,コード,品目\n12,${J(1)},ペン`, cols(2, 3, 1)), want);
  assert.deepEqual(pick(`コード\n${J(1)}`, cols(1, 0, 0)), [[J(1), '', '']]);
  assert.deepEqual(pick(`JAN,商品名,理論在庫数,現品票数\n${J(1)},ペン,5,12`, { 'CSVの理論在庫数列': 4 }), want); // 指定が優先
});

test('CSVの列: 分からない列は推測せず、どの設定を直すかを知らせる。何も取り込まない', () => {
  const t = setup();
  for (const [text, re] of [
    [`JANコード,商品名,実在庫数\n${J(1)},ペン,12`, /「理論在庫数」の列が分かりません。「照合設定」シートの「CSVの理論在庫数列」に/],
    [`コード,品目,数\n${J(1)},ペン,12`, /「JANコード」「商品名」「理論在庫数」の列が分かりません/],
    [`12,ペン,${J(1)}`, /列が分かりません/],
    ['JANコード,商品名,理論在庫数\n4.91235E+12,ペン,12', /1件もありません.*4\.9E\+12/],
    ['JANコード,商品名,理論在庫数\n', /1件もありません/],
  ]) assert.throws(() => t.csv('a.csv', Buffer.from(text)), re, text);
  assert.deepEqual(t.ss.sheet('ハンディ').data(), []);
  for (const v of ['0', '1.5', 'x', '-1']) {
    t.setConfig('CSVのJANコード列', v);
    assert.throws(() => t.csv(SAMPLE_CSV), /空欄か1以上の整数/, v);
  }
});

test('理論在庫数の列なし（0）なら、読めないという備考を出さない', () => {
  const t = setup();
  t.setConfig('CSVの理論在庫数列', 0);
  assert.equal(t.csv('a.csv', Buffer.from(`JAN,商品名\n${J(1)},ペン`)).warn, false);
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  assert.deepEqual(byJan(t)[J(1)], { jan: J(1), name: 'ペン', stock: '', verdict: '一致', note: '' });
});

// ───────────── 以前の版からの更新 ─────────────

test('以前の版のシート: 「旧_」の名前で残し、今の版のシートを作る。2回目は何もしない', () => {
  const downgrade = t => {
    const put = (name, rows) => {
      const s = t.ss.sheet(name);
      s.rows = [];
      s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    };
    put('照合設定', [['項目', '値', '説明'], ['IDの形式（正規表現）', '\\d+', '']]);
    put('ハンディ', [['ID', '数量', '元の値', 'ファイル', 'CSV行'], ['A001', 120, 'A001,120', 'a.csv', 2]]);
    put('帳票', [['ID', '品名（参考）', '帳票数', '読取った行', 'ファイル', '備考']]);
    put('OCR原文', [['ファイル', '行', '検出ID', '原文']]);
    put('照合結果', [['ID', '品名（参考）', '帳票数', '実数', '差異', '判定', '備考'], ['A001', 'ペン', 100, 120, 20, '過剰', '']]);
    put('取込履歴', [['日時', '種類', 'ファイル', '件数', 'ハッシュ'], ['x', 'CSV', 'a.csv', 1, 'h']]);
  };
  const names = t => t.ss.sheets.map(s => s.name).sort();
  const t = setup();
  const current = names(t);
  downgrade(t);
  t.ctx.initStocktake(); // パネルを開いたとき
  const kept = ['照合設定', 'ハンディ', '照合結果', '取込履歴'].map(n => `旧_${n}_20261222_120000`);
  assert.deepEqual(names(t), [...current, ...kept].sort());
  assert.deepEqual(t.ss.sheet(kept[1]).data(), [['A001', 120, 'A001,120', 'a.csv', 2]]);
  assert.deepEqual(t.ss.sheet('ハンディ').data(), []);
  t.ctx.initStocktake();
  assert.equal(t.ss.sheets.length, current.length + kept.length);

  const u = setup();
  downgrade(u);
  assert.equal(u.csv(SAMPLE_CSV).count, 8); // パネルを開いたままコードを差し替えたとき
  u.slip(SAMPLE_PDF);
  u.ctx.runReconcile();
  assert.deepEqual(u.byVerdict(), EXPECTED_ALL);
});

test('OCR: 段落内の改行（\\v）と、表の中の表も行に分けて読む', () => {
  const lines = plain(vm.runInContext('stDocLines_', setup().ctx)(docOf([
    { paragraph: { elements: [{ textRun: { content: 'A001 ボールペン 120\u000bA002 用紙 ' } }, { textRun: { content: '30\n' } }] } },
    table([['A003', 'ホッチキス針', '15']]),
    { table: { tableRows: [{ tableCells: [{ content: [para('A004')] }, { content: [table([['付箋', '48']])] }] }] } },
  ])));
  assert.deepEqual(lines, ['A001 ボールペン 120', 'A002 用紙 30', 'A003\tホッチキス針\t15', 'A004\t付箋 48']);
});

// ───────────── 数式の注入 ─────────────

test('数式の注入: CSVの = + - @ （全角も）で始まる値は、文字列のまま入り計算されない', () => {
  const t = setup();
  const r = t.csv('test/sample_数式.csv');
  assert.equal(r.count, 6);
  assert.equal(r.warn, true);
  assert.equal(r.note, 'JANコードがあやしい行 5件。理論在庫数を読めない行 1件');
  assert.deepEqual(t.ss.formulas(), []);
  const ids = t.ss.sheet('ハンディ').data().map(x => x[0]);
  assert.deepEqual(ids, ['=1+1', '+81-90-0000-0000', '-2+3', '@SUM(1)', '=1+1', J(1)]);
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  assert.deepEqual(t.ss.formulas(), []); // 照合結果に写しても同じ
});

test('数式の注入: OCRの原文とファイル名からも数式は作られない', () => {
  const t = setup({
    ocr: () => docOf([
      para('=IMPORTDATA("https://example.com/")'),
      para(`=${J(1)}`),
      para(`+81 ${J(2)} 30`),
      para(`@${J(3)} 15`),
    ]),
  });
  t.ctx.importSlipScan(t.send('=HYPERLINK("https://example.com").pdf', file(SAMPLE_PDF)));
  t.ctx.importHandyCsv(t.send('-1+1.csv', file(SAMPLE_CSV)));
  t.ctx.runReconcile();
  assert.deepEqual(t.ss.formulas(), []);
  assert.equal(t.ss.sheet('帳票').data().length, 3);
  assert.ok(t.ss.sheet('OCR原文').data().some(x => x[3] === '=IMPORTDATA("https://example.com/")'));
  assert.ok(t.ss.sheet('取込履歴').data().some(x => x[2] === '=HYPERLINK("https://example.com").pdf'));
});

test('数式の注入: stSafe_ は危ない先頭文字だけに \' を付ける', () => {
  const safe = vm.runInContext('stSafe_', setup().ctx);
  for (const v of ['=1', '+1', '-1', '@a', '＝1', '＋1', '－1', '＠a', ' =1', '\t=1', "'x"]) assert.equal(safe(v), "'" + v, v);
  for (const v of ['A001', 'ボールペン', '', 'sha256:00ff', 120, -3, null]) assert.equal(safe(v), v);
});

// ───────────── 受け取ったファイルの確認 ─────────────

test('ファイル: 画像でないファイルは、拡張子が .png でも拒否し、ドライブに送らない', () => {
  const t = setup();
  assert.throws(() => t.slip('test/sample_画像ではない.png'), /PDF・JPEG・PNG・GIF 以外は取り込めません/);
  assert.equal(t.env.created.length, 0);
  assert.deepEqual(t.ss.sheet('取込履歴').data(), []);
});

test('ファイル: PDFは中身から判定し、Drive にも中身どおりの種類で渡す', () => {
  const t = setup();
  t.slip('scan.png', file(SAMPLE_PDF)); // 名前は .png でも中身は PDF
  assert.equal(t.env.created[0].mime, 'application/pdf');
  assert.equal(t.env.created[0].opts.ocrLanguage, 'ja');
  const sniff = vm.runInContext('stSniffMime_', t.ctx);
  const sig = (...b) => toSigned(Buffer.from([...b, 0, 0, 0, 0, 0, 0, 0, 0]));
  assert.equal(sniff(sig(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)), 'image/png');
  assert.equal(sniff(sig(0xff, 0xd8, 0xff)), 'image/jpeg');
  assert.equal(sniff(sig(0x47, 0x49, 0x46, 0x38, 0x39, 0x61)), 'image/gif');
  assert.equal(sniff(toSigned(Buffer.from('<html><script>alert(1)</script>'))), '');
});

test('ファイル: 空・壊れたデータ・大きすぎるファイル・不正な引数は拒否する', () => {
  const t = setup();
  assert.throws(() => t.ctx.importHandyCsv({ name: 'a.csv', base64: '' }), /空のファイル/);
  assert.throws(() => t.ctx.importHandyCsv({ name: 'a.csv', base64: '@@@' }), /読めませんでした/);
  assert.throws(() => t.ctx.importHandyCsv(null), /受け取れませんでした/);
  assert.throws(() => t.ctx.importHandyCsv({ name: 'a.csv', base64: 123 }), /受け取れませんでした/);
  assert.throws(() => t.ctx.importHandyCsv({ name: 'a.csv', base64: 'A'.repeat(28 * 1024 * 1024) }), /20MBを超えています/);
  assert.throws(() => t.ctx.importSlipScan({ name: 'a.pdf', base64: 'A'.repeat(28 * 1024 * 1024) }), /20MBを超えています/);
  assert.equal(t.env.lockHeld, false);
});

test('ファイル名: 制御文字と、表示を偽装できる方向制御文字を取り除く', () => {
  const t = setup();
  const r = t.ctx.importHandyCsv(t.send('請求\u202efdp.csv\u0007', file(SAMPLE_CSV)));
  assert.equal(r.name, '請求fdp.csv');
  assert.equal(t.ss.sheet('取込履歴').data()[0][2], '請求fdp.csv');
});

test('二重取込み: 名前が違っても中身が同じなら二重に数えず、エラーにせずそのまま使う（SHA-256）', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  t.ss.sheet('ハンディ').getRange(2, 3).setValues([[71]]); // 手で直した値も残る
  const r = plain(t.ctx.importHandyCsv(t.send('別名.csv', file(SAMPLE_CSV))));
  assert.deepEqual(r, { name: 'sample_ハンディ.csv', count: 8, warn: false, reused: true, note: '取込み済みなので、そのまま使います' });
  assert.equal(t.ss.sheet('ハンディ').data()[0][2], 71);
  assert.equal(t.slip(SAMPLE_PDF).reused, true);
  assert.equal(t.env.created.length, 1); // OCRもやり直さない
  t.ctx.runReconcile();
  const before = t.result();
  assert.equal(t.csv(SAMPLE_CSV).reused, true); // 照合済みでも同じ。結果はそのまま
  assert.deepEqual(t.result(), before);
  assert.match(t.ss.sheet('取込履歴').data()[0][4], /^sha256:[0-9a-f]{64}$/);
  assert.equal(t.ss.sheet('ハンディ').data().length, 8);
});

// ───────────── OCRの一時ドキュメント ─────────────

test('一時ドキュメント: 読み終えたら完全に削除する', () => {
  const t = setup();
  t.slip(SAMPLE_PDF);
  assert.deepEqual(t.env.removed, ['doc1']);
  assert.deepEqual(t.env.trashed, []);
});

test('一時ドキュメント: 読み取りでエラーが出ても削除する', () => {
  const t = setup({ ocr: () => { throw new Error('Docs API error'); } });
  assert.throws(() => t.slip(SAMPLE_PDF), /Docs API error/);
  assert.deepEqual(t.env.removed, ['doc1']);
  assert.equal(t.env.lockHeld, false);
});

test('一時ドキュメント: 削除できなければゴミ箱へ。どちらもできなければ取込みを止める', () => {
  const t = setup();
  t.env.failRemove = true;
  t.slip(SAMPLE_PDF);
  assert.deepEqual(t.env.trashed, ['doc1']);

  const u = setup();
  u.env.failRemove = true;
  u.env.failUpdate = true;
  assert.throws(() => u.slip(SAMPLE_PDF), /一時ドキュメント「OCR一時_sample_帳票.pdf」を削除できませんでした/);
  assert.deepEqual(u.ss.sheet('帳票').data(), []);
  assert.deepEqual(u.ss.sheet('取込履歴').data(), []);
});

test('Drive API と Docs API がないときは、設定方法が分かるエラーを出す', () => {
  const t = setup({ advanced: false });
  assert.throws(() => t.slip(SAMPLE_PDF), /appsscript\.json を置き換えてください/);
});

// ───────────── そのほか ─────────────

test('シート表示: このアプリのシート以外は開けない', () => {
  const t = setup();
  t.ss.insertSheet('在庫');
  assert.throws(() => t.ctx.showStocktakeSheet('在庫'), /このアプリのシートではありません/);
  assert.throws(() => t.ctx.showStocktakeSheet({ toString: () => '照合結果' }), /このアプリのシートではありません/);
  t.ctx.showStocktakeSheet('照合結果');
  assert.equal(t.ss.active.name, '照合結果');
});

test('ロック: エラーでも解放し、操作中なら分かるメッセージを出す', () => {
  const t = setup();
  assert.throws(() => t.ctx.runReconcile(), /まだ取り込まれていません。CSVと帳票を選んでください$/);
  assert.equal(t.env.lockHeld, false);
  t.csv(SAMPLE_CSV);
  t.env.lockHeld = true;
  assert.throws(() => t.ctx.runReconcile(), /ほかの人が操作中です/);
  assert.equal(t.ss.sheet('ハンディ').data().length, 8); // 操作中で断られただけなら、何も消さない
});

// ───────────── 照合のトランザクション ─────────────

const IMPORTED = ['ハンディ', '帳票', 'OCR原文', '取込履歴'];
const snapshot = (t, names) => names.map(n => t.ss.sheet(n).rows.map(row => row && row.map(c => c && { ...c })));

/** 「照合結果」への書き込みを1回だけ失敗させる。clear で消したあとに止まる、いちばん悪い場合 */
function failWriteOnce(t) {
  const s = t.ss.sheet('照合結果');
  const original = s.getRange;
  s.getRange = function (row, col, nr, nc) {
    const range = original.call(this, row, col, nr, nc);
    range.setValues = () => { delete s.getRange; throw new Error('Service Spreadsheets failed'); };
    return range;
  };
}

test('トランザクション: 照合に成功したら結果を確定し、取込みデータも残す', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  assert.equal(t.ctx.getStocktakeStatus().done, false);
  const before = snapshot(t, IMPORTED);
  t.ctx.runReconcile();
  assert.deepEqual(snapshot(t, IMPORTED), before);
  assert.equal(t.ctx.getStocktakeStatus().done, true);
  t.ctx.runReconcile(); // 取込み済みのデータで、何度でも照合できる
  assert.deepEqual(t.byVerdict(), EXPECTED_ALL);
});

test('トランザクション: 照合結果がないまま失敗したら、ハンディと帳票のデータを両方消す', () => {
  const cases = {
    '帳票がない': t => { t.ctx.clearStocktakeData('帳票'); },
    'ハンディがない': t => { t.ctx.clearStocktakeData('CSV'); },
    '設定の誤り': t => { t.setConfig('CSVのJANコード列', 'x'); },
    '結果の書き込みに失敗': failWriteOnce,
  };
  for (const [label, breakIt] of Object.entries(cases)) {
    const t = setup();
    t.csv(SAMPLE_CSV);
    t.slip(SAMPLE_PDF);
    breakIt(t);
    assert.throws(() => t.ctx.runReconcile(), /取り込んだデータをすべて消して最初の状態に戻しました/, label);
    for (const name of [...IMPORTED, '照合結果']) assert.deepEqual(t.ss.sheet(name).data(), [], `${label}: ${name}`);
    assert.equal(t.env.lockHeld, false);

    t.setConfig('CSVのJANコード列', '');
    assert.equal(t.csv(SAMPLE_CSV).count, 8, label); // 同じファイルで、最初からやり直せる
    assert.equal(t.slip(SAMPLE_PDF).count, 8, label);
    t.ctx.runReconcile();
    assert.deepEqual(t.byVerdict(), EXPECTED_ALL, label);
  }
});

test('トランザクション: 照合結果があれば、失敗しても結果と取込みデータをそのまま残す', () => {
  for (const [label, breakIt] of Object.entries({
    '設定の誤り': t => t.setConfig('CSVのJANコード列', 'x'),
    '結果の書き込みに失敗': failWriteOnce,
  })) {
    const t = setup();
    t.csv(SAMPLE_CSV);
    t.slip(SAMPLE_PDF);
    t.ctx.runReconcile();
    const before = snapshot(t, IMPORTED);
    const result = t.result();
    const colors = t.ss.sheet('照合結果').rows.map(row => row.map(c => c.background));
    breakIt(t);
    assert.throws(() => t.ctx.runReconcile(), /前の照合結果と取り込んだデータは、そのまま残しています/, label);
    assert.deepEqual(t.result(), result, label);
    assert.deepEqual(t.ss.sheet('照合結果').rows.map(row => row.map(c => c.background)), colors, label);
    assert.deepEqual(snapshot(t, IMPORTED), before, label);
  }
});

test('取り込み直し: シートの行を手で消したファイルは、履歴が残っていても取り込める', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  const raw = t.ss.sheet('OCR原文').data().length;
  for (const name of ['ハンディ', '帳票']) t.ss.sheet(name).rows.splice(2);
  assert.deepEqual(plain(t.ctx.getStocktakeStatus()), { csv: [], slip: [], done: false });
  assert.equal(t.csv(SAMPLE_CSV).name, 'sample_ハンディ.csv');
  assert.equal(t.slip(SAMPLE_PDF).reused, undefined);
  assert.equal(t.ss.sheet('取込履歴').data().length, 2);
  assert.equal(t.ss.sheet('OCR原文').data().length, raw);
  t.ctx.runReconcile();
  assert.deepEqual(t.byVerdict(), EXPECTED_ALL);
});

test('大量データ: 1000行を超えても止まらず、先頭の0も消えない', () => {
  const n = 1200;
  const ids = Array.from({ length: n }, (_, i) => jan('0' + String(i + 1).padStart(11, '0')));
  const t = setup({ ocr: () => docOf(ids.map(id => para(`${id} 品物 1`))) });
  t.csv('big.csv', csvOf(...ids.map(id => `${id},品物,1`)));
  t.slip('big.pdf', file(SAMPLE_PDF));
  const summary = plain(t.ctx.runReconcile());
  assert.equal(summary.total, n);
  assert.equal(summary.verdicts.find(v => v.label === '一致').count, n);
  const res = t.result();
  assert.equal(res[0].jan, ids[0]);
  assert.equal(res[n - 1].jan, ids[n - 1]);
});

test('新しい棚卸: 結果を残して取込みデータを消す。同じ秒に2回押しても名前がぶつからない', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  assert.equal(t.ctx.startNewStocktake(), '結果_20261222_120000');
  for (const name of ['ハンディ', '帳票', 'OCR原文', '照合結果', '取込履歴']) assert.deepEqual(t.ss.sheet(name).data(), [], name);
  assert.equal(t.ss.sheet('結果_20261222_120000').data().length, 9);

  t.csv(SAMPLE_CSV); // 消去したので同じファイルをもう一度取り込める
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  assert.equal(t.ctx.startNewStocktake(), '結果_20261222_120000_2');
  assert.deepEqual(plain(t.ctx.getStocktakeStatus()), { csv: [], slip: [], done: false });
});

test('消去: ファイル1つだけを消し、ほかのデータは残す。結果は日時付きのシートに移す', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.csv('00123', csvOf('=1+1,ペン,1', `${J(2)},用紙,7`));
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  const before = { slip: t.ss.sheet('帳票').data(), raw: t.ss.sheet('OCR原文').data() };

  const r = plain(t.ctx.removeStocktakeFile('CSV', 'sample_ハンディ.csv'));
  assert.equal(r.archived, '結果_20261222_120000');
  assert.deepEqual(r.status.csv, [{ kind: 'CSV', name: '00123', count: 2 }]);
  assert.equal(r.status.slip.length, 1);
  assert.deepEqual(t.ss.sheet('ハンディ').data(), [['=1+1', 'ペン', 1, '=1+1,ペン,1', '00123', 2], [J(2), '用紙', 7, `${J(2)},用紙,7`, '00123', 3]]);
  assert.deepEqual(t.ss.formulas(), []);
  assert.deepEqual({ slip: t.ss.sheet('帳票').data(), raw: t.ss.sheet('OCR原文').data() }, before);
  assert.deepEqual(t.ss.sheet('照合結果').data(), []);
  assert.ok(t.ss.sheet('結果_20261222_120000').data().length > 0);

  assert.equal(t.csv(SAMPLE_CSV).count, 8); // 消したファイルは、もう一度取り込める
});

test('消去: ハンディだけ、または帳票だけをすべて消す', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.csv('b.csv', csvOf(`${J(1)},ペン,1`));
  t.slip(SAMPLE_PDF);
  assert.deepEqual(plain(t.ctx.clearStocktakeData('CSV')), {
    archived: '', // まだ照合していないので、残す結果はない
    status: { csv: [], slip: [{ kind: '帳票', name: 'sample_帳票.pdf', count: 8 }], done: false },
  });
  assert.deepEqual(t.ss.sheet('ハンディ').data(), []);
  assert.equal(t.ss.sheet('帳票').data().length, 8);

  t.csv(SAMPLE_CSV);
  t.ctx.clearStocktakeData('帳票');
  assert.deepEqual(t.ss.sheet('帳票').data(), []);
  assert.deepEqual(t.ss.sheet('OCR原文').data(), []);
  assert.equal(t.ss.sheet('ハンディ').data().length, 8);
});

test('消去: 同じ名前の別ファイルは (2) を付けて区別し、片方だけ消せる', () => {
  const t = setup();
  t.csv('data.csv', csvOf(`${J(1)},ペン,1`));
  assert.equal(t.csv('data.csv', csvOf(`${J(1)},ペン,2`)).name, 'data.csv (2)');
  assert.equal(t.csv('data.csv', csvOf(`${J(1)},ペン,3`)).name, 'data.csv (3)');
  t.ctx.removeStocktakeFile('CSV', 'data.csv');
  assert.deepEqual(t.ss.sheet('ハンディ').data().map(r => r[2]), [2, 3]);
});

test('消去: 引数がおかしいときや、すでに消えているファイルでは何も消さない', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  t.ctx.runReconcile();
  for (const name of [undefined, null, '', 1]) assert.throws(() => t.ctx.removeStocktakeFile('CSV', name), /指定されていません/);
  for (const kind of [undefined, 'toString', '照合設定']) assert.throws(() => t.ctx.clearStocktakeData(kind), /種類が正しくありません/);
  assert.equal(t.ctx.removeStocktakeFile('CSV', 'ない.csv').archived, '');
  assert.equal(t.ctx.removeStocktakeFile('帳票', 'sample_ハンディ.csv').archived, '');
  assert.equal(t.ss.sheet('ハンディ').data().length, 8);
  assert.equal(t.result().length, 9);
  assert.equal(t.env.lockHeld, false);
});

test('パネルの状態: 取り込んだファイルの一覧を返す', () => {
  const t = setup();
  t.csv(SAMPLE_CSV);
  t.slip(SAMPLE_PDF);
  assert.deepEqual(plain(t.ctx.getStocktakeStatus()), {
    csv: [{ kind: 'CSV', name: 'sample_ハンディ.csv', count: 8 }],
    slip: [{ kind: '帳票', name: 'sample_帳票.pdf', count: 8 }],
    done: false,
  });
});

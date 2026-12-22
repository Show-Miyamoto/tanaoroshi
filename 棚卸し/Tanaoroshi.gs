/**
 * 棚卸照合アプリ（スプレッドシートにバインドした Apps Script）
 *
 *   ハンディCSV ──→「ハンディ」シート ─┐
 *                                     ├─ IDで照合 →「照合結果」シート
 *   スキャンPDF → OCR →「帳票」シート ─┘
 *
 * 必要な設定: サービス「Drive API」v3 を追加（識別子は Drive のまま）
 * 最初に1回: initStocktake を実行（既存の「在庫」「履歴」シートには触りません）
 */

const ST = {
  CONFIG: '照合設定',
  COUNT: 'ハンディ',
  SLIP: '帳票',
  RAW: 'OCR原文',
  RESULT: '照合結果',
  IMPORTS: '取込履歴',
};

const ST_HEAD = {
  [ST.COUNT]: ['ID', '数量', '状態', '元の値', 'ファイル', 'CSV行'],
  [ST.SLIP]: ['ID', '品名（参考）', '帳票数', '状態', '読取った行', 'ファイル', '備考'],
  [ST.RAW]: ['ファイル', '行', '検出ID', '原文'],
  [ST.RESULT]: ['ID', '品名（参考）', '帳票数', '実数', '差異', '判定', '備考'],
  [ST.IMPORTS]: ['日時', '種類', 'ファイル', '件数', 'ハッシュ'],
};

const ST_OK = 'OK';
const ST_CHECK = '要確認';

const ST_DEFAULTS = [
  ['IDの形式（正規表現）', '[A-Z]{1,4}-?\\d{3,10}|\\d{13}', 'A001、AB-1234、13桁JANなどに一致。自社のIDに合わせて狭めるほど誤検出が減ります'],
  ['照合対象ID', '', '空欄=全件。絞るときは A001,A002 のようにカンマ区切り'],
  ['CSVのID列', 1, '左から何列目か'],
  ['CSVの数量列', 2, '左から何列目か。0 = 数量列なし（1行を1個と数える）'],
  ['帳票の数量の位置', 1, 'IDより右にある数値のうち、右端から何番目か。右端が金額なら 2 など'],
];

// ───────────────────────── メニューと初期設定 ─────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('棚卸照合')
    .addItem('照合パネルを開く', 'openStocktakePanel')
    .addSeparator()
    .addItem('初期設定（シート作成）', 'initStocktake')
    .addToUi();
}

function openStocktakePanel() {
  initStocktake();
  SpreadsheetApp.getUi().showSidebar(
    HtmlService.createHtmlOutputFromFile('Panel').setTitle('棚卸照合')
  );
}

/** 足りないシートだけを作る。何度実行してもデータは消えない */
function initStocktake() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss.getSheetByName(ST.CONFIG)) {
    const s = ss.insertSheet(ST.CONFIG);
    s.getRange('B:B').setNumberFormat('@');
    s.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']]).setFontWeight('bold');
    s.getRange(2, 1, ST_DEFAULTS.length, 3).setValues(ST_DEFAULTS.map(r => [r[0], String(r[1]), r[2]]));
    s.setColumnWidth(1, 180).setColumnWidth(2, 260).setColumnWidth(3, 520);
    s.setFrozenRows(1);
  }

  Object.keys(ST_HEAD).forEach(name => {
    if (ss.getSheetByName(name)) return;
    const s = ss.insertSheet(name);
    const head = ST_HEAD[name];
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.setFrozenRows(1);
    // 先頭の0が消えないように、IDの列は文字列として扱う
    const idCol = name === ST.RAW ? 3 : 1;
    if (name !== ST.IMPORTS) s.getRange(1, idCol, s.getMaxRows(), 1).setNumberFormat('@');
    if (name === ST.COUNT || name === ST.SLIP) {
      const rule = SpreadsheetApp.newDataValidation().requireValueInList([ST_OK, ST_CHECK], true).build();
      s.getRange(2, name === ST.COUNT ? 3 : 4, s.getMaxRows() - 1, 1).setDataValidation(rule);
    }
  });
}

function stConfig_() {
  const rows = stRows_(ST.CONFIG);
  const get = i => {
    const hit = rows.find(r => r[0] === ST_DEFAULTS[i][0]);
    return String(hit ? hit[1] : ST_DEFAULTS[i][1]).trim();
  };
  const int = (i, min) => {
    const n = Number(get(i));
    if (!Number.isInteger(n) || n < min) {
      throw new Error(`「${ST.CONFIG}」シートの「${ST_DEFAULTS[i][0]}」は${min}以上の整数にしてください`);
    }
    return n;
  };
  const pattern = get(0);
  try {
    new RegExp(pattern);
  } catch (e) {
    throw new Error('IDの形式（正規表現）に誤りがあります: ' + pattern);
  }
  if (!pattern) throw new Error('IDの形式（正規表現）が空欄です');
  return {
    pattern,
    targets: get(1).split(/[,、\s]+/).map(stNormId_).filter(String),
    csvId: int(2, 1),
    csvQty: int(3, 0),
    slipQty: int(4, 1),
  };
}

// ───────────────────────── パネルから呼ばれる関数 ─────────────────────────

/** @param {{name:string, base64:string}} file */
function importHandyCsv(file) {
  return stLocked_(() => {
    const bytes = Utilities.base64Decode(file.base64);
    const hash = stGuardDuplicate_(bytes, file.name);
    const cfg = stConfig_();

    const blob = Utilities.newBlob(bytes);
    let text = blob.getDataAsString('UTF-8');
    if (text.indexOf('\uFFFD') >= 0) text = blob.getDataAsString('Shift_JIS');

    const parsed = stParseCount_(Utilities.parseCsv(text.replace(/^\uFEFF/, ''), stDelimiter_(text)), cfg);
    if (!parsed.rows.length) throw new Error('取り込める行がありません。「照合設定」のCSV列番号を確認してください');

    stAppend_(ST.COUNT, parsed.rows.map(r => [r.id, r.qty, r.status, r.raw, file.name, r.line]));
    stAppend_(ST.IMPORTS, [[new Date(), 'CSV', file.name, parsed.rows.length, hash]]);
    return {
      name: file.name,
      count: parsed.rows.length,
      check: parsed.rows.filter(r => r.status === ST_CHECK).length,
      note: parsed.header ? `1行目「${parsed.header}」は見出しとして除外` : '',
    };
  });
}

/** @param {{name:string, mime:string, base64:string}} file */
function importSlipScan(file) {
  return stLocked_(() => {
    const bytes = Utilities.base64Decode(file.base64);
    const hash = stGuardDuplicate_(bytes, file.name);
    const cfg = stConfig_();

    const lines = stOcrLines_(Utilities.newBlob(bytes, file.mime, file.name));
    if (!lines.length) throw new Error('文字を読み取れませんでした。解像度や向きを確認してください');

    const parsed = stParseSlip_(lines, cfg);
    stAppend_(ST.RAW, lines.map((t, i) => [file.name, i + 1, parsed.lineIds[i].join(' / '), t]));
    stAppend_(ST.SLIP, parsed.rows.map(r => [r.id, r.name, r.qty, r.status, r.source, file.name, r.note]));
    if (parsed.rows.length) {
      stAppend_(ST.IMPORTS, [[new Date(), '帳票', file.name, parsed.rows.length, hash]]);
    }
    return {
      name: file.name,
      count: parsed.rows.length,
      check: parsed.rows.filter(r => r.status === ST_CHECK).length,
      note: parsed.rows.length
        ? ''
        : 'IDが見つかりません。「OCR原文」を見て「照合設定」のIDの形式を直し、もう一度取り込んでください',
    };
  });
}

/** 照合して「照合結果」を書き直す */
function runReconcile() {
  return stLocked_(() => {
    const cfg = stConfig_();
    const counts = stRows_(ST.COUNT).map(r => ({ id: r[0], qty: r[1], status: r[2] }));
    const slips = stRows_(ST.SLIP).map(r => ({ id: r[0], name: r[1], qty: r[2], status: r[3] }));
    if (!counts.length) throw new Error('ハンディのCSVがまだ取り込まれていません');
    if (!slips.length) throw new Error('帳票がまだ取り込まれていません');

    const rows = stReconcile_(slips, counts, cfg.targets);
    const sheet = stSheet_(ST.RESULT);
    stClear_(ST.RESULT);
    if (rows.length) {
      const range = sheet.getRange(2, 1, rows.length, 7);
      range.setValues(rows.map(r => [stSafe_(r.id), stSafe_(r.name), r.book, r.actual, r.diff, r.verdict, r.note]));
      range.setBackgrounds(rows.map(r => Array(7).fill(ST_COLORS[r.verdict] || null)));
    }
    sheet.activate();
    return stSummary_(rows);
  });
}

/** 新しい棚卸を開始。前回の結果は日時付きのシートに残す */
function startNewStocktake() {
  return stLocked_(() => {
    let archived = '';
    if (stRows_(ST.RESULT).length) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      archived = '結果_' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd_HHmmss');
      stSheet_(ST.RESULT).copyTo(ss).setName(archived);
    }
    [ST.COUNT, ST.SLIP, ST.RAW, ST.RESULT, ST.IMPORTS].forEach(stClear_);
    return archived;
  });
}

/** パネルを開いたときの現在の状態 */
function getStocktakeStatus() {
  const files = stRows_(ST.IMPORTS).map(r => ({ kind: r[1], name: r[2], count: r[3] }));
  return {
    csv: files.filter(f => f.kind === 'CSV'),
    slip: files.filter(f => f.kind === '帳票'),
  };
}

function showStocktakeSheet(name) {
  stSheet_(name).activate();
}

// ───────────────────────── OCR ─────────────────────────

/** PDFや画像をGoogleドキュメントに変換して行の配列を返す。変換後の一時ファイルはゴミ箱へ */
function stOcrLines_(blob) {
  if (typeof Drive === 'undefined') {
    throw new Error('Apps Scriptの「サービス ＋」から Drive API（v3）を追加してください');
  }
  const doc = Drive.Files.create(
    { name: 'OCR一時_' + blob.getName(), mimeType: 'application/vnd.google-apps.document' },
    blob,
    { ocrLanguage: 'ja', fields: 'id' }
  );
  try {
    return stDocLines_(DocumentApp.openById(doc.id).getBody());
  } finally {
    DriveApp.getFileById(doc.id).setTrashed(true);
  }
}

/** 本文を上から順に行にする。表は1行ぶんのセルをタブでつなぐ */
function stDocLines_(body) {
  const lines = [];
  for (let i = 0; i < body.getNumChildren(); i++) {
    const el = body.getChild(i);
    const type = el.getType();
    if (type === DocumentApp.ElementType.TABLE) {
      const table = el.asTable();
      for (let r = 0; r < table.getNumRows(); r++) {
        const row = table.getRow(r);
        const cells = [];
        for (let c = 0; c < row.getNumCells(); c++) {
          cells.push(row.getCell(c).getText().replace(/\s+/g, ' ').trim());
        }
        lines.push(cells.join('\t'));
      }
    } else if (type === DocumentApp.ElementType.PARAGRAPH || type === DocumentApp.ElementType.LIST_ITEM) {
      lines.push(...el.getText().split(/[\r\n\v]+/));
    }
  }
  return lines.map(s => s.trim()).filter(String);
}

// ───────────────────────── 読み取りと照合のロジック（シートに依存しない） ─────────────────────────

/** 全角→半角、大文字化、ハイフンのゆれを統一 */
function stNorm_(s) {
  return String(s === null || s === undefined ? '' : s)
    .normalize('NFKC')
    .toUpperCase()
    .replace(/([A-Z0-9])[‐‑‒–—―−ー](?=[A-Z0-9])/g, '$1-');
}

/** IDを正規化。QRに …/exec?id=A001 のURLが入っている場合はIDだけ取り出す */
function stNormId_(s) {
  let v = String(s === null || s === undefined ? '' : s).normalize('NFKC').trim();
  const m = v.match(/[?&]id=([^&#\s]+)/i);
  if (m) {
    try { v = decodeURIComponent(m[1]); } catch (e) { v = m[1]; }
  }
  return stNorm_(v).trim();
}

/** 数量として読めれば0以上の整数、読めなければ null */
function stQty_(s) {
  const v = stNorm_(s).trim();
  if (!/^(\d+|\d{1,3}(,\d{3})+)(\.0+)?$/.test(v)) return null;
  return Number(v.replace(/,/g, ''));
}

function stDelimiter_(text) {
  const first = text.split(/\r?\n/)[0];
  return first.indexOf('\t') >= 0 ? '\t' : first.indexOf(',') < 0 && first.indexOf(';') >= 0 ? ';' : ',';
}

function stParseCount_(table, cfg) {
  const full = new RegExp(`^(?:${cfg.pattern})$`);
  const rows = [];
  let header = '';
  table.forEach((cols, i) => {
    if (cols.every(c => String(c).trim() === '')) return;
    const raw = String(cols[cfg.csvId - 1] === undefined ? '' : cols[cfg.csvId - 1]).trim();
    const id = stNormId_(raw);
    const qty = cfg.csvQty === 0 ? 1 : stQty_(cols[cfg.csvQty - 1]);
    const idOk = full.test(id);
    if (i === 0 && !idOk && (cfg.csvQty === 0 || qty === null)) {
      header = cols.join(',');
      return;
    }
    rows.push({
      id,
      qty: qty === null ? '' : qty,
      status: idOk && qty !== null ? ST_OK : ST_CHECK,
      raw: cols.join(','),
      line: i + 1,
    });
  });
  return { rows, header };
}

/** 1区間から数値を順に取り出す（0.5mm、500ml、A4、日付などは数量とみなさない） */
function stNumbers_(segment) {
  const s = segment.replace(/(\d)\s*(?:PCS|PC|EA)(?![A-Z0-9])/g, '$1 ');
  const re = /(?<![A-Z0-9.,\-\/])\d[\d,]*(?:\.\d+)?(?![\d.,]*[A-Z\d\-\/])/g;
  return [...s.matchAll(re)].map(m => ({ text: m[0], index: m.index, value: stQty_(m[0].replace(/,$/, '')) }));
}

/**
 * OCRの行からIDと数量を取り出す。
 * 同じ行で数量まで読めたものだけをOKとし、推測が入るものはすべて「要確認」にする。
 */
function stParseSlip_(lines, cfg) {
  const re = new RegExp(`(?<![A-Z0-9])(?:${cfg.pattern})(?![A-Z0-9])`, 'g');
  const norm = lines.map(stNorm_);
  const hits = norm.map(l => [...l.matchAll(re)].filter(m => m[0]));
  const rows = [];

  norm.forEach((line, i) => {
    hits[i].forEach((m, k) => {
      const next = hits[i][k + 1];
      const seg = line.slice(m.index + m[0].length, next ? next.index : undefined);
      const nums = stNumbers_(seg);
      const pick = nums[nums.length - cfg.slipQty];
      const row = { id: m[0], name: '', qty: '', status: ST_CHECK, source: lines[i], note: '' };

      if (pick && pick.value !== null) {
        row.qty = pick.value;
        row.status = ST_OK;
        row.name = seg.slice(0, pick.index).trim();
        if (hits[i].length > 1) {
          row.status = ST_CHECK;
          row.note = '1行に複数のIDがあります';
        } else if (/[^\s\d¥\\:|]$/.test(seg.slice(0, pick.index))) {
          // 「長形3号」のように文字に続く数字は、品名の一部かもしれない
          row.status = ST_CHECK;
          row.note = '品名の中の数字かもしれません';
        }
        row.unit = /^\S/.test(seg.slice(pick.index + pick.text.length));
      } else {
        row.name = seg.trim();
        row.note = '数量を読み取れません';
        // セルが別々の行に分かれた場合：次のIDまで（最大5行）から候補を探す
        if (!next) {
          const tail = [];
          for (let j = i + 1; j < lines.length && j <= i + 5 && !hits[j].length; j++) tail.push(norm[j]);
          const cand = stNumbers_(tail.join(' '));
          const c = cand[cand.length - cfg.slipQty];
          if (c && c.value !== null) {
            row.qty = c.value;
            row.note = '数量は次の行からの推定です';
            row.source = [lines[i]].concat(lines.slice(i + 1, i + 1 + tail.length)).join(' ⏎ ');
          }
        }
      }
      row.name = row.name.replace(/\s+/g, ' ');
      rows.push(row);
    });
  });

  // 数量欄が欠けて「用紙 500枚」の500を拾った行を見つける：単位の有無が多数派と違えば要確認
  const ok = rows.filter(r => r.status === ST_OK);
  const withUnit = ok.filter(r => r.unit).length;
  if (withUnit * 2 !== ok.length) {
    const major = withUnit * 2 > ok.length;
    ok.filter(r => r.unit !== major).forEach(r => {
      r.status = ST_CHECK;
      r.note = '単位の付き方が他の行と違います';
    });
  }
  return { rows, lineIds: hits.map(h => h.map(m => m[0])) };
}

const ST_VERDICTS = [ST_CHECK, '不足', '過剰', '未カウント', '帳票になし', '一致'];
const ST_COLORS = {
  [ST_CHECK]: '#fff2cc',
  '不足': '#f4cccc',
  '過剰': '#cfe2f3',
  '未カウント': '#fce5cd',
  '帳票になし': '#d9d2e9',
};

/** OCRで取り違えやすい文字をそろえたキー（候補の提示だけに使う。自動では同一視しない） */
function stLookalike_(id) {
  return id.replace(/[-\s]/g, '').replace(/[OQD]/g, '0').replace(/[IL]/g, '1')
    .replace(/Z/g, '2').replace(/S/g, '5').replace(/B/g, '8').replace(/G/g, '6');
}

/** 差異 = 実数 − 帳票数（マイナスが不足） */
function stReconcile_(slips, counts, targets) {
  const map = new Map();
  const add = (side, rec) => {
    const id = stNormId_(rec.id);
    const qty = stQty_(rec.qty);
    if (!id && qty === null) return;
    if (!map.has(id)) map.set(id, { id, name: '', book: 0, actual: 0, slipRows: 0, countRows: 0, check: [] });
    const e = map.get(id);
    if (side === 'book') e.slipRows++; else e.countRows++;
    if (qty !== null) e[side] += qty; else e[side + 'Unread'] = true;
    if (rec.name && !e.name) e.name = String(rec.name);
    if (qty === null || rec.status !== ST_OK || !id) {
      const where = side === 'book' ? ST.SLIP : ST.COUNT;
      if (!e.check.includes(where)) e.check.push(where);
    }
  };
  slips.forEach(r => add('book', r));
  counts.forEach(r => add('actual', r));

  let list = [...map.values()];
  const found = new Set(list.map(e => e.id));
  const oneSided = list.filter(e => !e.slipRows || !e.countRows);

  if (targets.length) {
    list = list.filter(e => targets.includes(e.id));
    targets.filter((t, i) => !found.has(t) && targets.indexOf(t) === i).forEach(id =>
      list.push({ id, name: '', book: 0, actual: 0, slipRows: 0, countRows: 0, check: [], absent: true }));
  }

  const rows = list.map(e => {
    const notes = [];
    let verdict;
    let diff = e.actual - e.book;
    if (e.absent) {
      verdict = ST_CHECK;
      diff = '';
      notes.push('指定したIDがどちらのデータにもありません');
    } else if (e.check.length) {
      verdict = ST_CHECK;
      diff = '';
      notes.push(`「${e.check.join('」「')}」シートの要確認行を直してください`);
    } else if (!e.countRows) {
      verdict = '未カウント';
    } else if (!e.slipRows) {
      verdict = '帳票になし';
    } else {
      verdict = diff === 0 ? '一致' : diff < 0 ? '不足' : '過剰';
    }
    if (!e.absent && (!e.slipRows || !e.countRows)) {
      const like = oneSided
        .filter(o => o !== e && !!o.slipRows !== !!e.slipRows && stLookalike_(o.id) === stLookalike_(e.id))
        .map(o => o.id);
      if (like.length) notes.push(`似たID: ${like.join(', ')}（OCRの読み違いかもしれません）`);
    }
    if (e.slipRows > 1) notes.push(`帳票${e.slipRows}行の合計`);
    return {
      id: e.id, name: e.name, verdict, diff, note: notes.join(' / '),
      book: e.slipRows && !e.bookUnread ? e.book : '',
      actual: e.countRows && !e.actualUnread ? e.actual : '',
    };
  });
  const rank = v => ST_VERDICTS.indexOf(v);
  return rows.sort((a, b) =>
    rank(a.verdict) - rank(b.verdict) ||
    Math.abs(Number(b.diff)) - Math.abs(Number(a.diff)) ||
    a.id.localeCompare(b.id));
}

function stSummary_(rows) {
  return {
    total: rows.length,
    verdicts: ST_VERDICTS.map(v => ({ label: v, count: rows.filter(r => r.verdict === v).length })),
  };
}

// ───────────────────────── シート操作の共通処理 ─────────────────────────

function stSheet_(name) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw new Error(`「${name}」シートがありません。メニューの「初期設定」を実行してください`);
  return s;
}

function stRows_(name) {
  const s = stSheet_(name);
  const last = s.getLastRow();
  return last < 2 ? [] : s.getRange(2, 1, last - 1, s.getLastColumn()).getValues();
}

function stAppend_(name, rows) {
  if (!rows.length) return;
  const s = stSheet_(name);
  const start = s.getLastRow() + 1;
  const short = start + rows.length - 1 - s.getMaxRows();
  if (short > 0) s.insertRowsAfter(s.getMaxRows(), short);
  s.getRange(start, 1, rows.length, rows[0].length).setValues(rows.map(r => r.map(stSafe_)));
}

function stClear_(name) {
  const s = stSheet_(name);
  const last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, s.getLastColumn()).clearContent().setBackground(null);
}

/** CSVやOCRの文字列が数式として実行されるのを防ぐ */
function stSafe_(v) {
  return typeof v === 'string' && /^[=+]/.test(v) ? "'" + v : v;
}

/** 同じ中身のファイルを二重に数えない */
function stGuardDuplicate_(bytes, name) {
  const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes));
  const dup = stRows_(ST.IMPORTS).find(r => r[4] === hash);
  if (dup) throw new Error(`${name} は取込み済みのファイル（${dup[2]}）と中身が同じため、取り込みませんでした`);
  return hash;
}

function stLocked_(fn) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

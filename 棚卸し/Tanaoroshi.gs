/**
 * 棚卸照合アプリ（スプレッドシートにバインドした Apps Script）
 *
 *   ハンディCSV ──→「ハンディ」シート ─┐
 *                                     ├─ IDで照合 →「照合結果」シート
 *   スキャンPDF → OCR →「帳票」シート ─┘
 *
 * 照合のキーはIDだけ。IDごとに数量を合計し、「実数 − 帳票数」で過不足を出す。
 * 取り込んだIDはすべて照合する。読み取りがあやしい行も除外せず、備考で知らせる。
 * ハンディCSVのIDと数量以外の列（読取日時など）は照合に使わず、「元の値」に残す。
 *
 * 照合はデータベースのトランザクションのように扱う。
 *   - 成功したら確定：「照合結果」を書き、取込みデータも残す
 *   - 失敗して、前の照合結果がある：結果も取込みデータもそのまま残す
 *   - 失敗して、照合結果がない：ハンディと帳票の取込みデータを両方消し、最初の状態に戻す
 *
 * 必要な設定: appsscript.json をこのリポジトリのものに置き換える。
 * Drive API v3 と Docs API v1 が有効になり、権限は次の3つだけになる。
 *   - このスプレッドシートの読み書き（spreadsheets.currentonly）
 *   - メニューとサイドバーの表示（script.container.ui）
 *   - このアプリが作ったファイルの操作（drive.file。OCRの一時ドキュメントにだけ使う）
 * 外部へデータを送る処理（UrlFetchApp など）はなく、この権限ではできない。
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
  [ST.COUNT]: ['ID', '数量', '元の値', 'ファイル', 'CSV行'],
  [ST.SLIP]: ['ID', '品名（参考）', '帳票数', '読取った行', 'ファイル', '備考'],
  [ST.RAW]: ['ファイル', '行', '検出ID', '原文'],
  [ST.RESULT]: ['ID', '品名（参考）', '帳票数', '実数', '差異', '判定', '備考'],
  [ST.IMPORTS]: ['日時', '種類', 'ファイル', '件数', 'ハッシュ'],
};

/** 文字列として書き込む列。数値や日付への自動変換を防ぎ、IDの先頭の0も残す */
const ST_TEXT_COLS = {
  [ST.COUNT]: [1, 3, 4],
  [ST.SLIP]: [1, 2, 4, 5, 6],
  [ST.RAW]: [1, 3, 4],
  [ST.RESULT]: [1, 2, 7],
  [ST.IMPORTS]: [2, 3, 5],
};

/** 取込みの種類ごとの、データが入るシート */
const ST_KIND_SHEETS = { 'CSV': [ST.COUNT], '帳票': [ST.SLIP, ST.RAW] };

/** 以前の版にあった「状態」列（OK／要確認の選択）の位置。残っていれば取り除く */
const ST_OLD_STATUS_COL = { [ST.COUNT]: 3, [ST.SLIP]: 4 };

/** 帳票の数量が読めなかった行の備考。数量を手で入れたら、この備考は照合結果に出さない */
const ST_NOTE_UNREAD = '数量を読み取れません';

/** 1ファイルの上限。パネル側と同じ値にする */
const ST_MAX_BYTES = 20 * 1024 * 1024;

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

/** 足りないシートだけを作る。何度実行しても取り込んだデータは消えない */
function initStocktake() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (stOldStatusSheets_().length) stLocked_(() => {}); // 古い「状態」列は stLocked_ が取り除く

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
    stFormatRows_(s, name, 2, s.getMaxRows() - 1);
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
  if (!pattern) throw new Error('IDの形式（正規表現）が空欄です');
  try {
    new RegExp(`^(?:${pattern})$`);
  } catch (e) {
    throw new Error('IDの形式（正規表現）に誤りがあります: ' + pattern);
  }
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
    const { name: original, bytes } = stFile_(file);
    const hash = stHash_(bytes);
    const reused = stReuse_('CSV', hash);
    if (reused) return reused;
    const name = stUniqueName_('CSV', original);
    const cfg = stConfig_();

    const blob = Utilities.newBlob(bytes);
    let text = blob.getDataAsString('UTF-8');
    if (text.indexOf('\uFFFD') >= 0) text = blob.getDataAsString('Shift_JIS');
    text = text.replace(/^\uFEFF/, '');

    let table;
    try {
      table = Utilities.parseCsv(text, stDelimiter_(text));
    } catch (e) {
      throw new Error('CSVとして読めませんでした。ハンディから出力したファイルか確認してください');
    }
    const parsed = stParseCount_(table, cfg);
    if (!parsed.rows.length) throw new Error('取り込める行がありません。「照合設定」のCSV列番号を確認してください');

    stAppend_(ST.COUNT, parsed.rows.map(r => [r.id, r.qty, r.raw, name, r.line]));
    stAppend_(ST.IMPORTS, [[new Date(), 'CSV', name, parsed.rows.length, hash]]);
    const oddId = parsed.rows.filter(r => !r.idOk).length;
    const noQty = parsed.rows.filter(r => r.qty === '').length;
    return {
      name,
      count: parsed.rows.length,
      warn: oddId + noQty > 0,
      note: [
        parsed.header && `1行目「${parsed.header}」は見出しとして除外`,
        oddId && `IDの形式に合わない行 ${oddId}件（そのまま照合します）`,
        noQty && `数量を読めない行 ${noQty}件（「${ST.COUNT}」シートの数量に数字を入れてください）`,
      ].filter(Boolean).join('。'),
    };
  });
}

/** @param {{name:string, base64:string}} file 種類はファイルの中身で判定する */
function importSlipScan(file) {
  return stLocked_(() => {
    const { name: original, bytes } = stFile_(file);
    const mime = stSniffMime_(bytes);
    if (!mime) throw new Error('PDF・JPEG・PNG・GIF 以外は取り込めません（拡張子ではなく中身で判定しています）');
    const hash = stHash_(bytes);
    const reused = stReuse_('帳票', hash);
    if (reused) return reused;
    const name = stUniqueName_('帳票', original);
    const cfg = stConfig_();

    const lines = stOcrLines_(Utilities.newBlob(bytes, mime, name));
    if (!lines.length) throw new Error('文字を読み取れませんでした。解像度や向きを確認してください');

    const parsed = stParseSlip_(lines, cfg);
    stAppend_(ST.RAW, lines.map((t, i) => [name, i + 1, parsed.lineIds[i].join(' / '), t]));
    stAppend_(ST.SLIP, parsed.rows.map(r => [r.id, r.name, r.qty, r.source, name, r.note]));
    if (parsed.rows.length) {
      stAppend_(ST.IMPORTS, [[new Date(), '帳票', name, parsed.rows.length, hash]]);
    }
    const doubtful = parsed.rows.filter(r => r.note).length;
    return {
      name,
      count: parsed.rows.length,
      warn: !parsed.rows.length || doubtful > 0,
      note: !parsed.rows.length
        ? 'IDが見つかりません。「OCR原文」を見て「照合設定」のIDの形式を直し、もう一度取り込んでください'
        : doubtful ? `読み取りがあやしい行 ${doubtful}件（「${ST.SLIP}」シートの備考を見てください）` : '',
    };
  });
}

/** 照合して「照合結果」を書き直す。失敗したら stRollback_ で元に戻す */
function runReconcile() {
  return stLocked_(() => {
    const before = stRows_(ST.RESULT);
    let writing = false;
    try {
      const cfg = stConfig_();
      const counts = stRows_(ST.COUNT).map(r => ({ id: r[0], qty: r[1] }));
      const slips = stRows_(ST.SLIP).map(r => ({ id: r[0], name: r[1], qty: r[2], note: r[5] }));
      if (!counts.length) throw new Error('ハンディのCSVがまだ取り込まれていません');
      if (!slips.length) throw new Error('帳票がまだ取り込まれていません');
      const rows = stReconcile_(slips, counts, cfg);
      if (!rows.length) throw new Error('照合できるIDがありません');

      writing = true;
      stWriteResult_(rows.map(r => [r.id, r.name, r.book, r.actual, r.diff, r.verdict, r.note]));
      SpreadsheetApp.flush(); // 書き込みの失敗をここで見つける
      stSheet_(ST.RESULT).activate();
      return Object.assign(stSummary_(rows), { targets: cfg.targets });
    } catch (e) {
      throw new Error(`${String((e && e.message) || e)}。${stRollback_(before, writing)}`);
    }
  });
}

/** 新しい棚卸を開始。取込みデータをすべて消し、前回の結果は日時付きのシートに残す */
function startNewStocktake() {
  return stLocked_(() => {
    const archived = stArchiveResult_();
    stClearImports_();
    return archived;
  });
}

/** 取り込んだファイル1つぶんのデータを消す。kind は 'CSV' か '帳票' */
function removeStocktakeFile(kind, name) {
  if (typeof name !== 'string' || !name) throw new Error('消すファイルが指定されていません');
  return stRemoveImports_(kind, name);
}

/** 取り込んだデータを種類ごとにすべて消す。kind は 'CSV'（ハンディ）か '帳票' */
function clearStocktakeData(kind) {
  return stRemoveImports_(kind, null);
}

/** パネルを開いたときの現在の状態。シートから行が消されたファイルは含めない。done は照合結果があるか */
function getStocktakeStatus() {
  const rows = stRows_(ST.IMPORTS);
  const files = kind => {
    const count = stCountByFile_(kind);
    return rows.filter(r => r[1] === kind && count.has(String(r[2])))
      .map(r => ({ kind, name: String(r[2]), count: count.get(String(r[2])) }));
  };
  return { csv: files('CSV'), slip: files('帳票'), done: stRows_(ST.RESULT).length > 0 };
}

/** このアプリのシートだけを表示する */
function showStocktakeSheet(name) {
  if (!Object.values(ST).includes(name)) throw new Error('このアプリのシートではありません');
  stSheet_(name).activate();
}

// ───────────────────────── 取り込んだデータの消去 ─────────────────────────

/** 取込みデータと取込履歴を消す。name が null ならその種類のすべて。消したファイルはもう一度取り込める */
function stRemoveImports_(kind, name) {
  if (!Object.keys(ST_KIND_SHEETS).includes(kind)) throw new Error('消すデータの種類が正しくありません');
  return stLocked_(() => {
    const hit = v => name === null || String(v) === name;
    // ほかの人が先に消していたら、何もせずに今の一覧を返す
    if (name !== null && !stRows_(ST.IMPORTS).some(r => r[1] === kind && hit(r[2]))) {
      return { archived: '', status: getStocktakeStatus() };
    }
    // 消すデータを使った照合結果は現状と合わなくなるので、日時付きのシートに移す
    const archived = stArchiveResult_();
    stRemoveFileRows_(kind, hit);
    return { archived, status: getStocktakeStatus() };
  });
}

/** ファイル名が hit に合う取込みデータと取込履歴を消す */
function stRemoveFileRows_(kind, hit) {
  ST_KIND_SHEETS[kind].forEach(sheet => {
    const col = ST_HEAD[sheet].indexOf('ファイル');
    stRemoveRows_(sheet, r => hit(r[col]));
  });
  stRemoveRows_(ST.IMPORTS, r => r[1] === kind && hit(r[2]));
}

/** 照合の失敗を取り消し、どうなったかの説明を返す。before は照合前の「照合結果」 */
function stRollback_(before, writing) {
  if (before.length) {
    if (writing) stWriteResult_(before);
    return '前の照合結果と取り込んだデータは、そのまま残しています';
  }
  const had = [ST.COUNT, ST.SLIP].some(name => stRows_(name).length);
  stClear_(ST.RESULT);
  stClearImports_();
  SpreadsheetApp.flush();
  return had
    ? '照合結果がないため、取り込んだデータをすべて消して最初の状態に戻しました。CSVと帳票を選び直してください'
    : 'CSVと帳票を選んでください';
}

/** ハンディと帳票の取込みデータを、取込履歴ごとすべて消す */
function stClearImports_() {
  [ST.COUNT, ST.SLIP, ST.RAW, ST.IMPORTS].forEach(stClear_);
}

/** 照合結果を日時付きのシートに移して空にする。移したシートの名前を返す（結果がなければ空文字） */
function stArchiveResult_() {
  if (!stRows_(ST.RESULT).length) return '';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const base = '結果_' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd_HHmmss');
  let archived = base;
  for (let n = 2; ss.getSheetByName(archived); n++) archived = `${base}_${n}`;
  stSheet_(ST.RESULT).copyTo(ss).setName(archived);
  stClear_(ST.RESULT);
  return archived;
}

// ───────────────────────── 受け取ったファイルの確認 ─────────────────────────

/** パネルから届いたファイルを確かめ、表示用の名前とバイト列を返す */
function stFile_(file) {
  if (!file || typeof file.base64 !== 'string') throw new Error('ファイルを受け取れませんでした');
  // 制御文字と、表示を偽装できる方向制御文字を取り除く
  const name = String(file.name || '')
    .replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069\uFEFF]/g, '')
    .trim()
    .slice(0, 120) || '（名前なし）';
  const tooLarge = '20MBを超えています。分割してください';
  if (file.base64.length > Math.ceil(ST_MAX_BYTES / 3) * 4) throw new Error(tooLarge);
  let bytes;
  try {
    bytes = Utilities.base64Decode(file.base64);
  } catch (e) {
    throw new Error('ファイルを読めませんでした');
  }
  if (!bytes.length) throw new Error('空のファイルです');
  if (bytes.length > ST_MAX_BYTES) throw new Error(tooLarge);
  return { name, bytes };
}

/** 中身の先頭からファイルの種類を判定する。PDF・JPEG・PNG・GIF 以外は空文字 */
function stSniffMime_(bytes) {
  const at = i => (i < bytes.length ? bytes[i] & 0xff : -1);
  const has = (sig, from) => sig.every((v, k) => at(from + k) === v);
  if (has([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0)) return 'image/png';
  if (has([0xff, 0xd8, 0xff], 0)) return 'image/jpeg';
  if (has([0x47, 0x49, 0x46, 0x38], 0)) return 'image/gif';
  // PDFは先頭1024バイト以内に「%PDF-」があればよい（前に余分なバイトが付くことがある）
  const pdf = [0x25, 0x50, 0x44, 0x46, 0x2d];
  for (let i = 0; i <= Math.min(1024, bytes.length - pdf.length); i++) {
    if (has(pdf, i)) return 'application/pdf';
  }
  return '';
}

// ───────────────────────── OCR ─────────────────────────

/** PDFや画像をGoogleドキュメントに変換して行の配列を返す。一時ドキュメントは読み終えたら削除する */
function stOcrLines_(blob) {
  if (typeof Drive === 'undefined' || typeof Docs === 'undefined') {
    throw new Error('Drive API と Docs API が有効になっていません。appsscript.json を置き換えてください');
  }
  const doc = Drive.Files.create(
    { name: 'OCR一時_' + blob.getName(), mimeType: 'application/vnd.google-apps.document' },
    blob,
    { ocrLanguage: 'ja', fields: 'id' }
  );
  try {
    return stDocLines_(Docs.Documents.get(doc.id));
  } finally {
    stDeleteTemp_(doc.id, blob.getName());
  }
}

/** 一時ドキュメントを完全に削除する。できなければゴミ箱へ移す。どちらもできなければ取込みを止めて知らせる */
function stDeleteTemp_(id, name) {
  try {
    Drive.Files.remove(id);
  } catch (e) {
    try {
      Drive.Files.update({ trashed: true }, id);
    } catch (e2) {
      throw new Error(`一時ドキュメント「OCR一時_${name}」を削除できませんでした。Googleドライブから手動で削除してください`);
    }
  }
}

/**
 * Docs API のドキュメントを上から順に行にする。表は1行ぶんのセルをタブでつなぐ
 * @param {{body?: {content?: Object[]}}} doc Docs.Documents.get の戻り値
 */
function stDocLines_(doc) {
  const lines = [];
  (((doc || {}).body || {}).content || []).forEach(el => {
    if (el.table) {
      (el.table.tableRows || []).forEach(row => {
        lines.push((row.tableCells || []).map(c => stDocText_(c.content).replace(/\s+/g, ' ').trim()).join('\t'));
      });
    } else if (el.paragraph) {
      lines.push(...stDocText_([el]).split(/[\r\n\v]+/));
    }
  });
  return lines.map(s => s.trim()).filter(String);
}

/** 段落と表（入れ子を含む）の文字をつなげて返す */
function stDocText_(content) {
  return (content || []).map(el => {
    if (el.paragraph) {
      return (el.paragraph.elements || []).map(p => (p.textRun && p.textRun.content) || '').join('');
    }
    if (el.table) {
      return (el.table.tableRows || [])
        .map(row => (row.tableCells || []).map(c => stDocText_(c.content)).join(' '))
        .join('\n');
    }
    return '';
  }).join('');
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

/** CSVからIDと数量だけを取り出す。IDの形式に合わない行も残す。ほかの列は照合に使わない */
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
      idOk,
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
 * どの行も照合に使う。推測が入る行には、その理由を備考（note）に書く。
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
      const row = { id: m[0], name: '', qty: '', source: lines[i], note: '' };

      if (pick && pick.value !== null) {
        row.qty = pick.value;
        row.name = seg.slice(0, pick.index).trim();
        if (hits[i].length > 1) {
          row.note = '1行に複数のIDがあります';
        } else if (/[^\s\d¥\\:|]$/.test(seg.slice(0, pick.index))) {
          // 「長形3号」のように文字に続く数字は、品名の一部かもしれない
          row.note = '品名の中の数字かもしれません';
        }
        row.unit = /^\S/.test(seg.slice(pick.index + pick.text.length));
      } else {
        row.name = seg.trim();
        row.note = ST_NOTE_UNREAD;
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

  // 数量欄が欠けて「用紙 500枚」の500を拾った行を見つける：単位の有無が多数派と違えば備考に書く
  const ok = rows.filter(r => !r.note);
  const withUnit = ok.filter(r => r.unit).length;
  if (withUnit * 2 !== ok.length) {
    const major = withUnit * 2 > ok.length;
    ok.filter(r => r.unit !== major).forEach(r => { r.note = '単位の付き方が他の行と違います'; });
  }
  return { rows, lineIds: hits.map(h => h.map(m => m[0])) };
}

const ST_VERDICTS = ['照合不可', '不足', '過剰', '未カウント', '帳票になし', '一致'];
const ST_COLORS = {
  '照合不可': '#fff2cc',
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

/**
 * IDをキーに集計し、すべてのIDに判定を付ける。差異 = 実数 − 帳票数（マイナスが不足）
 * 「照合不可」は、両方にあるのに数量が数字でないなど、比べようがないときだけ
 */
function stReconcile_(slips, counts, cfg) {
  const { targets } = cfg;
  const full = new RegExp(`^(?:${cfg.pattern})$`);
  const empty = id => ({ id, name: '', book: 0, actual: 0, slipRows: 0, countRows: 0, slipNotes: [] });
  const map = new Map();
  const add = (side, rec) => {
    const id = stNormId_(rec.id);
    const qty = stQty_(rec.qty);
    if (!id && qty === null) return;
    if (!map.has(id)) map.set(id, empty(id));
    const e = map.get(id);
    if (side === 'book') e.slipRows++; else e.countRows++;
    if (qty !== null) e[side] += qty; else e[side + 'Unread'] = true;
    if (rec.name && !e.name) e.name = String(rec.name);
    const note = String(rec.note || '').trim();
    if (note && note !== ST_NOTE_UNREAD && !e.slipNotes.includes(note)) e.slipNotes.push(note);
  };
  slips.forEach(r => add('book', r));
  counts.forEach(r => add('actual', r));

  let list = [...map.values()];
  const found = new Set(list.map(e => e.id));
  const oneSided = list.filter(e => !e.slipRows || !e.countRows);

  if (targets.length) {
    list = list.filter(e => targets.includes(e.id));
    targets.filter((t, i) => !found.has(t) && targets.indexOf(t) === i)
      .forEach(id => list.push(Object.assign(empty(id), { absent: true })));
  }

  const rows = list.map(e => {
    const notes = [];
    const unread = [
      e.bookUnread && `「${ST.SLIP}」シートの帳票数`,
      e.actualUnread && `「${ST.COUNT}」シートの数量`,
    ].filter(Boolean);
    let verdict;
    let diff = unread.length ? '' : e.actual - e.book;
    if (e.absent) {
      verdict = '照合不可';
      diff = '';
      notes.push('指定したIDがどちらのデータにもありません');
    } else if (!e.id) {
      verdict = '照合不可';
      diff = '';
      notes.push('IDが空欄の行です。IDを入れて、もう一度照合してください');
    } else if (!e.countRows) {
      verdict = '未カウント';
    } else if (!e.slipRows) {
      verdict = '帳票になし';
      if (!full.test(e.id)) notes.push(`「${ST.CONFIG}」のIDの形式に合わないため、帳票から読み取れません`);
    } else if (unread.length) {
      verdict = '照合不可';
    } else {
      verdict = diff === 0 ? '一致' : diff < 0 ? '不足' : '過剰';
    }
    if (unread.length) notes.push(`${unread.join('と')}を数字に直して、もう一度照合してください`);
    if (!e.absent && (!e.slipRows || !e.countRows)) {
      const like = oneSided
        .filter(o => o !== e && !!o.slipRows !== !!e.slipRows && stLookalike_(o.id) === stLookalike_(e.id))
        .map(o => o.id);
      if (like.length) notes.push(`似たID: ${like.join(', ')}（OCRの読み違いかもしれません）`);
    }
    if (e.slipNotes.length) notes.push(`帳票の備考: ${e.slipNotes.join('、')}`);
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

/** シートの末尾に行を足す。足りない行は増やし、増やした行にも書式をつける */
function stAppend_(name, rows) {
  if (!rows.length) return;
  const s = stSheet_(name);
  const start = s.getLastRow() + 1;
  const short = start + rows.length - 1 - s.getMaxRows();
  if (short > 0) s.insertRowsAfter(s.getMaxRows(), short);
  stFormatRows_(s, name, start, rows.length);
  s.getRange(start, 1, rows.length, rows[0].length).setValues(rows.map(r => r.map(stSafe_)));
}

/** 「照合結果」を書き直し、判定ごとに色を付ける */
function stWriteResult_(rows) {
  stClear_(ST.RESULT);
  stAppend_(ST.RESULT, rows);
  stSheet_(ST.RESULT).getRange(2, 1, rows.length, 7)
    .setBackgrounds(rows.map(r => Array(7).fill(ST_COLORS[r[5]] || null)));
}

/** 文字列の列の書式を「書式なしテキスト」にする */
function stFormatRows_(sheet, name, start, count) {
  if (count < 1) return;
  (ST_TEXT_COLS[name] || []).forEach(col => sheet.getRange(start, col, count, 1).setNumberFormat('@'));
}

/** 条件に合う行だけを消し、残りを上に詰める */
function stRemoveRows_(name, drop) {
  const rows = stRows_(name);
  const keep = rows.filter(r => !drop(r));
  if (keep.length === rows.length) return;
  stClear_(name);
  stAppend_(name, keep);
}

/** 以前の版の「状態」列が残っているシート */
function stOldStatusSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return Object.keys(ST_OLD_STATUS_COL).filter(name => {
    const s = ss.getSheetByName(name);
    const col = ST_OLD_STATUS_COL[name];
    return s && s.getMaxColumns() >= col && s.getRange(1, col).getValue() === '状態';
  });
}

function stClear_(name) {
  const s = stSheet_(name);
  const last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, s.getLastColumn()).clearContent().setBackground(null);
}

/**
 * CSVやOCRの文字列が数式として実行されるのを防ぐ。
 * = + - @（全角も）、空白、' で始まる文字列は、先頭に ' を付けて文字列として書き込む
 */
function stSafe_(v) {
  return typeof v === 'string' && /^[=+\-@'＝＋－＠\s]/.test(v) ? "'" + v : v;
}

/** ファイルの中身のハッシュ（SHA-256） */
function stHash_(bytes) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  let hex = '';
  for (let i = 0; i < digest.length; i++) hex += ((digest[i] & 0xff) + 0x100).toString(16).slice(1);
  return 'sha256:' + hex;
}

/** シートに残っている行数をファイルごとに数える */
function stCountByFile_(kind) {
  const sheet = ST_KIND_SHEETS[kind][0];
  const col = ST_HEAD[sheet].indexOf('ファイル');
  const count = new Map();
  stRows_(sheet).forEach(r => count.set(String(r[col]), (count.get(String(r[col])) || 0) + 1));
  return count;
}

/**
 * 同じ中身のファイルが取込み済みなら、二重に数えず、そのデータをそのまま使う。
 * シートの行が手で消されているときは、残った履歴とOCR原文を消し、取り込み直せるようにする（null を返す）
 */
function stReuse_(kind, hash) {
  const hit = stRows_(ST.IMPORTS).find(r => r[1] === kind && r[4] === hash);
  if (!hit) return null;
  const name = String(hit[2]);
  const count = stCountByFile_(kind).get(name);
  if (count) return { name, count, warn: false, reused: true, note: '取込み済みなので、そのまま使います' };
  stRemoveFileRows_(kind, v => String(v) === name);
  return null;
}

/** 同じ名前のファイルには (2) などを付け、ファイルごとに消せるようにする */
function stUniqueName_(kind, name) {
  const used = new Set(stRows_(ST.IMPORTS).filter(r => r[1] === kind).map(r => String(r[2])));
  let unique = name;
  for (let n = 2; used.has(unique); n++) unique = `${name} (${n})`;
  return unique;
}

function stLocked_(fn) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('ほかの人が操作中です。しばらくしてから、もう一度お試しください');
  try {
    // 列の位置がずれたまま読み書きしないよう、どの操作でも先に取り除く
    stOldStatusSheets_().forEach(name => stSheet_(name).deleteColumn(ST_OLD_STATUS_COL[name]));
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

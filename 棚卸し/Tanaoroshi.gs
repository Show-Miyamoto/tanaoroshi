/**
 * 棚卸照合アプリ（スプレッドシートにバインドした Apps Script）
 *
 *   ハンディCSV ──→「ハンディ」シート ─┐
 *                                     ├─ JANコードで照合 →「照合結果」シート
 *   スキャンPDF → OCR →「帳票」シート ─┘
 *
 * ハンディからはJANコード・商品名・理論在庫数を、帳票からはJANコードだけを取り出す。
 * 両方にあるJANコードを「一致」、片方にしかないものを「帳票になし」「ハンディになし」とする。
 * 取り込んだJANコードはすべて照合する。読み取りがあやしい行も除外せず、備考で知らせる。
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
  [ST.COUNT]: ['JANコード', '商品名', '理論在庫数', '元の値', 'ファイル', 'CSV行'],
  [ST.SLIP]: ['JANコード', '読取った行', 'ファイル', '備考'],
  [ST.RAW]: ['ファイル', '行', '検出JAN', '原文'],
  [ST.RESULT]: ['JANコード', '商品名', '理論在庫数', '判定', '備考'],
  [ST.IMPORTS]: ['日時', '種類', 'ファイル', '件数', 'ハッシュ'],
};

/** 文字列として書き込む列。数値や日付への自動変換を防ぎ、JANコードの先頭の0も残す */
const ST_TEXT_COLS = {
  [ST.COUNT]: [1, 2, 4, 5],
  [ST.SLIP]: [1, 2, 3, 4],
  [ST.RAW]: [1, 3, 4],
  [ST.RESULT]: [1, 2, 5],
  [ST.IMPORTS]: [2, 3, 5],
};

/** 取込みの種類ごとの、データが入るシート */
const ST_KIND_SHEETS = { 'CSV': [ST.COUNT], '帳票': [ST.SLIP, ST.RAW] };

/** 最後の1桁（検査数字）が計算と合わないJANコードの備考。両方にあれば読み違いではないので、照合結果に出さない */
const ST_NOTE_CHECK = '最後の1桁（検査数字）が合いません。読み違いかもしれません';

const ST_JAN_FORM = '13桁、または45・49で始まる8桁の数字';

/** 1ファイルの上限。パネル側と同じ値にする */
const ST_MAX_BYTES = 20 * 1024 * 1024;

const ST_TARGETS = '照合対象JAN';

/**
 * CSVから取り出す列。head は見出しの探し方で、上にあるものほど優先する。
 * 「実在庫数」や「理論在庫金額」を理論在庫数と取り違えないよう、狭く書く
 */
const ST_CSV_COLS = {
  jan: { label: 'JANコード', config: 'CSVのJANコード列', head: [/^JAN(コード)?$/i, /JAN/i, /EAN|GTIN/i, /バーコード/] },
  name: { label: '商品名', config: 'CSVの商品名列', head: [/^(商品名|品名)$/, /商品名|品名/] },
  stock: { label: '理論在庫数', config: 'CSVの理論在庫数列', head: [/^理論在庫(数|数量)?$/, /理論(?!.*[額価])/, /^(帳簿)?在庫(数|数量)?$/] },
};

const ST_DEFAULTS = [
  [ST_TARGETS, '', '空欄=全件。絞るときは 4912345670012,49123456 のようにカンマ区切り'],
  [ST_CSV_COLS.jan.config, '', '空欄=見出しから自動で探す。見つからないときは、左から何列目かを数字で入れる'],
  [ST_CSV_COLS.name.config, '', '空欄=見出しから自動で探す。0 = 商品名の列なし'],
  [ST_CSV_COLS.stock.config, '', '空欄=見出しから自動で探す。0 = 理論在庫数の列なし'],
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
  if (stHasOldSheets_()) stLocked_(() => {}); // 以前の版のシートは stLocked_ が別名にして残す
  stCreateSheets_();
}

function stCreateSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(ST.CONFIG)) {
    const s = ss.insertSheet(ST.CONFIG);
    s.getRange('B:B').setNumberFormat('@');
    s.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']]).setFontWeight('bold');
    s.getRange(2, 1, ST_DEFAULTS.length, 3).setValues(ST_DEFAULTS);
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

/** IDと数量で照合していた以前の版のシートがあるか。列の並びが違うので、そのままでは使えない */
function stHasOldSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cell = (name, row, col) => {
    const s = ss.getSheetByName(name);
    return s ? String(s.getRange(row, col).getValue()) : '';
  };
  return [ST.COUNT, ST.SLIP, ST.RESULT].some(name => cell(name, 1, 1) === 'ID') ||
    cell(ST.RAW, 1, 3) === '検出ID' || cell(ST.CONFIG, 2, 1) === 'IDの形式（正規表現）';
}

/** 以前の版のシートを「旧_」で始まる名前に変えて残し、今の版のシートを作る。中身のないシートだけは消す */
function stSetAsideOldSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const old = Object.values(ST).map(name => ss.getSheetByName(name)).filter(Boolean);
  const stamp = stStamp_();
  old.forEach(s => s.setName(stFreeSheetName_(`旧_${s.getName()}_${stamp}`)));
  stCreateSheets_();
  old.filter(s => s.getLastRow() < 2).forEach(s => ss.deleteSheet(s));
}

function stConfig_() {
  const rows = stRows_(ST.CONFIG);
  const get = label => {
    const hit = rows.find(r => r[0] === label);
    return String(hit ? hit[1] : '').normalize('NFKC').trim();
  };
  const cols = {};
  Object.keys(ST_CSV_COLS).forEach(key => {
    const { config } = ST_CSV_COLS[key];
    const min = key === 'jan' ? 1 : 0;
    const v = get(config);
    if (v !== '' && !(/^\d+$/.test(v) && Number(v) >= min)) {
      throw new Error(`「${ST.CONFIG}」シートの「${config}」は、空欄か${min}以上の整数にしてください`);
    }
    cols[key] = v === '' ? null : Number(v);
  });
  return { targets: get(ST_TARGETS).split(/[,、\s]+/).map(stNormJan_).filter(String), cols };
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
    const rows = stParseCount_(table, cfg);

    stAppend_(ST.COUNT, rows.map(r => [r.jan, r.name, r.stock, r.raw, name, r.line]));
    stAppend_(ST.IMPORTS, [[new Date(), 'CSV', name, rows.length, hash]]);
    const oddJan = rows.filter(r => !stIsJan_(r.jan)).length;
    const noStock = cfg.cols.stock === 0 ? 0 : rows.filter(r => r.stock === '').length;
    return {
      name,
      count: rows.length,
      warn: oddJan + noStock > 0,
      note: [
        oddJan && `JANコードがあやしい行 ${oddJan}件`,
        noStock && `理論在庫数を読めない行 ${noStock}件`,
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

    const lines = stOcrLines_(Utilities.newBlob(bytes, mime, name));
    if (!lines.length) throw new Error('文字を読み取れませんでした。解像度や向きを確認してください');

    const found = lines.map(stFindJans_);
    const rows = [];
    found.forEach((jans, i) => jans.forEach(jan => {
      rows.push([jan, lines[i], name, stIsJan_(jan) ? '' : ST_NOTE_CHECK]);
    }));
    stAppend_(ST.RAW, lines.map((t, i) => [name, i + 1, found[i].join(' / '), t]));
    stAppend_(ST.SLIP, rows);
    if (rows.length) stAppend_(ST.IMPORTS, [[new Date(), '帳票', name, rows.length, hash]]);
    const doubtful = rows.filter(r => r[3]).length;
    return {
      name,
      count: rows.length,
      warn: !rows.length || doubtful > 0,
      note: !rows.length
        ? `JANコード（${ST_JAN_FORM}）が見つかりません。「${ST.RAW}」シートで、数字が読めているか確認してください`
        : doubtful ? `JANコードがあやしい行 ${doubtful}件` : '',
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
      const counts = stRows_(ST.COUNT).map(r => ({ jan: r[0], name: r[1], stock: r[2] }));
      const slips = stRows_(ST.SLIP).map(r => ({ jan: r[0], note: r[3] }));
      if (!counts.length) throw new Error('ハンディのCSVがまだ取り込まれていません');
      if (!slips.length) throw new Error('帳票がまだ取り込まれていません');
      const rows = stReconcile_(slips, counts, cfg);
      if (!rows.length) throw new Error('照合できるJANコードがありません');

      writing = true;
      stWriteResult_(rows.map(r => [r.jan, r.name, r.stock, r.verdict, r.note]));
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
  const archived = stFreeSheetName_('結果_' + stStamp_());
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

/** 空白やハイフンで区切られたJANコードを数字だけにする。Excel用の ="4912…" という書き方も外す。ほかの値はそのまま返す */
function stNormJan_(v) {
  const s = String(v === null || v === undefined ? '' : v).normalize('NFKC').trim();
  const digits = s.replace(/^="?([\d\s-]+)"?$/, '$1').replace(/[\s-]/g, '');
  return /^\d+$/.test(digits) && /^[="\d]/.test(s) ? digits : s;
}

/** JANコードの桁数か。8桁は日付や伝票番号と区別できるよう、日本の短縮JAN（45・49で始まる）だけにする */
function stIsJanForm_(jan) {
  return /^(\d{13}|4[59]\d{6})$/.test(jan);
}

/** 桁数と、最後の1桁（検査数字）の両方が正しいJANコードか */
function stIsJan_(jan) {
  if (!stIsJanForm_(jan)) return false;
  const sum = [...jan].reverse().reduce((n, d, i) => n + Number(d) * (i % 2 ? 3 : 1), 0);
  return sum % 10 === 0;
}

/** 理論在庫数として読めれば数値（マイナスと小数も可）、読めなければ null */
function stStock_(s) {
  const v = String(s === null || s === undefined ? '' : s).normalize('NFKC').trim().replace(/^[−‐–—▲△]/, '-');
  if (!/^-?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?$/.test(v)) return null;
  return Number(v.replace(/,/g, '')) + 0;
}

function stDelimiter_(text) {
  const first = text.split(/\r?\n/)[0];
  return first.indexOf('\t') >= 0 ? '\t' : first.indexOf(',') < 0 && first.indexOf(';') >= 0 ? ';' : ',';
}

/** 1行の中から、見出しに合う列の位置（0始まり）を探す。なければ -1 */
function stFindCols_(cells) {
  const heads = cells.map(c => String(c).normalize('NFKC').replace(/\s/g, ''));
  const cols = {};
  Object.keys(ST_CSV_COLS).forEach(key => {
    const re = ST_CSV_COLS[key].head.find(h => heads.some(x => h.test(x)));
    cols[key] = re ? heads.findIndex(x => re.test(x)) : -1;
  });
  return cols;
}

/**
 * CSVの列の位置と、データが始まる行を決める。列は「照合設定」の指定、見出し、の順で決める。
 * 見出しのないCSVは、1列目がJANコードなら「JANコード、商品名、理論在庫数」の順とみなす。
 * 分からない列があれば、推測せずエラーにする
 */
function stCsvLayout_(table, cfg) {
  const keys = Object.keys(ST_CSV_COLS);
  const janAt = (row, col) => stIsJanForm_(stNormJan_((table[row] || [])[col]));
  const firstJan = table.findIndex(r => r.some(c => stIsJanForm_(stNormJan_(c))));

  // 見出しは、最初のJANコードより上にある行のうち、いちばん多くの列が見つかる行（表題の行は飛ばす）
  let head = null;
  let start = 0;
  let best = 0;
  table.slice(0, firstJan < 0 ? undefined : firstJan).forEach((cells, i) => {
    const cols = stFindCols_(cells);
    const score = new Set(keys.map(k => cols[k]).filter(c => c >= 0)).size;
    if (score > best) { best = score; head = cols; start = i + 1; }
  });
  const plain = !head && janAt(0, 0);

  const cols = {};
  keys.forEach((key, i) => {
    const set = cfg.cols[key];
    cols[key] = set !== null ? set - 1 : head ? head[key] : plain ? i : -1;
  });
  const missing = keys.filter(k => cols[k] < 0 && cfg.cols[k] !== 0).map(k => ST_CSV_COLS[k]);
  if (missing.length) {
    throw new Error(`CSVの${missing.map(m => `「${m.label}」`).join('')}の列が分かりません。` +
      `「${ST.CONFIG}」シートの${missing.map(m => `「${m.config}」`).join('')}に、左から何列目かを入れてください`);
  }
  // 列がすべて指定されていて見出しの言葉が分からないときは、1行目が見出しらしければ除く
  if (!head && !janAt(0, cols.jan) && stStock_((table[0] || [])[cols.stock]) === null) start = 1;
  return { cols, start };
}

/** CSVからJANコード・商品名・理論在庫数を取り出す。JANコードの形でない行も残す */
function stParseCount_(table, cfg) {
  const { cols, start } = stCsvLayout_(table, cfg);
  const rows = [];
  table.forEach((cells, i) => {
    if (i < start || cells.every(c => String(c).trim() === '')) return;
    const cell = key => String(cells[cols[key]] === undefined ? '' : cells[cols[key]]).trim();
    const stock = stStock_(cell('stock'));
    rows.push({
      jan: stNormJan_(cell('jan')),
      name: cell('name'),
      stock: stock === null ? '' : stock,
      raw: cells.join(','),
      line: i + 1,
    });
  });
  if (!rows.some(r => stIsJanForm_(r.jan))) {
    throw new Error(`JANコード（${ST_JAN_FORM}）が1件もありません。「${ST.CONFIG}」シートの列番号を確認してください。` +
      'Excelで保存し直したCSVは「4.9E+12」のように桁が崩れるので、ハンディから出力したままのファイルを選んでください');
  }
  return rows;
}

/**
 * OCRの1行からJANコードだけを、左から順に取り出す。品名・数量・日付などは読まない。
 * 13桁の数字は、検査数字が合わなくても読み違いの可能性があるので取り出す。
 * 区切られた数字や8桁の数字は、ほかの番号と区別するため、検査数字などで確かめてから取り出す
 */
function stFindJans_(line) {
  let rest = String(line).normalize('NFKC').replace(/[‐‑‒–—―−]/g, '-').replace(/(JAN|EAN)(?=\d)/gi, '$1 ');
  // 13桁の法人番号と、インボイスの登録番号（T＋13桁）はJANコードではない
  rest = rest.replace(/(法人番号|登録番号)[^\dT]{0,4}T? ?\d(?:[ -]?\d){12}(?!\d)/gi, m => '#'.repeat(m.length));
  const hits = [];
  const take = (re, ok) => {
    rest = rest.replace(re, (m, at) => {
      const jan = m.replace(/\D/g, '');
      if (!ok(jan)) return m;
      hits.push({ jan, at });
      return '#'.repeat(m.length); // 同じ数字を2回取り出さない
    });
  };
  take(/(?<!\d)4[59]\d{11}(?!\d)/g, stIsJan_); // バーコードの線が文字に化けて、番号にくっついていてもよい
  take(/(?<![A-Z\d]|(?<![A-Z])T )\d{13}(?![A-Z\d])/gi, () => true);
  take(/(?<![A-Z\d])\d \d{6} \d{6}(?![A-Z\d])/gi, jan => stIsJan_(jan) || /^4[59]/.test(jan)); // バーコードの下の数字の並び
  take(/(?<![A-Z\d])4[ -]?[59](?:[ -]?\d){11}(?![A-Z\d])/gi, stIsJan_);
  take(/(?<![A-Z\d.,-])4[59]\d\d ?\d{4}(?![A-Z\d-]|[.,]\d)/gi, stIsJan_);
  return hits.sort((a, b) => a.at - b.at).map(h => h.jan);
}

const ST_VERDICTS = ['照合不可', '帳票になし', 'ハンディになし', '一致'];
const ST_COLORS = {
  '照合不可': '#fff2cc',
  '帳票になし': '#f4cccc',
  'ハンディになし': '#cfe2f3',
};

/** 1桁だけ違うか、隣どうしの2桁が入れ替わっているか（候補の提示だけに使う。自動では同一視しない） */
function stLooksLike_(a, b) {
  if (a.length !== b.length) return false;
  const diff = [];
  for (let i = 0; i < a.length && diff.length < 3; i++) if (a[i] !== b[i]) diff.push(i);
  const [i, j] = diff;
  return diff.length === 1 || (diff.length === 2 && j === i + 1 && a[i] === b[j] && a[j] === b[i]);
}

/**
 * JANコードをキーにまとめ、すべてのJANコードに判定を付ける。
 * 商品名と理論在庫数はハンディの値。帳票から分かるのは、JANコードがあるかどうかだけ
 */
function stReconcile_(slips, counts, cfg) {
  const { targets } = cfg;
  const empty = jan => ({ jan, name: '', stocks: [], badStock: false, slipRows: 0, countRows: 0, slipNotes: [], like: [] });
  const map = new Map();
  const entry = jan => {
    if (!map.has(jan)) map.set(jan, empty(jan));
    return map.get(jan);
  };
  counts.forEach(r => {
    const jan = stNormJan_(r.jan);
    const name = String(r.name).trim();
    if (!jan && !name && r.stock === '') return;
    const e = entry(jan);
    e.countRows++;
    if (!e.name) e.name = name;
    const stock = stStock_(r.stock);
    if (stock === null) e.badStock = true;
    else if (!e.stocks.includes(stock)) e.stocks.push(stock);
  });
  slips.forEach(r => {
    const jan = stNormJan_(r.jan);
    if (!jan) return; // 読み違いの行は、JANコードを消せば照合から外せる
    const e = entry(jan);
    e.slipRows++;
    const note = String(r.note || '').trim();
    if (note && note !== ST_NOTE_CHECK && !e.slipNotes.includes(note)) e.slipNotes.push(note);
  });

  let list = [...map.values()];
  const found = new Set(list.map(e => e.jan));

  // 検査数字が合わず、片方にしかないJANコードは、もう片方から似たものを探す
  list.filter(e => stIsJanForm_(e.jan) && !stIsJan_(e.jan) && (!e.slipRows || !e.countRows)).forEach(e => {
    list.forEach(o => {
      if (!(e.slipRows ? o.countRows : o.slipRows) || !stLooksLike_(e.jan, o.jan)) return;
      e.like.push(o.jan);
      if (!o.slipRows || !o.countRows) o.like.push(e.jan);
    });
  });

  if (targets.length) {
    list = list.filter(e => targets.includes(e.jan));
    targets.filter((t, i) => !found.has(t) && targets.indexOf(t) === i)
      .forEach(jan => list.push(Object.assign(empty(jan), { absent: true })));
  }

  const rows = list.map(e => {
    const notes = [];
    let verdict;
    if (e.absent) {
      verdict = '照合不可';
      notes.push('指定したJANコードがどちらのデータにもありません');
    } else if (!e.jan) {
      verdict = '照合不可';
      notes.push(`「${ST.COUNT}」シートに、JANコードが空欄の行が${e.countRows}行あります`);
    } else if (e.slipRows && e.countRows) {
      verdict = '一致';
    } else if (!stIsJanForm_(e.jan)) {
      verdict = '照合不可';
      notes.push(`JANコード（${ST_JAN_FORM}）ではありません`);
    } else {
      verdict = e.slipRows ? 'ハンディになし' : '帳票になし';
      if (!stIsJan_(e.jan)) notes.push(ST_NOTE_CHECK);
    }
    const like = e.like.filter((jan, i) => e.like.indexOf(jan) === i);
    if (like.length) notes.push(`似たJANコード: ${like.join(', ')}`);
    if (e.jan && e.stocks.length > 1) notes.push(`理論在庫数が行によって違います（${e.stocks.join('、')}）`);
    if (e.jan && e.badStock && cfg.cols.stock !== 0) notes.push(`「${ST.COUNT}」シートの理論在庫数が、空欄か数字以外です`);
    if (e.slipNotes.length) notes.push(`帳票の備考: ${e.slipNotes.join('、')}`);
    if (e.jan && e.countRows > 1) notes.push(`ハンディに${e.countRows}行`);
    if (e.slipRows > 1) notes.push(`帳票に${e.slipRows}回`);
    return {
      jan: e.jan,
      name: e.jan ? e.name : '',
      stock: e.jan && e.stocks.length === 1 ? e.stocks[0] : '',
      verdict,
      note: notes.join(' / '),
    };
  });
  const rank = v => ST_VERDICTS.indexOf(v);
  return rows.sort((a, b) => rank(a.verdict) - rank(b.verdict) || a.jan.localeCompare(b.jan));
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
  const head = ST_HEAD[ST.RESULT];
  const verdict = head.indexOf('判定');
  stSheet_(ST.RESULT).getRange(2, 1, rows.length, head.length)
    .setBackgrounds(rows.map(r => Array(head.length).fill(ST_COLORS[r[verdict]] || null)));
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

/** シート名に付ける日時 */
function stStamp_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd_HHmmss');
}

/** まだ使われていないシート名。使われていれば _2 などを付ける */
function stFreeSheetName_(base) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let name = base;
  for (let n = 2; ss.getSheetByName(name); n++) name = `${base}_${n}`;
  return name;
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
    // 列の並びが違うまま読み書きしないよう、どの操作でも先に入れ替える
    if (stHasOldSheets_()) stSetAsideOldSheets_();
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

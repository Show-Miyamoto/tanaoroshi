/**
 * 棚卸照合アプリ（スプレッドシートにバインドした Apps Script）
 *
 *   ハンディのdat ─→「ハンディ」シート（実在庫） ─┐
 *                                                 ├─ コードで照合 →「照合結果」シート
 *   スキャンPDF → OCR →「帳票」シート（理論在庫）─┘
 *
 * ハンディからはコードと実在庫数を、帳票からはコード・商品名・理論在庫数を取り出す。
 * コードは JANコード か PULコード（13〜15桁の数字）。差は「実在庫数 − 理論在庫数」。
 * 読み取りがあやしい行も除外せず、備考で知らせる。
 *
 * 照合に失敗したときは、前の照合結果があれば結果も取込みデータもそのまま残し、
 * なければ取込みデータを両方消して最初の状態に戻す。
 *
 * 必要な設定: appsscript.json をこのリポジトリのものに置き換える（Drive API v3、Docs API v1、最小限の権限）。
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
  [ST.COUNT]: ['コード', '実在庫数', '元の値', 'ファイル', '行'],
  [ST.SLIP]: ['コード', '商品名', '理論在庫数', '読取った行', 'ファイル', '備考'],
  [ST.RAW]: ['ファイル', '行', '検出コード', '原文'],
  [ST.RESULT]: ['コード', '商品名', '理論在庫数', '実在庫数', '差', '判定', '備考'],
  [ST.IMPORTS]: ['日時', '種類', 'ファイル', '件数', 'ハッシュ'],
};

/** 文字列として書き込む列。数値や日付への自動変換を防ぎ、コードの先頭の0も残す */
const ST_TEXT_COLS = {
  [ST.COUNT]: [1, 3, 4],
  [ST.SLIP]: [1, 2, 4, 5, 6],
  [ST.RAW]: [1, 3, 4],
  [ST.RESULT]: [1, 2, 7],
  [ST.IMPORTS]: [2, 3, 5],
};

/** 取込みの種類ごとの、データが入るシート */
const ST_KIND_SHEETS = { [ST.COUNT]: [ST.COUNT], [ST.SLIP]: [ST.SLIP, ST.RAW] };

/** 自動で付ける備考。シートで値を直せば当てはまらなくなるので、照合のときは今の値から付け直す */
const ST_NOTE = {
  check: '最後の1桁がJANコードの検査数字と合いません。PULコードでなければ、読み違いかもしれません',
  code: 'コードを読めません',
  name: '商品名を読めません',
  stock: '理論在庫数を読めません',
};
const ST_NOTE_MANY = '数字が複数あり、最後の数字を理論在庫数としました';

/** 1ファイルの上限。パネル側と同じ値にする */
const ST_MAX_BYTES = 20 * 1024 * 1024;

const ST_CFG = { targets: '照合対象コード', pul: 'PULの桁数', code: 'datのコードの位置', stock: 'datの在庫数の位置' };

const ST_DEFAULTS = [
  [ST_CFG.targets, '', '空欄=全件。絞るときは 4912345670014,1234 のようにカンマ区切り'],
  [ST_CFG.pul, '13-15', '13-15 は13〜15桁。15 は15桁だけ。0 = PULコードを使わない。空欄は 13-15 と同じ'],
  [ST_CFG.code, '', '空欄=自動。3 = 区切られた3列目。13-25 = 13文字目から25文字目（固定長のとき）'],
  [ST_CFG.stock, '', '空欄=自動。書き方は上と同じ。0 = 在庫数の列がなく、1行を1個と数える'],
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

/** 列の並びが違う、以前の版のシートがあるか */
function stHasOldSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const oldHead = (name, col) => {
    const s = ss.getSheetByName(name);
    const v = s ? String(s.getRange(1, col).getValue()) : '';
    return v !== '' && v !== ST_HEAD[name][col - 1];
  };
  if (oldHead(ST.COUNT, 1) || oldHead(ST.SLIP, 1) || oldHead(ST.RESULT, 1) || oldHead(ST.RAW, 3)) return true;
  if (!ss.getSheetByName(ST.CONFIG)) return false;
  const rows = stRows_(ST.CONFIG);
  return rows.length > 0 && !rows.some(r => r[0] === ST_CFG.targets);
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

/** 「照合設定」を読む。位置は {col} か {from, to}（0始まり）、自動なら null、在庫数の列なしなら 0 */
function stConfig_() {
  const rows = stRows_(ST.CONFIG);
  const get = label => {
    const hit = rows.find(r => r[0] === label);
    return String(hit ? hit[1] : '').normalize('NFKC').trim();
  };
  const range = (label, help) => {
    const v = get(label);
    if (v === '') return null;
    const m = v.match(/^(\d{1,4})(?:\s*[-~]\s*(\d{1,4}))?$/);
    if (!m || (m[2] && (Number(m[1]) < 1 || Number(m[2]) < Number(m[1])))) {
      throw new Error(`「${ST.CONFIG}」シートの「${label}」は、${help}のように書いてください`);
    }
    return { a: Number(m[1]), b: m[2] ? Number(m[2]) : null };
  };
  const position = label => {
    const r = range(label, '空欄か、3 か、13-25 ');
    if (!r) return null;
    if (r.a === 0) return 0;
    return r.b ? { from: r.a - 1, to: r.b } : { col: r.a - 1 };
  };
  const code = position(ST_CFG.code);
  if (code === 0) throw new Error(`「${ST.CONFIG}」シートの「${ST_CFG.code}」は、空欄か1以上にしてください`);
  const digits = range(ST_CFG.pul, '13-15 か、15 ') || { a: 13, b: 15 };
  // 8桁以下は、日付や数量と見分けられない
  if (digits.a && digits.a < 9) throw new Error(`「${ST.CONFIG}」シートの「${ST_CFG.pul}」は、9桁以上にしてください`);
  return {
    targets: get(ST_CFG.targets).split(/[,、\s]+/).map(stNormCode_).filter(String),
    pul: digits.a ? { min: digits.a, max: digits.b || digits.a } : null,
    code,
    stock: position(ST_CFG.stock),
  };
}

// ───────────────────────── パネルから呼ばれる関数 ─────────────────────────

/** @param {{name:string, base64:string}} file ハンディのdatファイル */
function importHandyDat(file) {
  return stImport_(ST.COUNT, file, (bytes, name) => {
    const cfg = stConfig_();
    const blob = Utilities.newBlob(bytes);
    let text = blob.getDataAsString('UTF-8');
    if (text.indexOf('\uFFFD') >= 0) text = blob.getDataAsString('Shift_JIS');
    const rows = stParseDat_(text, cfg);
    stAppend_(ST.COUNT, rows.map(r => [r.code, r.stock, r.raw, name, r.line]));
    return { count: rows.length, doubtful: rows.filter(r => stCodeNote_(r.code, cfg.pul) || r.stock === '').length };
  });
}

/** @param {{name:string, base64:string}} file 帳票のPDFか画像。種類はファイルの中身で判定する */
function importSlipScan(file) {
  return stImport_(ST.SLIP, file, (bytes, name) => {
    const { pul } = stConfig_();
    const mime = stSniffMime_(bytes);
    if (!mime) throw new Error('PDF・JPEG・PNG・GIF 以外は取り込めません（拡張子ではなく中身で判定しています）');
    const lines = stOcrLines_(Utilities.newBlob(bytes, mime, name));
    if (!lines.length) throw new Error('文字を読み取れませんでした。解像度や向きを確認してください');

    const items = stParseSlip_(lines, pul);
    const codes = lines.map(() => []);
    items.forEach(r => codes[r.line].push(r.code));
    stAppend_(ST.RAW, lines.map((t, i) => [name, i + 1, codes[i].join(' / '), t]));
    const rows = items.map(r => [r.code, r.name, r.stock, lines[r.line], name, stSlipNotes_(r, pul).join(' / ')]);
    stAppend_(ST.SLIP, rows);
    return {
      count: rows.length,
      doubtful: rows.filter(r => r[5]).length,
      note: rows.length ? '' : `コードが見つかりません。「${ST.RAW}」シートで、数字が読めているか確認してください`,
    };
  });
}

/** 取込みの共通処理。read はデータをシートに書き、{count, doubtful, note} を返す */
function stImport_(kind, file, read) {
  return stLocked_(() => {
    const { name: original, bytes } = stFile_(file);
    const hash = stHash_(bytes);
    const reused = stReuse_(kind, hash);
    if (reused) return reused;
    const name = stUniqueName_(kind, original);
    const { count, doubtful, note } = read(bytes, name);
    if (count) stAppend_(ST.IMPORTS, [[new Date(), kind, name, count, hash]]);
    return { name, count, warn: !count || doubtful > 0, note: note || (doubtful ? `確認が必要な行 ${doubtful}件` : '') };
  });
}

/** 照合して「照合結果」を書き直す。失敗したら stRollback_ で元に戻す */
function runReconcile() {
  return stLocked_(() => {
    const before = stRows_(ST.RESULT);
    let writing = false;
    try {
      const cfg = stConfig_();
      const counts = stRows_(ST.COUNT).map(([code, stock]) => ({ code, stock }));
      const slips = stRows_(ST.SLIP).map(([code, name, stock, , , note]) => ({ code, name, stock, note }));
      if (!counts.length) throw new Error('ハンディのdatファイルがまだ取り込まれていません');
      if (!slips.length) throw new Error('帳票がまだ取り込まれていません');
      const rows = stReconcile_(slips, counts, cfg);
      if (!rows.length) throw new Error('照合できるコードがありません');

      writing = true;
      stWriteResult_(rows.map(r => [r.code, r.name, r.theory, r.actual, r.diff, r.verdict, r.note]));
      SpreadsheetApp.flush(); // 書き込みの失敗をここで見つける
      stSheet_(ST.RESULT).activate();
      return {
        total: rows.length,
        verdicts: ST_VERDICTS.map(v => ({ label: v, count: rows.filter(r => r.verdict === v).length })),
        targets: cfg.targets,
      };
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

/** 取り込んだデータを種類ごとにすべて消す。kind は 'ハンディ' か '帳票' */
function clearStocktakeData(kind) {
  if (!Object.keys(ST_KIND_SHEETS).includes(kind)) throw new Error('消すデータの種類が正しくありません');
  return stLocked_(() => {
    // 消すデータを使った照合結果は現状と合わなくなるので、日時付きのシートに移す
    const archived = stArchiveResult_();
    stRemoveFileRows_(kind, () => true);
    return { archived, status: getStocktakeStatus() };
  });
}

/** 種類ごとにデータがあるか。done は照合結果があるか */
function getStocktakeStatus() {
  const has = name => stRows_(name).length > 0;
  return { [ST.COUNT]: has(ST.COUNT), [ST.SLIP]: has(ST.SLIP), done: has(ST.RESULT) };
}

/** このアプリのシートだけを表示する */
function showStocktakeSheet(name) {
  if (!Object.values(ST).includes(name)) throw new Error('このアプリのシートではありません');
  stSheet_(name).activate();
}

// ───────────────────────── 取り込んだデータの消去 ─────────────────────────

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
    ? '照合結果がないため、取り込んだデータをすべて消して最初の状態に戻しました。datファイルと帳票を選び直してください'
    : 'datファイルと帳票を選んでください';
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

// ───────────────────────── コードと数量の読み方 ─────────────────────────

/** 空白やハイフンで区切られたコードを数字だけにする。ほかの値はそのまま返す */
function stNormCode_(v) {
  const s = String(v === null || v === undefined ? '' : v).normalize('NFKC').trim();
  return /^\d[\d\s-]*$/.test(s) ? s.replace(/\D/g, '') : s;
}

/** JANコードの桁数か。8桁は日付などと区別できるよう、日本の短縮JAN（45・49で始まる）だけにする */
function stIsJanForm_(code) {
  return /^(\d{13}|4[59]\d{6})$/.test(code);
}

/** 桁数と、最後の1桁（検査数字）の両方が正しいJANコードか */
function stIsJan_(code) {
  if (!stIsJanForm_(code)) return false;
  const sum = [...code].reverse().reduce((n, d, i) => n + Number(d) * (i % 2 ? 3 : 1), 0);
  return sum % 10 === 0;
}

function stIsPul_(code, pul) {
  return !!pul && /^\d+$/.test(code) && code.length >= pul.min && code.length <= pul.max;
}

/** 20261226090100 のような日時か。14桁のPULコードと見分ける */
function stIsStamp_(code) {
  return /^20\d\d(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])([01]\d|2[0-3])[0-5]\d[0-5]\d$/.test(code);
}

/**
 * コードの問題点。問題がなければ空文字。
 * 検査数字が合わない13桁は、PULコードとして正しい。国内のJANコード（45・49）に見えるものだけ、念のため知らせる
 */
function stCodeNote_(code, pul) {
  if (stIsJan_(code)) return '';
  if (stIsPul_(code, pul) && !/^4[59]\d{11}$/.test(code)) return '';
  if (stIsJanForm_(code)) return ST_NOTE.check;
  return code ? 'JANコードでもPULコードでもありません' : ST_NOTE.code;
}

/** 在庫数として読めれば数値（マイナスと小数も可）、読めなければ空文字 */
function stStock_(s) {
  const v = String(s === null || s === undefined ? '' : s).normalize('NFKC').trim()
    .replace(/^[−‐–—▲△]/, '-').replace(/^\+/, '');
  return /^-?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?$/.test(v) ? Number(v.replace(/,/g, '')) + 0 : '';
}

// ───────────────────────── ハンディのdatファイル ─────────────────────────

/** datの1行ずつからコードと在庫数を取り出す。コードの形でない行も残す */
function stParseDat_(text, cfg) {
  const lines = text.replace(/[\uFEFF\u0000\u001a]/g, '').split(/\r\n|\r|\n/)
    .map((raw, i) => ({ raw, line: i + 1 })).filter(r => r.raw.trim());
  const mark = ['\t', ',', ';'].find(d => lines.filter(r => r.raw.includes(d)).length * 2 > lines.length);
  // 引用符の中の区切り文字では分けない
  const split = mark && new RegExp(`${mark}(?=(?:[^"]*"[^"]*")*[^"]*$)`);
  lines.forEach(r => {
    r.cells = (mark ? r.raw.split(split) : r.raw.trim().split(/\s+/)).map(c => c.trim().replace(/^"(.*)"$/, '$1'));
  });

  const pos = stDatLayout_(lines, !!mark, cfg);
  const at = (r, p) => (p.col === undefined ? r.raw.slice(p.from, p.to) : r.cells[p.col] || '').trim();
  const rows = lines.map(r => ({
    code: stNormCode_(at(r, pos.code)),
    stock: pos.stock === 0 ? 1 : stStock_(at(r, pos.stock)),
    raw: r.raw,
    line: r.line,
  }));
  if (rows.length && !/\d/.test(rows[0].code) && (pos.stock === 0 || rows[0].stock === '')) rows.shift(); // 見出し
  if (!rows.some(r => stIsJanForm_(r.code) || stIsPul_(r.code, cfg.pul))) {
    throw new Error(`JANコードもPULコードも見つかりません。「${ST.CONFIG}」シートの「${ST_CFG.code}」と「${ST_CFG.pul}」を確認してください`);
  }
  return rows;
}

/** コードと在庫数の位置を決める。設定があればそれを使い、なければ探す。1つに決まらないときは推測せずエラーにする */
function stDatLayout_(lines, marked, cfg) {
  const unknown = label => new Error(`datファイルの${label === ST_CFG.code ? 'コード' : '在庫数'}の位置が分かりません。` +
    `「${ST.CONFIG}」シートの「${label}」に、左から何列目か（例: 3）、何文字目から何文字目か（例: 13-25）を入れてください`);
  const most = test => lines.filter(test).length * 2 > lines.length;
  const width = Math.max(0, ...lines.map(r => r.cells.length));
  const cols = [...Array(width).keys()];
  const even = marked || (width > 1 && lines.every(r => r.cells.length === width));

  let { code, stock } = cfg;
  if (!code && even) {
    const value = (r, c) => stNormCode_(r.cells[c]);
    const isCode = v => stIsJan_(v) || (stIsPul_(v, cfg.pul) && !stIsStamp_(v));
    const score = cols.map(c => lines.filter(r => isCode(value(r, c))).length);
    let hits = cols.filter(c => score[c] * 2 > lines.length);
    if (!hits.length) hits = cols.filter(c => score[c] > 0 && score[c] === Math.max(...score));
    // JANコードの列とPULコードの列が両方あれば、JANコードの列を使う
    if (hits.length > 1) hits = hits.filter(c => most(r => stIsJan_(value(r, c))));
    if (hits.length === 1) code = { col: hits[0] };
  }
  if (!code && !marked) code = stFixedCode_(lines);
  if (!code) throw unknown(ST_CFG.code);

  if (stock === null && code.col !== undefined) {
    // コードより右にある、日付や別のコードでない数字の列。左の列は端末番号などと区別できないので使わない
    const right = cols.filter(c => c > code.col && most(r => {
      const v = r.cells[c] || '';
      return stStock_(v) !== '' && !/^(20\d{6}|\d{9,})$/.test(v);
    }));
    if (right.length === 1) stock = { col: right[0] };
  } else if (stock === null && most(r => /^[+-]?\d{1,6}$/.test(r.raw.slice(code.to).trim()))) {
    stock = { from: code.to };
  }
  if (stock === null) throw unknown(ST_CFG.stock);
  return { code, stock };
}

/**
 * 固定長の行で、コードの始まりと終わりを探す。正しいJANコードがいちばん多く並ぶ位置を始まりとし、
 * 短いコードを埋めた空白から終わりを決める。桁数の違うコードを途中で切らないよう、決め手がなければ null を返す
 */
function stFixedCode_(lines) {
  const isJanAt = (raw, i) => /^\d{13}$/.test(raw.slice(i, i + 13)) && stIsJan_(raw.slice(i, i + 13));
  const score = [];
  lines.forEach(({ raw }) => {
    for (let i = 0; i + 13 <= raw.length; i++) {
      if (isJanAt(raw, i)) score[i] = (score[i] || 0) + (/^4[59]/.test(raw.slice(i)) ? 3 : 1); // 国内のJANコードを重く数える
    }
  });
  const best = score.reduce((a, b) => Math.max(a, b), 0);
  const starts = Object.keys(score).filter(i => score[i] === best).map(Number);
  if (starts.length !== 1) return null;
  const from = starts[0];
  const jans = lines.filter(r => isJanAt(r.raw, from)).length;
  const ends = new Set(lines.map(r => r.raw.slice(from).match(/^\d+ +(?=\S)/)).filter(Boolean).map(m => from + m[0].length));
  if (!ends.size) return jans === lines.length ? { from, to: from + 13 } : null;
  const [to] = ends;
  const whole = lines.every(r => /^\d+ *$/.test(r.raw.slice(from, to)));
  return ends.size === 1 && to >= from + 13 && whole && jans * 2 > lines.length ? { from, to } : null;
}

// ───────────────────────── 帳票 ─────────────────────────

const ST_SLIP_COLS = {
  code: [/JAN|EAN|PLU|PUL|バーコード/i, /コード|品番/],
  name: [/商品名|品名/],
  stock: [/理論(?!.*[額価])/, /^(帳簿)?在庫(数|数量)?$/, /^数量?$/],
};
const ST_SLIP_WORD = /^(JAN|EAN|PLU|PUL|バーコード|商品|コード|番号|品番|品名|名|理論|帳簿|在庫|数量|数|単価|金額|備考|No\.?|[\s・/／（）()|])+$/i;
const ST_TOTAL = /^(合計|小計|総計|計)/;

/** 表の見出しの行なら、各列の位置を返す。コード・商品名・数量がそろわなければ null */
function stSlipHead_(cells) {
  const heads = cells.map(c => c.normalize('NFKC').replace(/\s/g, ''));
  const find = key => ST_SLIP_COLS[key]
    .map(re => heads.map((h, i) => (re.test(h) && !/\d{4}/.test(h) ? i : -1)).filter(i => i >= 0))
    .find(hits => hits.length) || [];
  const head = { width: cells.length, codes: find('code'), name: find('name')[0], stock: find('stock')[0] };
  return head.width > 2 && head.codes.length && head.name !== undefined && head.stock !== undefined ? head : null;
}

/**
 * OCRの行からコード・商品名・理論在庫数を取り出す。
 * 見出しのある表は列の位置で、それ以外は「コード 商品名 数量」の並びとして読む。
 * コードと商品名と数量が別々の行に分かれていても、対応がはっきりしていればつなぐ
 * @return {{code:string, name:string, stock:(number|string), many:boolean, line:number}[]}
 */
function stParseSlip_(lines, pul) {
  const items = [];
  const flow = []; // 表の外の行。item か text か num のどれか1つを持つ
  let head = null;
  lines.forEach((line, i) => {
    const cells = line.split('\t').map(c => c.trim());
    const newHead = stSlipHead_(cells);
    if (newHead) {
      head = newHead;
    } else if (head && cells.length === head.width) {
      const inCols = head.codes.map(c => cells[c]);
      const code = inCols.map(c => (stFindCodes_(c, pul)[0] || {}).code).find(Boolean) ||
        inCols.map(stNormCode_).find(c => stIsPul_(c, pul)) || '';
      const name = cells[head.name];
      const stock = stStock_(cells[head.stock].replace(/\s*(個|本|枚|箱|袋|冊|点|台|缶|ケース)$/, ''));
      if (code || (name && stock !== '' && !ST_TOTAL.test(name))) {
        items.push({ code, name, stock, many: false, line: i });
      }
    } else {
      const hits = stLineItems_(line, pul).map(r => Object.assign(r, { line: i }));
      items.push(...hits);
      if (hits.length) flow.push(...hits.map(item => ({ item })));
      else if (stStock_(line) !== '') flow.push({ num: stStock_(line) });
      else if (/[\p{L}\p{N}]/u.test(line) && !ST_SLIP_WORD.test(line)) flow.push({ text: line });
    }
  });
  stJoinLines_(flow);
  return items;
}

/** 1行の文章から、コードごとに商品名と数量を取り出す */
function stLineItems_(line, pul) {
  const hits = stFindCodes_(line, pul);
  return hits.map(({ code, at, end }, i) => {
    const item = Object.assign({ code }, stTail_(line.slice(end, i + 1 < hits.length ? hits[i + 1].at : undefined)));
    // 商品名がコードの左にある帳票。バーコードの線が化けた文字と区別するため、日本語があるものだけ
    const left = i ? '' : line.slice(0, at).replace(/^\s*\d{1,3}\s+/, '').trim().replace(/\s+/g, ' ');
    if (!item.name && /[ぁ-んァ-ヶ一-龠ｦ-ﾟ]/.test(left)) item.name = left.replace(/\s*(JAN|EAN|PUL|PLU)(コード)?[:：]?$/i, '');
    return item;
  });
}

/** 「商品名 数量」を分ける。末尾に数字が続くときは最後を数量とし、many で知らせる */
function stTail_(text) {
  const parts = text.split(text.includes('\t') ? /\t/ : /\s+/).map(s => s.trim()).filter(s => /[\p{L}\p{N}]/u.test(s));
  const nums = [];
  while (parts.length && stStock_(parts[parts.length - 1]) !== '') nums.unshift(stStock_(parts.pop()));
  return { name: parts.join(' '), stock: nums.length ? nums[nums.length - 1] : '', many: nums.length > 1 };
}

/** コードだけの行に、続く行の商品名と数量をつなぐ */
function stJoinLines_(flow) {
  for (let i = 0; i < flow.length;) {
    const run = [];
    while (i < flow.length && flow[i].item) run.push(flow[i++].item);
    const rest = [];
    while (i < flow.length && !flow[i].item) rest.push(flow[i++]);
    const open = run.filter(r => !r.name || r.stock === '');
    const last = run[run.length - 1];
    if (open.length === 1 && open[0] === last) {
      // コード、商品名、数量が1件ずつ縦に並ぶ
      for (const { text, num } of rest.slice(0, 2)) {
        if (num !== undefined && last.stock === '') last.stock = num;
        else if (text !== undefined && !last.name && !ST_TOTAL.test(text)) {
          const tail = stTail_(text);
          last.name = tail.name;
          if (last.stock === '') Object.assign(last, { stock: tail.stock, many: tail.many });
        } else break;
      }
    } else if (open.length > 1 && open.length === run.length) {
      // 列ごとにまとめて読まれた表。件数がぴったり合うときだけ対応させる
      const n = run.length;
      const lacks = { text: run.every(r => !r.name), num: run.every(r => r.stock === '') };
      const groups = [];
      while (rest.length) {
        const key = rest[0].text !== undefined ? 'text' : 'num';
        const group = [];
        while (rest.length && rest[0][key] !== undefined) group.push(rest.shift()[key]);
        groups.push({ key, group });
      }
      ['text', 'num'].filter(key => lacks[key]).forEach(key => {
        const same = groups.slice(0, 2).filter(g => g.key === key);
        if (same.length !== 1 || same[0].group.length !== n) return;
        run.forEach((r, k) => { r[key === 'text' ? 'name' : 'stock'] = same[0].group[k]; });
      });
    }
  }
}

/** 帳票の行に付ける備考 */
function stSlipNotes_(r, pul) {
  return [
    stCodeNote_(r.code, pul),
    !r.name && ST_NOTE.name,
    r.stock === '' && ST_NOTE.stock,
    r.many && ST_NOTE_MANY,
  ].filter(Boolean);
}

/**
 * 1行からJANコードとPULコードを、その位置と一緒に左から順に取り出す。
 * 13桁の数字は、検査数字が合わなくてもPULコードか読み違いなので取り出す。
 * 区切られた数字や8桁の数字は、ほかの番号と区別するため、検査数字などで確かめてから取り出す
 */
function stFindCodes_(line, pul) {
  // 位置がずれないよう、1文字ずつ同じ長さのまま置き換える
  const same = m => '#'.repeat(m.length);
  let rest = String(line).replace(/[^\u0000-\u007f]/g, c => (c.normalize('NFKC').length === 1 ? c.normalize('NFKC') : c))
    .replace(/[‐‑‒–—―−]/g, '-').replace(/(JAN|EAN|PUL|PLU)(?=\d)/gi, '   ');
  // 13桁の法人番号と、インボイスの登録番号（T＋13桁）は商品のコードではない
  rest = rest.replace(/(法人番号|登録番号)[^\dT]{0,4}T? ?\d(?:[ -]?\d){12}(?!\d)/gi, same);
  const hits = [];
  const take = (re, ok) => {
    rest = rest.replace(re, (m, at) => {
      const code = m.replace(/\D/g, '');
      if (!ok(code)) return m;
      hits.push({ code, at, end: at + m.length });
      return same(m); // 同じ数字を2回取り出さない
    });
  };
  take(/(?<!\d)4[59]\d{11}(?!\d)/g, stIsJan_); // バーコードの線が文字に化けて、番号にくっついていてもよい
  take(/(?<![A-Z\d]|(?<![A-Z])T )\d{13}(?![A-Z\d])/gi, () => true);
  // 桁の区切りは見ない。I と l は、バーコードの線が化けた文字とみなす
  if (pul) take(new RegExp(`(?<![A-HJKM-Z\\d.,-])\\d{${pul.min},${pul.max}}(?![A-Z\\d-]|[.,]\\d)`, 'gi'), code => !stIsStamp_(code));
  take(/(?<![A-Z\d])\d \d{6} \d{6}(?![A-Z\d])/gi, code => stIsJan_(code) || /^4[59]/.test(code)); // バーコードの下の数字の並び
  take(/(?<![A-Z\d])4[ -]?[59](?:[ -]?\d){11}(?![A-Z\d])/gi, stIsJan_);
  take(/(?<![A-Z\d.,-])4[59]\d\d ?\d{4}(?![A-Z\d-]|[.,]\d)/gi, stIsJan_);
  return hits.sort((a, b) => a.at - b.at);
}

// ───────────────────────── 照合 ─────────────────────────

const ST_VERDICTS = ['照合不可', '帳票になし', 'ハンディになし', '差異あり', '一致'];
const ST_COLORS = {
  '照合不可': '#fff2cc',
  '帳票になし': '#f4cccc',
  'ハンディになし': '#cfe2f3',
  '差異あり': '#fce5cd',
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
 * コードごとにまとめ、すべてに判定を付ける。
 * 実在庫数は同じコードの行を足す（棚ごとに数えるため）。理論在庫数は商品ごとの値なので足さない
 */
function stReconcile_(slips, counts, cfg) {
  const { targets, pul } = cfg;
  const map = new Map();
  const entry = code => {
    if (!map.has(code)) map.set(code, { code, name: '', theories: [], actuals: [], slipRows: 0, countRows: 0, notes: [], like: [] });
    return map.get(code);
  };
  counts.forEach(r => {
    const code = stNormCode_(r.code);
    if (!code && r.stock === '') return;
    const e = entry(code);
    e.countRows++;
    e.actuals.push(stStock_(r.stock));
  });
  slips.forEach(r => {
    const code = stNormCode_(r.code);
    if (!code) return; // 商品でない行は、コードを消せば照合から外せる
    const e = entry(code);
    e.slipRows++;
    if (!e.name) e.name = String(r.name).trim();
    const stock = stStock_(r.stock);
    if (!e.theories.includes(stock)) e.theories.push(stock);
    String(r.note || '').split(' / ').map(s => s.trim())
      .filter(s => s && !Object.values(ST_NOTE).includes(s) && !e.notes.includes(s))
      .forEach(s => e.notes.push(s));
  });

  let list = [...map.values()];
  // 片方にしかないコードどうしで、似たものを探す。両方とも正しいJANコードなら、別の商品なので知らせない
  const slipOnly = list.filter(e => e.code && !e.countRows);
  const countOnly = list.filter(e => e.code && !e.slipRows);
  slipOnly.forEach(a => countOnly.forEach(b => {
    if (!stLooksLike_(a.code, b.code) || (stIsJan_(a.code) && stIsJan_(b.code))) return;
    a.like.push(b.code);
    b.like.push(a.code);
  }));
  if (targets.length) {
    targets.forEach(entry);
    list = [...map.values()].filter(e => targets.includes(e.code));
  }

  const rank = r => ST_VERDICTS.indexOf(r.verdict);
  return list.map(e => stJudge_(e, pul)).sort((a, b) => rank(a) - rank(b) || a.code.localeCompare(b.code));
}

/** 1つのコードの判定・差・備考 */
function stJudge_(e, pul) {
  const { code, slipRows, countRows } = e;
  const round = n => Math.round(n * 1000) / 1000; // 小数の足し算の誤差を消す
  const theory = e.theories.length === 1 ? e.theories[0] : '';
  const actual = code && countRows && !e.actuals.includes('') ? round(e.actuals.reduce((a, b) => a + b, 0)) : '';
  const both = slipRows > 0 && countRows > 0;
  const diff = both && theory !== '' && actual !== '' ? round(actual - theory) : '';
  const codeNote = stCodeNote_(code, pul);
  const notes = [];
  let verdict;
  if (!slipRows && !countRows) {
    verdict = '照合不可';
    notes.push('指定したコードがどちらのデータにもありません');
  } else if (!code) {
    verdict = '照合不可';
    notes.push(`「${ST.COUNT}」シートに、コードが空欄の行が${countRows}行あります`);
  } else if (both) {
    verdict = diff === '' ? '照合不可' : diff === 0 ? '一致' : '差異あり';
  } else {
    verdict = codeNote && codeNote !== ST_NOTE.check ? '照合不可' : slipRows ? 'ハンディになし' : '帳票になし';
    if (codeNote) notes.push(codeNote);
  }
  if (e.like.length) notes.push(`似たコード: ${e.like.join(', ')}`);
  if (e.theories.length > 1) {
    notes.push(`理論在庫数が帳票の行によって違います（${e.theories.map(v => (v === '' ? '読めない' : v)).join('、')}）`);
  } else if (slipRows && theory === '') notes.push(ST_NOTE.stock);
  if (code && e.actuals.includes('')) notes.push(`「${ST.COUNT}」シートの実在庫数が、空欄か数字以外です`);
  if (slipRows && !e.name) notes.push(ST_NOTE.name);
  notes.push(...e.notes);
  if (code && countRows > 1) notes.push(`ハンディ${countRows}行の合計`);
  if (slipRows > 1) notes.push(`帳票に${slipRows}回`);
  return { code, name: e.name, theory, actual, diff, verdict, note: notes.join(' / ') };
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
 * datやOCRの文字列が数式として実行されるのを防ぐ。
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

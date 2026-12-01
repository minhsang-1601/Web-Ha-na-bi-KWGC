// ─── イベント終了後お礼状（手作業シート 追加列） ─────────────────────────────────
//
// 手作業シートの末尾に以下の2列を追加して使う（列位置は固定しない・ヘッダー名で検索）:
//   ・終了後お礼送付     checkbox  手動  → 確認ダイアログ → メール＋PDF送信
//   ・終了後お礼送信日時 timestamp 自動
// 送信条件: 入金完了(L)=✔ かつ お礼状送信日時(M)あり かつ 入金日(ヘッダー「入金日」)あり
//
// ★ 既存データ（A〜O列）は一切変更しない。
// ★ 本番適用時は GAS エディタ／メニューから addPostEventColumns() を1回だけ実行する。

const POST_CHECK_HEADER = '終了後お礼送付';
const POST_DATE_HEADER  = '終了後お礼送信日時';
const NYUKINBI_HEADER   = '入金日';

// Info キー（赤線部分）
function getEventDate()     { return getConfigVal('EVENT_DATE',      ''); }   // 例: １１月１４日（土）
function getVisitorCount()  { return getConfigVal('VISITOR_COUNT',   ''); }   // 例: 約８万人
function getPostDocNo()     { return getConfigVal('POST_DOC_NO',     ''); }   // 例: 川花火委発第１８号
function getPostIssueDate() {                                                 // 例: 令和８年１１月吉日（空なら当月で自動）
  const v = String(getConfigVal('POST_ISSUE_DATE', '') || '').trim();
  if (v) return v;
  const now = new Date();
  const s = `令和${now.getFullYear() - 2018}年${now.getMonth() + 1}月吉日`;
  return _toZenkakuDigits(s);
}

const POST_EVENT_REQUIRED_KEYS = ['EVENT_NAME', 'EVENT_DATE', 'VISITOR_COUNT', 'POST_DOC_NO', 'ORG_NAME', 'ORG_REP', 'OFFICE_EMAIL'];

// ─── ヘルパー ──────────────────────────────────────────────────────────────────

/** 1行目のヘッダー名から列番号を返す（見つからなければ 0） */
function _findColByHeader(sheet, headerName) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return 0;
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const idx = headers.findIndex(h => String(h).trim() === headerName);
  return idx >= 0 ? idx + 1 : 0;
}

function _colLetter(sheet, col) {
  return sheet.getRange(1, col).getA1Notation().replace(/\d+/g, '');
}

function _toZenkakuDigits(s) {
  return String(s).replace(/[0-9]/g, d => String.fromCharCode(d.charCodeAt(0) + 0xFEE0));
}

function _missingPostEventKeys() {
  return POST_EVENT_REQUIRED_KEYS.filter(k => {
    const v = String(getConfigVal(k, '') || '').trim();
    return !v || v.includes('Default');
  });
}

/** 新規申込み行に「終了後お礼送付」チェックボックスを付与（列がなければ何もしない） */
function _addPostEventCheckboxToRow(sheet, row) {
  const col = _findColByHeader(sheet, POST_CHECK_HEADER);
  if (col) sheet.getRange(row, col).insertCheckboxes();
}

// ─── チェック時の処理（onEditInstallable から呼ばれる） ───────────────────────────

function handlePostEvent(e, sheet, row) {
  const ui       = SpreadsheetApp.getUi();
  const user     = _auditUser(e);
  const a1       = e.range.getA1Notation();
  const dateCol  = _findColByHeader(sheet, POST_DATE_HEADER);
  const dateCell = dateCol ? sheet.getRange(row, dateCol) : null;
  const sentAt   = dateCell ? dateCell.getValue() : '';

  // ── チェックを外した場合 ──
  if (e.range.getValue() === false) {
    if (sentAt) {
      const res = ui.alert(
        '⚠️ チェックを外しますか？',
        `以下の値が自動でクリアされます。\n\n　${POST_DATE_HEADER}：${formatTs(sentAt)}\n\nよろしいですか？`,
        ui.ButtonSet.YES_NO
      );
      if (res === ui.Button.YES) {
        dateCell.clearContent();
        _logAction(e.source, user, sheet.getName(), a1, '終了後お礼 解除', '操作成功');
      } else {
        e.range.setValue(true);
      }
    } else {
      _logAction(e.source, user, sheet.getName(), a1, '終了後お礼 解除', '操作成功');
    }
    return;
  }

  const fail = (msg, op) => {
    _logAction(e.source, user, sheet.getName(), a1, op, '操作失敗');
    ui.alert(msg);
    e.range.setValue(false);
  };

  if (!dateCell) return fail(`⚠️「${POST_DATE_HEADER}」列が見つかりません。\n管理者に連絡してください。`, '終了後お礼送信（列なし）');
  if (sentAt)    return fail(`⚠️ 終了後お礼はすでに送信済みです。\n送信日時：${formatTs(sentAt)}`, '終了後お礼送信（送信済み）');

  // ── 送信条件: 入金完了✔・お礼状送信済み・入金日あり ──
  const nyukin      = sheet.getRange(row, COL_NYUKIN).getValue();
  const oreijouDate = sheet.getRange(row, COL_OREIJOU_DATE).getValue();
  const nyukinbiCol = _findColByHeader(sheet, NYUKINBI_HEADER);
  const nyukinbi    = nyukinbiCol ? sheet.getRange(row, nyukinbiCol).getValue() : '';
  if (nyukin !== true || !oreijouDate) {
    return fail('⚠️ まだ入金完了・お礼状送信が済んでいません。\n先に「入金完了」をチェックしてお礼状を送信してください。', '終了後お礼送信（お礼状未送信）');
  }
  if (!nyukinbiCol) {
    return fail(`⚠️「${NYUKINBI_HEADER}」列が見つかりません。\n手作業シートの1行目に「${NYUKINBI_HEADER}」という見出しを入力してください。`, '終了後お礼送信（入金日列なし）');
  }
  if (!nyukinbi) {
    return fail(`⚠️「${NYUKINBI_HEADER}」が未入力です。\n入金日を入力してから再度チェックしてください。`, '終了後お礼送信（入金日なし）');
  }

  // ── Info 必須項目 ──
  const missing = _missingPostEventKeys();
  if (missing.length) {
    return fail('⚠️ Info シートの次の項目が未入力です。\n\n' + missing.map(k => '　・' + k).join('\n') +
      '\n\n入力後「Info設定をキャッシュ更新」を実行してください。', '終了後お礼送信（Info未入力）');
  }

  if (_blockSendIfLowQuota(e.range)) {
    _logAction(e.source, user, sheet.getName(), a1, '終了後お礼送信（残数不足）', '操作失敗');
    return;
  }

  const receptNo  = sheet.getRange(row, COL_RECEPT_NO).getValue();
  const mainSheet = e.source.getSheetByName(DEFAULT_SHEET_NAME);
  const data      = mainSheet ? findRowByReceptNo(mainSheet, receptNo) : null;
  if (!data || !data.email) return fail('メールアドレスが見つかりません。', '終了後お礼送信（メール無）');

  const res = ui.alert(
    '終了後お礼の送信確認',
    `以下の宛先に「お礼状（イベント終了後）」を送信します。よろしいですか？\n\n` +
    `　受付番号：${receptNo}\n　会社名　：${data.company_name || ''}\n　送信先　：${data.email}`,
    ui.ButtonSet.YES_NO
  );
  if (res !== ui.Button.YES) { e.range.setValue(false); return; }

  try {
    sendPostEventEmail(data, receptNo);
  } catch (err) {
    return fail('❌ 送信に失敗しました。\n' + err.message, '終了後お礼送信');
  }
  dateCell.setValue(nowStr());
  _logAction(e.source, user, sheet.getName(), a1, '終了後お礼送信', '操作成功');
  ui.alert(`✅ お礼状を送信しました。\n　送信先：${data.email}`);
}

// ─── メール・PDF ─────────────────────────────────────────────────────────────

function _buildPostEventVars(data, receptNo) {
  return Object.assign(_buildVars(data, receptNo), {
    rep_position:  data.rep_position || '',
    event_date:    getEventDate(),
    visitor_count: getVisitorCount(),
    post_doc_no:   getPostDocNo(),
    post_issue_date: getPostIssueDate(),
  });
}

function sendPostEventEmail(data, receptNo) {
  const props = PropertiesService.getScriptProperties();
  let subject = props.getProperty('POST_OREIJOU_SUBJECT') || defaultPostOreijouSubject();
  let body    = props.getProperty('POST_OREIJOU_BODY')    || defaultPostOreijouBody();

  const vars = _buildPostEventVars(data, receptNo);
  subject = _replaceVars(subject, vars);
  body    = _replaceVars(body,    vars);

  const pdf = generatePostEventPdf(data, vars);   // 失敗時は例外 → 送信しない
  const officeEmail = getOfficeEmail();
  const mailOptions = { to: data.email, subject, htmlBody: body,
    attachments: [pdf.setName(`お礼状_${data.company_name || receptNo}.pdf`)] };
  if (_validEmail(officeEmail)) { mailOptions.cc = officeEmail; mailOptions.replyTo = officeEmail; }
  MailApp.sendEmail(mailOptions);
}

function generatePostEventPdf(data, vars) {
  let html = HtmlService.createHtmlOutputFromFile('post-event-oreijou-template').getContent();
  html = _replaceVars(html, vars);
  const tmpFile = DriveApp.createFile(
    Utilities.newBlob(html, MimeType.HTML, `_tmp_post_${vars.receipt_no}.html`)
  );
  try {
    return tmpFile.getAs(MimeType.PDF);
  } finally {
    tmpFile.setTrashed(true);
  }
}

function defaultPostOreijouSubject() {
  return '【御礼】{{event_name}}へのご協賛について（{{org_name}}）';
}

function defaultPostOreijouBody() {
  return `<div style="font-family:'Meiryo',sans-serif;font-size:14px;line-height:1.9;">
{{company_name}}<br>
{{rep_position}}　{{rep_name}} 様<br>
<br>
{{org_name}}でございます。<br>
{{event_date}}に開催いたしました「{{event_name}}」では、前回を上回る{{visitor_count}}の皆さまにご来場いただき、無事成功裏に終えることができました。<br>
これもひとえに、貴社をはじめ協賛者各位の絶大なるご支援とご協力の賜物と、心より感謝申しあげます。<br>
本来であれば直接お伺いしてお礼を申しあげるべきところではございますが、まずは略儀ながらメールにて御礼のご挨拶を申しあげます。<br>
つきましては、お礼状をPDFファイルにて添付いたしましたので、ご査収いただけますと幸いです。<br>
今回の開催に際し至らぬ点もあったかと存じますが、いただいたご意見を糧に、次回開催へ向けてさらに努力してまいります。<br>
今後とも変わらぬご支援、ご協力を賜りますようお願い申しあげます。<br>
<br>
<br>
【お問い合わせ先】<br>
{{org_name}}{{org_location}}<br>
{{office_email}}<br>
</div>`;
}

function setupPostOreijouTemplate() {
  PropertiesService.getScriptProperties().setProperties({
    POST_OREIJOU_SUBJECT: defaultPostOreijouSubject(),
    POST_OREIJOU_BODY:    defaultPostOreijouBody(),
  });
}

// ─── 本番適用用マイグレーション（1回だけ実行） ─────────────────────────────────

/**
 * 手作業シートの「末尾」に 終了後お礼送付／終了後お礼送信日時 の2列を追加する。
 * ・既存列の値は変更しない（N1/O1 見出しは空の場合のみ「入金日」「メモ」を入力）
 * ・N〜末尾の見出しに色付け・フィルターを拡張（条件は維持）
 * ・すでに追加済みなら列は追加せず、見出し・書式・フィルターのみ整える（再実行しても安全）
 * ・既存データ行（A列に受付番号がある行）にチェックボックスを付与
 * ・Info シートに EVENT_DATE / VISITOR_COUNT / POST_DOC_NO / POST_ISSUE_DATE キーを追加（未存在のみ）
 */
function addPostEventColumns() {
  const ui     = SpreadsheetApp.getUi();
  const dataSs = getDataSpreadsheet();
  const sheet  = dataSs.getSheetByName(DEFAULT_SHEET_NAME2);
  if (!sheet) { ui.alert(`❌「${DEFAULT_SHEET_NAME2}」シートが見つかりません。\n対象: ${dataSs.getName()}`); return; }

  const COL_NYUKINBI = COL_OREIJOU_DATE + 1;   // N: 入金日
  const COL_MEMO     = COL_OREIJOU_DATE + 2;   // O: メモ
  let checkCol = _findColByHeader(sheet, POST_CHECK_HEADER);
  const already = !!checkCol;
  let count = 0;

  if (!already) {
    const lastCol = sheet.getLastColumn();
    // N・O は 入金日・メモ 用に確保 → 新しい列は最低でも P から
    checkCol = Math.max(lastCol + 1, COL_MEMO + 1);
    if (sheet.getMaxColumns() < checkCol + 1) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), checkCol + 1 - sheet.getMaxColumns());
    }
    const res = ui.alert(
      '手作業シートに列を追加',
      `対象ファイル：${dataSs.getName()}\n\n` +
      `　${_colLetter(sheet, checkCol)}列：${POST_CHECK_HEADER}（チェックボックス）\n` +
      `　${_colLetter(sheet, checkCol + 1)}列：${POST_DATE_HEADER}（自動）\n\n` +
      `・N1／O1 の見出しが空なら「${NYUKINBI_HEADER}」「メモ」を入力します\n` +
      `・N〜${_colLetter(sheet, checkCol + 1)} の見出しに色付け、フィルターを拡張します\n` +
      `・既存データ（値）は変更しません。\n\n実行しますか？`,
      ui.ButtonSet.YES_NO
    );
    if (res !== ui.Button.YES) return;

    sheet.getRange(1, checkCol, 1, 2).setValues([[POST_CHECK_HEADER, POST_DATE_HEADER]]);
    sheet.getRange(2, checkCol, 1, 2).setValues([['checkbox\n手動', 'タイムスタンプ\n自動']]);
    sheet.setColumnWidth(checkCol, 100);
    sheet.setColumnWidth(checkCol + 1, 150);

    // 既存データ行（A列に受付番号あり）にチェックボックス
    const lastRow = sheet.getLastRow();
    if (lastRow >= 3) {
      const ids = sheet.getRange(3, 1, lastRow - 2, 1).getValues();
      const letter = _colLetter(sheet, checkCol);
      const a1s = [];
      ids.forEach((r, i) => { if (String(r[0]).trim()) a1s.push(`${letter}${i + 3}`); });
      if (a1s.length) { sheet.getRangeList(a1s).insertCheckboxes(); count = a1s.length; }
    }
  }
  const lastHeaderCol = Math.max(checkCol + 1, _findColByHeader(sheet, POST_DATE_HEADER));

  // ── N1／O1 見出し（空の場合のみ入力。既存の値は上書きしない） ──
  const fillIfEmpty = (row, col, val) => {
    const c = sheet.getRange(row, col);
    if (String(c.getValue()).trim() === '') c.setValue(val);
  };
  if (checkCol > COL_MEMO) {
    fillIfEmpty(1, COL_NYUKINBI, NYUKINBI_HEADER);
    fillIfEmpty(1, COL_MEMO,     'メモ');
    fillIfEmpty(2, COL_NYUKINBI, '直接入力');
    fillIfEmpty(2, COL_MEMO,     '直接入力');
  }

  // ── 見出し（1行目）・サブ見出し（2行目）の書式を既存列と揃える（N〜末尾） ──
  const fmtStart = COL_OREIJOU_DATE + 1;
  const fmtCols  = lastHeaderCol - fmtStart + 1;
  sheet.getRange(1, fmtStart, 1, fmtCols).setFontWeight('bold').setBackground('#fce8b2');
  sheet.getRange(2, fmtStart, 1, fmtCols)
    .setFontSize(8).setFontColor('#888888').setBackground('#fffbf0').setWrap(true);

  // ── フィルターを末尾列まで拡張（既存の絞り込み条件は引き継ぐ） ──
  const filterMsg = _extendTesagyouFilter(sheet, lastHeaderCol);

  // ── 見出し2行の固定を保証（フィルター作り直し等で外れても戻す） ──
  if (sheet.getFrozenRows() !== 2) sheet.setFrozenRows(2);

  _ensurePostEventInfoKeys();
  try {
    _writeCreateLog('addPostEventColumns',
      `${dataSs.getName()} / ${DEFAULT_SHEET_NAME2}: ` +
      (already ? '見出し・書式・フィルター修正' :
        `${_colLetter(sheet, checkCol)}・${_colLetter(sheet, checkCol + 1)} 列追加（チェックボックス ${count} 行）`) +
      ` / ${filterMsg}`);
  } catch (_) {}

  ui.alert(
    (already ? `✅ 見出し・書式・フィルターを整えました（列は追加済み）。\n`
             : `✅ 列を追加しました（チェックボックス ${count} 行）。\n`) +
    `フィルター：${filterMsg}\n\n` +
    `次に Info シートの EVENT_DATE / VISITOR_COUNT / POST_DOC_NO（必要なら POST_ISSUE_DATE）を入力し、\n` +
    `メニュー「Info設定をキャッシュ更新」を実行してください。`
  );
}

/** 手作業シートのフィルターを lastCol 列まで拡張する（絞り込み条件は維持） */
function _extendTesagyouFilter(sheet, lastCol) {
  try {
    const f = sheet.getFilter();
    if (!f) {
      sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), lastCol).createFilter();
      return `A〜${_colLetter(sheet, lastCol)} に作成`;
    }
    const r = f.getRange();
    if (r.getColumn() === 1 && r.getLastColumn() >= lastCol) return '変更なし（範囲内）';

    // 既存の絞り込み条件を保存 → 作り直し → 条件を戻す
    const saved = [];
    for (let c = r.getColumn(); c <= r.getLastColumn(); c++) {
      const crit = f.getColumnFilterCriteria(c);
      if (crit) saved.push([c, crit.copy().build()]);
    }
    const startRow = r.getRow();
    const numRows  = Math.max(r.getNumRows(), sheet.getLastRow() - startRow + 1);
    f.remove();
    const nf = sheet.getRange(startRow, 1, numRows, lastCol).createFilter();
    saved.forEach(([c, crit]) => nf.setColumnFilterCriteria(c, crit));
    return `A〜${_colLetter(sheet, lastCol)} に拡張`;
  } catch (e) {
    console.warn('フィルター拡張エラー:', e.message);
    return '拡張失敗（手動で広げてください）';
  }
}

/** Info シートに終了後お礼用のキーを追加（既存キーは触らない） */
function _ensurePostEventInfoKeys() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INFO_SHEET_NAME);
  if (!sheet) return;
  const keys = sheet.getDataRange().getValues().map(r => String(r[0]).trim());
  const rows = [
    ['EVENT_DATE',      '', '⭕️', 'イベント開催日（終了後お礼状に表示）例: １１月１４日（土）'],
    ['VISITOR_COUNT',   '', '⭕️', '来場者数（終了後お礼状に表示）例: 約８万人'],
    ['POST_DOC_NO',     '', '⭕️', '終了後お礼状の文書番号 例: 川花火委発第１８号'],
    ['POST_ISSUE_DATE', '', '',   '終了後お礼状の日付 例: 令和８年１１月吉日（空欄なら送信月で自動）'],
  ].filter(r => !keys.includes(r[0]));
  if (rows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    _infoCache = null;
  }
}

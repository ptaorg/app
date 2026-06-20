/**
 * PTA運営支援ツール（オープンソース / 完全無料）
 *
 * Google スプレッドシート + Google フォーム + Apps Script だけで動きます。
 * サーバー不要・費用ゼロ。データはこのスプレッドシートを持つGoogleアカウント内にとどまります。
 *
 * 設計方針：
 *   お金の「決済」は代行しません。入金の「状態」を記録・管理するだけです。
 *   → 通帳（銀行口座）を持たないPTAでも使えます。現金でも、会計が「入金済」と
 *     マークすれば会員として成立します。お金そのものの移動だけは従来どおり手作業です
 *     （通帳がない以上、これはどんなソフトでも変えられない原理的な限界です）。
 *
 * ライセンス: MIT
 * 公開: PTA適正化推進委員会
 */

// ===== 設定（このブロックだけ各PTAで書き換えてください）=====
const CONFIG = {
  ORG_NAME: 'サンプルPTA',                 // 団体名
  CONTACT_EMAIL: 'pta@example.com',         // 問い合わせ先メール
  CONSENT_VERSION: '2026-06',               // 重要事項説明・同意文の版（更新したら変える）
  ROSTER_SHEET: '名簿',                     // 名簿シート名（自動作成されます）
  LINE_CHANNEL_ACCESS_TOKEN: '',            // 任意。LINE一斉連絡を使う場合のみ設定
};

// フォームの質問タイトル → 名簿の項目 の対応
// （ご自身のGoogleフォームの質問文に合わせて、右側の文字列を一字一句そろえてください）
const FIELD_MAP = {
  guardianName: '保護者氏名',
  childName:    'お子さまの氏名',
  gradeClass:   '学年・組',
  email:        'メールアドレス',
  consent:      '重要事項に同意します',     // 必須チェックボックスの質問タイトル
};

// 名簿シートの列（1始まり）
const COL = {
  MEMBER_ID: 1, TIMESTAMP: 2, GUARDIAN_NAME: 3, CHILD_NAME: 4, GRADE_CLASS: 5,
  EMAIL: 6, CONSENT: 7, CONSENT_VERSION: 8, FEE_STATUS: 9, PAID_DATE: 10,
  REMIND_COUNT: 11, REMIND_DATE: 12, NOTE: 13,
};
const ROSTER_COLS = 13;

// ===== フォーム送信時に自動実行（トリガー設定が必要）=====
function onFormSubmit(e) {
  const v = (e && e.namedValues) ? e.namedValues : {};
  const get = function (title) {
    return (v[title] && v[title][0]) ? String(v[title][0]).trim() : '';
  };

  const roster = getOrCreateRoster_();
  const memberId = nextMemberId_();
  const consented = get(FIELD_MAP.consent) !== '';

  const row = new Array(ROSTER_COLS).fill('');
  row[COL.MEMBER_ID - 1]       = memberId;
  row[COL.TIMESTAMP - 1]       = new Date();
  row[COL.GUARDIAN_NAME - 1]   = get(FIELD_MAP.guardianName);
  row[COL.CHILD_NAME - 1]      = get(FIELD_MAP.childName);
  row[COL.GRADE_CLASS - 1]     = get(FIELD_MAP.gradeClass);
  row[COL.EMAIL - 1]           = get(FIELD_MAP.email);
  row[COL.CONSENT - 1]         = consented ? '同意' : '未同意';
  row[COL.CONSENT_VERSION - 1] = CONFIG.CONSENT_VERSION;
  row[COL.FEE_STATUS - 1]      = '未納';
  row[COL.REMIND_COUNT - 1]    = 0;
  roster.appendRow(row);

  const email = get(FIELD_MAP.email);
  if (email) sendConfirmation_(email, memberId, get(FIELD_MAP.guardianName));
}

// ===== メニュー =====
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('PTAツール')
    .addItem('選択した行を「入金済」にする', 'markSelectedPaid')
    .addItem('未納の方へ督促メールを送信', 'sendReminders')
    .addItem('入金状況の集計を表示', 'showSummary')
    .addSeparator()
    .addItem('（任意）LINEで一斉連絡', 'broadcastLinePrompt')
    .addItem('設定を確認', 'showConfig')
    .addToUi();
}

// ===== 入金済マーク（現金・振込どちらでも。通帳がなくても使えます）=====
function markSelectedPaid() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getActiveSheet();
  if (sh.getName() !== CONFIG.ROSTER_SHEET) {
    ui_('「' + CONFIG.ROSTER_SHEET + '」シートで、対象の行を選んで実行してください。');
    return;
  }
  const sel = sh.getActiveRange();
  if (!sel) { ui_('入金済にする行を選択してください。'); return; }
  let n = 0;
  for (let r = sel.getRow(); r < sel.getRow() + sel.getNumRows(); r++) {
    if (r < 2) continue; // ヘッダー行は除く
    sh.getRange(r, COL.FEE_STATUS).setValue('入金済');
    sh.getRange(r, COL.PAID_DATE).setValue(new Date());
    n++;
  }
  ui_(n + ' 行を「入金済」にしました。');
}

// ===== 督促メール送信（未納かつメールありの会員へ）=====
function sendReminders() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ROSTER_SHEET);
  if (!sh || sh.getLastRow() < 2) { ui_('名簿にデータがありません。'); return; }
  const last = sh.getLastRow();
  const data = sh.getRange(2, 1, last - 1, ROSTER_COLS).getValues();
  let sent = 0;
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    if (r[COL.FEE_STATUS - 1] === '未納' && r[COL.EMAIL - 1]) {
      sendReminderMail_(r[COL.EMAIL - 1], r[COL.GUARDIAN_NAME - 1], r[COL.MEMBER_ID - 1]);
      const rowIdx = i + 2;
      sh.getRange(rowIdx, COL.REMIND_COUNT).setValue(Number(r[COL.REMIND_COUNT - 1] || 0) + 1);
      sh.getRange(rowIdx, COL.REMIND_DATE).setValue(new Date());
      sent++;
      Utilities.sleep(200);
    }
  }
  ui_(sent + ' 件に督促メールを送信しました。');
}

// ===== 集計 =====
function showSummary() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ROSTER_SHEET);
  if (!sh || sh.getLastRow() < 2) { ui_('名簿にデータがありません。'); return; }
  const st = sh.getRange(2, COL.FEE_STATUS, sh.getLastRow() - 1, 1).getValues();
  let paid = 0, unpaid = 0;
  st.forEach(function (x) { if (x[0] === '入金済') paid++; else if (x[0] === '未納') unpaid++; });
  ui_('会員数: ' + (paid + unpaid) + '\n入金済: ' + paid + '\n未納: ' + unpaid);
}

function showConfig() {
  ui_('団体名: ' + CONFIG.ORG_NAME +
      '\n問い合わせ先: ' + CONFIG.CONTACT_EMAIL +
      '\n同意文の版: ' + CONFIG.CONSENT_VERSION +
      '\nLINE連携: ' + (CONFIG.LINE_CHANNEL_ACCESS_TOKEN ? '設定済' : '未設定'));
}

// ===== LINE一斉連絡（任意機能）=====
function broadcastLinePrompt() {
  const ui = SpreadsheetApp.getUi();
  if (!CONFIG.LINE_CHANNEL_ACCESS_TOKEN) {
    ui.alert('LINE連携は任意機能です。利用するにはコード内の LINE_CHANNEL_ACCESS_TOKEN を設定してください。');
    return;
  }
  const res = ui.prompt('LINEで一斉連絡', '友だち登録した全員へ送るメッセージを入力してください。', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const msg = res.getResponseText().trim();
  if (!msg) { ui.alert('メッセージが空です。'); return; }
  const code = lineBroadcast_(msg);
  ui.alert(code === 200 ? '送信しました。' : '送信に失敗しました（コード: ' + code + '）。');
}

function lineBroadcast_(message) {
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/broadcast', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + CONFIG.LINE_CHANNEL_ACCESS_TOKEN },
    payload: JSON.stringify({ messages: [{ type: 'text', text: message }] }),
    muteHttpExceptions: true,
  });
  return res.getResponseCode();
}

// ===== 補助関数 =====
function getOrCreateRoster_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.ROSTER_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.ROSTER_SHEET);
    sh.appendRow(['会員ID', '受付日時', '保護者氏名', 'お子さまの氏名', '学年・組', 'メールアドレス',
                  '同意', '同意文の版', '入金状況', '入金日', '督促回数', '督促日', '備考']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function nextMemberId_() {
  const props = PropertiesService.getDocumentProperties();
  const n = Number(props.getProperty('MEMBER_SEQ') || '0') + 1;
  props.setProperty('MEMBER_SEQ', String(n));
  return 'A' + ('0000' + n).slice(-4);
}

function sendConfirmation_(to, id, name) {
  MailApp.sendEmail(to,
    '【' + CONFIG.ORG_NAME + '】入会申込を受け付けました',
    (name || '保護者') + ' 様\n\n' +
    'お申し込みありがとうございます（会員ID: ' + id + '）。\n' +
    '会費のお支払いの確認をもって、会員登録が完了します。\n' +
    'お支払い方法は別途のご案内をご確認ください。\n\n' +
    CONFIG.ORG_NAME + '\n' + CONFIG.CONTACT_EMAIL);
}

function sendReminderMail_(to, name, id) {
  MailApp.sendEmail(to,
    '【' + CONFIG.ORG_NAME + '】会費のお支払いのお願い',
    (name || '保護者') + ' 様\n\n' +
    CONFIG.ORG_NAME + 'です。会費のお支払いがまだ確認できておりません（会員ID: ' + id + '）。\n' +
    'お手数ですが、お支払い方法をご確認のうえご対応をお願いいたします。\n\n' +
    'ご不明な点は ' + CONFIG.CONTACT_EMAIL + ' までご連絡ください。\n\n' +
    '※未納の方へ自動送信しています。行き違いの場合はご容赦ください。');
}

function ui_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

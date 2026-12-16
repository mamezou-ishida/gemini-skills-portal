/**
 * Gemini公式スキル共有システム 共通設定・ヘルパー
 */
const CONFIG = {
  // ポータルサイト・ツール名称（プロジェクトに合わせて変更してください）
  PORTAL_TITLE: 'Gemini 公式スキルポータル',
  PORTAL_SUBTITLE: 'AI推進チームがレビュー・承認したプロジェクト公式スキル一覧',

  // スプレッドシート・フォーム名称
  SPREADSHEET_NAME: 'Gemini公式スキル台帳',
  LEDGER_SHEET_NAME: '公式スキル台帳',
  FORM_TITLE: 'Gemini公式スキル化 申請フォーム',
  FORM_DESCRIPTION:
    '作成したGeminiのスキルをプロジェクト公式スキルとして申請するためのフォームです。\n' +
    '送信後、AI推進チームにて機密情報・個人情報が含まれていないかレビューを行い、承認後にポータルサイトへ公開されます。',

  // スキルの種類
  SKILL_TYPES: {
    GEMINI_APP: 'Geminiアプリ',
    GEMINI_CHROME: 'Gemini in Chrome',
  },

  // カテゴリ一覧（必要に応じてプロジェクト向けに変更してください）
  CATEGORIES: [
    '議事録・要約',
    'ドキュメント作成',
    '調査・分析',
    'コード・開発',
    'コミュニケーション',
    'その他',
  ],

  // 公開ステータス
  STATUSES: {
    PENDING: '承認待ち',
    PUBLISHED: '公開',
    UNPUBLISHED: '非公開',
    REJECTED: '差し戻し',
  },

  // フォーム項目名（台帳のヘッダー名と一致させる）
  FORM_FIELDS: {
    SKILL_TYPE: 'スキルの種類',
    SKILL_NAME: 'スキルの名称',
    CATEGORY: 'カテゴリ',
    PURPOSE: '用途・解決したい課題',
    PROMPT: 'プロンプト本文',
    SHARE_URL: 'スキル共有リンク（Geminiアプリ用）',
    OUTPUT_IMAGE: '出力イメージ',
    REFERENCE_URL: '参照資料のURL',
    NOTES: '備考',
  },

  // 台帳の管理用列（フォーム回答列の右側に自動追加される）
  ADMIN_FIELDS: {
    STATUS: '公開ステータス',
    REVIEWER: 'レビュー担当',
    REVIEW_NOTE: 'レビューメモ',
    UPDATED_AT: '更新日',
  },

  // ScriptProperties キー
  PROP_KEYS: {
    SPREADSHEET_ID: 'SPREADSHEET_ID',
    FORM_ID: 'FORM_ID',
    FORM_URL: 'FORM_URL',
    CHAT_WEBHOOK_URL: 'CHAT_WEBHOOK_URL',
  },
};

/**
 * 対象のスプレッドシートを取得する。
 * コンテナバインドの場合はアクティブなスプレッドシート、
 * スタンドアロンの場合は ScriptProperties に保存された ID から取得する。
 *
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getTargetSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }

  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty(CONFIG.PROP_KEYS.SPREADSHEET_ID);
  if (ssId) {
    return SpreadsheetApp.openById(ssId);
  }

  throw new Error(
    'スプレッドシートが見つかりません。先に setup() を実行してください。'
  );
}

/**
 * 公式スキル台帳シートを取得する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ss]
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getLedgerSheet_(ss) {
  const spreadsheet = ss || getTargetSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(CONFIG.LEDGER_SHEET_NAME);
  if (!sheet) {
    throw new Error(
      `シート「${CONFIG.LEDGER_SHEET_NAME}」が見つかりません。先に setup() を実行してください。`
    );
  }
  return sheet;
}

/**
 * シートの1行目から「ヘッダー名 -> 0始まりの列インデックス」のマップを作成する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Object<string, number>}
 */
function getHeaderMap_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) {
    return {};
  }
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  headers.forEach((header, index) => {
    const key = String(header).trim();
    if (key && !(key in map)) {
      map[key] = index;
    }
  });
  return map;
}

/**
 * 申請フォームの公開URLを取得する。
 *
 * @returns {string}
 */
function getFormUrl_() {
  const props = PropertiesService.getScriptProperties();
  const savedUrl = props.getProperty(CONFIG.PROP_KEYS.FORM_URL);
  if (savedUrl) {
    return savedUrl;
  }

  try {
    const sheet = getLedgerSheet_();
    const linkedUrl = sheet.getFormUrl();
    if (linkedUrl) {
      return linkedUrl;
    }
  } catch (e) {
    // 初期化前などは無視
  }
  return '';
}

/**
 * Google Chat の Webhook URL を取得する。
 *
 * @returns {string}
 */
function getChatWebhookUrl_() {
  return (
    PropertiesService.getScriptProperties().getProperty(
      CONFIG.PROP_KEYS.CHAT_WEBHOOK_URL
    ) || ''
  );
}

/**
 * Google Chat の Webhook URL を保存する。
 * スクリプトエディタから直接実行することも可能。
 *
 * @param {string} webhookUrl
 */
function setChatWebhookUrl(webhookUrl) {
  const trimmed = String(webhookUrl || '').trim();
  const props = PropertiesService.getScriptProperties();
  if (!trimmed) {
    props.deleteProperty(CONFIG.PROP_KEYS.CHAT_WEBHOOK_URL);
    console.log('Google Chat Webhook URL を削除しました。');
    return;
  }
  if (!/^https:\/\/chat\.googleapis\.com\//.test(trimmed)) {
    throw new Error(
      'Google Chat Webhook URL の形式が正しくありません（https://chat.googleapis.com/... で始まるURLを指定してください）。'
    );
  }
  props.setProperty(CONFIG.PROP_KEYS.CHAT_WEBHOOK_URL, trimmed);
  console.log('Google Chat Webhook URL を保存しました。');
}

/**
 * スプレッドシートのUIが利用可能な場合のみアラートを表示する。
 *
 * @param {string} title
 * @param {string} message
 */
function showAlertIfAvailable_(title, message) {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(title, message, ui.ButtonSet.OK);
  } catch (e) {
    // スクリプトエディタやトリガー経由で実行された場合はログのみ
  }
}

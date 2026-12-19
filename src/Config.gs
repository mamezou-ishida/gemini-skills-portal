/**
 * Gemini公式スキル共有システム 共通設定・ヘルパー
 */
const CONFIG = {
  // ポータルサイト・ツール名称（プロジェクトに合わせて変更してください）
  PORTAL_TITLE: 'Geminiスキル共有ポータル',
  PORTAL_SUBTITLE: 'AI推進チームがレビュー・承認したプロジェクト公式スキル一覧',
  PORTAL_PAGE_SIZE: 12, // ポータルサイトの1ページあたり表示件数（3列・2列グリッドに合う6の倍数推奨）

  // スプレッドシート・フォーム名称
  SPREADSHEET_NAME: 'Gemini公式スキル台帳',
  LEDGER_SHEET_NAME: '公式スキル台帳',
  LEDGER_ROW_HEIGHT: 44, // 台帳データ行の固定高さ（px）。長文プロンプトでも表の見やすさを維持
  FORM_TITLE: 'Gemini公式スキル化 申請フォーム',
  FORM_DESCRIPTION:
    '作成したGeminiのスキルをプロジェクト公式スキルとして申請するためのフォームです。\n' +
    '送信後、AI推進チームにて機密情報・個人情報が含まれていないかレビューを行い、承認後にポータルサイトへ公開されます。',

  // Googleドライブ（共有ドライブ推奨）のフォルダ設定
  // 共有ドライブのルートID、または共有ドライブ内の親フォルダIDを指定すると、その配下にフォルダ一式を作成します。
  // 空欄のまま setup() を実行した場合はマイドライブ直下に作成されます（後からメニューで変更も可能）。
  SHARED_DRIVE_PARENT_ID: '',
  FOLDERS: {
    ROOT: 'Geminiスキル共有',
    REVIEW_PENDING: '00_レビュー待ち',
    SKILL_ZIP: '01_スキルZIP（Geminiアプリ用）',
    REFERENCE: '02_参照資料',
  },

  // スキルの種類
  SKILL_TYPES: {
    GEMINI_APP: 'Geminiアプリ',
    GEMINI_CHROME: 'Gemini in Chrome',
  },

  // カテゴリ一覧（必要に応じてプロジェクト向けに変更してください）
  // ※ フォーム側で「その他（自由入力欄）」が自動追加されるため、ここに 'その他' を含める必要はありません
  CATEGORIES: [
    '議事録・要約',
    'ドキュメント作成',
    '調査・分析',
    'コード・開発',
    'Jira・チケット管理',
    'コミュニケーション',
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
    AUTHOR: '作成者名',
    DEPARTMENT: '所属チーム・部署',
    SKILL_TYPE: 'スキルの種類',
    SKILL_NAME: 'スキルの名称',
    CATEGORY: 'カテゴリ',
    PURPOSE: '用途・解決したい課題',
    PROMPT: 'プロンプト本文',
    SHARE_URL: 'スキル共有リンク（Geminiアプリ用）',
    OUTPUT_IMAGE: '出力イメージ',
    REFERENCE_URL: '参照資料のURL',
    NOTES: '備考',
    CONFIRMATION: '申請前の確認事項',
  },

  // 申請フォーム末尾の必須チェックリスト（全項目にチェックが必要）
  CONFIRMATION_ITEMS: [
    'プロンプトに個人情報・顧客情報・認証情報などの機密情報を含めていない',
    '自分の環境で動作確認済みである',
    '参照資料は共有ドライブ上にあり、個人のマイドライブに置いていない',
  ],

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
    SHARED_DRIVE_PARENT_ID: 'SHARED_DRIVE_PARENT_ID',
    ROOT_FOLDER_ID: 'ROOT_FOLDER_ID',
    ROOT_FOLDER_URL: 'ROOT_FOLDER_URL',
    REVIEW_PENDING_FOLDER_ID: 'REVIEW_PENDING_FOLDER_ID',
    REVIEW_PENDING_FOLDER_URL: 'REVIEW_PENDING_FOLDER_URL',
    SKILL_ZIP_FOLDER_ID: 'SKILL_ZIP_FOLDER_ID',
    SKILL_ZIP_FOLDER_URL: 'SKILL_ZIP_FOLDER_URL',
    REFERENCE_FOLDER_ID: 'REFERENCE_FOLDER_ID',
    REFERENCE_FOLDER_URL: 'REFERENCE_FOLDER_URL',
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
 * 公式スキル台帳のデータ行に見やすい固定高さと折り返し設定（CLIP）を適用する。
 * 長文のプロンプト本文や複数行テキストで行が極端に広がるのを防ぐ。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow 開始行（2以上）
 * @param {number} numRows 対象行数
 * @param {Object<string, number>} [headerMap]
 */
function applyLedgerRowStyle_(sheet, startRow, numRows, headerMap) {
  if (!sheet || startRow < 2 || numRows < 1) {
    return;
  }
  const totalCols = sheet.getLastColumn();
  if (totalCols < 1) {
    return;
  }

  const rowHeight = Number(CONFIG.LEDGER_ROW_HEIGHT) || 44;
  const range = sheet.getRange(startRow, 1, numRows, totalCols);
  range
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
    .setVerticalAlignment('middle');

  // 長文になりやすい列は上揃えにして先頭行を確認しやすくする
  const map = headerMap || getHeaderMap_(sheet);
  const topAlignFields = [
    CONFIG.FORM_FIELDS.PURPOSE,
    CONFIG.FORM_FIELDS.PROMPT,
    CONFIG.FORM_FIELDS.OUTPUT_IMAGE,
    CONFIG.FORM_FIELDS.NOTES,
    CONFIG.FORM_FIELDS.CONFIRMATION,
    CONFIG.ADMIN_FIELDS.REVIEW_NOTE,
  ];
  topAlignFields.forEach((fieldName) => {
    if (fieldName in map) {
      sheet
        .getRange(startRow, map[fieldName] + 1, numRows, 1)
        .setVerticalAlignment('top');
    }
  });

  sheet.setRowHeightsForced(startRow, numRows, rowHeight);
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
 * 共有ドライブ（または親フォルダ）のIDを取得する。
 * ScriptProperties を優先し、未設定なら CONFIG.SHARED_DRIVE_PARENT_ID を返す。
 *
 * @returns {string}
 */
function getSharedDriveParentId_() {
  const saved = PropertiesService.getScriptProperties().getProperty(
    CONFIG.PROP_KEYS.SHARED_DRIVE_PARENT_ID
  );
  return String(saved || CONFIG.SHARED_DRIVE_PARENT_ID || '').trim();
}

/**
 * 共有ドライブ（または親フォルダ）のIDまたはURLを保存する。
 * GoogleドライブのURLをそのまま渡した場合でもフォルダIDを自動抽出する。
 *
 * @param {string} folderIdOrUrl
 * @returns {string} 抽出・保存されたフォルダID（空文字の場合は削除）
 */
function setSharedDriveParentId(folderIdOrUrl) {
  const props = PropertiesService.getScriptProperties();
  const raw = String(folderIdOrUrl || '').trim();
  if (!raw) {
    props.deleteProperty(CONFIG.PROP_KEYS.SHARED_DRIVE_PARENT_ID);
    console.log('共有ドライブ格納先フォルダIDを削除しました（マイドライブ直下が使用されます）。');
    return '';
  }

  const extractedId = extractDriveFolderId_(raw);
  if (!extractedId) {
    throw new Error(
      'フォルダIDを認識できませんでした。Googleドライブの共有ドライブまたはフォルダのURL、もしくはIDを入力してください。'
    );
  }

  // アクセス可能か事前検証
  try {
    DriveApp.getFolderById(extractedId);
  } catch (e) {
    throw new Error(
      `指定されたフォルダ（ID: ${extractedId}）にアクセスできません。IDとアクセス権限を確認してください。`
    );
  }

  props.setProperty(CONFIG.PROP_KEYS.SHARED_DRIVE_PARENT_ID, extractedId);
  console.log(`共有ドライブ格納先フォルダIDを保存しました: ${extractedId}`);
  return extractedId;
}

/**
 * GoogleドライブのフォルダURLまたはID文字列からフォルダIDを抽出する。
 *
 * @param {string} input
 * @returns {string}
 */
function extractDriveFolderId_(input) {
  const trimmed = String(input || '').trim();
  const urlMatch = trimmed.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (urlMatch) {
    return urlMatch[1];
  }
  const idParamMatch = trimmed.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (idParamMatch) {
    return idParamMatch[1];
  }
  if (/^[a-zA-Z0-9_-]{10,}$/.test(trimmed)) {
    return trimmed;
  }
  return '';
}

/**
 * セットアップ済みの共有フォルダURL一覧を取得する。
 *
 * @returns {{rootUrl: string, reviewPendingUrl: string, skillZipUrl: string, referenceUrl: string}}
 */
function getDriveFoldersInfo_() {
  const props = PropertiesService.getScriptProperties();
  return {
    rootUrl: props.getProperty(CONFIG.PROP_KEYS.ROOT_FOLDER_URL) || '',
    reviewPendingUrl:
      props.getProperty(CONFIG.PROP_KEYS.REVIEW_PENDING_FOLDER_URL) || '',
    skillZipUrl: props.getProperty(CONFIG.PROP_KEYS.SKILL_ZIP_FOLDER_URL) || '',
    referenceUrl: props.getProperty(CONFIG.PROP_KEYS.REFERENCE_FOLDER_URL) || '',
  };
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

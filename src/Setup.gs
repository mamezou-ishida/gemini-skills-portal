/**
 * Gemini公式スキル共有システム 初期セットアップ・管理メニュー
 */

/**
 * スプレッドシートを開いた際に管理メニューを追加する。
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('Geminiスキル管理')
      .addItem('1. 初期セットアップを実行', 'setup')
      .addItem('2. Google Chat Webhook URLを設定', 'configureChatWebhookDialog')
      .addItem('3. テスト通知を送信', 'sendTestNotification')
      .addSeparator()
      .addItem('サンプルデータを投入（デモ用）', 'seedSampleData')
      .addItem('設定・フォームURLを確認', 'showConfigDialog')
      .addToUi();
  } catch (e) {
    // コンテナバインド外では何もしない
  }
}

/**
 * 初期セットアップを一括実行する。
 * - スプレッドシートの取得（スタンドアロン時は自動作成）
 * - 公式スキル化申請フォームの自動作成とスプレッドシート連携
 * - 台帳シートの整形（管理列追加・入力規則・条件付き書式）
 * - フォーム送信トリガー（onFormSubmit）の登録
 *
 * すでにセットアップ済みの場合は重複作成を防ぎ、不足分の設定のみ補完する。
 */
function setup() {
  const props = PropertiesService.getScriptProperties();

  // 1. スプレッドシートを取得または新規作成
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const existingSsId = props.getProperty(CONFIG.PROP_KEYS.SPREADSHEET_ID);
    if (existingSsId) {
      ss = SpreadsheetApp.openById(existingSsId);
    } else {
      ss = SpreadsheetApp.create(CONFIG.SPREADSHEET_NAME);
      console.log(`スプレッドシートを作成しました: ${ss.getUrl()}`);
    }
  }
  props.setProperty(CONFIG.PROP_KEYS.SPREADSHEET_ID, ss.getId());

  // 2. 既存のフォーム連携があるか確認し、なければフォームを作成
  let form = null;
  let ledgerSheet = ss.getSheetByName(CONFIG.LEDGER_SHEET_NAME);

  const existingFormId = props.getProperty(CONFIG.PROP_KEYS.FORM_ID);
  if (existingFormId) {
    try {
      form = FormApp.openById(existingFormId);
    } catch (e) {
      form = null;
    }
  }

  if (!form) {
    form = createApplicationForm_(ss);
    props.setProperty(CONFIG.PROP_KEYS.FORM_ID, form.getId());
    props.setProperty(CONFIG.PROP_KEYS.FORM_URL, form.getPublishedUrl());

    // フォーム連携により作成されたシートを特定してリネーム
    SpreadsheetApp.flush();
    ledgerSheet = findAndRenameFormSheet_(ss, form.getPublishedUrl());
  } else {
    props.setProperty(CONFIG.PROP_KEYS.FORM_URL, form.getPublishedUrl());
    if (!ledgerSheet) {
      ledgerSheet = findAndRenameFormSheet_(ss, form.getPublishedUrl());
    }
  }

  // 3. 台帳シートに管理用列・書式・入力規則・条件付き書式を設定
  configureLedgerSheet_(ledgerSheet);

  // 4. 初期の空「シート1」が不要に残っていれば削除
  removeDefaultEmptySheet_(ss, ledgerSheet);

  // 5. フォーム送信トリガーを登録
  ensureFormSubmitTrigger_(ss);

  const summary = [
    '初期セットアップが完了しました！',
    '',
    `■ スプレッドシート（公式スキル台帳）:\n${ss.getUrl()}`,
    '',
    `■ 申請フォーム（回答用URL）:\n${form.getPublishedUrl()}`,
    '',
    `■ 申請フォーム（編集用URL）:\n${form.getEditUrl()}`,
    '',
    '次のステップ:',
    '1. 必要に応じて「Google Chat Webhook URLを設定」を実行',
    '2. Apps Scriptエディタから「デプロイ > 新しいデプロイ > ウェブアプリ」でポータルを公開',
  ].join('\n');

  console.log(summary);
  showAlertIfAvailable_('セットアップ完了', summary);
}

/**
 * 公式スキル化申請フォームを作成し、スプレッドシートに紐付ける。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {GoogleAppsScript.Forms.Form}
 */
function createApplicationForm_(ss) {
  const form = FormApp.create(CONFIG.FORM_TITLE);
  form.setDescription(CONFIG.FORM_DESCRIPTION);
  form.setCollectEmail(true);
  form.setConfirmationMessage(
    '公式スキル化のご申請ありがとうございます。\n' +
      'AI推進チームへ通知されました。レビュー完了後、公式スキルポータルに公開されます。'
  );

  const F = CONFIG.FORM_FIELDS;
  const urlValidation = FormApp.createTextValidation()
    .requireTextIsUrl()
    .setHelpText('https:// から始まる有効なURLを入力してください。')
    .build();

  // 1. スキルの種類
  form
    .addMultipleChoiceItem()
    .setTitle(F.SKILL_TYPE)
    .setHelpText('どちらの環境で利用するスキルかを選択してください。')
    .setChoiceValues([
      CONFIG.SKILL_TYPES.GEMINI_APP,
      CONFIG.SKILL_TYPES.GEMINI_CHROME,
    ])
    .setRequired(true);

  // 2. スキルの名称
  form
    .addTextItem()
    .setTitle(F.SKILL_NAME)
    .setHelpText('ポータルサイトに表示される分かりやすい名称を入力してください。')
    .setRequired(true);

  // 3. カテゴリ
  form
    .addListItem()
    .setTitle(F.CATEGORY)
    .setChoiceValues(CONFIG.CATEGORIES)
    .setRequired(true);

  // 4. 用途・解決したい課題
  form
    .addParagraphTextItem()
    .setTitle(F.PURPOSE)
    .setHelpText(
      'どのような場面で使い、どんな課題を解決できるかを具体的に記入してください。'
    )
    .setRequired(true);

  // 5. プロンプト本文
  form
    .addParagraphTextItem()
    .setTitle(F.PROMPT)
    .setHelpText(
      'スキルのプロンプト全文を貼り付けてください。機密情報や個人情報が含まれていないか事前にご確認ください。'
    )
    .setRequired(true);

  // 6. スキル共有リンク（Geminiアプリ用）
  form
    .addTextItem()
    .setTitle(F.SHARE_URL)
    .setHelpText(
      'Geminiアプリのスキルの場合、共有リンクURLを入力してください（Gemini in Chromeの場合は空欄で構いません）。'
    )
    .setValidation(urlValidation)
    .setRequired(false);

  // 7. 出力イメージ
  form
    .addParagraphTextItem()
    .setTitle(F.OUTPUT_IMAGE)
    .setHelpText(
      '実行結果のサンプルや出力フォーマットの例を記入すると、他メンバーが活用イメージを持ちやすくなります。'
    )
    .setRequired(false);

  // 8. 参照資料のURL
  form
    .addTextItem()
    .setTitle(F.REFERENCE_URL)
    .setHelpText(
      '関連するドキュメントやガイドラインのURLがあれば入力してください（社外秘資料へのリンクにはご注意ください）。'
    )
    .setValidation(urlValidation)
    .setRequired(false);

  // 9. 備考
  form
    .addParagraphTextItem()
    .setTitle(F.NOTES)
    .setHelpText('利用時の注意点や補足事項があれば記入してください。')
    .setRequired(false);

  // スプレッドシートを回答先に設定
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  console.log(`申請フォームを作成しました: ${form.getPublishedUrl()}`);
  return form;
}

/**
 * フォームに紐付いたシートを探して「公式スキル台帳」にリネームする。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} formPublishedUrl
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function findAndRenameFormSheet_(ss, formPublishedUrl) {
  const sheets = ss.getSheets();
  let target = sheets.find((s) => s.getFormUrl());

  if (!target) {
    // まれに flush 直後に getFormUrl() が反映されない場合のフォールバック
    target =
      sheets.find((s) => s.getName().indexOf('フォーム') !== -1) ||
      sheets.find((s) => s.getName().indexOf('Form Responses') !== -1) ||
      sheets[0];
  }

  if (target.getName() !== CONFIG.LEDGER_SHEET_NAME) {
    target.setName(CONFIG.LEDGER_SHEET_NAME);
  }
  return target;
}

/**
 * 台帳シートに管理用列、スタイル、プルダウン入力規則、条件付き書式を設定する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function configureLedgerSheet_(sheet) {
  const headerMap = getHeaderMap_(sheet);
  const adminColumns = [
    CONFIG.ADMIN_FIELDS.STATUS,
    CONFIG.ADMIN_FIELDS.REVIEWER,
    CONFIG.ADMIN_FIELDS.REVIEW_NOTE,
    CONFIG.ADMIN_FIELDS.UPDATED_AT,
  ];

  // 不足している管理列を右端に追加
  let nextCol = sheet.getLastColumn() + 1;
  adminColumns.forEach((colName) => {
    if (!(colName in headerMap)) {
      sheet.getRange(1, nextCol).setValue(colName);
      headerMap[colName] = nextCol - 1;
      nextCol++;
    }
  });

  const totalCols = sheet.getLastColumn();

  // ヘッダー行のスタイル設定
  const headerRange = sheet.getRange(1, 1, 1, totalCols);
  headerRange
    .setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);

  // 管理用列のヘッダー色を区別（濃い青緑）
  const statusColIndex = headerMap[CONFIG.ADMIN_FIELDS.STATUS] + 1;
  const adminColCount = totalCols - statusColIndex + 1;
  if (adminColCount > 0) {
    sheet
      .getRange(1, statusColIndex, 1, adminColCount)
      .setBackground('#0b8043');
  }

  // 公開ステータス列のプルダウン入力規則
  const maxRows = Math.max(sheet.getMaxRows(), 200);
  const statusRange = sheet.getRange(2, statusColIndex, maxRows - 1, 1);
  const statusValues = Object.values(CONFIG.STATUSES);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(statusValues, true)
    .setAllowInvalid(false)
    .build();
  statusRange.setDataValidation(rule);

  // 公開ステータス列の条件付き書式
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(CONFIG.STATUSES.PUBLISHED)
      .setBackground('#e6f4ea')
      .setFontColor('#137333')
      .setBold(true)
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(CONFIG.STATUSES.PENDING)
      .setBackground('#fef7e0')
      .setFontColor('#b06000')
      .setBold(true)
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(CONFIG.STATUSES.REJECTED)
      .setBackground('#fce8e6')
      .setFontColor('#c5221f')
      .setBold(true)
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(CONFIG.STATUSES.UNPUBLISHED)
      .setBackground('#f1f3f4')
      .setFontColor('#5f6368')
      .setRanges([statusRange])
      .build(),
  ];
  sheet.setConditionalFormatRules(rules);

  // 列幅の調整
  const columnWidths = {};
  columnWidths[CONFIG.FORM_FIELDS.SKILL_TYPE] = 150;
  columnWidths[CONFIG.FORM_FIELDS.SKILL_NAME] = 220;
  columnWidths[CONFIG.FORM_FIELDS.CATEGORY] = 140;
  columnWidths[CONFIG.FORM_FIELDS.PURPOSE] = 280;
  columnWidths[CONFIG.FORM_FIELDS.PROMPT] = 360;
  columnWidths[CONFIG.FORM_FIELDS.SHARE_URL] = 220;
  columnWidths[CONFIG.FORM_FIELDS.OUTPUT_IMAGE] = 260;
  columnWidths[CONFIG.FORM_FIELDS.REFERENCE_URL] = 200;
  columnWidths[CONFIG.FORM_FIELDS.NOTES] = 220;
  columnWidths[CONFIG.ADMIN_FIELDS.STATUS] = 120;
  columnWidths[CONFIG.ADMIN_FIELDS.REVIEWER] = 140;
  columnWidths[CONFIG.ADMIN_FIELDS.REVIEW_NOTE] = 240;
  columnWidths[CONFIG.ADMIN_FIELDS.UPDATED_AT] = 150;

  Object.keys(columnWidths).forEach((name) => {
    if (name in headerMap) {
      sheet.setColumnWidth(headerMap[name] + 1, columnWidths[name]);
    }
  });
}

/**
 * 初期作成された空のデフォルトシート（「シート1」/「Sheet1」）を削除する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {GoogleAppsScript.Spreadsheet.Sheet} ledgerSheet
 */
function removeDefaultEmptySheet_(ss, ledgerSheet) {
  const sheets = ss.getSheets();
  if (sheets.length <= 1) {
    return;
  }
  sheets.forEach((s) => {
    if (
      s.getSheetId() !== ledgerSheet.getSheetId() &&
      s.getLastRow() === 0 &&
      s.getLastColumn() === 0 &&
      (s.getName() === 'シート1' || s.getName() === 'Sheet1')
    ) {
      ss.deleteSheet(s);
    }
  });
}

/**
 * フォーム送信時のトリガー（onFormSubmit）を登録する（重複登録を防止）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function ensureFormSubmitTrigger_(ss) {
  const triggers = ScriptApp.getProjectTriggers();
  const exists = triggers.some(
    (t) =>
      t.getHandlerFunction() === 'onFormSubmit' &&
      t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT
  );
  if (!exists) {
    ScriptApp.newTrigger('onFormSubmit')
      .forSpreadsheet(ss)
      .onFormSubmit()
      .create();
    console.log('フォーム送信トリガー（onFormSubmit）を登録しました。');
  }
}

/**
 * スプレッドシートのダイアログから Google Chat Webhook URL を設定する。
 */
function configureChatWebhookDialog() {
  const ui = SpreadsheetApp.getUi();
  const current = getChatWebhookUrl_();
  const message = current
    ? `現在の設定: ${current.slice(0, 50)}...\n新しいWebhook URLを入力してください（空欄で削除）。`
    : 'Google Chat スペースの Incoming Webhook URL を入力してください。';

  const result = ui.prompt('Google Chat Webhook URL の設定', message, ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  try {
    setChatWebhookUrl(result.getResponseText());
    ui.alert('設定完了', 'Google Chat Webhook URL を更新しました。', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
  }
}

/**
 * 現在の設定内容とフォームURLを確認するダイアログを表示する。
 */
function showConfigDialog() {
  const ss = getTargetSpreadsheet_();
  const formUrl = getFormUrl_();
  const webhook = getChatWebhookUrl_();

  const message = [
    `■ スプレッドシート:\n${ss.getUrl()}`,
    '',
    `■ 申請フォームURL:\n${formUrl || '（未作成 - 初期セットアップを実行してください）'}`,
    '',
    `■ Google Chat Webhook:\n${webhook ? '設定済み' : '未設定'}`,
  ].join('\n');

  showAlertIfAvailable_('現在の設定', message);
  console.log(message);
}

/**
 * 動作確認・デモ用のサンプルスキルデータを台帳に投入する。
 * ポータルサイトの見た目確認やスクリーンショット撮影に便利。
 */
function seedSampleData() {
  const sheet = getLedgerSheet_();
  const headerMap = getHeaderMap_(sheet);
  const totalCols = sheet.getLastColumn();
  const now = new Date();

  const F = CONFIG.FORM_FIELDS;
  const A = CONFIG.ADMIN_FIELDS;

  const samples = [
    {
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_APP,
      [F.SKILL_NAME]: '会議議事録＆アクション抽出',
      [F.CATEGORY]: '議事録・要約',
      [F.PURPOSE]:
        '文字起こしや雑多な会議メモから、決定事項・ネクストアクション（担当者・期限付き）・保留事項を構造化して1分で議事録を作成します。',
      [F.PROMPT]:
        'あなたは優秀なPMOです。以下の会議メモを整理し、Markdown形式で議事録を作成してください。\n\n# 出力構成\n1. 会議サマリー（3行以内）\n2. 決定事項\n3. アクションアイテム（表形式：タスク / 担当者 / 期限）\n4. 保留・次回確認事項\n\n# ルール\n- 事実と推測を混ぜないこと\n- 担当者や期限が不明な場合は「要確認」と明記すること',
      [F.SHARE_URL]: 'https://gemini.google.com/gem/example-meeting-minutes',
      [F.OUTPUT_IMAGE]:
        '## 会議サマリー\n次期リリースのスケジュールとQA体制について合意しました。\n\n## アクションアイテム\n| タスク | 担当者 | 期限 |\n| --- | --- | --- |\n| テスト計画書ドラフト作成 | 佐藤 | 12/26 |',
      [F.REFERENCE_URL]: 'https://example.com/guidelines/meeting-minutes',
      [F.NOTES]: '顧客固有の機密情報が含まれる文字起こしは、プロジェクト専用環境でのみ利用してください。',
      [A.STATUS]: CONFIG.STATUSES.PUBLISHED,
      [A.REVIEWER]: 'AI推進チーム',
      [A.REVIEW_NOTE]: '機密情報なし。汎用性が高く承認。',
      [A.UPDATED_AT]: now,
    },
    {
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_CHROME,
      [F.SKILL_NAME]: '開いている技術記事を3行要約＆社内共有文作成',
      [F.CATEGORY]: '調査・分析',
      [F.PURPOSE]:
        'Chromeで開いている海外の技術ブログや公式ドキュメントを日本語で要点整理し、Google Chatにそのまま貼れる共有メッセージを作成します。',
      [F.PROMPT]:
        '現在開いているページの内容を読み取り、以下の形式で日本語の共有メッセージを作成してください。\n\n【タイトル】（ページタイトル）\n【3行要約】\n・（ポイント1）\n・（ポイント2）\n・（ポイント3）\n【プロジェクトへの示唆】\n（実務で活かせる点や注意点を2文以内で）',
      [F.SHARE_URL]: '',
      [F.OUTPUT_IMAGE]:
        '【3行要約】\n・新バージョンでビルド時間が約40%短縮された\n・破壊的変更は非推奨APIの削除のみ\n・移行ガイドと自動修正CLIが提供されている',
      [F.REFERENCE_URL]: '',
      [F.NOTES]: '英語ページでもそのまま実行できます。',
      [A.STATUS]: CONFIG.STATUSES.PUBLISHED,
      [A.REVIEWER]: 'AI推進チーム',
      [A.REVIEW_NOTE]: '確認済み・公開承認。',
      [A.UPDATED_AT]: now,
    },
    {
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_APP,
      [F.SKILL_NAME]: '要件定義・ユーザーストーリー叩き台作成',
      [F.CATEGORY]: 'ドキュメント作成',
      [F.PURPOSE]:
        'ざっくりとした要望メモから、アジャイル開発で使えるユーザーストーリーと受け入れ基準（Given-When-Then形式）の叩き台を作成します。',
      [F.PROMPT]:
        'あなたは経験豊富なプロダクトオーナーです。入力された要望から以下を作成してください。\n\n1. ユーザーストーリー（「〜として、〜したい。なぜなら〜だからだ。」形式）\n2. 受け入れ基準（Given / When / Then 形式で3〜5件）\n3. 想定されるエッジケース・確認すべき質問リスト',
      [F.SHARE_URL]: 'https://gemini.google.com/gem/example-user-story',
      [F.OUTPUT_IMAGE]:
        '### ユーザーストーリー\n利用者として、キーワードでスキルを絞り込みたい。なぜなら目的のスキルを素早く見つけたいからだ。\n\n### 受け入れ基準\n- Given ポータルを開いている When 検索欄に「議事録」と入力する Then タイトルまたは用途に「議事録」を含むスキルのみ表示される',
      [F.REFERENCE_URL]: 'https://example.com/agile/user-story-guide',
      [F.NOTES]: 'バックログリファインメントの事前準備におすすめです。',
      [A.STATUS]: CONFIG.STATUSES.PUBLISHED,
      [A.REVIEWER]: 'AI推進チーム',
      [A.REVIEW_NOTE]: '承認済み。',
      [A.UPDATED_AT]: now,
    },
    {
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_CHROME,
      [F.SKILL_NAME]: 'PR差分レビュー観点チェック',
      [F.CATEGORY]: 'コード・開発',
      [F.PURPOSE]:
        'GitHubのPull Request画面を開いた状態で、セキュリティ・可読性・エッジケースの観点からレビュー指摘の抜け漏れをチェックします。',
      [F.PROMPT]:
        '現在開いているPull Requestの差分を確認し、以下の観点でレビューコメントの候補を挙げてください。\n1. バグ・エッジケースの懸念\n2. セキュリティ・機密情報漏洩リスク\n3. 可読性・保守性の改善提案\n\n各指摘は「重要度（高/中/低）」「該当箇所」「理由」「修正案」のセットで簡潔に出力してください。',
      [F.SHARE_URL]: '',
      [F.OUTPUT_IMAGE]:
        '- [中] `WebApp.gs`: URLリンク出力時に `javascript:` スキームを弾くバリデーションを追加するとより安全です。',
      [F.REFERENCE_URL]: '',
      [F.NOTES]: '最終判断は必ずレビュアー自身で行ってください。',
      [A.STATUS]: CONFIG.STATUSES.PUBLISHED,
      [A.REVIEWER]: 'AI推進チーム',
      [A.REVIEW_NOTE]: '承認済み。',
      [A.UPDATED_AT]: now,
    },
    {
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_CHROME,
      [F.SKILL_NAME]: '丁寧なビジネスメール・チャット返信案作成',
      [F.CATEGORY]: 'コミュニケーション',
      [F.PURPOSE]:
        'GmailやGoogle Chatで開いているスレッドの文脈を踏まえ、相手に配慮した返信案を「簡潔版」「丁寧版」の2パターン提案します。',
      [F.PROMPT]:
        '現在開いているメールまたはチャットのやり取りを踏まえ、返信文を2パターン作成してください。\n- パターンA：社内向けの簡潔でスピード感のある返信\n- パターンB：社外・ステークホルダー向けの丁寧な返信\n\n※ こちらが伝えたい要点は次の通りです：\n（ここに要点を1〜2行で入力）',
      [F.SHARE_URL]: '',
      [F.OUTPUT_IMAGE]:
        '【パターンA（社内向け）】\nご連絡ありがとうございます！内容確認しました。本日17時までに対応します。',
      [F.REFERENCE_URL]: '',
      [F.NOTES]: '送信前に宛先・固有名詞に誤りがないか必ず確認してください。',
      [A.STATUS]: CONFIG.STATUSES.PUBLISHED,
      [A.REVIEWER]: 'AI推進チーム',
      [A.REVIEW_NOTE]: '承認済み。',
      [A.UPDATED_AT]: now,
    },
    {
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_APP,
      [F.SKILL_NAME]: '週報ドラフト自動生成（レビュー待ちサンプル）',
      [F.CATEGORY]: 'ドキュメント作成',
      [F.PURPOSE]:
        '今週の作業メモから、成果・課題・来週の予定をまとめた週報ドラフトを作成します。（※承認待ちステータスのためポータルには非表示）',
      [F.PROMPT]:
        '以下の作業メモをもとに、上司向けの週報を「今週の成果」「課題・相談事項」「来週の予定」の3セクションで簡潔にまとめてください。',
      [F.SHARE_URL]: 'https://gemini.google.com/gem/example-weekly-report',
      [F.OUTPUT_IMAGE]: '',
      [F.REFERENCE_URL]: '',
      [F.NOTES]: '台帳でステータスを「公開」に変更するとポータルに表示されます。',
      [A.STATUS]: CONFIG.STATUSES.PENDING,
      [A.REVIEWER]: '',
      [A.REVIEW_NOTE]: '',
      [A.UPDATED_AT]: now,
    },
  ];

  const rows = samples.map((item) => {
    const row = new Array(totalCols).fill('');
    // タイムスタンプ列（通常1列目）
    row[0] = now;
    Object.keys(item).forEach((key) => {
      if (key in headerMap) {
        row[headerMap[key]] = item[key];
      }
    });
    return row;
  });

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, totalCols).setValues(rows);

  const msg = `サンプルデータ ${rows.length} 件（公開: 5件 / 承認待ち: 1件）を投入しました。`;
  console.log(msg);
  showAlertIfAvailable_('サンプルデータ投入完了', msg);
}

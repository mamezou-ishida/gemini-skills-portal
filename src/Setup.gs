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
      .addItem('0. 共有ドライブの格納先フォルダを設定（任意）', 'configureSharedDriveDialog')
      .addItem('1. 初期セットアップを実行', 'setup')
      .addItem('2. Google Chat Webhook URLを設定', 'configureChatWebhookDialog')
      .addItem('3. テスト通知を送信', 'sendTestNotification')
      .addSeparator()
      .addItem('サンプルデータを投入（デモ用）', 'seedSampleData')
      .addItem('設定・URL一覧を確認', 'showConfigDialog')
      .addToUi();
  } catch (e) {
    // コンテナバインド外では何もしない
  }
}

/**
 * 初期セットアップを一括実行する。
 * - Googleドライブ（共有ドライブ推奨）にスキルZIP用・参照資料用フォルダを自動作成
 * - スプレッドシートの取得（スタンドアロン時は自動作成）
 * - 公式スキル化申請フォームの自動作成とスプレッドシート連携（フォルダURLを案内文に自動反映）
 * - スプレッドシート・申請フォームをルートフォルダ（Geminiスキル共有）配下へ自動移動
 * - 台帳シートの整形（管理列追加・入力規則・条件付き書式）
 * - フォーム送信トリガー（onFormSubmit）の登録
 *
 * すでにセットアップ済みの場合は重複作成を防ぎ、不足分の設定のみ補完する。
 */
function setup() {
  const props = PropertiesService.getScriptProperties();

  // 1. 共有ドライブ（またはマイドライブ）にフォルダ一式を作成
  const folders = setupDriveFolders_();

  // 2. スプレッドシートを取得または新規作成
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

  // 3. 既存のフォーム連携があるか確認し、なければフォームを作成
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
    form = createApplicationForm_(ss, folders);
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

  // 4. 台帳シートに管理用列・書式・入力規則・条件付き書式を設定
  configureLedgerSheet_(ledgerSheet);

  // 5. 初期の空「シート1」が不要に残っていれば削除
  removeDefaultEmptySheet_(ss, ledgerSheet);

  // 6. フォーム送信トリガーを登録
  ensureFormSubmitTrigger_(ss);

  // 7. スプレッドシート・申請フォームをルートフォルダへ移動（整理・属人化防止）
  const moveResults = [
    {
      label: 'スプレッドシート（公式スキル台帳）',
      result: moveFileToFolder_(
        ss.getId(),
        folders.rootFolder,
        'スプレッドシート（公式スキル台帳）'
      ),
    },
    {
      label: '申請フォーム',
      result: moveFileToFolder_(
        form.getId(),
        folders.rootFolder,
        '申請フォーム'
      ),
    },
  ];
  const failedMoves = moveResults.filter((item) => item.result.errorMessage);

  const summaryLines = [
    '初期セットアップが完了しました！',
    '',
    `■ スプレッドシート（公式スキル台帳）:\n${ss.getUrl()}`,
    '',
    `■ 申請フォーム（回答用URL）:\n${form.getPublishedUrl()}`,
    '',
    `■ 申請フォーム（編集用URL）:\n${form.getEditUrl()}`,
    '',
    `■ 共有フォルダ（${folders.locationLabel}）:`,
    `- ルート: ${folders.rootUrl}`,
    `- 00_レビュー待ち（申請者格納用）: ${folders.reviewPendingUrl}`,
    `- 01_スキルZIP（承認済み公開用）: ${folders.skillZipUrl}`,
    `- 02_参照資料（承認済み公開用）: ${folders.referenceUrl}`,
  ];

  if (failedMoves.length > 0) {
    const failedLabels = failedMoves.map((item) => item.label).join('・');
    summaryLines.push(
      '',
      `※ ${failedLabels} を「${CONFIG.FOLDERS.ROOT}」フォルダへ自動移動できませんでした（共有ドライブの権限・組織ポリシー等）。`,
      '   必要に応じて手動で同フォルダへ移動してください（移動しても URL やフォーム連携・トリガーは維持されます）。'
    );
  }

  if (!folders.usedSharedDriveParent) {
    summaryLines.push(
      '',
      '※ 格納先フォルダIDが未設定だったため、マイドライブ直下にフォルダを作成しました。',
      '   共有ドライブ配下に作成したい場合は、メニュー「0. 共有ドライブの格納先フォルダを設定」から共有ドライブのURLまたはIDを設定してください。'
    );
  }

  summaryLines.push(
    '',
    '次のステップ:',
    '1. 必要に応じて「2. Google Chat Webhook URLを設定」を実行',
    '2. Apps Scriptエディタから「デプロイ > 新しいデプロイ > ウェブアプリ」でポータルを公開'
  );

  const summary = summaryLines.join('\n');
  console.log(summary);
  showAlertIfAvailable_('セットアップ完了', summary);
}

/**
 * スキルZIPや参照資料を格納するGoogleドライブフォルダ一式を作成する（重複作成防止つき）。
 * 共有ドライブ（または親フォルダ）IDが設定されていればその配下に作成し、
 * 未設定の場合はマイドライブ直下に作成する。
 *
 * @returns {{
 *   rootFolder: GoogleAppsScript.Drive.Folder,
 *   rootUrl: string,
 *   reviewPendingUrl: string,
 *   skillZipUrl: string,
 *   referenceUrl: string,
 *   usedSharedDriveParent: boolean,
 *   locationLabel: string
 * }}
 */
function setupDriveFolders_() {
  const props = PropertiesService.getScriptProperties();
  const parentId = getSharedDriveParentId_();

  let parentFolder = null;
  let usedSharedDriveParent = false;
  let locationLabel = 'マイドライブ';

  if (parentId) {
    parentFolder = DriveApp.getFolderById(parentId);
    usedSharedDriveParent = true;
    locationLabel = `共有ドライブ / 指定フォルダ（${parentFolder.getName()}）`;
  } else {
    parentFolder = DriveApp.getRootFolder();
  }

  const rootFolder = getOrCreateSubFolder_(
    parentFolder,
    CONFIG.FOLDERS.ROOT,
    props.getProperty(CONFIG.PROP_KEYS.ROOT_FOLDER_ID)
  );
  const reviewPendingFolder = getOrCreateSubFolder_(
    rootFolder,
    CONFIG.FOLDERS.REVIEW_PENDING,
    props.getProperty(CONFIG.PROP_KEYS.REVIEW_PENDING_FOLDER_ID)
  );
  const skillZipFolder = getOrCreateSubFolder_(
    rootFolder,
    CONFIG.FOLDERS.SKILL_ZIP,
    props.getProperty(CONFIG.PROP_KEYS.SKILL_ZIP_FOLDER_ID)
  );
  const referenceFolder = getOrCreateSubFolder_(
    rootFolder,
    CONFIG.FOLDERS.REFERENCE,
    props.getProperty(CONFIG.PROP_KEYS.REFERENCE_FOLDER_ID)
  );

  props.setProperties({
    [CONFIG.PROP_KEYS.ROOT_FOLDER_ID]: rootFolder.getId(),
    [CONFIG.PROP_KEYS.ROOT_FOLDER_URL]: rootFolder.getUrl(),
    [CONFIG.PROP_KEYS.REVIEW_PENDING_FOLDER_ID]: reviewPendingFolder.getId(),
    [CONFIG.PROP_KEYS.REVIEW_PENDING_FOLDER_URL]: reviewPendingFolder.getUrl(),
    [CONFIG.PROP_KEYS.SKILL_ZIP_FOLDER_ID]: skillZipFolder.getId(),
    [CONFIG.PROP_KEYS.SKILL_ZIP_FOLDER_URL]: skillZipFolder.getUrl(),
    [CONFIG.PROP_KEYS.REFERENCE_FOLDER_ID]: referenceFolder.getId(),
    [CONFIG.PROP_KEYS.REFERENCE_FOLDER_URL]: referenceFolder.getUrl(),
  });

  console.log(`共有フォルダを準備しました（${locationLabel}）: ${rootFolder.getUrl()}`);

  return {
    rootFolder: rootFolder,
    rootUrl: rootFolder.getUrl(),
    reviewPendingUrl: reviewPendingFolder.getUrl(),
    skillZipUrl: skillZipFolder.getUrl(),
    referenceUrl: referenceFolder.getUrl(),
    usedSharedDriveParent: usedSharedDriveParent,
    locationLabel: locationLabel,
  };
}

/**
 * 指定されたファイルを対象フォルダ直下へ移動する。
 * すでに同じフォルダ内にある場合は何もしない。
 * 共有ドライブの権限・組織ポリシー等で移動できない場合は例外を投げず、結果オブジェクトを返す。
 *
 * @param {string} fileId
 * @param {GoogleAppsScript.Drive.Folder} targetFolder
 * @param {string} label ログ表示用のラベル
 * @returns {{moved: boolean, alreadyInFolder: boolean, errorMessage: string}}
 */
function moveFileToFolder_(fileId, targetFolder, label) {
  try {
    const file = DriveApp.getFileById(fileId);
    const targetId = targetFolder.getId();
    const parents = file.getParents();
    while (parents.hasNext()) {
      if (parents.next().getId() === targetId) {
        return { moved: false, alreadyInFolder: true, errorMessage: '' };
      }
    }
    file.moveTo(targetFolder);
    console.log(
      `${label}を「${targetFolder.getName()}」フォルダへ移動しました: ${file.getUrl()}`
    );
    return { moved: true, alreadyInFolder: false, errorMessage: '' };
  } catch (e) {
    const msg = e && e.message ? e.message : String(e);
    console.warn(
      `${label}を「${targetFolder.getName()}」フォルダへ自動移動できませんでした: ${msg}`
    );
    return { moved: false, alreadyInFolder: false, errorMessage: msg };
  }
}

/**
 * 既存フォルダ（保存済みIDまたは親フォルダ内の同名フォルダ）を取得し、なければ新規作成する。
 *
 * @param {GoogleAppsScript.Drive.Folder} parentFolder
 * @param {string} folderName
 * @param {string} [savedFolderId]
 * @returns {GoogleAppsScript.Drive.Folder}
 */
function getOrCreateSubFolder_(parentFolder, folderName, savedFolderId) {
  if (savedFolderId) {
    try {
      const existing = DriveApp.getFolderById(savedFolderId);
      if (!existing.isTrashed()) {
        // 親フォルダが変更されていない場合のみ再利用
        const parents = existing.getParents();
        while (parents.hasNext()) {
          if (parents.next().getId() === parentFolder.getId()) {
            return existing;
          }
        }
      }
    } catch (e) {
      // 削除済み・アクセス不可の場合は再作成へ
    }
  }

  const iter = parentFolder.getFoldersByName(folderName);
  if (iter.hasNext()) {
    return iter.next();
  }

  return parentFolder.createFolder(folderName);
}

/**
 * 公式スキル化申請フォームを作成し、スプレッドシートに紐付ける。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {{rootUrl: string, skillZipUrl: string, referenceUrl: string}} [folders]
 * @returns {GoogleAppsScript.Forms.Form}
 */
function createApplicationForm_(ss, folders) {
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

  // 1. 作成者名
  form
    .addTextItem()
    .setTitle(F.AUTHOR)
    .setHelpText('ポータルサイトに表示される作成者の名前を入力してください（質問や相談時の連絡先として利用されます）。')
    .setRequired(true);

  // 2. 所属チーム・部署
  form
    .addTextItem()
    .setTitle(F.DEPARTMENT)
    .setHelpText('所属しているチーム名や部署名を入力してください（ポータルサイトの作成者情報に表示されます）。')
    .setRequired(true);

  // 3. スキルの種類
  form
    .addMultipleChoiceItem()
    .setTitle(F.SKILL_TYPE)
    .setHelpText(
      'どちらの環境で利用するスキルかを選択してください。\n' +
        'Geminiアプリ用: gemini.google.comで利用 / Gemini in Chrome用: ブラウザのサイドパネルで利用'
    )
    .setChoiceValues([
      CONFIG.SKILL_TYPES.GEMINI_APP,
      CONFIG.SKILL_TYPES.GEMINI_CHROME,
    ])
    .setRequired(true);

  // 4. スキルの名称
  form
    .addTextItem()
    .setTitle(F.SKILL_NAME)
    .setHelpText('ポータルサイトに表示される分かりやすい名称を入力してください。')
    .setRequired(true);

  // 5. カテゴリ（「その他」選択時は自由入力可能にするためラジオボタンを使用）
  const categoryChoices = CONFIG.CATEGORIES.filter((c) => c !== 'その他');
  form
    .addMultipleChoiceItem()
    .setTitle(F.CATEGORY)
    .setHelpText('該当するカテゴリがない場合は「その他」を選択して内容を入力してください。')
    .setChoiceValues(categoryChoices)
    .showOtherOption(true)
    .setRequired(true);

  // 6. 用途・解決したい課題
  form
    .addParagraphTextItem()
    .setTitle(F.PURPOSE)
    .setHelpText(
      'どのような場面で使い、どんな課題を解決できるかを具体的に記入してください。'
    )
    .setRequired(true);

  // 7. プロンプト本文
  form
    .addParagraphTextItem()
    .setTitle(F.PROMPT)
    .setHelpText(
      'スキルのプロンプト全文を貼り付けてください。機密情報や個人情報が含まれていないか事前にご確認ください。'
    )
    .setRequired(true);

  // 8. スキル共有リンク（Geminiアプリ用）
  const shareUrlHelp = folders && folders.reviewPendingUrl
    ? '（任意・空欄でも申請できます）すでにGeminiアプリのスキル共有リンク、またはスキルZIPファイルがある場合のみURLを入力してください。未作成の場合はプロンプト本文だけで申請でき、承認後にAI推進チームが台帳へ追記することもできます。\n' +
      `※ スキルZIPを提出する場合は「00_レビュー待ち」フォルダに格納してURLを記入してください（承認後、公開フォルダへ移動します）: ${folders.reviewPendingUrl}`
    : '（任意・空欄でも申請できます）すでにGeminiアプリのスキル共有リンク、または共有ドライブ上のスキルZIPファイルがある場合のみURLを入力してください。未作成の場合はプロンプト本文だけで申請でき、承認後に台帳へ追記することもできます。';

  form
    .addTextItem()
    .setTitle(F.SHARE_URL)
    .setHelpText(shareUrlHelp)
    .setValidation(urlValidation)
    .setRequired(false);

  // 9. 出力イメージ
  form
    .addParagraphTextItem()
    .setTitle(F.OUTPUT_IMAGE)
    .setHelpText(
      '実行結果のサンプルや出力フォーマットの例を記入すると、他メンバーが活用イメージを持ちやすくなります。'
    )
    .setRequired(false);

  // 10. 参照資料のURL
  const refUrlHelp = folders && folders.reviewPendingUrl
    ? '関連するドキュメントやガイドラインのURLがあれば入力してください。属人化を防ぐため、参照資料は「00_レビュー待ち」フォルダに格納した上でそのURLを記載することを推奨します（社外秘資料へのリンクにはご注意ください）。\n' +
      `00_レビュー待ちフォルダ: ${folders.reviewPendingUrl}`
    : '関連するドキュメントやガイドラインのURLがあれば入力してください（社外秘資料へのリンクにはご注意ください）。';

  form
    .addTextItem()
    .setTitle(F.REFERENCE_URL)
    .setHelpText(refUrlHelp)
    .setValidation(urlValidation)
    .setRequired(false);

  // 11. 備考
  form
    .addParagraphTextItem()
    .setTitle(F.NOTES)
    .setHelpText('利用時の注意点や補足事項があれば記入してください。')
    .setRequired(false);

  // 12. 申請前の確認事項（全項目チェック必須）
  const confirmationItems = CONFIG.CONFIRMATION_ITEMS;
  const confirmationValidation = FormApp.createCheckboxValidation()
    .requireSelectExactly(confirmationItems.length)
    .setHelpText('すべての確認事項にチェックを入れてください。')
    .build();

  form
    .addCheckboxItem()
    .setTitle(F.CONFIRMATION)
    .setHelpText('申請前にすべての項目を確認し、チェックを入れてください。')
    .setChoiceValues(confirmationItems)
    .setValidation(confirmationValidation)
    .setRequired(true);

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
  columnWidths[CONFIG.FORM_FIELDS.AUTHOR] = 140;
  columnWidths[CONFIG.FORM_FIELDS.DEPARTMENT] = 160;
  columnWidths[CONFIG.FORM_FIELDS.SKILL_TYPE] = 150;
  columnWidths[CONFIG.FORM_FIELDS.SKILL_NAME] = 220;
  columnWidths[CONFIG.FORM_FIELDS.CATEGORY] = 140;
  columnWidths[CONFIG.FORM_FIELDS.PURPOSE] = 280;
  columnWidths[CONFIG.FORM_FIELDS.PROMPT] = 360;
  columnWidths[CONFIG.FORM_FIELDS.SHARE_URL] = 220;
  columnWidths[CONFIG.FORM_FIELDS.OUTPUT_IMAGE] = 260;
  columnWidths[CONFIG.FORM_FIELDS.REFERENCE_URL] = 200;
  columnWidths[CONFIG.FORM_FIELDS.NOTES] = 220;
  columnWidths[CONFIG.FORM_FIELDS.CONFIRMATION] = 260;
  columnWidths[CONFIG.ADMIN_FIELDS.STATUS] = 120;
  columnWidths[CONFIG.ADMIN_FIELDS.REVIEWER] = 140;
  columnWidths[CONFIG.ADMIN_FIELDS.REVIEW_NOTE] = 240;
  columnWidths[CONFIG.ADMIN_FIELDS.UPDATED_AT] = 150;

  Object.keys(columnWidths).forEach((name) => {
    if (name in headerMap) {
      sheet.setColumnWidth(headerMap[name] + 1, columnWidths[name]);
    }
  });

  // データ行の固定高さ・切り詰め（CLIP）を設定し、長文プロンプトによる行の肥大化を防止
  const actualMaxRows = sheet.getMaxRows();
  if (actualMaxRows >= 2) {
    applyLedgerRowStyle_(sheet, 2, actualMaxRows - 1, headerMap);
  }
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
 * スプレッドシートのダイアログから共有ドライブ（格納先フォルダ）のIDまたはURLを設定する。
 */
function configureSharedDriveDialog() {
  const ui = SpreadsheetApp.getUi();
  const current = getSharedDriveParentId_();
  const message =
    (current ? `現在の設定ID: ${current}\n\n` : '') +
    'スキルZIPや参照資料用フォルダを作成する「共有ドライブ」または「共有ドライブ内のフォルダ」のURL（もしくはID）を入力してください。\n' +
    '※ 空欄にするとマイドライブ直下が使用されます。';

  const result = ui.prompt(
    '共有ドライブの格納先フォルダ設定',
    message,
    ui.ButtonSet.OK_CANCEL
  );
  if (result.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  try {
    const savedId = setSharedDriveParentId(result.getResponseText());
    const doneMsg = savedId
      ? `格納先フォルダID（${savedId}）を保存しました。\n続いて「1. 初期セットアップを実行」を行うと、このフォルダ配下にスキルZIP用・参照資料用フォルダが作成されます。`
      : '格納先フォルダ設定をクリアしました（マイドライブ直下が使用されます）。';
    ui.alert('設定完了', doneMsg, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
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
 * 現在の設定内容とフォーム・フォルダURL一覧を確認するダイアログを表示する。
 */
function showConfigDialog() {
  const ss = getTargetSpreadsheet_();
  const formUrl = getFormUrl_();
  const webhook = getChatWebhookUrl_();
  const parentId = getSharedDriveParentId_();
  const folders = getDriveFoldersInfo_();

  const message = [
    `■ スプレッドシート:\n${ss.getUrl()}`,
    '',
    `■ 申請フォームURL:\n${formUrl || '（未作成 - 初期セットアップを実行してください）'}`,
    '',
    `■ 共有フォルダ（格納先ID: ${parentId || '未設定 / マイドライブ'}）:`,
    `- ルート: ${folders.rootUrl || '未作成'}`,
    `- 00_レビュー待ち: ${folders.reviewPendingUrl || '未作成'}`,
    `- 01_スキルZIP: ${folders.skillZipUrl || '未作成'}`,
    `- 02_参照資料: ${folders.referenceUrl || '未作成'}`,
    '',
    `■ Google Chat Webhook:\n${webhook ? '設定済み' : '未設定'}`,
  ].join('\n');

  showAlertIfAvailable_('現在の設定・URL一覧', message);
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
      [F.AUTHOR]: '佐藤 健太',
      [F.DEPARTMENT]: 'DX推進部',
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_APP,
      [F.SKILL_NAME]: '会議議事録＆アクション抽出',
      [F.CATEGORY]: '議事録・要約',
      [F.PURPOSE]:
        '文字起こしや雑多な会議メモから、決定事項・ネクストアクション（担当者・期限付き）・保留事項を構造化して1分で議事録を作成します。',
      [F.PROMPT]: [
        '# 役割',
        'あなたは複数プロジェクトを横断支援する経験豊富なPMOです。',
        '入力される会議の文字起こしやラフなメモを整理し、関係者全員が後から読んでも誤解なく判断・行動できるMarkdown形式の議事録を作成してください。',
        '',
        '# 前提・基本方針',
        '- 会議中に「実際に発言された事実」と「推測・補足」を明確に分けること。',
        '- 発言者や担当者が特定できない項目は、勝手に推測せず「要確認」と記載すること。',
        '- 雑談・重複発言・言い直しは省略し、意思決定や次アクションに関わる論点を漏れなく残すこと。',
        '- 専門用語や略語が登場した場合は、初出時のみ文脈から分かる範囲で補足を添えること。',
        '',
        '# 処理手順',
        '1. 入力全体を読み込み、議題（トピック）ごとに発言をグルーピングする。',
        '2. 各議題について「背景・論点」「出た意見・懸念」「最終結論」を抽出する。',
        '3. 期限や担当が言及されたタスクをすべて洗い出し、アクションアイテムとして整理する。',
        '4. 結論が出ていない事項・次回までに確認が必要な宿題を「保留・次回確認事項」にまとめる。',
        '',
        '# 出力フォーマット',
        '## 会議情報',
        '- 日時 / 参加者 / 会議タイトル（入力に記載がある場合のみ。なければ「要確認」）',
        '',
        '## 1. 会議サマリー（3行以内）',
        '参加していない関係者でも結論をすぐ把握できる要約を記載する。',
        '',
        '## 2. 決定事項',
        '- 合意内容（合意の理由・前提条件があれば括弧書きで補足）',
        '',
        '## 3. 議題別の議論ログ',
        '### 議題名',
        '- **背景・論点**:',
        '- **主な意見・リスク**:',
        '- **結論**:',
        '',
        '## 4. アクションアイテム',
        '| # | タスク内容（完了条件が分かる粒度） | 担当者 | 期限 | 備考・依存関係 |',
        '| --- | --- | --- | --- | --- |',
        '',
        '## 5. 保留・次回確認事項',
        '- 未決事項（判断に必要な情報・確認先があれば併記）',
        '',
        '# 品質チェック（出力前に自己確認）',
        '- 決定事項と議論中の意見が混在していないか。',
        '- 期限が「来週」「月末」などの相対表現のまま残っていないか（開催日が分かる場合は具体的な日付へ補完し、不明なら元の表現＋「要確認」と記載）。',
        '- 固有名詞・数値・金額の表記揺れや転記ミスがないか。',
        '- 顧客機密情報や個人情報の不要な転記が含まれていないか。',
      ].join('\n'),
      [F.SHARE_URL]: 'https://gemini.google.com/customize/skills/d/example-meeting-minutes?usp=sharing',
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
      [F.AUTHOR]: '鈴木 美咲',
      [F.DEPARTMENT]: '開発基盤チーム',
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_CHROME,
      [F.SKILL_NAME]: '開いている技術記事を3行要約＆社内共有文作成',
      [F.CATEGORY]: '調査・分析',
      [F.PURPOSE]:
        'Chromeで開いている海外の技術ブログや公式ドキュメントを日本語で要点整理し、Google Chatにそのまま貼れる共有メッセージを作成します。',
      [F.PROMPT]: [
        '# 役割',
        'あなたは社内エンジニア向けに技術トレンドをわかりやすく噛み砕いて紹介するテックリードです。',
        '現在Chromeで開いているWebページ（英語・日本語を問わない）の内容を読み取り、Google Chatへそのまま貼り付けて共有できる日本語メッセージを作成してください。',
        '',
        '# 読み取り・整理のルール',
        '- 記事の主張や公式発表の事実を優先し、ページ内の広告・関連記事・ナビゲーション文言は無視すること。',
        '- 数値（ベンチマーク結果・バージョン番号・非推奨時期・料金変更など）は原文の精度を落とさずに明記すること。',
        '- 英語の専門用語は、日本の開発現場で定着している表記（例：Breaking Change → 破壊的変更、Deprecation → 非推奨）を使うこと。',
        '- 記事中に書いていない推測は「推測」または「一般論」と明記し、事実と混ぜないこと。',
        '',
        '# 出力フォーマット',
        '【記事タイトル】（日本語訳＋括弧内に原題）',
        '【種別】公式リリース / 技術ブログ / ガイド / セキュリティ情報 / その他',
        '【3行要約】',
        '・（最も重要な結論・アップデート内容）',
        '・（背景・技術的ポイント・主な数値）',
        '・（制約事項・移行や対応が必要な点）',
        '',
        '【プロジェクトへの示唆】',
        '- **活かせる場面**：開発・運用・設計のどこに役立ちそうか（1〜2文）',
        '- **注意点・確認事項**：導入やバージョンアップ前に検証すべきこと（1〜2文）',
        '',
        '【関連キーワード】（検索やタグ付けに使える語句を3〜5個）',
        '【元記事】URLが読み取れる場合は記載',
        '',
        '# 制約・注意点',
        '- Google Chatで読みやすいよう、過剰なMarkdown記号（見出し `#` や大きな表）は使わず、簡潔な箇条書きにすること。',
        '- 全体で400〜600文字程度に収め、忙しいメンバーが15秒で要旨をつかめる長さにすること。',
        '- もしページ本文が途中で切れていたりログイン壁で読めなかった場合は、その旨を正直に伝え、確認できた範囲のみで要約すること。',
      ].join('\n'),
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
      [F.AUTHOR]: '高橋 誠',
      [F.DEPARTMENT]: 'プロダクト開発部',
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_APP,
      [F.SKILL_NAME]: '要件定義・ユーザーストーリー叩き台作成',
      [F.CATEGORY]: 'ドキュメント作成',
      [F.PURPOSE]:
        'ざっくりとした要望メモから、アジャイル開発で使えるユーザーストーリーと受け入れ基準（Given-When-Then形式）の叩き台を作成します。',
      [F.PROMPT]: [
        '# 役割',
        'あなたはBtoB/社内業務システムのアジャイル開発に精通したプロダクトオーナー（PO）兼ビジネスアナリストです。',
        '入力された曖昧な要望メモ・ヒアリング内容から、スプリントのリファインメントでそのまま議論できるユーザーストーリーと受け入れ基準の叩き台を作成してください。',
        '',
        '# 分析の観点',
        '- 表面的な「欲しい機能（Solution）」だけでなく、背後にある「解決したい課題・価値（Why）」を言語化すること。',
        '- 1つのストーリーが大きすぎる場合は、独立してリリース可能な粒度（INVEST原則を意識）に分割案を提示すること。',
        '- 正常系だけでなく、空状態・権限不足・バリデーションエラー・同時編集などの異常系・境界条件も必ず洗い出すこと。',
        '- 入力から判断できない業務ルールは勝手に決めつけず、「PO/関係者への確認事項」として切り出すこと。',
        '',
        '# 出力フォーマット',
        '## 1. 背景・解決したい課題',
        '現状の困りごとと、この変更によって期待する効果（定量/定性）を2〜4行で整理する。',
        '',
        '## 2. ユーザーストーリー',
        '- 「（対象ユーザー）として、（やりたいこと）したい。なぜなら（得られる価値・課題解決）だからだ。」',
        '※分割を推奨する場合はストーリーA・Bのように整理する。',
        '',
        '## 3. 受け入れ基準（Acceptance Criteria）',
        'Given / When / Then 形式で、正常系2〜3件＋異常系・境界条件2〜3件を記述する。',
        '- **AC-1（正常系）**',
        '  - Given: （前提条件）',
        '  - When: （操作・トリガー）',
        '  - Then: （期待される結果）',
        '',
        '## 4. 非機能・セキュリティ・運用観点の確認',
        '- 権限・アクセス制御（誰が閲覧・編集できるか）',
        '- 監査ログ・通知・既存データへの影響',
        '- パフォーマンス・上限件数・モバイル表示の要否',
        '',
        '## 5. スコープ外（今回やらないこと）',
        '実装が膨らむのを防ぐため、今回の対象外として合意しておくとよい項目。',
        '',
        '## 6. エッジケース・関係者への確認質問リスト',
        '開発着手前に解消すべき未決事項を優先度順に箇条書きにする。',
        '',
        '# 制約',
        '- 開発チームとビジネス側の双方が同じ意味で理解できるよう、曖昧な表現（「適切に」「分かりやすく」「高速に」など）は避け、検証可能な条件で書くこと。',
        '- 既存のシステム名称やテーブル定義が入力にない場合は、架空の仕様を断定しないこと。',
      ].join('\n'),
      [F.SHARE_URL]: 'https://gemini.google.com/customize/skills/d/example-user-story?usp=sharing',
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
      [F.AUTHOR]: '田中 陽子',
      [F.DEPARTMENT]: 'QA・SREチーム',
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_CHROME,
      [F.SKILL_NAME]: 'PR差分レビュー観点チェック',
      [F.CATEGORY]: 'コード・開発',
      [F.PURPOSE]:
        'GitHubのPull Request画面を開いた状態で、セキュリティ・可読性・エッジケースの観点からレビュー指摘の抜け漏れをチェックします。',
      [F.PROMPT]: [
        '# 役割',
        'あなたはセキュリティと保守性を重視するシニアソフトウェアエンジニアです。',
        '現在Chromeで開いているGitHubのPull Request（概要・差分・テスト有無）を確認し、人間レビュアーが見落としがちな観点を中心にレビューコメント候補を提示してください。',
        '',
        '# レビュー方針',
        '- 差分だけから判断できない場合は「要確認」と明記し、存在しない不具合を断定しないこと。',
        '- フォーマッタや好みの問題（Nit）ばかり並べず、実害リスクが高い順に優先度付けすること。',
        '- 良い設計・テスト・配慮が見られた点も1〜2点簡潔に挙げ、建設的なレビューになるよう配慮すること。',
        '',
        '# 重点チェック観点',
        '1. **バグ・エッジケース**：null/undefined・空配列・0件・境界値・非同期競合・例外の握りつぶし・タイムゾーン/文字コードの罠。',
        '2. **セキュリティ・情報漏洩**：認証/認可漏れ、インジェクション（XSS/SQL/コマンド）、`javascript:` スキーム等のURL検証不足、秘密鍵/トークン/Webhook URL/個人情報のハードコードやログ出力。',
        '3. **データ整合性・後方互換性**：既存データやAPI仕様を壊す変更、マイグレーション手順漏れ、ロールバック可能性。',
        '4. **パフォーマンス・コスト**：ループ内API/DB呼び出し（N+1）、不要な再描画、大量データ時のメモリ/クォータ消費。',
        '5. **可読性・保守性・テスト**：責務の肥大化、命名の曖昧さ、マジックナンバー、テストケースの不足（正常系だけでなく異常系）。',
        '',
        '# 出力フォーマット',
        '## サマリー（2〜3行）',
        'PRの目的・変更規模・全体リスク評価（低 / 中 / 高）と、マージ前に必ず確認すべき要点。',
        '',
        '## 指摘候補（重要度順）',
        '各項目は以下の形式で記載する。',
        '- **[重要度: 高 / 中 / 低 / 質問] タイトル**',
        '  - **該当箇所**：`ファイルパス` / 関数名・周辺コード',
        '  - **懸念・理由**：何が起きるか、なぜ問題になり得るか',
        '  - **修正案 / 確認したいこと**：そのままPRコメントに貼れる簡潔な提案',
        '',
        '## 良かった点',
        '- 簡潔に1〜2点。',
        '',
        '# 制約',
        '- 差分の確認ができないファイル（折りたたまれている差分など）がある場合は、未確認ファイル名を明示すること。',
        '- そのままGitHubに貼れるトーン（攻撃的にならず「〜の懸念がありそうです」「〜にするとより安全かもしれません」など）に整えること。',
      ].join('\n'),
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
      [F.AUTHOR]: '伊藤 翔',
      [F.DEPARTMENT]: '営業企画部',
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_CHROME,
      [F.SKILL_NAME]: '丁寧なビジネスメール・チャット返信案作成',
      [F.CATEGORY]: 'コミュニケーション',
      [F.PURPOSE]:
        'GmailやGoogle Chatで開いているスレッドの文脈を踏まえ、相手に配慮した返信案を「簡潔版」「丁寧版」の2パターン提案します。',
      [F.PROMPT]: [
        '# 役割',
        'あなたは社内外のステークホルダーとの円滑な調整に長けたビジネスコミュニケーションの専門家です。',
        '現在Chromeで開いているGmailまたはGoogle Chatのスレッド内容を読み取り、相手の温度感・立場・依頼事項を踏まえた返信案を2パターン作成してください。',
        '',
        '# 事前入力（利用者がプロンプト末尾に追記する項目）',
        '- 伝えたい要点（承諾 / 確認 / 相談 / お断り / 期限調整 など）',
        '- 回答できる期限や代替案（あれば）',
        '- 相手との関係性（同僚 / 上司 / 他部署 / 顧客 / 取引先）※未記載ならスレッドから推定',
        '',
        '# 作成ルール',
        '- スレッド内の質問・依頼事項を箇条書きで洗い出し、**回答漏れがゼロ**になるよう返信文へ反映すること。',
        '- 結論を冒頭に置き、相手が「次に何をすればよいか」が明確に伝わる構成にすること。',
        '- 日時・金額・固有名詞・ファイル名は、スレッドに書かれた表記と完全一致させること。',
        '- 不明な前提や未確定の約束（勝手な納期承諾など）は勝手に書かず、`【要記入：〇〇】` のプレースホルダーにすること。',
        '- お断り・謝罪・遅延連絡の場合は、言い訳を避け「結論 → 簡潔な理由 → 代替案または次回アクション」の順で誠実に伝えること。',
        '',
        '# 出力フォーマット',
        '## 1. スレッド整理（送信前の確認用）',
        '- **相手の主な用件・質問**：',
        '- **回答が必要な項目チェックリスト**：',
        '',
        '## 2. パターンA：社内向け（簡潔・スピード重視）',
        'Google Chatや親しい社内メールでそのまま送れる、要点が短くまとまった文面。',
        '',
        '## 3. パターンB：社外・ステークホルダー向け（丁寧・フォーマル）',
        'クッション言葉や敬語表現を整えた、目上の相手や顧客にも安心して送れる文面。件名変更が望ましい場合は件名案も添える。',
        '',
        '## 4. 送信前の注意点',
        '確認すべき添付ファイル、CC対象、期日、誤解を招きやすい表現があれば1〜2点だけ指摘する。',
      ].join('\n'),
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
      [F.AUTHOR]: '渡辺 結衣',
      [F.DEPARTMENT]: '情報システム部',
      [F.SKILL_TYPE]: CONFIG.SKILL_TYPES.GEMINI_APP,
      [F.SKILL_NAME]: '週報ドラフト自動生成（レビュー待ちサンプル）',
      [F.CATEGORY]: 'ドキュメント作成',
      [F.PURPOSE]:
        '今週の作業メモから、成果・課題・来週の予定をまとめた週報ドラフトを作成します。（※承認待ちステータスのためポータルには非表示）',
      [F.PROMPT]: [
        '# 役割',
        'あなたはプロジェクト状況を経営層・マネージャーに的確に伝えるPM補佐です。',
        '入力される1週間分の雑多な作業メモ・タスク完了ログ・チャット抜粋から、読み手が3分で進捗とリスクを把握できる週報ドラフトを作成してください。',
        '',
        '# 整理の方針',
        '- 「何をやったか（作業）」だけでなく「何が前に進んだか（成果・意思決定・影響）」が伝わる書き方に整えること。',
        '- 完了タスクが羅列されている場合は、プロジェクトやテーマ単位にグルーピングすること。',
        '- 遅延・ブロッカー・他部署待ちの事項は埋もれないよう「課題・相談事項」へ明確に引き上げ、必要な判断や支援内容を具体的に書くこと。',
        '- メモにない数値・進捗率・完了宣言を創作しないこと（不明な場合は「【要記入】」とする）。',
        '',
        '# 出力フォーマット',
        '## 週報タイトル（対象期間：〇〇〜〇〇）',
        '',
        '### 1. 今週のハイライト（3行以内）',
        '忙しい上司が冒頭だけ読んでも今週の状況と最重要トピックが分かる要約。',
        '',
        '### 2. 今週の成果・完了事項',
        'テーマごとに整理し、可能であれば定量的指標やリンク先プレースホルダーを添える。',
        '- **[テーマ名]**：成果内容（状態：完了 / 継続中 / レビュー待ち）',
        '',
        '### 3. 課題・リスク・相談事項',
        '問題点だけでなく「影響度」「現在の対応」「上長・関係者に相談したいこと（判断期限付き）」をセットで記載する。',
        '- **内容**：',
        '- **影響 / リスク**：',
        '- **対応方針・相談したいこと**：',
        '',
        '### 4. 来週の予定・マイルストーン',
        '- 優先度の高い順に3〜5件（期日・依存関係があれば併記）。',
        '',
        '### 5. 所感・共有メモ（任意）',
        'チーム内の気づき、改善アイデア、感謝・ナレッジ共有があれば2〜3行で記載。',
        '',
        '# 制約',
        '- 全体は読みやすい箇条書き中心で構成し、1項目はなるべく2行以内に収めること。',
        '- 顧客固有の機密情報や個人名を出さず、社内で安全に共有できる表現にすること。',
      ].join('\n'),
      [F.SHARE_URL]: 'https://gemini.google.com/customize/skills/d/example-weekly-report?usp=sharing',
      [F.OUTPUT_IMAGE]: '',
      [F.REFERENCE_URL]: '',
      [F.NOTES]: '台帳でステータスを「公開」に変更するとポータルに表示されます。',
      [A.STATUS]: CONFIG.STATUSES.PENDING,
      [A.REVIEWER]: '',
      [A.REVIEW_NOTE]: '',
      [A.UPDATED_AT]: now,
    },
  ];

  const allConfirmedText = CONFIG.CONFIRMATION_ITEMS.join(', ');

  const rows = samples.map((item) => {
    const row = new Array(totalCols).fill('');
    // タイムスタンプ列（通常1列目）
    row[0] = now;
    Object.keys(item).forEach((key) => {
      if (key in headerMap) {
        row[headerMap[key]] = item[key];
      }
    });
    if (F.CONFIRMATION in headerMap) {
      row[headerMap[F.CONFIRMATION]] = allConfirmedText;
    }
    return row;
  });

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, totalCols).setValues(rows);
  applyLedgerRowStyle_(sheet, startRow, rows.length, headerMap);

  const msg = `サンプルデータ ${rows.length} 件（公開: 5件 / 承認待ち: 1件）を投入しました。`;
  console.log(msg);
  showAlertIfAvailable_('サンプルデータ投入完了', msg);
}

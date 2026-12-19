/**
 * ポータルサイト（GAS Webアプリ）バックエンド
 */

/**
 * Webアプリのエントリーポイント。
 *
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  template.portalTitle = CONFIG.PORTAL_TITLE;
  template.portalSubtitle = CONFIG.PORTAL_SUBTITLE;

  return template
    .evaluate()
    .setTitle(CONFIG.PORTAL_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * HTMLテンプレート内で別ファイル（Styles.html / Script.html）をインクルードするヘルパー。
 *
 * @param {string} filename
 * @returns {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * フロントエンドから呼び出されるデータ取得API。
 * 公開ステータスが「公開」のスキルのみを返す（レビューメモや申請者メール等の内部情報は除外）。
 *
 * @returns {Object}
 */
function getPortalData() {
  const sheet = getLedgerSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const meta = {
    portalTitle: CONFIG.PORTAL_TITLE,
    portalSubtitle: CONFIG.PORTAL_SUBTITLE,
    pageSize: Number(CONFIG.PORTAL_PAGE_SIZE) > 0 ? Number(CONFIG.PORTAL_PAGE_SIZE) : 12,
    formUrl: getFormUrl_(),
    categories: CONFIG.CATEGORIES,
    skillTypes: [
      CONFIG.SKILL_TYPES.GEMINI_APP,
      CONFIG.SKILL_TYPES.GEMINI_CHROME,
    ],
  };

  if (lastRow < 2 || lastCol === 0) {
    return {
      meta: meta,
      skills: [],
    };
  }

  const headerMap = getHeaderMap_(sheet);
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const F = CONFIG.FORM_FIELDS;
  const A = CONFIG.ADMIN_FIELDS;

  const getCell = (row, fieldName) => {
    const idx = headerMap[fieldName];
    return idx !== undefined ? row[idx] : '';
  };

  const skills = [];
  values.forEach((row, index) => {
    const status = String(getCell(row, A.STATUS) || '').trim();
    if (status !== CONFIG.STATUSES.PUBLISHED) {
      return;
    }

    const name = String(getCell(row, F.SKILL_NAME) || '').trim();
    if (!name) {
      return;
    }

    const updatedRaw = getCell(row, A.UPDATED_AT) || row[0];
    const updatedAt = formatDate_(updatedRaw);

    skills.push({
      id: `skill-${index + 2}`,
      author: String(getCell(row, F.AUTHOR) || '').trim(),
      department: String(getCell(row, F.DEPARTMENT) || '').trim(),
      skillType: String(getCell(row, F.SKILL_TYPE) || '').trim(),
      skillName: name,
      category: String(getCell(row, F.CATEGORY) || 'その他').trim(),
      purpose: String(getCell(row, F.PURPOSE) || '').trim(),
      prompt: String(getCell(row, F.PROMPT) || '').trim(),
      shareUrl: sanitizeUrl_(String(getCell(row, F.SHARE_URL) || '').trim()),
      outputImage: String(getCell(row, F.OUTPUT_IMAGE) || '').trim(),
      referenceUrl: sanitizeUrl_(
        String(getCell(row, F.REFERENCE_URL) || '').trim()
      ),
      notes: String(getCell(row, F.NOTES) || '').trim(),
      updatedAt: updatedAt,
    });
  });

  // 新しいスキルが先頭に来るように逆順にする
  skills.reverse();

  return {
    meta: meta,
    skills: skills,
  };
}

/**
 * http:// または https:// で始まるURLのみ許可する。
 *
 * @param {string} url
 * @returns {string}
 */
function sanitizeUrl_(url) {
  if (!url) {
    return '';
  }
  return /^https?:\/\/[^\s]+$/i.test(url) ? url : '';
}

/**
 * 日付を YYYY/MM/DD 形式の文字列に変換する。
 *
 * @param {*} value
 * @returns {string}
 */
function formatDate_(value) {
  if (!value) {
    return '';
  }
  const date = value instanceof Date ? value : new Date(value);
  if (isNaN(date.getTime())) {
    return '';
  }
  return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy/MM/dd');
}

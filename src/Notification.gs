/**
 * フォーム送信トリガー処理 & Google Chat 自動通知
 */

/**
 * Googleフォーム送信時に自動実行されるトリガーハンドラ。
 * 1. 台帳シートの該当行に「承認待ち」ステータスと更新日を自動セット
 * 2. Google Chat Webhook URL が設定されていれば通知カードを送信
 *
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmit(e) {
  try {
    const sheet =
      e && e.range ? e.range.getSheet() : getLedgerSheet_();
    const row = e && e.range ? e.range.getRow() : sheet.getLastRow();
    const headerMap = getHeaderMap_(sheet);
    const totalCols = sheet.getLastColumn();

    // 管理用列に初期値をセット
    const now = new Date();
    const statusCol = headerMap[CONFIG.ADMIN_FIELDS.STATUS];
    if (statusCol !== undefined) {
      sheet.getRange(row, statusCol + 1).setValue(CONFIG.STATUSES.PENDING);
    }
    const updatedCol = headerMap[CONFIG.ADMIN_FIELDS.UPDATED_AT];
    if (updatedCol !== undefined) {
      sheet.getRange(row, updatedCol + 1).setValue(now);
    }

    // フォーム送信で挿入された行にも固定高さ・CLIPを適用
    applyLedgerRowStyle_(sheet, row, 1, headerMap);

    // 送信された行のデータを取得
    const rowValues = sheet.getRange(row, 1, 1, totalCols).getValues()[0];
    const getVal = (fieldName) => {
      const idx = headerMap[fieldName];
      return idx !== undefined ? String(rowValues[idx] || '').trim() : '';
    };

    const submission = {
      author: getVal(CONFIG.FORM_FIELDS.AUTHOR),
      department: getVal(CONFIG.FORM_FIELDS.DEPARTMENT),
      skillType: getVal(CONFIG.FORM_FIELDS.SKILL_TYPE),
      skillName: getVal(CONFIG.FORM_FIELDS.SKILL_NAME),
      category: getVal(CONFIG.FORM_FIELDS.CATEGORY),
      purpose: getVal(CONFIG.FORM_FIELDS.PURPOSE),
      applicant:
        getVal('メールアドレス') ||
        getVal('Email Address') ||
        '（未取得）',
      row: row,
    };

    // Google Chat へ通知
    const webhookUrl = getChatWebhookUrl_();
    if (!webhookUrl) {
      console.log(
        'CHAT_WEBHOOK_URL が未設定のため、Google Chat 通知をスキップしました。'
      );
      return;
    }

    const ss = sheet.getParent();
    const sheetUrl = `${ss.getUrl()}#gid=${sheet.getSheetId()}`;
    const payload = buildChatCardPayload_(submission, sheetUrl);
    postToGoogleChat_(webhookUrl, payload);
  } catch (err) {
    console.error('onFormSubmit でエラーが発生しました:', err);
    throw err;
  }
}

/**
 * Google Chat Cards V2 形式の通知ペイロードを組み立てる。
 *
 * @param {Object} submission
 * @param {string} sheetUrl
 * @returns {Object}
 */
function buildChatCardPayload_(submission, sheetUrl) {
  const truncatedPurpose =
    submission.purpose.length > 140
      ? submission.purpose.slice(0, 140) + '…'
      : submission.purpose || '（記載なし）';

  return {
    cardsV2: [
      {
        cardId: `skill-application-${Date.now()}`,
        card: {
          header: {
            title: '新しいGemini公式スキルの申請が届きました',
            subtitle: 'AI推進チームでのレビューをお願いします',
          },
          sections: [
            {
              header: '申請内容',
              widgets: [
                {
                  decoratedText: {
                    topLabel: 'スキルの名称',
                    text: `<b>${escapeHtmlForChat_(submission.skillName || '（名称未入力）')}</b>`,
                  },
                },
                {
                  decoratedText: {
                    topLabel: 'スキルの種類 / カテゴリ',
                    text: `${escapeHtmlForChat_(submission.skillType || '-')} / ${escapeHtmlForChat_(submission.category || '-')}`,
                  },
                },
                {
                  decoratedText: {
                    topLabel: '作成者（所属 / 申請者）',
                    text: escapeHtmlForChat_(
                      submission.author
                        ? `${submission.author}${submission.department ? ' / ' + submission.department : ''}（${submission.applicant}）`
                        : `${submission.department ? submission.department + ' / ' : ''}${submission.applicant}`
                    ),
                  },
                },
                {
                  decoratedText: {
                    topLabel: '用途・解決したい課題',
                    text: escapeHtmlForChat_(truncatedPurpose),
                    wrapText: true,
                  },
                },
              ],
            },
            {
              widgets: [
                {
                  textParagraph: {
                    text: '⚠️ レビュー観点：プロンプト本文・出力イメージ・参照資料URL先に<b>機密情報や個人情報が含まれていないか</b>を確認してください。\n✅ 承認後、<code>00_レビュー待ち</code> のファイルを公開フォルダへ移動し、台帳の公開ステータスを「公開」に変更してください（同一共有ドライブ内移動のためURLは変わりません）。',
                  },
                },
                {
                  buttonList: {
                    buttons: [
                      {
                        text: '公式スキル台帳を開いてレビュー',
                        onClick: {
                          openLink: {
                            url: sheetUrl,
                          },
                        },
                      },
                    ],
                  },
                },
              ],
            },
          ],
        },
      },
    ],
  };
}

/**
 * Google Chat Webhook へ POST 送信する。
 *
 * @param {string} webhookUrl
 * @param {Object} payload
 */
function postToGoogleChat_(webhookUrl, payload) {
  const response = UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const code = response.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error(
      `Google Chat 通知の送信に失敗しました (HTTP ${code}): ${response.getContentText()}`
    );
  }
  console.log('Google Chat への通知を送信しました。');
}

/**
 * Google Chat 通知の疎通テストを実行する。
 */
function sendTestNotification() {
  const webhookUrl = getChatWebhookUrl_();
  if (!webhookUrl) {
    const msg =
      'Google Chat Webhook URL が未設定です。先に「Google Chat Webhook URLを設定」を実行してください。';
    console.warn(msg);
    showAlertIfAvailable_('未設定', msg);
    return;
  }

  const ss = getTargetSpreadsheet_();
  const payload = buildChatCardPayload_(
    {
      author: '山田 太郎',
      department: 'DX推進部',
      skillType: CONFIG.SKILL_TYPES.GEMINI_APP,
      skillName: '【テスト通知】議事録要約スキル',
      category: '議事録・要約',
      purpose: 'これはGoogle Chat連携の疎通確認用テスト通知です。',
      applicant: 'test@example.com',
      row: 2,
    },
    ss.getUrl()
  );

  postToGoogleChat_(webhookUrl, payload);
  showAlertIfAvailable_('送信完了', 'Google Chat にテスト通知を送信しました。');
}

/**
 * Google Chat カード用テキストの簡易HTMLエスケープ。
 *
 * @param {string} text
 * @returns {string}
 */
function escapeHtmlForChat_(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

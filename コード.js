/**
 * 発注・支払管理 Webアプリ バックエンド (Google Apps Script)
 * - スプレッドシートへのデータ保存・取得・ワンクリックステータス切替
 * - スマホ等からURLを直接開いた際のWebアプリ画面（index.html）配信
 */

// スプレッドシート定義（初期データはシート作成済みのためコード内には保持しない）
const CONFIG = {
  SPREADSHEET_ID: '1FkrfLQze8q10woYryjC4BN7aNPupwvtTTg42XhIY6ug',
  SHEET_NAME: '発注・支払一覧',
  HEADERS: [
    'No',
    '発注先',
    '発注内容',
    '発注金額',
    '発注日',
    '納品日',
    '支払日',
    '請求書受取',
    '経理共有',
    '顧客請求書発行',
    '備考',
  ],
};

/**
 * ① GETリクエストハンドラー
 * - パラメータに action がある場合は JSON API として応答（ローカル index.html 等からの通信用）
 * - パラメータがない場合は index.html をWebページとして表示（スマホ等からのURLアクセス用）
 */
function doGet(e) {
  try {
    const hasAction = e && e.parameter && e.parameter.action;
    if (!hasAction) {
      return HtmlService.createHtmlOutputFromFile('index')
        .setTitle('発注・支払管理')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    const action = e.parameter.action;
    let payload = {};
    if (e.parameter.payload) {
      try {
        payload = JSON.parse(e.parameter.payload);
      } catch (err) {
        payload = {};
      }
    } else {
      payload = { ...e.parameter };
    }

    const result = handleApiAction_(action, payload);
    return ContentService.createTextOutput(JSON.stringify({ success: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.message || String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * ② POSTリクエストハンドラー（データの追加・編集・ステータス更新・削除）
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('リクエストボディが空です');
    }
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'get';
    const payload = body.payload || body;
    const result = handleApiAction_(action, payload);

    return ContentService.createTextOutput(JSON.stringify({ success: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.message || String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * ③ HtmlService（スマホURL表示時）の google.script.run から直接呼び出す用のラッパー関数
 */
function callGasApi(action, payload) {
  const result = handleApiAction_(action, payload || {});
  return { success: true, data: result };
}

/**
 * APIアクション共通ディスパッチャー（パスワード認証付き）
 */
function handleApiAction_(action, payload) {
  payload = payload || {};
  if (action === 'ping') {
    return { status: 'ok', message: '発注・支払管理APIに接続できました。' };
  }

  // スクリプトプロパティに保存されたパスワードと照合
  const expectedPassword = PropertiesService.getScriptProperties().getProperty('APP_PASSWORD');
  if (expectedPassword) {
    const provided = String(payload.password || '');
    if (provided !== expectedPassword) {
      throw new Error('AUTH_ERROR: パスワードが正しくありません');
    }
  }

  if (action === 'get') {
    return getOrdersData_();
  }

  // AIによる発注情報解析（スプレッドシート更新は伴わないためロック不要）
  if (action === 'parseOrderWithAi') {
    return parseOrderWithAi_(payload);
  }

  // 更新系処理は排他ロックを取得して競合を防止
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    if (action === 'toggleStatus') {
      return toggleOrderStatus_(payload);
    } else if (action === 'save' || action === 'upsert') {
      return saveOrderItem_(payload.item || payload);
    } else if (action === 'delete') {
      return deleteOrderItem_(payload.no);
    } else {
      throw new Error('未定義のアクションです: ' + action);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * シートを取得し、まだ初期化されていなければヘッダーと初期データ7件を投入する
 */
function getOrInitOrderSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    const firstSheet = ss.getSheets()[0];
    if (firstSheet && firstSheet.getLastRow() <= 1) {
      firstSheet.setName(CONFIG.SHEET_NAME);
      sheet = firstSheet;
    } else {
      sheet = ss.insertSheet(CONFIG.SHEET_NAME, 0);
    }
  }

  // 1行目がまだ空なら、ヘッダーのみ投入する
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CONFIG.HEADERS.length)
      .setValues([CONFIG.HEADERS])
      .setFontWeight('bold')
      .setBackground('#e8f5e9')
      .setHorizontalAlignment('center');

    sheet.setFrozenRows(1);
  }

  return { ss, sheet };
}

/**
 * シート全体の罫線や表示形式を整える
 */
function formatSheetStyle_(sheet, lastRow) {
  if (lastRow < 2) return;
  const numRows = lastRow - 1;

  // 罫線
  sheet.getRange(1, 1, lastRow, CONFIG.HEADERS.length)
    .setBorder(true, true, true, true, true, true, '#d1d5db', SpreadsheetApp.BorderStyle.SOLID);

  // 列ごとの配置・書式
  sheet.getRange(2, 1, numRows, 1).setHorizontalAlignment('right'); // No
  sheet.getRange(2, 4, numRows, 1).setNumberFormat('#,##0').setHorizontalAlignment('right'); // 発注金額
  sheet.getRange(2, 5, numRows, 2).setNumberFormat('yyyy/mm/dd').setHorizontalAlignment('center'); // 発注日・納品日
  sheet.getRange(2, 7, numRows, 4).setHorizontalAlignment('center'); // 支払日・ステータス3列
}

/**
 * 全発注データを取得してJSONオブジェクトとして返す
 */
function getOrdersData_() {
  const { ss, sheet } = getOrInitOrderSheet_();
  const lastRow = sheet.getLastRow();
  const items = [];

  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, CONFIG.HEADERS.length).getValues();
    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      if (r[0] === '' && r[1] === '' && r[2] === '') continue;

      items.push({
        no: Number(r[0]) || (i + 1),
        supplier: String(r[1] || ''),
        content: String(r[2] || ''),
        amount: r[3] !== '' && r[3] !== null ? Number(String(r[3]).replace(/[^0-9.-]/g, '')) : '',
        orderDate: formatDateCell_(r[4]),
        deliveryDate: formatDateCell_(r[5]),
        paymentDate: String(r[6] || ''),
        invoiceReceived: String(r[7] || ''),
        sharedAccounting: String(r[8] || ''),
        clientInvoiced: String(r[9] || ''),
        note: String(r[10] || ''),
      });
    }
  }

  return {
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'),
    spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${CONFIG.SPREADSHEET_ID}/edit`,
    items: items,
  };
}

/**
 * ステータス列（請求書受取・経理共有・顧客請求書発行）をワンクリックで更新する
 */
function toggleOrderStatus_(payload) {
  const targetNo = Number(payload.no);
  const field = String(payload.field || '');
  const nextVal = String(payload.value !== undefined ? payload.value : '');

  const fieldToCol = {
    invoiceReceived: 8,  // H列: 請求書受取
    sharedAccounting: 9, // I列: 経理共有
    clientInvoiced: 10,  // J列: 顧客請求書発行
  };

  const colIndex = fieldToCol[field];
  if (!colIndex) {
    throw new Error('不正なステータス項目です: ' + field);
  }

  const { sheet } = getOrInitOrderSheet_();
  const rowIndex = findRowByNo_(sheet, targetNo);
  if (!rowIndex) {
    throw new Error(`No.${targetNo} のデータが見つかりません`);
  }

  sheet.getRange(rowIndex, colIndex).setValue(nextVal).setHorizontalAlignment('center');
  return getOrdersData_();
}

/**
 * 新規発注データの追加、または既存データの編集保存を行う
 */
function saveOrderItem_(item) {
  const { sheet } = getOrInitOrderSheet_();
  const lastRow = sheet.getLastRow();

  let targetNo = item.no ? Number(item.no) : null;
  let targetRow = targetNo ? findRowByNo_(sheet, targetNo) : null;

  // 新規追加の場合は最大No + 1を採番
  if (!targetRow) {
    let maxNo = 0;
    if (lastRow >= 2) {
      const nos = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < nos.length; i++) {
        const n = Number(nos[i][0]);
        if (n > maxNo) maxNo = n;
      }
    }
    targetNo = maxNo + 1;
    targetRow = lastRow + 1;
  }

  const amountVal = item.amount !== '' && item.amount !== null && item.amount !== undefined
    ? Number(String(item.amount).replace(/[^0-9.-]/g, ''))
    : '';

  const rowValues = [
    targetNo,
    String(item.supplier || '').trim(),
    String(item.content || '').trim(),
    amountVal,
    String(item.orderDate || '').trim().replace(/-/g, '/'),
    String(item.deliveryDate || '').trim().replace(/-/g, '/'),
    String(item.paymentDate || '').trim(),
    String(item.invoiceReceived !== undefined ? item.invoiceReceived : '×'),
    String(item.sharedAccounting !== undefined ? item.sharedAccounting : '×'),
    String(item.clientInvoiced !== undefined ? item.clientInvoiced : '-'),
    String(item.note || '').trim(),
  ];

  sheet.getRange(targetRow, 1, 1, CONFIG.HEADERS.length).setValues([rowValues]);
  formatSheetStyle_(sheet, sheet.getLastRow());

  return getOrdersData_();
}

/**
 * 指定された No の行を削除する
 */
function deleteOrderItem_(no) {
  const targetNo = Number(no);
  const { sheet } = getOrInitOrderSheet_();
  const rowIndex = findRowByNo_(sheet, targetNo);
  if (!rowIndex) {
    throw new Error(`No.${targetNo} のデータが見つかりません`);
  }

  sheet.deleteRow(rowIndex);
  return getOrdersData_();
}

/**
 * A列（No）から対象行番号（2以上）を検索する
 */
function findRowByNo_(sheet, targetNo) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const nos = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < nos.length; i++) {
    if (Number(nos[i][0]) === targetNo) {
      return i + 2;
    }
  }
  return null;
}

/**
 * 初回セットアップ用（GASエディタから1回だけ実行してください）
 * スプレッドシートへのアクセス承認と、初期データ7件の投入を行います。
 */
function setupInitialSheet() {
  getOrInitOrderSheet_();
  Logger.log('初期シートと7件のデータの準備が完了しました。');
}

/**
 * 外部通信（Gemini API等）の初回権限承認用テスト関数（GASエディタから1回だけ実行してください）
 */
function testExternalAuth() {
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });
  Logger.log('外部通信の承認が完了しました。ステータス: ' + res.getResponseCode());
}

/**
 * 日付セルを "yyyy/MM/dd" 形式の文字列に整形する
 */
function formatDateCell_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy/MM/dd');
  }
  return String(val).trim().replace(/-/g, '/');
}

/**
 * Gemini API を使って PDF・画像・自然言語テキストから発注情報を抽出（または修正）する
 */
function parseOrderWithAi_(payload) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('CONFIG_ERROR: GASのスクリプトプロパティに GEMINI_API_KEY が設定されていません。');
  }

  const text = String(payload.text || '').trim();
  const rawFileData = String(payload.fileData || '').trim();
  const mimeType = String(payload.mimeType || '').trim();
  const currentDraft = payload.currentDraft || null;
  const existingSuppliers = Array.isArray(payload.existingSuppliers) ? payload.existingSuppliers.slice(0, 50) : [];

  if (!text && !rawFileData) {
    throw new Error('入力テキストまたはファイル（PDF・画像）を指定してください。');
  }

  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const systemLines = [
    'あなたは発注・支払管理アプリのデータ入力アシスタントです。',
    '提供されたPDF・画像・テキストから発注情報を読み取り、指定されたJSON形式で出力してください。',
    `今日の日付は ${todayStr}（日本時間）です。「今日」「昨日」「明日」「来月末」などの相対表現はこの日付を基準に解釈してください。`,
    'ルール:',
    '- 不明な項目や読み取れない項目は推測で埋めず、空文字 "" にしてください。',
    '- amount（発注金額）はカンマや円マークを除いた半角数字のみの文字列にしてください（例: "33000"）。',
    '- orderDate（発注日）と deliveryDate（納品日）は必ず "YYYY-MM-DD" 形式にしてください。',
    '- paymentDate（支払日）は「12月末」「1月末」「2026/12/31」など、そのまま表記しやすい形式にしてください。',
    '- aiComment には、読み取ったポイントや「確認してほしい箇所（例：金額が税抜か税込かなど）」を日本語で1〜2文で簡潔に記載してください。',
  ];

  if (existingSuppliers.length > 0) {
    systemLines.push(`- 既存の発注先候補: [${existingSuppliers.join(', ')}]（同一と思われる発注先があれば表記をこれらに揃えてください）`);
  }

  const parts = [{ text: systemLines.join('\n') }];

  // 既存の下書きに対する修正指示がある場合
  if (currentDraft) {
    parts.push({
      text: '現在の抽出データ（下書き）は以下の通りです。ユーザーの指示に従って必要な項目を更新し、最新の全項目をJSONで返してください:\n' +
        JSON.stringify(currentDraft, null, 2),
    });
  }

  // 添付ファイル（PDF・画像）がある場合
  if (rawFileData && mimeType) {
    const base64Body = rawFileData.includes(',') ? rawFileData.split(',')[1] : rawFileData;
    parts.push({
      inlineData: {
        mimeType: mimeType,
        data: base64Body,
      },
    });
  }

  // ユーザーの入力テキスト／修正指示がある場合
  if (text) {
    parts.push({
      text: (currentDraft ? 'ユーザーからの修正指示:\n' : 'ユーザーからの入力情報・補足:\n') + text,
    });
  }

  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${encodeURIComponent(apiKey)}`;
  const requestBody = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json',
      responseSchema: {
        type: 'OBJECT',
        properties: {
          supplier: { type: 'STRING', description: '発注先名' },
          content: { type: 'STRING', description: '発注内容' },
          amount: { type: 'STRING', description: '発注金額（半角数字のみ、不明時は空文字）' },
          orderDate: { type: 'STRING', description: '発注日（YYYY-MM-DD、不明時は空文字）' },
          deliveryDate: { type: 'STRING', description: '納品日（YYYY-MM-DD、不明時は空文字）' },
          paymentDate: { type: 'STRING', description: '支払日（例: 12月末、不明時は空文字）' },
          note: { type: 'STRING', description: '備考・メモ' },
          aiComment: { type: 'STRING', description: 'ユーザーへの補足コメント' },
        },
        required: ['supplier', 'content', 'amount', 'orderDate', 'deliveryDate', 'paymentDate', 'note', 'aiComment'],
      },
    },
  };

  const response = UrlFetchApp.fetch(endpoint, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true,
  });

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (statusCode < 200 || statusCode >= 300) {
    let errMsg = `Gemini APIエラー (HTTP ${statusCode})`;
    try {
      const errJson = JSON.parse(responseText);
      if (errJson.error && errJson.error.message) {
        errMsg += `: ${errJson.error.message}`;
      }
    } catch (e) {
      // ignore parse error
    }
    throw new Error(errMsg);
  }

  const resJson = JSON.parse(responseText);
  const candidateText =
    resJson.candidates &&
    resJson.candidates[0] &&
    resJson.candidates[0].content &&
    resJson.candidates[0].content.parts &&
    resJson.candidates[0].content.parts[0] &&
    resJson.candidates[0].content.parts[0].text;

  if (!candidateText) {
    throw new Error('AIから有効な応答を取得できませんでした。別の表現やファイルでお試しください。');
  }

  try {
    return JSON.parse(candidateText);
  } catch (e) {
    throw new Error('AIの応答データの解析に失敗しました: ' + candidateText);
  }
}

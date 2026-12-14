/**
 * ============================================================================
 * 【0-A_共通_キャッシュ・汎用】
 * ・同一実行内のスプレッドシートOpen＆データ読込オンメモリキャッシュ
 * ・通信エラー時の自動リトライ（safeExecute / safeOpenById / safeOpenByUrl）
 * ・アラートリスト／アーカイブ初期化・安全な行追記ヘルパー
 * ・Slack通知用ヘルパー関数（Block Kit対応・@dspart @dsshift メンション）
 * ・日付・時間・ヘッダー列検索の汎用ユーティリティ
 * ============================================================================
 */

function getAlertkunRuntimeCache_() {
  if (!globalThis._ALERTKUN_RUNTIME_CACHE_) {
    globalThis._ALERTKUN_RUNTIME_CACHE_ = {
      ssById: new Map(),
      displayValues: new Map(),
      rawValues: new Map(),
      locMasterBySsId: new Map(),
      twoDocByKey: new Map()
    };
  }
  return globalThis._ALERTKUN_RUNTIME_CACHE_;
}

function clearCheckerRuntimeCache() {
  const cache = getAlertkunRuntimeCache_();
  cache.ssById.clear();
  cache.displayValues.clear();
  cache.rawValues.clear();
  cache.locMasterBySsId.clear();
  cache.twoDocByKey.clear();
}

function getCachedSs(id) {
  const cache = getAlertkunRuntimeCache_();
  if (cache.ssById.has(id)) {
    return cache.ssById.get(id);
  }
  const ss = safeOpenById(id);
  cache.ssById.set(id, ss);
  return ss;
}

function getCachedDisplayValues(sheet) {
  if (!sheet) return [];
  const cache = getAlertkunRuntimeCache_();
  const key = `${sheet.getParent().getId()}_${sheet.getSheetId()}`;
  if (cache.displayValues.has(key)) {
    return cache.displayValues.get(key);
  }
  const data = safeExecute(() => sheet.getDataRange().getDisplayValues(), 3, `表示値取得(${sheet.getName()})`);
  cache.displayValues.set(key, data);
  return data;
}

function getCachedValues(sheet) {
  if (!sheet) return [];
  const cache = getAlertkunRuntimeCache_();
  const key = `${sheet.getParent().getId()}_${sheet.getSheetId()}`;
  if (cache.rawValues.has(key)) {
    return cache.rawValues.get(key);
  }
  const data = safeExecute(() => sheet.getDataRange().getValues(), 3, `値取得(${sheet.getName()})`);
  cache.rawValues.set(key, data);
  return data;
}

function safeOpenById(id) {
  return safeExecute(() => SpreadsheetApp.openById(id), 3, `IDからのシート取得(${id})`);
}

function safeOpenByUrl(url) {
  return safeExecute(() => SpreadsheetApp.openByUrl(url), 3, `URLの取得(${url})`);
}

function safeExecute(action, maxRetry = 3, actionName = "スプレッドシート操作") {
  for (let i = 0; i < maxRetry; i++) {
    try {
      return action();
    } catch (e) {
      if (i === maxRetry - 1) {
        Logger.log(`[致命的エラー] ${actionName}に${maxRetry}回失敗しました: ${e.message}`);
        throw e;
      }
      Logger.log(`[通信エラー] ${actionName}に失敗。${i + 1}回目のリトライを行います...`);
      Utilities.sleep(2000 + (i * 2000));
    }
  }
}

function setupSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  let isNew = false;
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.setFrozenRows(1);
    isNew = true;
  }
  const currentFirstHeader = String(sheet.getRange(1, 1).getValue() || "").trim();
  if (isNew || currentFirstHeader !== headers[0]) {
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight("bold")
      .setHorizontalAlignment("left");
  }
  return sheet;
}

function appendAlertRowsSafe(alertSheet, headersLength, rowsValues, rowsBackgrounds, richTextsCol10 = null) {
  if (!rowsValues || rowsValues.length === 0) return;
  const startRow = alertSheet.getLastRow() + 1;
  const requiredRows = startRow + rowsValues.length - 1;
  if (alertSheet.getMaxRows() < requiredRows) {
    alertSheet.insertRowsAfter(alertSheet.getMaxRows(), requiredRows - alertSheet.getMaxRows());
  }

  alertSheet.getRange(startRow, 1, rowsValues.length, headersLength)
    .setValues(rowsValues)
    .setBackgrounds(rowsBackgrounds)
    .setHorizontalAlignment("left");
  alertSheet.getRange(startRow, 1, rowsValues.length, 1).insertCheckboxes();

  if (richTextsCol10 && richTextsCol10.length === rowsValues.length) {
    alertSheet.getRange(startRow, 10, richTextsCol10.length, 1).setRichTextValues(richTextsCol10);
  }
}

/**
 * マスター監査から呼び出されるSlack送信関数 (Block Kit対応)
 * @param {number} totalErrorsCount - 未対応エラーの合計件数
 * @param {object} breakdown - エラー項目の内訳オブジェクト
 * @param {string} sheetUrl - アラートリストシートのURL
 * @param {string[]} [failedPhases=[]] - 実行エラーでスキップされたフェーズ一覧
 */
function sendSlackAlert(totalErrorsCount, breakdown, sheetUrl, failedPhases = []) {
  const webhookUrl = PropertiesService.getScriptProperties().getProperty('SLACK_WEBHOOK_URL');
  if (!webhookUrl) {
    Logger.log("❌ SLACK_WEBHOOK_URL がスクリプトプロパティに設定されていません。");
    return false;
  }

  // 1. エラー内訳のテキストを生成
  let breakdownText = "";
  for (const [errName, count] of Object.entries(breakdown || {})) {
    breakdownText += `• *${errName}*: ${count}件\n`;
  }
  if (!breakdownText) {
    breakdownText = "なし（0件）\n";
  }

  // 2. 「設定」シートから現在の除外状況を読み取る
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss ? ss.getSheetByName("設定") : null;

  let holidaySetting = "なし";
  let specificClinics = "なし";

  if (settingsSheet) {
    const sData = settingsSheet.getDataRange().getValues();
    const clinicsArr = [];

    for (let r = 0; r < sData.length; r++) {
      const keyStr = String(sData[r][0]).trim();

      if (keyStr === "年末年始") {
        const isSkip = String(sData[r][3]).trim() === "検知なし";
        if (isSkip) {
          holidaySetting = "年末年始募集 (除外適用中)";
        }
      } else if (keyStr === "特定拠点") {
        for (let c = 1; c < sData[r].length; c++) {
          const cName = String(sData[r][c]).trim();
          if (cName) clinicsArr.push(cName);
        }
      }
    }
    if (clinicsArr.length > 0) {
      specificClinics = clinicsArr.join(", ");
    }
  }

  const blocks = [
    {
      "type": "header",
      "text": {
        "type": "plain_text",
        "text": "🚨アラートくん参上",
        "emoji": true
      }
    },
    {
      "type": "section",
      "text": {
        "type": "mrkdwn",
        "text": `@dspart @dsshift\nDaily checkが完了しました。\n現在、*${totalErrorsCount}件* の未対応エラーがアラートリストに残っています。\n以下の内訳を確認し、スプレッドシートで対応をお願いします。`
      }
    },
    {
      "type": "section",
      "text": {
        "type": "mrkdwn",
        "text": `*【エラー内訳】*\n${breakdownText}`
      }
    }
  ];

  // 万が一途中でコケたPhaseがあれば警告ブロックを差し込む（サイレント障害防止）
  if (failedPhases && failedPhases.length > 0) {
    blocks.push({
      "type": "section",
      "text": {
        "type": "mrkdwn",
        "text": `⚠️ *【システム警告：一部フェーズがエラーでスキップされました】*\n${failedPhases.map(p => `• \`${p}\``).join("\n")}\nApps Scriptの実行ログを確認してください。`
      }
    });
  }

  blocks.push(
    {
      "type": "actions",
      "elements": [
        {
          "type": "button",
          "text": {
            "type": "plain_text",
            "text": "📊 アラートリストを開く",
            "emoji": true
          },
          "value": "open_sheet",
          "url": sheetUrl,
          "style": "primary"
        }
      ]
    },
    {
      "type": "divider"
    },
    {
      "type": "section",
      "text": {
        "type": "mrkdwn",
        "text": "💡 *【担当者へのお願い】*\nアラートリストを確認し、*不要なもの・対応が完了したものには左端のチェックを入れて転記（アーカイブ）* してください。\n\n*＜募集シフト未掲載の除外拠点（現在の設定）＞*\n・除外設定： " + holidaySetting + "\n・特定拠点： " + specificClinics
      }
    }
  );

  // 3. Slack Block Kit ペイロード構築
  const payload = {
    "text": `@dspart @dsshift 🚨 シフトチェッカー: 現在 ${totalErrorsCount}件 の未対応エラーがあります`,
    "blocks": blocks
  };

  const options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload)
  };

  // 4. Webhook経由で送信
  try {
    UrlFetchApp.fetch(webhookUrl, options);
    Logger.log("✅ Slack通知の送信に成功しました。");
    return true;
  } catch (e) {
    Logger.log("❌ Slack送信エラー: " + e.message);
    return false;
  }
}

function toYYYYMMDD(d) {
  return `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}`;
}

function getColumnIndices(headers, targetNames) {
  const indices = {};
  const cleanHeaders = headers.map(h => String(h).replace(/\r?\n/g, '').trim());
  targetNames.forEach(name => {
    indices[name] = cleanHeaders.findIndex(h => h.includes(name));
  });
  return indices;
}

function parseTimeToMinutes(timeInput) {
  if (!timeInput) return NaN;
  const parts = String(timeInput).trim().split(':');
  return parts.length >= 2 ? parseInt(parts[0], 10) * 60 + parseInt(parts[1], 10) : NaN;
}

function formatMinutesToHHMM(mins) {
  if (isNaN(mins) || mins < 0) return "不明";
  return `${String(Math.floor(mins / 60)).padStart(2, '0')}:${String(mins % 60).padStart(2, '0')}`;
}

function parseDateToSafeDateObj(dateInput) {
  if (!dateInput) return null;
  if (dateInput instanceof Date) {
    return new Date(dateInput.getFullYear(), dateInput.getMonth(), dateInput.getDate());
  }
  const cleanStr = String(dateInput)
    .replace(/\s*[（(].*?[）)]/, '')
    .replace(/[年月]/g, '/')
    .replace(/日/g, '')
    .replace(/-/g, '/')
    .trim();
  const parts = cleanStr.split('/');
  return parts.length === 3
    ? new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10))
    : null;
}
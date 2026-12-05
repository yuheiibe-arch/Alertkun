/**
 * ============================================================================
 * 【Phase5-A_キャンセル監査_基盤・正規化】
 * ・エントリーポイント runShiftCheckerPhase5_Cancel（master.gs から呼び出し）
 * ・時間帯3区分（午前09-13 / 午後15-18 / 夜間17-21 ※17-18被り時間）の変換
 * ・拠点名正規化キー・異体字正規化・日時比較の共通ヘルパー
 * ============================================================================
 */

var CANCEL_AUDIT_CONFIG = {
  SHEET_NAME: 'シフトキャンセル履歴',
  HEADERS: ['管理番号', 'キャンセル承認日時', '医師名', 'キャンセル対象日', '拠点名', '診療科', '時間帯', 'メールID'],
  GMAIL_QUERY: 'subject:("シフトキャンセル" OR "キャンセル承認" OR "キャンセル申請" OR "勤務キャンセル") newer_than:30d',
  MAX_THREADS: 50,
  OBO_SHEET_GID: 1721740056,
  OBO_SHEET_NAME: '応募シフト',
  SYSTEM_LAG_SHEET: 'SystemData_CancelLag'
};

function runShiftCheckerPhase5_Cancel() {
  const startTime = Date.now();
  Logger.log("=== Phase 5: シフトキャンセル未削除監査 実行開始 ===");

  const ACTIVE_SS = SpreadsheetApp.getActiveSpreadsheet();
  const isDryRun = (typeof ACTIVE_SS.getSheets !== 'function');

  const PASTE_MASTER_ID = '1cbeXWojsxNMhQUo1c6VflF5hLUJUyfuOXCFbGP5jJEA';
  const SHIFT_MASTER_ID = '1LFVmqwJU-WQbNOuSai8k72bSK790Eq_lBZeNKmYu8co';
  const LOC_MASTER_ID   = '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs';

  let pasteSs, shiftSs, locSs;
  try {
    pasteSs = getCachedSs(PASTE_MASTER_ID);
    shiftSs = getCachedSs(SHIFT_MASTER_ID);
    locSs   = getCachedSs(LOC_MASTER_ID);
  } catch (e) {
    Logger.log("❌ マスタ読み込みエラー: " + e.message);
    return;
  }

  const EXCLUDED_NON_CLINICS = ['院外勤務（小児科）', '嘱託医業務', '医師会業務', '【関東】バックアップシフト', '有給', '有休', '欠勤'];
  const normalizeClinic = (typeof buildPhase4ClinicIdentifier_ === 'function')
    ? buildPhase4ClinicIdentifier_(locSs, EXCLUDED_NON_CLINICS).strictNormalize
    : getCheckerLocationMaster(locSs).normalize;

  // 1. Gmailから新規キャンセル承認メールを取得し『シフトキャンセル履歴』へ蓄積 [Phase5-B]
  if (!isDryRun) {
    try {
      syncShiftCancelEmailsToSheet_(ACTIVE_SS, normalizeClinic);
    } catch (e) {
      Logger.log("⚠️ Gmailからのキャンセル履歴同期をスキップしました: " + e.message);
    }
  }

  // 2. 『シフトキャンセル履歴』シートの読み込み
  const cancelSheet = setupSheet(ACTIVE_SS, CANCEL_AUDIT_CONFIG.SHEET_NAME, CANCEL_AUDIT_CONFIG.HEADERS);
  const cRawValues = getCachedValues(cancelSheet);
  const cDispValues = getCachedDisplayValues(cancelSheet);
  if (cDispValues.length < 2) {
    Logger.log("ℹ️ シフトキャンセル履歴データがありません。");
    return;
  }

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const scanStartDate = new Date(today.getTime());
  scanStartDate.setDate(scanStartDate.getDate() - 30);
  const thresholdDate = new Date(today.getFullYear(), today.getMonth() + 2, 1);
  const ALERT_HEADERS = ["転記", "項目", "勤務日", "拠点名", "診療科", "医師名", "雇用区分", "勤務時間", "エラー箇所", "対応指示", "メモ", "ユニークキー"];

  // 3. アーカイブ互換判定 ＆ タイムラグ状態管理の初期化 [Phase5-C]
  const state = initPhase5ArchiveAndLagState_(ACTIVE_SS, ALERT_HEADERS, toYYYYMMDD(today));

  // 4. 実働シフト（貼付用・確定）と『応募シフト』(再応募履歴) のインデックス構築 [Phase5-B / 5-C]
  const activeShiftsByDateDocClinic = buildPhase5ActiveShiftsIndex_(pasteSs, shiftSs, scanStartDate, thresholdDate, normalizeClinic);
  const applicationsByDateDocClinic = loadOboApplicationsIndexForCancel_(shiftSs, scanStartDate, normalizeClinic);

  // 5. キャンセル履歴と実働シフト・再応募履歴の突合評価 [Phase5-C]
  evaluatePhase5CancelAudits_({
    activeSs: ACTIVE_SS,
    cancelSheetId: cancelSheet.getSheetId(),
    cRawValues,
    cDispValues,
    today,
    scanStartDate,
    normalizeClinic,
    activeShiftsByDateDocClinic,
    applicationsByDateDocClinic,
    addCancelError: state.addCancelError
  });

  // 6. タイムラグ記録保存 ＆ 勤務日順ソート出力 [Phase5-C]
  finalizePhase5Output_(state, ALERT_HEADERS.length, isDryRun, startTime);
}

/**
 * 時間帯の3区分（午前 / 午後 / 夜間）変換ロジック
 * ・09:00-13:00 ＝ 午前 (AM)
 * ・15:00-18:00 ＝ 午後 (PM)
 * ・17:00-21:00 ＝ 夜間 (NT)
 * ・17:00-18:00 ＝ 被り時間（15:00-18:00は午後のみ、17:00-20:00や17:55-21:00は夜間のみ）
 */
function extractCancelAuditBands_(startMin, endMin) {
  if (isNaN(startMin) || isNaN(endMin)) return [];
  let s = startMin;
  let e = endMin;
  if (e <= s) e += 24 * 60;

  const bands = new Set();
  if (Math.max(s, 9 * 60) < Math.min(e, 13 * 60)) bands.add('AM');

  const hitsPmCore = Math.max(s, 14 * 60) < Math.min(e, 17 * 60);
  const hitsNtCore = Math.max(s, 18 * 60) < Math.min(e, 22 * 60);
  const hitsOverlapOnly = !hitsPmCore && !hitsNtCore && (Math.max(s, 17 * 60) < Math.min(e, 18 * 60));

  if (hitsPmCore) bands.add('PM');
  if (hitsNtCore) bands.add('NT');
  if (hitsOverlapOnly) {
    bands.add('PM');
    bands.add('NT');
  }
  return Array.from(bands);
}

function parseCancelTimeRange_(timeStr) {
  const m = String(timeStr || "").normalize("NFKC").match(/(\d{1,2}):(\d{2})\s*[\-〜～~]\s*(\d{1,2}):(\d{2})/);
  if (!m) return null;
  const sH = Number(m[1]), sM = Number(m[2]), eH = Number(m[3]), eM = Number(m[4]);
  return {
    startMin: sH * 60 + sM,
    endMin: eH * 60 + eM,
    normLabel: `${String(sH).padStart(2, '0')}:${String(sM).padStart(2, '0')}-${String(eH).padStart(2, '0')}:${String(eM).padStart(2, '0')}`
  };
}

function parseDateTimeInfoForCancel_(rawVal, dispStr) {
  const s = String(dispStr || "").trim();
  const hasTimeInText = /\d{1,2}:\d{2}/.test(s);

  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    const dateOnlyMs = new Date(rawVal.getFullYear(), rawVal.getMonth(), rawVal.getDate()).getTime();
    const hasNonZeroTime = rawVal.getHours() !== 0 || rawVal.getMinutes() !== 0 || rawVal.getSeconds() !== 0;
    return { dateOnlyMs, fullMs: rawVal.getTime(), hasTime: hasTimeInText || hasNonZeroTime };
  }

  if (!s) return null;
  const dm = s.normalize("NFKC").match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})[^\d]*(?:(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (!dm) return null;

  const y = Number(dm[1]), mo = Number(dm[2]) - 1, d = Number(dm[3]);
  const dateOnlyMs = new Date(y, mo, d).getTime();
  if (dm[4] !== undefined && dm[5] !== undefined) {
    return { dateOnlyMs, fullMs: new Date(y, mo, d, Number(dm[4]), Number(dm[5]), Number(dm[6] || 0)).getTime(), hasTime: true };
  }
  return { dateOnlyMs, fullMs: dateOnlyMs, hasTime: false };
}

function isAppliedOnOrAfterCancel_(applyInfo, cancelInfo) {
  if (!applyInfo) return false;
  if (!cancelInfo) return true;
  if (applyInfo.hasTime && cancelInfo.hasTime) return applyInfo.fullMs >= cancelInfo.fullMs;
  return applyInfo.dateOnlyMs >= cancelInfo.dateOnlyMs;
}

function toCanonicalClinicKeyForCancel_(rawName, normalizeClinic) {
  const raw = String(rawName || "").trim();
  if (!raw) return "";
  const norm = normalizeClinic ? String(normalizeClinic(raw) || raw) : raw;
  return norm
    .normalize("NFKC")
    .replace(/キャップスクリニック|CAPSクリニック|CAPS|クリニック/gi, "")
    .replace(/[【】\(（][^【】\(（\)）]*(?:小児科|内科)[^【】\(（\)）]*[\)）]/g, "")
    .replace(/一般内科|小児科|内科/g, "")
    .replace(/[\s\u3000【】]+/g, "")
    .replace(/[ヶｹ]/g, "ケ")
    .replace(/緑が丘/g, "緑ケ丘")
    .trim();
}

function normalizeDoctorKeyForCancel_(name) {
  return String(name || '')
    .normalize('NFKC')
    .replace(/[\(（\[【].*$/g, '')
    .replace(/[:：].*$/, '')
    .replace(/[\)）\]】★⚠️📩・]/g, '')
    .replace(/先生$|様$/g, '')
    .replace(/[\s\u3000]+/g, '')
    .replace(/[﨑嵜]/g, '崎').replace(/髙/g, '高').replace(/[瀧泷]/g, '滝')
    .replace(/[邊邉]/g, '辺').replace(/[齋齊斉]/g, '斎').replace(/澤/g, '沢')
    .replace(/廣/g, '広').replace(/國/g, '国').replace(/[嶋嶌]/g, '島')
    .replace(/[栁柳]/g, '柳').replace(/[濵濱]/g, '浜').replace(/櫻/g, '桜')
    .replace(/眞/g, '真').replace(/惠/g, '恵').replace(/[壽寿]/g, '寿')
    .replace(/[靜静]/g, '静').replace(/[榮栄]/g, '栄').replace(/[彌弥]/g, '弥')
    .trim();
}
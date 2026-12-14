/**
 * ==========================================
 * シフトチェッカー Phase 1: 休館日・Wブッキング・15-18⇒18-21他拠点連続 検知
 * ★UPDATE: 募集シフト・開院前シフトを除外
 * ★UPDATE: 変則営業日（irregular）を休館日と誤検知しないよう修正 ＆ 全拠点休館に対応
 * ★UPDATE: 同一医師の「15:00-18:00勤務後に連続して18:00-21:00で他拠点勤務」および「時間重複」検知を追加
 * ★UPDATE: マスタ読み込み失敗時に throw して master.gs へ異常を伝播
 * ==========================================
 */
function runShiftCheckerPhase1() {
  Logger.log("=== Phase 1: シフトチェッカー 実行開始 ===");

  const ACTIVE_SS = SpreadsheetApp.getActiveSpreadsheet();
  const PASTE_MASTER_ID = '1cbeXWojsxNMhQUo1c6VflF5hLUJUyfuOXCFbGP5jJEA';
  const SHIFT_MASTER_ID = '1LFVmqwJU-WQbNOuSai8k72bSK790Eq_lBZeNKmYu8co';
  const LOC_MASTER_ID = '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs';
  const TWO_DOC_SS_ID = '1Ky5fXKvEWFodUwcu-HnHKiOBn6zdb090j79OjI6KNtk';

  let pasteSs, shiftSs, locSs;
  try {
    pasteSs = getCachedSs(PASTE_MASTER_ID);
    shiftSs = getCachedSs(SHIFT_MASTER_ID);
    locSs = getCachedSs(LOC_MASTER_ID);
  } catch (e) {
    throw new Error("スプレッドシート読み込みエラー: " + e.message);
  }

  const jpDays = ["日", "月", "火", "水", "木", "金", "土"];
  const errorValues = [], errorBackgrounds = [];
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const scanStartDate = new Date(today.getTime());
  scanStartDate.setDate(scanStartDate.getDate() - 30);

  const currentMonthStart = new Date(today.getFullYear(), today.getMonth(), 1);
  const thresholdDate = new Date(today.getFullYear(), today.getMonth() + 2, 1);

  const EXCLUDED_CLINICS = ['院外勤務（小児科）', '嘱託医業務', '医師会業務', '【関東】バックアップシフト', '有給', '有休', '欠勤'];
  const EXCLUDED_DOCTORS = ['⚠ 休館※医師勤務なし', '⚠休館※医師勤務なし', '休館※医師勤務なし'];

  const isExcludedNonClinicShift = (rawClinic, workType) => {
    const c = String(rawClinic || "").trim();
    const t = String(workType || "").trim();
    if (EXCLUDED_CLINICS.includes(c)) return true;
    if (/有給|有休|欠勤|バックアップ|院外勤務|嘱託医|医師会|休館/.test(c)) return true;
    if (/有給|有休|欠勤/.test(t)) return true;
    return false;
  };

  // 同一物理施設（亀有の小児科/内科、北葛西の小児科/内科など）を同一拠点とみなす物理拠点キー
  const toPhysicalSiteKey = (normClinic) => {
    return String(normClinic || "")
      .replace(/キャップスクリニック|CAPSクリニック|CAPS|クリニック/gi, "")
      .replace(/[【】\(（][^【】\(（\)）]*(?:小児科|内科)[^【】\(（\)）]*[\)）]/g, "")
      .replace(/一般内科|小児科|内科/g, "")
      .replace(/[\s\u3000【】]+/g, "")
      .replace(/[ヶｹ]/g, "ケ")
      .trim();
  };

  const ALERT_HEADERS = ["転記", "項目", "勤務日", "拠点名", "診療科", "医師名", "雇用区分", "勤務時間", "エラー箇所", "対応指示", "メモ", "ユニークキー"];

  const existingIds = new Set();
  const legacyClosedPrefixes = new Set();
  const archiveData = setupSheet(ACTIVE_SS, "アーカイブ", ALERT_HEADERS).getDataRange().getValues();
  for (let i = 1; i < archiveData.length; i++) {
    const uid = String(archiveData[i][11] || "").trim();
    if (!uid) continue;
    existingIds.add(uid);
    const m = uid.match(/^(休館_\d{4}\/\d{2}\/\d{2}_.+_[^_]+)_\d+$/);
    if (m) legacyClosedPrefixes.add(m[1]);
  }

  const alertSheet = setupSheet(ACTIVE_SS, "アラートリスト", ALERT_HEADERS);
  const alertData = alertSheet.getDataRange().getValues();
  for (let i = 1; i < alertData.length; i++) {
    if (alertData[i][11]) existingIds.add(String(alertData[i][11]));
  }

  const addError = (type, displayDate, clinic, dept, doctor, empType, workTime, errorDetail, actionMsg, uniqueId, legacyPrefix = null) => {
    if (existingIds.has(uniqueId)) return;
    if (legacyPrefix && legacyClosedPrefixes.has(legacyPrefix)) return;

    errorValues.push([false, type, displayDate, clinic, dept, doctor, empType, workTime, errorDetail, actionMsg, "", uniqueId]);
    errorBackgrounds.push([null, null, null, null, null, doctor === "" ? "#eeeeee" : null, empType === "" ? "#eeeeee" : null, workTime === "" ? "#eeeeee" : null, null, null, null, null]);
    existingIds.add(uniqueId);
  };

  const locMaster = getCheckerLocationMaster(locSs);
  const closedDataMap = getCheckerClosedDays(pasteSs, scanStartDate, locMaster.normalize);
  const twoDocRequestsMap = getCheckerTwoDoctorRequests(TWO_DOC_SS_ID, scanStartDate, locMaster.normalize);

  const unifiedShifts = [];

  const loadShifts = (sheet, sourceName) => {
    if (!sheet) return;
    const data = getCachedDisplayValues(sheet);
    if (data.length < 2) return;

    const cols = getColumnIndices(data[0], ['医籍番号', '名前', 'クリニックNo', 'クリニック名', '診療科', '勤務種別', '勤務日', '勤務開始時間', '勤務終了時間']);

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dateObj = parseDateToSafeDateObj(row[cols['勤務日']]);
      if (!dateObj || dateObj < scanStartDate) continue;

      if (sourceName === "実績") {
        if (dateObj < currentMonthStart || dateObj >= thresholdDate) continue;
      } else if (sourceName === "確定") {
        if (dateObj >= currentMonthStart && dateObj < thresholdDate) continue;
      }

      const dateStr = toYYYYMMDD(dateObj);
      const displayDate = `${dateStr}(${jpDays[dateObj.getDay()]})`;
      const rawClinic = cols['クリニック名'] !== -1 ? String(row[cols['クリニック名']]).trim() : "";
      const dept = cols['診療科'] !== -1 ? String(row[cols['診療科']]).trim() : "";
      const workType = cols['勤務種別'] !== -1 ? String(row[cols['勤務種別']]).trim() : "";
      let doctor = cols['名前'] !== -1 ? String(row[cols['名前']]).trim() : "";
      const docId = cols['医籍番号'] !== -1 ? String(row[cols['医籍番号']]).trim() : "";
      const clinicId = cols['クリニックNo'] !== -1 ? String(row[cols['クリニックNo']]).trim() : "";

      if (sourceName === "募集" && !doctor) doctor = "募集";
      if (!rawClinic || !doctor) continue;

      const docClean = doctor.replace(/\s+/g, '');
      if (EXCLUDED_DOCTORS.includes(doctor) || EXCLUDED_DOCTORS.includes(docClean)) continue;
      if (isExcludedNonClinicShift(rawClinic, workType)) continue;

      const normClinic = locMaster.normalize(rawClinic);
      if (locMaster.isBeforeOpen(normClinic, dateObj)) continue;

      const startStr = String(row[cols['勤務開始時間']]).trim();
      const endStr = String(row[cols['勤務終了時間']]).trim();
      const startMin = parseTimeToMinutes(startStr);
      let endMin = parseTimeToMinutes(endStr);
      if (!isNaN(startMin) && !isNaN(endMin) && endMin < startMin && endMin !== 0) {
        endMin += 24 * 60;
      }

      unifiedShifts.push({
        sourceSheet: sourceName,
        dateObj,
        dateStr,
        displayDate,
        clinic: rawClinic,
        normClinic,
        physicalSiteKey: toPhysicalSiteKey(normClinic),
        clinicId,
        dept,
        doctorRaw: doctor,
        doctor: docClean,
        docId,
        startStr,
        endStr,
        startMin,
        endMin
      });

      // ① 休館日アサイン検知（変則営業 irregular は除外）
      const closedInfo = closedDataMap.get(`${dateStr}_${normClinic}`) || closedDataMap.get(`${dateStr}_全拠点`);
      if (closedInfo && closedInfo.type === "closed") {
        if (sourceName !== "募集" && docClean !== "募集") {
          const actionMsg = `休館日です。${docClean}先生がアサインされています。\n該当シフトを削除し、医師へ連絡をお願いします。\n対象：${docClean}先生（${startStr}-${endStr}）`;
          const legacyPrefix = `休館_${dateStr}_${normClinic}_${docClean}`;
          addError("休館日アサイン", displayDate, rawClinic, dept, doctor, "", `${startStr}-${endStr}`, `休館日にアサインあり`, actionMsg, `${legacyPrefix}_${startStr}-${endStr}`, legacyPrefix);
        }
      }
    }
  };

  loadShifts(pasteSs.getSheetByName("貼付用"), "実績");
  loadShifts(shiftSs.getSheetByName("確定シフト"), "確定");
  loadShifts(shiftSs.getSheetByName("募集シフト"), "募集");

  // =========================================================================
  // ② 同拠点・複数医師の夜間Wブッキング検知（20:00〜21:00）
  // =========================================================================
  const groupedByClinicShifts = {};
  unifiedShifts.forEach(shift => {
    if (shift.sourceSheet === "募集") return;
    if (isNaN(shift.startMin) || isNaN(shift.endMin)) return;
    if (shift.dateObj < today) return;

    if (twoDocRequestsMap.has(`${shift.dateStr}_NAME_${shift.normClinic}`) || twoDocRequestsMap.has(`${shift.dateStr}_ID_${shift.clinicId}`)) {
      return;
    }

    const key = `${shift.dateStr}_${shift.clinic}_${shift.dept}_${shift.displayDate}`;
    if (!groupedByClinicShifts[key]) groupedByClinicShifts[key] = [];
    groupedByClinicShifts[key].push(shift);
  });

  const TARGET_START = 20 * 60, TARGET_END = 21 * 60;
  for (const key in groupedByClinicShifts) {
    const targetDoctorsMap = new Map();
    const details = [];

    groupedByClinicShifts[key].forEach(shift => {
      if (shift.startMin < TARGET_END && shift.endMin > TARGET_START) {
        const docKey = shift.docId ? `ID_${shift.docId}` : `NAME_${shift.doctor}`;
        targetDoctorsMap.set(docKey, shift.doctor);
        details.push(`${shift.doctor}：${shift.startStr}-${shift.endStr}`);
      }
    });

    if (targetDoctorsMap.size >= 2) {
      const [dStr, cName, dName, displayDate] = key.split('_');
      const sortedDocs = Array.from(targetDoctorsMap.values()).sort().join('_');
      const docCount = targetDoctorsMap.size;
      const detailsStr = details.join('\n');
      const actionMsg = `同時間帯（20:00-21:00等）に${docCount}名の医師がアサインされています。\n${detailsStr}\n許容される２診であればA列にチェックを。\nミスの場合は対応をお願いします。`;
      addError("Wブッキング", displayDate, cName, dName, Array.from(targetDoctorsMap.values()).join(', '), "", details.join(', '), `複数アサイン`, actionMsg, `Wブッキング_${dStr}_${cName}_${sortedDocs}`);
    }
  }

  // =========================================================================
  // ③ 同一医師の「15:00-18:00勤務後に連続して18:00-21:00で他拠点勤務」＆「時間重複」検知
  // =========================================================================
  const shiftsByDateDoctor = new Map();
  unifiedShifts.forEach(shift => {
    if (shift.sourceSheet === "募集" || shift.doctor === "募集") return;
    if (isNaN(shift.startMin) || isNaN(shift.endMin)) return;
    if (shift.dateObj < today) return;

    const docIdentity = shift.docId ? `ID_${shift.docId}` : `NAME_${shift.doctor}`;
    const key = `${shift.dateStr}_${docIdentity}`;
    if (!shiftsByDateDoctor.has(key)) shiftsByDateDoctor.set(key, []);
    shiftsByDateDoctor.get(key).push(shift);
  });

  shiftsByDateDoctor.forEach(docShifts => {
    if (docShifts.length < 2) return;

    docShifts.sort((a, b) => (a.startMin - b.startMin) || (a.endMin - b.endMin));

    const deduped = [];
    const seenSig = new Set();
    docShifts.forEach(s => {
      const sig = `${s.physicalSiteKey}_${s.dept}_${s.startMin}_${s.endMin}`;
      if (!seenSig.has(sig)) {
        seenSig.add(sig);
        deduped.push(s);
      }
    });

    for (let i = 0; i < deduped.length; i++) {
      for (let j = i + 1; j < deduped.length; j++) {
        const s1 = deduped[i];
        const s2 = deduped[j];

        const gapMinutes = s2.startMin - s1.endMin;
        const isDifferentSite = Boolean(
          s1.physicalSiteKey &&
          s2.physicalSiteKey &&
          s1.physicalSiteKey !== s2.physicalSiteKey
        );

        // 同一医師の時間重複
        if (gapMinutes < 0) {
          const routeLabel = isDifferentSite
            ? `${s1.normClinic} ⇔ ${s2.normClinic}`
            : s1.normClinic;
          const depts = Array.from(new Set([s1.dept, s2.dept].filter(Boolean))).join(' / ');
          const timeLabel = `${s1.startStr}-${s1.endStr} / ${s2.startStr}-${s2.endStr}`;
          const errorDetail = `同一医師の時間重複\n① ${s1.normClinic}(${s1.startStr}-${s1.endStr})\n② ${s2.normClinic}(${s2.startStr}-${s2.endStr})`;
          const actionMsg =
            `${s1.doctor}先生が同日の重なる時間帯に複数シフト登録されています。\n` +
            `① ${s1.normClinic}（${s1.startStr}-${s1.endStr}）\n` +
            `② ${s2.normClinic}（${s2.startStr}-${s2.endStr}）\n` +
            `バックアップシフト等からの振り替え消し忘れがないか確認し、片方のシフトを調整・削除してください。`;
          const pairSites = [s1.physicalSiteKey, s2.physicalSiteKey].sort().join('_');
          const uid = `医師重複_${s1.dateStr}_${s1.doctor}_${pairSites}_${s1.startStr}-${s2.endStr}`;

          addError("医師重複アサイン", s1.displayDate, routeLabel, depts, s1.doctorRaw, "", timeLabel, errorDetail, actionMsg, uid);
        }
        // 15:00-18:00勤務後に連続して18:00-21:00で他拠点勤務
        else if (
          isDifferentSite &&
          s1.endMin >= 17 * 60 + 45 && s1.endMin <= 18 * 60 + 15 &&
          s2.startMin >= 17 * 60 + 45 && s2.startMin <= 18 * 60 + 15 &&
          gapMinutes <= 15
        ) {
          const routeLabel = `${s1.normClinic} ➔ ${s2.normClinic}`;
          const depts = Array.from(new Set([s1.dept, s2.dept].filter(Boolean))).join('➔');
          const timeLabel = `${s1.startStr}-${s1.endStr} ➔ ${s2.startStr}-${s2.endStr}`;
          const errorDetail = `15-18⇒18-21他拠点連続\n${s1.normClinic}➔${s2.normClinic}`;
          const actionMsg =
            `${s1.doctor}先生が${s1.startStr}-${s1.endStr}（${s1.normClinic}）勤務後に連続して${s2.startStr}-${s2.endStr}（${s2.normClinic}）へアサインされています。\n` +
            `バックアップシフト応募等による重複確定の可能性があります。勤務可否・シフトを確認し調整してください。\n` +
            `（※問題ない場合はA列にチェックを入れてアーカイブしてください）`;
          const uid = `別拠点連続_${s1.dateStr}_${s1.doctor}_${s1.physicalSiteKey}_${s2.physicalSiteKey}_${s1.endStr}-${s2.startStr}`;

          addError("別拠点・連続勤務", s1.displayDate, routeLabel, depts, s1.doctorRaw, "", timeLabel, errorDetail, actionMsg, uid);
        }
      }
    }
  });

  if (errorValues.length > 0) {
    const combined = errorValues.map((val, i) => ({ val, bg: errorBackgrounds[i] }));
    combined.sort((a, b) => a.val[11].localeCompare(b.val[11]));
    const sortedValues = combined.map(item => item.val);
    const sortedBackgrounds = combined.map(item => item.bg);

    appendAlertRowsSafe(alertSheet, ALERT_HEADERS.length, sortedValues, sortedBackgrounds);
    Logger.log(`✅ ${sortedValues.length}件の新規エラーを末尾に追記しました。`);
  } else {
    Logger.log("✅ 新規エラーはありません。");
  }
}
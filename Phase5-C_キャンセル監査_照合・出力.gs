/**
 * ============================================================================
 * 【Phase5-C_キャンセル監査_照合・出力】（最終完成版）
 * ・アーカイブ済みキー照合 ＆ タイムラグ（SystemData_CancelLag）管理
 * ・実働シフト（貼付用・確定）とキャンセル履歴・再応募履歴・シフト作成日の厳密突合
 * ・部分キャンセル除外 ＆ スタッフコメント1〜5の対応指示欄への自動表示
 * ・勤務日（昇順）➔ 開始時間順 ➔ 拠点名順 ソート出力
 * ============================================================================
 */

function initPhase5ArchiveAndLagState_(activeSs, alertHeaders, todayYYYYMMDD) {
  const existingIds = new Set();

  const archiveData = setupSheet(activeSs, "アーカイブ", alertHeaders).getDataRange().getValues();
  for (let i = 1; i < archiveData.length; i++) {
    if (archiveData[i][11]) existingIds.add(String(archiveData[i][11]).trim());
  }

  const alertSheet = setupSheet(activeSs, "アラートリスト", alertHeaders);
  const alertData = alertSheet.getDataRange().getValues();
  for (let i = 1; i < alertData.length; i++) {
    if (alertData[i][11]) existingIds.add(String(alertData[i][11]).trim());
  }

  let systemSheet = activeSs.getSheetByName(CANCEL_AUDIT_CONFIG.SYSTEM_LAG_SHEET);
  if (!systemSheet) {
    systemSheet = activeSs.insertSheet(CANCEL_AUDIT_CONFIG.SYSTEM_LAG_SHEET);
    systemSheet.hideSheet();
  }

  let previousLagData = {};
  const sysVal = systemSheet.getRange(1, 1).getValue();
  if (sysVal) {
    try { previousLagData = JSON.parse(sysVal) || {}; } catch (e) {}
  }
  const currentLagData = {};
  const errorItems = [];

  const addCancelError = (type, sortDateStr, startMinForSort, displayDate, clinicLabel, dept, doctor, workTime, errorDetail, actionMsg, uniqueId, targetUrl, isImmediate) => {
    if (existingIds.has(uniqueId)) return;

    const firstDetected = previousLagData[uniqueId];
    if (!isImmediate) {
      if (!firstDetected) {
        currentLagData[uniqueId] = todayYYYYMMDD;
        return;
      }
      currentLagData[uniqueId] = firstDetected;
      if (firstDetected === todayYYYYMMDD) return;
    } else {
      currentLagData[uniqueId] = firstDetected || "IMMEDIATE";
    }

    const builder = SpreadsheetApp.newRichTextValue().setText(actionMsg);
    if (targetUrl) {
      const idx = actionMsg.indexOf(targetUrl);
      if (idx !== -1) builder.setLinkUrl(idx, idx + targetUrl.length, targetUrl);
    }

    errorItems.push({
      sortDateStr,
      startMinForSort: isNaN(startMinForSort) ? 9999 : startMinForSort,
      val: [false, type, displayDate, clinicLabel, dept, doctor, "", workTime, errorDetail, actionMsg, "", uniqueId],
      bg: [null, null, null, null, null, null, "#eeeeee", null, null, null, null, null],
      rt: builder.build()
    });
    existingIds.add(uniqueId);
  };

  return { alertSheet, systemSheet, currentLagData, errorItems, addCancelError };
}

function buildPhase5ActiveShiftsIndex_(pasteSs, shiftSs, scanStartDate, thresholdDate, normalizeClinic) {
  const activeShiftsByDateDocClinic = new Map();
  const today = new Date();
  const currentMonthStart = new Date(today.getFullYear(), today.getMonth(), 1);

  const scanActiveSheet = (sheet, sourceName) => {
    if (!sheet) return;
    const rawData = getCachedValues(sheet);
    const dispData = getCachedDisplayValues(sheet);
    if (dispData.length < 2) return;

    const headers = dispData[0].map(h => String(h || "").replace(/\r?\n/g, "").trim());
    const findCol = (keywords) => headers.findIndex(h => keywords.some(kw => h === kw || h.includes(kw)));

    const cDate    = findCol(['勤務日', '対象日']);
    const cName    = findCol(['名前', '医師名', '氏名']);
    const cClinic  = findCol(['クリニック名', '拠点名']);
    const cDept    = findCol(['診療科']);
    const cType    = findCol(['勤務種別']);
    const cStart   = findCol(['勤務開始時間']);
    const cEnd     = findCol(['勤務終了時間']);
    const cApply   = findCol(['医師シフト応募日時', '応募日時', '応募日']);
    const cCreated = findCol(['シフト作成日', '作成日時', '作成日']);
    const comCols  = [1, 2, 3, 4, 5].map(n => headers.indexOf(`スタッフコメント${n}`)).filter(idx => idx !== -1);

    if (cDate === -1 || cName === -1 || cClinic === -1) return;

    for (let i = 1; i < dispData.length; i++) {
      const dRow = dispData[i];
      const rRow = rawData[i] || dRow;

      const dateObj = parseDateToSafeDateObj(dRow[cDate]);
      if (!dateObj || dateObj < scanStartDate) continue;

      if (sourceName === "実績") {
        if (dateObj < currentMonthStart || dateObj >= thresholdDate) continue;
      } else if (sourceName === "確定") {
        if (dateObj >= currentMonthStart && dateObj < thresholdDate) continue;
      }

      const rawC = String(dRow[cClinic] || "").trim();
      const tp = cType !== -1 ? String(dRow[cType] || "").trim() : "";
      if (!rawC || rawC.includes("欠勤") || rawC.includes("有給") || rawC.includes("有休") || rawC.includes("休館") ||
          tp.includes("欠勤") || tp.includes("有給") || tp.includes("有休")) {
        continue;
      }

      const docRaw = String(dRow[cName] || "").replace(/[\s ]+/g, "");
      const docNorm = normalizeDoctorKeyForCancel_(docRaw);
      const normClinic = normalizeClinic(rawC);
      const clinicKey = toCanonicalClinicKeyForCancel_(normClinic || rawC, normalizeClinic);
      if (!docNorm || !clinicKey) continue;

      const startStr = cStart !== -1 ? String(dRow[cStart] || "").trim() : "";
      const endStr   = cEnd !== -1 ? String(dRow[cEnd] || "").trim() : "";
      const startMin = parseTimeToMinutes(startStr);
      const endMin   = parseTimeToMinutes(endStr);

      let shiftRegisteredInfo = cApply !== -1 ? parseDateTimeInfoForCancel_(rRow[cApply], dRow[cApply]) : null;
      if (!shiftRegisteredInfo && cCreated !== -1) {
        shiftRegisteredInfo = parseDateTimeInfoForCancel_(rRow[cCreated], dRow[cCreated]);
      }

      const staffComments = comCols
        .map(idx => String(dRow[idx] || "").replace(/\r?\n/g, " ").trim())
        .filter(v => v !== "")
        .join(" / ");

      const dateStr = toYYYYMMDD(dateObj);
      const key = `${dateStr}_${docNorm}_${clinicKey}`;
      if (!activeShiftsByDateDocClinic.has(key)) activeShiftsByDateDocClinic.set(key, []);
      activeShiftsByDateDocClinic.get(key).push({
        sourceSheet: sourceName,
        dateStr,
        doctorName: docRaw,
        rawClinic: rawC,
        normClinic,
        dept: cDept !== -1 ? String(dRow[cDept] || "").trim() : "",
        type: tp,
        startStr,
        endStr,
        startMin,
        endMin,
        shiftRegisteredInfo,
        staffComments
      });
    }
  };

  scanActiveSheet(pasteSs.getSheetByName("貼付用"), "実績");
  scanActiveSheet(shiftSs.getSheetByName("確定シフト"), "確定");

  return activeShiftsByDateDocClinic;
}

/**
 * キャンセル時間帯と実シフト時間帯が「部分キャンセル」の関係かどうかを判定するヘルパー
 * true ＝ 部分キャンセル（除外対象） / false ＝ 丸ごと未削除（検知対象）
 */
function isPartialCancellationForPhase5_(cancelRange, cancelBands, shiftStartMin, shiftEndMin, shiftBands) {
  if (cancelBands.length > 0 && shiftBands.length > 0) {
    const cSig = cancelBands.slice().sort().join(",");
    const sSig = shiftBands.slice().sort().join(",");
    if (cSig !== sSig) return true;
  }

  if (cancelRange && !isNaN(shiftStartMin) && !isNaN(shiftEndMin)) {
    const cancelDur = cancelRange.endMin - cancelRange.startMin;
    const shiftDur  = shiftEndMin - shiftStartMin;
    if (Math.abs(cancelDur - shiftDur) >= 60) return true;
  }

  return false;
}

function evaluatePhase5CancelAudits_(ctx) {
  const {
    activeSs,
    cancelSheetId,
    cRawValues,
    cDispValues,
    today,
    scanStartDate,
    normalizeClinic,
    activeShiftsByDateDocClinic,
    applicationsByDateDocClinic,
    addCancelError
  } = ctx;

  const jpDays = ["日", "月", "火", "水", "木", "金", "土"];
  const bandJpMap = { AM: "午前", PM: "午後", NT: "夜間" };
  const tomorrowMs = today.getTime() + 24 * 60 * 60 * 1000;
  const cols = getColumnIndices(cDispValues[0], ['管理番号', 'キャンセル承認日時', '医師名', 'キャンセル対象日', '拠点名', '診療科', '時間帯', 'メールID']);

  for (let i = 1; i < cDispValues.length; i++) {
    const dispRow = cDispValues[i];
    const rawRow = cRawValues[i] || dispRow;

    const targetDateObj = parseDateToSafeDateObj(dispRow[cols['キャンセル対象日']]);
    if (!targetDateObj || targetDateObj < scanStartDate) continue;

    const dateStr = toYYYYMMDD(targetDateObj);
    const displayDate = `${dateStr}(${jpDays[targetDateObj.getDay()]})`;

    const rawDoc = String(dispRow[cols['医師名']] || "").trim();
    const docNorm = normalizeDoctorKeyForCancel_(rawDoc);
    if (!docNorm) continue;

    const rawCancelClinic = String(dispRow[cols['拠点名']] || "").trim();
    const cancelClinicKey = toCanonicalClinicKeyForCancel_(rawCancelClinic, normalizeClinic);
    if (!cancelClinicKey) continue;

    const lookupKey = `${dateStr}_${docNorm}_${cancelClinicKey}`;
    const candidateShifts = activeShiftsByDateDocClinic.get(lookupKey);
    if (!candidateShifts || candidateShifts.length === 0) continue;

    const cancelDept = String(dispRow[cols['診療科']] || "").trim();
    const isMultiDept = cancelClinicKey.includes("亀有") || cancelClinicKey.includes("北葛西");
    const normCancelDept = cancelDept.includes("内科") ? "内科" : "小児科";

    const cancelTimeRaw = String(dispRow[cols['時間帯']] || "").trim();
    const cancelRange = parseCancelTimeRange_(cancelTimeRaw);
    const cancelBands = cancelRange ? extractCancelAuditBands_(cancelRange.startMin, cancelRange.endMin) : ['AM', 'PM', 'NT'];

    const approvedDisp = String(dispRow[cols['キャンセル承認日時']] || "").trim();
    const cancelApprovedInfo = parseDateTimeInfoForCancel_(
      cols['キャンセル承認日時'] !== -1 ? rawRow[cols['キャンセル承認日時']] : null,
      approvedDisp
    );

    // ①『応募シフト』にあるキャンセル承認日時以降の再応募帯を収集
    const sameClinicApps = applicationsByDateDocClinic.get(lookupKey) || [];
    const reappliedBands = new Set();
    sameClinicApps.forEach(app => {
      if (isMultiDept && cancelDept && app.normDept !== normCancelDept) return;
      if (!isAppliedOnOrAfterCancel_(app.applyTimeInfo, cancelApprovedInfo)) return;
      app.bands.forEach(b => reappliedBands.add(b));
    });

    const unexcusedCancelBands = cancelBands.filter(b => !reappliedBands.has(b));
    if (cancelBands.length > 0 && unexcusedCancelBands.length === 0) continue;

    const isAgedApproval = cancelApprovedInfo && (Date.now() - cancelApprovedInfo.fullMs) >= 24 * 60 * 60 * 1000;
    const isNearOrPastShift = targetDateObj.getTime() <= tomorrowMs;
    const isImmediate = Boolean(isAgedApproval || isNearOrPastShift);

    candidateShifts.forEach(s => {
      if (isMultiDept && cancelDept) {
        const sDept = (s.dept.includes("内科") || s.rawClinic.includes("内科")) ? "内科" : "小児科";
        if (sDept !== normCancelDept) return;
      }

      // ② 実シフト自体の「シフト作成日／応募日時」がキャンセル承認日より後なら再登録済みのため除外
      if (s.shiftRegisteredInfo && cancelApprovedInfo) {
        const isStrictlyCreatedAfter = (s.shiftRegisteredInfo.hasTime && cancelApprovedInfo.hasTime)
          ? (s.shiftRegisteredInfo.fullMs >= cancelApprovedInfo.fullMs)
          : (s.shiftRegisteredInfo.dateOnlyMs > cancelApprovedInfo.dateOnlyMs);
        if (isStrictlyCreatedAfter) return;
      }

      // ③ 実時間の重複ガード（重なり0分なら除外）
      if (cancelRange && !isNaN(s.startMin) && !isNaN(s.endMin)) {
        const overlapMinutes = Math.min(cancelRange.endMin, s.endMin) - Math.max(cancelRange.startMin, s.startMin);
        if (overlapMinutes <= 0) return;
      }

      // ④ 部分キャンセル除外ガード（帯構成不一致または60分以上の時間短縮は除外）
      const shiftBands = (!isNaN(s.startMin) && !isNaN(s.endMin)) ? extractCancelAuditBands_(s.startMin, s.endMin) : [];
      if (isPartialCancellationForPhase5_(cancelRange, cancelBands, s.startMin, s.endMin, shiftBands)) {
        return;
      }

      const overlappedUnexcusedBands = shiftBands.filter(b => unexcusedCancelBands.includes(b));
      if (unexcusedCancelBands.length > 0 && shiftBands.length > 0 && overlappedUnexcusedBands.length === 0) {
        return;
      }

      const sheetLabel = s.sourceSheet === "実績" ? "貼付用（実績）" : `${s.sourceSheet}シフト`;
      const sDept = s.dept || (cancelDept || "小児科");
      const baseClinicName = s.normClinic || rawCancelClinic;
      const clinicLabel = isMultiDept ? `${baseClinicName}(${sDept})` : baseClinicName;
      const bandLabelStr = overlappedUnexcusedBands.length > 0
        ? ` [${overlappedUnexcusedBands.map(b => bandJpMap[b] || b).join("・")}]`
        : "";

      const commentLine = s.staffComments ? `💬 シフト側コメント：${s.staffComments}\n` : "";
      const historyUrl = `${activeSs.getUrl()}#gid=${cancelSheetId}&range=${i + 1}:${i + 1}`;
      const errorDetail = `キャンセル承認済${bandLabelStr}\n(${sheetLabel}: ${s.startStr}-${s.endStr})`;
      const actionMsg =
        `シフトキャンセル承認済みですが、${sheetLabel}にそのまま勤務が残っています。\n` +
        commentLine +
        `・削除漏れの場合：該当シフトの削除（常勤・定期非常勤は欠勤シフト化）および募集枠の再公開を行ってください。\n` +
        `・キャンセル撤回（勤務継続）の場合：A列にチェックを入れてアーカイブしてください。\n` +
        `承認日時：${approvedDisp || "記録あり"} / 申請時間帯：${cancelTimeRaw || "指定なし"}\n` +
        `履歴詳細: ${historyUrl}`;

      const timeKey = cancelRange ? cancelRange.normLabel : `${s.startStr}-${s.endStr}`;
      const uniqueId = `キャンセル未削除_${s.sourceSheet}_${dateStr}_${baseClinicName}_${docNorm}_${timeKey}`;

      addCancelError(
        "キャンセル未削除",
        dateStr,
        s.startMin,
        displayDate,
        clinicLabel,
        sDept,
        rawDoc,
        `${s.startStr}-${s.endStr}`,
        errorDetail,
        actionMsg,
        uniqueId,
        historyUrl,
        isImmediate
      );
    });
  }
}

function finalizePhase5Output_(state, headersLength, isDryRun, startTime) {
  const { alertSheet, systemSheet, currentLagData, errorItems } = state;

  if (!isDryRun) {
    systemSheet.getRange(1, 1).setValue(JSON.stringify(currentLagData));
  }

  if (errorItems.length > 0) {
    errorItems.sort((a, b) =>
      a.sortDateStr.localeCompare(b.sortDateStr) ||
      (a.startMinForSort - b.startMinForSort) ||
      String(a.val[3]).localeCompare(String(b.val[3]), 'ja') ||
      String(a.val[11]).localeCompare(String(b.val[11]))
    );

    appendAlertRowsSafe(
      alertSheet,
      headersLength,
      errorItems.map(x => x.val),
      errorItems.map(x => x.bg),
      errorItems.map(x => [x.rt])
    );
    Logger.log(`✅ ${errorItems.length}件の[キャンセル未削除エラー]を日付順で末尾に追記しました。`);
  } else {
    Logger.log("✅ 新規のキャンセル未削除エラーはありませんでした。");
  }

  Logger.log(`⏱ Phase 5 処理時間: ${(Date.now() - startTime) / 1000}秒`);
}
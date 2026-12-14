/**
 * ============================================================================
 * 【Phase4-B_採用監査_データ統合・引当】
 * ・シフトデータの診療科分離・1対1引き当て用リスト構築
 * ・採用くん「処理済み」シート（本日以降）の動的ヘッダー読込 ＆ 案件単位グループ統合
 * ・3段階の厳格引き当て：
 *    Pass 1: 識別番号＋同日一致（別拠点移動時は処理状況列へメモ自動追記）
 *    Pass 2: 同日＋正規拠点＋診療科＋医師名＋時間帯重複 一致
 *    Pass 3A: 事務局依頼での拠点移動（同日＋同時間帯重複＋未引当シフト → 採用維持のまま移動先記載）
 *    Pass 3B: 拠点変更・求人取り直し旧行（同日＋同時間帯重複＋同社別採用行で引当済 → 不採用＆旧行記載）
 * ============================================================================
 */

/**
 * 複数キーワード候補からヘッダー列インデックスを動的に検索するヘルパー
 * （完全一致を優先し、なければ部分一致で判定）
 */
function findPhase4ColumnIndex_(cleanHeaders, candidateKeywords) {
  for (const kw of candidateKeywords) {
    const exactIdx = cleanHeaders.findIndex(h => h === kw);
    if (exactIdx !== -1) return exactIdx;
  }
  for (const kw of candidateKeywords) {
    const partialIdx = cleanHeaders.findIndex(h => h.includes(kw));
    if (partialIdx !== -1) return partialIdx;
  }
  return -1;
}

/**
 * 採用くん「処理済み」シートの列構成を動的に解決する
 */
function resolvePhase4RecruitColumns_(headerRow) {
  const cleanHeaders = headerRow.map(h => String(h || "").replace(/[\s \r\n]+/g, "").trim());

  const colMap = {
    agency:     findPhase4ColumnIndex_(cleanHeaders, ["紹介会社名", "紹介会社", "媒体名", "エージェント"]),
    targetDate: findPhase4ColumnIndex_(cleanHeaders, ["勤務希望日", "勤務日", "対象日", "希望日"]),
    timeRange:  findPhase4ColumnIndex_(cleanHeaders, ["該当時間", "勤務時間", "希望時間", "時間帯"]),
    clinic:     findPhase4ColumnIndex_(cleanHeaders, ["拠点名", "クリニック名", "勤務先", "拠点"]),
    dept:       findPhase4ColumnIndex_(cleanHeaders, ["診療科", "科目"]),
    uKey:       findPhase4ColumnIndex_(cleanHeaders, ["識別番号", "求人番号", "応募ID", "管理番号"]),
    doctor:     findPhase4ColumnIndex_(cleanHeaders, ["医師名", "氏名", "名前", "先生名"]),
    url:        findPhase4ColumnIndex_(cleanHeaders, ["URL", "スレッドURL", "リンク"]),
    status:     findPhase4ColumnIndex_(cleanHeaders, ["処理状況", "対応状況", "進捗", "ステータス"]),
    receivedAt: findPhase4ColumnIndex_(cleanHeaders, ["着信日", "着信日時", "受信日時", "受信日", "応募日時", "応募日"]),
    actionAt:   findPhase4ColumnIndex_(cleanHeaders, ["対応時間", "対応日時", "処理日時", "処理時間", "完了日時", "確定日時"]),
    staff:      findPhase4ColumnIndex_(cleanHeaders, ["対応者", "担当者", "処理者"]),
    uniqueKey:  findPhase4ColumnIndex_(cleanHeaders, ["ユニークキー", "ユニークID"]),
    decision:   findPhase4ColumnIndex_(cleanHeaders, ["採用可否", "合否", "判定", "採否"]),
    urgentNote: findPhase4ColumnIndex_(cleanHeaders, ["直前応募通知", "直前通知"])
  };

  // ヘッダーが空欄の補助メモ列（URL列と処理状況列の間にある空欄列など）も動的に検出
  const extraStatusCols = [];
  cleanHeaders.forEach((h, idx) => {
    if (h === "" && colMap.url !== -1 && colMap.status !== -1 && idx > colMap.url && idx < colMap.status) {
      extraStatusCols.push(idx);
    } else if (h.includes("備考") || h.includes("メモ") || h.includes("キャンセル")) {
      extraStatusCols.push(idx);
    }
  });
  colMap.extraStatusCols = extraStatusCols;

  return { colMap, cleanHeaders };
}

/**
 * 生値（Date型など）と表示文字列の両方から、時刻付き日時でも確実に00:00:00のDateを生成する
 */
function parsePhase4DateDay_(rawVal, displayVal) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return new Date(rawVal.getFullYear(), rawVal.getMonth(), rawVal.getDate());
  }
  const str = String(displayVal || rawVal || "").trim();
  if (!str) return null;

  // 先頭から YYYY/MM/DD または YYYY-MM-DD または YYYY年MM月DD日 を抽出（後ろに時刻や曜日があっても影響しない）
  const ymdMatch = str.match(/(\d{4})\s*[\/\-年\.]\s*(\d{1,2})\s*[\/\-月\.]\s*(\d{1,2})/);
  if (ymdMatch) {
    return new Date(parseInt(ymdMatch[1], 10), parseInt(ymdMatch[2], 10) - 1, parseInt(ymdMatch[3], 10));
  }
  return parseDateToSafeDateObj(str);
}

function preparePhase4ShiftStructures_(pasteSs, shiftSs, scanStartDate, thresholdDate, strictNormalize) {
  const actualShiftsMap = getCheckerActualShifts(pasteSs, shiftSs, scanStartDate, thresholdDate, strictNormalize);
  const confirmedShifts = [];
  const clinicDateShifts = new Map();

  for (const actData of actualShiftsMap.values()) {
    actData.shifts.forEach(shift => {
      const isMultiDept = shift.normClinic.includes("亀有") || shift.normClinic.includes("北葛西");
      const shiftDept = isMultiDept
        ? (shift.dept.includes("内科") ? "内科" : "小児科")
        : (shift.normClinic.includes("内科") ? "内科" : "小児科");

      shift.normDept = shiftDept;
      shift.isLeaveOrAbsent = (
        shift.rawClinic.includes("欠勤") || shift.rawClinic.includes("有給") || shift.rawClinic.includes("有休") ||
        shift.type.includes("欠勤") || shift.type.includes("有給") || shift.type.includes("有休")
      );
      shift.usedByRecruitKey = null;

      const covKey = isMultiDept
        ? `${shift.dateStr}_${shift.normClinic}_${shiftDept}`
        : `${shift.dateStr}_${shift.normClinic}`;
      if (!clinicDateShifts.has(covKey)) clinicDateShifts.set(covKey, []);
      clinicDateShifts.get(covKey).push(shift);

      if (shift.sourceSheet === "実績" || shift.sourceSheet === "確定") {
        confirmedShifts.push(shift);
      }
    });
  }

  return { confirmedShifts, clinicDateShifts };
}

function loadAndGroupPhase4Adoptions_(recruitSs, today, identifyClinic) {
  const jpDays = ["日", "月", "火", "水", "木", "金", "土"];
  let recruitSheet = null;
  recruitSs.getSheets().forEach(s => {
    if (s.getSheetName().includes("処理済み") || s.getSheetId() == 1155146432) recruitSheet = s;
  });
  if (!recruitSheet) return null;

  const rData = getCachedDisplayValues(recruitSheet);
  const rRawData = getCachedValues(recruitSheet);
  if (rData.length < 2) return null;

  const { colMap } = resolvePhase4RecruitColumns_(rData[0]);
  const sheetId = recruitSheet.getSheetId();
  const groupedAdoptions = new Map();

  for (let i = 1; i < rData.length; i++) {
    const row = rData[i];
    const rawRow = rRawData[i] || [];

    const saiyoVal = colMap.decision !== -1 ? String(row[colMap.decision]).trim() : "";
    if (saiyoVal !== "採用") continue;

    const statusVal = colMap.status !== -1 ? String(row[colMap.status]).trim() : "";
    const personVal = colMap.staff !== -1 ? String(row[colMap.staff]).trim() : "";
    const extraText = colMap.extraStatusCols.map(idx => String(row[idx] || "").trim()).join(" ");

    if (
      extraText.includes("キャンセル") ||
      statusVal.includes("キャンセル") ||
      statusVal.includes("お断り") ||
      statusVal.includes("掲載停止") ||
      statusVal.includes("旧行") ||
      personVal === "不採用"
    ) {
      continue;
    }

    const dateObj = colMap.targetDate !== -1
      ? parsePhase4DateDay_(rawRow[colMap.targetDate], row[colMap.targetDate])
      : null;
    if (!dateObj || dateObj < today) continue;

    let isRecentlyProcessed = false;
    let actionDateObj = null;

    if (colMap.receivedAt !== -1 && (rawRow[colMap.receivedAt] || row[colMap.receivedAt])) {
      const receivedDate = parsePhase4DateDay_(rawRow[colMap.receivedAt], row[colMap.receivedAt]);
      if (receivedDate) {
        actionDateObj = receivedDate;
        if (receivedDate.getTime() >= today.getTime()) isRecentlyProcessed = true;
      }
    }
    if (colMap.actionAt !== -1 && (rawRow[colMap.actionAt] || row[colMap.actionAt])) {
      const processedDate = parsePhase4DateDay_(rawRow[colMap.actionAt], row[colMap.actionAt]);
      if (processedDate) {
        // 対応時間が入っている場合は対応時間を優先基準にする
        actionDateObj = processedDate;
        isRecentlyProcessed = (processedDate.getTime() >= today.getTime());
      }
    }

    const dateStr = toYYYYMMDD(dateObj);
    const displayDate = `${dateStr}(${jpDays[dateObj.getDay()]})`;
    const rawClinic = colMap.clinic !== -1 ? String(row[colMap.clinic]).trim() : "";
    const clinicInfo = identifyClinic(rawClinic);
    const normClinic = clinicInfo.formal;

    const rawDept = colMap.dept !== -1 ? String(row[colMap.dept]).trim() : "";
    const isMultiDept = normClinic.includes("亀有") || normClinic.includes("北葛西");
    const dept = isMultiDept
      ? ((rawDept.includes("内科") || rawClinic.includes("内科")) ? "内科" : "小児科")
      : (normClinic.includes("内科") ? "内科" : "小児科");
    const clinicLabel = isMultiDept ? `${normClinic}(${dept})` : normClinic;

    const doctor = colMap.doctor !== -1 ? String(row[colMap.doctor]).trim() : "";
    const docClean = doctor.replace(/[\s ]+/g, "");
    const uKey = colMap.uKey !== -1 ? String(row[colMap.uKey]).trim().replace("Ｃ", "C") : "";

    let agency = colMap.agency !== -1 ? String(row[colMap.agency]).trim() : "";
    if (!agency && /^C\d{8,}/.test(uKey)) agency = "エムスリー";

    const timeStr = colMap.timeRange !== -1 ? String(row[colMap.timeRange]).trim() : "";
    const timeParts = timeStr.split(/[〜～~\-]/);
    let sStr = "不明", eStr = "不明", sMin = NaN, eMin = NaN;
    if (timeParts.length >= 2) {
      sStr = timeParts[0].trim();
      eStr = timeParts[1].trim();
      sMin = parseTimeToMinutes(sStr);
      eMin = parseTimeToMinutes(eStr);
    }

    // ★修正：同一識別番号(求人コード)に別日・別医師・別時間帯の応募があっても混ざらないよう複合キー化
    const dedupKey = uKey
      ? `UKEY_${uKey}_${dateStr}_${normClinic}_${docClean}_${sStr}-${eStr}`
      : `NOKEY_${dateStr}_${normClinic}_${docClean}_${sStr}-${eStr}`;

    if (!groupedAdoptions.has(dedupKey)) {
      groupedAdoptions.set(dedupKey, {
        dedupKey,
        agency,
        rowIndices: [i],
        latestSheetRow: i + 1,
        isRecentlyProcessed,
        actionDateObj,
        dateObj,
        dateStr,
        displayDate,
        rawClinic,
        normClinic,
        clinicResolved: clinicInfo.resolved,
        isMultiDept,
        dept,
        clinicLabel,
        doctor,
        docClean,
        uKey,
        sStr,
        eStr,
        sMin,
        eMin,
        supersededByShift: null
      });
    } else {
      const existing = groupedAdoptions.get(dedupKey);
      existing.rowIndices.push(i);
      existing.latestSheetRow = i + 1;
      if (!existing.agency && agency) existing.agency = agency;
      // 同一案件の重複行がある場合、より古い（最初に確定した）対応日を保持して遅延を防ぐ
      if (actionDateObj && (!existing.actionDateObj || actionDateObj.getTime() < existing.actionDateObj.getTime())) {
        existing.actionDateObj = actionDateObj;
      }
      existing.isRecentlyProcessed = Boolean(
        existing.actionDateObj && existing.actionDateObj.getTime() >= today.getTime()
      );
    }
  }

  return {
    recruitSheet,
    rData,
    statusColIdx: colMap.status,
    saiyoColIdx: colMap.decision,
    sheetId,
    groupedAdoptions
  };
}

function matchPhase4AdoptionsToShifts_(groupedAdoptions, confirmedShifts) {
  const matchedShiftByGroup = new Map();
  const sheetUpdates = []; // { rec, mode: 'RELINK_MOVE' | 'SUPERSEDED_OLD', newStatus }

  // Pass 1: スタッフコメント内の「識別番号(uKey)」＋「同日・同医師」による確定引き当て
  groupedAdoptions.forEach(rec => {
    if (!rec.uKey || rec.uKey.length < 4) return;

    // 時間帯も重なるシフトを最優先で検索
    let hit = confirmedShifts.find(s =>
      !s.usedByRecruitKey &&
      !s.isLeaveOrAbsent &&
      s.dateStr === rec.dateStr &&
      s.doctorName === rec.docClean &&
      s.staffComments && s.staffComments.includes(rec.uKey) &&
      (isNaN(rec.sMin) || isNaN(rec.eMin) || isNaN(s.startMin) || isNaN(s.endMin) || (s.startMin < rec.eMin && s.endMin > rec.sMin))
    );
    // 時間変更を伴うケースでも同日・同医師は必須とする（別日のシフト誤掴み防止）
    if (!hit) {
      hit = confirmedShifts.find(s =>
        !s.usedByRecruitKey &&
        !s.isLeaveOrAbsent &&
        s.dateStr === rec.dateStr &&
        s.doctorName === rec.docClean &&
        s.staffComments && s.staffComments.includes(rec.uKey)
      );
    }

    if (hit) {
      hit.usedByRecruitKey = rec.dedupKey;
      matchedShiftByGroup.set(rec.dedupKey, hit);

      if (rec.clinicResolved && hit.normClinic && hit.normClinic !== rec.normClinic && !hit.isLeaveOrAbsent) {
        sheetUpdates.push({
          rec,
          mode: "RELINK_MOVE",
          newStatus: `拠点移動済(→${hit.normClinic} ${hit.startStr}-${hit.endStr})`
        });
      }
    }
  });

  // Pass 2: 補足照合「同日 ＋ 正規拠点名 ＋ 医師名 ＋ 時間帯重複（亀有・北葛西は診療科も一致）」で1対1引き当て
  groupedAdoptions.forEach(rec => {
    if (matchedShiftByGroup.has(rec.dedupKey)) return;
    if (!rec.clinicResolved) return;

    const candidates = confirmedShifts.filter(s => {
      if (s.usedByRecruitKey || s.isLeaveOrAbsent) return false;
      if (s.dateStr !== rec.dateStr) return false;
      if (s.doctorName !== rec.docClean) return false;
      if (s.normClinic !== rec.normClinic) return false;
      if (rec.isMultiDept && s.normDept !== rec.dept) return false;
      return true;
    });

    if (candidates.length > 0) {
      let hit = null;
      if (!isNaN(rec.sMin) && !isNaN(rec.eMin)) {
        // ★修正：午前採用なのに午後シフトと誤マッチしないよう、時間帯の重複を必須化
        hit = candidates.find(s => !isNaN(s.startMin) && !isNaN(s.endMin) && s.startMin < rec.eMin && s.endMin > rec.sMin);
      } else {
        hit = candidates[0];
      }

      if (hit) {
        hit.usedByRecruitKey = rec.dedupKey;
        matchedShiftByGroup.set(rec.dedupKey, hit);
      }
    }
  });

  // Pass 3A: 事務局依頼での拠点移動（同日 ＋ 該当時間帯が重なる未引当の実シフトが別拠点にある場合 → 採用維持のまま移動済記載）
  groupedAdoptions.forEach(rec => {
    if (matchedShiftByGroup.has(rec.dedupKey)) return;
    if (isNaN(rec.sMin) || isNaN(rec.eMin)) return;

    const hit = confirmedShifts.find(s =>
      !s.usedByRecruitKey &&
      !s.isLeaveOrAbsent &&
      s.dateStr === rec.dateStr &&
      s.doctorName === rec.docClean &&
      !isNaN(s.startMin) && !isNaN(s.endMin) &&
      s.startMin < rec.eMin && s.endMin > rec.sMin
    );

    if (hit) {
      hit.usedByRecruitKey = rec.dedupKey;
      matchedShiftByGroup.set(rec.dedupKey, hit);
      sheetUpdates.push({
        rec,
        mode: "RELINK_MOVE",
        newStatus: `拠点移動済(→${hit.normClinic} ${hit.startStr}-${hit.endStr})`
      });
    }
  });

  // Pass 3B: 拠点変更・求人取り直しによる「旧行」の自動整理（同日・同時間帯の実シフトが既に同社の新「採用」行に紐付いている場合）
  groupedAdoptions.forEach(rec => {
    if (matchedShiftByGroup.has(rec.dedupKey)) return;
    if (isNaN(rec.sMin) || isNaN(rec.eMin)) return;

    const claimedShift = confirmedShifts.find(s =>
      Boolean(s.usedByRecruitKey) &&
      !s.isLeaveOrAbsent &&
      s.dateStr === rec.dateStr &&
      s.doctorName === rec.docClean &&
      !isNaN(s.startMin) && !isNaN(s.endMin) &&
      s.startMin < rec.eMin && s.endMin > rec.sMin
    );

    if (claimedShift) {
      const ownerRec = groupedAdoptions.get(claimedShift.usedByRecruitKey);
      const isSameAgency = ownerRec && (!rec.agency || !ownerRec.agency || rec.agency === ownerRec.agency);

      if (isSameAgency) {
        rec.supersededByShift = claimedShift;
        const labelPrefix = (claimedShift.normClinic === rec.normClinic) ? "再登録・旧行" : "拠点変更・旧行";
        sheetUpdates.push({
          rec,
          mode: "SUPERSEDED_OLD",
          newStatus: `${labelPrefix}(→${claimedShift.normClinic} ${claimedShift.startStr}-${claimedShift.endStr})`
        });
      }
    }
  });

  return { matchedShiftByGroup, sheetUpdates };
}

/**
 * 検知した「拠点移動済（採用維持）」および「拠点変更・再登録の旧行（不採用化）」を
 * 採用くんの「処理済み」シートへ自動反映するヘルパー関数
 */
function applyPhase4RecruitSheetUpdates_(recruitPack, sheetUpdates, isDryRun) {
  if (!sheetUpdates || sheetUpdates.length === 0) return;

  const { recruitSheet, rData, statusColIdx, saiyoColIdx } = recruitPack;
  if (!recruitSheet || statusColIdx === -1 || saiyoColIdx === -1) return;

  const totalCols = recruitSheet.getLastColumn();
  let updatedRowCount = 0;

  sheetUpdates.forEach(item => {
    const { rec, mode, newStatus } = item;

    rec.rowIndices.forEach(idx => {
      const rowNum = idx + 1;
      const curStatus = String(rData[idx][statusColIdx] || "").trim();
      const curSaiyo = String(rData[idx][saiyoColIdx] || "").trim();

      if (mode === "RELINK_MOVE") {
        if (curStatus === newStatus) return;

        if (isDryRun) {
          Logger.log(`  🔄 [処理済み自動記載プレビュー(採用維持)] 行${rowNum}: ${rec.dateStr} ${rec.doctor} (${rec.normClinic}) -> 処理状況="${newStatus}" / 採用可否="採用(維持)"`);
        } else {
          try {
            recruitSheet.getRange(rowNum, statusColIdx + 1).setValue(newStatus).setBackground("#cfe2f3");
            updatedRowCount++;
          } catch (e) {
            Logger.log(`⚠️ 処理済みシート更新スキップ(行${rowNum}): ${e.message}`);
          }
        }
      } else if (mode === "SUPERSEDED_OLD") {
        if (curSaiyo === "不採用" && curStatus === newStatus) return;

        if (isDryRun) {
          Logger.log(`  🔄 [処理済み自動切替プレビュー(旧行整理)] 行${rowNum}: ${rec.dateStr} ${rec.doctor} (${rec.normClinic} ID:${rec.uKey}) -> 処理状況="${newStatus}" / 採用可否="不採用"`);
        } else {
          try {
            recruitSheet.getRange(rowNum, statusColIdx + 1).setValue(newStatus);
            recruitSheet.getRange(rowNum, saiyoColIdx + 1).setValue("不採用");
            recruitSheet.getRange(rowNum, 1, 1, totalCols).setBackground("#cfe2f3");
            updatedRowCount++;
          } catch (e) {
            Logger.log(`⚠️ 処理済みシート旧行更新スキップ(行${rowNum}): ${e.message}`);
          }
        }
      }
    });
  });

  if (!isDryRun && updatedRowCount > 0) {
    Logger.log(`✅ 採用くん「処理済み」シートの拠点移動・旧行ステータスを ${updatedRowCount} 行自動更新しました。`);
  }
}
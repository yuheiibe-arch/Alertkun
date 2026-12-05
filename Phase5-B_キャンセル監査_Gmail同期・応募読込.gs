/**
 * ============================================================================
 * 【Phase5-B_キャンセル監査_Gmail同期・応募読込】
 * ★UPDATE: 『応募シフト』に加え、『貼付用・確定シフト』の「シフト作成日」も取得し、
 *          確定移動後に応募シフトから消えた「再応募・再作成シフト」も正確に除外
 * ============================================================================
 */

function loadOboApplicationsIndexForCancel_(shiftSs, scanStartDate, normalizeClinic) {
  const index = new Map();
  if (!shiftSs) return index;

  let oboSheet = null;
  shiftSs.getSheets().forEach(sh => {
    if (sh.getSheetId() === CANCEL_AUDIT_CONFIG.OBO_SHEET_GID || sh.getName() === CANCEL_AUDIT_CONFIG.OBO_SHEET_NAME) {
      oboSheet = sh;
    }
  });
  if (!oboSheet) return index;

  const rawData = getCachedValues(oboSheet);
  const dispData = getCachedDisplayValues(oboSheet);
  if (dispData.length < 2) return index;

  const headers = dispData[0].map(h => String(h || "").replace(/\r?\n/g, "").trim());
  const findCol = (keywords) => headers.findIndex(h => keywords.some(kw => h === kw || h.includes(kw)));

  const cDate    = findCol(['勤務日', '対象日', '日付']);
  const cName    = findCol(['名前', '医師名', '氏名']);
  const cClinic  = findCol(['クリニック名', '拠点名', '拠点']);
  const cDept    = findCol(['診療科', '科目']);
  const cStart   = findCol(['勤務開始時間', '開始時間']);
  const cEnd     = findCol(['勤務終了時間', '終了時間']);
  const cRange   = findCol(['時間帯', '勤務時間']);
  const cApply   = findCol(['医師シフト応募日時', '応募日時', '応募日', '申込日時', '申込日', '申請日']);
  const cCreated = findCol(['シフト作成日', '作成日時', '作成日', '登録日']);
  const cStatus  = findCol(['対応状況', 'ステータス', '採否', '状態', '勤務種別']);

  if (cDate === -1 || cName === -1 || cClinic === -1) return index;

  for (let i = 1; i < dispData.length; i++) {
    const dRow = dispData[i];
    const rRow = rawData[i] || dRow;

    const statusStr = cStatus !== -1 ? String(dRow[cStatus] || "").trim() : "";
    if (/キャンセル|取消|却下|不採用|辞退|欠勤|有給|有休/.test(statusStr)) continue;

    const workDateObj = parseDateToSafeDateObj(dRow[cDate]);
    if (!workDateObj || workDateObj < scanStartDate) continue;

    const dateStr = toYYYYMMDD(workDateObj);
    const docNorm = normalizeDoctorKeyForCancel_(dRow[cName]);
    const rawClinic = String(dRow[cClinic] || "").trim();
    const clinicKey = toCanonicalClinicKeyForCancel_(rawClinic, normalizeClinic);
    if (!docNorm || !clinicKey) continue;

    let sMin = NaN, eMin = NaN;
    if (cStart !== -1 && cEnd !== -1) {
      sMin = parseTimeToMinutes(dRow[cStart]);
      eMin = parseTimeToMinutes(dRow[cEnd]);
    }
    if ((isNaN(sMin) || isNaN(eMin)) && cRange !== -1) {
      const parsedR = parseCancelTimeRange_(dRow[cRange]);
      if (parsedR) {
        sMin = parsedR.startMin;
        eMin = parsedR.endMin;
      }
    }

    const bands = (!isNaN(sMin) && !isNaN(eMin)) ? extractCancelAuditBands_(sMin, eMin) : ['AM', 'PM', 'NT'];
    const deptRaw = cDept !== -1 ? String(dRow[cDept] || "").trim() : "";
    const normDept = (deptRaw.includes("内科") || rawClinic.includes("内科")) ? "内科" : "小児科";

    let applyTimeInfo = cApply !== -1 ? parseDateTimeInfoForCancel_(rRow[cApply], dRow[cApply]) : null;
    if (!applyTimeInfo && cCreated !== -1) {
      applyTimeInfo = parseDateTimeInfoForCancel_(rRow[cCreated], dRow[cCreated]);
    }

    const key = `${dateStr}_${docNorm}_${clinicKey}`;
    if (!index.has(key)) index.set(key, []);
    index.get(key).push({ bands, normDept, applyTimeInfo, source: '応募シフト' });
  }

  return index;
}

function syncShiftCancelEmailsToSheet_(ssOpt, normalizeClinicOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = setupSheet(ss, CANCEL_AUDIT_CONFIG.SHEET_NAME, CANCEL_AUDIT_CONFIG.HEADERS);

  let normalizeClinic = normalizeClinicOpt;
  if (!normalizeClinic) {
    const LOC_MASTER_ID = '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs';
    normalizeClinic = getCheckerLocationMaster(getCachedSs(LOC_MASTER_ID)).normalize;
  }

  const existingData = sheet.getDataRange().getDisplayValues();
  const existingMsgIds = new Set();
  let maxManageNo = 0;

  for (let i = 1; i < existingData.length; i++) {
    const noVal = parseInt(String(existingData[i][0] || "").replace(/[^\d]/g, ""), 10);
    if (!isNaN(noVal) && noVal > maxManageNo) maxManageNo = noVal;
    const mId = String(existingData[i][7] || "").trim();
    if (mId) existingMsgIds.add(mId);
  }

  const threads = GmailApp.search(CANCEL_AUDIT_CONFIG.GMAIL_QUERY, 0, CANCEL_AUDIT_CONFIG.MAX_THREADS);
  if (!threads || threads.length === 0) return 0;

  const newRows = [];

  for (let t = threads.length - 1; t >= 0; t--) {
    const msgs = threads[t].getMessages();
    for (let m = 0; m < msgs.length; m++) {
      const msg = msgs[m];
      const msgId = msg.getId();
      if (existingMsgIds.has(msgId)) continue;

      const subject = String(msg.getSubject() || "");
      const body = String(msg.getPlainBody() || "");
      if (!isApprovedCancelMail_(subject, body)) continue;

      const parsedItems = parseCancelRecordsFromEmail_(subject, body, msg.getDate(), normalizeClinic);
      if (parsedItems.length === 0) continue;

      const approvedAtStr = Utilities.formatDate(msg.getDate(), "Asia/Tokyo", "yyyy/MM/dd H:mm:ss");
      parsedItems.forEach(item => {
        maxManageNo++;
        newRows.push([
          maxManageNo,
          approvedAtStr,
          item.doctorName,
          item.targetDateStr,
          item.clinicName,
          item.dept,
          item.timeRange,
          msgId
        ]);
      });

      existingMsgIds.add(msgId);
    }
  }

  if (newRows.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    const requiredRows = startRow + newRows.length - 1;
    if (sheet.getMaxRows() < requiredRows) {
      sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
    }
    sheet.getRange(startRow, 1, newRows.length, CANCEL_AUDIT_CONFIG.HEADERS.length).setValues(newRows);
    const cache = getAlertkunRuntimeCache_();
    const cacheKey = `${ss.getId()}_${sheet.getSheetId()}`;
    cache.displayValues.delete(cacheKey);
    cache.rawValues.delete(cacheKey);
    Logger.log(`📩 Gmailから新規シフトキャンセル承認 ${newRows.length} 件を『${CANCEL_AUDIT_CONFIG.SHEET_NAME}』に追記しました。`);
  }

  return newRows.length;
}

function isApprovedCancelMail_(subject, body) {
  const full = `${subject}\n${body}`;
  if (/却下|否認|取り下げ|不承認/.test(subject)) return false;
  return /シフトキャンセル.*承認|キャンセル.*承認|キャンセルを受け付け|キャンセルが完了|シフトのキャンセルを承り/.test(full);
}

function parseCancelRecordsFromEmail_(subject, body, msgDate, normalizeClinic) {
  const cleanBody = String(body || "").replace(/\r\n|\r/g, "\n");

  let doctorName = "";
  const docLabelMatch = cleanBody.match(/(?:医師名|氏名|申請者|対象医師|ドクター名)\s*[：:]\s*([^\n（\(様先生]+)/);
  if (docLabelMatch) {
    doctorName = docLabelMatch[1].replace(/[\s\u3000]+/g, "").trim();
  } else {
    const honorificMatch = `${subject}\n${cleanBody}`.match(/([一-龠々ヶケ﨑嵜髙瀧泷邊邉齋齊澤廣國嶋嶌栁濱櫻眞惠ァ-ヶー]{2,8})\s*先生/);
    if (honorificMatch) doctorName = honorificMatch[1].trim();
  }
  if (!doctorName) return [];

  const results = [];
  const baseYear = msgDate ? msgDate.getFullYear() : new Date().getFullYear();
  const baseMonth = msgDate ? (msgDate.getMonth() + 1) : (new Date().getMonth() + 1);
  const toYmd = (y, m, d) => `${y}/${String(m).padStart(2, '0')}/${String(d).padStart(2, '0')}`;

  const dateLabelMatch   = cleanBody.match(/(?:キャンセル対象日|対象日|勤務日|日付|日時)\s*[：:]\s*([^\n]+)/);
  const clinicLabelMatch = cleanBody.match(/(?:拠点名|クリニック名|クリニック|勤務先|施設名)\s*[：:]\s*([^\n]+)/);
  const deptLabelMatch   = cleanBody.match(/(?:診療科|科目)\s*[：:]\s*([^\n]+)/);
  const timeLabelMatch   = cleanBody.match(/(?:時間帯|勤務時間|対象時間|時間)\s*[：:]\s*(\d{1,2}:\d{2}\s*[\-〜～~]\s*\d{1,2}:\d{2})/);

  if (dateLabelMatch) {
    const dObj = parseDateFromTextWithBaseYear_(dateLabelMatch[1], baseYear, baseMonth);
    if (dObj) {
      const rawC = clinicLabelMatch ? clinicLabelMatch[1].trim() : "";
      const cleanC = formatCancelClinicName_(rawC, normalizeClinic);
      const dept = deptLabelMatch
        ? (deptLabelMatch[1].includes("内科") ? "内科" : "小児科")
        : (rawC.includes("内科") ? "内科" : "小児科");
      const parsedT = parseCancelTimeRange_(timeLabelMatch ? timeLabelMatch[1] : dateLabelMatch[1]);

      results.push({
        doctorName,
        targetDateStr: toYYYYMMDD(dObj),
        clinicName: cleanC,
        dept,
        timeRange: parsedT ? parsedT.normLabel : ""
      });
      return results;
    }
  }

  cleanBody.split("\n").forEach(line => {
    const tm = line.match(/(\d{1,2}:\d{2}\s*[\-〜～~]\s*\d{1,2}:\d{2})/);
    const dObj = parseDateFromTextWithBaseYear_(line, baseYear, baseMonth);
    if (!dObj || !tm) return;

    const parsedT = parseCancelTimeRange_(tm[1]);
    const dept = line.includes("内科") ? "内科" : "小児科";
    const strippedLine = line
      .replace(/(\d{4}[\/\-年])?\d{1,2}[\/\-月]\d{1,2}日?\s*([\(（][日月火水木金土][\)）])?/g, " ")
      .replace(/\d{1,2}:\d{2}\s*[\-〜～~]\s*\d{1,2}:\d{2}/g, " ")
      .replace(/[・■◆▶【】\[\]：:]/g, " ")
      .trim();

    const cleanC = formatCancelClinicName_(strippedLine, normalizeClinic);
    if (cleanC) {
      results.push({
        doctorName,
        targetDateStr: toYmd(dObj.getFullYear(), dObj.getMonth() + 1, dObj.getDate()),
        clinicName: cleanC,
        dept,
        timeRange: parsedT ? parsedT.normLabel : ""
      });
    }
  });

  return results;
}

function parseDateFromTextWithBaseYear_(text, baseYear, baseMonth) {
  const s = String(text || "");
  const full = s.match(/(\d{4})\s*[\/\-年]\s*(\d{1,2})\s*[\/\-月]\s*(\d{1,2})/);
  if (full) return new Date(Number(full[1]), Number(full[2]) - 1, Number(full[3]));

  const md = s.match(/(\d{1,2})\s*[\/月]\s*(\d{1,2})/);
  if (md) {
    const m = Number(md[1]), d = Number(md[2]);
    const y = (baseMonth >= 10 && m <= 3) ? baseYear + 1 : baseYear;
    return new Date(y, m - 1, d);
  }
  return null;
}

function formatCancelClinicName_(rawText, normalizeClinic) {
  const raw = String(rawText || "")
    .replace(/キャップスクリニック|CAPSクリニック|クリニック/gi, "")
    .replace(/[（\(][^）\)]*(?:小児科|内科)[^）\)]*[）\)]/g, "")
    .replace(/小児科|内科/g, "")
    .replace(/[\s\u3000]+/g, "")
    .trim();
  if (!raw) return "";
  const norm = normalizeClinic ? normalizeClinic(raw) : raw;
  return String(norm || raw).replace(/^キャップスクリニック/, "");
}
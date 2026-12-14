/**
 * ============================================================================
 * 🩺 緊急診断＆検証デバッグスクリプト（完全非破壊・読取専用）
 * 1. debugDiagnoseSlackAndTransfer()
 *    ・Slack設定確認・トリガー確認・アラートシート状態確認
 *    ・15:00-18:00勤務後に連続して18:00-21:00で他拠点勤務するケースの検知テスト
 * 2. debugVerifyAllClinicIdentifications()
 *    ・拠点名・住所 100%特定検証デバッグ（既存機能維持）
 * ============================================================================
 */

function debugDiagnoseSlackAndTransfer() {
  // ★Slackへ実際にテスト通知を1通送って疎通確認したい場合は true にして実行してください
  const SEND_TEST_SLACK = false;

  const startTime = Date.now();
  Logger.log("=== 🩺 1. Slack通知設定 ＆ 15-18⇒18-21他拠点連続 診断 開始 ===");

  if (typeof clearCheckerRuntimeCache === "function") {
    clearCheckerRuntimeCache();
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 【診断 A】トリガー確認
  Logger.log("\n------------------------------------------------------------");
  Logger.log("⏰ 【診断 A】現在のプロジェクトのトリガー登録状況");
  Logger.log("------------------------------------------------------------");
  try {
    const triggers = ScriptApp.getProjectTriggers();
    if (triggers.length === 0) {
      Logger.log("🚨 登録されているトリガーが【0件】です。（別アカウントで設定されている可能性があります）");
    } else {
      triggers.forEach((t, idx) => {
        Logger.log(`  [${idx + 1}] 関数: ${t.getHandlerFunction()} | 種別: ${t.getTriggerSource()} / ${t.getEventType()}`);
      });
    }
  } catch (e) {
    Logger.log("⚠️ トリガー一覧の取得に失敗: " + e.message);
  }

  // 【診断 B】Slack Webhook URL 確認
  Logger.log("\n------------------------------------------------------------");
  Logger.log("💬 【診断 B】Slack通知設定（SLACK_WEBHOOK_URL）確認");
  Logger.log("------------------------------------------------------------");
  const webhookUrl = String(PropertiesService.getScriptProperties().getProperty('SLACK_WEBHOOK_URL') || "").trim();
  if (!webhookUrl) {
    Logger.log("🚨 スクリプトプロパティに SLACK_WEBHOOK_URL が設定されていません。");
  } else {
    const maskedUrl = webhookUrl.slice(0, 38) + "..." + webhookUrl.slice(-6);
    Logger.log(`✅ SLACK_WEBHOOK_URL を確認しました: ${maskedUrl}`);
    if (SEND_TEST_SLACK && typeof sendSlackAlert === "function") {
      sendSlackAlert(1, { "デバッグ疎通テスト": 1 }, ss.getUrl(), []);
    }
  }

  // 【診断 C】アラートリスト残存データ確認
  Logger.log("\n------------------------------------------------------------");
  Logger.log("📊 【診断 C】現在の『アラートリスト』シート残存データ確認");
  Logger.log("------------------------------------------------------------");
  const alertSheet = ss.getSheetByName("アラートリスト");
  if (!alertSheet) {
    Logger.log("⚠️ 『アラートリスト』シートが存在しません。");
  } else {
    const lastRow = alertSheet.getLastRow();
    let validUidCount = 0;
    const breakdown = {};
    if (lastRow > 1) {
      const rows = alertSheet.getRange(2, 1, lastRow - 1, 12).getValues();
      rows.forEach(r => {
        const item = String(r[1] || "").trim();
        const uid = String(r[11] || "").trim();
        if (uid) {
          validUidCount++;
          breakdown[item || "(項目空欄)"] = (breakdown[item || "(項目空欄)"] || 0) + 1;
        }
      });
    }
    Logger.log(`  ・シート最終行: ${lastRow}行 / Slack集計対象(L列キーあり): ${validUidCount}件`);
    if (validUidCount > 0) {
      Logger.log(`  ・現在の内訳: ${JSON.stringify(breakdown)}`);
    }
  }

  // 【診断 D】15:00-18:00 ➔ 18:00-21:00 他拠点連続勤務の検知テスト
  Logger.log("\n------------------------------------------------------------");
  Logger.log("🚃 【診断 D】15:00-18:00 ➔ 18:00-21:00 他拠点連続勤務 検証");
  Logger.log("------------------------------------------------------------");

  const PASTE_MASTER_ID = '1cbeXWojsxNMhQUo1c6VflF5hLUJUyfuOXCFbGP5jJEA';
  const SHIFT_MASTER_ID = '1LFVmqwJU-WQbNOuSai8k72bSK790Eq_lBZeNKmYu8co';
  const LOC_MASTER_ID   = '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs';

  const pasteSs = getCachedSs(PASTE_MASTER_ID);
  const shiftSs = getCachedSs(SHIFT_MASTER_ID);
  const locSs   = getCachedSs(LOC_MASTER_ID);
  const locMaster = getCheckerLocationMaster(locSs);

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const currentMonthStart = new Date(today.getFullYear(), today.getMonth(), 1);
  const thresholdDate = new Date(today.getFullYear(), today.getMonth() + 2, 1);

  const toPhysicalSiteKey = (normClinic) => String(normClinic || "")
    .replace(/キャップスクリニック|CAPSクリニック|CAPS|クリニック/gi, "")
    .replace(/[【】\(（][^【】\(（\)）]*(?:小児科|内科)[^【】\(（\)）]*[\)）]/g, "")
    .replace(/一般内科|小児科|内科/g, "")
    .replace(/[\s\u3000【】]+/g, "")
    .replace(/[ヶｹ]/g, "ケ")
    .trim();

  const byDateDoc = new Map();

  const collect = (sheet, sourceName) => {
    if (!sheet) return;
    const data = getCachedDisplayValues(sheet);
    if (data.length < 2) return;
    const cols = getColumnIndices(data[0], ['医籍番号', '名前', 'クリニック名', '診療科', '勤務種別', '勤務日', '勤務開始時間', '勤務終了時間']);

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dateObj = parseDateToSafeDateObj(row[cols['勤務日']]);
      if (!dateObj || dateObj < currentMonthStart) continue;

      if (sourceName === "実績") {
        if (dateObj < currentMonthStart || dateObj >= thresholdDate) continue;
      } else if (sourceName === "確定") {
        if (dateObj >= currentMonthStart && dateObj < thresholdDate) continue;
      }

      const rawClinic = String(row[cols['クリニック名']] || "").trim();
      const workType = cols['勤務種別'] !== -1 ? String(row[cols['勤務種別']] || "").trim() : "";
      const docRaw = String(row[cols['名前']] || "").trim();
      const docClean = docRaw.replace(/\s+/g, '');
      const docId = cols['医籍番号'] !== -1 ? String(row[cols['医籍番号']] || "").trim() : "";
      if (!rawClinic || !docClean || docClean.includes("休館")) continue;
      if (/有給|有休|欠勤|バックアップ|院外勤務|嘱託医|医師会|休館/.test(rawClinic) || /有給|有休|欠勤/.test(workType)) continue;

      const normClinic = locMaster.normalize(rawClinic);
      const startStr = String(row[cols['勤務開始時間']] || "").trim();
      const endStr = String(row[cols['勤務終了時間']] || "").trim();
      const startMin = parseTimeToMinutes(startStr);
      let endMin = parseTimeToMinutes(endStr);
      if (isNaN(startMin) || isNaN(endMin)) continue;
      if (endMin < startMin && endMin !== 0) endMin += 24 * 60;

      const dateStr = toYYYYMMDD(dateObj);
      const idKey = docId ? `ID_${docId}` : `NAME_${docClean}`;
      const key = `${dateStr}_${idKey}`;
      if (!byDateDoc.has(key)) byDateDoc.set(key, []);
      byDateDoc.get(key).push({
        sourceName,
        dateStr,
        docRaw,
        docClean,
        normClinic,
        siteKey: toPhysicalSiteKey(normClinic),
        startStr,
        endStr,
        startMin,
        endMin
      });
    }
  };

  collect(pasteSs.getSheetByName("貼付用"), "実績");
  collect(shiftSs.getSheetByName("確定シフト"), "確定");

  const detected = [];
  byDateDoc.forEach(list => {
    if (list.length < 2) return;
    list.sort((a, b) => (a.startMin - b.startMin) || (a.endMin - b.endMin));
    for (let i = 0; i < list.length; i++) {
      for (let j = i + 1; j < list.length; j++) {
        const s1 = list[i], s2 = list[j];
        if (s1.siteKey === s2.siteKey && s1.startMin === s2.startMin && s1.endMin === s2.endMin) continue;
        const gap = s2.startMin - s1.endMin;
        const diffSite = s1.siteKey !== s2.siteKey;

        if (gap < 0) {
          detected.push(`  🚨 [時間重複] ${s1.dateStr} | ${s1.docRaw} | ①${s1.normClinic}(${s1.startStr}-${s1.endStr}) ⇔ ②${s2.normClinic}(${s2.startStr}-${s2.endStr}) [${s1.sourceName}]`);
        } else if (
          diffSite &&
          s1.endMin >= 17 * 60 + 45 && s1.endMin <= 18 * 60 + 15 &&
          s2.startMin >= 17 * 60 + 45 && s2.startMin <= 18 * 60 + 15 &&
          gap <= 15
        ) {
          detected.push(`  🚨 [15-18⇒18-21他拠点連続] ${s1.dateStr} | ${s1.docRaw} | ①${s1.normClinic}(${s1.startStr}-${s1.endStr}) ➔ ②${s2.normClinic}(${s2.startStr}-${s2.endStr}) [${s1.sourceName}]`);
        }
      }
    }
  });

  if (detected.length === 0) {
    Logger.log("ℹ️ 該当はありませんでした。");
  } else {
    Logger.log(`🎯 検知件数: ${detected.length} 件:`);
    detected.sort().forEach(line => Logger.log(line));
  }

  Logger.log(`\n=== 🏁 診断完了 (${((Date.now() - startTime) / 1000).toFixed(2)}秒) ===`);
}

/**
 * ============================================================================
 * 🔍 拠点名・住所 100%特定検証デバッグスクリプト（既存機能維持）
 * ============================================================================
 */
function debugVerifyAllClinicIdentifications() {
  const startTime = Date.now();
  Logger.log("=== 🔍 拠点名・住所 100%特定検証デバッグ 開始 ===");

  if (typeof clearCheckerRuntimeCache === "function") {
    clearCheckerRuntimeCache();
  }

  const PASTE_MASTER_ID   = '1cbeXWojsxNMhQUo1c6VflF5hLUJUyfuOXCFbGP5jJEA';
  const SHIFT_MASTER_ID   = '1LFVmqwJU-WQbNOuSai8k72bSK790Eq_lBZeNKmYu8co';
  const LOC_MASTER_ID     = '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs';
  const RECRUIT_MASTER_ID = '1NfSmzERA-ee-8ToDYSwL_PYkxvMSxRv5Y_CehfeAQcQ';

  const locSs     = getCachedSs(LOC_MASTER_ID);
  const recruitSs = getCachedSs(RECRUIT_MASTER_ID);
  const pasteSs   = getCachedSs(PASTE_MASTER_ID);
  const shiftSs   = getCachedSs(SHIFT_MASTER_ID);

  const EXCLUDED_NON_CLINICS = [
    '院外勤務', '嘱託医業務', '医師会業務', 'バックアップ', '有給', '有休', '欠勤', '休館'
  ];
  const isExcludedTask = (raw) => {
    const s = String(raw || '').trim();
    return EXCLUDED_NON_CLINICS.some(ex => s.includes(ex));
  };

  const alertkunEngine = buildPhase4ClinicIdentifier_(locSs, EXCLUDED_NON_CLINICS);

  const extractTownM3Style = (rawAddr) => {
    if (!rawAddr) return '';
    let s = String(rawAddr)
      .replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
      .replace(/[\s ]+/g, '');
    const m = s.match(/^([^\d\-ー−―‐ｰ]+)/);
    let town = m ? m[1] : s;
    const chomeMatch = s.match(/^([^\d\-ー−―‐ｰ]+?[一二三四五六七八九十]+丁目)/);
    if (chomeMatch) {
      town = chomeMatch[1];
    } else {
      town = town.replace(/[一二三四五六七八九十]+$/, '');
    }
    return town;
  };

  Logger.log("\n------------------------------------------------------------");
  Logger.log("📋 【TEST 1】拠点マスタ全行の住所登録 ＆ M3住所逆引きテスト");
  Logger.log("------------------------------------------------------------");

  const locSheet = locSs.getSheetByName("拠点名");
  const locData = getCachedDisplayValues(locSheet);
  const locHeaders = locData[0].map(h => String(h).replace(/[\s ]+/g, ''));
  const idxFormal = locHeaders.indexOf("正規記載");
  const idxStatus = locHeaders.indexOf("システム反映");
  const idxAddr   = locHeaders.findIndex(h => h.includes("住所"));

  const saiyokunMap = [];
  let masterCount = 0;
  const missingAddrClinics = [];
  const reverseMismatchClinics = [];

  for (let i = 1; i < locData.length; i++) {
    const formal = String(locData[i][idxFormal] || "").replace(/[\s ]+/g, "");
    if (!formal || isExcludedTask(formal)) continue;
    masterCount++;

    const sysStatus = idxStatus !== -1 ? String(locData[i][idxStatus]).trim() : "";
    const rawAddr   = idxAddr !== -1 ? String(locData[i][idxAddr]).trim() : "";

    const townName = extractTownM3Style(rawAddr);
    const townWithoutChome = townName.replace(/[一二三四五六七八九十]+丁目$/, '');
    saiyokunMap.push({
      clinicName: formal.replace(/キャップスクリニック/g, ''),
      rawAddr,
      townName,
      townWithoutChome
    });

    if (!rawAddr) {
      missingAddrClinics.push(`${formal} (システム反映:${sysStatus || '未設定'})`);
      continue;
    }

    const resFull = alertkunEngine.identifyClinic(rawAddr);
    const m3SimulatedInput = rawAddr.replace(/\d.*$/, '').trim() + '（小児科）';
    const resM3Sim = alertkunEngine.identifyClinic(m3SimulatedInput);

    if (!resFull.resolved || resFull.formal !== formal || !resM3Sim.resolved || resM3Sim.formal !== formal) {
      reverseMismatchClinics.push(
        `  ⚠️ 拠点[${formal}] 住所[${rawAddr}]\n` +
        `     ・フル住所判定 -> ${resFull.formal} (resolved:${resFull.resolved})\n` +
        `     ・M3模擬[${m3SimulatedInput}] -> ${resM3Sim.formal} (resolved:${resM3Sim.resolved})`
      );
    }
  }

  const convertBySaiyokunM3 = (rawAddr) => {
    const addr = String(rawAddr || '').trim();
    const cleanAddr = addr.replace(/[（(][^）)]*(内科|小児科)[^）)]*[）)]/g, '').trim();
    const inputTown = extractTownM3Style(cleanAddr);
    const inputTownNoChome = inputTown.replace(/[一二三四五六七八九十]+丁目$/, '');

    const sortedByTown = [...saiyokunMap].sort((a, b) => b.townName.length - a.townName.length);
    for (const item of sortedByTown) {
      if (!item.townName || item.townName.length < 3) continue;
      if (inputTown.includes(item.townName) || item.townName.includes(inputTown)) return item.clinicName;
    }
    const sortedByNoChome = [...saiyokunMap].sort((a, b) => b.townWithoutChome.length - a.townWithoutChome.length);
    for (const item of sortedByNoChome) {
      if (!item.townWithoutChome || item.townWithoutChome.length < 3) continue;
      if (inputTownNoChome.includes(item.townWithoutChome) || item.townWithoutChome.includes(inputTownNoChome)) return item.clinicName;
    }
    const sortedByName = [...saiyokunMap].sort((a, b) => b.clinicName.length - a.clinicName.length);
    for (const item of sortedByName) {
      if (item.clinicName && item.clinicName.length >= 2 && cleanAddr.includes(item.clinicName)) return item.clinicName;
    }
    return null;
  };

  Logger.log(`✅ マスタ登録拠点数: ${masterCount} 拠点`);
  if (missingAddrClinics.length === 0) {
    Logger.log(`✅ 住所空欄の拠点: 0 件（全拠点に住所が登録されています）`);
  } else {
    Logger.log(`⚠️ 住所空欄の拠点 (${missingAddrClinics.length}件): ${missingAddrClinics.join(", ")}`);
  }

  if (reverseMismatchClinics.length === 0) {
    Logger.log(`✅ フル住所＆M3町名形式からの自己逆引き: 全拠点 100% 一致！`);
  } else {
    Logger.log(`🚨 住所逆引きで不一致または曖昧になった拠点 (${reverseMismatchClinics.length}件):`);
    reverseMismatchClinics.forEach(msg => Logger.log(msg));
  }

  const inspectSheetClinicColumn = (label, sheet, targetColKeywords) => {
    if (!sheet) {
      Logger.log(`⚠️ [${label}] シートが見つかりません`);
      return;
    }
    const data = getCachedDisplayValues(sheet);
    if (data.length < 2) {
      Logger.log(`ℹ️ [${label}] データ行なし`);
      return;
    }

    const headers = data[0].map(h => String(h).replace(/\r?\n/g, '').trim());
    let colIdx = -1;
    for (const kw of targetColKeywords) {
      colIdx = headers.findIndex(h => h === kw || h.includes(kw));
      if (colIdx !== -1) break;
    }
    if (colIdx === -1) {
      Logger.log(`⚠️ [${label}] 拠点列が見つかりません`);
      return;
    }

    const uniqueRawCounts = new Map();
    let totalValidRows = 0;

    for (let r = 1; r < data.length; r++) {
      const rawVal = String(data[r][colIdx] || "").trim();
      if (!rawVal || isExcludedTask(rawVal)) continue;
      totalValidRows++;
      if (!uniqueRawCounts.has(rawVal)) {
        uniqueRawCounts.set(rawVal, { count: 1, sampleRow: r + 1 });
      } else {
        uniqueRawCounts.get(rawVal).count++;
      }
    }

    const resolvedSamples = [];
    const unresolvedList = [];
    const engineDiffList = [];

    for (const [rawVal, info] of uniqueRawCounts.entries()) {
      const res = alertkunEngine.identifyClinic(rawVal);
      if (!res.resolved) {
        unresolvedList.push(`  ❌ 未特定: "${rawVal}" (${info.count}行, 例:行${info.sampleRow})`);
      } else {
        if (rawVal.replace(/[\s ]+/g, '') !== res.formal) {
          resolvedSamples.push({ raw: rawVal, formal: res.formal, count: info.count });
        }
        if (/[都道府県市区町村]/.test(rawVal) && !rawVal.includes('千葉ニュータウン')) {
          const saiyoConverted = convertBySaiyokunM3(rawVal);
          if (!saiyoConverted || saiyoConverted !== res.formal) {
            engineDiffList.push(`  ⚡ エンジン差: "${rawVal}" -> Alertkun:[${res.formal}] / saiyokun(1-B1):[${saiyoConverted || '変換不可'}]`);
          }
        }
      }
    }

    Logger.log(`\n------------------------------------------------------------`);
    Logger.log(`📂 【${label}】 対象行数: ${totalValidRows} 行 （ユニーク表記: ${uniqueRawCounts.size} パターン）`);
    Logger.log(`------------------------------------------------------------`);

    if (unresolvedList.length === 0) {
      Logger.log(`🎉 特定率 100%！（全 ${uniqueRawCounts.size} パターンすべて正規拠点に同定成功）`);
    } else {
      Logger.log(`🚨 未特定の表記が ${unresolvedList.length} パターンありました:`);
      unresolvedList.forEach(line => Logger.log(line));
    }

    if (resolvedSamples.length > 0) {
      resolvedSamples.sort((a, b) => b.count - a.count);
      const showLimit = Math.min(resolvedSamples.length, 30);
      Logger.log(`🔎 表記揺れ・住所からの変換実例（全${resolvedSamples.length}パターン中 上位${showLimit}件）:`);
      resolvedSamples.slice(0, showLimit).forEach(s => {
        Logger.log(`   ・"${s.raw}"  ==>  【${s.formal}】 (${s.count}件)`);
      });
    }

    if (engineDiffList.length > 0) {
      Logger.log(`💡 参考：saiyokun(1-B1)の簡易町名変換と差が出た住所表記 (${engineDiffList.length}件):`);
      engineDiffList.forEach(d => Logger.log(d));
    }
  };

  let saiyoArchiveSheet = null;
  recruitSs.getSheets().forEach(s => {
    if (s.getSheetId() == '1155146432' || s.getName().includes("処理済み")) saiyoArchiveSheet = s;
  });
  inspectSheetClinicColumn("採用くん：処理済みシート（全履歴）", saiyoArchiveSheet, ["拠点名", "拠点"]);
  inspectSheetClinicColumn("採用くん：紹介会社進捗シート", recruitSs.getSheetByName("紹介会社進捗"), ["拠点名", "拠点"]);

  inspectSheetClinicColumn("貼付マスタ：貼付用（実績）", pasteSs.getSheetByName("貼付用"), ["クリニック名", "拠点名"]);
  inspectSheetClinicColumn("シフトマスタ：確定シフト", shiftSs.getSheetByName("確定シフト"), ["クリニック名", "拠点名"]);
  inspectSheetClinicColumn("シフトマスタ：応募シフト", shiftSs.getSheetByName("応募シフト"), ["クリニック名", "拠点名"]);
  inspectSheetClinicColumn("シフトマスタ：募集シフト", shiftSs.getSheetByName("募集シフト"), ["クリニック名", "拠点名"]);

  const sec = ((Date.now() - startTime) / 1000).toFixed(2);
  Logger.log(`\n=== 🏁 拠点名・住所 特定検証完了（所要時間: ${sec}秒） ===`);
}
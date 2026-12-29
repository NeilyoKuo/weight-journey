/**
 * Google Apps Script — 每日紀錄雙向同步 API（供 weight-journey 網頁使用）
 *
 * 啟用步驟：
 * 1. 開啟 Google 試算表「每日紀錄」→ 上方選單「擴充功能」→「Apps Script」
 * 2. 刪除編輯器中原本的程式碼，完整貼上本檔案內容並儲存
 * 3. （選填）修改下方 SECRET_TOKEN 成您自己的簡短密碼（留空表示不啟用密碼驗證）
 * 4. 點右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人（含匿名使用者）
 * 5. 點「部署」並授權後，複製產生的「網頁應用程式網址」（結尾為 /exec）
 * 6. 貼到 https://neilyokuo.github.io/weight-journey/ 的「試算表同步設定」即可！
 */

const SHEET_NAME = "工作表1";
const START_DATE_ISO = "2025-10-13"; // Day 1 對應日期
const SECRET_TOKEN = ""; // 選填：可設一組自訂密鑰，例如 "my2026key"

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkToken(token) {
  if (!SECRET_TOKEN) return true;
  return String(token || "").trim() === SECRET_TOKEN;
}

function getTargetSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function parseWeight(s) {
  if (s === null || s === undefined || s === "") return null;
  const m = String(s).match(/(\d{2,3}(?:\.\d+)?)/);
  if (!m) return null;
  const v = parseFloat(m[1]);
  return v >= 35 && v <= 150 ? v : null;
}

function parseDose(s) {
  if (s === null || s === undefined || s === "") return null;
  const m = String(s).match(/(\d+(?:\.\d+)?)/);
  if (!m) return null;
  const v = parseFloat(m[1]);
  return v <= 20 ? v : null;
}

function parseWater(s) {
  if (s === null || s === undefined || s === "") return null;
  const nums = String(s).match(/\d{3,4}/g);
  if (!nums || !nums.length) return null;
  const sum = nums.reduce((a, b) => a + Number(b), 0);
  return Math.round(sum / nums.length);
}

function dayToIso(dayNum) {
  const parts = START_DATE_ISO.split("-").map(Number);
  const d = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + (dayNum - 1)));
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const dd = String(d.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${dd}`;
}

function isoToDay(iso) {
  const p1 = START_DATE_ISO.split("-").map(Number);
  const p2 = String(iso).split("-").map(Number);
  const t1 = Date.UTC(p1[0], p1[1] - 1, p1[2]);
  const t2 = Date.UTC(p2[0], p2[1] - 1, p2[2]);
  return Math.round((t2 - t1) / 86400000) + 1;
}

function doGet(e) {
  try {
    const token = e && e.parameter ? e.parameter.token : "";
    if (!checkToken(token)) {
      return jsonOut({ ok: false, error: "密鑰驗證失敗" });
    }
    const sheet = getTargetSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return jsonOut({ ok: true, records: [] });

    const values = sheet.getRange(2, 1, lastRow - 1, 13).getDisplayValues();
    const records = [];
    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      const dayStr = String(r[0] || "").trim();
      if (!/^\d+$/.test(dayStr)) continue;
      const dayNum = parseInt(dayStr, 10);
      const w = parseWeight(r[4]);
      const dose = parseDose(r[3]);
      const water = parseWater(r[9]);
      const exStr = String(r[10] || "").trim();
      const hasEx = exStr !== "" && !["無", "-", "0", "無運動", "休息"].includes(exStr);
      const bStr = String(r[11] || "").trim().toUpperCase();
      const bowel = bStr.startsWith("Y") ? "Y" : (bStr.startsWith("N") ? "N" : "");

      // Skip trailing empty future template rows
      if (w === null && dose === null && water === null && !hasEx && !bowel) continue;

      records.push([dayNum, dayToIso(dayNum), w, dose, water, hasEx ? 1 : 0, bowel]);
    }
    return jsonOut({ ok: true, records: records, updatedAt: new Date().toISOString() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (!checkToken(body.token)) {
      return jsonOut({ ok: false, error: "密鑰驗證失敗" });
    }
    const iso = String(body.date || "").trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) {
      return jsonOut({ ok: false, error: "日期格式需為 YYYY-MM-DD" });
    }
    const dayNum = isoToDay(iso);
    if (dayNum < 1) {
      return jsonOut({ ok: false, error: "日期不可早於 " + START_DATE_ISO });
    }

    const sheet = getTargetSheet();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    if (lastRow >= 2) {
      const colA = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < colA.length; i++) {
        if (String(colA[i][0]).trim() === String(dayNum)) {
          targetRow = i + 2;
          break;
        }
      }
    }

    const md = `${Number(iso.slice(5, 7))}/${Number(iso.slice(8, 10))}`;
    if (targetRow === -1) {
      targetRow = lastRow + 1;
      sheet.getRange(targetRow, 1, 1, 2).setValues([[dayNum, md]]);
    }

    // Write Dose (Col D = 4) if provided
    if (body.dose !== null && body.dose !== undefined && body.dose !== "") {
      sheet.getRange(targetRow, 4).setValue(Number(body.dose));
    }
    // Write Weight (Col E = 5) and compute delta (Col F = 6)
    if (body.weight !== null && body.weight !== undefined && body.weight !== "") {
      const w = Number(body.weight);
      sheet.getRange(targetRow, 5).setValue(w);
      // Find previous valid weight
      if (targetRow > 2) {
        const prevVals = sheet.getRange(2, 5, targetRow - 2, 1).getDisplayValues();
        for (let j = prevVals.length - 1; j >= 0; j--) {
          const pw = parseWeight(prevVals[j][0]);
          if (pw !== null) {
            sheet.getRange(targetRow, 6).setValue(+(w - pw).toFixed(1));
            break;
          }
        }
      }
    }
    // Write Water (Col J = 10)
    if (body.water !== null && body.water !== undefined && body.water !== "") {
      sheet.getRange(targetRow, 10).setValue(Number(body.water));
    }
    // Write Exercise (Col K = 11)
    if (body.exercise === 1 || body.exercise === true) {
      sheet.getRange(targetRow, 11).setValue(body.exNote ? String(body.exNote) : "有運動");
    } else if (body.exercise === 0 || body.exercise === false) {
      sheet.getRange(targetRow, 11).setValue("無");
    }
    // Write Bowel (Col L = 12)
    if (body.bowel === "Y" || body.bowel === "N") {
      sheet.getRange(targetRow, 12).setValue(body.bowel);
    }

    return jsonOut({ ok: true, day: dayNum, date: iso, row: targetRow });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

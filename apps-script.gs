/**
 * 一鍋三饗 旗艦店｜員工活動速查表 — Google 試算表雙向同步 API (Apps Script)
 *
 * 部署步驟：
 * 1. 開啟試算表「一鍋三饗 旗艦店｜員工活動速查表」
 * 2. 上方選單點「擴充功能」→「Apps Script」
 * 3. 刪除編輯器原本內容，完整貼上本檔案程式碼並按儲存
 * 4. 右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 按「部署」並完成權限授權，複製產生的「網頁應用程式網址 (.../exec)」
 */

const ADMIN_PIN = "9003";
const PROMO_SHEET_NAME = "活動清單";
const SETTINGS_SHEET_NAME = "店面設定";
const TIMEZONE = "Asia/Taipei";

const PROMO_HEADERS = [
  "ID",
  "活動名稱",
  "開始日期",
  "結束日期",
  "日期顯示補充",
  "活動分類",
  "活動內容",
  "適用人員",
  "注意事項",
  "可否併用",
  "POS結帳按法",
  "核銷確認方式",
  "外場推薦話術",
  "憑證照片",
  "照片說明",
  "最後更新時間"
];

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDateCell_(val) {
  if (val === null || val === undefined || val === "") return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, "yyyy-MM-dd");
  }
  const s = String(val).trim();
  // 相容 2026/12/31 轉成 2026-12-31
  const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (m) {
    return m[1] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[3]).slice(-2);
  }
  return s;
}

function formatTimestampCell_(val) {
  if (val === null || val === undefined || val === "") return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    return val.toISOString();
  }
  return String(val).trim();
}

function ensureSheets_(ss) {
  let promoSheet = ss.getSheetByName(PROMO_SHEET_NAME);
  if (!promoSheet) {
    promoSheet = ss.insertSheet(PROMO_SHEET_NAME);
    promoSheet.getRange(1, 1, 1, PROMO_HEADERS.length).setValues([PROMO_HEADERS]);
  }
  let settingsSheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SETTINGS_SHEET_NAME);
    settingsSheet.getRange(1, 1, 3, 2).setValues([
      ["項目", "內容"],
      ["店面名稱", "一鍋三饗 旗艦店"],
      ["全店共用鐵則", "全店優惠原則上不併用｜折扣後皆另計原價 10% 服務費｜酒類限滿 18 歲兌換｜遇爭議請直接請值班主管協助"]
    ]);
  }
  return { promoSheet, settingsSheet };
}

function doGet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const { promoSheet, settingsSheet } = ensureSheets_(ss);

    // 讀取店面設定
    let storeName = "一鍋三饗 旗艦店";
    let houseRules = "";
    const settingRows = settingsSheet.getDataRange().getValues();
    for (let i = 1; i < settingRows.length; i++) {
      const key = String(settingRows[i][0] || "").trim();
      const val = String(settingRows[i][1] || "").trim();
      if (key === "店面名稱" && val) storeName = val;
      if (key === "全店共用鐵則") houseRules = val;
    }

    // 讀取活動清單
    const promos = [];
    const lastRow = promoSheet.getLastRow();
    if (lastRow >= 2) {
      const rows = promoSheet.getRange(2, 1, lastRow - 1, PROMO_HEADERS.length).getValues();
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const id = String(r[0] || "").trim();
        const name = String(r[1] || "").trim();
        if (!id && !name) continue;

        promos.push({
          id: id || "sheet-row-" + (i + 2),
          name: name,
          startDate: formatDateCell_(r[2]),
          endDate: formatDateCell_(r[3]),
          dateText: String(r[4] || "").trim(),
          category: String(r[5] || "").trim(),
          content: String(r[6] || "").trim(),
          eligible: String(r[7] || "").trim(),
          notes: String(r[8] || "").trim(),
          stackable: String(r[9] || "待確認").trim() || "待確認",
          posAction: String(r[10] || "").trim(),
          redemption: String(r[11] || "").trim(),
          script: String(r[12] || "").trim(),
          refImage: String(r[13] || "").trim(),
          refImageCaption: String(r[14] || "").trim(),
          updatedAt: formatTimestampCell_(r[15])
        });
      }
    }

    return jsonResponse_({
      ok: true,
      storeName: storeName,
      houseRules: houseRules,
      promos: promos,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: "讀取試算表失敗：" + err.message
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(15000)) {
      return jsonResponse_({ ok: false, error: "目前有其他裝置正在同步，請稍後再試" });
    }

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    if (!raw) {
      return jsonResponse_({ ok: false, error: "未收到資料內容" });
    }

    const payload = JSON.parse(raw);
    if (String(payload.pin || "").trim() !== ADMIN_PIN) {
      return jsonResponse_({ ok: false, error: "管理密碼錯誤，拒絕寫入" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const { promoSheet, settingsSheet } = ensureSheets_(ss);

    // 寫入店面設定
    const storeName = String(payload.storeName || "一鍋三饗 旗艦店").trim() || "一鍋三饗 旗艦店";
    const houseRules = String(payload.houseRules !== undefined ? payload.houseRules : "").trim();
    settingsSheet.getRange(1, 1, 3, 2).setValues([
      ["項目", "內容"],
      ["店面名稱", storeName],
      ["全店共用鐵則", houseRules]
    ]);

    // 寫入活動清單
    const promos = Array.isArray(payload.promos) ? payload.promos : [];
    const values = [];
    for (let i = 0; i < promos.length; i++) {
      const p = promos[i] || {};
      const refImage = String(p.refImage || "").trim();
      if (refImage.length > 49000) {
        return jsonResponse_({
          ok: false,
          error: "活動「" + (p.name || "") + "」的照片超過單一儲存格上限，請重新上傳較小圖片"
        });
      }
      values.push([
        String(p.id || ("promo-" + Date.now() + "-" + i)).trim(),
        String(p.name || "").trim(),
        String(p.startDate || "").trim(),
        String(p.endDate || "").trim(),
        String(p.dateText || "").trim(),
        String(p.category || "").trim(),
        String(p.content || "").trim(),
        String(p.eligible || "").trim(),
        String(p.notes || "").trim(),
        String(p.stackable || "待確認").trim(),
        String(p.posAction || "").trim(),
        String(p.redemption || "").trim(),
        String(p.script || "").trim(),
        refImage,
        String(p.refImageCaption || "").trim(),
        String(p.updatedAt || "").trim()
      ]);
    }

    // 確保標題列存在並寫入資料，清除多餘舊列（保留第 1 列樣式）
    promoSheet.getRange(1, 1, 1, PROMO_HEADERS.length).setValues([PROMO_HEADERS]);
    const prevLastRow = promoSheet.getLastRow();
    if (values.length > 0) {
      const dataRange = promoSheet.getRange(2, 1, values.length, PROMO_HEADERS.length);
      // 日期欄強制純文字，避免自動轉格式
      promoSheet.getRange(2, 3, values.length, 2).setNumberFormat("@");
      dataRange.setValues(values);
    }
    const newLastRow = values.length + 1;
    if (prevLastRow > newLastRow) {
      promoSheet.getRange(newLastRow + 1, 1, prevLastRow - newLastRow, PROMO_HEADERS.length).clearContent();
    }

    return jsonResponse_({
      ok: true,
      count: values.length,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: "寫入試算表失敗：" + err.message
    });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

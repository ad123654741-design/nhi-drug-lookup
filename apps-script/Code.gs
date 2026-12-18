/**
 * 本院藥品 × 健保給付規定雙向查詢系統 — Google Apps Script 後端代理（雙向讀寫）
 *
 * 使用方式（選用，若僅需跨裝置即時「讀取」，直接將 Google Sheet 設為「知道連結的使用者皆可檢視」即可）：
 * 1. 開啟試算表：https://docs.google.com/spreadsheets/d/1nwEFTq2uEreWr48WG9mK0n3rA5BJIyC18va9QHz-WZI/edit
 * 2. 點選上方選單「擴充功能」→「Apps Script」
 * 3. 將本檔案全文貼上並儲存
 * 4. 點選右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我（試算表擁有者）
 *    - 誰可以存取：所有人
 * 5. 複製部署產生的「網頁應用程式網址（/exec）」，貼至網頁「匯入 XLS / DOCX」視窗中的「Apps Script 雲端同步網址」欄位即可：
 *    - 試算表維持「私人」權限仍可跨裝置讀取最新資料
 *    - 在網頁端上傳新版 XLS / DOCX 後，可直接一鍵寫回 Google Sheet 供所有裝置同步
 */

const SHEET_DRUGS = "本院藥品清單";
const SHEET_RULES = "健保給付規定";
const SHEET_META  = "維護說明";

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const drugs = readDrugs_(ss);
    const rules = readRules_(ss);
    const meta  = readMeta_(ss);
    return jsonResponse_({
      ok: true,
      updatedAt: meta["資料最後更新日期"] || "",
      sourceMeta: [meta["藥檔來源"], meta["給付規定來源"]].filter(Boolean).join(" / ") || "Google Sheet 雲端資料庫",
      author: meta["製作者"] || "其仁藥師",
      drugs: drugs,
      rules: rules
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || "{}");
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (Array.isArray(payload.drugs) && payload.drugs.length > 0) {
      writeDrugs_(ss, payload.drugs);
    }
    if (Array.isArray(payload.rules) && payload.rules.length > 0) {
      writeRules_(ss, payload.rules);
    }
    updateMeta_(ss, payload);

    return jsonResponse_({
      ok: true,
      drugsCount: Array.isArray(payload.drugs) ? payload.drugs.length : 0,
      rulesCount: Array.isArray(payload.rules) ? payload.rules.length : 0,
      updatedAt: payload.updatedAt || ""
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function readDrugs_(ss) {
  const sh = ss.getSheetByName(SHEET_DRUGS);
  if (!sh) return [];
  const vals = sh.getDataRange().getDisplayValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r[2] && !r[3] && !r[4]) continue;
    out.push({
      code: (r[0] || "").trim(),
      nhi: (r[1] || "").trim(),
      brand: (r[2] || "").trim(),
      mdp: (r[3] || "").trim(),
      generic: (r[4] || "").trim(),
      price: parseFloat(r[5]) || 0,
      unit: (r[6] || "").trim(),
      useNote: (r[7] || "").trim()
    });
  }
  return out;
}

function readRules_(ss) {
  const sh = ss.getSheetByName(SHEET_RULES);
  if (!sh) return [];
  const vals = sh.getDataRange().getDisplayValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r[0]) continue;
    let blocks = [];
    try { blocks = JSON.parse(r[3] || "[]"); } catch (_) {}
    out.push({
      code: (r[0] || "").trim(),
      chapter: (r[1] || "0").trim(),
      title: (r[2] || "").trim(),
      blocks: blocks
    });
  }
  return out;
}

function readMeta_(ss) {
  const sh = ss.getSheetByName(SHEET_META);
  const meta = {};
  if (!sh) return meta;
  const vals = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0]) meta[vals[i][0].trim()] = (vals[i][1] || "").trim();
  }
  return meta;
}

function writeDrugs_(ss, drugs) {
  const sh = ss.getSheetByName(SHEET_DRUGS) || ss.insertSheet(SHEET_DRUGS);
  sh.clearContents();
  const rows = [["藥碼", "藥品健保碼(新藥碼)", "商品名", "螢幕顯示用藥名(MDP)", "學名(成份名)", "健保核可價", "配出數量之最小單位", "使用註記"]];
  for (let i = 0; i < drugs.length; i++) {
    const d = drugs[i];
    rows.push([
      String(d.code || ""),
      String(d.nhi || ""),
      String(d.brand || ""),
      String(d.mdp || ""),
      String(d.generic || ""),
      Number(d.price) || 0,
      String(d.unit || ""),
      String(d.useNote || "")
    ]);
  }
  const range = sh.getRange(1, 1, rows.length, 8);
  sh.getRange(2, 1, Math.max(1, rows.length - 1), 2).setNumberFormat("@");
  range.setValues(rows);
}

function writeRules_(ss, rules) {
  const sh = ss.getSheetByName(SHEET_RULES) || ss.insertSheet(SHEET_RULES);
  sh.clearContents();
  const rows = [["條文編號", "章節", "條文標題", "內容JSON"]];
  for (let i = 0; i < rules.length; i++) {
    const r = rules[i];
    rows.push([
      String(r.code || ""),
      String(r.chapter || "0"),
      String(r.title || ""),
      JSON.stringify(r.blocks || [])
    ]);
  }
  const range = sh.getRange(1, 1, rows.length, 4);
  sh.getRange(2, 1, Math.max(1, rows.length - 1), 2).setNumberFormat("@");
  range.setValues(rows);
}

function updateMeta_(ss, payload) {
  const sh = ss.getSheetByName(SHEET_META) || ss.insertSheet(SHEET_META);
  const nowStr = payload.updatedAt || Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd");
  const rows = [
    ["項目", "內容"],
    ["資料最後更新日期", nowStr],
    ["製作者", "其仁藥師"],
    ["藥檔來源", payload.xlsName || payload.sourceMeta || "網頁匯入更新"],
    ["給付規定來源", payload.docxName || payload.sourceMeta || "網頁匯入更新"],
    ["藥品總筆數", String((payload.drugs || []).length)],
    ["條文總筆數", String((payload.rules || []).length)],
    ["維護說明", "直接於「本院藥品清單」或「健保給付規定」分頁新增或修改資料，並於本頁 B2 更新日期後，重新整理網頁或點選「同步雲端」即可跨裝置同步最新資料。"]
  ];
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

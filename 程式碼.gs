// 蟲誌 BugLog - Google Apps Script 雲端後端（最終完整單檔整合版）
// 整合項目：雲端資料庫讀寫 + Drive 照片上傳 + 每季自動查證更新 + 新增蟲種 AI 自動帶入
// 已修正：BugLog_JSON_DB 大小寫、gemini-3.5-flash-lite 模型、免費層級防 429 保護

const SHEET_NAME = "BugLog_JSON_DB";
const PHOTO_FOLDER = "BugLog_Photos";
const UPDATE_QUEUE_SHEET = "Buglog_Update_Queue";
const GEMINI_MODEL = "gemini-3.5-flash-lite";
const CODE_FENCE = String.fromCharCode(96, 96, 96);

// 備用清單：僅在無法讀取 BugLog_JSON_DB 時使用
const FALLBACK_SPECIES = [
  { id: "sp_metallifer", name: "美他利佛細身鍬形蟲", sci: "Cyclommatus metallifer" },
  { id: "sp_anepsius", name: "大頭細身鍬形蟲", sci: "Cyclommatus speciosus anepsius" },
  { id: "sp_formosanus_d", name: "台灣大鍬形蟲", sci: "Dorcus formosanus" },
  { id: "sp_schenklingi", name: "長角大鍬形蟲", sci: "Dorcus schenklingi" },
  { id: "sp_mniszechi", name: "雞冠細身赤鍬形蟲", sci: "Cyclommatus mniszechi" },
  { id: "sp_motschulskii", name: "高砂鋸鍬形蟲", sci: "Prosopocoilus motschulskii" },
  { id: "sp_antaeus", name: "安達祐實大鍬形蟲", sci: "Dorcus antaeus" },
  { id: "sp_hercules", name: "長戟大兜蟲", sci: "Dynastes hercules" },
  { id: "sp_chalcosoma", name: "南洋大兜蟲", sci: "Chalcosoma chiron" },
  { id: "sp_goliatus", name: "大王花金龜", sci: "Goliathus goliatus" },
  { id: "sp_formosanus_l", name: "台灣深山鍬形蟲", sci: "Lucanus formosanus" },
  { id: "sp_muelleri", name: "彩虹鍬形蟲", sci: "Phalacrognathus muelleri" },
  { id: "sp_cervus", name: "歐洲深山鍬形蟲", sci: "Lucanus cervus" }
];

// ==========================================
// 一、基礎資料庫與照片存取
// ==========================================

function getDbSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["updatedAt", "stateJson"]);
  }
  return sh;
}

function savePhotoToDrive_(base64Str, filename) {
  if (!base64Str || !base64Str.includes("base64,")) return "";
  const parts = base64Str.split("base64,");
  const blob = Utilities.newBlob(
    Utilities.base64Decode(parts[1]),
    "image/jpeg",
    filename || ("bug_" + Date.now() + ".jpg")
  );
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1000";
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getGeminiApiKey_() {
  const rawKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  return rawKey ? rawKey.trim() : "";
}

// ==========================================
// 二、Web App 入口（doGet / doPost）
// ==========================================

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === "getUpdates") {
      return jsonOut_(getPendingUpdatesPayload_());
    }
    const sh = getDbSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return jsonOut_({ ok: true, state: null });
    const raw = sh.getRange(lastRow, 2).getValue();
    return jsonOut_({ ok: true, state: raw ? JSON.parse(raw) : null });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut_({ ok: false, error: "缺少請求內容 (postData)" });
    }
    const body = JSON.parse(e.postData.contents);
    if (body && body.action === "resolveUpdate") {
      return jsonOut_(resolveUpdateStatus_(body.updateId, body.status));
    }
    if (body && body.action === "researchSpecies") {
      return jsonOut_(researchNewSpecies_(body.query));
    }
    let photoUrl = "";
    if (body.photoBase64) {
      photoUrl = savePhotoToDrive_(body.photoBase64, body.photoFilename);
    }
    if (body.state) {
      const sh = getDbSheet_();
      sh.getRange(2, 1, 1, 2).setValues([[new Date().toISOString(), JSON.stringify(body.state)]]);
    }
    return jsonOut_({ ok: true, photoUrl: photoUrl });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

// ==========================================
// 三、每季自動查證更新
// ==========================================

function scheduledMonthlyCheck() {
  const month = new Date().getMonth() + 1;
  if (![1, 4, 7, 10].includes(month)) {
    Logger.log("本月 (" + month + "月) 非季度更新月，略過執行。");
    return;
  }
  runQuarterlyBeetleUpdate(false);
}

function testSingleSpeciesFetch() {
  runQuarterlyBeetleUpdate(true, 1);
}

function runQuarterlyBeetleUpdate(forceRun, maxCount) {
  if (typeof forceRun === "undefined") forceRun = true;
  if (typeof maxCount === "undefined") maxCount = 50;

  const apiKey = getGeminiApiKey_();
  if (!apiKey) {
    throw new Error("找不到 GEMINI_API_KEY，請先至「專案設定 → 指令碼屬性」設定。");
  }

  const startTime = Date.now();
  const quarterTag = getCurrentQuarterTag_();
  const sheet = getOrCreateQueueSheet_();
  const speciesList = loadSpeciesFromMainDB_();
  const existingKeys = getExistingQuarterSpeciesKeys_(sheet, quarterTag);

  let processed = 0;

  for (let i = 0; i < speciesList.length; i++) {
    if (processed >= maxCount) break;
    if (Date.now() - startTime > 270000) {
      Logger.log("已達 4 分半安全時間上限，暫停抓取；再手動執行一次即可從中斷處續抓。");
      break;
    }

    const sp = speciesList[i];
    if (!forceRun && existingKeys.has(String(sp.id))) {
      continue;
    }

    try {
      const result = fetchSpeciesIntelViaGemini_(sp, apiKey);
      const updateId = "UPD_" + quarterTag + "_" + sp.id + "_" + Date.now();

      sheet.appendRow([
        updateId,
        quarterTag,
        sp.id,
        sp.name,
        sp.sci || "",
        result.suggestedRecord || "",
        result.summary || "",
        JSON.stringify(result.articles || []),
        "PENDING",
        new Date().toISOString()
      ]);

      Logger.log("完成抓取：" + sp.name + "（找到 " + (result.articles || []).length + " 篇來源）");
      processed++;

      if (processed < maxCount && i < speciesList.length - 1) {
        Utilities.sleep(5000);
      }
    } catch (err) {
      Logger.log("抓取失敗 [" + sp.name + "]：" + err.message);
      if (String(err.message).includes("HTTP 429")) {
        Logger.log("偵測到配額限制 (HTTP 429)，已自動中止本次執行，避免重複呼叫。");
        break;
      }
      Utilities.sleep(3000);
    }
  }

  Logger.log("本次執行結束，共成功處理 " + processed + " 種。");
}

function fetchSpeciesIntelViaGemini_(sp, apiKey) {
  const url = "https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODEL + ":generateContent?key=" + encodeURIComponent(apiKey);
  const year = new Date().getFullYear();

  const prompt = [
    "你是一位嚴謹的甲蟲分類與飼育資料核對員。請核對以下物種（參考至 " + year + " 年前之已知資料）的飼育紀錄與飼育攻略重點：",
    "中文名：" + sp.name,
    "學名：" + (sp.sci || "請依中文名對應正確學名"),
    "",
    "核對要求：",
    "1. 嚴格核對學名與亞種（切勿混用不同亞種的體長紀錄）。",
    "2. 整理已知的 BE-KUWA 官方飼育紀錄（ギネス）或可信的大型羽化飼育紀錄（單位 mm）。",
    "3. 整理具代表性的飼育重點（溫控、菌瓶/木屑配比、換瓶週期）。",
    "4. 若無確切最新數字，請如實註明「維持原紀錄／查無明確新數據」，絕不捏造年份或數字。",
    "",
    "請僅回覆以下 JSON 格式（用 " + CODE_FENCE + "json 與 " + CODE_FENCE + " 包起來）：",
    CODE_FENCE + "json",
    "{",
    '  "suggestedRecord": "例如：BE-KUWA 飼育紀錄 ♂ XX.Xmm，若無確切新數據請填「維持原紀錄／查無新數據」",',
    '  "summary": "100字以內繁體中文重點摘要，方便飼主審核是否需要更新圖鑑參數"',
    "}",
    CODE_FENCE
  ].join("\n");

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    // 免費層級請保持註解（避免觸發 HTTP 429）；若已於 AI Studio 綁定計費可取消註解啟用即時聯網搜尋：
    // tools: [{ google_search: {} }],
    generationConfig: { temperature: 0.2 }
  };

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() !== 200) {
    throw new Error("HTTP " + res.getResponseCode() + ": " + res.getContentText().slice(0, 300));
  }

  const data = JSON.parse(res.getContentText());
  const candidate = data.candidates && data.candidates[0];
  const rawText = (candidate && candidate.content && candidate.content.parts)
    ? candidate.content.parts.map(function (p) { return p.text || ""; }).join("\n")
    : "";

  let parsed = { suggestedRecord: "", summary: rawText.slice(0, 200) };
  const fenceRegex = new RegExp(CODE_FENCE + "json\\s*([\\s\\S]*?)" + CODE_FENCE, "i");
  const jsonMatch = rawText.match(fenceRegex) || rawText.match(/\{[\s\S]*\}/);
  if (jsonMatch) {
    try {
      parsed = JSON.parse(jsonMatch[1] || jsonMatch[0]);
    } catch (e) {}
  }

  const chunks = (candidate && candidate.groundingMetadata && candidate.groundingMetadata.groundingChunks) || [];
  const articles = [];
  const seenUrls = new Set();

  chunks.forEach(function (c) {
    if (c.web && c.web.uri && !seenUrls.has(c.web.uri)) {
      seenUrls.add(c.web.uri);
      articles.push({
        title: c.web.title || "搜尋參考來源",
        url: c.web.uri
      });
    }
  });

  return {
    suggestedRecord: parsed.suggestedRecord || "",
    summary: parsed.summary || "",
    articles: articles.slice(0, 5)
  };
}

// ==========================================
// 四、新增蟲種時：AI 自動整理並帶入欄位
// ==========================================

function researchNewSpecies_(query) {
  const keyword = String(query || "").trim();
  if (!keyword) return { ok: false, error: "請先輸入昆蟲名稱或學名" };

  const apiKey = getGeminiApiKey_();
  if (!apiKey) return { ok: false, error: "尚未設定 GEMINI_API_KEY" };

  const url = "https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODEL + ":generateContent?key=" + encodeURIComponent(apiKey);

  const prompt = [
    "你是一位專業的甲蟲分類與飼育資料庫編輯。請整理「" + keyword + "」的準確分類與飼育資料。",
    "",
    "填寫規範：",
    "1. 學名須精確核對（若有代表性亞種請標註），jpName 填正確日文片假名。",
    "2. 若建議使用菌瓶（秀珍菌瓶、雲芝菌瓶等），waterCc 填 0；若用發酵木屑，填常見建議加水量數字（純數字）。",
    "3. steps（操作步驟）與 notes（注意事項）每條限 35 字以內，簡潔明瞭，各提供 3 至 4 條。",
    "4. localities 列出 2 至 4 個常見正式產地。",
    "5. record 填已知 BE-KUWA 官方飼育紀錄或可信最大體長（單位 mm），若無確切數據則填「待補充」，切勿捏造。",
    "",
    "請嚴格僅回傳以下 JSON 格式（用 " + CODE_FENCE + "json 與 " + CODE_FENCE + " 包起來）：",
    CODE_FENCE + "json",
    "{",
    '  "name": "繁體中文正式名稱",',
    '  "sci": "拉丁學名",',
    '  "jpName": "日文片假名",',
    '  "group": "鍬形蟲 / 兜蟲 / 花金龜 三選一",',
    '  "substrate": "建議食材（例如：雲芝菌瓶 或 發酵木屑）",',
    '  "waterCc": 0,',
    '  "tempRange": "例如：18-22°C",',
    '  "cycleDays": 90,',
    '  "record": "例如：BE-KUWA 飼育紀錄 ♂ XX.Xmm",',
    '  "localities": ["產地一", "產地二"],',
    '  "steps": ["步驟一", "步驟二", "步驟三"],',
    '  "notes": ["注意事項一", "注意事項二", "注意事項三"]',
    "}",
    CODE_FENCE
  ].join("\n");

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    // 免費層級請保持註解（避免觸發 HTTP 429）；若已於 AI Studio 綁定計費可取消註解啟用即時聯網搜尋：
    // tools: [{ google_search: {} }],
    generationConfig: { temperature: 0.2 }
  };

  try {
    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    if (res.getResponseCode() !== 200) {
      return { ok: false, error: "Gemini API 錯誤 HTTP " + res.getResponseCode() + ": " + res.getContentText().slice(0, 200) };
    }

    const json = JSON.parse(res.getContentText());
    const candidate = json.candidates && json.candidates[0];
    const rawText = (candidate && candidate.content && candidate.content.parts)
      ? candidate.content.parts.map(function (p) { return p.text || ""; }).join("\n")
      : "";

    const fenceRegex = new RegExp(CODE_FENCE + "json\\s*([\\s\\S]*?)" + CODE_FENCE, "i");
    const match = rawText.match(fenceRegex) || rawText.match(/\{[\s\S]*\}/);
    if (!match) return { ok: false, error: "無法解析搜尋回傳的資料格式，請重試" };

    const parsed = JSON.parse(match[1] || match[0]);

    const chunks = (candidate && candidate.groundingMetadata && candidate.groundingMetadata.groundingChunks) || [];
    const articles = [];
    const seen = new Set();
    chunks.forEach(function (c) {
      if (c.web && c.web.uri && !seen.has(c.web.uri)) {
        seen.add(c.web.uri);
        articles.push({
          title: c.web.title || "網路參考來源",
          url: c.web.uri
        });
      }
    });

    parsed.articles = articles.slice(0, 5);
    return { ok: true, data: parsed };
  } catch (err) {
    return { ok: false, error: "搜尋發生錯誤：" + err.message };
  }
}

// ==========================================
// 五、審核佇列與工具函式
// ==========================================

function getPendingUpdatesPayload_() {
  const sheet = getOrCreateQueueSheet_();
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { ok: true, updates: [] };

  const updates = [];
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][8]) === "PENDING") {
      let articles = [];
      try { articles = JSON.parse(rows[r][7] || "[]"); } catch (e) {}
      updates.push({
        updateId: rows[r][0],
        quarter: rows[r][1],
        speciesId: rows[r][2],
        speciesName: rows[r][3],
        scientificName: rows[r][4],
        suggestedRecord: rows[r][5],
        summary: rows[r][6],
        articles: articles,
        status: rows[r][8],
        checkedAt: rows[r][9]
      });
    }
  }
  return { ok: true, updates: updates.reverse() };
}

function resolveUpdateStatus_(updateId, newStatus) {
  const allowed = ["APPROVED", "IGNORED", "PENDING"];
  if (!allowed.includes(newStatus)) return { ok: false, error: "無效的狀態" };

  const sheet = getOrCreateQueueSheet_();
  const rows = sheet.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][0]) === String(updateId)) {
      sheet.getRange(r + 1, 9).setValue(newStatus);
      return { ok: true, updateId: updateId, status: newStatus };
    }
  }
  return { ok: false, error: "找不到對應的審核項目" };
}

function getOrCreateQueueSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(UPDATE_QUEUE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(UPDATE_QUEUE_SHEET);
    sheet.appendRow([
      "UpdateID", "Quarter", "SpeciesID", "SpeciesName", "ScientificName",
      "SuggestedRecord", "Summary", "ArticlesJSON", "Status", "CheckedAt"
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function loadSpeciesFromMainDB_() {
  try {
    const dbSheet = getDbSheet_();
    const lastRow = dbSheet.getLastRow();
    if (lastRow >= 2) {
      const raw = String(dbSheet.getRange(lastRow, 2).getValue() || "").trim();
      if (raw.startsWith("{")) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed.species) && parsed.species.length > 0) {
          const list = parsed.species
            .map(function (s) {
              return {
                id: s.id,
                name: s.name || s.zhName || "",
                sci: s.sci || s.scientificName || ""
              };
            })
            .filter(function (s) { return s.id && s.name; });

          if (list.length > 0) {
            Logger.log("已從 " + SHEET_NAME + " 第 " + lastRow + " 列讀取 " + list.length + " 種甲蟲。");
            return list;
          }
        }
      }
    }
  } catch (e) {
    Logger.log("讀取 " + SHEET_NAME + " 失敗，改用備用清單：" + e.message);
  }
  return FALLBACK_SPECIES;
}

function getCurrentQuarterTag_() {
  const now = new Date();
  const q = Math.floor(now.getMonth() / 3) + 1;
  return now.getFullYear() + "-Q" + q;
}

function getExistingQuarterSpeciesKeys_(sheet, quarterTag) {
  const set = new Set();
  const rows = sheet.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][1]) === String(quarterTag)) {
      set.add(String(rows[r][2]));
    }
  }
  return set;
}

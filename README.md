# 0504
https://docs.google.com/spreadsheets/d/169ONrC3WZPlnS0DoYp2yynQFGkJBAdt8bNUeaJT9gQk/copy
// ==========================================
// 1. 請在這裡填入你的 Gemini API Key
// ==========================================
const GEMINI_API_KEY = "請將這段文字替換成你的_API_KEY"; 

// ==========================================
// 2. 當試算表被編輯時自動觸發的函式
// ==========================================
function onEdit(e) {
  if (!e) return;
  
  const range = e.range;
  const sheet = range.getSheet();
  
  // 確認是否在「工作表1」，且編輯的是 A 欄（第 1 欄），並排除標題列（第 1 列）
  if (sheet.getName() === "工作表1" && range.getColumn() === 1 && range.getRow() > 1) {
    const word = e.value;
    const row = range.getRow();
    
    // 如果使用者清空了單字，則同步清空 B 到 E 欄
    if (!word) {
      sheet.getRange(row, 2, 1, 4).clearContent();
      return;
    }
    
    // 在 B 欄顯示載入中提示
    sheet.getRange(row, 2).setValue("⏳ 載入中...");
    sheet.getRange(row, 3, 1, 3).clearContent(); 

    try {
      // 呼叫 Gemini API
      const result = fetchGeminiData(word);
      
      if (result) {
        // 將結果填入對應欄位
        sheet.getRange(row, 2).setValue(result.kk);       // B 欄: KK音標
        sheet.getRange(row, 3).setValue(result.meaning);  // C 欄: 中文釋義
        sheet.getRange(row, 4).setValue(result.sentence); // D 欄: 英文例句
        sheet.getRange(row, 5).setValue(result.synonyms); // E 欄: 同義字
      }
    } catch (error) {
      sheet.getRange(row, 2).setValue("❌ 發生錯誤或找不到該單字");
      console.error(error);
    }
  }
}

// ==========================================
// 3. 呼叫 Gemini API 的核心函式
// ==========================================
function fetchGeminiData(word) {
  // 【關鍵修正】替換為目前最新且正式運作的 2.5 系列模型
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${GEMINI_API_KEY}`;
  
  const prompt = `你是一個專業的英文老師。請提供單字 "${word}" 的資訊。
    請嚴格使用 JSON 格式回傳，不要加上任何 Markdown 標記 (如 \`\`\`json)。
    JSON 格式如下：
    {
      "kk": "該單字的 KK 音標 (需包含在 [] 內)",
      "meaning": "繁體中文釋義 (簡潔明瞭)",
      "sentence": "包含該單字的實用英文例句\\n附上繁體中文翻譯",
      "synonyms": "2到3個同義字 (用逗號分隔，若無則填無)"
    }`;

  const payload = {
    "contents": [{"parts": [{"text": prompt}]}],
    "generationConfig": {"responseMimeType": "application/json"} // 2.5 版模型完美支援此設定，不會報錯
  };

  const options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  const response = UrlFetchApp.fetch(url, options);
  const jsonResponse = JSON.parse(response.getContentText());
  
  if (jsonResponse.error) {
    throw new Error("API 錯誤: " + jsonResponse.error.message);
  }

  let resultText = jsonResponse.candidates[0].content.parts[0].text;
  
  // 雙重保險：過濾掉 AI 可能會亂加的雜訊
  resultText = resultText.replace(/```json/g, '').replace(/```/g, '').trim();
  
  return JSON.parse(resultText);
}

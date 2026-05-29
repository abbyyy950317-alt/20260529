function doPost(e) {
  try {
    var jsonString = e.postData.contents;
    var data = JSON.parse(jsonString);
    var events = data.events;       
    var categories = data.categories; 
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. 自動初始化「行事曆事件」工作表
    var sheetEvents = ss.getSheetByName("行事曆事件");
    if (!sheetEvents) {
      sheetEvents = ss.insertSheet("行事曆事件");
      sheetEvents.appendRow(["事件名稱/摘要", "開始時間", "結束時間", "地點", "分類事項", "同步時間"]);
      sheetEvents.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#2b579a").setFontColor("white");
    }
    
    // 2. 自動初始化「分類項目」工作表
    var sheetCats = ss.getSheetByName("分類項目");
    if (!sheetCats) {
      sheetCats = ss.insertSheet("分類項目");
      sheetCats.appendRow(["分類名稱", "代表顏色"]);
      sheetCats.getRange(1, 1, 1, 2).setFontWeight("bold").setBackground("#444444").setFontColor("white");
    }
    
    // 更新分類（覆蓋舊分類）
    if(sheetCats.getLastRow() > 1) {
      sheetCats.deleteRows(2, sheetCats.getLastRow() - 1);
    }
    categories.forEach(function(cat) {
      sheetCats.appendRow([cat.name, cat.color]);
    });
    
    // 寫入行程資料
    var timestamp = new Date();
    events.forEach(function(ev) {
      sheetEvents.appendRow([
        ev.summary || "",
        ev.dtstart || "",
        ev.dtend || "",
        ev.location || "",
        ev.category || "",
        timestamp
      ]);
    });
    
    return ContentService.createTextOutput(JSON.stringify({
      "status": "success",
      "message": "資料已順利同步至 Google 試算表！"
    })).setMimeType(ContentService.MimeType.JSON)
       .setHeader('Access-Control-Allow-Origin', '*');
       
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      "status": "error",
      "message": err.toString()
    })).setMimeType(ContentService.MimeType.JSON)
       .setHeader('Access-Control-Allow-Origin', '*');
  }
}

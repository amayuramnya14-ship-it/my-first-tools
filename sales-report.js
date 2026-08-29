function sendWeeklySalesReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('売上ログ');
  
  if (!sheet) {
    Logger.log('「売上ログ」シートが見つかりません。');
    return;
  }
  
  // ---------------------------------------------------
  // 1. 売上ログのB列（売上）を合計する
  // ---------------------------------------------------
  const lastRow = sheet.getLastRow();
  let totalSales = 0;
  
  if (lastRow >= 2) {
    const salesValues = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    salesValues.forEach(row => {
      const val = Number(row[0]);
      if (!isNaN(val)) {
        totalSales += val;
      }
    });
  }
  
  // ---------------------------------------------------
  // 2. 祝日APIから「次に来る祝日」を取得する
  // ---------------------------------------------------
  let nextHolidayName = "見つかりませんでした";
  let nextHolidayDate = "";
  
  try {
    const response = UrlFetchApp.fetch("https://holidays-jp.github.io/api/v1/date.json");
    const holidays = JSON.parse(response.getContentText());
    
    const today = new Date();
    const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    const holidayDates = Object.keys(holidays).sort();
    for (let i = 0; i < holidayDates.length; i++) {
      if (holidayDates[i] >= todayStr) {
        nextHolidayDate = holidayDates[i];
        nextHolidayName = holidays[holidayDates[i]];
        break;
      }
    }
  } catch (e) {
    Logger.log("祝日APIの取得エラー: " + e.toString());
  }

  // ---------------------------------------------------
  // 3. 自分宛てにメールを送信する
  // ---------------------------------------------------
  const recipient = Session.getActiveUser().getEmail();
  const formattedSales = totalSales.toLocaleString() + "円";
  
  // 今日の日付を作成して件名に入れる
  const today = new Date();
  const dateStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy/MM/dd");
  const subject = `【売上レポート ${dateStr}】今週の売上合計：${formattedSales}`;
  
  let body = `お疲れ様です。\n\n今週の売上報告です。\n\n`;
  body += `・売上合計: ${formattedSales}\n`;
  
  if (nextHolidayDate) {
    body += `・次に来る祝日: ${nextHolidayDate} (${nextHolidayName})\n`;
  } else {
    body += `・次に来る祝日: 情報取得不可\n`;
  }
  
  body += `\nよろしくお願いいたします。`;
  
  MailApp.sendEmail(recipient, subject, body);
  Logger.log("メールを送信しました: " + recipient);
}

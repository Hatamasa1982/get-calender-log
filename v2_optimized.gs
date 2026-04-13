/**
 * 2026年運用・最終統合版（カレンダー取得 高速化版）
 */

// --- メニュー・トリガー設定 ---

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('データ取得')
    .addItem('カレンダー自動更新', 'updateAllData')
    .addSeparator()
    .addItem('1週間の振り返り下書き作成', 'createWeeklyBlogDraft')
    .addItem('1か月の振り返り下書き作成', 'createMonthlyBlogDraft')
    .addSeparator()
    .addItem('自動実行トリガーを設定', 'setTriggers')
    .addItem('すべてのトリガーを削除', 'deleteTriggers')
    .addToUi();
}

/**
 * すべてのデータを一括更新
 */
function updateAllData() {
  updateCalendarData();
}

/**
 * トリガー設定
 */
function setTriggers() {
  deleteTriggers();
  ScriptApp.newTrigger('updateAllData').timeBased().everyDays(1).atHour(1).create();
  ScriptApp.newTrigger('createWeeklyBlogDraft').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(4).create();
  ScriptApp.newTrigger('createMonthlyBlogDraft').timeBased().onMonthDay(1).atHour(4).create();
  SpreadsheetApp.getUi().alert('2026年用トリガー（カレンダー高速取得対応）を設定しました。');
}

function deleteTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    ScriptApp.deleteTrigger(trigger);
  }
}

// --- データ取得機能 ---

/**
 * カレンダーデータ取得（配列を使った高速処理版）
 */
function updateCalendarData() {
  try {
    const startDate = new Date('2025/12/29'); 
    const endDate = new Date();
    endDate.setHours(23, 59, 59, 999);

    // 【変更】新メールアドレス
    const calendarId = 'dosancowl2510@gmail.com'; 
    const calendar = CalendarApp.getCalendarById(calendarId);
    if (!calendar) throw new Error('カレンダーが見つかりません。');
    
    const events = calendar.getEvents(startDate, endDate);
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName("daily");
    
    // シートの既存データをクリア
    sheet.clear();
    
    // 【高速化】配列を使ってデータを一気に処理する
    // まず1行目（見出し）を配列の一番上にセットします
    const outputData = [['予定名', '週番号', '開始日時', '終了日時', '所要時間', '運動時間', '場所', '説明']];

    if (events.length === 0) {
      // 予定がない場合も、列数（8列）に合わせて空文字を入れておきます
      outputData.push(['予定はありません。', '', '', '', '', '', '', '']);
    } else {
      const timeZone = spreadsheet.getSpreadsheetTimeZone();
      events.forEach(event => {
        const title = event.getTitle();
        const startTime = event.getStartTime();
        const endTime = event.getEndTime();
        const weekNumber = getWeekNumber(startTime);
        const durationMs = endTime.getTime() - startTime.getTime();
        const totalMinutes = Math.floor(durationMs / (1000 * 60));
        const hours = Math.floor(totalMinutes / 60);
        const minutes = totalMinutes % 60;
        const durationFormatted = String(hours).padStart(2, '0') + ':' + String(minutes).padStart(2, '0');
        const formattedStartTime = Utilities.formatDate(startTime, timeZone, 'yyyy/MM/dd HH:mm');
        const formattedEndTime = Utilities.formatDate(endTime, timeZone, 'yyyy/MM/dd HH:mm');

        let exerciseTime = '';
        if (title.includes('【運動】')) exerciseTime = durationFormatted;

        // 1件ずつシートに書き込まず、配列に追加していく
        outputData.push([title, weekNumber, formattedStartTime, formattedEndTime, durationFormatted, exerciseTime, event.getLocation(), event.getDescription()]);
      });
    }

    // 配列に貯めたデータをシートの対応する範囲に一括で書き込む（これでタイムアウトが防げます）
    sheet.getRange(1, 1, outputData.length, outputData[0].length).setValues(outputData);
    
    // 列幅の調整
    sheet.setColumnWidths(3, 2, 130);
    spreadsheet.toast('カレンダーデータを更新しました。');
  } catch (e) {
    notifyError('カレンダーデータ更新', e);
  }
}

// --- ブログ下書き作成機能（変更なし） ---

function createWeeklyBlogDraft() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const weeklySheet = ss.getSheetByName('weekly');
    const monthlySheet = ss.getSheetByName('monthly');
    const yearlySheet = ss.getSheetByName('yearly');

    const today = new Date();
    const lastWeekDate = new Date(today.getTime() - 7 * 24 * 60 * 60 * 1000);
    const targetWeekNumber = getWeekNumber(lastWeekDate);
    const targetYear = lastWeekDate.getFullYear();

    const weeklyData = weeklySheet.getDataRange().getValues();
    const weeklyHeader = weeklyData[0];
    let lastWeekPostData = null;
    for (let i = 1; i < weeklyData.length; i++) {
      if (weeklyData[i][weeklyHeader.indexOf('週次')] == targetWeekNumber) {
        lastWeekPostData = {};
        weeklyHeader.forEach((key, idx) => { lastWeekPostData[key] = weeklyData[i][idx]; });
        break;
      }
    }
    if (!lastWeekPostData) throw new Error(`第${targetWeekNumber}週のデータが見つかりません。`);

    const monthlyHeader = monthlySheet.getDataRange().getValues()[0];
    const monthlyPostData = getRowData(monthlySheet.getDataRange().getValues(), monthlyHeader, targetYear, lastWeekDate.getMonth() + 1);
    const yearlyPostData = getYearlyRowData(yearlySheet.getDataRange().getValues(), targetYear);

    const docTitle = `1週間の振り返り-${targetYear}年第${lastWeekPostData['週次']}週-`;
    const doc = DocumentApp.create(docTitle);
    const body = doc.getBody();

    const timeZone = ss.getSpreadsheetTimeZone();
    const weekNames = ['日', '月', '火', '水', '木', '金', '土'];
    const startDateObj = new Date(lastWeekPostData['開始日']);
    const endDateObj = new Date(lastWeekPostData['終了日']);
    const formattedStartDate = Utilities.formatDate(startDateObj, timeZone, `M月d日(${weekNames[startDateObj.getDay()]})`);
    const formattedEndDate = Utilities.formatDate(endDateObj, timeZone, `M月d日(${weekNames[endDateObj.getDay()]})`);

    body.appendParagraph(docTitle).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph('');
    body.appendParagraph('1週間の振り返りです。');
    body.appendParagraph(`${targetYear}年第${lastWeekPostData['週次']}週です。`);
    body.appendParagraph(`期間は${formattedStartDate}～${formattedEndDate}です。`);
    body.appendParagraph('それでは行ってみましょう！');

    body.appendParagraph('主なトピック').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    for(let i=1; i<=3; i++) {
      const topic = lastWeekPostData[`トピック${i}`];
      if (topic) {
        body.appendParagraph(`● ${topic}`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
        body.appendParagraph(lastWeekPostData[`トピック${i}詳細`] || '');
      }
    }

    body.appendParagraph('活動記録').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    appendWeeklyActivityLog(body, 'もくもく時間', 'もくもく時間', '時間', true, lastWeekPostData, monthlyPostData, yearlyPostData, '平均もくもく');
    appendWeeklyActivityLog(body, 'ブログ投稿回数', 'ブログ投稿回数', '回', false, lastWeekPostData, monthlyPostData, yearlyPostData);
    appendWeeklyActivityLog(body, '睡眠時間', '睡眠時間', '時間', true, lastWeekPostData, monthlyPostData, yearlyPostData, '平均睡眠時間');
    appendWeeklyActivityLog(body, '残業時間', '残業時間', '時間', true, lastWeekPostData, monthlyPostData, yearlyPostData);
    appendWeeklyActivityLog(body, '運動時間', '運動時間', '時間', true, lastWeekPostData, monthlyPostData, yearlyPostData, '平均運動時間');
    appendWeeklyActivityLog(body, 'ノンプロ研滞在時間', 'ノンプロ研時間', '時間', true, lastWeekPostData, monthlyPostData, yearlyPostData, '平均ノンプロ研時間');
    appendWeeklyActivityLog(body, 'ノンプロ研LT回数', 'LT登壇回数', '回', false, lastWeekPostData, monthlyPostData, yearlyPostData);
    appendWeeklyActivityLog(body, 'ノンプロ研懇親会参加時間', '懇親会（時間）', '時間', true, lastWeekPostData, monthlyPostData, yearlyPostData);

    notifySuccess(`【作成完了】${docTitle}`, `URL: ${doc.getUrl()}`);
  } catch (e) {
    notifyError('週次ブログ作成', e);
  }
}

function createMonthlyBlogDraft() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const monthlySheet = ss.getSheetByName('monthly');
    const yearlySheet = ss.getSheetByName('yearly');

    const today = new Date();
    const lastMonthDate = new Date(today.getFullYear(), today.getMonth(), 0);
    const targetYear = lastMonthDate.getFullYear();
    const targetMonth = lastMonthDate.getMonth() + 1;

    const monthlyData = monthlySheet.getDataRange().getValues();
    const monthlyHeader = monthlyData[0];
    let currentMonthPostData = getRowData(monthlyData, monthlyHeader, targetYear, targetMonth);
    if (!currentMonthPostData) throw new Error(`${targetYear}年${targetMonth}月のデータがありません。`);

    const prevDate = new Date(lastMonthDate.getFullYear(), lastMonthDate.getMonth(), 0);
    let previousMonthPostData = getRowData(monthlyData, monthlyHeader, prevDate.getFullYear(), prevDate.getMonth() + 1);
    let yearlyPostData = getYearlyRowData(yearlySheet.getDataRange().getValues(), targetYear);

    const docTitle = `1か月の振り返り-${targetYear}年${targetMonth}月-`;
    const doc = DocumentApp.create(docTitle);
    const body = doc.getBody();

    body.appendParagraph(docTitle).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph('');
    body.appendParagraph('1か月の振り返りです。');
    body.appendParagraph(`${targetYear}年${targetMonth}月です。`);
    body.appendParagraph('それでは行ってみましょう！');

    body.appendParagraph('主なトピック').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    for(let i=1; i<=3; i++) {
      const topic = currentMonthPostData[`トピック${i}`];
      if (topic) {
        body.appendParagraph(`● ${topic}`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
        body.appendParagraph(currentMonthPostData[`トピック${i}詳細`] || '');
      }
    }

    body.appendParagraph('活動記録').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    appendMonthlyActivityLog(body, 'もくもく時間', 'もくもく時間', '時間', true, currentMonthPostData, previousMonthPostData, yearlyPostData, '平均もくもく');
    appendMonthlyActivityLog(body, 'ブログ記事投稿回数', 'ブログ投稿回数', '回', false, currentMonthPostData, previousMonthPostData, yearlyPostData);
    appendMonthlyActivityLog(body, '睡眠時間', '睡眠時間', '時間', true, currentMonthPostData, previousMonthPostData, yearlyPostData, '平均睡眠時間');
    appendMonthlyActivityLog(body, '残業時間', '残業時間', '時間', true, currentMonthPostData, previousMonthPostData, yearlyPostData);
    appendMonthlyActivityLog(body, '運動時間', '運動時間', '時間', true, currentMonthPostData, previousMonthPostData, yearlyPostData, '平均運動時間');
    appendMonthlyActivityLog(body, 'ノンプロ研滞在時間', 'ノンプロ研時間', '時間', true, currentMonthPostData, previousMonthPostData, yearlyPostData, '平均ノンプロ研時間');
    appendMonthlyActivityLog(body, 'ノンプロ研LT回数', 'LT登壇回数', '回', false, currentMonthPostData, previousMonthPostData, yearlyPostData);
    appendMonthlyActivityLog(body, 'ノンプロ研懇親会参加時間', '懇親会（時間）', '時間', true, currentMonthPostData, previousMonthPostData, yearlyPostData);

    notifySuccess(`【作成完了】${docTitle}`, `URL: ${doc.getUrl()}`);
  } catch (e) {
    notifyError('月次ブログ作成', e);
  }
}

// --- ヘルパー関数群 ---

function getRowData(data, header, year, month) {
  const yIdx = header.indexOf('年'), mIdx = header.indexOf('月');
  for (let i = 1; i < data.length; i++) {
    if (data[i][yIdx] == year && data[i][mIdx] == month) {
      const obj = {};
      header.forEach((h, idx) => obj[h] = data[i][idx]);
      return obj;
    }
  }
  return null;
}

function getYearlyRowData(data, year) {
  const header = data[0], yIdx = header.indexOf('年');
  for (let i = 1; i < data.length; i++) {
    if (data[i][yIdx] == year) {
      const obj = {};
      header.forEach((h, idx) => obj[h] = data[i][idx]);
      return obj;
    }
  }
  return null;
}

function appendMonthlyActivityLog(body, title, key, unit, isTime, current, prev, yearly, avgKey = null) {
  body.appendParagraph(`● ${title}`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
  const display = (data, label) => {
    if (!data) return;
    let val = isTime ? (formatTimeValue(data[key]) || '0:00') : (data[key] || '0');
    let text = `${label}：${val}${isTime ? '' : ' ' + unit}`;
    if (isTime && avgKey && data[avgKey]) text += `（1日平均：${formatTimeValue(data[avgKey])}）`;
    body.appendParagraph(`　・${text}`);
  };
  display(current, '今月');
  display(prev, '先月');
  display(yearly, '今年');
}

function appendWeeklyActivityLog(body, title, key, unit, isTime, current, monthly, yearly, avgKey = null) {
  body.appendParagraph(`● ${title}`).setHeading(DocumentApp.ParagraphHeading.HEADING3);
  let val = isTime ? (formatTimeValue(current[key]) || '0:00') : (current[key] || '0');
  let text = `今週：${val}${isTime ? '' : ' ' + unit}`;
  if (isTime && avgKey && current[avgKey]) text += `（1日平均 ${formatTimeValue(current[avgKey])}）`;
  body.appendParagraph(`　・${text}`);
  if (monthly) {
    let mVal = isTime ? (formatTimeValue(monthly[key]) || '0:00') : (monthly[key] || '0');
    body.appendParagraph(`　・今月：${mVal}${isTime ? '' : ' ' + unit}`);
  }
  if (yearly) {
    let yVal = isTime ? (formatTimeValue(yearly[key]) || '0:00') : (yearly[key] || '0');
    body.appendParagraph(`　・今年：${yVal}${isTime ? '' : ' ' + unit}`);
  }
}

function getWeekNumber(d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const weeklySheet = ss.getSheetByName('weekly');
  if (!weeklySheet) return null;
  const data = weeklySheet.getDataRange().getValues();
  const header = data[0], t = d.getTime();
  const wIdx = header.indexOf('週次'), sIdx = header.indexOf('開始日'), eIdx = header.indexOf('終了日');
  for (let i = 1; i < data.length; i++) {
    const start = new Date(data[i][sIdx]), end = new Date(data[i][eIdx]);
    end.setHours(23,59,59);
    if (t >= start.getTime() && t <= end.getTime()) return data[i][wIdx];
  }
  return null;
}

function formatTimeValue(val) {
  if (val instanceof Date) {
    const epoch = new Date(1899, 11, 30).getTime();
    const diff = val.getTime() - epoch;
    if (diff < 0) return Utilities.formatDate(val, Session.getScriptTimeZone(), 'H:mm');
    const h = Math.floor(diff / 3600000), m = Math.floor((diff % 3600000) / 60000);
    return `${h}:${String(m).padStart(2, '0')}`;
  }
  if (val === 0 || val === '0' || val === undefined || val === '') return '0:00';
  return val;
}

function notifySuccess(subject, msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {
    MailApp.sendEmail(Session.getActiveUser().getEmail(), subject, msg);
  }
}

function notifyError(proc, err) {
  const msg = `【エラー】${proc}\n${err.message}`;
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {
    MailApp.sendEmail(Session.getActiveUser().getEmail(), `GASエラー:${proc}`, `${msg}\n${err.stack}`);
  }
}

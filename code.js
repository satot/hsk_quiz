const SHEET_NAMES = {
  BANK: 'Bank',
  DAILY: 'Daily',
  HISTORY: 'History'
};

const DAILY_COUNT = 10;
const MAX_REVIEW_COUNT = 4;
const PROP_KEY_WEB_APP_URL = 'WEB_APP_URL';

// 任意：URLを登録・差し替えたいときにエディタから1回実行
function setWebAppUrl(url) {
  const trimmed = String(url || '').trim();
  if (!trimmed) throw new Error('URLが空です。');
  PropertiesService.getScriptProperties().setProperty(PROP_KEY_WEB_APP_URL, trimmed);
}

function getWebAppUrl_() {
  const props = PropertiesService.getScriptProperties();
  const url = (props.getProperty(PROP_KEY_WEB_APP_URL) || '').trim();
  if (!url) {
    throw new Error('スクリプトプロパティに WEB_APP_URL が未設定です。');
  }
  return url;
}

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const propsId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!propsId) {
    throw new Error('スプレッドシートに紐づいていません。スクリプトプロパティに SPREADSHEET_ID を設定してください。');
  }
  return SpreadsheetApp.openById(propsId);
}

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('HSK4級 読解・文法 練習問題')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDailyQuestions() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_NAMES.DAILY);
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  // Daily列構成 (A〜M / 13列):
  // 0:id, 1:category, 2:reviewNote, 3:promptJa, 4:zh, 5:fullZh,
  // 6:fullPy, 7:fullJa, 8:speakText, 9:optionsJson, 10:answer, 11:rationale, 12:isReview
  const values = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
  return values
    .filter(r => r[0] !== '' && r[0] !== null)
    .map(r => {
      let options = [];
      try {
        options = JSON.parse(r[9] || '[]');
      } catch (_) {
        options = [];
      }
      return {
        id: Number(r[0]),
        category: String(r[1] || '空欄補充'),
        reviewNote: String(r[2] || ''),
        promptJa: String(r[3] || ''),
        zh: String(r[4] || ''),
        fullZh: String(r[5] || ''),
        fullPy: String(r[6] || ''),
        fullJa: String(r[7] || ''),
        speakText: String(r[8] || r[5] || r[4] || ''),
        options: options,
        answer: Number(r[10] || 0),
        rationale: String(r[11] || ''),
        isReview: r[12] === true || String(r[12]).toUpperCase() === 'TRUE'
      };
    });
}

function saveAnswer(payload) {
  if (!payload) return { ok: false };

  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEET_NAMES.HISTORY);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.HISTORY);
    sheet.appendRow([
      'timestamp',
      'id',
      'category',
      'isCorrect',
      'userAnswer',
      'nextReviewDate'
    ]);
  }

  const now = new Date();
  const qId = Number(payload.id);
  const isCorrect = Boolean(payload.isCorrect);

  const intervalDays = isCorrect ? 3 : 1;
  const nextReview = new Date(now.getTime() + intervalDays * 24 * 60 * 60 * 1000);
  const nextReviewDate = Utilities.formatDate(nextReview, 'Asia/Tokyo', 'yyyy-MM-dd');

  sheet.appendRow([
    now,
    qId,
    String(payload.category || ''),
    isCorrect,
    String(payload.userAnswer || ''),
    nextReviewDate
  ]);

  return { ok: true, nextReviewDate: nextReviewDate };
}

function buildDailyQuiz() {
  const ss = getSpreadsheet_();
  const bankSheet = ss.getSheetByName(SHEET_NAMES.BANK);
  if (!bankSheet) throw new Error('Bankシートが見つかりません。');

  const bankLastRow = bankSheet.getLastRow();
  if (bankLastRow < 2) throw new Error('Bankシートに問題がありません。');

  // Bank列構成 (A〜L / 12列)
  const bankRows = bankSheet.getRange(2, 1, bankLastRow - 1, 12).getValues()
    .filter(r => r[0] !== '' && r[0] !== null);

  const bankMap = new Map();
  bankRows.forEach(r => bankMap.set(Number(r[0]), r));

  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY);
  const statsMap = new Map();

  // History列構成 (A〜F / 6列)
  if (historySheet && historySheet.getLastRow() >= 2) {
    const histRows = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 6).getValues();
    histRows.forEach(r => {
      const qId = Number(r[1]);
      if (!qId) return;
      const isCorrect = r[3] === true || String(r[3]).toUpperCase() === 'TRUE';
      const nextReviewStr = r[5]
        ? (r[5] instanceof Date
            ? Utilities.formatDate(r[5], 'Asia/Tokyo', 'yyyy-MM-dd')
            : String(r[5]).trim())
        : '';

      const prev = statsMap.get(qId) || { wrongCount: 0, lastCorrect: true, nextReviewDate: '' };
      statsMap.set(qId, {
        wrongCount: prev.wrongCount + (isCorrect ? 0 : 1),
        lastCorrect: isCorrect,
        nextReviewDate: nextReviewStr
      });
    });
  }

  // 1. 誤答履歴・復習期限（今日以前）から優先抽出（最大 MAX_REVIEW_COUNT 問）
  const reviewCandidates = [];
  statsMap.forEach((st, qId) => {
    if (!bankMap.has(qId)) return;
    const due = st.nextReviewDate && st.nextReviewDate <= todayStr;
    if (!st.lastCorrect || due) {
      reviewCandidates.push({
        qId,
        score: (st.wrongCount * 10) + (!st.lastCorrect ? 5 : 0)
      });
    }
  });
  reviewCandidates.sort((a, b) => b.score - a.score);

  const selectedIds = [];
  const reviewIdSet = new Set();

  for (let i = 0; i < reviewCandidates.length && selectedIds.length < MAX_REVIEW_COUNT; i++) {
    const id = reviewCandidates[i].qId;
    selectedIds.push(id);
    reviewIdSet.add(id);
  }

  // 2. 未出題を優先しつつ、残りをシャッフルして補充
  const unasked = [];
  const asked = [];
  bankRows.forEach(r => {
    const id = Number(r[0]);
    if (reviewIdSet.has(id)) return;
    if (statsMap.has(id)) asked.push(id);
    else unasked.push(id);
  });

  shuffle_(unasked);
  shuffle_(asked);

  const fillPool = unasked.concat(asked);
  for (let i = 0; i < fillPool.length && selectedIds.length < DAILY_COUNT; i++) {
    selectedIds.push(fillPool[i]);
  }

  shuffle_(selectedIds);

  // 3. Dailyシートへ書き出し (A〜M / 13列)
  let dailySheet = ss.getSheetByName(SHEET_NAMES.DAILY);
  if (!dailySheet) {
    dailySheet = ss.insertSheet(SHEET_NAMES.DAILY);
  } else {
    dailySheet.clearContents();
  }

  const headers = [
    'id', 'category', 'reviewNote', 'promptJa', 'zh', 'fullZh',
    'fullPy', 'fullJa', 'speakText', 'optionsJson', 'answer', 'rationale', 'isReview'
  ];
  const outputRows = [headers];

  selectedIds.forEach(id => {
    const r = bankMap.get(id);
    if (!r) return;
    const isReview = reviewIdSet.has(id);
    const st = statsMap.get(id);
    const reviewNote = isReview
      ? (String(r[2] || '').trim() || `復習対象（過去の誤答：${st ? st.wrongCount : 0}回）`)
      : String(r[2] || '');

    outputRows.push([
      Number(r[0]),
      String(r[1] || ''),
      reviewNote,
      String(r[3] || ''),
      String(r[4] || ''),
      String(r[5] || ''),
      String(r[6] || ''),
      String(r[7] || ''),
      String(r[8] || r[5] || r[4] || ''),
      String(r[9] || '[]'),
      Number(r[10] || 0),
      String(r[11] || ''),
      isReview
    ]);
  });

  dailySheet.getRange(1, 1, outputRows.length, headers.length).setValues(outputRows);

  // 4. 毎朝のメール通知
  sendDailyQuizEmail();
}

function sendDailyQuizEmail() {
  const email = Session.getActiveUser().getEmail();
  if (!email) return;

  const webAppUrl = getWebAppUrl_();
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const subject = `【HSK4級】今日の10問が更新されました（${today}）`;
  const body =
    `おはようございます！\n` +
    `本日のHSK4級 読解・文法（10問）が更新されました。\n\n` +
    `▼ 学習を始める（Webアプリ）\n` +
    `${webAppUrl}\n\n` +
    `今日も10問、無理なく続けていきましょう！`;

  MailApp.sendEmail(email, subject, body);
}

function shuffle_(arr) {
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const tmp = arr[i];
    arr[i] = arr[j];
    arr[j] = tmp;
  }
}

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('HSK4級 読解・文法 練習問題')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

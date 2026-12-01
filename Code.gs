/**
 * SUNDAY KOREAN | Korean Passport (-아/어지다)
 * Google Apps Script 백엔드 코드
 *
 * [연결 방법]
 * 1) 구글 스프레드시트('문법퀴즈연습') 안에서 [확장 프로그램 > Apps Script]로 열었다면
 *    아래 SPREADSHEET_ID는 빈 문자열('') 그대로 두시면 됩니다.
 * 2) 단독 Apps Script 프로젝트(script.google.com)를 사용 중이라면
 *    스프레드시트 주소창의 /d/ 와 /edit 사이의 ID를 SPREADSHEET_ID에 입력하세요.
 */
const SPREADSHEET_ID = '';
const SHEET_NAME = '퀴즈 결과';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SUNDAY KOREAN | Korean Passport')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTargetSpreadsheet_() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }
  throw new Error(
    '연결된 스프레드시트를 찾을 수 없습니다. "문법퀴즈연습" 시트에서 [확장 프로그램 > Apps Script]로 열거나 Code.gs의 SPREADSHEET_ID를 입력해 주세요.'
  );
}

function saveQuizResult(data) {
  if (!data || !data.studentName) {
    throw new Error('저장할 학생 이름 데이터가 없습니다.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const attemptKey = data.attemptId ? 'saved_' + String(data.attemptId) : '';
    const cache = CacheService.getScriptCache();

    // 동일한 퀴즈 시도(attemptId)가 이미 저장되었으면 중복 저장 방지
    if (attemptKey && cache.get(attemptKey)) {
      return { success: true, duplicate: true };
    }

    const ss = getTargetSpreadsheet_();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }

    // 첫 실행 시 제목 행 자동 생성 및 서식 적용
    if (sheet.getLastRow() === 0) {
      const headers = [
        '학생 이름',
        '학습 문법',
        '전체 문제 수',
        '정답 수 (첫 시도)',
        '오답 수 (첫 시도)',
        '정답률',
        '오답 문항',
        '소요 시간',
        '완료 시각'
      ];
      sheet.appendRow(headers);
      sheet
        .getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1b263b')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }

    const timeZone = ss.getSpreadsheetTimeZone() || 'Asia/Seoul';
    const completedAt =
      data.completedAt ||
      Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([
      String(data.studentName).trim(),
      String(data.grammar || '-아/어지다'),
      Number(data.totalQuestions) || 0,
      Number(data.correctAnswers) || 0,
      Number(data.incorrectAnswers) || 0,
      String(data.accuracy || '0%'),
      String(data.wrongQuestions || '없음'),
      String(data.duration || ''),
      String(completedAt)
    ]);

    SpreadsheetApp.flush();

    if (attemptKey) {
      cache.put(attemptKey, '1', 21600);
    }

    return { success: true, duplicate: false };
  } finally {
    lock.releaseLock();
  }
}

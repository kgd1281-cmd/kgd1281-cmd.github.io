/**
 * 팀플 공강 찾기 웹앱
 * 구글 스프레드시트에 연결된 Apps Script
 */

// 요일 설정
const DAYS = ['월', '화', '수', '목', '금'];

// 교시 설정
const PERIODS = [1, 2, 3, 4, 5, 6, 7, 8, 9];

// 저장할 시트 이름
const SHEET_NAME = '응답';


/**
 * 웹앱 화면 출력
 */
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('팀플 공강 찾기')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


/**
 * 응답 시트 가져오기
 * 시트가 없으면 자동 생성
 */
function getResponseSheet() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);

    // 첫 번째 행 제목 설정
    sheet.appendRow([
      '이름',
      '비는 시간',
      '저장 시각'
    ]);

    sheet.setFrozenRows(1);

    sheet.getRange('A1:C1')
      .setFontWeight('bold')
      .setBackground('#263b57')
      .setFontColor('#ffffff');

    sheet.setColumnWidth(1, 120);
    sheet.setColumnWidth(2, 500);
    sheet.setColumnWidth(3, 180);
  }

  return sheet;
}


/**
 * 팀원 공강 저장
 *
 * 같은 이름이 존재하면 기존 행 수정
 * 존재하지 않으면 새로운 행 추가
 */
function saveAvailability(name, availableTimes) {

  name = String(name || '').trim();

  if (!name) {
    throw new Error('이름을 입력해 주세요.');
  }

  if (!Array.isArray(availableTimes)) {
    throw new Error('공강 데이터가 올바르지 않습니다.');
  }

  // 중복 제거 및 시간 형식 검증
  const validTimes = [...new Set(availableTimes)].filter(time => {

    const match = String(time).match(
      /^(월|화|수|목|금)-([1-9])$/
    );

    return match !== null;

  });

  const lock = LockService.getScriptLock();

  // 여러 명이 동시에 저장하는 상황 방지
  lock.waitLock(10000);

  try {

    const sheet = getResponseSheet();

    const lastRow = sheet.getLastRow();

    let targetRow = -1;

    // 기존 이름 검색
    if (lastRow >= 2) {

      const names = sheet
        .getRange(2, 1, lastRow - 1, 1)
        .getValues();

      for (let i = 0; i < names.length; i++) {

        if (
          String(names[i][0]).trim() === name
        ) {
          targetRow = i + 2;
          break;
        }

      }

    }

    const now = new Date();

    const rowData = [
      name,
      validTimes.join(','),
      now
    ];

    // 기존 데이터 수정 또는 신규 데이터 추가
    if (targetRow !== -1) {

      sheet.getRange(targetRow, 1, 1, 3)
        .setValues([rowData]);

    } else {

      sheet.appendRow(rowData);

    }

    SpreadsheetApp.flush();

    return {
      success: true,
      message: '공강 정보가 저장되었습니다.'
    };

  } finally {

    lock.releaseLock();

  }

}


/**
 * 전체 팀원의 공강 데이터 가져오기
 */
function getAllAvailability() {

  const sheet = getResponseSheet();

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {

    return {
      members: [],
      totalMembers: 0,
      counts: {}
    };

  }

  const values = sheet
    .getRange(2, 1, lastRow - 1, 3)
    .getValues();

  const members = [];

  // 각 시간대별 공강 인원 집계
  const counts = {};

  DAYS.forEach(day => {

    PERIODS.forEach(period => {

      counts[`${day}-${period}`] = 0;

    });

  });

  values.forEach(row => {

    const name = String(row[0] || '').trim();

    if (!name) return;

    const times = String(row[1] || '')
      .split(',')
      .filter(Boolean);

    members.push({
      name: name,
      times: times
    });

    times.forEach(time => {

      if (counts.hasOwnProperty(time)) {
        counts[time]++;
      }

    });

  });

  return {
    members: members,
    totalMembers: members.length,
    counts: counts
  };

}

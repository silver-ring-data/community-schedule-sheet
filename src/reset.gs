/**
 * 커뮤니티 일정 관리 시트의 자동 초기화 스크립트 (Google Apps Script)
 *
 * 운영에 쓰던 초기화 규칙을 공개용으로 정리한 코드이다.
 * 시트 이름과 범위는 데모 시트에 맞추었고, 칸마다 읽고 쓰던 부분은 범위 단위로 한 번에 처리한다.
 * resetWeeklyProgress 는 개인 시트에 쓰던 이전 버전의 규칙을 옮긴 것이다.
 * 각 함수는 Apps Script 의 시간 기반 트리거에 연결해 사용한다.
 */

const STATUS = {
  TODO: '미완료',
  DONE: '완료',
  DOING: '진행중',
  COOLDOWN: '⧗', // 이번 주에는 참여할 수 없는 상태
};

// 2주에 한 번만 참여할 수 있는 콘텐츠 (예시)
const BIWEEKLY_CONTENTS = ['기사'];

const SHEET = {
  MAIN: '📌 · MAIN (개인시트링크/시간표)',
  SETTING: 'DATA_LIST',
};

// 개인 시트의 주간 탭 이름. 예) [개인시트] 하늘 · 01.주간컨텐츠
const WEEKLY_SHEET_NAME = /^\[개인시트\] .+ · 01\.주간컨텐츠$/;

const RANGE = {
  ATTEND_CHECK: 'O19:O28', // 이번 주 참여 체크
  ATTEND_NOTE: 'P19:Q28', // 비고
  CONTENT_NAMES: 'H3:AF3', // 콘텐츠 이름
  PROGRESS: 'H7:AF30', // 캐릭터별 진행 상태
  BIWEEKLY_FLAG: 'P4', // 0: 2주 주기의 첫째 주, 1: 둘째 주
};

/** 참여 체크를 해제하고 비고를 비운다. */
function resetAttendance() {
  const sheet = getSheet_(SHEET.MAIN);
  sheet.getRange(RANGE.ATTEND_CHECK).uncheck();
  sheet.getRange(RANGE.ATTEND_NOTE).clearContent();
}

/** 모든 개인 시트의 주간 진행 상태를 초기화하고, 2주 주기 값을 다음 주로 넘긴다. */
function resetWeeklyProgress() {
  const flagCell = getSheet_(SHEET.SETTING).getRange(RANGE.BIWEEKLY_FLAG);
  const isCycleEnd = Number(flagCell.getValue()) === 1;

  getWeeklySheets_().forEach((sheet) => resetSheetProgress_(sheet, isCycleEnd));
  flagCell.setValue(isCycleEnd ? 0 : 1);
}

/** 개인 시트 하나의 진행 상태를 다음 상태로 바꾼다. */
function resetSheetProgress_(sheet, isCycleEnd) {
  const names = sheet.getRange(RANGE.CONTENT_NAMES).getValues()[0];
  const progress = sheet.getRange(RANGE.PROGRESS);

  const next = progress.getValues().map((row) =>
    row.map((status, i) =>
      nextStatus_(status, BIWEEKLY_CONTENTS.includes(names[i]), isCycleEnd)
    )
  );
  progress.setValues(next);
}

/**
 * 초기화 시점의 다음 상태를 정한다.
 *
 * - 매주 콘텐츠: 완료, 진행중 → 미완료
 * - 2주 콘텐츠의 첫째 주: 완료 → 참여 불가(⧗)
 * - 2주 콘텐츠의 둘째 주: 완료, 참여 불가(⧗) → 미완료
 * - 그 밖의 값(빈칸, 해당 없음 '-')은 그대로 둔다.
 */
function nextStatus_(status, isBiweekly, isCycleEnd) {
  if (!isBiweekly) {
    return [STATUS.DONE, STATUS.DOING].includes(status) ? STATUS.TODO : status;
  }
  if (!isCycleEnd) {
    return status === STATUS.DONE ? STATUS.COOLDOWN : status;
  }
  return [STATUS.DONE, STATUS.COOLDOWN].includes(status) ? STATUS.TODO : status;
}

/** 시트를 찾지 못하면 조용히 넘어가지 않고 바로 실패한다. */
function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error(`시트를 찾을 수 없습니다: ${name}`);
  return sheet;
}

/** 개인 시트의 주간 탭을 모두 찾는다. 하나도 없으면 바로 실패한다. */
function getWeeklySheets_() {
  const sheets = SpreadsheetApp.getActiveSpreadsheet()
    .getSheets()
    .filter((sheet) => WEEKLY_SHEET_NAME.test(sheet.getName()));
  if (sheets.length === 0) throw new Error('개인 시트의 주간 탭을 찾을 수 없습니다.');
  return sheets;
}

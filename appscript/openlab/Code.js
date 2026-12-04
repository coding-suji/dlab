/// <reference types="google-apps-script" />

const formId = '15mKC9dsxgeaO2vdlj0W3ETi8TQ7SUq7ClNXntL5uGlk';
const sheetId = '1TKuGNfi7Pq0wI1ozIKxwy1M9sRWRcUNY6F-EkFIw6Jo';

function updateDateChoices() {
  const sheetName = '운영시간';
  const form = FormApp.openById(formId);
  const sheet = SpreadsheetApp.openById(sheetId).getSheetByName(sheetName);

  if (!sheet) {
    Logger.log(`시트 '${sheetName}'를 찾을 수 없습니다.`);
    return;
  }

  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) {
    Logger.log('시트에 데이터가 없습니다.');
    return;
  }

  const headers = values[0].map(value => String(value).trim());
  const dayIndex = findColumnIndex_(headers, ['요일', 'day', 'weekday']);
  const timeIndex = findColumnIndex_(headers, ['시간', 'time', '수업시간']);
  const activeIndex = findColumnIndex_(headers, ['운영여부', 'active', 'enabled', '사용여부']);
  const displayIndex = findColumnIndex_(headers, ['표시', 'display']);

  if (dayIndex === -1 || timeIndex === -1 || activeIndex === -1) {
    Logger.log('필수 컬럼을 찾을 수 없습니다.');
    return;
  }

  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row || row.every(cell => normalizeText_(cell) === '')) {
      break;
    }

    const dayText = normalizeText_(row[dayIndex]);
    const timeText = normalizeText_(row[timeIndex]);
    const activeText = normalizeText_(row[activeIndex]);
    const displayText = displayIndex === -1 ? '' : normalizeText_(row[displayIndex]);

    if (!isActive_(activeText)) {
      continue;
    }

    if (!dayText || !timeText) {
      continue;
    }

    const targetDate = getNextDateForWeekday_(new Date(), dayText);
    const startMinutes = timeToMinutes_(timeText);
    const endMinutes = startMinutes + 50;
    const endTime = minutesToTime_(endMinutes);
    const baseLabel = `${formatShortDate_(targetDate)} (${dayText}) ${timeText}~${endTime}`;
    const label = displayText ? `${baseLabel} ${displayText}` : baseLabel;

    rows.push({
      label,
      dateValue: targetDate,
      timeValue: startMinutes
    });
  }

  rows.sort((a, b) => {
    if (a.dateValue.getTime() !== b.dateValue.getTime()) {
      return a.dateValue.getTime() - b.dateValue.getTime();
    }
    return a.timeValue - b.timeValue;
  });

  const checkboxItems = form.getItems(FormApp.ItemType.CHECKBOX);
  const targetItem = checkboxItems[checkboxItems.length - 1]?.asCheckboxItem();

  if (!targetItem) {
    Logger.log('체크박스 문항을 찾을 수 없습니다.');
    return;
  }

  const choices = rows.map(row => targetItem.createChoice(row.label));
  targetItem.setChoices(choices);
  Logger.log(`총 ${choices.length}개의 체크박스 항목을 업데이트했습니다.`);
}

/**
 * @param {string[]} headers
 * @param {string[]} candidates
 */
function findColumnIndex_(headers, candidates) {
  const normalizedCandidates = candidates.map(candidate => candidate.toLowerCase());

  for (let i = 0; i < headers.length; i++) {
    const header = String(headers[i]).trim().toLowerCase();
    if (normalizedCandidates.some(candidate => header.includes(candidate))) {
      return i;
    }
  }

  return -1;
}

/**
 * @param {*} value
 */
function normalizeText_(value) {
  return value == null ? '' : String(value).trim();
}

/**
 * @param {*} value
 */
function isActive_(value) {
  const text = normalizeText_(value).toLowerCase();
  return ['o', 'y', 'yes', 'true', '1', '운영', '사용'].includes(text);
}

/**
 * @param {Date} baseDate
 * @param {string} weekdayText
 */
function getNextDateForWeekday_(baseDate, weekdayText) {
  const weekMap = /** @type {Record<string, number>} */ ({
    '일': 0,
    '월': 1,
    '화': 2,
    '수': 3,
    '목': 4,
    '금': 5,
    '토': 6
  });

  const target = weekMap[weekdayText];
  if (target === undefined) {
    return new Date(baseDate);
  }

  const current = baseDate.getDay();
  let diff = (target - current + 7) % 7;
  if (diff === 0) {
    diff = 7;
  }

  const nextDate = new Date(baseDate);
  nextDate.setDate(baseDate.getDate() + diff);
  nextDate.setHours(0, 0, 0, 0);
  return nextDate;
}

/**
 * @param {Date} date
 */
function formatShortDate_(date) {
  return `${date.getMonth() + 1}.${date.getDate()}`;
}

/**
 * @param {string} timeText
 */
function timeToMinutes_(timeText) {
  const [hourText, minuteText] = timeText.split(':');
  const hour = Number(hourText);
  const minute = Number(minuteText || '0');
  return hour * 60 + minute;
}

/**
 * @param {number} totalMinutes
 */
function minutesToTime_(totalMinutes) {
  const hour = Math.floor(totalMinutes / 60);
  const minute = totalMinutes % 60;
  return `${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}`;
}


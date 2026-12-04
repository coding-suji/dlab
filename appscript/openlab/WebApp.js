/// <reference types="google-apps-script" />

/*
 * OpenLab 신청 웹앱
 * - 운영시간 탭: 요일 / 시간 / 운영여부 / 표시 / 정원(선택, 없으면 DEFAULT_CAPACITY)
 * - 고정신청자 탭: 이름 / 요일 / 시간 — 매주 같은 요일·시간의 자리를 먼저 차지한다
 * - 신청내역 탭: 처음 신청이 들어올 때 자동으로 만들어짐
 */

const OPERATION_SHEET_NAME = '운영시간';
const APPLY_SHEET_NAME = '신청내역';
const FIXED_SHEET_NAME = '고정신청자';
const FIXED_SHEET_GID = 1184153284; // 탭 이름이 바뀌어도 찾을 수 있도록
const DEFAULT_CAPACITY = 8;
const MAX_SLOTS_PER_WEEK = 2;
const SLOT_MINUTES = 50;
const GRADE_OPTIONS = ['초3~4', '초5~6', '중학생', '고등학생'];
const APPLY_HEADERS = ['신청시각', '학생이름', '학년', '학부모연락처', '날짜', '요일', '시간', '표시', '상태', '취소시각'];
const STATUS_COLUMN = 9;       // 상태 (I열)
const CANCELED_AT_COLUMN = 10; // 취소시각 (J열)
const CANCELED_STATUS = '취소';

/**
 * GET
 * - ?action=slots : 신청 가능한 시간 JSON (GitHub Pages의 openlab.html에서 호출)
 * - 그 외          : Apps Script 자체 신청 화면(Index.html)
 * @param {GoogleAppsScript.Events.DoGet} e
 */
function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';
  if (action === 'slots') {
    try {
      return json_({ ok: true, slots: getSlots() });
    } catch (err) {
      return json_({ ok: false, message: String(err && err.message || err) });
    }
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('[디랩코딩|죽전] OpenLab 신청')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * POST (본문: JSON 문자열, Content-Type text/plain)
 * - action 없음  : {name, grade, phone, slotIds} 신청 저장
 * - action=lookup: {name, phone} 내 신청 내역 조회
 * - action=cancel: {name, phone, slotId} 신청 취소 (수업 전날 자정까지)
 * 연락처가 URL에 남지 않도록 조회도 POST로 받는다.
 * @param {GoogleAppsScript.Events.DoPost} e
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'lookup') return json_(lookupApplications(body));
    if (body.action === 'cancel') return json_(cancelApplication(body));
    return json_(submitApplication(body));
  } catch (err) {
    return json_({ ok: false, message: '요청을 처리하지 못했습니다. 다시 시도해주세요.' });
  }
}

/**
 * @param {*} data
 */
function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 신청 화면에서 호출: 신청 가능한 시간과 남은 자리를 돌려준다.
 */
function getSlots() {
  const ss = SpreadsheetApp.openById(sheetId);
  const slots = readOpenSlots_(ss);
  const counts = countApplicationsBySlot_(
    readApplications_(ss).concat(readFixedApplicants_(ss, slots)));

  return slots.map(slot => ({
    id: slot.id,
    dateLabel: slot.dateLabel,
    timeLabel: slot.timeLabel,
    timeRange: slot.timeRange,
    display: slot.display,
    capacity: slot.capacity,
    remaining: Math.max(0, slot.capacity - (counts[slot.id] || 0))
  }));
}

/**
 * 신청 화면에서 호출: 신청을 저장한다.
 * @param {{name: string, grade: string, phone: string, slotIds: string[]}} form
 */
function submitApplication(form) {
  const name = normalizeText_(form && form.name);
  const grade = normalizeText_(form && form.grade);
  const phone = formatPhone_(form && form.phone);
  const slotIds = Array.isArray(form && form.slotIds)
    ? Array.from(new Set(form.slotIds.map(normalizeText_))).filter(Boolean)
    : [];

  if (!name) return fail_('학생 이름을 입력해주세요.');
  if (!GRADE_OPTIONS.includes(grade)) return fail_('학년을 선택해주세요.');
  if (!phone) return fail_('학부모 연락처를 정확히 입력해주세요. (예: 010-1234-5678)');
  if (slotIds.length === 0) return fail_('신청할 시간을 선택해주세요.');
  if (slotIds.length > MAX_SLOTS_PER_WEEK) return fail_(`주 ${MAX_SLOTS_PER_WEEK}시간까지 선택할 수 있습니다.`);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return fail_('신청이 몰려 처리하지 못했습니다. 잠시 후 다시 시도해주세요.');
  }

  try {
    const ss = SpreadsheetApp.openById(sheetId);
    const slots = readOpenSlots_(ss);
    const slotMap = /** @type {Record<string, any>} */ ({});
    slots.forEach(slot => { slotMap[slot.id] = slot; });

    const applications = readApplications_(ss);
    const fixedApplicants = readFixedApplicants_(ss, slots);
    const counts = countApplicationsBySlot_(applications.concat(fixedApplicants));
    const phoneDigits = phoneKey_(phone);

    // 이번 주(현재 신청 가능한 시간들)에 이미 신청한 내역 + 고정 신청(이름으로 확인)
    const mine = applications.filter(app =>
      app.name === name &&
      phoneKey_(app.phone) === phoneDigits &&
      slotMap[app.slotId]
    ).concat(fixedApplicants.filter(app => app.name === name));

    for (const slotId of slotIds) {
      const slot = slotMap[slotId];
      if (!slot) return fail_('선택한 시간이 더 이상 운영되지 않습니다. 화면을 새로고침해주세요.');
      const already = mine.find(app => app.slotId === slotId);
      if (already) {
        return fail_(`${slot.dateLabel} ${slot.timeLabel}은(는) 이미 ${already.fixed ? '고정 신청되어 있습니다' : '신청하셨습니다'}.`);
      }
      if ((counts[slotId] || 0) >= slot.capacity) {
        return fail_(`${slot.dateLabel} ${slot.timeLabel}은(는) 마감되었습니다. 다른 시간을 선택해주세요.`);
      }
    }

    if (mine.length + slotIds.length > MAX_SLOTS_PER_WEEK) {
      return fail_(`이번 주에 이미 ${mine.length}시간을 신청(고정 신청 포함)하셨습니다. 주 ${MAX_SLOTS_PER_WEEK}시간까지 신청할 수 있습니다.`);
    }

    const sheet = getOrCreateApplySheet_(ss);
    const now = new Date();
    const newRows = slotIds.map(slotId => {
      const slot = slotMap[slotId];
      return [now, safeCell_(name), grade, phone, slot.dateKey, slot.day, slot.timeKey, slot.display, '신청', ''];
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, APPLY_HEADERS.length).setValues(newRows);
    SpreadsheetApp.flush();

    return {
      ok: true,
      message: `${name} 학생의 OpenLab 신청이 완료되었습니다.`,
      items: slotIds.map(slotId => {
        const slot = slotMap[slotId];
        return `${slot.dateLabel} ${slot.timeLabel}`;
      })
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 운영시간 탭에서 운영 중인 시간을 읽어 다가오는 날짜로 변환한다.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function readOpenSlots_(ss) {
  const sheet = ss.getSheetByName(OPERATION_SHEET_NAME);
  if (!sheet) throw new Error(`시트 '${OPERATION_SHEET_NAME}'를 찾을 수 없습니다.`);

  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];

  const headers = values[0].map(value => String(value).trim());
  const dayIndex = findColumnIndex_(headers, ['요일', 'day', 'weekday']);
  const timeIndex = findColumnIndex_(headers, ['시간', 'time', '수업시간']);
  const activeIndex = findColumnIndex_(headers, ['운영여부', 'active', 'enabled', '사용여부']);
  const displayIndex = findColumnIndex_(headers, ['표시', 'display']);
  const capacityIndex = findColumnIndex_(headers, ['정원', 'capacity']);

  if (dayIndex === -1 || timeIndex === -1 || activeIndex === -1) {
    throw new Error('운영시간 탭의 필수 컬럼(요일, 시간, 운영여부)을 찾을 수 없습니다.');
  }

  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const slots = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row || row.every(cell => normalizeText_(cell) === '')) break;

    const day = normalizeText_(row[dayIndex]);
    const timeText = normalizeText_(row[timeIndex]);
    if (!isActive_(row[activeIndex]) || !day || !timeText) continue;

    const startMinutes = timeToMinutes_(timeText);
    if (isNaN(startMinutes)) continue;

    const date = getNextDateForWeekday_(today, day);
    const dateKey = Utilities.formatDate(date, tz, 'yyyy-MM-dd');
    const timeKey = minutesToTime_(startMinutes);
    const display = displayIndex === -1 ? '' : normalizeText_(row[displayIndex]);
    const capacityValue = capacityIndex === -1 ? NaN : parseInt(normalizeText_(row[capacityIndex]), 10);

    slots.push({
      id: `${dateKey} ${timeKey}`,
      dateKey,
      timeKey,
      day,
      display,
      capacity: isNaN(capacityValue) ? DEFAULT_CAPACITY : capacityValue,
      dateLabel: `${formatShortDate_(date)} (${day})`,
      timeRange: `${timeKey}~${minutesToTime_(startMinutes + SLOT_MINUTES)}`,
      timeLabel: `${timeKey}~${minutesToTime_(startMinutes + SLOT_MINUTES)}${display ? ' ' + display : ''}`,
      sortValue: date.getTime() + startMinutes * 60000
    });
  }

  slots.sort((a, b) => a.sortValue - b.sortValue);
  return slots;
}

/**
 * 신청 화면에서 호출: 이름+연락처로 오늘 이후의 신청 내역을 돌려준다.
 * @param {{name: string, phone: string}} form
 */
function lookupApplications(form) {
  const name = normalizeText_(form && form.name);
  const phone = formatPhone_(form && form.phone);
  if (!name) return fail_('학생 이름을 입력해주세요.');
  if (!phone) return fail_('학부모 연락처를 정확히 입력해주세요. (예: 010-1234-5678)');

  const ss = SpreadsheetApp.openById(sheetId);
  return { ok: true, items: findMyApplications_(readApplicationRows_(ss), name, phone) };
}

/**
 * 신청 화면에서 호출: 신청 1건을 취소한다. 수업 전날 자정(수업일 00:00)까지만 가능.
 * @param {{name: string, phone: string, slotId: string}} form
 */
function cancelApplication(form) {
  const name = normalizeText_(form && form.name);
  const phone = formatPhone_(form && form.phone);
  const slotId = normalizeText_(form && form.slotId);
  if (!name || !phone || !slotId) return fail_('취소할 신청 정보가 올바르지 않습니다.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return fail_('요청이 몰려 처리하지 못했습니다. 잠시 후 다시 시도해주세요.');
  }

  try {
    const ss = SpreadsheetApp.openById(sheetId);
    const rows = readApplicationRows_(ss);
    const phoneDigits = phoneKey_(phone);
    const target = rows.find(row =>
      row.name === name &&
      phoneKey_(row.phone) === phoneDigits &&
      row.slotId === slotId &&
      row.status !== CANCELED_STATUS
    );

    if (!target) return fail_('취소할 신청을 찾을 수 없습니다. 이미 취소되었을 수 있습니다.');
    if (!canCancel_(target.dateKey)) {
      return fail_('취소 마감(수업 전날 자정)이 지났습니다. 학원으로 연락해주세요.');
    }

    const sheet = getOrCreateApplySheet_(ss);
    sheet.getRange(target.rowNumber, STATUS_COLUMN).setValue(CANCELED_STATUS);
    sheet.getRange(target.rowNumber, CANCELED_AT_COLUMN).setValue(new Date());
    SpreadsheetApp.flush();
    target.status = CANCELED_STATUS;

    return {
      ok: true,
      message: `${target.dateLabel} ${target.timeLabel} 신청이 취소되었습니다.`,
      items: findMyApplications_(rows, name, phone)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * @param {ReturnType<typeof readApplicationRows_>} rows
 * @param {string} name
 * @param {string} phone
 */
function findMyApplications_(rows, name, phone) {
  const phoneDigits = phoneKey_(phone);
  const todayKey = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  return rows
    .filter(row =>
      row.name === name &&
      phoneKey_(row.phone) === phoneDigits &&
      row.dateKey >= todayKey
    )
    .sort((a, b) => a.slotId < b.slotId ? -1 : a.slotId > b.slotId ? 1 : 0)
    .map(row => ({
      slotId: row.slotId,
      dateLabel: row.dateLabel,
      timeLabel: row.timeLabel,
      canceled: row.status === CANCELED_STATUS,
      canCancel: row.status !== CANCELED_STATUS && canCancel_(row.dateKey)
    }));
}

/**
 * 수업일(yyyy-MM-dd) 전날 자정까지, 즉 오늘이 수업일보다 앞이면 취소 가능.
 * @param {string} dateKey
 */
function canCancel_(dateKey) {
  const todayKey = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return todayKey < dateKey;
}

/**
 * 신청내역 탭의 모든 행을 읽는다 (취소 포함).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function readApplicationRows_(ss) {
  const sheet = ss.getSheetByName(APPLY_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const tz = Session.getScriptTimeZone();
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, STATUS_COLUMN).getValues();
  const result = [];

  values.forEach((row, i) => {
    const name = normalizeText_(row[1]).replace(/^'/, '');
    if (!name) return;

    const dateKey = row[4] instanceof Date ? Utilities.formatDate(row[4], tz, 'yyyy-MM-dd') : normalizeText_(row[4]);
    const timeKey = row[6] instanceof Date ? Utilities.formatDate(row[6], tz, 'HH:mm') : normalizeText_(row[6]);
    const day = normalizeText_(row[5]);
    const display = normalizeText_(row[7]);
    const [y, m, d] = dateKey.split('-').map(Number);
    const startMinutes = timeToMinutes_(timeKey);

    result.push({
      rowNumber: i + 2,
      name,
      phone: normalizeText_(row[3]),
      dateKey,
      timeKey,
      slotId: `${dateKey} ${timeKey}`,
      status: normalizeText_(row[8]),
      dateLabel: `${m}.${d} (${day})`,
      timeLabel: `${timeKey}~${minutesToTime_(startMinutes + SLOT_MINUTES)}${display ? ' ' + display : ''}`
    });
  });
  return result;
}

/**
 * 신청내역 탭에서 취소되지 않은 신청을 읽는다.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function readApplications_(ss) {
  return readApplicationRows_(ss)
    .filter(row => row.status !== CANCELED_STATUS)
    .map(row => ({ name: row.name, phone: row.phone, slotId: row.slotId }));
}

/**
 * 고정신청자 탭을 읽어, 이번에 보여주는 시간 중 같은 요일·시간에 해당하는 자리로 바꾼다.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {{id: string, day: string, timeKey: string}[]} slots
 */
function readFixedApplicants_(ss, slots) {
  const sheet = ss.getSheetByName(FIXED_SHEET_NAME) ||
    ss.getSheets().find(s => s.getSheetId() === FIXED_SHEET_GID);
  if (!sheet) return [];

  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];

  const headers = values[0].map(value => String(value).trim());
  const nameIndex = findColumnIndex_(headers, ['이름', 'name']);
  const dayIndex = findColumnIndex_(headers, ['요일', 'day', 'weekday']);
  const timeIndex = findColumnIndex_(headers, ['시간', 'time']);
  if (nameIndex === -1 || dayIndex === -1 || timeIndex === -1) {
    throw new Error(`'${sheet.getName()}' 탭의 필수 컬럼(이름, 요일, 시간)을 찾을 수 없습니다.`);
  }

  const slotByDayTime = /** @type {Record<string, string>} */ ({});
  slots.forEach(slot => { slotByDayTime[`${slot.day} ${slot.timeKey}`] = slot.id; });

  const result = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const name = normalizeText_(row[nameIndex]);
    const day = normalizeText_(row[dayIndex]);
    const minutes = timeToMinutes_(normalizeText_(row[timeIndex]));
    if (!name || !day || isNaN(minutes)) continue;

    const slotId = slotByDayTime[`${day} ${minutesToTime_(minutes)}`];
    if (slotId) result.push({ name, phone: '', slotId, fixed: true });
  }
  return result;
}

/**
 * @param {{slotId: string}[]} applications
 */
function countApplicationsBySlot_(applications) {
  const counts = /** @type {Record<string, number>} */ ({});
  applications.forEach(app => { counts[app.slotId] = (counts[app.slotId] || 0) + 1; });
  return counts;
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function getOrCreateApplySheet_(ss) {
  let sheet = ss.getSheetByName(APPLY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(APPLY_SHEET_NAME);
    sheet.getRange(1, 1, 1, APPLY_HEADERS.length).setValues([APPLY_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    // 날짜·시간·연락처가 자동 변환되지 않도록 텍스트 형식으로 고정
    sheet.getRange('D:D').setNumberFormat('@');
    sheet.getRange('E:E').setNumberFormat('@');
    sheet.getRange('G:G').setNumberFormat('@');
  } else if (normalizeText_(sheet.getRange(1, CANCELED_AT_COLUMN).getValue()) === '') {
    // 취소 기능 이전에 만들어진 탭: 취소시각 머리글 추가
    sheet.getRange(1, CANCELED_AT_COLUMN).setValue(APPLY_HEADERS[CANCELED_AT_COLUMN - 1]).setFontWeight('bold');
  }
  return sheet;
}

/**
 * 연락처 비교용 키: 숫자만 남긴다. 010-1234-5678, 01012345678, 010 1234 5678 모두 같은 값.
 * 시트에서 숫자로 바뀌어 앞의 0이 빠진 값(1012345678)도 0을 붙여 맞춘다.
 * @param {*} value
 */
function phoneKey_(value) {
  const digits = normalizeText_(value).replace(/\D/g, '');
  return /^1\d{8,9}$/.test(digits) ? '0' + digits : digits;
}

/**
 * 010-1234-5678 형식으로 만든다. 올바르지 않으면 빈 문자열.
 * @param {*} value
 */
function formatPhone_(value) {
  const digits = phoneKey_(value);
  if (!/^01\d{8,9}$/.test(digits)) return '';
  return digits.length === 11
    ? `${digits.slice(0, 3)}-${digits.slice(3, 7)}-${digits.slice(7)}`
    : `${digits.slice(0, 3)}-${digits.slice(3, 6)}-${digits.slice(6)}`;
}

/**
 * 시트에서 수식으로 해석되지 않도록 한다.
 * @param {string} text
 */
function safeCell_(text) {
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

/**
 * @param {string} message
 */
function fail_(message) {
  return { ok: false, message };
}

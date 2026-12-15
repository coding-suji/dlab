/// <reference types="google-apps-script" />

/*
 * 겨울방학특강 신청 웹앱 (vacation_apply.html에서 호출)
 *
 * - 신청은 기존 구글 폼(CAMP_FORM_ID)의 응답으로 제출된다.
 *   그래서 웹 신청과 구글 폼 직접 신청이 같은 응답 시트에 함께 쌓인다.
 * - 남은 자리는 폼에 연결된 응답 시트를 읽어 계산한다.
 *   '수업 날짜를 확인해 주세요.' 칸의 "1회차 화목반" 같은 선택이 자리 하나씩이다.
 * - 응답 시트의 '상태' 칸(없으면 첫 웹 신청 때 자동 추가)
 *     취소     → 자리에서 빠진다
 *     결제완료 → 신청 확인 화면에 "수강 확정"으로 보인다
 * - 특강반 탭(응답 스프레드시트 안, 없으면 자동 생성): 과목 / 차수 / 반 / 정원 / 운영여부
 */

const CAMP_FORM_ID = '1h_5tdl6T9tyAMdCsWrGAL7DRhcw_ocdDNJyrjG4kVVg';
const CLASS_SHEET_NAME = '특강반';
const DEFAULT_CAPACITY = 8;
const STATUS_HEADER = '상태';
const CANCELED_STATUS = '취소';

// name: 폼의 과목 선택지와 같은 이름, section: 폼에서 과목별 섹션 제목에 들어 있는 글자
const SUBJECTS = [
  { name: '레고 로보틱스', section: '레고' },
  { name: '블록코딩', section: '블록코딩' },
  { name: '로블록스', section: '로블록스' },
  { name: '파이썬 메이커', section: '파이썬' },
  { name: 'AI 스튜디오', section: 'AI 스튜디오' }
];
const ROUNDS = ['1차', '2차', '3차'];   // 폼에서는 1회차, 2회차, 3회차
const BANS = ['화목', '수금'];
const PLANS = /** @type {Record<string, {rounds: string[], fee: number, lego: string}>} */ ({
  '2주반 1차': { rounds: ['1차'], fee: 240000, lego: '110분 4회 수업' },
  '2주반 2차': { rounds: ['2차'], fee: 240000, lego: '110분 4회 수업' },
  '2주반 3차': { rounds: ['3차'], fee: 240000, lego: '110분 4회 수업' },
  '4주반 1·2차': { rounds: ['1차', '2차'], fee: 480000, lego: '110분 8회 수업' },
  '4주반 2·3차': { rounds: ['2차', '3차'], fee: 480000, lego: '110분 8회 수업' },
  '6주반': { rounds: ['1차', '2차', '3차'], fee: 720000, lego: '110분 12회 수업' }
});
// 폼 '수업 날짜' 선택지에 쓰는 날짜 (설 연휴 주간 2/8~2/12 제외). setupFormDates()가 이 값으로 폼을 고친다.
const DATES = /** @type {Record<string, Record<string, string[]>>} */ ({
  '1차': { '화목': ['1.5(화)', '1.7(목)', '1.12(화)', '1.14(목)'], '수금': ['1.6(수)', '1.8(금)', '1.13(수)', '1.15(금)'] },
  '2차': { '화목': ['1.19(화)', '1.21(목)', '1.26(화)', '1.28(목)'], '수금': ['1.20(수)', '1.22(금)', '1.27(수)', '1.29(금)'] },
  '3차': { '화목': ['2.2(화)', '2.4(목)', '2.16(화)', '2.18(목)'], '수금': ['2.3(수)', '2.5(금)', '2.17(수)', '2.19(금)'] }
});
const SOURCES = ['지인 소개', '네이버 검색', '구글 / 유튜브 검색', '페이스북 / 인스타그램', '블로그',
  '외부 간판', '맘카페', '전단지 / 브로셔', '언론기사', '재원생', '현수막'];
const LAPTOP_ANSWERS = /** @type {Record<string, string>} */ ({
  '지참': '네, 노트북을 지참하겠습니다.',
  '지참 어려움': '지참이 어렵습니다.'
});

// ---------------------------------------------------------------- 요청 처리

/**
 * GET ?action=classes : 반별 정원과 남은 자리
 * @param {GoogleAppsScript.Events.DoGet} e
 */
function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';
  try {
    if (action === 'classes') return json_({ ok: true, classes: getClasses() });
    return json_({ ok: false, message: '알 수 없는 요청입니다.' });
  } catch (err) {
    return json_({ ok: false, message: String(err && err.message || err) });
  }
}

/**
 * POST (본문: JSON 문자열, Content-Type text/plain)
 * - action=apply  : 신청 (폼 응답으로 제출)
 * - action=lookup : 이름+연락처로 신청 내역 조회
 * @param {GoogleAppsScript.Events.DoPost} e
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'apply') return json_(submitApplication(body));
    if (body.action === 'lookup') return json_(lookupApplications(body));
    return json_({ ok: false, message: '알 수 없는 요청입니다.' });
  } catch (err) {
    console.error(err);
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

// ---------------------------------------------------------------- 기능

function getClasses() {
  const ctx = openCamp_();
  const counts = countSeats_(readResponses_(ctx.sheet));
  return readClasses_(ctx.ss).map(c => ({
    subject: c.subject,
    round: c.round,
    ban: c.ban,
    open: c.open,
    capacity: c.capacity,
    remaining: Math.max(0, c.capacity - (counts[classKey_(c.subject, c.round, c.ban)] || 0))
  }));
}

/**
 * @param {{name: string, phone: string, school: string, experience: string, sources: string[],
 *          subject: string, plan: string, ban: string, laptop: string, agree: boolean}} input
 */
function submitApplication(input) {
  const name = normalizeText_(input && input.name);
  const phone = formatPhone_(input && input.phone);
  const school = normalizeText_(input && input.school);
  const experience = normalizeText_(input && input.experience).slice(0, 300);
  const subject = normalizeText_(input && input.subject);
  const planName = normalizeText_(input && input.plan);
  const ban = normalizeText_(input && input.ban);
  const laptop = normalizeText_(input && input.laptop);
  const plan = PLANS[planName];
  const rawSources = Array.isArray(input && input.sources) ? input.sources.map(normalizeText_) : [];
  const sources = rawSources.filter(s => SOURCES.includes(s));
  const others = rawSources
    .filter(s => /^기타: .{1,50}$/.test(s))
    .map(s => s.replace(/^기타: /, ''));

  if (!(input && input.agree)) return fail_('개인정보 수집·이용과 결제 안내에 동의해주세요.');
  if (!SUBJECTS.some(s => s.name === subject)) return fail_('과목을 선택해주세요.');
  if (!plan) return fail_('수강 기간을 선택해주세요.');
  if (!BANS.includes(ban)) return fail_('반을 선택해주세요.');
  if (!name) return fail_('학생 이름을 입력해주세요.');
  if (!phone) return fail_('학부모 연락처를 정확히 입력해주세요. (예: 010-1234-5678)');
  if (!school) return fail_('학교와 학년을 입력해주세요.');
  if (sources.length + others.length === 0) return fail_('디랩코딩을 알게 된 경로를 선택해주세요.');
  if (!LAPTOP_ANSWERS[laptop]) return fail_('노트북 지참 여부를 선택해주세요.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return fail_('신청이 몰려 처리하지 못했습니다. 잠시 후 다시 시도해주세요.');
  }

  try {
    const ctx = openCamp_();
    const classMap = /** @type {Record<string, any>} */ ({});
    readClasses_(ctx.ss).forEach(c => { classMap[classKey_(c.subject, c.round, c.ban)] = c; });
    const responses = readResponses_(ctx.sheet);
    const counts = countSeats_(responses);

    for (const round of plan.rounds) {
      const key = classKey_(subject, round, ban);
      const c = classMap[key];
      if (!c || !c.open) return fail_(`${subject} ${round} ${ban}반은 운영하지 않습니다.`);
      if ((counts[key] || 0) >= c.capacity) {
        return fail_(`${subject} ${round} ${ban}반은 마감되었습니다. 다른 반을 선택해주세요.`);
      }
    }

    // 모든 과목이 같은 시간(오전 10:00~11:50)이라 같은 차수·반에는 한 과목만 들을 수 있다.
    const key = phoneKey_(phone);
    for (const r of responses) {
      if (r.status === CANCELED_STATUS || r.name !== name || phoneKey_(r.phone) !== key) continue;
      const clash = r.pairs.find(p => p.ban === ban && plan.rounds.includes(p.round));
      if (clash) return fail_(`${clash.round} ${ban}반에 이미 신청한 수업(${r.subject})이 있습니다.`);
    }

    ensureStatusColumn_(ctx.sheet);
    const before = ctx.sheet.getLastRow();
    buildFormResponse_(ctx.form, {
      name, phone, school, experience, sources, others, subject, plan, ban, laptop
    }).submit();
    waitForNewRow_(ctx.sheet, before);

    return {
      ok: true,
      message: `${name} 학생의 겨울방학특강 신청이 접수되었습니다.`,
      item: { subject, plan: planName, ban: `${ban}반`, fee: plan.fee }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * @param {{name: string, phone: string}} input
 */
function lookupApplications(input) {
  const name = normalizeText_(input && input.name);
  const phone = formatPhone_(input && input.phone);
  if (!name) return fail_('학생 이름을 입력해주세요.');
  if (!phone) return fail_('학부모 연락처를 정확히 입력해주세요. (예: 010-1234-5678)');

  const key = phoneKey_(phone);
  const items = readResponses_(openCamp_().sheet)
    .filter(r => r.name === name && phoneKey_(r.phone) === key)
    .map(r => ({
      subject: r.subject,
      plan: planLabel_(r.pairs),
      ban: banLabel_(r.pairs),
      status: r.status || '신청'
    }));
  return { ok: true, items };
}

// ---------------------------------------------------------------- 폼 / 시트

/**
 * 특강 폼과, 폼에 연결된 응답 스프레드시트·응답 탭을 연다.
 */
function openCamp_() {
  const form = FormApp.openById(CAMP_FORM_ID);
  if (form.getDestinationType() !== FormApp.DestinationType.SPREADSHEET) {
    throw new Error('특강 구글 폼에 응답 스프레드시트가 연결되어 있지 않습니다.');
  }
  const ss = SpreadsheetApp.openById(form.getDestinationId());
  const sheet = ss.getSheets().find(s => {
    const url = s.getFormUrl();
    if (!url) return false;
    if (url.indexOf(CAMP_FORM_ID) !== -1) return true;
    try { return FormApp.openByUrl(url).getId() === CAMP_FORM_ID; } catch (err) { return false; }
  });
  if (!sheet) throw new Error('응답 스프레드시트에서 특강 폼의 응답 탭을 찾을 수 없습니다.');
  return { form, ss, sheet };
}

/**
 * 응답 탭을 읽는다. 머리글은 폼 질문 제목이라 공백을 지우고 일부 글자로 찾는다.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function readResponses_(sheet) {
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];

  const headers = values[0].map(h => String(h).replace(/\s+/g, ''));
  const find = (/** @type {string} */ text) => headers.findIndex(h => h.indexOf(text) !== -1);
  const nameIndex = find('학생이름');
  const phoneIndex = find('학부모연락처');
  const subjectIndex = find('과목을선택');
  const statusIndex = headers.findIndex(h => h === STATUS_HEADER);
  const dateIndexes = headers.map((h, i) => (h.indexOf('수업날짜') !== -1 ? i : -1)).filter(i => i !== -1);
  if (nameIndex === -1 || phoneIndex === -1 || subjectIndex === -1 || dateIndexes.length === 0) {
    throw new Error('응답 탭에서 학생 이름 / 학부모 연락처 / 과목 / 수업 날짜 칸을 찾을 수 없습니다.');
  }

  const result = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const name = normalizeText_(row[nameIndex]);
    if (!name) continue;

    // "1회차 화목반: 1.12(화), ..." 처럼 선택지 안에도 쉼표가 있어 정규식으로 뽑는다.
    const pairs = [];
    const seen = /** @type {Record<string, boolean>} */ ({});
    dateIndexes.forEach(idx => {
      const re = /([123])\s*회차\s*(화목|수금)\s*반/g;
      let m;
      while ((m = re.exec(String(row[idx]))) !== null) {
        const k = m[1] + m[2];
        if (seen[k]) continue;
        seen[k] = true;
        pairs.push({ round: `${m[1]}차`, ban: m[2] });
      }
    });

    result.push({
      name,
      phone: normalizeText_(row[phoneIndex]),
      subject: normalizeText_(row[subjectIndex]),
      pairs,
      status: statusIndex === -1 ? '' : normalizeText_(row[statusIndex])
    });
  }
  return result;
}

/**
 * @param {{subject: string, pairs: {round: string, ban: string}[], status: string}[]} responses
 */
function countSeats_(responses) {
  const counts = /** @type {Record<string, number>} */ ({});
  responses.forEach(r => {
    if (r.status === CANCELED_STATUS) return;
    r.pairs.forEach(p => {
      const key = classKey_(r.subject, p.round, p.ban);
      counts[key] = (counts[key] || 0) + 1;
    });
  });
  return counts;
}

/**
 * 특강반 탭 (없으면 과목 5개 × 1·2차 × 화목·수금 반을 기본 정원으로 만든다).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function readClasses_(ss) {
  let sheet = ss.getSheetByName(CLASS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CLASS_SHEET_NAME);
    const rows = [['과목', '차수', '반', '정원', '운영여부']];
    SUBJECTS.forEach(s => ROUNDS.forEach(round => BANS.forEach(ban => {
      rows.push([s.name, round, `${ban}반`, DEFAULT_CAPACITY, 'O']);
    })));
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  let values = sheet.getDataRange().getDisplayValues();
  const headers = values[0].map(v => String(v).trim());
  const subjectIndex = headers.indexOf('과목');
  const roundIndex = headers.indexOf('차수');
  const banIndex = headers.indexOf('반');
  const capacityIndex = headers.indexOf('정원');
  const activeIndex = headers.indexOf('운영여부');
  if (subjectIndex === -1 || roundIndex === -1 || banIndex === -1) {
    throw new Error(`'${CLASS_SHEET_NAME}' 탭의 필수 컬럼(과목, 차수, 반)을 찾을 수 없습니다.`);
  }

  // 차수가 늘어난 경우(예: 3차 추가) 빠진 과목·차수·반 줄을 기본 정원으로 덧붙인다.
  const have = new Set(values.slice(1).map(r =>
    classKey_(normalizeText_(r[subjectIndex]), normalizeText_(r[roundIndex]), normalizeText_(r[banIndex]).replace(/반$/, ''))));
  const missing = [];
  SUBJECTS.forEach(s => ROUNDS.forEach(round => BANS.forEach(ban => {
    if (have.has(classKey_(s.name, round, ban))) return;
    const row = headers.map(() => /** @type {any} */ (''));
    row[subjectIndex] = s.name;
    row[roundIndex] = round;
    row[banIndex] = `${ban}반`;
    if (capacityIndex !== -1) row[capacityIndex] = DEFAULT_CAPACITY;
    if (activeIndex !== -1) row[activeIndex] = 'O';
    missing.push(row);
  })));
  if (missing.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, missing.length, headers.length).setValues(missing);
    values = sheet.getDataRange().getDisplayValues();
  }

  const result = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const subject = normalizeText_(row[subjectIndex]);
    const round = normalizeText_(row[roundIndex]);
    const ban = normalizeText_(row[banIndex]).replace(/반$/, '');
    if (!subject || !ROUNDS.includes(round) || !BANS.includes(ban)) continue;

    const capacity = capacityIndex === -1 ? NaN : parseInt(normalizeText_(row[capacityIndex]), 10);
    result.push({
      subject,
      round,
      ban,
      capacity: isNaN(capacity) ? DEFAULT_CAPACITY : capacity,
      open: activeIndex === -1 ? true : isActive_(row[activeIndex])
    });
  }
  return result;
}

/**
 * 응답 탭 오른쪽 끝에 '상태' 칸이 없으면 만든다.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function ensureStatusColumn_(sheet) {
  const lastColumn = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0].map(h => String(h).trim());
  if (headers.indexOf(STATUS_HEADER) === -1) {
    sheet.getRange(1, lastColumn + 1).setValue(STATUS_HEADER).setFontWeight('bold');
  }
}

/**
 * 폼 제출이 응답 탭에 기록될 때까지 잠깐 기다린다 (잠금 안에서 다음 신청이 옛 인원을 읽지 않도록).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} before
 */
function waitForNewRow_(sheet, before) {
  for (let i = 0; i < 20; i++) {
    SpreadsheetApp.flush();
    if (sheet.getLastRow() > before) return;
    Utilities.sleep(500);
  }
  console.warn('폼 응답이 10초 안에 응답 탭에 기록되지 않았습니다.');
}

/**
 * 웹 신청 내용을 특강 폼의 응답으로 만든다. 질문은 제목 일부로 찾는다.
 * @param {GoogleAppsScript.Forms.Form} form
 * @param {{name: string, phone: string, school: string, experience: string, sources: string[], others: string[],
 *          subject: string, plan: {rounds: string[], lego: string}, ban: string, laptop: string}} a
 */
function buildFormResponse_(form, a) {
  const subjectInfo = SUBJECTS.find(s => s.name === a.subject);
  const flat = (/** @type {string} */ t) => String(t || '').replace(/\s+/g, '');
  const T = FormApp.ItemType;

  // 질문마다 속한 섹션 제목을 붙여 둔다.
  let section = '';
  const items = form.getItems().map(item => {
    if (item.getType() === T.PAGE_BREAK) section = item.getTitle();
    return { item, section, title: flat(item.getTitle()), type: item.getType() };
  });
  const choicesOf = (/** @type {any} */ x) => (x.type === T.MULTIPLE_CHOICE
    ? x.item.asMultipleChoiceItem().getChoices()
    : x.item.asCheckboxItem().getChoices()).map((/** @type {any} */ c) => c.getValue());
  const pick = (/** @type {(x: any) => boolean} */ fn, /** @type {string} */ label) => {
    const found = items.filter(fn);
    if (found.length === 0) throw new Error(`특강 폼에서 '${label}' 질문을 찾을 수 없습니다.`);
    return found[found.length - 1];
  };

  const response = form.createResponse();
  const text = (/** @type {any} */ x, /** @type {string} */ v) => response.withItemResponse(
    x.type === T.PARAGRAPH_TEXT ? x.item.asParagraphTextItem().createResponse(v) : x.item.asTextItem().createResponse(v));
  const choice = (/** @type {any} */ x, /** @type {string} */ v) =>
    response.withItemResponse(x.item.asMultipleChoiceItem().createResponse(v));

  // 1섹션: 동의
  const consent = items.find(x => x.type === T.MULTIPLE_CHOICE && choicesOf(x).indexOf('동의') !== -1);
  if (consent) choice(consent, '동의');

  // 2섹션: 학생 정보
  text(pick(x => x.title.indexOf('학부모연락처') !== -1, '학부모 연락처'), a.phone);
  text(pick(x => x.title.indexOf('학생이름') !== -1, '학생 이름'), a.name);
  text(pick(x => x.title.indexOf('학교와학년') !== -1, '학교와 학년'), a.school);
  if (a.experience) text(pick(x => x.title.indexOf('코딩교육경험') !== -1, '코딩교육 경험'), a.experience);

  const sourceItem = pick(x => x.type === T.CHECKBOX && x.title.indexOf('경로') !== -1, '알게 된 경로');
  const sourceValues = a.sources.slice();
  if (a.others.length && sourceItem.item.asCheckboxItem().hasOtherOption()) sourceValues.push(a.others.join(', '));
  if (sourceValues.length) response.withItemResponse(sourceItem.item.asCheckboxItem().createResponse(sourceValues));

  choice(pick(x => x.type === T.MULTIPLE_CHOICE && x.title.indexOf('과목을선택') !== -1, '과목 선택'), a.subject);

  // 과목별 섹션: "이해했습니다." (+ 레고는 수업 선택)
  // 섹션 제목의 앞부분으로 찾는다 ('레고 로블록스(6세~초2)'에도 '로블록스'가 들어 있어서).
  const understood = items.find(x => x.type === T.MULTIPLE_CHOICE &&
    flat(x.section).indexOf(flat(subjectInfo.section)) === 0 && choicesOf(x).indexOf('이해했습니다.') !== -1);
  if (understood) choice(understood, '이해했습니다.');
  if (a.subject === '레고 로보틱스') {
    const lego = items.find(x => x.type === T.MULTIPLE_CHOICE && x.title.indexOf('레고수업을선택') !== -1);
    if (lego && choicesOf(lego).indexOf(a.plan.lego) !== -1) choice(lego, a.plan.lego);
  }

  // 수업 날짜 (체크박스): "1회차 화목반: ..." 선택지를 앞부분으로 찾는다 (날짜 글자가 바뀌어도 동작).
  const dateItem = pick(x => x.type === T.CHECKBOX && x.title.indexOf('수업날짜') !== -1, '수업 날짜');
  const dateChoices = choicesOf(dateItem);
  const dateValues = a.plan.rounds.map(round => {
    const prefix = `${round.charAt(0)}회차${a.ban}반`;
    const v = dateChoices.find((/** @type {string} */ c) => flat(c).indexOf(prefix) === 0);
    if (!v) throw new Error(`특강 폼의 수업 날짜에서 '${round.charAt(0)}회차 ${a.ban}반' 선택지를 찾을 수 없습니다.`);
    return v;
  });
  response.withItemResponse(dateItem.item.asCheckboxItem().createResponse(dateValues));

  // 준비물: 마지막 '노트북' 질문 (수업 날짜와 준비물 섹션)
  choice(pick(x => x.type === T.MULTIPLE_CHOICE && x.title.indexOf('노트북') !== -1, '노트북'), LAPTOP_ANSWERS[a.laptop]);

  return response;
}

// ---------------------------------------------------------------- 관리자용 (편집기에서 한 번 실행)

/**
 * 특강 폼의 '수업 날짜' 선택지를 DATES 기준 1·2·3회차로 바꾸고,
 * 레고 수업 선택에 '110분 12회 수업'이 없으면 추가한다. 특강반 탭의 3차 줄도 만든다.
 */
function setupFormDates() {
  const ctx = openCamp_();
  const T = FormApp.ItemType;
  const flat = (/** @type {string} */ t) => String(t || '').replace(/\s+/g, '');
  const items = ctx.form.getItems();

  const dateItem = items.filter(i => i.getType() === T.CHECKBOX && flat(i.getTitle()).indexOf('수업날짜') !== -1).pop();
  if (!dateItem) throw new Error("특강 폼에서 '수업 날짜' 질문을 찾을 수 없습니다.");
  const choices = [];
  ROUNDS.forEach(round => BANS.forEach(ban => {
    choices.push(`${round.charAt(0)}회차 ${ban}반: ${DATES[round][ban].join(', ')}`);
  }));
  dateItem.asCheckboxItem().setChoiceValues(choices);

  const lego = items.find(i => i.getType() === T.MULTIPLE_CHOICE && flat(i.getTitle()).indexOf('레고수업을선택') !== -1);
  if (lego) {
    const mc = lego.asMultipleChoiceItem();
    const values = mc.getChoices().map(c => c.getValue());
    if (values.indexOf('110분 12회 수업') === -1) mc.setChoiceValues(values.concat('110분 12회 수업'));
  }

  readClasses_(ctx.ss);
  console.log('수업 날짜 선택지:\n' + choices.join('\n'));
}

// ---------------------------------------------------------------- 도우미

/**
 * @param {{round: string, ban: string}[]} pairs
 */
function planLabel_(pairs) {
  const rounds = Array.from(new Set(pairs.map(p => p.round))).sort();
  if (rounds.length === 3) return '6주반';
  if (rounds.length === 2) return `4주반 ${rounds.map(r => r.charAt(0)).join('·')}차`;
  if (rounds.length === 1) return `2주반 ${rounds[0]}`;
  return '날짜 미선택';
}

/**
 * @param {{round: string, ban: string}[]} pairs
 */
function banLabel_(pairs) {
  return Array.from(new Set(pairs.map(p => `${p.ban}반`))).join(', ') || '-';
}

/**
 * @param {string} subject
 * @param {string} round
 * @param {string} ban
 */
function classKey_(subject, round, ban) {
  return `${subject}|${round}|${ban}`;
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
  return ['o', 'y', 'yes', 'true', '1', '운영', '사용'].includes(normalizeText_(value).toLowerCase());
}

/**
 * 연락처 비교용 키: 숫자만 남긴다 (010-1234-5678 = 01012345678). 앞의 0이 빠진 숫자도 맞춘다.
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
 * @param {string} message
 */
function fail_(message) {
  return { ok: false, message };
}

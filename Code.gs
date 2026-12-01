// ===== 0. 설정 =====
const SHEET_CLUB  = '동아리';
const SHEET_APPLY = '신청';

// 🔬 동시 신청 실험 스위치 : true 로 바꾸면 '확인'과 '저장' 사이에 3초를 쉰다 (느린 서버 흉내)
const SLOW_MODE = true;

// 시트의 열 번호 (배열 번호라서 0부터 시작 : A열 = 0)
const CLUB  = { NAME: 0, CAPACITY: 1, PLACE: 2, DESC: 3 };
const APPLY = { TIME: 0, STUDENT_ID: 1, NAME: 2, CLUB: 3 };

// ===== 1. 웹앱 주소로 접속하면 가장 먼저 실행되는 함수 =====
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('동아리 신청')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ===== 2. 동아리 목록 + 신청 인원 (Read) =====
function getClubs() {
  const clubs = readClubs_();
  const applies = readApplies_();

  return clubs.map(c => ({
    name: c.name,
    capacity: c.capacity,
    place: c.place,
    desc: c.desc,
    count: applies.filter(r => r[APPLY.CLUB] === c.name).length   // 신청자 '수'만 보냄
  }));
}

// ===== 3. 동아리 신청 (Create) — 두 번째 버전 : 스크립트 잠금으로 한 번에 한 명씩 =====
function applyClub(form) {
  // (1) 입력값 검사 — 시트를 보지 않으므로 잠금 밖에 있어도 된다
  const studentId = String(form.studentId || '').trim();
  const name      = String(form.name || '').trim();
  const clubName  = String(form.club || '').trim();

  if (!/^\d{5}$/.test(studentId))          throw new Error('학번은 숫자 5자리로 입력하세요. (예: 20315)');
  if (name.length < 2 || name.length > 10) throw new Error('이름은 2~10자로 입력하세요.');

  // (2) 잠금 얻기 — 모든 사용자가 함께 쓰는 '스크립트 잠금'
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {                         // 최대 10초 동안 차례를 기다림
    // 정해진 시간 안에 차례가 오지 않으면 잠금 없이 진행하지 않고 오류로 막는다
    throw new Error('신청이 몰리고 있어요. 잠시 후 다시 신청해 주세요.');
  }

  try {
    // ===== 🔒 잠금 구역 시작 : 여기부터는 한 번에 한 명만 =====

    // (3) 읽기 + 확인 — 반드시 잠금 안에서 '지금' 시트를 읽는다
    const club = readClubs_().find(c => c.name === clubName);
    if (!club) throw new Error('없는 동아리입니다.');

    const applies = readApplies_();

    const mine = applies.find(r => r[APPLY.STUDENT_ID] === studentId);
    if (mine) throw new Error('이미 "' + mine[APPLY.CLUB] + '" 동아리에 신청했습니다. 한 사람은 한 동아리만 신청할 수 있어요.');

    const count = applies.filter(r => r[APPLY.CLUB] === clubName).length;
    if (count >= club.capacity) throw new Error('"' + clubName + '" 동아리는 정원이 다 찼습니다.');

    if (SLOW_MODE) Utilities.sleep(3000);              // 🔬 실험용 : 확인과 저장 사이를 일부러 벌림

    // (4) 저장
    const time = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss.SSS');
    getSheet_(SHEET_APPLY).appendRow([time, studentId, toSafe_(name), clubName]);

    SpreadsheetApp.flush();                            // 저장을 시트에 확실히 반영한 뒤에 잠금을 푼다

    // ===== 🔓 잠금 구역 끝 =====
  } finally {
    lock.releaseLock();                                // 위에서 오류가 나도 잠금은 반드시 풀린다
  }

  return getClubs();                                   // 최신 인원을 돌려줌 (읽기만 하므로 잠금 밖)
}

// ===== 4. 도우미 함수 =====
function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('"' + name + '" 시트를 찾을 수 없습니다. 시트 이름을 확인하세요.');
  return sheet;
}

function readClubs_() {
  const rows = getSheet_(SHEET_CLUB).getDataRange().getDisplayValues();
  rows.shift();                                        // 제목 행 제거
  return rows
    .filter(r => r[CLUB.NAME].trim() !== '')
    .map(r => ({
      name: r[CLUB.NAME],
      capacity: Number(r[CLUB.CAPACITY]),              // 글자 → 숫자
      place: r[CLUB.PLACE],
      desc: r[CLUB.DESC]
    }));
}

function readApplies_() {
  const rows = getSheet_(SHEET_APPLY).getDataRange().getDisplayValues();
  rows.shift();
  return rows.filter(r => r[APPLY.STUDENT_ID].trim() !== '');
}

function toSafe_(text) {
  // = + - @ 로 시작하면 시트가 수식으로 실행하므로 앞에 ' 를 붙여 글자로 저장
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

// ===== 5. 편집기에서 실행해 보는 테스트 함수 =====
function testGetClubs() {
  console.log(getClubs());
}

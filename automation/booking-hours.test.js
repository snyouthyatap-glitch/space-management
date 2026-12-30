const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const { createVirtualAppsScript } = require("../demo/virtual-apps-script");

const ROOMS = ["careerRoom1", "careerRoom2", "connectRoom"];
// [날짜, 커리어존 Room1·2, 커넥트룸]. null은 예약을 받지 않는 날이다.
const CASES = [
  ["2026-12-31", "13:00~21:00", "18:00~21:00"], // 목, 겨울 시간 시작 전날
  ["2027-01-01", null, null], // 신정
  ["2027-01-02", "09:00~18:00", "09:00~18:00"], // 토
  ["2027-01-03", null, null], // 일
  ["2027-01-04", null, null], // 월
  ["2027-01-05", "09:00~18:00", "09:00~18:00"], // 화
  ["2027-02-05", "09:00~18:00", "09:00~18:00"], // 금
  ["2027-02-06", null, null], // 설 연휴
  ["2027-02-07", null, null],
  ["2027-02-08", null, null],
  ["2027-02-09", null, null],
  ["2027-02-10", "09:00~18:00", "09:00~18:00"], // 수
  ["2027-02-27", "09:00~18:00", "09:00~18:00"], // 토, 겨울 시간 마지막 영업일
  ["2027-03-01", null, null], // 월, 삼일절
  ["2027-03-02", "13:00~21:00", "18:00~21:00"], // 화, 평소 시간 시작
  ["2027-03-06", "09:00~18:00", "09:00~18:00"], // 토
  ["2027-05-05", null, null], // 수, 어린이날
  ["2027-09-15", null, null], // 수, 추석
  ["2027-12-25", null, null], // 토, 성탄절
  ["2028-01-04", "13:00~21:00", "18:00~21:00"], // 겨울 시간은 2027년에만 적용한다
];

function setup(today = "2026-12-30") {
  const { context, constants } = createVirtualAppsScript();
  const { SHEET_NAMES, HEADERS } = constants;
  context.nowTime_ = () => "08:00";
  context.today_ = () => today; // 언제 돌려도 같은 결과가 나오게 한다.
  context.ensureDataSheetSchemas_();
  context.appendObjectRow_(SHEET_NAMES.MEMBERS, HEADERS.members, {
    memberId: "m-1", name: "가짜하나", gender: "여성", birthDate: "1998-03-02", phone: "01000001111",
    phoneLastDigits: "1111", status: "approved", role: "user", privacyConsent: true,
  });
  const submit = (room, date, startTime, endTime) => {
    context.today_ = () => date; // 당일 신청
    return submitOnly(room, date, startTime, endTime);
  };
  const submitOnly = (room, date, startTime, endTime) => context.handleSubmitSpaceReservationRequest_({
    memberId: "m-1", spaceType: room, placeId: room, date, startTime, endTime, purpose: "스터디", headcount: 1,
  });
  const requests = () => context.getRowsAsObjects_(SHEET_NAMES.RESERVATION_REQUESTS, HEADERS.reservationRequests);
  // 규칙이 생기기 전에 들어온 예약을 흉내 낸다.
  const oldRequest = (requestId, date, startTime, endTime) =>
    context.appendObjectRow_(SHEET_NAMES.RESERVATION_REQUESTS, HEADERS.reservationRequests, {
      requestId, status: "신청", memberId: "m-1", name: "가짜하나", spaceType: "connectRoom", placeId: "connectRoom",
      date, startTime, endTime, purpose: "스터디", headcount: 1, companionsJson: "[]",
    });
  return { context, submit, submitOnly, requests, oldRequest };
}

function loadWebRule() {
  const source = fs.readFileSync(path.join(__dirname, "../js/main.js"), "utf8");
  const dates = source.match(/const BOOKING_CLOSED_DATES = \[[\s\S]*?\];/)[0];
  const rule = source.match(/function bookingHoursForDate\([\s\S]*?\r?\n\}/)[0];
  return new Function(`${dates}\n${rule}\nreturn bookingHoursForDate;`)();
}

test("예약 가능 시간: 공간·날짜별 시간과 쉬는 날이 맞다", () => {
  const { context } = setup();
  CASES.forEach(([date, career, connect]) => {
    ROOMS.forEach((room) => {
      const hours = context.reservationHoursForDate_(room, date);
      assert.equal(hours && `${hours.start}~${hours.end}`, room === "connectRoom" ? connect : career, `${date} ${room}`);
    });
  });
});

test("예약 가능 시간: 이용자 웹과 서버가 2년 내내 같은 규칙을 쓴다", () => {
  const { context } = setup();
  const web = loadWebRule();
  const text = (hour) => `${String(hour).padStart(2, "0")}:00`;
  for (let time = Date.UTC(2026, 11, 1); time < Date.UTC(2028, 11, 1); time += 86400000) {
    const date = new Date(time).toISOString().slice(0, 10);
    ROOMS.forEach((room) => {
      const hours = web(room, date);
      const server = context.reservationHoursForDate_(room, date);
      assert.equal(hours && `${text(hours.start)}~${text(hours.end)}`, server && `${server.start}~${server.end}`, `${date} ${room}`);
    });
  }
});

test("새 웹 예약 신청: 운영시간 밖과 쉬는 날은 서버가 거절한다", () => {
  const { submit, requests } = setup();
  assert.throws(() => submit("connectRoom", "2027-03-02", "17:30", "19:00"), /18:00~21:00 사이에만/);
  assert.throws(() => submit("careerRoom1", "2027-03-02", "12:30", "14:00"), /13:00~21:00 사이에만/);
  assert.throws(() => submit("careerRoom2", "2027-01-05", "17:30", "18:30"), /09:00~18:00 사이에만/);
  ["2027-01-01", "2027-01-03", "2027-01-04", "2027-02-09"].forEach((date) => {
    ROOMS.forEach((room) => assert.throws(() => submit(room, date, "10:00", "11:00"), /예약을 받지 않는 날/));
  });
  assert.equal(requests().length, 0);
  assert.equal(submit("connectRoom", "2027-01-05", "09:00", "18:00").ok, true);
  assert.equal(submit("careerRoom1", "2027-03-02", "13:00", "21:00").ok, true);
  assert.equal(submit("connectRoom", "2027-03-02", "18:00", "21:00").ok, true);
});

test("새 웹 예약 신청: 당일만 받고 내일 이후와 지난 날짜는 거절한다", () => {
  const { submitOnly, requests } = setup("2027-03-03");
  ["2027-03-04", "2027-04-01"].forEach((date) => {
    assert.throws(() => submitOnly("connectRoom", date, "18:00", "19:00"), /당일만/);
  });
  assert.throws(() => submitOnly("connectRoom", "2027-03-02", "18:00", "19:00"), /날짜를 확인/);
  assert.equal(requests().length, 0);
  assert.equal(submitOnly("connectRoom", "2027-03-03", "18:00", "19:00").ok, true);
});

test("새 웹 예약 신청: 이미 지난 시작 시간은 거절한다", () => {
  const { context, submit } = setup();
  context.nowTime_ = () => "15:10";
  assert.throws(() => submit("careerRoom1", "2027-03-02", "15:00", "16:00"), /지난 시작 시간/);
  assert.equal(submit("careerRoom1", "2027-03-02", "15:30", "16:00").ok, true);
  // 정각이 되면 그 시간 신청은 자동 취소 대상이라 받지 않는다.
  context.nowTime_ = () => "16:00";
  assert.throws(() => submit("careerRoom1", "2027-03-02", "16:00", "17:00"), /지난 시작 시간/);
});

test("이미 들어온 예약: 새 운영시간 밖이어도 승인·취소·일지 제출이 된다", () => {
  const { context, requests, oldRequest } = setup();
  const today = context.Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd");
  context.today_ = () => today;
  oldRequest("old-1", "2027-01-04", "19:00", "20:00"); // 월요일
  oldRequest("old-2", "2027-01-04", "20:00", "21:00");
  oldRequest("old-3", today, "07:00", "08:00"); // 어느 날이든 운영시간 밖
  const update = (id, status) => context.handleAdminUpdateReservationRequestStatus_({ reservationRequestId: id, status });
  assert.equal(update("old-1", "승인").status, "승인");
  assert.equal(update("old-2", "취소").status, "취소");
  assert.equal(update("old-3", "승인").status, "승인");
  context.handleSubmitVisitLog_({ memberId: "m-1" });
  assert.equal(context.handleSubmitReservationUsage_({ memberId: "m-1", reservationId: "web:old-3" }).ok, true);
  assert.deepEqual(requests().map((row) => row.status).join(","), "승인,취소,일지제출완료");
});

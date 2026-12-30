const assert = require("node:assert/strict");
const test = require("node:test");
const { createVirtualAppsScript } = require("../demo/virtual-apps-script");

// 가상 시트에서 실제 서버 코드(APPS_SCRIPT_READY.gs)를 돌린다. 이름·번호는 가짜다.
function setup() {
  const { context, constants } = createVirtualAppsScript();
  const { SHEET_NAMES, HEADERS } = constants;
  context.ensureDataSheetSchemas_();
  // 공휴일이 아닌 가까운 토요일(늘 09:00~18:00)로 고정해, 언제 돌려도 운영시간에 걸리지 않게 한다.
  const format = (value) => new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Seoul" }).format(value);
  const date = Array.from({ length: 30 }, (_, index) => format(new Date(Date.now() + (index + 3) * 86400000)))
    .find((value) => new Date(`${value}T00:00:00Z`).getUTCDay() === 6 && context.reservationHoursForDate_("connectRoom", value));
  context.today_ = () => date; // 웹 예약은 당일만 받으므로 그날 아침으로 맞춘다.
  context.nowTime_ = () => "08:00";
  context.appendObjectRow_(SHEET_NAMES.MEMBERS, HEADERS.members, {
    memberId: "m-1", name: "가짜회원", gender: "여성", birthDate: "1998-03-02", phone: "01000001111",
    phoneLastDigits: "1111", status: "approved", role: "user", privacyConsent: true,
  });
  const available = (spaceType) =>
    context.handleGetSpaceAvailability_({ spaceType, placeId: spaceType, date })
      .reservations.map((item) => `${item.startTime}~${item.endTime}`).join(",");
  const request = (spaceType, startTime, endTime) => context.handleSubmitSpaceReservationRequest_({
    memberId: "m-1", spaceType, placeId: spaceType, date, startTime, endTime, purpose: "스터디", headcount: 1, companions: [],
  });
  const addNaver = (reservationId, status, startTime, endTime, spaceType) =>
    context.appendObjectRow_(SHEET_NAMES.NAVER_SYNC, HEADERS.naverSync, {
      reservationId, status, usageDate: date, startTime, endTime, spaceType, bookerName: "가*짜", headcount: 1,
    });
  return { context, date, available, request, addNaver };
}

test("웹 예약: 확정된 네이버 예약 시간은 막고, 끝나는 시각부터는 받는다", () => {
  const { available, request, addNaver } = setup();
  addNaver("100", "확정", "10:00", "12:00", "connectRoom");
  addNaver("101", "취소", "15:00", "16:00", "connectRoom");
  assert.equal(available("connectRoom"), "10:00~12:00");
  assert.throws(() => request("connectRoom", "11:30", "12:30"), /이미 예약/);
  assert.equal(request("connectRoom", "12:00", "13:00").ok, true);
  assert.equal(request("connectRoom", "15:00", "16:00").ok, true);
});

test("웹 예약: 네이버 확정 대기 시간도 막고, 목록에서 빠지면 다시 연다", () => {
  const { context, date, available, request } = setup();
  const saved = context.handleAdminSetNaverPendingHolds_({
    holds: [`200|${date}|13:00|15:00|connectRoom`, "201|2020-01-01|13:00|15:00|connectRoom", "잘못된 값"],
  });
  assert.equal(saved.count, 1);
  assert.equal(available("connectRoom"), "13:00~15:00");
  assert.equal(available("careerRoom1"), "");
  assert.throws(() => request("connectRoom", "14:30", "16:00"), /이미 예약/);
  context.handleAdminSetNaverPendingHolds_({ holds: [] });
  assert.equal(available("connectRoom"), "");
  assert.equal(request("connectRoom", "14:30", "16:00").ok, true);
});

test("웹 예약: 확정 대기 건이 확정돼 시트에 들어오면 한 번만 보인다", () => {
  const { context, date, available, addNaver } = setup();
  context.handleAdminSetNaverPendingHolds_({ holds: [`300|${date}|13:00|15:00|connectRoom`] });
  addNaver("300", "확정", "13:00", "15:00", "connectRoom");
  assert.equal(available("connectRoom"), "13:00~15:00");
});

test("네이버 확정 대기 시간 바꾸기는 관리자 인증이 있어야 한다", () => {
  const { context } = setup();
  assert.throws(() => context.dispatchWebAction_("adminSetNaverPendingHolds", { holds: [] }), /인증/);
});

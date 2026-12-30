const assert = require("node:assert/strict");
const test = require("node:test");
const { createVirtualAppsScript } = require("../demo/virtual-apps-script");

// 가상 시트에서 실제 서버 코드(APPS_SCRIPT_READY.gs)를 돌린다. 이름·번호는 가짜다.
function setup() {
  const { context, constants } = createVirtualAppsScript();
  const { SHEET_NAMES, HEADERS } = constants;
  context.ensureDataSheetSchemas_();
  const date = context.today_();
  [["m-1", "가짜하나", "01000001111"], ["m-2", "가짜둘", "01000002222"]].forEach(([memberId, name, phone]) =>
    context.appendObjectRow_(SHEET_NAMES.MEMBERS, HEADERS.members, {
      memberId, name, gender: "여성", birthDate: "1998-03-02", phone,
      phoneLastDigits: phone.slice(-4), status: "approved", role: "user", privacyConsent: true,
    }));
  const visits = () => context.getRowsAsObjects_(SHEET_NAMES.VISIT_LOGS, HEADERS.visitLogs);
  const event = (people, extra = {}) => context.handleAdminAddEventVisits_({
    date, batchId: "batch00001", title: "월간 이벤트", offset: 0, people, ...extra,
  });
  const report = () => context.handleAdminMonthlyPerformance_({ startDate: date, endDate: date });
  const room = (extra = {}) => context.handleAdminAddRoomLog_({
    date, requestId: "request0001", spaceType: "connectRoom", startTime: "13:00", endTime: "15:00",
    purpose: "소모임", memberId: "m-1", companions: [{ gender: "남성", age: 27 }], unknownCount: 3, addVisit: true, ...extra,
  });
  const list = () => context.handleAdminListStaffEntries_({ month: date.slice(0, 7) }).entries;
  return { context, SHEET_NAMES, HEADERS, date, visits, event, report, room, list };
}

test("행사 명단: 당일 방문 수와 실적에 나이와 상관없이 모두 들어간다", () => {
  const { context, event, visits, report } = setup();
  assert.equal(context.getStaffDashboardSummary_().visitorStats.daily, 0); // 캐시가 있어도 바로 바뀌어야 한다.
  const result = event([
    { n: "가짜하나", g: "여성", p: "010-0000-1111" },
    { n: "손님", g: "남성", a: 52, p: "01099998888" },
    {}, {},
  ]);
  assert.deepEqual([result.added, result.linked, result.skipped.length], [4, 1, 0]);
  assert.equal(context.getStaffDashboardSummary_().visitorStats.daily, 4);
  const visit = report().summary.find((item) => item.key === "visit");
  assert.deepEqual([visit.totalUsers, visit.uniqueUsers], [4, 4]);
  assert.equal(report().daily.visit[0].unknown, 2);
  // 회원이 아닌 사람의 이름·연락처는 시트에 남기지 않는다.
  assert.equal(JSON.stringify(visits()).includes("손님"), false);
  assert.equal(JSON.stringify(visits()).includes("99998888"), false);
  assert.equal(context.hasVisitLog_("m-1", context.today_()), true);
});

test("행사 명단: 이미 QR로 체크인한 사람은 빼고, 같은 요청은 한 번만 저장한다", () => {
  const { context, event, visits } = setup();
  context.handleSubmitVisitLog_({ memberId: "m-1" });
  context.handleSubmitVisitLog_({ memberId: "m-2" });
  const people = [{ n: "가짜하나", p: "01000001111" }, { n: "가짜둘" }, { n: "새사람" }];
  const preview = event(people, { preview: true });
  assert.deepEqual(Array.from(preview.skipped), ["가짜하나", "가짜둘"]);
  assert.equal(visits().length, 2);
  event(people);
  assert.equal(event(people).added, 1);
  assert.equal(visits().length, 3);
});

test("행사 명단: 알림 이력에는 한 건으로 보이고 미래 날짜는 막는다", () => {
  const { context, event } = setup();
  event([{}, {}, {}]);
  const events = context.getStaffDashboardEvents_(100);
  assert.deepEqual(Array.from(events, (item) => item.name), ["월간 이벤트"]);
  assert.throws(() => event([{}], { date: "2999-01-01" }), /미래 날짜/);
  assert.throws(() => event([{}], { title: " " }), /행사 이름/);
});

test("공간일지: 모르는 인원까지 인원수에 들어가고 겹치는 시간은 막는다", () => {
  const { context, SHEET_NAMES, HEADERS, date, room, report, visits } = setup();
  const saved = room();
  assert.deepEqual([saved.headcount, saved.visitCreated], [5, true]);
  assert.equal(visits().length, 1);
  assert.equal(report().daily.connect[0].total, 5);
  assert.equal(report().daily.connect[0].unknown, 3);
  assert.throws(() => room({ requestId: "request0002", startTime: "14:00", endTime: "16:00" }), /이미 제출된/);
  const career = room({
    requestId: "request0003", spaceType: "careerRoom2", memberId: "", addVisit: false,
    guest: { name: "외부 단체", gender: "남성", age: 30 }, companions: [], unknownCount: 1,
  });
  assert.equal(career.headcount, 2);
  assert.equal(report().daily.career[0].total, 2);
  context.appendObjectRow_(SHEET_NAMES.NAVER_SYNC, HEADERS.naverSync, {
    reservationId: "100", status: "확정", usageDate: date, startTime: "17:00", endTime: "18:00", spaceType: "connectRoom",
  });
  assert.throws(() => room({ requestId: "request0004", startTime: "17:30", endTime: "19:00" }), /대리 제출/);
});

test("등록 내역: 직접 등록한 것만 보이고, 지우면 그 기록만 없어진다", () => {
  const { context, event, room, list, visits, report } = setup();
  context.handleSubmitVisitLog_({ memberId: "m-2" });
  event([{}, {}]);
  event([{}], { offset: 2 });
  room();
  assert.deepEqual(Array.from(list(), (item) => `${item.kind}:${item.headcount}`).sort(), ["공간일지:5", "행사 방문:3"]);
  assert.equal(context.handleAdminDeleteStaffEntry_({ id: "event:batch00001" }).deleted, 3);
  assert.equal(visits().length, 2);
  assert.equal(context.handleAdminDeleteStaffEntry_({ id: "room:request0001" }).deleted, 1);
  assert.deepEqual(Array.from(visits(), (row) => row.userId), ["m-2"]);
  assert.equal(list().length, 0);
  assert.equal(report().totalUsers, 1);
});

test("직접 등록은 관리자 인증이 있어야 한다", () => {
  const { context } = setup();
  for (const action of ["adminAddEventVisits", "adminAddRoomLog", "adminListStaffEntries", "adminDeleteStaffEntry"])
    assert.throws(() => context.dispatchWebAction_(action, {}), /인증/);
});

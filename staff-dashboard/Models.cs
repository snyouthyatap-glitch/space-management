using System.Text.Json.Serialization;

namespace YouthSpring.StaffDashboard;

internal sealed class DashboardSettings
{
    public string AppsScriptUrl { get; set; } =
        "https://script.google.com/macros/s/AKfycbyYkhXruzoj25GmeWRqlKwz9kcLlHPk5BOWxsfHc_gcsEyVYpiXXlgkwIrtAWaGTizk/exec";
    public string ProtectedPassword { get; set; } = "";
    public string ProtectedNaverId { get; set; } = "";
    public string ProtectedNaverPassword { get; set; } = "";
    public int PollSeconds { get; set; } = 30;
}

internal sealed class LocalState
{
    public bool InitialSyncCompleted { get; set; }
    public List<StaffEvent> Events { get; set; } = [];

    // '내 일정' 기능은 제거했다. 예전에 저장한 일정이 상태 파일에서 지워지지 않도록 값만 보존한다.
    public List<CalendarNote> CalendarNotes { get; set; } = [];
}

internal sealed class CalendarNote
{
    public string Id { get; set; } = "";
    public string Date { get; set; } = "";
    public string Text { get; set; } = "";
    public bool Done { get; set; }
    public string CreatedAt { get; set; } = "";
}

internal sealed class StaffEvent
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";

    [JsonPropertyName("category")]
    public string Category { get; set; } = "";

    [JsonPropertyName("categoryLabel")]
    public string CategoryLabel { get; set; } = "";

    [JsonPropertyName("notificationEligible")]
    public bool NotificationEligible { get; set; }

    [JsonPropertyName("origin")]
    public string Origin { get; set; } = "";

    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("startTime")]
    public string StartTime { get; set; } = "";

    [JsonPropertyName("endTime")]
    public string EndTime { get; set; } = "";

    [JsonPropertyName("purpose")]
    public string Purpose { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; } = 1;

    [JsonPropertyName("occurredAt")]
    public string OccurredAt { get; set; } = "";

    public bool IsRead { get; set; }
}

internal sealed class Reservation
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";

    [JsonPropertyName("source")]
    public string Source { get; set; } = "";

    [JsonPropertyName("memberId")]
    public string MemberId { get; set; } = "";

    [JsonPropertyName("status")]
    public string Status { get; set; } = "";

    [JsonPropertyName("bookerName")]
    public string BookerName { get; set; } = "";

    [JsonPropertyName("phoneTail")]
    public string PhoneTail { get; set; } = "";

    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("spaceType")]
    public string SpaceType { get; set; } = "";

    [JsonPropertyName("placeName")]
    public string PlaceName { get; set; } = "";

    [JsonPropertyName("startTime")]
    public string StartTime { get; set; } = "";

    [JsonPropertyName("endTime")]
    public string EndTime { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; } = 1;

    [JsonPropertyName("purpose")]
    public string Purpose { get; set; } = "";

    [JsonPropertyName("cancelled")]
    public bool Cancelled { get; set; }

    [JsonPropertyName("submitted")]
    public bool Submitted { get; set; }
}

internal sealed class CalendarEntry
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";

    // 웹 예약 신청 시각(yyyy-MM-dd HH:mm:ss). 미승인 확인창에 쓴다.
    [JsonPropertyName("requestedAt")]
    public string RequestedAt { get; set; } = "";

    [JsonPropertyName("source")]
    public string Source { get; set; } = "";

    [JsonPropertyName("memberId")]
    public string MemberId { get; set; } = "";

    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("startTime")]
    public string StartTime { get; set; } = "";

    [JsonPropertyName("endTime")]
    public string EndTime { get; set; } = "";

    [JsonPropertyName("placeName")]
    public string PlaceName { get; set; } = "";

    [JsonPropertyName("spaceType")]
    public string SpaceType { get; set; } = "";

    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("purpose")]
    public string Purpose { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; } = 1;

    [JsonPropertyName("status")]
    public string Status { get; set; } = "";

    [JsonPropertyName("cancelled")]
    public bool Cancelled { get; set; }

    [JsonPropertyName("submitted")]
    public bool Submitted { get; set; }

    [JsonIgnore]
    public bool CheckedIn { get; set; }

    // 서버 시트(네이버 예약)에 저장된 연락처 뒷 4자리. 서버가 회원 확인에 쓰는 값이다.
    [JsonPropertyName("phoneTail")]
    public string PhoneTail { get; set; } = "";

    // 이번에 네이버에서 읽어 온 연락처 뒷 4자리(대리예약이면 방문자 연락처)
    [JsonIgnore]
    public string NaverPhoneTail { get; set; } = "";
}

internal sealed class StaffCheckIn
{
    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("memberId")]
    public string MemberId { get; set; } = "";
}

internal sealed class NaverBookingSnapshot
{
    public List<NaverBookingReservation> PendingConfirm { get; init; } = [];
    public List<NaverBookingReservation> TodayUse { get; init; } = [];
    public List<NaverBookingReservation> TodayCancel { get; init; } = [];
    // 이용일 기준 오늘부터 30일 목록(모든 상태). 서버 '네이버 예약' 시트를 미리 맞추는 데 쓴다.
    public List<NaverBookingReservation> Upcoming { get; init; } = [];
    // 확정 대기 전체(알림용 1주일 제한 없음). 웹 예약에서 그 시간을 막는 데 쓴다.
    public List<NaverBookingReservation> AllPending { get; init; } = [];
}

internal sealed class NaverBookingReservation
{
    public string ReservationNo { get; init; } = "";
    public string ProductName { get; init; } = "";
    public string BookerName { get; init; } = "";
    // 수집 스크립트가 고른 연락처(대리예약이면 방문자 연락처)
    public string Phone { get; init; } = "";
    // 네이버 목록에 '변경' 표시가 붙은 예약(날짜·시간 등이 바뀐 예약)
    public bool Changed { get; init; }
    public string Status { get; init; } = "";
    public string UseDateTime { get; init; } = "";
    public string Purpose { get; init; } = "";
    public int Headcount { get; init; } = 1;
    public string RawText { get; init; } = "";
}

internal sealed class NaverReservationEnsureResult
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("created")]
    public bool Created { get; set; }

    [JsonPropertyName("updated")]
    public bool Updated { get; set; }

    [JsonPropertyName("changedFields")]
    public List<string> ChangedFields { get; set; } = [];

    [JsonPropertyName("reservationId")]
    public string ReservationId { get; set; } = "";
}

internal sealed class NaverPendingHoldsResult
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";
}

internal sealed class NaverReservationEnsureBatchResult
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("results")]
    public List<NaverReservationEnsureResult> Results { get; set; } = [];
}

internal sealed class ReservationRequest
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";

    [JsonPropertyName("requestedAt")]
    public string RequestedAt { get; set; } = "";

    [JsonPropertyName("requestId")]
    public string RequestId { get; set; } = "";

    [JsonPropertyName("memberId")]
    public string MemberId { get; set; } = "";

    [JsonPropertyName("status")]
    public string Status { get; set; } = "";

    [JsonPropertyName("bookerName")]
    public string BookerName { get; set; } = "";

    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("startTime")]
    public string StartTime { get; set; } = "";

    [JsonPropertyName("endTime")]
    public string EndTime { get; set; } = "";

    [JsonPropertyName("placeName")]
    public string PlaceName { get; set; } = "";

    [JsonPropertyName("spaceLabel")]
    public string SpaceLabel { get; set; } = "";

    [JsonPropertyName("spaceType")]
    public string SpaceType { get; set; } = "";

    [JsonPropertyName("room")]
    public string Room { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; } = 1;

    [JsonPropertyName("purpose")]
    public string Purpose { get; set; } = "";

    [JsonPropertyName("submitted")]
    public bool Submitted { get; set; }
}

internal sealed class VisitorStats
{
    [JsonPropertyName("daily")]
    public int Daily { get; set; }

    [JsonPropertyName("weekly")]
    public int Weekly { get; set; }

    [JsonPropertyName("monthly")]
    public int Monthly { get; set; }
}

internal sealed class DashboardSummary
{
    [JsonPropertyName("visitorStats")]
    public VisitorStats VisitorStats { get; set; } = new();

    [JsonPropertyName("activeMemberCount")]
    public int ActiveMemberCount { get; set; }

    [JsonPropertyName("weekStart")]
    public string WeekStart { get; set; } = "";

    [JsonPropertyName("monthStart")]
    public string MonthStart { get; set; } = "";
}

internal sealed class DashboardSnapshot
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("serverTime")]
    public string ServerTime { get; set; } = "";

    [JsonPropertyName("events")]
    public List<StaffEvent> Events { get; set; } = [];

    [JsonPropertyName("todayReservations")]
    public List<Reservation> TodayReservations { get; set; } = [];

    [JsonPropertyName("calendarEntries")]
    public List<CalendarEntry> CalendarEntries { get; set; } = [];

    [JsonPropertyName("checkIns")]
    public List<StaffCheckIn> CheckIns { get; set; } = [];

    [JsonPropertyName("reservationRequests")]
    public List<ReservationRequest> ReservationRequests { get; set; } = [];

    [JsonPropertyName("summary")]
    public DashboardSummary Summary { get; set; } = new();
}

internal sealed class ReservationStatusUpdate
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("reservationId")]
    public string ReservationId { get; set; } = "";

    [JsonPropertyName("status")]
    public string Status { get; set; } = "";

    [JsonPropertyName("cancelled")]
    public bool Cancelled { get; set; }

    [JsonPropertyName("usageLogged")]
    public bool UsageLogged { get; set; }
}

internal sealed class AdminMemberLookup
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("member")]
    public AdminMember Member { get; set; } = new();

    [JsonPropertyName("members")]
    public List<AdminMember> Members { get; set; } = [];
}

internal sealed class AdminMember
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";

    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("gender")]
    public string Gender { get; set; } = "";

    [JsonPropertyName("age")]
    public int Age { get; set; }

    [JsonPropertyName("birthDate")]
    public string BirthDate { get; set; } = "";

    [JsonPropertyName("phone")]
    public string Phone { get; set; } = "";

    [JsonPropertyName("phoneLastDigits")]
    public string PhoneLastDigits { get; set; } = "";
}

// 일지 대리 제출(adminCompleteReservationUsage)의 동반 이용자 정보
internal sealed class ManualCompanion
{
    [JsonPropertyName("gender")]
    public string Gender { get; set; } = "";

    [JsonPropertyName("age")]
    public int Age { get; set; }
}

// 행사 명단 한 사람. AgeOrBirth는 "27" 또는 "1998-03-02"이고, 모르는 값은 빈칸이다.
internal sealed class RosterPerson
{
    public string Name { get; set; } = "";
    public string Gender { get; set; } = "";
    public string AgeOrBirth { get; set; } = "";
    public string Phone { get; set; } = "";
}

internal sealed class RosterReadResult
{
    public List<RosterPerson> People { get; set; } = [];
    public int DuplicateCount { get; set; }
    public int AbsentCount { get; set; }
}

internal sealed class EventVisitResult
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("added")]
    public int Added { get; set; }

    [JsonPropertyName("linked")]
    public int Linked { get; set; }

    [JsonPropertyName("skipped")]
    public List<string> Skipped { get; set; } = [];

    [JsonPropertyName("sameDayEvents")]
    public List<StaffEntry> SameDayEvents { get; set; } = [];
}

// 직원이 직접 등록한 기록 한 건(행사 방문 묶음 또는 공간일지)
internal sealed class StaffEntry
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";

    [JsonPropertyName("kind")]
    public string Kind { get; set; } = "";

    [JsonPropertyName("title")]
    public string Title { get; set; } = "";

    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; }

    [JsonPropertyName("createdAt")]
    public string CreatedAt { get; set; } = "";
}

internal sealed class StaffEntryList
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("entries")]
    public List<StaffEntry> Entries { get; set; } = [];
}

internal sealed class StaffEntryDeleteResult
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("deleted")]
    public int Deleted { get; set; }
}

internal sealed class RoomLogGuest
{
    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("gender")]
    public string Gender { get; set; } = "";

    [JsonPropertyName("age")]
    public int Age { get; set; }
}

internal sealed class RoomLogRequest
{
    public string Date { get; set; } = "";
    public string SpaceType { get; set; } = "";
    public string StartTime { get; set; } = "";
    public string EndTime { get; set; } = "";
    public string Purpose { get; set; } = "";
    public string MemberId { get; set; } = "";
    public RoomLogGuest? Guest { get; set; }
    public List<ManualCompanion> Companions { get; } = [];
    public int UnknownCount { get; set; }
    public bool AddVisit { get; set; }
}

internal sealed class RoomLogResult
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; }

    [JsonPropertyName("visitCreated")]
    public bool VisitCreated { get; set; }
}

internal sealed class AdminChallenge
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("challenge")]
    public string Challenge { get; set; } = "";
}

internal sealed class AdminLogin
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("sessionToken")]
    public string SessionToken { get; set; } = "";
}

internal sealed class MonthlyPerformanceReport
{
    [JsonPropertyName("ok")]
    public bool Ok { get; set; }

    [JsonPropertyName("error")]
    public string Error { get; set; } = "";

    [JsonPropertyName("month")]
    public string Month { get; set; } = "";

    [JsonPropertyName("startDate")]
    public string StartDate { get; set; } = "";

    [JsonPropertyName("endDate")]
    public string EndDate { get; set; } = "";

    // 엑셀 제목에 쓰는 기간 이름. 예) "2026-11 월간", "2026-09-01 ~ 2026-11-12"
    [JsonIgnore]
    public string PeriodTitle =>
        !string.IsNullOrWhiteSpace(Month) ? $"{Month} 월간"
        : !string.IsNullOrWhiteSpace(StartDate) ? $"{StartDate} ~ {EndDate}"
        : "";

    [JsonPropertyName("generatedAt")]
    public string GeneratedAt { get; set; } = "";

    [JsonPropertyName("summary")]
    public List<PerformanceSummaryRow> Summary { get; set; } = [];

    [JsonPropertyName("totalUsers")]
    public int TotalUsers { get; set; }

    [JsonPropertyName("totalUniqueUsers")]
    public int TotalUniqueUsers { get; set; }

    [JsonPropertyName("daily")]
    public PerformanceDailyGroups Daily { get; set; } = new();

    [JsonPropertyName("simplified")]
    public PerformanceSimplifiedGroups Simplified { get; set; } = new();

    [JsonPropertyName("uniqueBasis")]
    public string UniqueBasis { get; set; } = "";
}

internal sealed class PerformanceSummaryRow
{
    [JsonPropertyName("key")]
    public string Key { get; set; } = "";

    [JsonPropertyName("label")]
    public string Label { get; set; } = "";

    [JsonPropertyName("uniqueUsers")]
    public int UniqueUsers { get; set; }

    [JsonPropertyName("totalUsers")]
    public int TotalUsers { get; set; }
}

internal sealed class PerformanceDailyGroups
{
    [JsonPropertyName("visit")]
    public List<PerformanceDailyRow> Visit { get; set; } = [];

    [JsonPropertyName("connect")]
    public List<PerformanceDailyRow> Connect { get; set; } = [];

    [JsonPropertyName("career")]
    public List<PerformanceDailyRow> Career { get; set; } = [];

    [JsonPropertyName("printer")]
    public List<PerformanceDailyRow> Printer { get; set; } = [];
}

internal sealed class PerformanceDailyRow
{
    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("maleUnder19")]
    public int MaleUnder19 { get; set; }

    [JsonPropertyName("femaleUnder19")]
    public int FemaleUnder19 { get; set; }

    [JsonPropertyName("male20To24")]
    public int Male20To24 { get; set; }

    [JsonPropertyName("female20To24")]
    public int Female20To24 { get; set; }

    [JsonPropertyName("male25To29")]
    public int Male25To29 { get; set; }

    [JsonPropertyName("female25To29")]
    public int Female25To29 { get; set; }

    [JsonPropertyName("male30To34")]
    public int Male30To34 { get; set; }

    [JsonPropertyName("female30To34")]
    public int Female30To34 { get; set; }

    [JsonPropertyName("male35To39")]
    public int Male35To39 { get; set; }

    [JsonPropertyName("female35To39")]
    public int Female35To39 { get; set; }

    [JsonPropertyName("male40Plus")]
    public int Male40Plus { get; set; }

    [JsonPropertyName("female40Plus")]
    public int Female40Plus { get; set; }

    [JsonPropertyName("unknown")]
    public int Unknown { get; set; }

    [JsonPropertyName("total")]
    public int Total { get; set; }
}

internal sealed class PerformanceSimplifiedGroups
{
    [JsonPropertyName("visit")]
    public List<PerformanceVisitSimplifiedRow> Visit { get; set; } = [];

    [JsonPropertyName("printer")]
    public List<PerformancePrinterSimplifiedRow> Printer { get; set; } = [];

    [JsonPropertyName("career")]
    public List<PerformanceRoomSimplifiedRow> Career { get; set; } = [];

    [JsonPropertyName("connect")]
    public List<PerformanceRoomSimplifiedRow> Connect { get; set; } = [];
}

internal class PerformanceVisitSimplifiedRow
{
    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("gender")]
    public string Gender { get; set; } = "";

    [JsonPropertyName("age")]
    public int Age { get; set; }
}

internal sealed class PerformancePrinterSimplifiedRow : PerformanceVisitSimplifiedRow
{
    [JsonPropertyName("count")]
    public int Count { get; set; }
}

internal sealed class PerformanceRoomSimplifiedRow
{
    [JsonPropertyName("date")]
    public string Date { get; set; } = "";

    [JsonPropertyName("space")]
    public string Space { get; set; } = "";

    [JsonPropertyName("purpose")]
    public string Purpose { get; set; } = "";

    [JsonPropertyName("headcount")]
    public int Headcount { get; set; }

    [JsonPropertyName("note")]
    public string Note { get; set; } = "";

    [JsonPropertyName("startTime")]
    public string StartTime { get; set; } = "";

    [JsonPropertyName("endTime")]
    public string EndTime { get; set; } = "";

    [JsonPropertyName("male20s")]
    public int Male20s { get; set; }

    [JsonPropertyName("female20s")]
    public int Female20s { get; set; }

    [JsonPropertyName("male30s")]
    public int Male30s { get; set; }

    [JsonPropertyName("female30s")]
    public int Female30s { get; set; }

    [JsonPropertyName("maleUnder19")]
    public int MaleUnder19 { get; set; }

    [JsonPropertyName("femaleUnder19")]
    public int FemaleUnder19 { get; set; }

    [JsonPropertyName("male40Plus")]
    public int Male40Plus { get; set; }

    [JsonPropertyName("female40Plus")]
    public int Female40Plus { get; set; }
}

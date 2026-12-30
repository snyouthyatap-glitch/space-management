using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace YouthSpring.StaffDashboard;

internal sealed class AppsScriptClient
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true
    };

    private readonly HttpClient _httpClient;

    private string _sessionToken = "";

    public AppsScriptClient(HttpClient? httpClient = null)
    {
        _httpClient = httpClient ?? new HttpClient();
        _httpClient.Timeout = TimeSpan.FromSeconds(90);
    }

    public async Task<DashboardSnapshot> GetSnapshotAsync(
        DashboardSettings settings,
        string password,
        string calendarMonth,
        int eventLimit,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.AppsScriptUrl))
            throw new InvalidOperationException("Apps Script 주소를 설정해 주세요.");
        if (string.IsNullOrWhiteSpace(password))
            throw new InvalidOperationException("관리자 비밀번호를 설정해 주세요.");

        if (string.IsNullOrWhiteSpace(_sessionToken))
            await LoginAsync(settings.AppsScriptUrl, password, cancellationToken);

        var snapshot = await GetAsync<DashboardSnapshot>(
            settings.AppsScriptUrl,
            "adminDashboardSnapshot",
            new { adminSession = _sessionToken, limit = eventLimit, calendarMonth },
            cancellationToken);

        if (!snapshot.Ok && snapshot.Error.Contains("인증", StringComparison.Ordinal))
        {
            _sessionToken = "";
            await LoginAsync(settings.AppsScriptUrl, password, cancellationToken);
            snapshot = await GetAsync<DashboardSnapshot>(
                settings.AppsScriptUrl,
                "adminDashboardSnapshot",
                new { adminSession = _sessionToken, limit = eventLimit, calendarMonth },
                cancellationToken);
        }

        if (!snapshot.Ok)
            throw new InvalidOperationException(snapshot.Error);
        return snapshot;
    }

    public async Task<ReservationStatusUpdate> UpdateReservationStatusAsync(
        DashboardSettings settings,
        string password,
        string reservationId,
        string status,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(settings.AppsScriptUrl))
            throw new InvalidOperationException("Apps Script 주소를 설정해 주세요.");
        if (string.IsNullOrWhiteSpace(password))
            throw new InvalidOperationException("관리자 비밀번호를 설정해 주세요.");

        if (string.IsNullOrWhiteSpace(_sessionToken))
            await LoginAsync(settings.AppsScriptUrl, password, cancellationToken);

        var result = await GetAsync<ReservationStatusUpdate>(
            settings.AppsScriptUrl,
            "adminUpdateReservationStatus",
            new { adminSession = _sessionToken, reservationId, status },
            cancellationToken);

        if (!result.Ok && result.Error.Contains("인증", StringComparison.Ordinal))
        {
            _sessionToken = "";
            await LoginAsync(settings.AppsScriptUrl, password, cancellationToken);
            result = await GetAsync<ReservationStatusUpdate>(
                settings.AppsScriptUrl,
                "adminUpdateReservationStatus",
                new { adminSession = _sessionToken, reservationId, status },
                cancellationToken);
        }

        if (!result.Ok)
            throw new InvalidOperationException(result.Error);
        return result;
    }

    public Task<ReservationStatusUpdate> UpdateReservationRequestStatusAsync(
        DashboardSettings settings,
        string password,
        string reservationRequestId,
        string status,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<ReservationStatusUpdate>(
            settings,
            password,
            "adminUpdateReservationRequestStatus",
            session => new { adminSession = session, reservationRequestId, status },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    // 네이버 화면에서 읽은 오늘 예약을 서버 '네이버 예약' 시트에 맞춘다(없으면 추가, 취소면 취소로 변경).
    public Task<NaverReservationEnsureResult> EnsureNaverReservationAsync(
        DashboardSettings settings,
        string password,
        NaverSheetSyncItem item,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<NaverReservationEnsureResult>(
            settings,
            password,
            "adminEnsureNaverReservation",
            session => new
            {
                adminSession = session,
                reservationId = item.Reservation.ReservationNo,
                status = item.Status,
                bookerName = item.Entry.Name,
                maskedPhone = item.Reservation.Phone,
                usageDate = item.Entry.Date,
                startTime = item.Entry.StartTime,
                endTime = item.Entry.EndTime,
                placeName = item.Entry.PlaceName,
                spaceType = item.Entry.SpaceType,
                headcount = item.Entry.Headcount,
                purpose = item.Reservation.Purpose,
                rawUsageText = item.Reservation.UseDateTime
            },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    // 여러 건을 한 번에 맞춘다. 예전 서버(묶음 요청 없음)면 null을 돌려준다.
    public async Task<List<NaverReservationEnsureResult>?> EnsureNaverReservationsAsync(
        DashboardSettings settings,
        string password,
        IReadOnlyList<NaverSheetSyncItem> items,
        CancellationToken cancellationToken)
    {
        try
        {
            var response = await ExecuteAdminActionAsync<NaverReservationEnsureBatchResult>(
                settings,
                password,
                "adminEnsureNaverReservations",
                session => new
                {
                    adminSession = session,
                    items = items.Select(item => new
                    {
                        reservationId = item.Reservation.ReservationNo,
                        status = item.Status,
                        bookerName = item.Entry.Name,
                        maskedPhone = item.Reservation.Phone,
                        usageDate = item.Entry.Date,
                        startTime = item.Entry.StartTime,
                        endTime = item.Entry.EndTime,
                        placeName = item.Entry.PlaceName,
                        spaceType = item.Entry.SpaceType,
                        headcount = item.Entry.Headcount,
                        purpose = item.Reservation.Purpose,
                        rawUsageText = item.Reservation.UseDateTime
                    }).ToList()
                },
                cancellationToken,
                result => result.Ok,
                result => result.Error);
            return response.Results;
        }
        catch (InvalidOperationException exception) when (exception.Message.Contains("지원하지 않는 요청"))
        {
            return null;
        }
    }

    // 네이버 확정 대기 예약의 시간 목록을 통째로 바꿔, 웹 예약이 같은 시간에 들어오지 않게 한다.
    public Task<NaverPendingHoldsResult> SetNaverPendingHoldsAsync(
        DashboardSettings settings,
        string password,
        IReadOnlyList<string> holds,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<NaverPendingHoldsResult>(
            settings,
            password,
            "adminSetNaverPendingHolds",
            session => new { adminSession = session, holds },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    public Task<ReservationStatusUpdate> CompleteReservationUsageAsync(
        DashboardSettings settings,
        string password,
        CalendarEntry entry,
        string memberId,
        IReadOnlyList<ManualCompanion> companions,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<ReservationStatusUpdate>(
            settings,
            password,
            "adminCompleteReservationUsage",
            session => new
            {
                adminSession = session,
                reservationId = StripKnownEntryPrefix(entry.Id),
                source = entry.Source,
                memberId,
                date = entry.Date,
                startTime = entry.StartTime,
                endTime = entry.EndTime,
                spaceType = entry.SpaceType,
                placeName = entry.PlaceName,
                purpose = entry.Purpose,
                headcount = entry.Headcount,
                companions
            },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    public async Task<AdminMember> LookupMemberAsync(
        DashboardSettings settings,
        string password,
        string query,
        CancellationToken cancellationToken)
    {
        var members = await LookupMembersAsync(settings, password, query, cancellationToken);
        if (members.Count == 0) throw new InvalidOperationException("등록된 회원을 찾을 수 없습니다.");
        if (members.Count > 1) throw new InvalidOperationException("동명이인이 있습니다. 회원을 선택해 주세요.");
        return members[0];
    }

    public async Task<List<AdminMember>> LookupMembersAsync(
        DashboardSettings settings,
        string password,
        string query,
        CancellationToken cancellationToken,
        string phoneTail = "")
    {
        // 네이버가 가린 이름(박*예)은 연락처 끝자리를 같이 보내 서버가 회원을 좁히게 한다.
        var result = await ExecuteAdminActionAsync<AdminMemberLookup>(
            settings,
            password,
            "adminLookupMember",
            session => new { adminSession = session, query, name = query, phoneTail },
            cancellationToken,
            response => response.Ok,
            response => response.Error);
        if (result.Members.Count > 0) return result.Members;
        return string.IsNullOrWhiteSpace(result.Member.Id) ? [] : [result.Member];
    }

    public Task<MonthlyPerformanceReport> GetMonthlyPerformanceAsync(
        DashboardSettings settings,
        string password,
        string month,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<MonthlyPerformanceReport>(
            settings,
            password,
            "adminMonthlyPerformance",
            session => new { adminSession = session, month },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    // 기간 지정 실적(시작일~종료일, YYYY-MM-DD)
    public Task<MonthlyPerformanceReport> GetPerformanceForRangeAsync(
        DashboardSettings settings,
        string password,
        string startDate,
        string endDate,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<MonthlyPerformanceReport>(
            settings,
            password,
            "adminMonthlyPerformance",
            session => new { adminSession = session, startDate, endDate },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    // 주소(GET) 길이 한도 때문에 명단을 나눠 보낸다. 서버는 묶음번호·순번으로 중복 저장을 막는다.
    public const int EventVisitChunkSize = 25;

    // preview면 저장하지 않고 추가될 인원과 빠질 사람만 계산한다.
    public async Task<EventVisitResult> AddEventVisitsAsync(
        DashboardSettings settings,
        string password,
        string date,
        string batchId,
        string title,
        IReadOnlyList<RosterPerson> people,
        bool preview,
        Action<int>? progress,
        CancellationToken cancellationToken)
    {
        var total = new EventVisitResult { Ok = true };
        for (var offset = 0; offset < people.Count; offset += EventVisitChunkSize)
        {
            var start = offset;
            var chunk = people.Skip(start).Take(EventVisitChunkSize).Select(person =>
            {
                var birth = person.AgeOrBirth.Contains('-') ? person.AgeOrBirth : "";
                return new
                {
                    n = person.Name,
                    g = person.Gender,
                    a = birth.Length == 0 && int.TryParse(person.AgeOrBirth, out var age) ? age : 0,
                    b = birth,
                    p = person.Phone
                };
            }).ToList();
            var result = await ExecuteAdminActionAsync<EventVisitResult>(
                settings,
                password,
                "adminAddEventVisits",
                session => new { adminSession = session, date, batchId, title, offset = start, people = chunk, preview },
                cancellationToken,
                response => response.Ok,
                response => response.Error);
            total.Added += result.Added;
            total.Linked += result.Linked;
            total.Skipped.AddRange(result.Skipped);
            if (start == 0) total.SameDayEvents = result.SameDayEvents;
            progress?.Invoke(Math.Min(people.Count, start + chunk.Count));
        }
        return total;
    }

    public Task<RoomLogResult> AddRoomLogAsync(
        DashboardSettings settings,
        string password,
        RoomLogRequest request,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<RoomLogResult>(
            settings,
            password,
            "adminAddRoomLog",
            session => new
            {
                adminSession = session,
                requestId = Guid.NewGuid().ToString("N"),
                date = request.Date,
                spaceType = request.SpaceType,
                startTime = request.StartTime,
                endTime = request.EndTime,
                purpose = request.Purpose,
                memberId = request.MemberId,
                guest = request.Guest,
                companions = request.Companions,
                unknownCount = request.UnknownCount,
                addVisit = request.AddVisit
            },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    public async Task<List<StaffEntry>> ListStaffEntriesAsync(
        DashboardSettings settings,
        string password,
        string month,
        CancellationToken cancellationToken) =>
        (await ExecuteAdminActionAsync<StaffEntryList>(
            settings,
            password,
            "adminListStaffEntries",
            session => new { adminSession = session, month },
            cancellationToken,
            response => response.Ok,
            response => response.Error)).Entries;

    public Task<StaffEntryDeleteResult> DeleteStaffEntryAsync(
        DashboardSettings settings,
        string password,
        string id,
        CancellationToken cancellationToken) =>
        ExecuteAdminActionAsync<StaffEntryDeleteResult>(
            settings,
            password,
            "adminDeleteStaffEntry",
            session => new { adminSession = session, id },
            cancellationToken,
            response => response.Ok,
            response => response.Error);

    public void ResetSession() => _sessionToken = "";

    private static string StripKnownEntryPrefix(string id)
    {
        foreach (var prefix in new[] { "naver:", "naverSmartPlace:", "reservationRequest:", "webReservation:", "web:", "app:" })
        {
            if (id.StartsWith(prefix, StringComparison.Ordinal)) return id[prefix.Length..];
        }

        return id;
    }

    private async Task<T> ExecuteAdminActionAsync<T>(
        DashboardSettings settings,
        string password,
        string action,
        Func<string, object> payloadFactory,
        CancellationToken cancellationToken,
        Func<T, bool> isSuccess,
        Func<T, string> getError)
    {
        if (string.IsNullOrWhiteSpace(settings.AppsScriptUrl))
            throw new InvalidOperationException("Apps Script 주소를 설정해 주세요.");
        if (string.IsNullOrWhiteSpace(password))
            throw new InvalidOperationException("관리자 비밀번호를 설정해 주세요.");

        if (string.IsNullOrWhiteSpace(_sessionToken))
            await LoginAsync(settings.AppsScriptUrl, password, cancellationToken);

        var result = await GetAsync<T>(
            settings.AppsScriptUrl,
            action,
            payloadFactory(_sessionToken),
            cancellationToken);
        if (!isSuccess(result) && getError(result).Contains("인증", StringComparison.Ordinal))
        {
            _sessionToken = "";
            await LoginAsync(settings.AppsScriptUrl, password, cancellationToken);
            result = await GetAsync<T>(
                settings.AppsScriptUrl,
                action,
                payloadFactory(_sessionToken),
                cancellationToken);
        }

        if (!isSuccess(result))
            throw new InvalidOperationException(getError(result));
        return result;
    }

    private async Task LoginAsync(string url, string password, CancellationToken cancellationToken)
    {
        var challenge = await GetAsync<AdminChallenge>(
            url,
            "adminChallenge",
            new { },
            cancellationToken);
        if (!challenge.Ok) throw new InvalidOperationException(challenge.Error);

        var passwordHash = Sha256(password);
        var proof = Sha256(challenge.Challenge + ":" + passwordHash);
        var login = await GetAsync<AdminLogin>(
            url,
            "adminLogin",
            new { challenge = challenge.Challenge, proof },
            cancellationToken);
        if (!login.Ok) throw new InvalidOperationException(login.Error);
        _sessionToken = login.SessionToken;
    }

    private async Task<T> GetAsync<T>(
        string baseUrl,
        string action,
        object payload,
        CancellationToken cancellationToken)
    {
        var separator = baseUrl.Contains('?') ? '&' : '?';
        var requestUrl = baseUrl.Trim() + separator +
            "action=" + Uri.EscapeDataString(action) +
            "&payload=" + Uri.EscapeDataString(JsonSerializer.Serialize(payload));
        using var response = await _httpClient.GetAsync(requestUrl, cancellationToken);
        response.EnsureSuccessStatusCode();
        var json = await response.Content.ReadAsStringAsync(cancellationToken);
        return JsonSerializer.Deserialize<T>(json, JsonOptions)
            ?? throw new InvalidOperationException("Apps Script 응답을 읽지 못했습니다.");
    }

    private static string Sha256(string value)
    {
        var hash = SHA256.HashData(Encoding.UTF8.GetBytes(value));
        return Convert.ToHexString(hash).ToLowerInvariant();
    }
}

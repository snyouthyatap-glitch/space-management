namespace YouthSpring.StaffDashboard;

// QR 체크인이나 예약으로 남지 않은 기록을 직원이 넣는 창: 행사 방문 명단, 공간일지, 등록 내역(삭제)
internal sealed class ManualEntryForm : Form
{
    private static readonly Color Ink = Color.FromArgb(52, 48, 46);
    private static readonly Color Muted = Color.FromArgb(105, 100, 97);
    private static readonly Color Blue = Color.FromArgb(55, 108, 142);
    private static readonly Color Danger = Color.FromArgb(168, 48, 48);

    private readonly AppsScriptClient _client;
    private readonly DashboardSettings _settings;
    private readonly string _password;
    private readonly TabControl _tabs = new() { Dock = DockStyle.Fill };
    private readonly Label _status = new()
    {
        Dock = DockStyle.Bottom, Height = 34, ForeColor = Muted, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(14, 0, 0, 0)
    };

    private readonly DateTimePicker _eventDate = CreateDatePicker();
    private readonly TextBox _eventTitle = new() { Width = 330, MaxLength = 60, PlaceholderText = "예: 12월 월간 이벤트" };
    private readonly DataGridView _roster = CreateGrid();
    private readonly NumericUpDown _eventExtra = new() { Width = 80, Maximum = 1000 };
    private readonly Label _eventTotal = new() { AutoSize = true, Margin = new Padding(16, 8, 0, 0) };
    private readonly Button _eventSubmit = CreateButton("방문 등록", Blue);

    private readonly DateTimePicker _roomDate = CreateDatePicker();
    private readonly ComboBox _roomSpace = new() { Width = 170, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly DateTimePicker _roomStart = CreateTimePicker(10);
    private readonly DateTimePicker _roomEnd = CreateTimePicker(12);
    private readonly TextBox _roomPurpose = new() { Width = 420, MaxLength = 200, PlaceholderText = "예: 취업 스터디" };
    private readonly RadioButton _memberMode = new() { Text = "회원", AutoSize = true, Checked = true, Margin = new Padding(0, 7, 12, 0) };
    private readonly RadioButton _guestMode = new() { Text = "비회원·단체", AutoSize = true, Margin = new Padding(0, 7, 0, 0) };
    private readonly FlowLayoutPanel _memberRow = CreateRow();
    private readonly FlowLayoutPanel _guestRow = CreateRow();
    private readonly TextBox _memberSearch = new() { Width = 200, MaxLength = 30, PlaceholderText = "이름 또는 전화번호" };
    private readonly Label _memberSummary = new() { AutoSize = true, ForeColor = Muted, Margin = new Padding(12, 9, 0, 0), Text = "회원을 찾아 주세요." };
    private readonly TextBox _guestName = new() { Width = 200, MaxLength = 40, PlaceholderText = "단체·모임 이름(선택)" };
    private readonly ComboBox _guestGender = new() { Width = 90, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly NumericUpDown _guestAge = new() { Width = 70, Maximum = 100 };
    private readonly DataGridView _companions = CreateGrid();
    private readonly NumericUpDown _roomUnknown = new() { Width = 80, Maximum = 200 };
    private readonly CheckBox _roomVisit = new() { Text = "대표 이용자를 방문자 수에도 넣기", AutoSize = true, Checked = true, Margin = new Padding(20, 7, 0, 0) };
    private readonly Label _roomTotal = new() { AutoSize = true, Margin = new Padding(16, 8, 0, 0) };
    private readonly Button _roomSubmit = CreateButton("일지 등록", Blue);
    private AdminMember? _member;

    private readonly DateTimePicker _listMonth = CreateDatePicker();
    private readonly DataGridView _entries = CreateGrid();
    private readonly Button _deleteButton = CreateButton("선택한 기록 삭제", Danger);
    private bool _busy;

    // 하나라도 저장·삭제했으면 닫힌 뒤 운영 화면을 새로 고친다.
    public bool Changed { get; private set; }

    public ManualEntryForm(AppsScriptClient client, DashboardSettings settings, string password)
    {
        _client = client;
        _settings = settings;
        _password = password;
        Text = "직접 등록";
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = false;
        ShowInTaskbar = false;
        Size = new Size(920, 720);
        MinimumSize = new Size(860, 620);
        Font = new Font("맑은 고딕", 9.5F);
        BackColor = Color.White;

        _tabs.TabPages.Add(BuildEventTab());
        _tabs.TabPages.Add(BuildRoomTab());
        _tabs.TabPages.Add(BuildEntriesTab());
        _tabs.SelectedIndexChanged += async (_, _) =>
        {
            SetStatus("");
            if (_tabs.SelectedIndex == 2) await LoadEntriesAsync();
        };
        Controls.Add(_tabs);
        Controls.Add(_status);
        UpdateEventTotal();
        UpdateRoomMode();
        FormClosing += (_, eventArgs) =>
        {
            if (_busy)
            {
                eventArgs.Cancel = true;
                SetStatus("저장이 끝난 뒤 닫아 주세요.", true);
            }
            else if (eventArgs.CloseReason == CloseReason.UserClosing && ReadRoster().Count > 0 &&
                     !Confirm("등록하지 않은 명단이 있습니다. 창을 닫을까요?", "명단 닫기"))
            {
                eventArgs.Cancel = true;
            }
        };
    }

    // ----- 행사 방문 -----

    private TabPage BuildEventTab()
    {
        var fields = CreateRow();
        AddField(fields, "날짜", _eventDate);
        AddField(fields, "행사 이름", _eventTitle);

        var tools = CreateRow();
        var open = CreateButton("엑셀 명단 불러오기", null);
        open.Click += (_, _) => OpenRosterFile();
        var clear = CreateButton("명단 비우기", null);
        clear.Click += (_, _) => { _roster.Rows.Clear(); UpdateEventTotal(); };
        tools.Controls.Add(open);
        tools.Controls.Add(clear);
        tools.Controls.Add(CreateHint("표에 직접 쓰거나, 엑셀에서 복사해 붙여넣어도(Ctrl+V) 됩니다."));

        _roster.Columns.Add(new DataGridViewTextBoxColumn { Name = "name", HeaderText = "이름", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _roster.Columns.Add(CreateGenderColumn());
        _roster.Columns.Add(new DataGridViewTextBoxColumn { Name = "age", HeaderText = "나이 또는 생년월일", Width = 190 });
        _roster.Columns.Add(new DataGridViewTextBoxColumn { Name = "phone", HeaderText = "전화번호", Width = 190 });
        _roster.RowsRemoved += (_, _) => UpdateEventTotal();
        _roster.CellValueChanged += (_, eventArgs) => NormalizeRosterCell(eventArgs.RowIndex, eventArgs.ColumnIndex);
        _roster.KeyDown += (_, eventArgs) =>
        {
            if (!eventArgs.Control || eventArgs.KeyCode != Keys.V) return;
            eventArgs.Handled = true;
            PasteRoster();
        };

        var footer = CreateRow();
        AddField(footer, "명단 없이 추가할 인원", _eventExtra);
        _eventExtra.ValueChanged += (_, _) => UpdateEventTotal();
        footer.Controls.Add(_eventTotal);
        _eventSubmit.Click += async (_, _) => await SubmitEventAsync();
        return BuildTab("행사 방문 등록", [fields, tools], _roster, [footer], _eventSubmit,
            "회원이 아닌 사람의 이름·전화번호는 중복 확인에만 쓰고 저장하지 않습니다. 이미 체크인한 사람은 자동으로 빠집니다.");
    }

    private void OpenRosterFile()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "행사 명단 선택",
            Filter = "엑셀·CSV 명단 (*.xlsx;*.xlsm;*.csv)|*.xlsx;*.xlsm;*.csv|모든 파일 (*.*)|*.*"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            AddRoster(RosterReader.ReadFile(dialog.FileName));
        }
        catch (Exception exception)
        {
            ShowError("명단을 읽지 못했습니다", exception);
        }
    }

    private void PasteRoster()
    {
        var text = Clipboard.ContainsText() ? Clipboard.GetText() : "";
        if (text.Trim().Length == 0) return;
        // 한 칸짜리 글은 지금 칸에만 넣는다.
        if (!text.Trim().Contains('\n') && !text.Contains('\t') && _roster.CurrentCell is { } cell)
        {
            if (cell.OwningColumn?.Name == "gender") return;
            if (_roster.Rows[cell.RowIndex].IsNewRow)
            {
                var added = _roster.Rows.Add();
                _roster.Rows[added].Cells[cell.ColumnIndex].Value = text.Trim();
            }
            else cell.Value = text.Trim();
            UpdateEventTotal();
            return;
        }
        AddRoster(RosterReader.ParseClipboard(text));
    }

    internal void AddRoster(RosterReadResult result)
    {
        var phones = ReadRoster().Select(person => person.Phone).Where(phone => phone.Length > 0).ToHashSet();
        var duplicates = result.DuplicateCount;
        var added = 0;
        foreach (var person in result.People)
        {
            if (person.Phone.Length > 0 && !phones.Add(person.Phone)) { duplicates++; continue; }
            var row = _roster.Rows[_roster.Rows.Add()];
            row.Cells["name"].Value = person.Name;
            if (person.Gender.Length > 0) row.Cells["gender"].Value = person.Gender;
            row.Cells["age"].Value = person.AgeOrBirth;
            row.Cells["phone"].Value = person.Phone;
            added++;
        }
        UpdateEventTotal();
        var notes = new List<string> { $"{added}명을 명단에 넣었습니다." };
        if (duplicates > 0) notes.Add($"전화번호가 같은 {duplicates}명은 뺐습니다.");
        if (result.AbsentCount > 0) notes.Add($"불참으로 적힌 {result.AbsentCount}명은 뺐습니다.");
        var unknown = result.People.Count(person => person.Gender.Length == 0 || person.AgeOrBirth.Length == 0);
        if (unknown > 0) notes.Add($"성별이나 나이가 빈 {unknown}명은 실적에 '미상'으로 들어갑니다.");
        SetStatus(string.Join(" ", notes), added == 0);
    }

    private void NormalizeRosterCell(int rowIndex, int columnIndex)
    {
        if (rowIndex < 0 || columnIndex < 0) return;
        var cell = _roster.Rows[rowIndex].Cells[columnIndex];
        var text = cell.Value?.ToString()?.Trim() ?? "";
        var fixedText = cell.OwningColumn?.Name switch
        {
            "age" => RosterReader.NormalizeAgeOrBirth(text),
            "phone" => RosterReader.NormalizePhone(text),
            _ => text
        };
        if (text.Length > 0 && fixedText.Length == 0)
        {
            // 읽을 수 없는 값은 지우지 않고 표시만 해서 직원이 고치게 한다.
            cell.Style.ForeColor = Danger;
            SetStatus($"'{text}'은(는) 읽을 수 없어 빈칸으로 봅니다. 나이는 27, 생년월일은 1998-03-02, 전화번호는 010으로 적어 주세요.", true);
        }
        else
        {
            cell.Style.ForeColor = Color.Empty;
            if (fixedText != (cell.Value?.ToString() ?? "")) cell.Value = fixedText;
        }
        UpdateEventTotal();
    }

    private List<RosterPerson> ReadRoster() => _roster.Rows.Cast<DataGridViewRow>()
        .Where(row => !row.IsNewRow)
        .Select(row => new RosterPerson
        {
            Name = CellText(row, "name"),
            Gender = CellText(row, "gender"),
            AgeOrBirth = RosterReader.NormalizeAgeOrBirth(CellText(row, "age")),
            Phone = RosterReader.NormalizePhone(CellText(row, "phone"))
        })
        .Where(person => person.Name.Length + person.Gender.Length + person.AgeOrBirth.Length + person.Phone.Length > 0)
        .ToList();

    private void UpdateEventTotal()
    {
        var listed = ReadRoster().Count;
        _eventTotal.Text = $"명단 {listed}명 + 인원만 {_eventExtra.Value:0}명 = 총 {listed + (int)_eventExtra.Value}명";
    }

    private async Task SubmitEventAsync()
    {
        if (_busy) return;
        _roster.EndEdit();
        var title = _eventTitle.Text.Trim();
        var people = ReadRoster();
        people.AddRange(Enumerable.Range(0, (int)_eventExtra.Value).Select(_ => new RosterPerson()));
        if (title.Length == 0) { SetStatus("행사 이름을 입력해 주세요.", true); _eventTitle.Focus(); return; }
        if (people.Count == 0) { SetStatus("명단을 넣거나 인원수를 입력해 주세요.", true); return; }

        var date = _eventDate.Value.ToString("yyyy-MM-dd");
        var batchId = Guid.NewGuid().ToString("N");
        SetBusy(true, "명단을 확인하고 있습니다...");
        try
        {
            var preview = await _client.AddEventVisitsAsync(_settings, _password, date, batchId, title, people, true, null, CancellationToken.None);
            if (preview.Added == 0)
            {
                SetStatus("모두 이미 방문 기록이 있어 추가할 인원이 없습니다.", true);
                return;
            }
            if (!Confirm(DescribePreview(date, title, preview), "행사 방문 등록"))
            {
                SetStatus("등록을 취소했습니다.");
                return;
            }

            while (true)
            {
                try
                {
                    Changed = true;
                    var result = await _client.AddEventVisitsAsync(_settings, _password, date, batchId, title, people, false,
                        done => SetStatus($"등록하는 중... {done}/{people.Count}명"), CancellationToken.None);
                    _roster.Rows.Clear();
                    _eventExtra.Value = 0;
                    _eventTitle.Text = "";
                    UpdateEventTotal();
                    SetStatus($"{date} '{title}' 방문 {result.Added}명을 등록했습니다.");
                    return;
                }
                catch (Exception exception)
                {
                    // 같은 묶음번호로 다시 보내면 이미 저장된 사람은 두 번 들어가지 않는다.
                    if (MessageBox.Show(this, $"등록 중에 연결이 끊겼습니다.\n{exception.Message}\n\n[다시 시도]를 누르면 남은 인원만 이어서 등록합니다.",
                            "행사 방문 등록", MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) == DialogResult.Retry) continue;
                    SetStatus("일부만 등록됐을 수 있습니다. '등록 내역'에서 이 행사를 확인하고, 있으면 삭제한 뒤 다시 등록해 주세요.", true);
                    return;
                }
            }
        }
        catch (Exception exception)
        {
            ShowError("명단을 확인하지 못했습니다", exception);
        }
        finally
        {
            SetBusy(false);
        }
    }

    internal static string DescribePreview(string date, string title, EventVisitResult preview)
    {
        var lines = new List<string> { $"{date} '{title}'에 방문 {preview.Added}명을 등록할까요?" };
        if (preview.Linked > 0) lines.Add($"· 회원으로 확인된 사람: {preview.Linked}명");
        if (preview.Skipped.Count > 0)
        {
            var names = string.Join(", ", preview.Skipped.Take(10)) + (preview.Skipped.Count > 10 ? " 등" : "");
            lines.Add($"· 이미 방문 기록이 있어 빼는 사람: {preview.Skipped.Count}명 ({names})");
        }
        if (preview.SameDayEvents.Count > 0)
        {
            lines.Add("");
            lines.Add("주의: 같은 날 이미 등록한 행사가 있습니다. 두 번 등록하는 것이 아닌지 확인해 주세요.");
            lines.AddRange(preview.SameDayEvents.Select(item => $"· {item.Title} {item.Headcount}명"));
        }
        return string.Join("\n", lines);
    }

    // ----- 공간일지 -----

    private TabPage BuildRoomTab()
    {
        _roomSpace.Items.AddRange(["커넥트룸", "커리어존 Room1", "커리어존 Room2"]);
        _roomSpace.SelectedIndex = 0;
        var when = CreateRow();
        AddField(when, "날짜", _roomDate);
        AddField(when, "공간", _roomSpace);
        AddField(when, "시작", _roomStart);
        AddField(when, "종료", _roomEnd);
        var purpose = CreateRow();
        AddField(purpose, "이용 목적", _roomPurpose);

        var mode = CreateRow();
        mode.Controls.Add(CreateFieldLabel("대표 이용자"));
        mode.Controls.Add(_memberMode);
        mode.Controls.Add(_guestMode);
        _memberMode.CheckedChanged += (_, _) => UpdateRoomMode();
        var find = CreateButton("회원 찾기", null);
        find.Click += async (_, _) => await LookupMemberAsync();
        _memberSearch.KeyDown += async (_, eventArgs) =>
        {
            if (eventArgs.KeyCode != Keys.Enter) return;
            eventArgs.SuppressKeyPress = true;
            await LookupMemberAsync();
        };
        _memberRow.Controls.AddRange([_memberSearch, find, _memberSummary]);
        _guestGender.Items.AddRange(["남성", "여성"]);
        _guestRow.Controls.Add(_guestName);
        AddField(_guestRow, "성별", _guestGender);
        AddField(_guestRow, "나이", _guestAge);

        _companions.Columns.Add(CreateGenderColumn());
        _companions.Columns.Add(new DataGridViewTextBoxColumn { Name = "age", HeaderText = "나이", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _companions.CellValueChanged += (_, _) => UpdateRoomTotal();
        _companions.RowsAdded += (_, _) => UpdateRoomTotal();
        _companions.RowsRemoved += (_, _) => UpdateRoomTotal();
        _roomUnknown.ValueChanged += (_, _) => UpdateRoomTotal();

        var footer = CreateRow();
        AddField(footer, "성별·나이를 모르는 인원", _roomUnknown);
        footer.Controls.Add(_roomTotal);
        footer.Controls.Add(_roomVisit);
        _roomSubmit.Click += async (_, _) => await SubmitRoomAsync();
        return BuildTab("공간일지 추가",
            [when, purpose, mode, _memberRow, _guestRow, CreateHint("함께 이용한 사람(대표 이용자 제외)")],
            _companions, [footer], _roomSubmit,
            "예약이 있는 이용은 예약 목록에서 '일지 대리 제출'로 처리해 주세요.");
    }

    private void UpdateRoomMode()
    {
        _memberRow.Visible = _memberMode.Checked;
        _guestRow.Visible = _guestMode.Checked;
        UpdateRoomTotal();
    }

    private List<DataGridViewRow> CompanionRows() => _companions.Rows.Cast<DataGridViewRow>()
        .Where(row => !row.IsNewRow && CellText(row, "gender").Length + CellText(row, "age").Length > 0).ToList();

    private void UpdateRoomTotal() =>
        _roomTotal.Text = $"총 {1 + CompanionRows().Count + (int)_roomUnknown.Value}명";

    private async Task LookupMemberAsync()
    {
        if (_busy) return;
        var query = _memberSearch.Text.Trim();
        if (query.Length < 2) { SetStatus("회원 이름을 2글자 이상 입력해 주세요.", true); return; }
        SetBusy(true, "회원을 찾고 있습니다...");
        try
        {
            var members = await _client.LookupMembersAsync(_settings, _password, query, CancellationToken.None);
            var selected = members.Count == 1 ? members[0] : ChooseMember(members);
            if (selected is null) { SetStatus("회원을 선택하지 않았습니다."); return; }
            _member = selected;
            _memberSummary.Text = DescribeMember(selected);
            _memberSummary.ForeColor = Ink;
            SetStatus("회원을 확인했습니다.");
        }
        catch (Exception exception)
        {
            _member = null;
            _memberSummary.Text = "회원을 찾아 주세요.";
            _memberSummary.ForeColor = Muted;
            SetStatus(exception.Message, true);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private AdminMember? ChooseMember(List<AdminMember> members)
    {
        using var dialog = new Form
        {
            Text = "동명이인 선택", StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog,
            MinimizeBox = false, MaximizeBox = false, ShowInTaskbar = false, ClientSize = new Size(440, 280), Font = Font, BackColor = Color.White
        };
        var list = new ListBox { Bounds = new Rectangle(16, 16, 408, 200), IntegralHeight = false };
        foreach (var member in members) list.Items.Add(DescribeMember(member));
        if (list.Items.Count > 0) list.SelectedIndex = 0;
        var select = CreateButton("선택", Blue);
        select.Location = new Point(338, 228);
        select.DialogResult = DialogResult.OK;
        list.DoubleClick += (_, _) => dialog.DialogResult = DialogResult.OK;
        dialog.Controls.AddRange([list, select]);
        dialog.AcceptButton = select;
        return dialog.ShowDialog(this) == DialogResult.OK && list.SelectedIndex >= 0 ? members[list.SelectedIndex] : null;
    }

    private static string DescribeMember(AdminMember member)
    {
        var digits = new string(member.Phone.Where(char.IsDigit).ToArray());
        return $"{member.Name} · {member.Gender} · 만 {member.Age}세 · 끝번호 {(digits.Length >= 4 ? digits[^4..] : "없음")}";
    }

    private async Task SubmitRoomAsync()
    {
        if (_busy) return;
        _companions.EndEdit();
        var request = new RoomLogRequest
        {
            Date = _roomDate.Value.ToString("yyyy-MM-dd"),
            SpaceType = _roomSpace.SelectedIndex switch { 1 => "careerRoom1", 2 => "careerRoom2", _ => "connectRoom" },
            StartTime = _roomStart.Value.ToString("HH:mm"),
            EndTime = _roomEnd.Value.ToString("HH:mm"),
            Purpose = _roomPurpose.Text.Trim(),
            MemberId = _memberMode.Checked ? _member?.Id ?? "" : "",
            UnknownCount = (int)_roomUnknown.Value,
            AddVisit = _roomVisit.Checked
        };
        if (string.CompareOrdinal(request.EndTime, request.StartTime) <= 0) { SetStatus("종료 시간은 시작 시간보다 늦어야 합니다.", true); return; }
        if (request.Purpose.Length == 0) { SetStatus("이용 목적을 입력해 주세요.", true); _roomPurpose.Focus(); return; }
        if (_memberMode.Checked && _member is null) { SetStatus("회원을 먼저 찾아 주세요.", true); _memberSearch.Focus(); return; }
        if (_guestMode.Checked)
        {
            if (_guestGender.SelectedIndex < 0 || _guestAge.Value < 1) { SetStatus("대표 이용자의 성별과 나이를 입력해 주세요.", true); return; }
            request.Guest = new RoomLogGuest { Name = _guestName.Text.Trim(), Gender = _guestGender.Text, Age = (int)_guestAge.Value };
        }
        foreach (var row in CompanionRows())
        {
            if (CellText(row, "gender").Length == 0 || !int.TryParse(CellText(row, "age"), out var age) || age is < 1 or > 100)
            {
                SetStatus("함께 이용한 사람의 성별과 나이를 모두 입력해 주세요. 모르면 '모르는 인원'에 숫자로 넣어 주세요.", true);
                return;
            }
            request.Companions.Add(new ManualCompanion { Gender = CellText(row, "gender"), Age = age });
        }

        SetBusy(true, "일지를 저장하고 있습니다...");
        try
        {
            Changed = true;
            var result = await _client.AddRoomLogAsync(_settings, _password, request, CancellationToken.None);
            _roomPurpose.Text = "";
            _companions.Rows.Clear();
            _roomUnknown.Value = 0;
            UpdateRoomTotal();
            SetStatus($"{request.Date} {_roomSpace.Text} {request.StartTime}~{request.EndTime} 일지를 등록했습니다({result.Headcount}명)." +
                (result.VisitCreated ? " 방문자 수에도 1명을 넣었습니다." : ""));
        }
        catch (Exception exception)
        {
            ShowError("일지를 저장하지 못했습니다", exception);
        }
        finally
        {
            SetBusy(false);
        }
    }

    // ----- 등록 내역 -----

    private TabPage BuildEntriesTab()
    {
        _listMonth.CustomFormat = "yyyy년 MM월";
        _listMonth.ShowUpDown = true;
        _listMonth.Value = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);
        _listMonth.ValueChanged += async (_, _) => await LoadEntriesAsync();
        var tools = CreateRow();
        AddField(tools, "조회할 달", _listMonth);

        _entries.ReadOnly = true;
        _entries.RowHeadersVisible = false;
        _entries.AllowUserToAddRows = false;
        _entries.AllowUserToDeleteRows = false;
        _entries.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _entries.MultiSelect = false;
        _entries.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "날짜", Width = 100 });
        _entries.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "종류", Width = 90 });
        _entries.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "내용", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _entries.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "인원", Width = 70 });
        _entries.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "등록 시각", Width = 150 });
        _deleteButton.Click += async (_, _) => await DeleteEntryAsync();
        return BuildTab("등록 내역", [tools], _entries, [], _deleteButton, "이 창에서 직접 등록한 기록만 나옵니다. 고치려면 삭제한 뒤 다시 등록해 주세요.");
    }

    private async Task LoadEntriesAsync()
    {
        if (_busy) return;
        var month = _listMonth.Value.ToString("yyyy-MM");
        SetBusy(true, "등록 내역을 불러오고 있습니다...");
        try
        {
            ShowEntries(await _client.ListStaffEntriesAsync(_settings, _password, month, CancellationToken.None));
            SetStatus(_entries.Rows.Count == 0 ? $"{month}에 직접 등록한 기록이 없습니다." : $"{_entries.Rows.Count}건");
        }
        catch (Exception exception)
        {
            _entries.Rows.Clear();
            SetStatus(exception.Message, true);
        }
        finally
        {
            SetBusy(false);
        }
        // 불러오는 동안 달을 또 바꿨으면 마지막에 고른 달로 다시 읽는다.
        if (_listMonth.Value.ToString("yyyy-MM") != month) await LoadEntriesAsync();
    }

    internal void ShowEntries(IEnumerable<StaffEntry> entries)
    {
        _entries.Rows.Clear();
        foreach (var entry in entries)
        {
            var index = _entries.Rows.Add(entry.Date, entry.Kind, entry.Title, $"{entry.Headcount}명", entry.CreatedAt);
            _entries.Rows[index].Tag = entry;
        }
    }

    private async Task DeleteEntryAsync()
    {
        if (_busy) return;
        if (_entries.CurrentRow?.Tag is not StaffEntry entry) { SetStatus("삭제할 기록을 선택해 주세요.", true); return; }
        if (!Confirm($"{entry.Date} {entry.Kind}\n{entry.Title} · {entry.Headcount}명\n\n이 기록을 삭제할까요? 방문자 수와 실적에서도 빠지며 되돌릴 수 없습니다.", "기록 삭제")) return;
        SetBusy(true, "삭제하고 있습니다...");
        try
        {
            Changed = true;
            await _client.DeleteStaffEntryAsync(_settings, _password, entry.Id, CancellationToken.None);
            SetBusy(false);
            await LoadEntriesAsync();
            SetStatus("삭제했습니다.");
        }
        catch (Exception exception)
        {
            ShowError("삭제하지 못했습니다", exception);
        }
        finally
        {
            SetBusy(false);
        }
    }

    // 화면 캡처용: 가짜 내용으로 탭을 보여 준다.
    internal void ShowSample(int tab)
    {
        _eventTitle.Text = "12월 월간 이벤트";
        AddRoster(new RosterReadResult
        {
            People =
            [
                new() { Name = "김하늘", Gender = "여성", AgeOrBirth = "1998-03-02", Phone = "010-0000-1111" },
                new() { Name = "이바다", Gender = "남성", AgeOrBirth = "27" },
                new() { Name = "박가람" }
            ]
        });
        _eventExtra.Value = 12;
        _roomPurpose.Text = "취업 스터디";
        _guestMode.Checked = tab == 1;
        _companions.Rows.Add("여성", "25");
        ShowEntries([new StaffEntry { Id = "event:sample", Kind = "행사 방문", Title = "12월 월간 이벤트", Date = "2026-12-30", Headcount = 15, CreatedAt = "2026-12-30 15:00:00" }]);
        if (tab != 2 || _password.Length > 0) _tabs.SelectedIndex = tab;
    }

    // ----- 공통 -----

    private void SetBusy(bool busy, string message = "")
    {
        _busy = busy;
        _tabs.Enabled = !busy;
        UseWaitCursor = busy;
        if (busy) SetStatus(message);
    }

    private void SetStatus(string text, bool error = false)
    {
        _status.Text = text;
        _status.ForeColor = error ? Danger : Muted;
    }

    private bool Confirm(string message, string title) =>
        MessageBox.Show(this, message, title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

    private void ShowError(string title, Exception exception)
    {
        var message = exception is OperationCanceledException
            ? "응답이 늦습니다. '등록 내역'을 확인한 뒤 다시 시도해 주세요."
            : exception.Message.Contains("지원하지 않는 요청", StringComparison.Ordinal)
                ? "서버가 아직 새 버전이 아닙니다. Apps Script를 새 버전으로 배포해 주세요."
                : exception.Message;
        SetStatus(title + " · " + message.Replace("\n", " "), true);
        MessageBox.Show(this, message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private static TabPage BuildTab(string title, Control[] top, DataGridView grid, Control[] bottom, Button submit, string note)
    {
        var page = new TabPage(title) { BackColor = Color.White, Padding = new Padding(14, 12, 14, 6) };
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1 };
        void Add(Control control, SizeType type)
        {
            layout.RowStyles.Add(new RowStyle(type, 100));
            layout.Controls.Add(control, 0, layout.RowCount++);
        }
        layout.RowCount = 0;
        foreach (var control in top) Add(control, SizeType.AutoSize);
        Add(grid, SizeType.Percent);
        foreach (var control in bottom) Add(control, SizeType.AutoSize);
        var action = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, RowCount = 1 };
        action.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        action.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        action.Controls.Add(new Label { Text = note, Dock = DockStyle.Fill, ForeColor = Muted, TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
        action.Controls.Add(submit, 1, 0);
        Add(action, SizeType.AutoSize);
        page.Controls.Add(layout);
        return page;
    }

    private static string CellText(DataGridViewRow row, string column) => row.Cells[column].Value?.ToString()?.Trim() ?? "";

    private static FlowLayoutPanel CreateRow() => new()
    {
        Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0, 0, 0, 6)
    };

    private static void AddField(FlowLayoutPanel row, string label, Control control)
    {
        row.Controls.Add(CreateFieldLabel(label));
        control.Margin = new Padding(0, 4, 18, 0);
        row.Controls.Add(control);
    }

    private static Label CreateFieldLabel(string text) => new() { Text = text, AutoSize = true, ForeColor = Ink, Margin = new Padding(0, 8, 8, 0) };

    private static Label CreateHint(string text) => new() { Text = text, AutoSize = true, ForeColor = Muted, Margin = new Padding(6, 10, 0, 4) };

    private static DateTimePicker CreateDatePicker() => new()
    {
        Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy-MM-dd", Width = 130, MaxDate = DateTime.Today.AddDays(1).AddSeconds(-1), Value = DateTime.Today
    };

    private static DateTimePicker CreateTimePicker(int hour) => new()
    {
        Format = DateTimePickerFormat.Custom, CustomFormat = "HH:mm", ShowUpDown = true, Width = 80, Value = DateTime.Today.AddHours(hour)
    };

    private static DataGridViewComboBoxColumn CreateGenderColumn()
    {
        var column = new DataGridViewComboBoxColumn { Name = "gender", HeaderText = "성별", Width = 110, FlatStyle = FlatStyle.Flat };
        column.Items.AddRange("남성", "여성");
        return column;
    }

    private static Button CreateButton(string text, Color? fill)
    {
        var button = new Button
        {
            Text = text, AutoSize = true, MinimumSize = new Size(86, 36), Padding = new Padding(10, 0, 10, 0),
            FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, BackColor = fill ?? Color.White, ForeColor = fill is null ? Ink : Color.White
        };
        button.FlatAppearance.BorderSize = fill is null ? 1 : 0;
        button.FlatAppearance.BorderColor = Color.FromArgb(214, 210, 206);
        return button;
    }

    private static DataGridView CreateGrid()
    {
        var grid = new DataGridView
        {
            Dock = DockStyle.Fill, BackgroundColor = Color.White, BorderStyle = BorderStyle.FixedSingle, AutoGenerateColumns = false,
            AllowUserToResizeRows = false, RowHeadersWidth = 28, ColumnHeadersHeight = 34, EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal, GridColor = Color.FromArgb(232, 230, 228),
            EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2, SelectionMode = DataGridViewSelectionMode.RowHeaderSelect
        };
        grid.RowTemplate.Height = 32;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(245, 245, 243);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Ink;
        grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = grid.ColumnHeadersDefaultCellStyle.BackColor;
        grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = Ink;
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(226, 235, 241);
        grid.DefaultCellStyle.SelectionForeColor = Ink;
        grid.DataError += (_, eventArgs) => eventArgs.ThrowException = false;
        return grid;
    }
}

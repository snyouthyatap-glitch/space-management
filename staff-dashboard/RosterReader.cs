using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace YouthSpring.StaffDashboard;

// 행사 명단(엑셀 .xlsx, CSV, 엑셀에서 복사한 글)을 읽어 이름·성별·나이·전화번호를 골라낸다.
internal static class RosterReader
{
    private enum Field { Name, Gender, Age, Birth, Phone, Attendance }

    public static RosterReadResult ReadFile(string path)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        if (extension is ".csv" or ".txt")
        {
            var text = ReadText(path);
            return ParseTable(SplitDelimited(text, text.Contains('\t') ? '\t' : ','), requireHeader: true);
        }
        if (extension != ".xlsx" && extension != ".xlsm")
            throw new InvalidOperationException("엑셀에서 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 바꾼 뒤 불러와 주세요.");

        var empty = true;
        foreach (var rows in ReadWorkbook(path))
        {
            if (rows.Count > 0) empty = false;
            if (FindHeader(rows) >= 0) return ParseTable(rows, requireHeader: true);
        }
        throw new InvalidOperationException(empty
            ? "엑셀 파일에 내용이 없습니다."
            : "명단의 제목 줄을 찾지 못했습니다. '이름', '성별', '생년월일', '전화번호' 같은 제목이 있는지 확인해 주세요.");
    }

    // 엑셀에서 복사한 칸은 탭으로 나뉜다. 제목 줄이 없으면 칸 내용으로 종류를 짐작한다.
    public static RosterReadResult ParseClipboard(string text) =>
        ParseTable(SplitDelimited(text, '\t'), requireHeader: false);

    public static RosterReadResult ParseTable(List<string[]> rows, bool requireHeader)
    {
        var headerIndex = FindHeader(rows);
        if (headerIndex < 0 && requireHeader)
            throw new InvalidOperationException("명단의 제목 줄을 찾지 못했습니다. '이름' 제목이 있는지 확인해 주세요.");

        var columns = headerIndex >= 0 ? MapHeader(rows[headerIndex]) : GuessColumns(rows);
        var result = new RosterReadResult();
        var phones = new HashSet<string>(StringComparer.Ordinal);
        foreach (var row in rows.Skip(headerIndex + 1))
        {
            string Cell(Field field) =>
                columns.TryGetValue(field, out var column) && column < row.Length ? row[column].Trim() : "";

            var person = new RosterPerson
            {
                Name = Regex.Replace(Cell(Field.Name), @"\s+", " "),
                Gender = NormalizeGender(Cell(Field.Gender)),
                AgeOrBirth = NormalizeAgeOrBirth(Cell(Field.Birth)),
                Phone = NormalizePhone(Cell(Field.Phone))
            };
            if (person.AgeOrBirth.Length == 0) person.AgeOrBirth = NormalizeAgeOrBirth(Cell(Field.Age));
            if (Regex.IsMatch(person.Name.Replace(" ", ""), @"^(합계|총계|소계|계|총원|총인원)$")) continue;
            // 이름 칸이 있는 명단에서 이름도 전화번호도 없는 줄은 빈 줄이나 메모로 본다.
            if (person.Name.Length == 0 && person.Phone.Length == 0 &&
                (columns.ContainsKey(Field.Name) || (person.Gender.Length == 0 && person.AgeOrBirth.Length == 0))) continue;
            if (Regex.IsMatch(Cell(Field.Attendance).Replace(" ", ""), @"^(x|✕|✗|×|n|no|불참|미참석|미참여|결석|취소|노쇼)$", RegexOptions.IgnoreCase))
            {
                result.AbsentCount++;
                continue;
            }
            if (person.Phone.Length > 0 && !phones.Add(person.Phone))
            {
                result.DuplicateCount++;
                continue;
            }
            result.People.Add(person);
        }
        return result;
    }

    private static int FindHeader(List<string[]> rows)
    {
        for (var index = 0; index < Math.Min(rows.Count, 20); index++)
        {
            var columns = MapHeader(rows[index]);
            if (columns.ContainsKey(Field.Name) || columns.Keys.Count(field => field != Field.Attendance) >= 2) return index;
        }
        return -1;
    }

    private static Dictionary<Field, int> MapHeader(string[] row)
    {
        var columns = new Dictionary<Field, int>();
        for (var index = 0; index < row.Length; index++)
        {
            var text = Regex.Replace(row[index], @"[\s*()\[\]·.:]", "");
            if (text.Length is 0 or > 20 || Regex.IsMatch(text, "보호자|비상|담당|강사")) continue;
            Field? field =
                Regex.IsMatch(text, "연락처|전화|휴대폰|핸드폰|휴대전화") ? Field.Phone :
                Regex.IsMatch(text, "생년|생일|출생") ? Field.Birth :
                Regex.IsMatch(text, "^성별") ? Field.Gender :
                Regex.IsMatch(text, "나이|연령") ? Field.Age :
                Regex.IsMatch(text, "^(참석|참여|출석)(여부|확인|체크)?$") ? Field.Attendance :
                Regex.IsMatch(text, "^(이름|성명|성함|명단|참여자|참가자|참석자|신청자|(참여자|참가자|참석자|신청자)(이름|성명|명))") ? Field.Name :
                null;
            if (field is { } found) columns.TryAdd(found, index);
        }
        return columns;
    }

    private static Dictionary<Field, int> GuessColumns(List<string[]> rows)
    {
        var columns = new Dictionary<Field, int>();
        var width = rows.Count == 0 ? 0 : rows.Max(row => row.Length);
        for (var index = 0; index < width; index++)
        {
            var cells = rows.Where(row => index < row.Length).Select(row => row[index].Trim()).Where(cell => cell.Length > 0).ToList();
            if (cells.Count == 0) continue;
            bool Most(Func<string, bool> matches) => cells.Count(matches) * 2 > cells.Count;
            // 1, 2, 3…으로 이어지는 칸은 연번이다.
            if (cells.Count > 1 && cells.Select((cell, order) => cell == (order + 1).ToString()).All(match => match)) continue;
            if (Most(cell => NormalizePhone(cell).Length > 0)) columns.TryAdd(Field.Phone, index);
            else if (Most(cell => NormalizeGender(cell).Length > 0)) columns.TryAdd(Field.Gender, index);
            else if (Most(cell => NormalizeAgeOrBirth(cell).Contains('-'))) columns.TryAdd(Field.Birth, index);
            else if (Most(cell => NormalizeAgeOrBirth(cell).Length > 0)) columns.TryAdd(Field.Age, index);
            else if (Most(cell => Regex.IsMatch(cell, @"^[\p{L}\s*○]{2,30}$"))) columns.TryAdd(Field.Name, index);
        }
        return columns;
    }

    public static string NormalizeGender(string value) => value.Trim().ToLowerInvariant() switch
    {
        "남" or "남자" or "남성" or "m" or "male" => "남성",
        "여" or "여자" or "여성" or "f" or "female" => "여성",
        _ => ""
    };

    // 010 번호만 회원과 비교할 수 있다. 엑셀이 앞의 0을 지운 번호(1012345678)는 되살린다.
    public static string NormalizePhone(string value)
    {
        var digits = Regex.Replace(value, @"\D", "");
        if (digits.StartsWith("8210", StringComparison.Ordinal)) digits = "0" + digits[2..];
        if (digits.Length == 10 && digits.StartsWith("10", StringComparison.Ordinal)) digits = "0" + digits;
        return digits.Length == 11 && digits.StartsWith("010", StringComparison.Ordinal)
            ? $"{digits[..3]}-{digits.Substring(3, 4)}-{digits[7..]}"
            : "";
    }

    // "27", "만 27세" → "27" / "1998.3.2", "980302", "980302-2******" → "1998-03-02" / 알 수 없으면 ""
    public static string NormalizeAgeOrBirth(string value)
    {
        var text = value.Trim();
        var age = Regex.Match(text, @"^만?\s*(\d{1,3})\s*(세|살)?$");
        if (age.Success)
        {
            var number = int.Parse(age.Groups[1].Value);
            return number is >= 1 and <= 110 ? number.ToString() : "";
        }

        var parts = Regex.Match(text, @"^(\d{4}|\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*[.일]?(\s.*)?$");
        if (parts.Success) return BuildBirth(parts.Groups[1].Value, parts.Groups[2].Value, parts.Groups[3].Value);
        var compact = Regex.Match(text, @"^(\d{4}|\d{2})(\d{2})(\d{2})(-.*)?$");
        if (compact.Success) return BuildBirth(compact.Groups[1].Value, compact.Groups[2].Value, compact.Groups[3].Value);
        // 엑셀이 숫자로 저장하며 앞의 0을 지운 6자리 생년월일(30215 → 030215)
        return Regex.IsMatch(text, @"^\d{5}$") ? NormalizeAgeOrBirth("0" + text) : "";
    }

    private static string BuildBirth(string yearText, string month, string day)
    {
        var year = int.Parse(yearText);
        if (yearText.Length == 2) year += year > DateTime.Today.Year % 100 ? 1900 : 2000;
        return DateTime.TryParseExact($"{year:0000}-{int.Parse(month):00}-{int.Parse(day):00}", "yyyy-MM-dd",
                   CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) &&
               date.Year >= 1900 && date <= DateTime.Today
            ? date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : "";
    }

    private static string ReadText(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        var bytes = memory.ToArray();
        try
        {
            return new UTF8Encoding(false, true).GetString(bytes).TrimStart('\uFEFF');
        }
        catch (DecoderFallbackException)
        {
            // 엑셀의 기본 CSV 저장은 한국어 윈도우 문자(CP949)다.
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return Encoding.GetEncoding(949).GetString(bytes);
        }
    }

    private static List<string[]> SplitDelimited(string text, char delimiter)
    {
        var rows = new List<string[]>();
        var row = new List<string>();
        var cell = new StringBuilder();
        var quoted = false;
        void EndCell() { row.Add(cell.ToString()); cell.Clear(); }
        void EndRow() { EndCell(); rows.Add(row.ToArray()); row.Clear(); }
        for (var index = 0; index < text.Length; index++)
        {
            var letter = text[index];
            if (quoted)
            {
                if (letter != '"') cell.Append(letter);
                else if (index + 1 < text.Length && text[index + 1] == '"') { cell.Append('"'); index++; }
                else quoted = false;
            }
            else if (letter == '"' && cell.Length == 0) quoted = true;
            else if (letter == delimiter) EndCell();
            else if (letter == '\n') EndRow();
            else if (letter != '\r') cell.Append(letter);
        }
        if (cell.Length > 0 || row.Count > 0) EndRow();
        return rows;
    }

    // 엑셀 파일의 시트를 순서대로 읽는다(엑셀이 설치되어 있지 않아도 된다).
    private static IEnumerable<List<string[]>> ReadWorkbook(string path)
    {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        FileStream stream;
        ZipArchive archive;
        try
        {
            stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            archive = new ZipArchive(stream, ZipArchiveMode.Read);
        }
        catch (InvalidDataException)
        {
            throw new InvalidOperationException("엑셀 파일을 열 수 없습니다. 암호가 걸려 있으면 암호를 풀고 다시 저장해 주세요.");
        }

        using (stream)
        using (archive)
        {
            XDocument? Load(string name)
            {
                var entry = archive.GetEntry(name);
                if (entry is null) return null;
                using var content = entry.Open();
                return XDocument.Load(content);
            }

            var shared = Load("xl/sharedStrings.xml")?.Root!.Elements(main + "si")
                .Select(item => ReadRichText(item, main)).ToList() ?? [];
            var dateStyles = ReadDateStyles(Load("xl/styles.xml"), main);
            var targets = Load("xl/_rels/workbook.xml.rels")?.Root!.Elements()
                .ToDictionary(item => (string)item.Attribute("Id")!, item => (string)item.Attribute("Target")!) ?? [];
            var workbook = Load("xl/workbook.xml")
                ?? throw new InvalidOperationException("엑셀 파일을 열 수 없습니다. .xlsx로 다시 저장해 주세요.");
            foreach (var sheet in workbook.Root!.Element(main + "sheets")!.Elements(main + "sheet"))
            {
                if (!targets.TryGetValue((string?)sheet.Attribute(relation + "id") ?? "", out var target)) continue;
                var document = Load(target.StartsWith('/') ? target[1..] : "xl/" + target);
                if (document?.Root?.Element(main + "sheetData") is not { } data) continue;
                yield return data.Elements(main + "row")
                    .Select(row => ReadRow(row, main, shared, dateStyles))
                    .Where(row => row.Any(cell => cell.Length > 0))
                    .ToList();
            }
        }
    }

    private static string[] ReadRow(XElement row, XNamespace main, List<string> shared, HashSet<int> dateStyles)
    {
        var cells = new List<string>();
        foreach (var cell in row.Elements(main + "c"))
        {
            var letters = Regex.Match((string?)cell.Attribute("r") ?? "", "^[A-Z]+").Value;
            var column = letters.Length == 0 ? cells.Count : letters.Aggregate(0, (sum, letter) => sum * 26 + letter - 'A' + 1) - 1;
            while (cells.Count < column) cells.Add("");
            var raw = (string?)cell.Element(main + "v") ?? "";
            cells.Add((string?)cell.Attribute("t") switch
            {
                "s" => int.TryParse(raw, out var index) && index < shared.Count ? shared[index] : "",
                "inlineStr" => cell.Element(main + "is") is { } inline ? ReadRichText(inline, main) : "",
                "e" => "",
                "str" or "b" or "d" => raw,
                _ => FormatNumber(raw, dateStyles.Contains((int?)cell.Attribute("s") ?? 0))
            });
        }
        return cells.ToArray();
    }

    // 한자 옆 읽는 법(rPh)은 빼고 글자만 잇는다.
    private static string ReadRichText(XElement item, XNamespace main) =>
        string.Concat(item.Elements(main + "t").Concat(item.Elements(main + "r").Elements(main + "t")).Select(text => text.Value));

    private static string FormatNumber(string raw, bool isDate)
    {
        if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)) return raw;
        if (isDate && number is >= 1 and < 2958466)
            return DateTime.FromOADate(number).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return number.ToString("0.##########", CultureInfo.InvariantCulture);
    }

    private static HashSet<int> ReadDateStyles(XDocument? styles, XNamespace main)
    {
        var result = new HashSet<int>();
        if (styles?.Root is not { } root) return result;
        var custom = root.Element(main + "numFmts")?.Elements(main + "numFmt")
            .Where(format => Regex.IsMatch(
                Regex.Replace((string?)format.Attribute("formatCode") ?? "", "\"[^\"]*\"|\\[[^\\]]*\\]", ""),
                "y|d", RegexOptions.IgnoreCase))
            .Select(format => (int)format.Attribute("numFmtId")!).ToHashSet() ?? [];
        var index = 0;
        foreach (var style in root.Element(main + "cellXfs")?.Elements(main + "xf") ?? [])
        {
            var id = (int?)style.Attribute("numFmtId") ?? 0;
            if (id is >= 14 and <= 17 or 22 or >= 27 and <= 31 or 36 or >= 50 and <= 58 || custom.Contains(id)) result.Add(index);
            index++;
        }
        return result;
    }
}

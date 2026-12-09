using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ReviewMerge {
    // Shared interpretation of reviewer names, box cells and volume parts. Excel formulas mirror these rules.
    public static class Rules {
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        static readonly XNamespace N = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        public const int MaxBoxesInCell = 100;
        static string Text(object v) { return XlsxReader.Text(v); }

        // Names: "Яковлева Александра Алексеевна", "Яковлева А.А.", "АА Яковлева" and "А.А.Яковлева" share the surname "Яковлева".
        public static string CleanName(object value) { return Regex.Replace(Text(value), @"\s+", " "); }
        static string[] NameTokens(string name) {
            string s = Regex.Replace(CleanName(name), @"(?<=\p{Lu}\.)(?=\p{Lu}\p{Ll})", " ");
            return s.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Select(t => t.Trim(',', ';')).Where(t => t != "").ToArray();
        }
        static bool IsInitials(string token) { return Regex.IsMatch(token, @"^(?:\p{Lu}\.?){1,3}$") || Regex.IsMatch(token, @"^(?:\p{L}\.){1,3}$"); }
        static bool IsPatronymic(string token) { return Regex.IsMatch(token, @"^\p{L}{3,}(?:ич|вна|чна|оглы|кызы)$", RegexOptions.IgnoreCase); }
        // The surname is the first word that is not initials, except for a full name with its patronymic: "КИМ Алексей Петрович"
        // (a short surname in capitals) and "Пётр Петрович Петров" (first name, patronymic, surname). -1 when there is no word.
        static int SurnameIndex(string[] tokens) {
            if (tokens.Length == 3 && IsPatronymic(tokens[2]) && !IsPatronymic(tokens[1]) && Regex.IsMatch(tokens[0], @"^\p{Lu}{2,3}$") && !IsInitials(tokens[1])) return 0;
            if (tokens.Length == 3 && IsPatronymic(tokens[1]) && !IsPatronymic(tokens[2]) && !IsInitials(tokens[0]) && !IsInitials(tokens[2])) return 2;
            for (int i = 0; i < tokens.Length; i++) if (!IsInitials(tokens[i])) return i;
            return -1;
        }
        public static string Surname(string name) {
            var tokens = NameTokens(name);
            if (tokens.Length == 0) return "";
            int index = SurnameIndex(tokens); string s = tokens[index < 0 ? 0 : index];
            s = s.TrimEnd('.');
            if (s.Length > 1 && (s == s.ToLowerInvariant() || s == s.ToUpperInvariant())) s = char.ToUpperInvariant(s[0]) + s.Substring(1).ToLowerInvariant();
            return s;
        }
        public static string SurnameKey(string name) { return Surname(name).ToUpperInvariant().Replace('Ё', 'Е'); }
        // First name and patronymic in order: a word stays a word, initials give one letter each.
        // "Яковлева Александра Алексеевна" gives АЛЕКСАНДРА, АЛЕКСЕЕВНА; "АА Яковлева" and "Яковлева А.А." give А, А.
        static List<string> GivenNames(string name) {
            var tokens = NameTokens(name); int surname = SurnameIndex(tokens); var result = new List<string>();
            for (int i = 0; i < tokens.Length; i++) {
                string t = tokens[i]; if (i == surname) continue;
                if (IsInitials(t)) result.AddRange(t.Where(char.IsLetter).Select(ch => ch.ToString())); else result.Add(t.TrimEnd('.'));
            }
            return result.Select(t => t.ToUpperInvariant().Replace('Ё', 'Е')).ToList();
        }
        public static string Initials(string name) { return string.Concat(GivenNames(name).Select(t => t.Substring(0, 1))); }
        // Words besides the surname: 2 for a full name, 0 for initials or a bare surname.
        public static int Fullness(string name) { var tokens = NameTokens(name); int surname = SurnameIndex(tokens); return Enumerable.Range(0, tokens.Length).Count(i => i != surname && !IsInitials(tokens[i])); }
        // One surname and a name that agrees in every written part: "АА Яковлева" and "Яковлева Александра Алексеевна" agree;
        // "Иванов Алексей Андреевич" and "Иванов Александр Александрович" do not, although their initials are the same.
        public static bool InitialsAgree(string a, string b) {
            var x = GivenNames(a); var y = GivenNames(b);
            if (SurnameKey(a) == "" || SurnameKey(a) != SurnameKey(b) || x.Count == 0 || y.Count == 0) return false;
            for (int i = 0; i < Math.Min(x.Count, y.Count); i++) {
                if (x[i].Length > 1 && y[i].Length > 1 ? x[i] != y[i] : x[i][0] != y[i][0]) return false;
            }
            return true;
        }
        // One person in two spellings: the same surname and agreeing given names, or a bare surname ("Петров" and "Петров П.П.").
        public static bool SamePersonSpelling(string a, string b) {
            return SurnameKey(a) != "" && SurnameKey(a) == SurnameKey(b) && (GivenNames(a).Count == 0 || GivenNames(b).Count == 0 || InitialsAgree(a, b));
        }
        // Same person written identically apart from case, spaces after initials and Ё.
        public static string NameKey(string name) { return Regex.Replace(CleanName(name), @"\.\s+", ".").ToUpperInvariant().Replace('Ё', 'Е'); }

        internal const string BoxCharacters = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZАБВГДЕЁЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ.";
        internal const int MaxBoxIdLength = 48;
        // Shared with the worksheet formulas. Prefixes are removed at the start of a token only.
        internal static readonly string[][] BoxSigns = {
            new[]{"–","-"}, new[]{"—","-"}, new[]{" -","-"}, new[]{"- ","-"}, new[]{" И ",","},
            new[]{";",","}, new[]{"/",","}, new[]{":",","}, new[]{"№",""}, new[]{"#",""},
            new[]{"(",""}, new[]{")",""}, new[]{" ",","}, new[]{",КОРОБА",","}, new[]{",КОРОБ",","},
            new[]{",КОР.",","}, new[]{",К.",","}, new[]{",,",","}, new[]{",,",","}
        };
        internal static string BoxNormal(object value) {
            string text = "," + CleanName(value).ToUpperInvariant();
            foreach (var pair in BoxSigns) text = text.Replace(pair[0], pair[1]);
            return text.Substring(1);
        }
        static readonly Regex BoxId = new Regex(@"^[1-9][A-ZА-ЯЁ0-9]*(?:\.[A-ZА-ЯЁ0-9]+)*$", RegexOptions.CultureInvariant);
        static string CanonicalBoxId(string part) {
            part = Regex.Replace(part, @"^([0-9]+)\.0+$", "$1").TrimStart('0');
            if (part.Length == 0 || part.Length > MaxBoxIdLength || !BoxId.IsMatch(part)) return null;
            return Regex.IsMatch(part, @"^[0-9]{7}") ? null : part;
        }
        // An identifier is text, not a floating point number: 1, 1А, 1.1 and 1.10 are all distinct.
        public static List<string> ParseBoxes(object value, out bool valid) {
            var result = new List<string>(); valid = true;
            string raw = Text(value);
            if (raw == "") return result;
            string text = Regex.Replace(BoxNormal(value), @"^([0-9]+),0+$", "$1");
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (string part in text.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)) {
                var range = Regex.Match(part, @"^([0-9]+)-([0-9]+)$");
                if (range.Success) {
                    int from, to;
                    if (!int.TryParse(range.Groups[1].Value, out from) || !int.TryParse(range.Groups[2].Value, out to) ||
                        from <= 0 || to < from || to >= 1000000 || to - from >= MaxBoxesInCell) { valid = false; return new List<string>(); }
                    for (int n = from; n <= to; n++) { string id = n.ToString(Inv); if (seen.Add(id)) result.Add(id); }
                } else {
                    string id = CanonicalBoxId(part);
                    if (id == null) { valid = false; return new List<string>(); }
                    if (seen.Add(id)) result.Add(id);
                }
                if (result.Count > MaxBoxesInCell) { valid = false; return new List<string>(); }
            }
            valid = result.Count != 0;
            return result;
        }
        // «Замечания устранены»: 1, a date or any other mark; empty, 0 and «нет» are not a mark. The Справка formula mirrors this.
        public static bool IsResolved(object value) {
            if (value is bool) return (bool)value;
            string s = CleanName(value); double number;
            if (s == "" || XlsxReader.Normal(s) == "НЕТ") return false;
            return !double.TryParse(s.Replace(',', '.'), NumberStyles.Float, Inv, out number) || number != 0;
        }
        public static bool IsRemarkMark(object value) {
            if (value is bool) return (bool)value;
            double number; return double.TryParse(Text(value).Replace(',', '.'), NumberStyles.Float, Inv, out number) && number == 1;
        }
        // Keep the saved cache and live Excel calculations consistent on pasted whitespace.
        // The no-break space is a literal: CHAR(160) depends on the code page of the computer.
        public static string ExcelText(string cell) {
            string s = cell + "&\"\"";
            foreach (string token in new[]{"\"\u00a0\"","CHAR(9)","CHAR(10)","CHAR(13)","\"\u202f\"","\"\u2007\""})
                s = "SUBSTITUTE(" + s + "," + token + ",\" \")";
            return "TRIM(" + s + ")";
        }
        static string ExcelNumber(string text) {
            return "VALUE(SUBSTITUTE(SUBSTITUTE(" + text + ",\".\",MID(1/2,2,1)),\",\",MID(1/2,2,1)))";
        }
        public static string ResolvedFormula(string cell) {
            string s = ExcelText(cell);
            return "IF(ISLOGICAL(" + cell + "),IF(" + cell + ",1,0),IF(OR(" + s + "=\"\",UPPER(" + s + ")=\"НЕТ\",IFERROR(" + ExcelNumber(s) + ",1)=0),0,1))";
        }
        public static string RemarkMarkFormula(string cell) {
            return "IF(ISLOGICAL(" + cell + "),IF(" + cell + ",1,0),IFERROR(IF(" + ExcelNumber(ExcelText(cell)) + "=1,1,0),0))";
        }
        public const string ResolvedHeader = "Замечания устранены";
        // "Замечания устранены", "Замечание устранено" or "Устранено"; "Срок устранения" is another column.
        public static bool IsResolvedHeader(object header) { return Regex.IsMatch(XlsxReader.Normal(header), @"^(?:ЗАМЕЧАНИ[ЕЯ] )?УСТРАНЕН[ОЫ]?(?![\p{L}\p{N}])"); }
        internal static readonly string[] DocumentationKinds = { "ПД", "ИИ", "ДПТ" };
        internal static string DocumentationKind(object value) {
            string kind = XlsxReader.Normal(value);
            return DocumentationKinds.Contains(kind) ? kind : "";
        }
        public static string Kind(object kind) { string k = DocumentationKind(kind); return k == "" ? "Не указан" : k; }
        public static List<string> BoxKeys(object kind, object box) {
            bool valid; string k = Kind(kind);
            return ParseBoxes(box, out valid).Select(n => k + "|" + n).ToList();
        }
        // An unchecked row may already have a box number and an explicit documentation kind in its filename.
        internal static string BoxKind(object kind, object file) {
            string explicitKind = DocumentationKind(kind);
            if (explicitKind != "") return explicitKind;
            var match = Regex.Match(XlsxReader.Normal(file), @"^(?:РАЗДЕЛ|ПОДРАЗДЕЛ)\s+(ПД|ИИ|ДПТ)(?![\p{L}\p{N}])");
            return match.Success ? match.Groups[1].Value : "";
        }
        internal static List<string> BoxKeys(MergedRow row) {
            return BoxKeys(BoxKind(row.Values[10], row.Values[2]), row.Values[11]);
        }
        // Several boxes of one record are kept as ";ПД|45;ПД|46;" so formulas can look for ";ПД|45;".
        public static string BoxList(IEnumerable<string> keys) { var list = keys.ToList(); return list.Count == 0 ? "" : ";" + string.Join(";", list) + ";"; }
        public static string BoxDisplay(string key) { int bar = key.IndexOf('|'); return bar < 0 ? key : key.Substring(bar + 1) + key.Substring(0, bar).ToLowerInvariant(); }
        public static string BoxListDisplay(string list) { return string.Join(", ", (list ?? "").Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).Select(BoxDisplay)); }

        public static IEnumerable<int> StageNumbers(object value) {
            var pattern = @"(?<![\p{L}\p{N}])(?:ЭТАП\s*(?:№\s*)?(?<n>[0-9]+)|(?<n>[0-9]+)\s+ЭТАП(?:А|Е)?)(?![\p{L}\p{N}])";
            foreach (Match match in Regex.Matches(XlsxReader.Normal(value), pattern)) {
                int number;
                if (int.TryParse(match.Groups["n"].Value, out number) && number > 0) yield return number;
            }
        }

        // Volume: fragments, parts and brochures ("Фрагмент 2", "_фрагмент1", "_Часть1", "(Часть 6.2)", "(Брошюра 1 из 12)"), changes ("_изм.1") and the ИУЛ ending
        // ("-УЛ", "-ИУЛ", also with an organization or number after it: "-УЛ-ГТСС1", "-УЛ-2") belong to one volume.
        static string FileStem(object file, object ext) {
            string name = XlsxReader.Normal(file), e = XlsxReader.Normal(ext).TrimStart('.');
            if (e != "" && name.EndsWith("." + e, StringComparison.Ordinal)) name = name.Substring(0, name.Length - e.Length - 1);
            return name;
        }
        public const string DefaultBrochureSuffixes = "брошюра; бр.";
        const string PartBoundary = @"\s*[\(\[ _,\-]*(?<![\p{L}\p{N}])";
        static string StripVolumeParts(string name, bool groupBrochures) {
            string parts = groupBrochures ? "ФРАГМЕНТ|ЧАСТЬ|БРОШЮРА" : "ФРАГМЕНТ|ЧАСТЬ";
            for (int i = 0; i < 2; i++) {
                name = Regex.Replace(name, PartBoundary + "(?:" + parts + @")\s*(?:№|N)?\s*\d+(?:\.\d+)*(?:\s*ИЗ\s*\d+)?[\)\]]*", "");
                name = Regex.Replace(name, @"[\(\[ _,\-]+ИЗМ[.\s]*\d+[\)\]]*$", "");
                name = Regex.Replace(name, @"[-_ ]+[\(\[]?И?УЛ[\)\]]?(?:[-_][\p{L}\p{N}]+)*$", "");
            }
            return Regex.Replace(name, @"\s+", " ").Trim();
        }
        public static string VolumeKey(object file, object ext) {
            return StripVolumeParts(FileStem(file, ext), true);
        }

        internal static List<string> BrochureMarkers(string suffixes) {
            var markers = (suffixes ?? "").Split(new[] { ';', ',', '\r', '\n' })
                .Select(s => XlsxReader.Normal(s).TrimStart('(', '[', ' ', '_', '-')).Where(s => s != "")
                .Distinct().OrderByDescending(s => s.Length).ThenBy(s => s, StringComparer.Ordinal).ToList();
            if (markers.Count == 0) markers.AddRange(XlsxReader.Normal(DefaultBrochureSuffixes).Split(';').Select(s => s.Trim()));
            return markers;
        }
        static string BrochureLabel(Match file, Match number) {
            var match = file.Groups["serial"].Success || !number.Success ? file : number;
            string serial = match.Groups["serial"].Value;
            return serial == "" ? " (" + match.Groups["marker"].Value + ")" : " (брошюра " + serial + ")";
        }
        static string BrochureParentNumber(string number) {
            return number.StartsWith("ТОМ ", StringComparison.Ordinal) ? Regex.Replace(number, @"^ТОМ\s+(?:№\s*)?", "") : number;
        }
        static void IdentifyBrochures(List<string> names, List<string> numbers, bool separate, string suffixes) {
            var markers = string.Join("|", BrochureMarkers(suffixes).Select(Regex.Escape));
            var pattern = new Regex(PartBoundary + "(?<marker>" + markers + ")" +
                @"(?:[\s_\-]*(?:№|N)?\s*(?<serial>\d+(?:\.\d+)*)(?:\s*ИЗ\s*\d+)?)?\s*[\)\]]*$");
            var byFile = names.Select(name => pattern.Match(name)).ToList();
            var byNumber = numbers.Select(number => pattern.Match(number)).ToList();
            var namedBrochures = new HashSet<string>(StringComparer.Ordinal);
            var parentNumbers = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < names.Count; i++) {
                if (!byFile[i].Success && !byNumber[i].Success) continue;
                string label = separate ? BrochureLabel(byFile[i], byNumber[i]) : "";
                if (byFile[i].Success) namedBrochures.Add(names[i].Substring(0, byFile[i].Index) + label);
                string parent = BrochureParentNumber(byNumber[i].Success ? numbers[i].Substring(0, byNumber[i].Index) : numbers[i]);
                if (parent != "") parentNumbers.Add(parent);
            }

            for (int i = 0; i < names.Count; i++) {
                var fromFile = byFile[i];
                var fromNumber = byNumber[i];
                if (!fromFile.Success && !fromNumber.Success) {
                    if (!separate) {
                        if (names[i].Contains("БРОШЮРА")) names[i] = StripVolumeParts(names[i], true);
                        string candidate = BrochureParentNumber(numbers[i]);
                        if (parentNumbers.Contains(candidate)) numbers[i] = candidate;
                    }
                    continue;
                }
                string label = separate ? BrochureLabel(fromFile, fromNumber) : "";
                string stem = names[i];
                if (fromFile.Success) stem = stem.Substring(0, fromFile.Index);
                else {
                    // An attachment with a marked volume number may share the named brochure's
                    // stem before its own file designation (for example, СМ2.9.2_ЛСР-…).
                    for (int separator = stem.LastIndexOf('_'); separator > 0; separator = stem.LastIndexOf('_', separator - 1)) {
                        string candidate = stem.Substring(0, separator).TrimEnd();
                        if (namedBrochures.Contains(candidate + label)) { stem = candidate; break; }
                    }
                }
                names[i] = stem + label;
                string parent = BrochureParentNumber(fromNumber.Success ? numbers[i].Substring(0, fromNumber.Index) : numbers[i]);
                if (parent == "" && fromFile.Success) {
                    // A PDF titled «Том 9.2.2.2.1 (Брошюра …)» can have a blank number column.
                    string namedNumber = BrochureParentNumber(stem);
                    if (namedNumber != stem && parentNumbers.Contains(namedNumber)) parent = namedNumber;
                }
                numbers[i] = parent == "" ? "" : parent + label;
            }
        }
        // A volume number can repeat across documentation kinds. Unlabeled files can still join a numbered volume
        // when the number and file stem identify a single candidate (for example, an ИУЛ next to its volume).
        public static List<string> VolumeKeys(IList<MergedRow> rows, List<string> notes = null, bool brochuresAsVolumes = false, string brochureSuffixes = null) {
            var names = rows.Select(r => StripVolumeParts(FileStem(r.Values[2], r.Values[3]), false)).ToList();
            var numbers = rows.Select(r => { string n = XlsxReader.Normal(r.VolumeNumber); return Regex.IsMatch(n, @"^(?:(?:Б\s*/?\s*Н|БЕЗ НОМЕРА)(?:\s*\d+)?|НЕТ|[-–—]+)\.?$") ? "" : n; }).ToList();
            IdentifyBrochures(names, numbers, brochuresAsVolumes, brochureSuffixes);
            var kinds = rows.Select(r => XlsxReader.Normal(r.Values[10])).ToList();
            var numbered = Enumerable.Range(0, rows.Count).Where(i => numbers[i] != "").ToList();
            var byName = numbered.ToLookup(i => names[i], StringComparer.Ordinal);
            var byNumber = numbered.ToLookup(i => numbers[i], StringComparer.Ordinal);
            var sharedNumbers = new HashSet<string>(byNumber.Where(g => g.Select(i => kinds[i]).Where(k => k != "").Distinct().Skip(1).Any()).Select(g => g.Key), StringComparer.Ordinal);
            var keys = new string[rows.Count];
            foreach (int i in numbered) {
                string number = numbers[i], kind = kinds[i];
                if (!sharedNumbers.Contains(number)) { keys[i] = "№ " + number; continue; }
                if (kind == "") {
                    var matches = byName[names[i]].Where(j => numbers[j] == number && kinds[j] != "").Select(j => kinds[j]).Distinct().Take(2).ToList();
                    if (matches.Count == 1) kind = matches[0];
                }
                keys[i] = kind == "" ? names[i] : kind + " № " + number;
            }
            for (int i = 0; i < rows.Count; i++) {
                if (keys[i] != null) continue;
                var candidates = byName[names[i]].Where(j => kinds[i] == "" || kinds[j] == "" || kinds[j] == kinds[i])
                    .Select(j => keys[j]).Distinct().Take(2).ToList();
                keys[i] = candidates.Count == 1 ? candidates[0] : names[i];
            }
            if (notes != null)
                foreach (var g in numbered.Where(i => keys[i] != names[i]).GroupBy(i => keys[i], StringComparer.Ordinal)) {
                    var files = g.GroupBy(i => names[i], StringComparer.Ordinal).Select(n => Text(rows[n.First()].Values[2])).ToList();
                    if (files.Count > 1) notes.Add("«" + Text(rows[g.First()].VolumeNumber) + "»: " + string.Join("; ", files.Select(n => "«" + n + "»")));
                }
            return keys.ToList();
        }
        // ИУЛ is a part of a volume, never a volume of its own: "…-УЛ", "…-ИУЛ", "…-УЛ-ГТСС1".
        public static bool IsUl(object file, object ext) {
            return Regex.IsMatch(FileStem(file, ext), @"(?:^|[-_ \(\[])И?УЛ[\)\]]?(?:[-_][\p{L}\p{N}]+)*$");
        }

        // Excel may omit row and cell addresses; number them the way Excel reads them.
        public static void NumberCells(XDocument sheet) {
            var data = sheet == null || sheet.Root == null ? null : sheet.Root.Element(N + "sheetData");
            if (data == null) return;
            int row = 0;
            foreach (var r in data.Elements(N + "row")) {
                int n; if (int.TryParse((string)r.Attribute("r"), out n)) row = n; else { row++; r.SetAttributeValue("r", row); }
                int col = 0;
                foreach (var c in r.Elements(N + "c")) {
                    string address = (string)c.Attribute("r");
                    if (address == null) { col++; c.SetAttributeValue("r", MergeEngine.ExcelColumn(col) + row); continue; }
                    int k = 0; foreach (char ch in address) { if (ch < 'A' || ch > 'Z') break; k = k * 26 + ch - 'A' + 1; }
                    col = k;
                }
            }
        }
    }
}

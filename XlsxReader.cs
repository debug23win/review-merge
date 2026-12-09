using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ReviewMerge {
    // Values use the original logical A:T schema internally. Only worksheet addresses
    // shift when the optional text field is present after the box column.
    public sealed class RegisterColumns {
        public bool HasVolumeNumber;
        public int Count { get { return HasVolumeNumber ? 21 : 20; } }
        public int Physical(int logical) { return logical >= 13 && HasVolumeNumber ? logical + 1 : logical; }
        public string Letter(int logical) { return MergeEngine.ExcelColumn(Physical(logical)); }
        public string Marks { get { return Letter(13) + ":" + Letter(18); } }
        public string Notes { get { return Letter(19) + ":" + Letter(20); } }
    }
    public sealed class SourceRow {
        public int Row;
        public string File;
        public object[] Values = new object[20];
        // Values as they are in the file when Values were interpreted (a mark "да" read as 1).
        public object[] Written;
        public object FirstDateSource;
        public bool IsConsolidated;
        public string VolumeNumber;
        // «Замечания устранены»: 1, a date or another mark after the notes; empty when the file has no such column.
        public object Resolved;
        public RegisterColumns Columns;
    }
    public sealed class SourceBook {
        public string Path;
        public int HeaderRow, DataStart, ResolvedColumn;
        public RegisterColumns Columns;
        public readonly List<SourceRow> Rows = new List<SourceRow>();
        public readonly List<SourceRow> Orphans = new List<SourceRow>();
        // The row of column numbers (1, 2, 3 …) found among the data, e.g. moved there by a sort in Excel: not a document.
        public readonly List<int> NumberRows = new List<int>();
    }
    // Cell values of a sheet by row number; Values[0] is column A.
    public sealed class RawSheet {
        public string Path;
        public bool Date1904;
        public readonly SortedDictionary<int, object[]> Rows = new SortedDictionary<int, object[]>();
        // Merged ranges as first row, first column, last row, last column; custom row heights.
        public readonly List<int[]> Merges = new List<int[]>();
        public readonly Dictionary<int, double> Heights = new Dictionary<int, double>();
        public object At(int row, int col) { object[] v; return col >= 1 && Rows.TryGetValue(row, out v) && col <= v.Length ? v[col - 1] : null; }
    }
    public static class XlsxReader {
        static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        public static string Text(object value) {
            return value == null ? "" : Convert.ToString(value, Inv).Trim();
        }
        public static string Normal(object value) {
            string s = Text(value);
            s = s.IndexOf('№') < 0 ? s.Normalize(NormalizationForm.FormKC) : string.Join("№", s.Split('№').Select(p => p.Normalize(NormalizationForm.FormKC)));
            return Regex.Replace(s, @"\s+", " ").ToUpperInvariant();
        }
        public static double? DateSerial(object value) {
            if (value == null || Text(value) == "") return null;
            double number;
            if (value is double || value is int || value is long) {
                number = Convert.ToDouble(value, Inv);
                if (number >= 36526 && number < 109575) return Math.Floor(number);
                return null;
            }
            DateTime dt;
            var s = Regex.Replace(Text(value), @"\s*(?:г\.?|года)\s*$", "", RegexOptions.IgnoreCase).TrimEnd('.');
            var formats = new [] { "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yy", "d.M.yy", "yyyy-MM-dd", "dd/MM/yyyy", "d/M/yyyy", "dd.MM.yyyy HH:mm", "d.M.yyyy H:mm", "d.M.yyyy H:mm:ss", "yyyy-MM-ddTHH:mm:ss" };
            if (DateTime.TryParseExact(s, formats, new CultureInfo("ru-RU"), DateTimeStyles.AllowWhiteSpaces, out dt))
                return dt.Year >= 2000 && dt.Year < 2200 ? (double?)dt.Date.ToOADate() : null;
            if (Regex.IsMatch(s,@"^\d{4}-\d{2}-\d{2}") && DateTime.TryParse(s,Inv,DateTimeStyles.RoundtripKind,out dt))
                return dt.Year >= 2000 && dt.Year < 2200 ? (double?)dt.Date.ToOADate() : null;
            if (double.TryParse(s.Replace(',', '.'), NumberStyles.Float, Inv, out number) && number >= 36526 && number < 109575)
                return Math.Floor(number);
            return null;
        }
        static string TimeKey(object value) {
            double n;
            if (value is double && (n = (double)value) >= 0)
                return DateTime.FromOADate(n - Math.Floor(n)).ToString("HH:mm:ss", Inv);
            DateTime dt;
            if (DateTime.TryParseExact(Text(value), new [] { "H:mm", "HH:mm", "H:mm:ss", "HH:mm:ss", "d.M.yyyy H:mm", "d.M.yyyy H:mm:ss", "yyyy-MM-ddTHH:mm:ss" }, Inv, DateTimeStyles.None, out dt))
                return dt.ToString("HH:mm:ss", Inv);
            return Normal(value);
        }
        public static string Key(SourceRow row) {
            string filename = Normal(row.Values[2]);
            string extension = Normal(row.Values[3]).TrimStart('.');
            if (extension != "" && filename.EndsWith("." + extension, StringComparison.Ordinal))
                filename = filename.Substring(0, filename.Length - extension.Length - 1);
            double? date = DateSerial(row.Values[5]);
            string crc = Normal(row.Values[7]);
            if (Regex.IsMatch(crc, @"^[0-9A-F]{1,8}$")) crc = crc.PadLeft(8, '0');
            return string.Join("\u001f", new [] { filename, extension, crc,
                date.HasValue ? date.Value.ToString(Inv) : Normal(row.Values[5]), TimeKey(row.Values[6]) });
        }
        // The key without CRC32: a record whose CRC32 is missing finds the only document with the same name, format, upload date and time.
        public static string LooseKey(SourceRow row) {
            var parts = Key(row).Split('\u001f'); parts[2] = ""; return string.Join("\u001f", parts);
        }
        // A damaged, encrypted or missing file gives a Russian message with its name instead of the .NET text.
        sealed class DamagedBookException : Exception { public readonly string Part; public DamagedBookException(string part, Exception inner) : base(inner.Message, inner) { Part = part; } }
        static ZipArchive OpenBook(Stream stream) {
            try { return new ZipArchive(stream, ZipArchiveMode.Read); } catch (InvalidDataException ex) { throw new DamagedBookException(null, ex); }
        }
        static T ReadBook<T>(string path, Func<T> read) {
            try { return read(); }
            catch (DamagedBookException ex) { throw new InvalidDataException(System.IO.Path.GetFileName(path) + ": не удалось прочитать книгу .xlsx" + (ex.Part != null ? " (раздел " + ex.Part + ")" : "") + " — файл повреждён или защищён паролем. Откройте его в Excel и сохраните как «Книга Excel (.xlsx)» без пароля.", ex.InnerException); }
            catch (FileNotFoundException ex) { throw new FileNotFoundException("Файл не найден: " + path, path, ex); }
            catch (DirectoryNotFoundException ex) { throw new FileNotFoundException("Файл не найден: " + path, path, ex); }
        }
        static XDocument Load(ZipArchive z, string entryName) {
            var entry = z.GetEntry(entryName);
            if (entry == null) throw new InvalidDataException("В Excel отсутствует раздел " + entryName);
            if (entry.Length > 150000000) throw new InvalidDataException("Раздел Excel слишком большой: " + entryName);
            try {
                using (var stream = entry.Open())
                using (var reader = ReadXml(stream))
                    return XDocument.Load(reader);
            } catch (XmlException ex) { throw new DamagedBookException(entryName, ex); }
            catch (InvalidDataException ex) { throw new DamagedBookException(entryName, ex); }
        }
        static XmlReader ReadXml(Stream stream) {
            return XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 150000000 });
        }
        static object RawValue(XElement cell,IList<string> strings) {
            if(cell==null)return null;
            string type=(string)cell.Attribute("t"),raw=(string)cell.Element(Ns+"v");
            if(type=="inlineStr")return string.Concat(cell.Descendants(Ns+"t").Select(t=>t.Value));
            int index;if(type=="s"&&int.TryParse(raw,out index)&&index>=0&&index<strings.Count)return strings[index];
            double number;if(type!="str"&&type!="e"&&double.TryParse(raw,NumberStyles.Float,Inv,out number))return number;
            return raw;
        }
        static int Column(string address) {
            int result = 0;
            foreach (char ch in address) { if (ch < 'A' || ch > 'Z') break; result = result * 26 + ch - 'A' + 1; }
            return result;
        }
        static string WorksheetPart(ZipArchive zip, XElement sheet) {
            var rels = Load(zip, "xl/_rels/workbook.xml.rels");
            string id = (string)sheet.Attribute(Rel + "id");
            var relationship = rels.Root.Elements().FirstOrDefault(e => (string)e.Attribute("Id") == id);
            if (relationship == null) throw new InvalidDataException("Не удалось найти основной лист Excel.");
            string target = ((string)relationship.Attribute("Target")).Replace('\\', '/');
            target = target.StartsWith("/") ? target.TrimStart('/') : "xl/" + target;
            if (target.Contains("../")) throw new InvalidDataException("Неподдерживаемая ссылка на лист Excel.");
            return target;
        }
        static List<string> SharedStrings(ZipArchive zip) {
            return zip.GetEntry("xl/sharedStrings.xml") == null ? new List<string>() :
                Load(zip, "xl/sharedStrings.xml").Root.Elements(Ns + "si")
                    .Select(e => string.Concat(e.Descendants(Ns + "t").Select(t => t.Value))).ToList();
        }
        // The worksheet of a sheet name (null when the book has no such sheet), the shared strings and the date system of the book.
        static XDocument SheetXml(ZipArchive zip, string sheetName, out List<string> strings, out bool date1904) {
            var workbook = Load(zip, "xl/workbook.xml");
            strings = new List<string>();
            string dateSystem = (string)workbook.Root.Element(Ns + "workbookPr").NullAttribute("date1904");
            date1904 = dateSystem == "1" || string.Equals(dateSystem, "true", StringComparison.OrdinalIgnoreCase);
            var sheet = workbook.Descendants(Ns + "sheet").FirstOrDefault(s =>
                string.Equals(((string)s.Attribute("name") ?? "").Trim(), sheetName.Trim(), StringComparison.OrdinalIgnoreCase));
            if (sheet == null) return null;
            strings = SharedStrings(zip);
            var data = Load(zip, WorksheetPart(zip, sheet));
            Rules.NumberCells(data);
            return data;
        }

        internal static string ReadSummaryTitle(string path,string preferredName,string mainName) {
            return ReadBook(path, () => {
                using (var file = new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
                using (var zip = OpenBook(file)) {
                    var book = Load(zip,"xl/workbook.xml");
                    var sheets = book.Root.Element(Ns+"sheets").Elements(Ns+"sheet").ToList();
                    var names = sheets.Select(s=>(string)s.Attribute("name")).ToList();
                    string target = SummaryTab.Resolve(preferredName,n=>names.Any(name=>string.Equals(name.Trim(),n,StringComparison.OrdinalIgnoreCase)));
                    var reserved = SummaryTab.Reserved(mainName);
                    if (reserved.Contains(target)) return null;
                    string source = SummaryTab.ExistingSource(target,SummaryTab.Tracked(book),names.Where(n=>!reserved.Contains(n.Trim())).ToList());
                    if (source == null) return null;
                    var entry = zip.GetEntry(WorksheetPart(zip,sheets.First(s=>(string)s.Attribute("name")==source)));
                    if (entry == null) throw new InvalidDataException("Не удалось прочитать сводную вкладку книги.");
                    using (var stream = entry.Open())
                    using (var reader = ReadXml(stream)) {
                        if (!reader.ReadToFollowing("row",Ns.NamespaceName) || (reader.GetAttribute("r") ?? "1") != "1") return null;
                        var row = (XElement)XNode.ReadFrom(reader);
                        var first = row.Element(Ns+"c");
                        if (first == null || ((string)first.Attribute("r") ?? "A1") != "A1") return null;
                        var strings = (string)first.Attribute("t") == "s" ? SharedStrings(zip) : new List<string>();
                        string title = RawValue(first,strings) as string;
                        return string.IsNullOrWhiteSpace(title) ? null : title.Trim();
                    }
                }
            });
        }
        // Values of the first width columns of every row of a sheet, as SourceRow reads them; null when there is no such sheet.
        public static RawSheet ReadSheet(string path, string sheetName, int width) {
            if (!string.Equals(System.IO.Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Поддерживаются файлы .xlsx: " + System.IO.Path.GetFileName(path));
            return ReadBook(path, () => ReadSheetData(path, sheetName, width));
        }
        static RawSheet ReadSheetData(string path, string sheetName, int width) {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = OpenBook(stream)) {
                List<string> strings; bool date1904;
                var data = SheetXml(zip, sheetName, out strings, out date1904);
                if (data == null) return null;
                var result = new RawSheet { Path = path, Date1904 = date1904 };
                foreach (var xmlRow in data.Descendants(Ns + "sheetData").Elements(Ns + "row")) {
                    int rn; if (!int.TryParse((string)xmlRow.Attribute("r"), out rn)) continue;
                    var values = new object[width];
                    foreach (var cell in xmlRow.Elements(Ns + "c")) {
                        int col = Column((string)cell.Attribute("r") ?? "");
                        if (col >= 1 && col <= width) values[col - 1] = RawValue(cell, strings);
                    }
                    result.Rows[rn] = values;
                    double height; string custom = (string)xmlRow.Attribute("customHeight"); if ((custom == "1" || custom == "true") && double.TryParse((string)xmlRow.Attribute("ht"), NumberStyles.Float, Inv, out height)) result.Heights[rn] = height;
                }
                foreach (var merge in data.Descendants(Ns + "mergeCell")) {
                    var m = Regex.Match((string)merge.Attribute("ref") ?? "", @"^([A-Z]+)(\d+):([A-Z]+)(\d+)$");
                    if (m.Success) result.Merges.Add(new[] { int.Parse(m.Groups[2].Value, Inv), Column(m.Groups[1].Value), int.Parse(m.Groups[4].Value, Inv), Column(m.Groups[3].Value) });
                }
                return result;
            }
        }
        public static SourceBook Read(string path, string sheetName) {
            if (!string.Equals(System.IO.Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Поддерживаются файлы .xlsx: " + System.IO.Path.GetFileName(path));
            return ReadBook(path, () => ReadData(path, sheetName));
        }
        static SourceBook ReadData(string path, string sheetName) {
            var result = new SourceBook { Path = path };
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = OpenBook(stream)) {
                List<string> strings; bool date1904;
                var data = SheetXml(zip, sheetName, out strings, out date1904);
                if (data == null) throw new InvalidDataException(System.IO.Path.GetFileName(path) + ": нет листа «" + sheetName + "».");
                var rows = data.Root.Element(Ns + "sheetData").Elements(Ns + "row");
                Func<XElement,int,object> valueAt = (row,col) => RawValue(row.Elements(Ns + "c")
                    .FirstOrDefault(cell => Column((string)cell.Attribute("r")) == col), strings);
                var header = rows.FirstOrDefault(row => (int)row.Attribute("r") <= 30 &&
                    Normal(valueAt(row,9)) == "ПРОВЕРИЛ" && Normal(valueAt(row,10)).Contains("ДАТА"));
                if (header == null || !Normal(valueAt(header,3)).Contains("ФАЙЛ") || !Normal(valueAt(header,8)).Contains("КОНТРОЛЬ"))
                    throw new InvalidDataException(System.IO.Path.GetFileName(path) + ": не совпадает структура основного листа замечаний.");
                result.HeaderRow = (int)header.Attribute("r");
                string volumeHeader = Normal(valueAt(header,13)).Replace(" ", "");
                result.Columns = new RegisterColumns { HasVolumeNumber = volumeHeader == "НОМЕРТОМА" || volumeHeader == "№ТОМА" };
                int notes = result.Columns.Physical(20), firstDate = notes + 7;
                if (Normal(valueAt(header,12)) != "КОРОБ" || !Normal(valueAt(header,notes-1)).Contains("ОПИСИ") || !Normal(valueAt(header,notes)).Contains("ПРИМЕЧАН"))
                    throw new InvalidDataException(System.IO.Path.GetFileName(path) + ": после «Короб» допускается «Номер тома», затем шесть отметок, ошибки в описи и примечание.");
                result.ResolvedColumn = header.Elements(Ns + "c").Where(c => Column((string)c.Attribute("r")) > notes && Rules.IsResolvedHeader(RawValue(c,strings)))
                    .Select(c => Column((string)c.Attribute("r"))).FirstOrDefault();
                bool knownFirstDate = Normal(valueAt(header,firstDate)) == "ПЕРВАЯ ДАТА ИЗ ИСТОЧНИКОВ";
                result.DataStart = result.HeaderRow + 1;
                foreach (var xmlRow in rows.Where(r => (int)r.Attribute("r") > result.HeaderRow)) {
                    int rn = (int)xmlRow.Attribute("r");
                    var row = new SourceRow { Row = rn, File = path, Columns = result.Columns, IsConsolidated = knownFirstDate };
                    foreach (var cell in xmlRow.Elements(Ns + "c")) {
                        int col = Column((string)cell.Attribute("r"));
                        if (col < 1 || col > notes && col != firstDate && col != result.ResolvedColumn) continue;
                        object value = RawValue(cell,strings);
                        if (col == result.ResolvedColumn) row.Resolved = date1904 && value is double && (double)value > 1000 ? (double)value + 1462 : value;
                        if (col == firstDate) row.FirstDateSource = date1904 && value is double ? (double)value + 1462 : value;
                        if (col > notes) continue;
                        if (result.Columns.HasVolumeNumber && col == 13) { row.VolumeNumber = Text(value); continue; }
                        if (date1904 && (col == 6 || col == 10) && value is double) value = (double)value + 1462;
                        row.Values[result.Columns.HasVolumeNumber && col > 13 ? col-2 : col-1] = value;
                    }
                    if (rn == result.HeaderRow + 1 && Text(row.Values[0]) == "1" && Text(row.Values[2]) == "3" && Text(row.Values[8]) == "9") {
                        result.DataStart++;
                        continue;
                    }
                    if (Enumerable.Range(0,9).All(i => Text(row.Values[i]) == (i+1).ToString(Inv))) { result.NumberRows.Add(rn); continue; }
                    if (Text(row.Values[2]) != "") result.Rows.Add(row);
                    else if (row.Values.Skip(8).Any(v => Text(v) != "")) result.Orphans.Add(row);
                }
                if (result.Rows.Count == 0) throw new InvalidDataException(System.IO.Path.GetFileName(path) + ": нет документов на основном листе.");
            }
            return result;
        }
        static XAttribute NullAttribute(this XElement element, string name) { return element == null ? null : element.Attribute(name); }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Text.RegularExpressions;
using System.Security.Cryptography;

namespace ReviewMerge {
    public sealed class Conflict {
        public string Document { get; set; }
        public string Field { get; set; }
        public string Details { get; set; }
        public string Decision { get; set; }
    }
    public sealed class Problem {
        public string File, Document, Detail;
        public int Row;
    }
    public sealed class MergedRow {
        public object[] Values;
        public string VolumeNumber;
        // «Замечания устранены»: the last filled value in file order, so a later file updates the consolidated book.
        public object Resolved;
        public SourceRow TargetRow;
        public readonly List<SourceRow> Reviews = new List<SourceRow>();
        public readonly List<SourceRow> TargetDuplicates = new List<SourceRow>();
    }
    // Rows of one box (or of one volume without a box) where only a part is marked as checked.
    public sealed class IncompleteBox {
        public string Box, Volume, Reviewer;
        public double Date;
        public int Checked, Total;
        public readonly List<string> Missing = new List<string>();
        internal readonly Dictionary<MergedRow, MergedRow> Rows = new Dictionary<MergedRow, MergedRow>();
        public override string ToString() {
            return (Box != "" ? "Короб " + Box : "Том без номера короба " + Volume) + ": отмечено " + Checked + " из " + Total + " строк; не отмечены: " + string.Join(", ", Missing.Take(3)) + (Missing.Count > 3 ? " и ещё " + (Missing.Count - 3) : "") +
                " (" + Reviewer + ", " + DateTime.FromOADate(Date).ToString("dd.MM.yyyy", CultureInfo.InvariantCulture) + ")";
        }
    }
    public sealed class BoxReviewer {
        public readonly string Name;
        public readonly int Files;
        internal readonly double FirstDate;

        internal BoxReviewer(string name,int files,double firstDate) {
            Name=name;Files=files;FirstDate=firstDate;
        }
    }
    public sealed class BoxAssignmentConflict {
        public readonly string Box;
        public readonly IList<BoxReviewer> Reviewers;
        public BoxReviewer Recommended {get{return Reviewers[0].Files>Reviewers[1].Files?Reviewers[0]:null;}}

        internal BoxAssignmentConflict(string box,List<BoxReviewer> reviewers) {
            Box=box;Reviewers=reviewers.AsReadOnly();
        }
    }
    public sealed class MergeOptions {
        public bool CurrentDateForNewReviews, MatchSurnames, UpdateExistingReviews;
        public DateTime? NewReviewDate;
        public bool CountAllVolumes, CountBrochuresAsVolumes;
        public string BrochureSuffixes;
        public bool CarryForwardRemarks, CarryForwardReviews;
        public bool ReviewTotalsBeforeReportDay;
        public DateTime? CarryForwardBefore;
        public DateTime? ReportReviewersSince;
        public bool LightweightSummary=true;
        public string SummarySheetName=SummaryTab.Archive;
        public string SummaryTitle;
        // Working documentation: the RD check sheet («Проверка комплектов») instead of the PD register.
        public bool Rd;
        // «Примечание» (comments) counts as a remark: by default yes for PD, no for RD.
        public bool? NotesAsRemarks;
        public bool NotesCount { get { return NotesAsRemarks ?? !Rd; } }
        // RD: the stage list file whose sheet «База» replaces the data of «Ведомость» before the build; null keeps «Ведомость» as it is.
        public string RdBase;
        public bool KeepLegacyColumns;
        public bool KeepLegacyReport;
        // PDF made after the build: paper, separate files or one file, names.
        public PdfSettings Pdf=new PdfSettings();
        // «Пересчитать статистику»: the reports from the consolidated book alone; every build recalculates all days anyway.
        public bool RecalculateHistory;
        // The volumes with remarks above «СВОД» are plain text; true frames each of them.
        public bool RemarksWithBorders;
        // A reviewer name from the files and a known person with the same surname; true treats them as one person.
        public Func<string, string, bool> SamePerson;
        // A saved answer for such a pair, if any: initials that agree merge people without a question unless the operator said "no" before.
        public Func<string, string, bool?> SavedSamePerson;
        // A mark other than 1 or 0 in M:R ("да", "+", "х") and the number of cells with it; true turns it into 1.
        public Func<string, int, bool> ConvertMark;
        // Receives the partly checked boxes and returns those whose remaining rows are filled without remarks.
        public Func<IList<IncompleteBox>, IList<IncompleteBox>> FillIncomplete;
        // Return the reviewer of a shared box, or null to cancel. Batch mode takes the first ranked candidate.
        public Func<BoxAssignmentConflict, string> ChooseBoxReviewer;
    }
    public sealed class MergeResult {
        public int Files, Documents, Reviewed, WithIssues, Boxes, DatesAssignedToday, FilledRows;
        // Working documentation: Documents are sets, Boxes are elements checked by the report date, Elements all elements on the check sheet.
        public bool Rd;
        public int Elements;
        // RD: checks of the Technical expert dated by the letter of ТЭ.
        public int ExpertDates;
        public string Output;
        // The two-page PDF of «СВОД» and «Итоги работы» next to the workbook, or why it was not made.
        public string Pdf, PdfError;
        public readonly List<string> Pdfs = new List<string>();
        // The volume of every row (Rules.VolumeKeys) and the volume numbers that join files of different names.
        public List<string> VolumeKeys;
        public readonly List<string> VolumeMerges = new List<string>();
        public readonly List<Conflict> Conflicts = new List<Conflict>();
        public readonly List<Problem> Problems = new List<Problem>();
        public readonly List<SourceRow> History = new List<SourceRow>();
        public readonly List<MergedRow> Rows = new List<MergedRow>();
        public readonly List<DateTime> Dates = new List<DateTime>();
        public readonly List<IncompleteBox> IncompleteBoxes = new List<IncompleteBox>();
        public readonly List<IncompleteBox> FilledBoxes = new List<IncompleteBox>();
        public readonly List<string> PeopleMerges = new List<string>();
        public readonly List<string> ConvertedMarks = new List<string>();
        public readonly List<string> BoxAssignments = new List<string>();
        public int StartRow, HeaderRow;
        public RegisterColumns Columns;
        // Rows of column numbers among the data of the consolidated book; a date written into one by an earlier build is put back.
        public List<int> NumberRows = new List<int>();
    }
    public static class MergeEngine {
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        static readonly string[] Fields = { "Проверил", "Дата проверки", "Вид документации", "Короб", "Название тома", "Шифр тома", "Количество страниц", "Подписи и печати на титуле", "Контрольная сумма", "Подписи в ИУЛ", "Ошибки в описи", "Примечание" };
        static void Check(CancellationToken token) { token.ThrowIfCancellationRequested(); }
        static string Txt(object v) { return XlsxReader.Text(v); }
        static void AddProblem(MergeResult r, SourceRow row, string detail) {
            r.Problems.Add(new Problem { File = row.File, Row = row.Row, Document = Txt(row.Values[2]), Detail = detail });
        }
        const string NoDate = "Указан проверяющий, но отсутствует дата проверки.";
        // The row whose check date the merged record has: a file with that date, otherwise the consolidated book.
        static SourceRow DateSource(MergedRow row, double date) {
            return row.Reviews.LastOrDefault(r => XlsxReader.DateSerial(r.Values[9]) == date) ?? row.TargetRow ?? row.Reviews.LastOrDefault();
        }
        static void AddDateProblem(MergeResult r, MergedRow row, double date, string detail) {
            var source = DateSource(row, date); string text = "Дата проверки " + DateTime.FromOADate(date).ToString("dd.MM.yyyy", Inv) + " " + detail;
            r.Problems.Add(new Problem { File = source == null ? "" : source.File, Row = source == null ? 0 : source.Row, Document = Txt(row.Values[2]), Detail = text });
        }
        static bool HasReview(SourceRow r) { return r.Values.Skip(8).Any(v => Txt(v) != "") || Txt(r.VolumeNumber) != ""; }
        static object Flag(object value) {
            string s = Txt(value);
            if (s == "") return null;
            double n;
            if (double.TryParse(s.Replace(',', '.'), NumberStyles.Float, Inv, out n) && (n == 0 || n == 1)) return n;
            return s;
        }
        static string Pretty(int col, object value) {
            double? d = col == 9 ? XlsxReader.DateSerial(value) : null;
            return d.HasValue ? DateTime.FromOADate(d.Value).ToString("dd.MM.yyyy", Inv) : (Txt(value) == "" ? "(пусто)" : Txt(value));
        }
        static string SourceDescription(SourceRow r, int col) {
            return Path.GetFileName(r.File) + ", строка " + r.Row + ", " + (Txt(r.Values[8]) == "" ? "без проверяющего" : Txt(r.Values[8])) + ": " + Pretty(col, r.Values[col]);
        }
        static SourceRow Latest(IEnumerable<SourceRow> rows) {
            return rows.Select((r, i) => new { Row = r, Order = i, Date = XlsxReader.DateSerial(r.Values[9]) ?? -1 })
                .OrderBy(x => x.Date).ThenBy(x => x.Order).Select(x => x.Row).LastOrDefault();
        }
        static readonly Regex Attribution = new Regex(@"^\[[^\]\n]+, (?:\d{2}\.\d{2}\.\d{4}|\(пусто\))\] ");
        static IEnumerable<string> SourceTexts(SourceRow r, int col) {
            string value = Txt(r.Values[col]).Replace("\r\n", "\n");
            if (value == "") yield break;
            if (!r.IsConsolidated || !Attribution.IsMatch(value)) { yield return value; yield break; }
            // Attribution added by an older version of the program is removed from recognised consolidated books only.
            foreach (string part in Regex.Split(value, @"\n\n(?=\[[^\]\n]+, (?:\d{2}\.\d{2}\.\d{4}|\(пусто\))\] )"))
                yield return Attribution.IsMatch(part) ? Regex.Replace(part, @"^\[[^\]\n]+\] ", "") : part;
        }
        static List<string> Paragraphs(string text) {
            return Regex.Split(text, @"\n[ \t]*\n\s*").Select(p => p.Trim('\n')).Where(p => p.Trim() != "").ToList();
        }
        // The lines of inner form a contiguous run of lines in outer, e.g. a list before a new item was appended.
        static bool Covers(string outer, string inner) { return ("\n" + outer + "\n").Contains("\n" + inner + "\n"); }
        static bool NoteContained(object value, object target) {
            var known = Paragraphs(Txt(target).Replace("\r\n", "\n"));
            return Paragraphs(Txt(value).Replace("\r\n", "\n")).All(p => known.Any(n => Covers(n, p)));
        }
        static string JoinNotes(IEnumerable<SourceRow> rows, int col) { return JoinTexts(rows.SelectMany(r => SourceTexts(r, col))); }
        // Different texts of one field, joined by paragraph: repeated text is kept once, a text that extends another replaces it.
        internal static string JoinTexts(IEnumerable<string> sources) {
            var texts = sources.Where(t => t != null && t.Trim() != "").ToList();
            if (texts.Count == 0) return null;
            if (texts.Distinct(StringComparer.Ordinal).Count() == 1) return texts[0];
            // Union by paragraph: a text that extends an earlier one replaces it instead of repeating it.
            var notes = new List<string>();
            foreach (string p in texts.SelectMany(Paragraphs)) {
                if (notes.Any(n => Covers(n, p))) continue;
                int at = notes.FindIndex(n => Covers(p, n));
                notes.RemoveAll(n => Covers(p, n));
                notes.Insert(at < 0 ? notes.Count : at, p);
            }
            // Only source text belongs in a remark: no reviewer names or dates are added.
            return string.Join("\n\n", notes);
        }
        static bool Contained(int col, object value, object target) {
            if (Txt(value) == "") return true;
            if (col == 9) return Pretty(9, value) == Pretty(9, target);
            if (col >= 12 && col < 18) { object f = Flag(value); return f is double && (double)f == 0 || XlsxReader.Normal(f) == XlsxReader.Normal(Flag(target)); }
            if (col >= 18) return NoteContained(value, target);
            return XlsxReader.Normal(value) == XlsxReader.Normal(target);
        }
        static bool Checked(MergedRow r) { return Txt(r.Values[8]) != "" && XlsxReader.DateSerial(r.Values[9]).HasValue; }
        static MergedRow LatestChecked(IEnumerable<MergedRow> rows) { return rows.Where(Checked).OrderByDescending(r => XlsxReader.DateSerial(r.Values[9]).Value).FirstOrDefault(); }
        // A box is normally checked as a whole: rows of a box (by their own box number or by the volume they belong to, such as ИУЛ rows) that stay unmarked while others are marked.
        static List<IncompleteBox> FindIncompleteBoxes(MergeResult result) {
            var volumeOf = new Dictionary<MergedRow,List<MergedRow>>();
            var groups = new Dictionary<string,List<MergedRow>>(StringComparer.Ordinal);
            var order = new List<string>();
            foreach (var volume in Enumerable.Range(0,result.Rows.Count).GroupBy(i => result.VolumeKeys[i],StringComparer.Ordinal)) {
                var members = volume.Select(i => result.Rows[i]).ToList();
                bool hasVolume = members.Any(r => !Rules.IsUl(r.Values[2],r.Values[3]));
                var boxes = members.SelectMany(r => Rules.BoxKeys(r)).Distinct(StringComparer.Ordinal).ToList();
                foreach (var r in members) {
                    volumeOf[r] = members;
                    var keys = (hasVolume ? boxes : Rules.BoxKeys(r)).Select(b => Rules.BoxList(new[]{b})).ToList();
                    if (keys.Count == 0 && hasVolume) keys.Add("\u001f" + volume.Key);
                    foreach (string key in keys) {
                        List<MergedRow> list; if (!groups.TryGetValue(key, out list)) { groups[key] = list = new List<MergedRow>(); order.Add(key); }
                        list.Add(r);
                    }
                }
            }
            var result2 = new List<IncompleteBox>();
            foreach (string key in order) {
                var rows = groups[key]; var source = LatestChecked(rows);
                if (source == null || rows.All(Checked)) continue;
                var main = rows.FirstOrDefault(r => !Rules.IsUl(r.Values[2], r.Values[3])) ?? rows[0];
                var box = new IncompleteBox { Box = key[0] == '\u001f' ? "" : Rules.BoxListDisplay(key), Volume = Txt(main.Values[2]), Reviewer = Txt(source.Values[8]), Date = XlsxReader.DateSerial(source.Values[9]).Value, Checked = rows.Count(Checked), Total = rows.Count };
                // A missing part takes the reviewer and date of its own volume when that volume has a checked part, otherwise of the box.
                foreach (var r in rows.Where(r => !Checked(r))) { box.Rows[r] = LatestChecked(volumeOf[r]) ?? source; box.Missing.Add(Txt(r.Values[2])); }
                result2.Add(box);
            }
            return result2;
        }
        // Marks the remaining rows as checked without remarks: reviewer, date, kind and box of the checked part.
        static void Fill(MergeResult result, IncompleteBox box) {
            foreach (var pair in box.Rows) {
                MergedRow r = pair.Key, source = pair.Value; if (Checked(r)) continue;
                double date = XlsxReader.DateSerial(source.Values[9]).Value;
                if (Txt(r.Values[8]) == "") r.Values[8] = source.Values[8];
                if (Txt(r.Values[9]) == "") r.Values[9] = date;
                if (Txt(r.Values[10]) == "") r.Values[10] = source.Values[10];
                if (Txt(r.Values[11]) == "") r.Values[11] = source.Values[11];
                result.FilledRows++;
            }
        }
        public static MergeResult Collect(IList<string> files, string sheetName, DateTime asOf, Action<int,string> progress, CancellationToken token, MergeOptions options=null, bool existingTarget=false, DateTime? importDate=null) {
            if (files.Count == 0) throw new InvalidOperationException("Добавьте хотя бы один файл .xlsx.");
            options = options ?? new MergeOptions();
            // «Пересчитать статистику» changes no register data: no current date, no converted marks, no filled boxes.
            bool recalculate = options.RecalculateHistory;
            bool currentDateForNewReviews = options.CurrentDateForNewReviews && !recalculate;
            bool updateExisting = options.UpdateExistingReviews && existingTarget && !recalculate;
            var result = new MergeResult { Files = files.Count };
            var byKey = new Dictionary<string, MergedRow>(StringComparer.Ordinal);
            var books = new List<SourceBook>();
            for (int i = 0; i < files.Count; i++) {
                Check(token);
                progress(20 * i / files.Count, "Чтение " + Path.GetFileName(files[i]));
                books.Add(XlsxReader.Read(files[i], sheetName));
            }
            // Resolve missing CRCs against every source before merging. Two distinct CRCs remain ambiguous.
            var missingCrc = books.SelectMany(b => b.Rows).Where(r => Txt(r.Values[7]) == "")
                .Select(XlsxReader.LooseKey).Distinct(StringComparer.Ordinal)
                .ToDictionary(key => key, key => new HashSet<string>(StringComparer.Ordinal), StringComparer.Ordinal);
            if (missingCrc.Count > 0) {
                foreach (var row in books.SelectMany(b => b.Rows).Where(r => Txt(r.Values[7]) != "")) {
                    Check(token);
                    HashSet<string> candidates;
                    if (missingCrc.TryGetValue(XlsxReader.LooseKey(row), out candidates)) candidates.Add(XlsxReader.Key(row));
                }
            }
            var marks = new List<KeyValuePair<SourceRow, int>>();
            for (int fi = 0; fi < files.Count; fi++) {
                Check(token);
                SourceBook source = books[fi];
                books[fi] = null;
                if (fi == 0) { result.StartRow = source.DataStart; result.HeaderRow = source.HeaderRow; result.Columns = new RegisterColumns {HasVolumeNumber = !options.KeepLegacyColumns || source.Columns.HasVolumeNumber}; result.NumberRows = source.NumberRows; }
                foreach (int numbers in source.NumberRows)
                    result.Problems.Add(new Problem { File = files[fi], Row = numbers, Document = "", Detail = "Строка с номерами столбцов (1, 2, 3 …) стоит среди данных — вероятно, её переместила сортировка в Excel. Она не считается документом и не входит в статистику; верните её под шапку." });
                foreach (var orphan in source.Orphans) {
                    result.History.Add(orphan);
                    AddProblem(result, orphan, "Есть данные проверки, но нет названия документа. В сводном документе такая строка сохраняется на месте; строка из другого источника не переносится без идентификации документа. В статистику документов не включена.");
                }
                var seenInFile = new HashSet<string>();
                foreach (var row in source.Rows) {
                    Check(token);
                    string key = XlsxReader.Key(row), crcNote = null;
                    if (Txt(row.Values[7]) == "") {
                        var candidates = missingCrc[key];
                        if (candidates.Count == 1) {
                            key = candidates.Single();
                            crcNote = "Не указана контрольная сумма: документ найден по имени, формату, дате и времени выгрузки (CRC32 " + key.Split('\u001f')[2] + ").";
                        } else if (candidates.Count > 1) {
                            crcNote = "Не указана контрольная сумма, а по имени, формату, дате и времени выгрузки подходят несколько документов: запись добавлена отдельным документом.";
                        } else {
                            crcNote = "Не указана контрольная сумма: идентификация выполнена по остальным реквизитам.";
                        }
                    }
                    if (!seenInFile.Add(key)) AddProblem(result, row, fi == 0 ? "Повтор записи в сводном документе с одинаковыми именем, форматом, CRC32 и временем выгрузки. Объединён с первой записью; обе строки получают одинаковые данные проверки." : "Повтор записи с одинаковыми именем, форматом, CRC32 и временем выгрузки. Объединён с первой записью.");
                    if (crcNote != null && HasReview(row)) AddProblem(result, row, crcNote);
                    MergedRow merged;
                    if (!byKey.TryGetValue(key, out merged)) {
                        merged = new MergedRow { Values = (object[])row.Values.Clone(), VolumeNumber = row.VolumeNumber, TargetRow = fi == 0 ? row : null };
                        byKey.Add(key, merged); result.Rows.Add(merged);
                    } else if (fi == 0 && merged.TargetRow != null) merged.TargetDuplicates.Add(row);
                    if (merged.TargetRow == null && Txt(merged.Values[7]) == "" && Txt(row.Values[7]) != "") merged.Values[7] = row.Values[7];
                    if (Txt(row.Resolved) != "") merged.Resolved = row.Resolved;
                    if (!HasReview(row)) continue;
                    result.History.Add(row); merged.Reviews.Add(row);
                    bool suppliedDate=currentDateForNewReviews&&Txt(row.Values[8])!=""&&(!existingTarget||merged.TargetRow==null||Txt(merged.TargetRow.Values[8])=="");
                    if (!suppliedDate&&Txt(row.Values[9]) != "" && !XlsxReader.DateSerial(row.Values[9]).HasValue)
                        AddProblem(result, row, "Дата проверки в источнике не распознана.");
                    if (!suppliedDate&&Txt(row.Values[8]) != "" && Txt(row.Values[9]) == "")
                        AddProblem(result, row, NoDate);
                    for (int col = 12; col < 18; col++) {
                        if (Flag(row.Values[col]) is string) marks.Add(new KeyValuePair<SourceRow, int>(row, col));
                    }
                    if (Txt(row.Values[10]) != "" && Rules.DocumentationKind(row.Values[10]) == "")
                        AddProblem(result, row, "Неизвестный вид документации: «" + Txt(row.Values[10]) + "». Допустимы ПД, ИИ и ДПТ.");
                    bool validBox; Rules.ParseBoxes(row.Values[11], out validBox);
                    if (!validBox) AddProblem(result, row, "Номер короба не распознан: «" + Txt(row.Values[11]) + "». Укажите номер, например 1, 1А или 1.1. Несколько коробов — через запятую или «и», диапазон целых номеров — через дефис (45-48).");
                }
                progress(20 + 20 * (fi + 1) / files.Count, "Прочитано: " + source.Rows.Count + " документов, " + source.Orphans.Count + " строк без документа");
            }
            // Marks such as "да", "+" or "х" become 1 only when the operator agrees; otherwise they stay as written and are reported.
            foreach (var g in marks.GroupBy(m => XlsxReader.Normal(m.Key.Values[m.Value]))) {
                var cells = g.ToList(); string shown = Txt(cells[0].Key.Values[cells[0].Value]);
                bool toOne = !recalculate && options.ConvertMark != null && options.ConvertMark(shown, cells.Count);
                foreach (var m in cells) {
                    if (!toOne) { AddProblem(result, m.Key, "Недопустимая отметка в " + m.Key.Columns.Letter(m.Value + 1) + ": «" + Txt(m.Key.Values[m.Value]) + "». Допустимы 1, 0 или пусто."); continue; }
                    if (m.Key.Written == null) m.Key.Written = (object[])m.Key.Values.Clone();
                    m.Key.Values[m.Value] = 1.0;
                }
                if (toOne) result.ConvertedMarks.Add("«" + shown + "» → 1 (ячеек: " + cells.Count + ")");
            }
            foreach (var merged in result.Rows) {
                Check(token);
                var reviews = merged.Reviews;
                if (reviews.Count == 0) { for (int k=8;k<20;k++) merged.Values[k]=null; continue; }
                var kept = existingTarget ? merged.TargetRow : null;
                var updates = updateExisting && kept != null ? reviews.Where(r => !string.Equals(r.File, kept.File, StringComparison.OrdinalIgnoreCase)) : Enumerable.Empty<SourceRow>();
                var numbered = reviews.Where(r => Txt(r.VolumeNumber) != "").ToList();
                var updatedNumber = Latest(updates.Where(r => Txt(r.VolumeNumber) != ""));
                merged.VolumeNumber = updatedNumber != null ? updatedNumber.VolumeNumber : kept != null && Txt(kept.VolumeNumber) != "" ? kept.VolumeNumber : numbered.Count == 0 ? null : Latest(numbered).VolumeNumber;
                if (!result.Columns.HasVolumeNumber && Txt(merged.VolumeNumber) != "")
                    throw new InvalidDataException("В источнике заполнен «Номер тома», а в сводном документе этого столбца нет. Добавьте «Номер тома» сразу после «Короб»: данные не записаны и не потеряны.");
                bool numberDecided = kept != null && Txt(kept.VolumeNumber) != "" && (updatedNumber != null ? XlsxReader.Normal(updatedNumber.VolumeNumber) == XlsxReader.Normal(kept.VolumeNumber) : numbered.Any(r => r != kept && XlsxReader.Normal(r.VolumeNumber) == XlsxReader.Normal(kept.VolumeNumber)));
                if (!numberDecided && numbered.Select(r => r.VolumeNumber).Distinct(StringComparer.Ordinal).Count() > 1)
                    result.Conflicts.Add(new Conflict { Document = Txt(merged.Values[2]), Field = "M — Номер тома", Details = string.Join("\n",numbered.Select(r => Path.GetFileName(r.File) + ", строка " + r.Row + ": " + r.VolumeNumber)), Decision = updatedNumber != null ? "Номер тома обновлён из последнего датированного источника с номером." : "Заполненный номер сводного документа сохранён; иначе выбран номер последнего датированного источника. Требуется сверка." });
                var named = reviews.Where(r => Txt(r.Values[8]) != "").ToList();
                SourceRow winner = Latest(named.Count > 0 ? named : reviews);
                merged.Values[8] = Txt(winner.Values[8]) == "" ? null : Txt(winner.Values[8]);
                double? date = XlsxReader.DateSerial(winner.Values[9]);
                merged.Values[9] = date.HasValue ? (object)date.Value : winner.Values[9];
                var updatedFields = new HashSet<int>();
                for (int col = 10; col <= 11; col++) {
                    Func<SourceRow,bool> supplied = r => (col == 10 ? Rules.DocumentationKind(r.Values[col]) : Txt(r.Values[col])) != "";
                    var correction = Latest(updates.Where(supplied));
                    var chosen = correction ?? reviews.FirstOrDefault(supplied);
                    if (correction != null) updatedFields.Add(col);
                    object value = chosen == null ? null : chosen.Values[col];
                    if (col == 10) {
                        string kind = Rules.DocumentationKind(value);
                        if (kind == "" && reviews.Any(r => Txt(r.Values[10]) != "")) kind = Rules.BoxKind(null, merged.Values[2]);
                        value = kind == "" ? null : kind;
                    }
                    int number;
                    if (col == 11 && int.TryParse(Txt(value), NumberStyles.None, Inv, out number) && number > 0) value = (double)number;
                    merged.Values[col] = value;
                }
                for (int col = 12; col < 18; col++) {
                    var flags = reviews.Select(r => Flag(r.Values[col])).ToList();
                    merged.Values[col] = flags.Any(v => v is double && (double)v == 1) ? (object)1.0 : flags.FirstOrDefault(v => v != null);
                }
                // Fields already filled in the consolidated book stay as they are.
                if (kept != null && Txt(kept.Values[8]) != "") {
                    merged.Values[8] = Txt(kept.Values[8]);
                    double? keptDate = XlsxReader.DateSerial(kept.Values[9]);
                    if (Txt(kept.Values[9]) != "") merged.Values[9] = keptDate.HasValue ? (object)keptDate.Value : kept.Values[9];
                    else {
                        // An empty date takes the latest check of the same person: the same spelling, otherwise the same surname with agreeing initials.
                        string keptName = Txt(kept.Values[8]);
                        var same = Latest(named.Where(r => r != kept && XlsxReader.DateSerial(r.Values[9]).HasValue && Rules.NameKey(Txt(r.Values[8])) == Rules.NameKey(keptName)));
                        if (same == null) same = Latest(named.Where(r => r != kept && XlsxReader.DateSerial(r.Values[9]).HasValue && Rules.SamePersonSpelling(keptName, Txt(r.Values[8]))));
                        double? sameDate = same == null ? null : XlsxReader.DateSerial(same.Values[9]);
                        merged.Values[9] = same == null ? null : sameDate.HasValue ? (object)sameDate.Value : same.Values[9];
                        if (sameDate.HasValue) result.Problems.RemoveAll(p => p.File == kept.File && p.Row == kept.Row && p.Detail == NoDate);
                    }
                }
                var updatedReview = Latest(updates.Where(r => Txt(r.Values[8]) != "" || XlsxReader.DateSerial(r.Values[9]).HasValue));
                if (updatedReview != null) {
                    if (Txt(updatedReview.Values[8]) != "") { merged.Values[8] = Txt(updatedReview.Values[8]); updatedFields.Add(8); }
                    double? updatedDate = XlsxReader.DateSerial(updatedReview.Values[9]);
                    if (updatedDate.HasValue) { merged.Values[9] = updatedDate.Value; updatedFields.Add(9); }
                }
                merged.Values[18] = JoinNotes(reviews,18); merged.Values[19] = JoinNotes(reviews,19);
                if (Txt(merged.Values[18]).Length > 32767 || Txt(merged.Values[19]).Length > 32767)
                    throw new InvalidDataException("Объединённый текст замечаний превышает предел ячейки Excel (32767 символов): " + Txt(merged.Values[2]) + ". Источники сохранены; сократите тексты перед повторной сборкой.");
                if (currentDateForNewReviews && Txt(merged.Values[8]) != "" && (kept == null || Txt(kept.Values[8]) == "")) {
                    merged.Values[9] = (importDate ?? options.NewReviewDate ?? DateTime.Today).Date.ToOADate();
                    updatedFields.Remove(9);
                    result.DatesAssignedToday++;
                }
                // A difference already taken into the consolidated book is not reported again on the next build.
                var target = existingTarget ? merged.TargetRow : null;
                for (int col = 8; col < 20; col++) {
                    if (col == 9 && currentDateForNewReviews && !updatedFields.Contains(9)) continue;
                    var active = reviews.Where(r => Txt(r.Values[8]) != "" || Txt(r.Values[col]) != "").ToList();
                    var distinct = active.Select(r => col == 9 ? Pretty(col,r.Values[col]) : XlsxReader.Normal(col >=12 && col<18 ? Flag(r.Values[col]) : r.Values[col])).Distinct().ToList();
                    if (distinct.Count < 2) continue;
                    if (target != null && active.Contains(target) && active.Where(r => r != target).All(r => Contained(col, r.Values[col], target.Values[col]))) continue;
                    // The kept I:L value of the consolidated book is the value of one of the files: the difference was decided by an earlier build.
                    if (!updatedFields.Contains(col) && target != null && col <= 11 && active.Contains(target) && Txt(target.Values[col <= 9 ? 8 : col]) != "" && active.Any(r => r != target && (col <= 9 ? Rules.NameKey(Txt(r.Values[8])) == Rules.NameKey(Txt(target.Values[8])) && Pretty(9, r.Values[9]) == Pretty(9, target.Values[9]) : XlsxReader.Normal(r.Values[col]) == XlsxReader.Normal(target.Values[col])))) continue;
                    string decision = updatedFields.Contains(col) ? "Заполненное значение взято из последнего датированного источника." :
                        col <= 11 && target != null && Txt(target.Values[col <= 9 ? 8 : col]) != "" ? "Значение сводного документа сохранено: из присланных файлов обновляются только отметки и замечания ("+result.Columns.Letter(13)+":"+result.Columns.Letter(20)+")." :
                        col == 8 || col == 9 ? "Проверяющий и дата из последней датированной проверки; при равной дате — последний файл в списке." :
                        col == 10 || col == 11 ? "Первое непустое значение в порядке файлов; требуется сверка реквизитов." :
                        col < 18 ? "Все отметки 1 сохранены; различия показаны в окне конфликтов." : "Все разные исходные тексты объединены без добавления фамилий и дат.";
                    result.Conflicts.Add(new Conflict { Document = Txt(merged.Values[2]), Field = result.Columns.Letter(col+1) + " — " + Fields[col-8],
                        Details = string.Join("\n",active.Select(r => SourceDescription(r,col))), Decision = decision });
                }
            }
            result.VolumeKeys = Rules.VolumeKeys(result.Rows, result.VolumeMerges, options.CountBrochuresAsVolumes, options.BrochureSuffixes);
            // A row with a box but without «Вид документации» takes the only kind of its volume, so the box is not split into a «Не указан» box.
            foreach (var group in Enumerable.Range(0, result.Rows.Count).GroupBy(i => result.VolumeKeys[i], StringComparer.Ordinal)) {
                var rows = group.Select(i => result.Rows[i]).ToList();
                var kinds = rows.Select(r => Rules.BoxKind(r.Values[10], r.Values[2])).Where(k => k != "").Distinct().ToList();
                if (kinds.Count != 1) continue;
                foreach (var row in rows.Where(r => Txt(r.Values[10]) == "" && Txt(r.Values[11]) != "")) {
                    if (recalculate && !row.Reviews.Any(r => Txt(r.Values[10]) != "")) continue;
                    row.Values[10] = kinds[0]; var source = row.TargetRow ?? row.Reviews.FirstOrDefault();
                    if (source != null) AddProblem(result, source, "Не указан вид документации: взят вид тома «" + kinds[0] + "».");
                }
            }
            var incomplete = FindIncompleteBoxes(result);
            var selected = incomplete.Count > 0 && options.FillIncomplete != null && !recalculate ? options.FillIncomplete(incomplete) : null;
            foreach (var box in incomplete) {
                if (selected != null && selected.Contains(box)) { Fill(result, box); result.FilledBoxes.Add(box); }
                else result.IncompleteBoxes.Add(box);
            }
            result.Documents = result.Rows.Count;
            DateTime min = asOf.Date; MergedRow earliest = null;
            foreach (var row in result.Rows) {
                if (Txt(row.Values[8]) != "") {
                    double? d = XlsxReader.DateSerial(row.Values[9]), upload = XlsxReader.DateSerial(row.Values[5]);
                    if (d.HasValue && d.Value <= asOf.Date.ToOADate()) result.Reviewed++;
                    if (d.HasValue && DateTime.FromOADate(d.Value) < min) { min = DateTime.FromOADate(d.Value); earliest = row; }
                    if (d.HasValue && upload.HasValue && d.Value < upload.Value) AddDateProblem(result, row, d.Value, "раньше даты выгрузки файла " + DateTime.FromOADate(upload.Value).ToString("dd.MM.yyyy", Inv) + ": проверьте столбец J.");
                    if (d.HasValue && d.Value > asOf.Date.ToOADate()) AddDateProblem(result, row, d.Value, "позже даты отчёта " + asOf.ToString("dd.MM.yyyy", Inv) + ": том не входит в этот отчёт; проверьте столбец J.");
                }
                if (row.Values.Skip(12).Take(6).Any(Rules.IsRemarkMark) || Txt(row.Values[18]) != "" || options.NotesCount && Txt(row.Values[19]) != "") result.WithIssues++;
            }
            if ((asOf.Date-min.Date).TotalDays > 730) {
                var source = DateSource(earliest, min.ToOADate());
                throw new InvalidDataException("Период проверки больше двух лет: самая ранняя дата проверки " + min.ToString("dd.MM.yyyy", Inv) + " — «" + Txt(earliest.Values[2]) + "»" +
                    (source != null ? " (" + Path.GetFileName(source.File) + ", строка " + source.Row + ")" : "") + ". Проверьте даты в столбце J.");
            }
            for (var d=min.Date;d<=asOf.Date;d=d.AddDays(1)) result.Dates.Add(d);
            return result;
        }
        public static string ExcelColumn(int column) {
            string result=""; while(column>0) { column--; result=(char)('A'+column%26)+result; column/=26; } return result;
        }
        internal static string Digest(string path) {
            using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))using(var hash=SHA256.Create())
                return Convert.ToBase64String(hash.ComputeHash(stream));
        }
        public static MergeResult Run(IList<string> files,string output,string mainName,DateTime asOf,Action<int,string> progress,CancellationToken token,MergeOptions options=null) {
            options=options??new MergeOptions();
            if(options.Rd)return RdEngine.Run(files,output,mainName,asOf,progress,token,options);
            output=Path.GetFullPath(output);
            if(Path.GetExtension(output).ToLowerInvariant()!=".xlsx") throw new InvalidOperationException("Результат необходимо сохранить с расширением .xlsx.");
            bool exists=File.Exists(output);string before=null;
            if(exists) {
                try {using(var check=new FileStream(output,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){} before=Digest(output);}
                catch(IOException) {throw new IOException("Закройте сводный документ в Excel и повторите сборку: файл занят другой программой.");}
            }
            // «Пересчитать статистику» uses the consolidated book alone; reviewer files given with it are not loaded.
            if(options.RecalculateHistory) {
                if(!exists)throw new InvalidOperationException("Пересчёт статистики выполняется по существующему сводному документу: "+Path.GetFileName(output)+" не найден.");
                var ignored=files.Select(Path.GetFullPath).Where(f=>!string.Equals(f,output,StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                if(ignored.Count>0)progress(1,"Пересчёт статистики по сводному документу: файлы проверяющих не загружаются ("+ignored.Count+"): "+string.Join(", ",ignored.Select(Path.GetFileName))+".");
                files=new List<string>();
            }
            var sources=new List<string>();if(exists)sources.Add(output);
            foreach(string f in files.Select(Path.GetFullPath))if(!sources.Any(s=>string.Equals(s,f,StringComparison.OrdinalIgnoreCase)))sources.Add(f);
            DateTime reviewDate=options.NewReviewDate??DateTime.Today;
            var result=Collect(sources,mainName,asOf,progress,token,options,exists,reviewDate);result.Files=files.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).Count();
            if(options.CurrentDateForNewReviews&&!options.RecalculateHistory)
                progress(42,"Дата "+reviewDate.ToString("dd.MM.yyyy",Inv)+" назначена новым проверенным записям. Количество — "+result.DatesAssignedToday+".");
            if(result.FilledBoxes.Count>0)progress(43,"Заполнены без замечаний остальные строки: "+result.FilledRows+" в "+result.FilledBoxes.Count+" коробах.");
            if(result.IncompleteBoxes.Count>0)progress(43,"Коробов, проверенных не полностью: "+result.IncompleteBoxes.Count+". Их неотмеченные тома не входят в статистику.");
            string parent=Path.GetDirectoryName(output);Directory.CreateDirectory(parent);
            string temp=Path.Combine(parent,"~merge-"+Guid.NewGuid().ToString("N")+".xlsx");
            try {
                Check(token);progress(45,"Создание XLSX с формулами");
                new XlsxWriter(options).Save(sources[0],temp,mainName,asOf,result,progress,token,output);
                Check(token);
                if(exists) {
                    if(!File.Exists(output)||Digest(output)!=before)throw new IOException("Сводный документ изменился во время сборки. Запись отменена; повторите сборку с актуальным файлом.");
                    string backup=output+".backup-"+DateTime.Now.ToString("yyyyMMdd-HHmmssfff",Inv);
                    File.Replace(temp,output,backup);progress(97,"Предыдущий результат сохранён: "+Path.GetFileName(backup));
                } else {if(File.Exists(output))throw new IOException("Файл результата появился во время сборки. Повторите сборку.");File.Move(temp,output);}
                result.Output=output;
                if(!options.KeepLegacyReport) {
                    try {
                        foreach(var file in PdfReport.Write(output,asOf,options.Pdf)){result.Pdfs.Add(file.Path);
                            progress(99,file.Path==file.Requested?"PDF: "+Path.GetFileName(file.Path):"PDF «"+Path.GetFileName(file.Requested)+"» открыт в другой программе, создан «"+Path.GetFileName(file.Path)+"»");}
                        result.Pdf=result.Pdfs.FirstOrDefault();
                    }
                    catch(Exception ex) {result.PdfError=ex.Message;progress(99,"PDF не создан: "+ex.Message);}
                }
                progress(100,"Готово: "+result.Documents+" документов, "+result.Conflicts.Count+" конфликтов, "+result.Problems.Count+" проблем данных");return result;
            } finally { if(File.Exists(temp)) { try {File.Delete(temp);}catch{} } }
        }
    }
}

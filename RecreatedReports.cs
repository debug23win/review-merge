using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ReviewMerge {
    internal static class SummaryTab {
        internal const string Archive = "СВОД для архива", Standard = "СВОД", Marker = "_ReviewMergeSummarySheet";

        internal static HashSet<string> Reserved(string mainName) {
            return new HashSet<string>(new[]{mainName.Trim(), "Справка по томам", "Проверяющие",
                "Стат. по типам", "Стат. по зам.", PdfSettings.PdWork, RdEngine.RdWork, "Статистика", "Элементы",
                "Ведомость", "Проверка актов", "История проверок", "Конфликты свода", "Проблемы данных"},
                StringComparer.OrdinalIgnoreCase);
        }

        internal static string ExistingSource(string target, string tracked, IEnumerable<string> sheetNames) {
            foreach (string name in new[]{target, tracked, Archive, Standard}) {
                string found = sheetNames.FirstOrDefault(s => string.Equals(s.Trim(), name, StringComparison.OrdinalIgnoreCase));
                if (found != null) return found;
            }
            return null;
        }

        internal static string Resolve(string preferred, Func<string,bool> exists) {
            string name = (preferred ?? "").Trim();
            if (name == "" || string.Equals(name, Archive, StringComparison.OrdinalIgnoreCase))
                return exists(Archive) ? Archive : Standard;
            if (name.Length > 31 || name.IndexOfAny(new[]{':','\\','/','?','*','[',']'}) >= 0 ||
                name.Any(char.IsControl) || name.StartsWith("'") || name.EndsWith("'") ||
                string.Equals(name, "History", StringComparison.OrdinalIgnoreCase))
                throw new InputError("Недопустимое имя сводной вкладки «" + name + "». Укажите имя листа Excel длиной до 31 символа.");
            return name;
        }

        internal static string Tracked(XDocument workbook) {
            var ns = workbook.Root.Name.Namespace;
            var names = workbook.Root.Element(ns + "definedNames");
            if (names == null) return null;
            var marker = names.Elements(ns + "definedName").FirstOrDefault(e =>
                (string)e.Attribute("name") == Marker && e.Attribute("localSheetId") == null);
            if (marker == null) return null;
            var address = Regex.Match(marker.Value, @"^(?:'((?:[^']|'')+)'|([^'!]+))!\$A\$1$",RegexOptions.IgnoreCase);
            if (!address.Success) return null;
            return address.Groups[1].Success ? address.Groups[1].Value.Replace("''", "'") : address.Groups[2].Value;
        }
    }

    public sealed partial class XlsxWriter {
        string summaryTab;
        Regex retiredSummaryLinks;
        sealed class SummaryNote {
            public string[] TextLines;
            public List<XElement> Rows;
        }
        readonly List<SummaryNote> summaryNotes = new List<SummaryNote>();
        const string PdSummaryTitle = "СВОДНАЯ ТАБЛИЦА ПО РЕЗУЛЬТАТАМ ПРОВЕРКИ ДОКУМЕНТАЦИИ";
        const string PdSummaryExplanation = "Проверено — накопительно по датам и проверяющим; проверено за сутки — за указанный день.";

        void PrepareSummaryTab(string mainName) {
            var sheets = book.Root.Element(N + "sheets").Elements(N + "sheet").ToList();
            Func<XElement,string> name = e => (string)e.Attribute("name");
            var reserved = SummaryTab.Reserved(mainName);
            summaryTab = SummaryTab.Resolve(options.SummarySheetName, n => PathFor(n) != null);
            if (reserved.Contains(summaryTab))
                throw new InputError("Имя «" + summaryTab + "» занято основным или служебным листом. Задайте другое имя сводной вкладки.");

            string tracked = SummaryTab.Tracked(book);
            var oldReports = sheets.Where(e => !reserved.Contains(name(e).Trim()) &&
                (Is(name(e).Trim(),SummaryTab.Standard) || Is(name(e).Trim(),SummaryTab.Archive) ||
                 Is(name(e).Trim(),tracked))).ToList();
            string source = SummaryTab.ExistingSource(summaryTab,tracked,sheets.Select(name).Where(n=>!reserved.Contains(n.Trim())).ToList());
            var target = sheets.FirstOrDefault(e => name(e)==source);
            if (target != null) {
                previousSummaryName=name(target).Trim();
                ReadSummaryNotes(Xml(PathFor(name(target))));
            }
            var retired = new List<string>();
            foreach (var sheet in oldReports.Where(e => e != target)) {
                ReadSummaryNotes(Xml(PathFor(name(sheet))));
                retired.Add(name(sheet));
                RemoveSheet(sheet, PathFor(name(sheet)));
            }
            if (target != null) {
                if (!Is(name(target),summaryTab)) retired.Add(name(target));
                target.SetAttributeValue("name",summaryTab);
                target.SetAttributeValue("state",null);
            }

            var names = DefinedNames();
            names.Elements(N + "definedName").Where(e =>
                (string)e.Attribute("name") == SummaryTab.Marker && e.Attribute("localSheetId") == null).Remove();
            if (retired.Count > 0) {
                string quoted = string.Join("|", retired.Select(n => Regex.Escape(Sheet(n))));
                string bare = string.Join("|", retired.Select(n => Regex.Escape(n + "!")));
                retiredSummaryLinks = new Regex("\"(?:[^\"]|\"\")*\"|(?<tab>" + quoted +
                    @"|(?<![\p{L}\p{N}_.\]'])(?:" + bare + "))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                foreach (var item in names.Elements(N + "definedName")) item.Value = ReplaceSummaryLinks(item.Value);
            }
            names.Add(new XElement(N + "definedName", new XAttribute("name",SummaryTab.Marker),
                new XAttribute("hidden",1),Sheet(summaryTab) + "$A$1"));
        }

        string ReplaceSummaryLinks(string formula) {
            return retiredSummaryLinks == null ? formula :
                retiredSummaryLinks.Replace(formula, m => m.Groups["tab"].Success ? Sheet(summaryTab) : m.Value);
        }

        bool RefreshSummaryLinks(XDocument sheet) {
            if (retiredSummaryLinks == null) return false;
            bool changed = false;
            foreach (var cell in sheet.Descendants().Where(e => e.Name == N + "f" || e.Name == N + "formula" ||
                e.Name == N + "formula1" || e.Name == N + "formula2")) {
                string next = ReplaceSummaryLinks(cell.Value);
                if (next != cell.Value) { cell.Value = next; changed = true; }
            }
            foreach (var destination in sheet.Descendants(N + "hyperlink").Attributes("location")) {
                string next = ReplaceSummaryLinks(destination.Value);
                if (next != destination.Value) { destination.Value = next; changed = true; }
            }
            return changed;
        }

        static bool IsSummaryNote(string text) {
            return text.StartsWith("Примечание",StringComparison.OrdinalIgnoreCase) ||
                text.StartsWith("Примечания",StringComparison.OrdinalIgnoreCase);
        }

        static string RemarkOffset(string formula,int offset) {
            return offset==0?formula:formula+(offset>0?"+":"")+offset.ToString(Inv);
        }

        void ReadSummaryNotes(XDocument previous) {
            var data = previous.Root.Element(N + "sheetData");
            if (data == null) return;
            var rows = data.Elements(N + "row").ToList();
            string caption = Text(Value(At(previous,2,1)));
            for (int i = 0; i < rows.Count; i++) {
                foreach (var cell in rows[i].Elements(N + "c").Where(c => c.Element(N + "f") == null)) {
                    string text = Value(cell) as string;
                    if (text == null || !IsSummaryNote(text)) continue;
                    var lines = new List<XElement>{rows[i]};
                    int col = Column((string)cell.Attribute("r"));
                    for (int j = i + 1; j < rows.Count && (int)rows[j].Attribute("r") == (int)rows[i].Attribute("r") + j - i; j++) {
                        var filled = rows[j].Elements(N + "c").Where(c => c.Element(N + "f") != null || Text(Value(c)) != "").Take(2).ToList();
                        if (filled.Count != 1 || Column((string)filled[0].Attribute("r")) != col ||
                            filled[0].Element(N + "f") != null) break;
                        string continuation = Value(filled[0]) as string;
                        if (continuation == null || IsSummaryNote(continuation) ||
                            continuation.StartsWith("Расшифровка замечаний по реестру на ",StringComparison.OrdinalIgnoreCase)) break;
                        lines.Add(rows[j]);
                    }
                    var texts=lines.Select(row=>Text(Value(ReportCell(row,col)))).ToArray();
                    if(options.Rd&&caption.StartsWith("По состоянию на",StringComparison.OrdinalIgnoreCase))texts[0]+=" "+caption;
                    if (!summaryNotes.Any(block => block.TextLines.SequenceEqual(texts)))
                        summaryNotes.Add(new SummaryNote{TextLines=texts,Rows=lines});
                }
            }
        }

        XDocument PreviousReport(string name) {
            string path=PathFor(name);
            return path==null?null:Xml(path);
        }

        Dictionary<double,List<XElement>> ReadPublishedRows(XDocument previous,int first,int firstCount=3) {
            var days=new Dictionary<double,List<XElement>>();
            if(previous==null)return days;
            List<XElement> day=null;
            int next=first;
            foreach(var row in previous.Root.Element(N+"sheetData").Elements(N+"row").Where(r=>(int)r.Attribute("r")>=first)) {
                if((int)row.Attribute("r")!=next++)break;
                object name=Value(ReportCell(row,2));
                var date=XlsxReader.DateSerial(name);
                if(date.HasValue) {
                    day=new List<XElement>{row};
                    if(row.Elements(N+"c").Any(c=>Column((string)c.Attribute("r"))>=firstCount&&PublishedCount(Value(c)).HasValue))
                        days[date.Value]=day;
                } else if(day!=null&&name is string&&Text(name)!="")day.Add(row);
                else break;
            }
            return days;
        }

        static XElement ReportCell(XElement row,int column) {
            return row.Elements(N+"c").FirstOrDefault(cell=>Column((string)cell.Attribute("r"))==column);
        }

        sealed class ReviewCarry {
            public double? PreviousDay;
            public int PreviousCount;
            public int? PublishedCountForDay, PublishedDailyCount;
        }

        const string CarryRemainderLabel="Перенос без разбивки";
        sealed class ReviewerBaseline {
            public double Day;
            public readonly Dictionary<string,int> Counts=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
            public int Count(string who,HashSet<string> recent) {
                int value;
                if(who==OtherReviewersKey)return Counts.Where(p=>p.Key==OtherReviewersLabel||!recent.Contains(p.Key)).Sum(p=>p.Value);
                return Counts.TryGetValue(who,out value)?value:0;
            }
        }

        ReviewerBaseline ReadReviewerBaseline(Dictionary<double,List<XElement>> history,ReviewCarry carry,double reportDay,int column,int dailyColumn) {
            if(!carry.PreviousDay.HasValue&&!carry.PublishedCountForDay.HasValue)return null;
            var baseline=new ReviewerBaseline{Day=carry.PreviousDay??reportDay};
            bool sameDay=baseline.Day==reportDay;
            var ambiguous=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var row in history[baseline.Day].Skip(1)) {
                string name=Text(Value(ReportCell(row,2)));
                if(name==""||name==CarryRemainderLabel)continue;
                if(name!=OtherReviewersLabel)name=StatKeyOfRaw(name);
                int? count=PublishedCount(Value(ReportCell(row,column)));
                if(!count.HasValue)continue;
                int value=count.Value;
                if(sameDay)value=Math.Max(0,value-PublishedCount(Value(ReportCell(row,dailyColumn))).GetValueOrDefault());
                int earlier;
                if(baseline.Counts.TryGetValue(name,out earlier)&&earlier!=value)ambiguous.Add(name);
                else baseline.Counts[name]=value;
            }
            foreach(string name in ambiguous)baseline.Counts.Remove(name);
            int total=sameDay?Math.Max(0,carry.PublishedCountForDay.Value-carry.PublishedDailyCount.GetValueOrDefault()):carry.PreviousCount;
            if(baseline.Counts.Values.Sum(v=>(long)v)>total)baseline.Counts.Clear();
            return baseline;
        }

        const string ReviewBeforeDatePrefix="_ReviewMergeReviewsBefore_";
        Dictionary<double,XElement> ReadReviewBeforeDates() {
            var dates=new Dictionary<double,XElement>();
            foreach(var entry in DefinedNames().Elements(N+"definedName").Where(e=>e.Attribute("localSheetId")==null)) {
                string name=(string)entry.Attribute("name");
                DateTime date;
                if(name!=null&&name.StartsWith(ReviewBeforeDatePrefix,StringComparison.Ordinal)&&
                    DateTime.TryParseExact(name.Substring(ReviewBeforeDatePrefix.Length),"yyyyMMdd",Inv,DateTimeStyles.None,out date))
                    dates[date.ToOADate()]=entry;
            }
            return dates;
        }

        ReviewCarry ReadReviewCarry(Dictionary<double,List<XElement>> history,Func<double,bool> keep,double reportDay,int countColumn,int dailyColumn,string held) {
            var carry=new ReviewCarry();
            foreach(var day in history.Where(d=>keep(d.Key))) {
                var row=day.Value[0];
                int? count=PublishedCount(Value(ReportCell(row,countColumn)));
                if(!count.HasValue||day.Key<=carry.PreviousDay)continue;
                carry.PreviousDay=day.Key;
                carry.PreviousCount=count.Value;
            }
            List<XElement> published;
            if(history.TryGetValue(reportDay,out published)) {
                carry.PublishedCountForDay=PublishedCount(Value(ReportCell(published[0],countColumn)));
                carry.PublishedDailyCount=PublishedCount(Value(ReportCell(published[0],dailyColumn)));
                if(held!=null) {
                    // v2.1.21 could report earlier work as the daily figure of its held publication.
                    if(held=="1") {
                        if(carry.PreviousDay.HasValue)carry.PublishedCountForDay=null;
                        else if(carry.PublishedCountForDay.HasValue)
                            carry.PublishedCountForDay=Math.Max(0,carry.PublishedCountForDay.Value-carry.PublishedDailyCount.GetValueOrDefault());
                    }
                    carry.PublishedDailyCount=0;
                }
            }
            return carry;
        }

        static Tuple<double,string> PlannedReviewTotal(double? planned,double registered,string registerFormula,string planCell,Tuple<double,string> checkedTotal) {
            double inferred=checkedTotal==null?registered:Math.Max(registered,checkedTotal.Item1);
            string fallback=checkedTotal==null?registerFormula:"MAX("+registerFormula+","+checkedTotal.Item2+")";
            return Tuple.Create(planned??inferred,"IF(ISNUMBER("+planCell+"),"+planCell+","+fallback+")");
        }

        void CopyReportCell(Grid grid,int row,int column,XElement cell) {
            if(cell==null)return;
            var cache=cell.Element(N+"v");
            if(cell.Element(N+"f")!=null&&(cache==null||cache.Value==""&&(string)cell.Attribute("t")!="str"))return;
            grid.Set(row,column,Value(cell),CellStyle(cell,bodyStyle));
        }

        void CopyReportCells(Grid grid,int target,XElement source,int first,int last) {
            foreach(var cell in source.Elements(N+"c")) {
                int col=Column((string)cell.Attribute("r"));
                if(col>=first&&col<=last)CopyReportCell(grid,target,col,cell);
            }
            double? height=(double?)source.Attribute("ht");
            if(height.HasValue)grid.Heights[target]=height.Value;
        }

        Dictionary<Tuple<string,double>,XElement> ReadReviewerWorkHistory(XDocument previous) {
            var history=new Dictionary<Tuple<string,double>,XElement>();
            if(previous==null)return history;
            var rows=previous.Root.Element(N+"sheetData").Elements(N+"row");
            var details=rows.SkipWhile(r=>!Is(Text(Value(ReportCell(r,1))),"Альтернативное представление по проверяющим")).Skip(2);
            string reviewer="";
            foreach(var row in details) {
                var label=Value(ReportCell(row,2));
                var day=XlsxReader.DateSerial(label);
                if(day.HasValue&&reviewer!="")history[Tuple.Create(reviewer,day.Value)]=row;
                else if(!day.HasValue)reviewer=Text(label);
            }
            return history;
        }

        void WritePdSummaryHeading(Grid grid,List<string> merges,XDocument previous,DateTime asOf,int title,int caption,int explanation) {
            var previousTitleCell=At(previous,1,1);
            string previousTitle=Text(Value(previousTitleCell));
            bool layout=XlsxReader.Normal(Value(At(previous,5,2)))=="ДАТА / ПРОВЕРЯЮЩИЙ";
            string text=string.IsNullOrWhiteSpace(options.SummaryTitle)?(layout&&previousTitle!=""?previousTitle:PdSummaryTitle):options.SummaryTitle.Trim();
            text=text.Replace("\r\n","\n").Replace('\r','\n');
            int priorStyle=CellStyle(previousTitleCell,title);
            var alignment=styles.Root.Element(N+"cellXfs").Elements().ElementAt(priorStyle).Element(N+"alignment");
            grid.Set(1,1,text,layout&&alignment!=null&&(string)alignment.Attribute("wrapText")=="1"?priorStyle:title);
            int lines=text.Split('\n').Sum(line=>Math.Max(1,(int)Math.Ceiling(line.Length/120.0)));
            var titleHeight=previousTitleCell==null?null:(double?)previousTitleCell.Parent.Attribute("ht");
            grid.Heights[1]=Math.Max(titleHeight??32,19*lines+1);
            merges.Add("A1:S1");
            string prior=Text(Value(At(previous,2,1)));
            string date=asOf.ToString("dd.MM.yyyy",Inv);
            bool dated=SummaryCaptionDate(prior).HasValue;
            grid.Set(2,1,dated?Regex.Replace(prior,@"\d{2}\.\d{2}\.\d{4}\s*$",date):"По состоянию на 17:00 "+date,
                dated?StyleAt(previous,2,1,caption):caption);
            grid.Heights[2]=(double?) (dated?At(previous,2,1).Parent.Attribute("ht"):null)??18;
            merges.Add("A2:E2");
            grid.Set(3,1,PdSummaryExplanation,layout?StyleAt(previous,3,1,explanation):explanation);
            grid.Heights[3]=24;
            merges.Add("A3:S3");
        }

        void WritePdSummaryFooter(Grid grid,int row,XDocument previous,List<Tuple<string,double,string>> reviewers,
            int label,int entry) {
            foreach(var block in summaryNotes) {
                row++;
                foreach(var line in block.Rows) {
                    grid.Heights[row]=15;
                    CopyReportCells(grid,row++,line,1,19);
                }
            }
            if(reviewers.Count==0)return;
            int previousHeader=previous==null?0:previous.Root.Element(N+"sheetData").Elements(N+"row")
                .Where(r=>XlsxReader.Normal(Value(ReportCell(r,2))).TrimEnd(':')=="ПРОВЕРЯЮЩИЕ"&&
                    XlsxReader.Normal(Value(ReportCell(r,3))).StartsWith("КОЛ-ВО КОРОБОВ",StringComparison.Ordinal))
                .Select(r=>(int)r.Attribute("r")).FirstOrDefault();
            var previousNames=new List<string>();
            if(previousHeader>0) {
                for(int r=previousHeader+1;;r++) {
                    string name=Text(Value(At(previous,r,2)));
                    if(name=="")break;
                    previousNames.Add(name);
                }
            }
            row++;
            grid.Set(row,2,"Проверяющие:",StyleAt(previous,previousHeader,2,label));
            grid.Set(row,3,"Кол-во коробов:",StyleAt(previous,previousHeader,3,label));
            grid.Heights[row++]=15;
            int first=row;
            foreach(var reviewer in reviewers) {
                string name=reviewer.Item1;
                var matches=previousNames.Where(n=>Rules.SamePersonSpelling(n,name)).Take(2).ToList();
                if(matches.Count==1)name=matches[0];
                else if(name!=CarryRemainderLabel&&name!=OtherReviewersLabel) {
                    string initials=Rules.Initials(name);
                    if(initials!="")name=Rules.Surname(name)+" "+string.Concat(initials.Select(c=>c+"."));
                }
                grid.Set(row,2,name,StyleAt(previous,previousHeader==0?0:previousHeader+1,2,entry));
                grid.Set(row,3,reviewer.Item2,StyleAt(previous,previousHeader==0?0:previousHeader+1,3,entry),reviewer.Item3);
                grid.Heights[row++]=15;
            }
            int last=row++-1;
            grid.Set(row,3,reviewers.Sum(x=>x.Item2),label,"SUM(C"+first+":C"+last+")");
            grid.Heights[row]=15;
        }
        int? SingleStage(IEnumerable<object> values) {
            var stages = values.SelectMany(Rules.StageNumbers).Distinct().Take(2).ToList();
            return stages.Count == 1 ? (int?)stages[0] : null;
        }
        int? ReportStage(XDocument previous,string reportFileName,string firstFile) {
            string chronology = PathFor("Хронология");
            if (chronology != null) {
                var headings = Xml(chronology).Descendants(N+"row").Where(row => (int)row.Attribute("r") <= 4)
                    .SelectMany(row => row.Elements(N+"c")).Select(Value);
                int? stage = SingleStage(headings);
                if (stage.HasValue) return stage;
            }
            int? filenameStage = SingleStage(new[] { Path.GetFileNameWithoutExtension(reportFileName) })
                ?? SingleStage(new[] { Path.GetFileNameWithoutExtension(firstFile) });
            if (filenameStage.HasValue || previous == null) return filenameStage;
            return SingleStage(previous.Descendants(N+"c")
                .Where(cell => Column((string)cell.Attribute("r")) == 1 && cell.Element(N+"f") == null)
                .Select(Value).Where(value => StageCaption.IsMatch(Text(value))));
        }
        static readonly Regex StageCaption = new Regex(@"^(?<prefix>\s*Этап\s+)[0-9]+(?<suffix>(?:\s+ВСМ[-–]1)?\s*)$", RegexOptions.IgnoreCase);
        static string StageLabel(int stage) { return "Этап " + stage.ToString(Inv); }
        void UpdateStageCaptions(IEnumerable<XElement> cells,int? stage) {
            if (!stage.HasValue) return;
            foreach (var cell in cells) {
                string address = (string)cell.Attribute("r");
                if (Column(address) != 1 || cell.Element(N+"f") != null) continue;
                var caption = StageCaption.Match(Text(Value(cell)));
                if (!caption.Success) continue;
                int row = int.Parse(address.Substring(1),Inv);
                string text = caption.Groups["prefix"].Value + stage.Value.ToString(Inv) + caption.Groups["suffix"].Value;
                var replacement = Cell(row,1,text,CellStyle(cell,bodyStyle));
                cell.SetAttributeValue("t",(string)replacement.Attribute("t"));
                cell.ReplaceNodes(replacement.Nodes());
            }
        }

        [StructLayout(LayoutKind.Sequential)]struct ReportTextSize {public int Width,Height;}
        [DllImport("gdi32.dll")]static extern IntPtr CreateCompatibleDC(IntPtr device);
        [DllImport("gdi32.dll",CharSet=CharSet.Unicode,EntryPoint="CreateFontW")]static extern IntPtr CreateReportFont(int height,int width,int escapement,int orientation,int weight,uint italic,uint underline,uint strikeout,uint charset,uint outputPrecision,uint clipPrecision,uint quality,uint pitchAndFamily,string face);
        [DllImport("gdi32.dll")]static extern IntPtr SelectObject(IntPtr device,IntPtr item);
        [DllImport("gdi32.dll",CharSet=CharSet.Unicode,EntryPoint="GetTextExtentPoint32W")]static extern bool MeasureReportText(IntPtr device,string text,int length,out ReportTextSize size);
        [DllImport("gdi32.dll",CharSet=CharSet.Unicode,EntryPoint="GetTextFaceW")]static extern int ReportTextFace(IntPtr device,int count,StringBuilder face);
        [DllImport("gdi32.dll")]static extern bool DeleteObject(IntPtr item);
        [DllImport("gdi32.dll")]static extern bool DeleteDC(IntPtr device);
        internal static int ReportDigitWidth(string name,double size,bool bold,bool italic,int charset) {
            string actual;return MeasureReportFont(name,size,bold,italic,charset,out actual);
        }
        static int MeasureReportFont(string name,double size,bool bold,bool italic,int charset,out string actual) {
            // Realize a pixel-sized font, so Windows display scaling cannot change XLSX widths.
            // Negative GDI height is the character/em height; 96 dpi is the workbook baseline.
            actual=name;IntPtr device=CreateCompatibleDC(IntPtr.Zero),font=IntPtr.Zero,previous=IntPtr.Zero;
            if(device==IntPtr.Zero)throw new InvalidOperationException("Не удалось измерить шрифт отчёта.");
            try {
                font=CreateReportFont(-(int)Math.Round(Math.Max(1,size)*96/72,MidpointRounding.AwayFromZero),0,0,0,bold?700:400,italic?1u:0u,0,0,(uint)charset,0,0,0,0,string.IsNullOrEmpty(name)?"Calibri":name);
                if(font==IntPtr.Zero)throw new InvalidOperationException("Не удалось создать шрифт отчёта.");
                previous=SelectObject(device,font);if(previous==IntPtr.Zero||previous==new IntPtr(-1))throw new InvalidOperationException("Не удалось выбрать шрифт отчёта.");
                var measuredFace=new StringBuilder(256);if(ReportTextFace(device,measuredFace.Capacity,measuredFace)>0)actual=measuredFace.ToString();int width=1;
                for(char digit='0';digit<='9';digit++){ReportTextSize extent;if(!MeasureReportText(device,digit.ToString(),1,out extent))throw new InvalidOperationException("Не удалось определить ширину цифры.");width=Math.Max(width,extent.Width);}
                return width;
            } finally {if(previous!=IntPtr.Zero&&previous!=new IntPtr(-1))SelectObject(device,previous);if(font!=IntPtr.Zero)DeleteObject(font);DeleteDC(device);}
        }
        // Excel's dialog uses character units; OOXML stores pixel width / maximum digit width.
        // Font-dependent padding and whole-pixel rounding matter (raw 9 can display as 8.22).
        // https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.column
        // https://github.com/ClosedXML/ClosedXML/wiki/Cell-Dimensions
        internal static double ReportColumnWidth(double characters,int maximumDigitWidth) {
            if(characters<0||characters>255||double.IsNaN(characters)||maximumDigitWidth<1)throw new ArgumentOutOfRangeException();
            int padding=2*(int)Math.Ceiling(maximumDigitWidth/4.0)+1;
            double pixels=Math.Floor((characters<1?characters*(maximumDigitWidth+padding):characters*maximumDigitWidth+padding)+0.5);
            return Math.Floor(pixels/maximumDigitWidth*256)/256;
        }
        int ReportMaximumDigitWidth(MergeResult result) {
            var named=styles.Root.Element(N+"cellStyles");
            var normal=named==null?null:named.Elements(N+"cellStyle").FirstOrDefault(e=>(int?)e.Attribute("builtinId")==0);
            if(normal==null&&named!=null)normal=named.Elements(N+"cellStyle").FirstOrDefault(e=>(string)e.Attribute("name")=="Normal"||(string)e.Attribute("name")=="Обычный");
            var styleXfs=styles.Root.Element(N+"cellStyleXfs");int xfId=normal==null?0:(int?)normal.Attribute("xfId")??0;
            var xf=styleXfs==null?null:styleXfs.Elements().ElementAtOrDefault(xfId);
            int fontId=xf==null?0:(int?)xf.Attribute("fontId")??0;var fontXml=styles.Root.Element(N+"fonts").Elements().ElementAtOrDefault(fontId);
            var nameElement=fontXml==null?null:fontXml.Element(N+"name");var sizeElement=fontXml==null?null:fontXml.Element(N+"sz");
            string name=nameElement==null?"Calibri":(string)nameElement.Attribute("val");double size=sizeElement==null?11:(double?)sizeElement.Attribute("val")??11;
            var schemeElement=fontXml==null?null:fontXml.Element(N+"scheme");string scheme=schemeElement==null?null:(string)schemeElement.Attribute("val");
            var themeRel=rels.Root.Elements().FirstOrDefault(e=>(string)e.Attribute("TargetMode")!="External"&&((string)e.Attribute("Type")??"").EndsWith("/theme",StringComparison.Ordinal));
            if(themeRel!=null&&(scheme=="major"||scheme=="minor")){
                string target=(string)themeRel.Attribute("Target"),path=Uri.UnescapeDataString(new Uri(new Uri("http://xlsx/xl/workbook.xml"),target).AbsolutePath.TrimStart('/'));
                if(entries.ContainsKey(path)){XNamespace a="http://schemas.openxmlformats.org/drawingml/2006/main";var latin=Xml(path).Descendants(a+(scheme+"Font")).Elements(a+"latin").FirstOrDefault();string themed=latin==null?null:(string)latin.Attribute("typeface");if(!string.IsNullOrEmpty(themed))name=themed;}
            }
            Func<string,bool> enabled=tag=>{var e=fontXml==null?null:fontXml.Element(N+tag);return e!=null&&(string)e.Attribute("val")!="0"&&(string)e.Attribute("val")!="false";};
            var charsetElement=fontXml==null?null:fontXml.Element(N+"charset");int charset=charsetElement==null?1:(int?)charsetElement.Attribute("val")??1;
            string actual;int width=MeasureReportFont(name,size,enabled("b"),enabled("i"),charset,out actual);
            if(!string.Equals(name,actual,StringComparison.OrdinalIgnoreCase))result.Problems.Add(new Problem{File="Итоги работы",Detail="Шрифт обычного стиля «"+name+"» заменён Windows на «"+actual+"». Ширина столбцов рассчитана по доступному шрифту; в Excel с другим шрифтом возможны отличия."});
            return width;
        }
        // Reports are outputs: their layout is rebuilt independently of the previous workbook.
        // The register and the reference sheet remain the sources of every calculation.
        int RecreatedStyle(string color,bool bold,int format=0,bool gray=false,int size=12,bool table=true,bool centeredTitle=false) {
            int style=ReportStyle(SummaryStylesBase,table?null:"none",table?null:"none",table?null:"none",table?null:"none",color:color,bold:bold,number:format,size:size);
            string key="recreated|"+style+"|"+gray+"|"+table+"|"+centeredTitle;int id;if(reportStyleCache.TryGetValue(key,out id))return id;
            var xfs=styles.Root.Element(N+"cellXfs");var xf=new XElement(xfs.Elements().ElementAt(style));
            xf.SetAttributeValue("fillId",gray?RecreatedGrayFill:0);xf.SetAttributeValue("applyFill",1);
            var a=xf.Element(N+"alignment");a.SetAttributeValue("horizontal",table||size>=16||centeredTitle?"center":"left");a.SetAttributeValue("wrapText",table||centeredTitle?1:0);
            id=xfs.Elements().Count();xfs.Add(xf);xfs.SetAttributeValue("count",id+1);reportStyleCache[key]=id;return id;
        }
        // A differential style of conditional formatting: bold, or explicitly not bold; an equal one is reused.
        int Dxf(bool bold) {
            var root=styles.Root;var dxfs=root.Element(N+"dxfs");
            if(dxfs==null){dxfs=new XElement(N+"dxfs",new XAttribute("count",0));(root.Element(N+"cellStyles")??root.Element(N+"cellXfs")).AddAfterSelf(dxfs);}
            var dxf=new XElement(N+"dxf",new XElement(N+"font",bold?new XElement(N+"b"):new XElement(N+"b",new XAttribute("val",0))));
            int found=dxfs.Elements().TakeWhile(e=>e.ToString()!=dxf.ToString()).Count();if(found<dxfs.Elements().Count())return found;
            dxfs.Add(dxf);dxfs.SetAttributeValue("count",found+1);return found;
        }
        int LeftAligned(int style) {
            string key="left|"+style;int id;if(reportStyleCache.TryGetValue(key,out id))return id;
            var xfs=styles.Root.Element(N+"cellXfs");var xf=new XElement(xfs.Elements().ElementAt(style));xf.Element(N+"alignment").SetAttributeValue("horizontal","left");
            id=xfs.Elements().Count();xfs.Add(xf);xfs.SetAttributeValue("count",id+1);reportStyleCache[key]=id;return id;
        }
        // Height of a wrapped name (the 12-point report font, about 6 points a character) in a cell of the given width in pixels;
        // 0 when it fits in one line and the default height is enough.
        static double NameHeight(string text,double pixels,bool bold) {
            double capacity=Math.Max(1,(pixels*0.75-4)/(bold?6.2:5.8)),line=0;int lines=0;
            foreach(string word in (text??"").Split(new[]{' '},StringSplitOptions.RemoveEmptyEntries)) {
                if(line>0&&line+1+word.Length<=capacity){line+=1+word.Length;continue;}
                int parts=Math.Max(1,(int)Math.Ceiling(word.Length/capacity));lines+=parts;line=word.Length-(parts-1)*capacity;
            }
            return lines<=1?0:lines*15+4;
        }
        int SummaryStylesBase,RecreatedGrayFill,RecreatedDecimal;
        void WriteRecreatedReports(MergeResult result,List<double> calendar,DateTime asOf,List<double?> dates,List<int> issues,List<int[]> typeCounts,int stageNumber,XDocument previous) {
            string stageLabel=StageLabel(stageNumber);
            var l=referenceLayout;int h=l.Helper,fl=Math.Max(7,result.Rows.Count+6),vl=Math.Max(7,l.Volumes.Count+6);
            SummaryStylesBase=SummaryStyles()[0];var fills=styles.Root.Element(N+"fills");RecreatedGrayFill=fills.Elements().Count();
            fills.Add(new XElement(N+"fill",new XElement(N+"patternFill",new XAttribute("patternType","solid"),new XElement(N+"fgColor",new XAttribute("rgb","FFF2F2F2")),new XElement(N+"bgColor",new XAttribute("indexed",64)))));fills.SetAttributeValue("count",RecreatedGrayFill+1);
            var fmts=styles.Root.Element(N+"numFmts");RecreatedDecimal=Math.Max(164,fmts.Elements().Select(e=>(int)e.Attribute("numFmtId")).DefaultIfEmpty(163).Max()+1);
            fmts.Add(new XElement(N+"numFmt",new XAttribute("numFmtId",RecreatedDecimal),new XAttribute("formatCode","0.0")));fmts.SetAttributeValue("count",fmts.Elements().Count());
            int df=(int)styles.Root.Element(N+"cellXfs").Elements().ElementAt(dateStyle).Attribute("numFmtId");
            Func<int,int,string> range=(offset,last)=>"'Справка по томам'!"+LocalRange(h+offset,7,last);
            string fd=range(4,fl),vd=range(13,vl),fv=range(3,fl),vi=range(14,vl),fi=range(5,fl),isv=range(2,vl),ff=range(1,fl),vf=range(43,vl);
            string bd="'Справка по томам'!"+LocalRange(6,l.ManifestStart,l.ManifestEnd),bf="'Справка по томам'!"+LocalRange(8,l.ManifestStart,l.ManifestEnd);
            string cutoff="'Справка по томам'!$"+MergeEngine.ExcelColumn(h+1)+"$1";
            Func<string,string> exact=s=>Literal(EscapeCriterion(s));
            const int BoxedVolumes=21;
            const int top=5;
            int summaryVolumeKind=options.CountAllVolumes?3:BoxedVolumes;
            // Membership is based on a fully checked volume anywhere in the history, not
            // activity on the selected day. Standalone IULs and incomplete volumes do not qualify.
            var people=l.Volumes.Where(v=>v.IsVolume&&v.Date.HasValue&&v.Date.Value>0).Select(v=>StatKeyOf(v.Who)).Where(n=>n!="").Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(n=>n,StringComparer.CurrentCulture).ToList();
            double reportDay=asOf.ToOADate();
            bool currentOnly=options.CurrentDateForNewReviews&&!options.RecalculateHistory;
            double? reviewerCutoff=options.ReportReviewersSince.HasValue?(double?)options.ReportReviewersSince.Value.Date.ToOADate():null;
            double? carryCutoff=options.CarryForwardBefore.HasValue?(double?)options.CarryForwardBefore.Value.Date.ToOADate():null;
            Func<bool,double,bool> keepPublished=(carry,day)=>day<reportDay&&
                (carry&&carryCutoff.HasValue?day<carryCutoff.Value:carry||day<reviewerCutoff);
            Func<double,bool> keepReviews=d=>keepPublished(options.CarryForwardReviews,d);
            Func<double,bool> keepRemarks=d=>keepPublished(options.CarryForwardRemarks,d);
            Func<double,bool> keepStatistics=d=>keepReviews(d)||keepRemarks(d);
            var mainHistory=ReadPublishedRows(previous,top+3,4);
            var statsHistory=ReadPublishedRows(PreviousReport("Стат. по зам."),6);
            var reviewBeforeDates=ReadReviewBeforeDates();
            bool reviewBeforeReportDay=options.CarryForwardReviews&&options.ReviewTotalsBeforeReportDay;
            XElement previousReviewMode;
            reviewBeforeDates.TryGetValue(reportDay,out previousReviewMode);
            var reviewCarries=new Dictionary<int,ReviewCarry[]>();
            var reviewerBaselines=new Dictionary<int,ReviewerBaseline>();
            if(options.CarryForwardReviews) {
                string previousMode=previousReviewMode==null?null:previousReviewMode.Value;
                var summaryVolumes=ReadReviewCarry(mainHistory,keepReviews,reportDay,10,18,previousMode);
                reviewCarries[2]=new[]{ReadReviewCarry(mainHistory,keepReviews,reportDay,8,16,previousMode)};
                reviewCarries[3]=new[]{ReadReviewCarry(statsHistory,keepReviews,reportDay,7,15,previousMode),summaryVolumes};
                reviewCarries[5]=new[]{ReadReviewCarry(statsHistory,keepReviews,reportDay,5,13,null)};
                reviewCarries[BoxedVolumes]=new[]{summaryVolumes};
                var boxes=ReadReviewerBaseline(mainHistory,reviewCarries[2][0],reportDay,8,16);
                var volumes=ReadReviewerBaseline(mainHistory,summaryVolumes,reportDay,10,18);
                if(boxes!=null)reviewerBaselines[2]=boxes;
                if(volumes!=null) {
                    reviewerBaselines[BoxedVolumes]=volumes;
                    if(reviewCarries[3].Max(c=>c.PreviousDay).GetValueOrDefault(reportDay)==volumes.Day)reviewerBaselines[3]=volumes;
                }
            }
            foreach(var entry in reviewBeforeDates.Where(d=>!keepReviews(d.Key)||!mainHistory.ContainsKey(d.Key)))entry.Value.Remove();
            if(reviewBeforeReportDay)DefinedNames().Add(new XElement(N+"definedName",
                new XAttribute("name",ReviewBeforeDatePrefix+asOf.ToString("yyyyMMdd",Inv)),new XAttribute("hidden",1),"2"));
            Func<int,bool> boxOrVolume=kind=>kind==2||kind==3||kind==BoxedVolumes;
            string inBox=","+range(39,vl)+",\"?*\"";
            var calendarDays=calendar.Concat(l.Blocks.Where(b=>b.Date.HasValue).Select(b=>b.Date.Value)).Concat(new[]{reportDay}).Distinct().OrderBy(d=>d).ToList();
            Func<Dictionary<double,List<XElement>>,Func<double,bool>,List<double>> reportDays=(history,keep)=> {
                if(currentOnly)return history.Keys.Where(d=>d<reportDay).Concat(new[]{reportDay}).OrderBy(d=>d).ToList();
                return calendarDays.Union(history.Keys.Where(keep)).OrderBy(d=>d).ToList();
            };
            Func<Dictionary<double,List<XElement>>,double,List<XElement>> publishedRows=(history,day)=> {
                List<XElement> rows;
                return day<reportDay&&history.TryGetValue(day,out rows)?rows:null;
            };
            Func<List<XElement>,List<string>> reviewersOnDay=published=>published==null?people:
                published.Skip(1).Select(row=>Text(Value(ReportCell(row,2)))).ToList();
            int otherStart=7+l.NameTable.Count;
            string otherKeys="'Справка по томам'!"+LocalRange(h+45,otherStart,otherStart+Math.Max(1,l.EarlierReviewerKeys.Count)-1);
            string otherOwners="'Справка по томам'!"+LocalRange(h+46,otherStart,otherStart+Math.Max(1,l.EarlierBoxOwners.Count)-1);
            Func<double,string,Tuple<double,string>> carriedRemarkTotal=null;
            Func<int,double,string,string,bool,Tuple<double,string>> registryMetric=(kind,serial,day,who,daily)=> {
                if(who==CarryRemainderLabel||who==OtherReviewersLabel)return Tuple.Create(0.0,"0");
                if(kind==7&&carriedRemarkTotal!=null&&who==""&&!daily&&
                    (serial==reportDay||carryCutoff.HasValue&&serial>=carryCutoff.Value&&serial<reportDay))
                    return carriedRemarkTotal(serial,serial==reportDay?cutoff:day);
                Func<string,string> dateCriteria=d=>daily?d+","+day:d+",\">0\","+d+",\"<=\"&"+day;
                bool grouped=who==OtherReviewersKey;
                string criterion=grouped?otherKeys:exact(who);
                string fwho=who==""?"":","+ff+","+criterion,vwho=who==""?"":","+vf+","+criterion;
                Func<string,bool> matches=name=>who==""||(grouped?l.EarlierReviewerKeys.Contains(name):Is(name,who));
                Func<string,string> countFormula=args=>grouped?"SUMPRODUCT(COUNTIFS("+args+"))":"COUNTIFS("+args+")";
                Func<double?,bool> inDay=d=>d.HasValue&&(daily?d.Value==serial:d.Value>0&&d.Value<=serial);
                Func<int,bool> file=i=>inDay(dates[i])&&matches(StatKeyOfRaw(result.Rows[i].Values[8]));
                Func<int,bool> dated=i=>inDay(l.Volumes[i].Date)&&matches(StatKeyOf(l.Volumes[i].Who));
                Func<int,bool> volume=i=>l.Volumes[i].IsVolume&&dated(i);
                if(kind==2){
                    var raw=l.Names.Values.Concat(l.People.Values).Where(n=>string.Equals(StatKeyOf(n),who,StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();if(who!=""&&raw.Count==0)raw.Add(who);
                    string formula=grouped?countFormula(dateCriteria(bd)+","+bf+","+otherOwners):who==""?countFormula(dateCriteria(bd)):
                        "SUM("+string.Join(",",raw.Select(n=>countFormula(dateCriteria(bd)+","+bf+","+exact(n))))+")";
                    double count=l.Completed.Count(p=>inDay(p.Value)&&matches(StatKeyOf(l.CompletedBy[p.Key])));return Tuple.Create(count,formula);
                }
                if(kind==3||kind==7||kind==9||kind==BoxedVolumes){
                    string extra=kind==7?","+vi+",1":kind==BoxedVolumes?inBox:"";
                    double count=Enumerable.Range(0,l.Volumes.Count).Count(i=>volume(i)&&(kind!=7||l.Volumes[i].Issue==1)&&(kind!=BoxedVolumes||l.Volumes[i].Boxes.Count>0));
                    return Tuple.Create(count,countFormula(dateCriteria(vd)+","+isv+",1"+vwho+extra));
                }
                if(kind==4)return Tuple.Create((double)result.Documents,"COUNTA("+range(11,fl)+")");
                if(kind==5||kind==6||kind==8){string extra=kind==6?","+fi+",1":"";return Tuple.Create((double)Enumerable.Range(0,result.Rows.Count).Count(i=>file(i)&&(kind!=6||issues[i]==1)),"COUNTIFS("+fv+",1,"+dateCriteria(fd)+fwho+extra+")");}
                // Remark types also count a standalone ИУЛ, which is a checked file but not a volume.
                if(kind>=10&&kind<=17){int t=kind-10;return Tuple.Create((double)Enumerable.Range(0,l.Volumes.Count).Count(i=>dated(i)&&typeCounts[i][t]==1),"COUNTIFS("+dateCriteria(vd)+vwho+","+range(15+t,vl)+",1)");}
                if(kind==20)return Tuple.Create((double)Enumerable.Range(0,result.Rows.Count).Count(i=>(who==""||string.Equals(StatKeyOfRaw(result.Rows[i].Values[8]),who,StringComparison.OrdinalIgnoreCase))&&!dates[i].HasValue&&Text(result.Rows[i].Values[8])!=""),"COUNTIFS("+fv+",1"+fwho+")-COUNTIFS("+fv+",1,"+fd+",\">0\""+fwho+")");
                throw new InvalidOperationException("Неизвестный показатель свода: "+kind);
            };
            Func<int,double,string,string,bool,Tuple<double,string>> reviewMetric=(kind,serial,day,who,daily)=> {
                ReviewCarry[] carries;
                int accumulated=kind==9?3:kind;
                ReviewerBaseline baseline;
                if(serial==reportDay&&!daily&&who!=""&&who!=CarryRemainderLabel&&reviewerBaselines.TryGetValue(accumulated,out baseline)) {
                    int saved=baseline.Count(who,l.RecentReviewerKeys);
                    if(reviewBeforeReportDay||who==OtherReviewersLabel)return Tuple.Create((double)saved,saved.ToString(Inv));
                    var after=registryMetric(kind,serial,day,who,baseline.Day==reportDay);
                    if(baseline.Day==reportDay)return Tuple.Create(saved+after.Item1,saved.ToString(Inv)+"+"+after.Item2);
                    var before=registryMetric(kind,baseline.Day,baseline.Day.ToString(Inv),who,false);
                    return Tuple.Create(saved+after.Item1-before.Item1,saved.ToString(Inv)+"+"+after.Item2+"-"+before.Item2);
                }
                if(serial==reportDay&&reviewBeforeReportDay&&boxOrVolume(accumulated)) {
                    if(daily)return Tuple.Create(0.0,"0");
                    var prior=reviewCarries[accumulated];
                    double? priorDay=prior.Max(c=>c.PreviousDay);
                    if(who=="") {
                        int? total=priorDay.HasValue?(int?)prior.Where(c=>c.PreviousDay==priorDay).Max(c=>c.PreviousCount):prior.Max(c=>c.PublishedCountForDay.HasValue?
                            (int?)Math.Max(0,c.PublishedCountForDay.Value-c.PublishedDailyCount.GetValueOrDefault()):null);
                        if(total.HasValue)return Tuple.Create((double)total.Value,total.Value.ToString(Inv));
                    }
                    if(priorDay.HasValue)return registryMetric(kind,priorDay.Value,priorDay.Value.ToString(Inv),who,false);
                    var throughReport=registryMetric(kind,serial,day,who,false);
                    var onReportDay=registryMetric(kind,serial,day,who,true);
                    return Tuple.Create(throughReport.Item1-onReportDay.Item1,throughReport.Item2+"-"+onReportDay.Item2);
                }
                var value=registryMetric(kind,serial,day,who,daily);
                if(serial!=reportDay||who!=""||daily||!reviewCarries.TryGetValue(kind,out carries))return value;
                double count=value.Item1;
                var formulas=new List<string>{value.Item2};
                var today=registryMetric(kind,serial,day,who,true);
                foreach(var carry in carries) {
                    if(carry.PreviousDay.HasValue) {
                        double previousDay=carry.PreviousDay.Value;
                        var before=registryMetric(kind,previousDay,previousDay.ToString(Inv),who,false);
                        count=Math.Max(count,carry.PreviousCount+value.Item1-before.Item1);
                        formulas.Add(carry.PreviousCount.ToString(Inv)+"+"+value.Item2+"-"+before.Item2);
                    }
                    if(carry.PublishedCountForDay.HasValue) {
                        int published=carry.PublishedCountForDay.Value;
                        double increase=carry.PublishedDailyCount.HasValue?Math.Max(0,today.Item1-carry.PublishedDailyCount.Value):0;
                        count=Math.Max(count,published+increase);
                        formulas.Add(published.ToString(Inv)+(carry.PublishedDailyCount.HasValue?
                            "+MAX(0,"+today.Item2+"-"+carry.PublishedDailyCount.Value.ToString(Inv)+")":""));
                    }
                }
                return formulas.Count==1?value:Tuple.Create(count,"MAX("+string.Join(",",formulas)+")");
            };
            Func<int,Tuple<double,string>> checkTotal=kind=>reviewCarries.ContainsKey(kind)?reviewMetric(kind,reportDay,cutoff,"",false):null;
            var plannedBoxes=PlannedReviewTotal(l.ReceivedBoxes,l.BoxCount,RegisterBoxes(),"'Справка по томам'!$B$1",checkTotal(2));
            const string VolumePlanCell="'Справка по томам'!$B$2";
            var plannedVolumes=PlannedReviewTotal(l.ReceivedVolumes,l.Volumes.Count(v=>v.IsVolume),"COUNTIF("+isv+",1)",VolumePlanCell,checkTotal(3));
            var plannedSummaryVolumes=options.CountAllVolumes?plannedVolumes:PlannedReviewTotal(l.ReceivedVolumes,
                l.Volumes.Count(v=>v.IsVolume&&v.Boxes.Count>0&&v.Date.HasValue&&v.Date.Value<=reportDay),
                "COUNTIFS("+isv+",1,"+vd+",\">0\","+vd+",\"<=\"&"+cutoff+inBox+")",VolumePlanCell,checkTotal(BoxedVolumes));
            double totalBoxes=plannedBoxes.Item1,totalVolumes=plannedVolumes.Item1,summaryVolumeTotal=plannedSummaryVolumes.Item1;
            string tb=plannedBoxes.Item2,tv=plannedVolumes.Item2,summaryVolumeTotalFormula=plannedSummaryVolumes.Item2;
            Func<int,double,string,string,bool,Tuple<double,string>> metric=(kind,serial,day,who,daily)=>
                kind==0?plannedBoxes:kind==1?plannedSummaryVolumes:reviewMetric(kind,serial,day,who,daily);
            string black="FF000000",gold="FF996600",green="FF00B050",red="FFFF0000",blue="FF0070C0";
            int plain=RecreatedStyle(black,false),header=RecreatedStyle(black,true),heading=RecreatedStyle(black,false,table:false),title=RecreatedStyle(black,true,size:16,table:false);
            Action<Grid,List<string>,string,int> start=(g,merges,text,width)=>{g.Set(1,1,text,title);g.Heights[1]=32;g.Set(2,1,stageLabel+" ВСМ-1",heading);merges.Add("A1:"+MergeEngine.ExcelColumn(width)+"1");};
            Action<Grid,int,int,Tuple<double,string>,string,bool,bool> set=(g,r,c,value,color,bold,gray)=>g.Set(r,c,value.Item1,RecreatedStyle(color,bold,1,gray),value.Item2);
            Action<Grid,int,int,int,double,string,string,bool,bool,bool,double,string> pair=(g,r,c,kind,serial,day,who,daily,bold,gray,denominator,denomFormula)=> {
                var v=metric(kind,serial,day,who,daily);bool future=serial>asOf.ToOADate();string color=black;
                g.Set(r,c,future?(object)"":v.Item1,RecreatedStyle(color,bold,1,gray),"IF("+day+">"+cutoff+",\"\","+v.Item2+")");
                g.Set(r,c+1,future?(object)"":denominator>0?v.Item1/denominator*100:0,RecreatedStyle(color,bold,RecreatedDecimal,gray,size:10),"IF("+day+">"+cutoff+",\"\",IFERROR("+MergeEngine.ExcelColumn(c)+r+"/("+denomFormula+")*100,0))");
            };
            Action<Grid,int,int,int,string> colorCells=(g,r,from,to,color)=>{for(int c=from;c<=to;c++)if(g.Rows[r].ContainsKey(c))g.Rows[r][c].SetAttributeValue("s",ReportStyle((int?)g.Rows[r][c].Attribute("s")??plain,color:color));};
            Action<Grid,int,int,string,bool> group=(g,first,last,who,hidden)=>{if(last<first)return;for(int r=first;r<=last;r++)g.Templates[r]=new XElement(N+"row",new XAttribute("r",r),new XAttribute("outlineLevel",1),new XAttribute("hidden",hidden?1:0));};
            Func<double,List<string>> owners=day=>people.Where(w=>Enumerable.Range(0,result.Rows.Count).Any(i=>dates[i]==day&&string.Equals(StatKeyOfRaw(result.Rows[i].Values[8]),w,StringComparison.OrdinalIgnoreCase))||l.Volumes.Any(v=>v.Date==day&&string.Equals(StatKeyOf(v.Who),w,StringComparison.OrdinalIgnoreCase))||l.Completed.Any(b=>b.Value==day&&string.Equals(StatKeyOf(l.CompletedBy[b.Key]),w,StringComparison.OrdinalIgnoreCase))).ToList();
            var main=new Grid();var mm=new List<string>();
            WritePdSummaryHeading(main,mm,previous,asOf,RecreatedStyle(black,true,size:14,table:false,centeredTitle:true),
                RecreatedStyle(black,true,table:false),heading);
            // Row 4 holds the volumes with remarks; the table header takes rows 5-7, the dates start at row 8.
            for(int c=1;c<=3;c++){main.Set(top,c,new[]{"Этап","Дата / проверяющий","Время"}[c-1],header);mm.Add(MergeEngine.ExcelColumn(c)+top+":"+MergeEngine.ExcelColumn(c)+(top+2));}
            for(int b=0;b<4;b++){int c=4+4*b;string color=new[]{gold,green,red,blue}[b];int st=RecreatedStyle(color,true);main.Set(top,c,new[]{"Всего","Проверено","Осталось проверить","Проверено за сутки"}[b],st);mm.Add(MergeEngine.ExcelColumn(c)+top+":"+MergeEngine.ExcelColumn(c+3)+top);for(int j=0;j<2;j++){int p=c+2*j;main.Set(top+1,p,j==0?"коробов":"томов",st);mm.Add(MergeEngine.ExcelColumn(p)+(top+1)+":"+MergeEngine.ExcelColumn(p+1)+(top+1));main.Set(top+2,p,"Шт.",st);main.Set(top+2,p+1,"%",st);}}
            main.Heights[top]=32;main.Heights[top+1]=30;main.Heights[top+2]=26;int mr=top+3,di=0;
            // Reviewers of the last date of the report are expanded; earlier and future dates stay collapsed.
            var carriedNames=reviewerBaselines.Values.SelectMany(b=>b.Counts.Keys).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var currentPeople=people.Concat(carriedNames.Where(n=>n!=OtherReviewersLabel)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            Func<IEnumerable<string>,int,double> remainder=(names,kind)=>metric(kind,reportDay,cutoff,"",false).Item1-
                names.Where(n=>n!=CarryRemainderLabel).Sum(n=>metric(kind,reportDay,cutoff,n,false).Item1);
            Func<List<string>,int,bool> needsRemainder=(names,volumeKind)=>options.CarryForwardReviews&&
                (remainder(names,2)!=0||remainder(names,volumeKind)!=0);
            var carriedFooter=new List<Tuple<string,double,string>>();
            var mainDays=reportDays(mainHistory,keepReviews);
            foreach(double serial in mainDays){int summary=mr;bool gray=di++%2==1;
                var published=keepReviews(serial)?publishedRows(mainHistory,serial):null;
                var names=reviewersOnDay(published);
                if(serial==reportDay) {
                    names=currentPeople.ToList();
                    if(reviewerCutoff.HasValue) {
                        names=names.Where(l.RecentReviewerKeys.Contains).ToList();
                        if(l.EarlierReviewerKeys.Count>0||carriedNames.Any(n=>!l.RecentReviewerKeys.Contains(n)))names.Add(OtherReviewersKey);
                    } else if(carriedNames.Contains(OtherReviewersLabel))names.Add(OtherReviewersLabel);
                    if(needsRemainder(names,summaryVolumeKind))names.Add(CarryRemainderLabel);
                }
                for(int n=-1;n<names.Count;n++){int r=mr++;bool summaryRow=n<0;string who=summaryRow?"":names[n],day=summaryRow?"$B"+r:"$B$"+summary;
                    string displayedName=who==OtherReviewersKey?OtherReviewersLabel:who;
                    main.Set(r,2,summaryRow?(object)serial:displayedName,RecreatedStyle(black,summaryRow,summaryRow?df:0,gray));if(NameHeight(displayedName,201,false)>0)main.Heights[r]=NameHeight(displayedName,201,false);main.Set(r,3,17.0/24,RecreatedStyle(black,summaryRow,20,gray));
                    for(int j=0;j<2;j++){double denominator=j==0?totalBoxes:summaryVolumeTotal;string denom=j==0?tb:summaryVolumeTotalFormula;int checkedKind=j==0?2:summaryVolumeKind;
                        pair(main,r,8+j*2,checkedKind,serial,day,who,false,summaryRow,gray,denominator,denom);pair(main,r,16+j*2,checkedKind,serial,day,who,true,summaryRow,gray,denominator,denom);
                        if(serial==reportDay&&who==CarryRemainderLabel) {
                            int col=8+j*2;
                            string letter=MergeEngine.ExcelColumn(col),balance=letter+summary;
                            if(r>summary+1)balance+="-SUM("+letter+(summary+1)+":"+letter+(r-1)+")";
                            double amount=remainder(names,checkedKind);
                            main.Set(r,col,amount,RecreatedStyle(black,false,1,gray),balance);
                            main.Set(r,col+1,denominator>0?amount/denominator*100:0,RecreatedStyle(black,false,RecreatedDecimal,gray,size:10),
                                "IFERROR("+letter+r+"/("+denom+")*100,0)");
                        }
                        if(summaryRow){
                            pair(main,r,4+j*2,j,serial,day,who,false,true,gray,denominator,denom);
                            double remaining=denominator-metric(checkedKind,serial,day,who,false).Item1;
                            string difference=MergeEngine.ExcelColumn(4+j*2)+r+"-"+MergeEngine.ExcelColumn(8+j*2)+r;
                            if(serial==reportDay&&reviewCarries.ContainsKey(checkedKind)) {
                                remaining=Math.Max(0,remaining);
                                difference="MAX(0,"+difference+")";
                            }
                            int c=12+j*2;main.Set(r,c,serial>asOf.ToOADate()?(object)"":remaining,RecreatedStyle(red,true,1,gray),"IF("+day+">"+cutoff+",\"\","+difference+")");main.Set(r,c+1,serial>asOf.ToOADate()?(object)"":denominator>0?remaining/denominator*100:0,RecreatedStyle(red,true,RecreatedDecimal,gray,size:10),"IF("+day+">"+cutoff+",\"\",IFERROR("+MergeEngine.ExcelColumn(c)+r+"/("+denom+")*100,0))");
                        }else foreach(int c in new[]{4+j*2,5+j*2,12+j*2,13+j*2})main.Set(r,c,null,RecreatedStyle(black,false,0,gray));
                    }for(int b=0;b<4;b++)colorCells(main,r,4+b*4,7+b*4,new[]{gold,green,red,blue}[b]);
                    if(serial==reportDay&&!summaryRow&&options.CarryForwardReviews) {
                        double boxes=Convert.ToDouble(Value(main.Rows[r][8]),Inv);
                        if(boxes!=0) {
                            string name=l.Names.Values.Where(s=>Is(StatKeyOf(s),who)).OrderByDescending(Rules.Fullness).FirstOrDefault()??displayedName;
                            carriedFooter.Add(Tuple.Create(name,boxes,"H"+r));
                        }
                    }
                    if(published!=null)CopyReportCells(main,r,published[n+1],2,19);
                }group(main,summary+1,mr-1,"",serial!=reportDay);if(names.Count>0&&serial!=reportDay)main.Templates[summary]=new XElement(N+"row",new XAttribute("r",summary),new XAttribute("collapsed",1));
            }
            // Percentages of the summary are italic, size 9; their colors, borders, fill and format stay.
            for(int r=top+3;r<mr;r++)for(int c=5;c<=19;c+=2){XElement cell;if(main.Rows.ContainsKey(r)&&main.Rows[r].TryGetValue(c,out cell))cell.SetAttributeValue("s",ReportStyle(CellStyle(cell,plain),size:9,italic:true));}
            main.Set(top+3,1,stageLabel,plain);if(mr>top+4)mm.Add("A"+(top+3)+":A"+(mr-1));TableEdges(main,top,mr-1,19,Enumerable.Range(0,8).Select(i=>5+2*i),new[]{2,3,4,8,12,16},top+2);
            // Volumes with remarks right above the table: checked up to the report date, resolved in «Замечания устранены», still being resolved.
            // Each is two lines of plain text over its block (Всего, Проверено, Осталось проверить), framed when the option says so.
            int printLast=mr-1;
            double? footerDay=reviewBeforeReportDay?reviewCarries[2].Max(c=>c.PreviousDay):(double?)reportDay;
            var reviewers=l.Completed.Where(box=>footerDay.HasValue?box.Value<=footerDay:box.Value<reportDay).Select(box=>l.CompletedBy[box.Key])
                .GroupBy(name=>l.EarlierReviewerKeys.Contains(StatKeyOf(name))?OtherReviewersKey:StatKeyOf(name),StringComparer.OrdinalIgnoreCase)
                .Select(grouped=>Tuple.Create(grouped.Key==OtherReviewersKey?OtherReviewersLabel:grouped.OrderByDescending(Rules.Fullness).First(),(double)grouped.Count(),
                    metric(2,reportDay,cutoff,grouped.Key,false).Item2))
                .OrderByDescending(x=>x.Item2).ThenBy(x=>x.Item1,StringComparer.CurrentCulture).ToList();
            if(options.CarryForwardReviews)reviewers=carriedFooter.OrderByDescending(x=>x.Item2).ThenBy(x=>x.Item1,StringComparer.CurrentCulture).ToList();
            WritePdSummaryFooter(main,mr,previous,reviewers,RecreatedStyle(black,true,size:11,table:false),
                RecreatedStyle(black,false,size:11,table:false));
            {var snapshot=CountRemarkSnapshot(result,l.VolumeGroups,asOf,resolvedColumn>0);
                var actual=snapshot.Actual(options.NotesCount);
                Func<string,string> remarkCriteria=day=>vd+",\">0\","+vd+",\"<=\"&"+day+","+isv+",1,"+vi+",1";
                string criteria=remarkCriteria(cutoff),resolvedCriterion=","+range(50,vl)+",1";
                string all="COUNTIFS("+criteria+")",done="COUNTIFS("+criteria+resolvedCriterion+")";
                snapshot.Reported=actual;
                if(previousRemarks!=null) {
                    // Count the newly checked remarked volumes in the reporting period. A repeated report
                    // for the same day includes only changes made since the last build of that day.
                    double previousDay=previousRemarks.Date.ToOADate();
                    bool sameDay=previousDay==reportDay;
                    double startDay=sameDay?previousDay-1:previousDay;
                    int alreadyReported=sameDay?previousRemarks.Today(options.NotesCount).GetValueOrDefault():0;
                    int totalOffset=previousRemarks.Reported.Total-alreadyReported;
                    int resolvedOffset=previousRemarks.Reported.Resolved-previousRemarks.Actual(options.NotesCount).Resolved;
                    string periodCriterion=","+vd+",\">"+startDay.ToString(Inv)+"\"";
                    carriedRemarkTotal=(serial,day)=>Tuple.Create(
                        (double)(l.Volumes.Count(v=>IsRemarkedVolume(v,serial)&&v.Date.Value>startDay)+totalOffset),
                        RemarkOffset("COUNTIFS("+remarkCriteria(day)+periodCriterion+")",totalOffset));
                    var total=carriedRemarkTotal(reportDay,cutoff);
                    snapshot.Reported=new RemarkTotals((int)total.Item1,actual.Resolved+resolvedOffset);
                    all=total.Item2;
                    done=RemarkOffset(done,resolvedOffset);
                }
                if(!snapshot.Reported.Valid)
                    throw new InvalidDataException("Перенос прошлых итогов даёт недопустимые значения замечаний. Проверьте итоги предыдущего свода.");
                SaveRemarkSnapshot(snapshot);
                var boxes=new[]{Tuple.Create(4,"Всего\nзамечаний: ",gold,snapshot.Reported.Total,all),
                    Tuple.Create(8,"Устранено\nзамечаний: ",green,snapshot.Reported.Resolved,done),
                    Tuple.Create(12,"Устраняется\nзамечаний: ",red,snapshot.Reported.Open,all+"-("+done+")")};
                int line=top-1;
                foreach(var b in boxes){int st=RecreatedStyle(b.Item3,true);if(!options.RemarksWithBorders)st=ReportStyle(st,"none","none","none","none");
                    string[] parts=b.Item2.Split('\n');
                    for(int c=b.Item1;c<b.Item1+4;c++)main.Set(line,c,null,st);main.Set(line,b.Item1,b.Item2+b.Item4.ToString(Inv),st,Literal(parts[0])+"&CHAR(10)&"+Literal(parts[1])+"&("+b.Item5+")");mm.Add(MergeEngine.ExcelColumn(b.Item1)+line+":"+MergeEngine.ExcelColumn(b.Item1+3)+line);}
                main.Heights[line]=34;
            }
            SaveReport(summaryTab,main,19,new[]{Col(1,1,10),Col(2,2,28),Col(3,3,10)}.Concat(Enumerable.Range(4,16).Select(c=>Col(c,c,c%2==1?7:11))),mm,new[]{"A1:S"+printLast});
            string[] typeNames={"Несоответствие наименования тома","Несоответствие шифра тома","Несоответствие количества страниц","Отсутствуют подписи или печати на титуле","Несоответствие контрольной суммы в ИУЛ","Отсутствуют подписи в таблице ИУЛ","Текстовые замечания в описи","Дополнительные текстовые замечания","Всего замечаний","Томов с любыми замечаниями"};
            string[] statNames={"Файлов в реестре","Проверено файлов","Проверено томов (фрагменты и ИУЛ объединены)","Проверенных файлов с замечаниями","Проверенных томов с замечаниями","Впервые проверено файлов за сутки","Впервые проверено томов за сутки"};
            foreach(bool types in new[]{true,false}){var g=new Grid();var merges=new List<string>();int width=types?22:16;string tab=types?"Стат. по типам":"Стат. по зам.";start(g,merges,types?"КОЛИЧЕСТВО ЗАМЕЧАНИЙ ПО ТИПАМ":"СТАТИСТИКА ПО ЗАМЕЧАНИЯМ",width);
                g.Set(4,1,"Этап",header);g.Set(4,2,"Дата / проверяющий",header);merges.Add("A4:A5");merges.Add("B4:B5");string[] labels=types?typeNames:statNames;
                for(int i=0;i<labels.Length;i++){int c=3+2*i;g.Set(4,c,labels[i],header);g.Set(5,c,"Шт.",header);g.Set(5,c+1,"%",header);merges.Add(MergeEngine.ExcelColumn(c)+"4:"+MergeEngine.ExcelColumn(c+1)+"4");}g.Heights[4]=92;g.Heights[5]=26;
                var history=types?ReadPublishedRows(PreviousReport(tab),6):statsHistory;
                var statDays=reportDays(history,types?keepRemarks:keepStatistics);
                int row=6,index=0;foreach(double serial in statDays){int summary=row;bool gray=index++%2==1;
                var published=publishedRows(history,serial);
                bool reviewsPublished=!types&&keepReviews(serial)&&published!=null;
                bool remarksPublished=keepRemarks(serial)&&published!=null;
                var names=reviewersOnDay(reviewsPublished||types&&remarksPublished?published:null);
                if(remarksPublished&&!reviewsPublished&&!types)
                    names=names.Concat(reviewersOnDay(published)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                for(int n=-1;n<names.Count;n++){int r=row++;bool sum=n<0;string who=sum?"":names[n],day=sum?"$B"+r:"$B$"+summary;g.Set(r,2,sum?(object)serial:who,RecreatedStyle(black,sum,sum?df:0,gray));if(NameHeight(who,201,false)>0)g.Heights[r]=NameHeight(who,201,false);
                    for(int i=0;i<labels.Length;i++){int c=3+2*i;bool daily=!sum||!types&&i>=5;int kind=types?(i<8?10+i:i==8?18:7):new[]{4,5,3,6,7,8,9}[i];double denominator=types?totalVolumes:i==2||i==4||i==6?totalVolumes:result.Documents;string denom=types||i==2||i==4||i==6?tv:"COUNTA("+range(11,fl)+")";
                        if(kind==18){double count=Enumerable.Range(10,8).Sum(k=>metric(k,serial,day,who,daily).Item1);g.Set(r,c,serial>asOf.ToOADate()?(object)"":count,RecreatedStyle(black,sum,1,gray),"IF("+day+">"+cutoff+",\"\","+string.Join("+",Enumerable.Range(0,8).Select(k=>MergeEngine.ExcelColumn(3+2*k)+r))+")");g.Set(r,c+1,serial>asOf.ToOADate()?(object)"":denominator>0?count/denominator*100:0,RecreatedStyle(black,sum,RecreatedDecimal,gray,size:10),"IF("+day+">"+cutoff+",\"\",IFERROR("+MergeEngine.ExcelColumn(c)+r+"/("+denom+")*100,0))");}
                        else pair(g,r,c,kind,serial,day,who,daily,sum,gray,denominator,denom);
                        if(!types)colorCells(g,r,c,c+1,i==0?gold:i<=2?green:i<=4?red:blue);
                    }
                    if(reviewsPublished||remarksPublished) {
                        var source=sum?published[0]:published.Skip(1).FirstOrDefault(old=>Is(Text(Value(ReportCell(old,2))),who));
                        if(source!=null) {
                            if(remarksPublished)CopyReportCells(g,r,source,types?3:9,types?width:12);
                            if(reviewsPublished) {
                                CopyReportCells(g,r,source,3,8);
                                CopyReportCells(g,r,source,13,16);
                            }
                        }
                    }
                }group(g,summary+1,row-1,"",true);if(names.Count>0)g.Templates[summary]=new XElement(N+"row",new XAttribute("r",summary),new XAttribute("collapsed",1));}
                g.Set(6,1,stageLabel,plain);if(row>7)merges.Add("A6:A"+(row-1));TableEdges(g,4,row-1,width,Enumerable.Range(0,labels.Length).Select(i=>4+2*i),null,5);
                if(!types)for(int c=3;c<=16;c++){colorCells(g,4,c,c,c<=4?gold:c<=8?green:c<=12?red:blue);colorCells(g,5,c,c,c<=4?gold:c<=8?green:c<=12?red:blue);}
                var areas=new List<string>{"A1:"+MergeEngine.ExcelColumn(width)+(row-1)};
                if(!types){int r=row+2;g.Set(r,1,"Этап",header);g.Set(r,2,"Вид документации",header);g.Set(r,3,"Файлов в реестре",header);g.Set(r,4,"Проверено файлов",header);g.Set(r,5,"С замечаниями",header);g.Heights[r]=60;g.Set(r+1,1,stageLabel,plain);merges.Add("A"+(r+1)+":A"+(r+4));
                    string kr=range(8,fl);int j=0;foreach(string kind in new[]{"ИИ","ПД","ДПТ"}){int q=r+1+j++;g.Set(q,2,kind,plain);var ids=Enumerable.Range(0,result.Rows.Count).Where(i=>Text(result.Rows[i].Values[10])==kind).ToList();g.Set(q,3,ids.Count,plain,"COUNTIF("+kr+",$B"+q+")");g.Set(q,4,ids.Count(i=>dates[i].HasValue&&dates[i]<=asOf.ToOADate()),plain,"COUNTIFS("+kr+",$B"+q+","+fd+",\">0\","+fd+",\"<=\"&"+cutoff+")");g.Set(q,5,ids.Count(i=>dates[i].HasValue&&dates[i]<=asOf.ToOADate()&&issues[i]==1),plain,"COUNTIFS("+kr+",$B"+q+","+fd+",\">0\","+fd+",\"<=\"&"+cutoff+","+fi+",1)");}
                    g.Set(r+4,2,"Не проверено",plain);g.Set(r+4,3,result.Documents-dates.Count(d=>d.HasValue&&d<=asOf.ToOADate()),plain,"COUNTA("+range(11,fl)+")-COUNTIFS("+fd+",\">0\","+fd+",\"<=\"&"+cutoff+")");TableEdges(g,r,r+4,5);areas.Add("A"+r+":E"+(r+4));
                }
                SaveReport(tab,g,width,new[]{Col(1,1,10),Col(2,2,28)}.Concat(Enumerable.Range(3,width-2).Select(c=>Col(c,c,c%2==0?7:14))),merges,areas.ToArray());
            }
            // Reviewer matrix and its alternative grouped representation.
            var priorWork=PreviousReport(PdfSettings.PdWork);
            var workHistory=ReadPublishedRows(priorWork,7);
            var days=reportDays(workHistory,keepStatistics);
            var oldColumns=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
            if(workHistory.Keys.Any(keepReviews)) {
                var oldHeader=priorWork.Root.Element(N+"sheetData").Elements(N+"row").FirstOrDefault(r=>(int)r.Attribute("r")==4);
                if(oldHeader!=null)foreach(var cell in oldHeader.Elements(N+"c")) {
                    int c=Column((string)cell.Attribute("r"));string name=Text(Value(cell));
                    if(c>=3&&c%2==1&&name!="")oldColumns[Is(name,"ВСЕГО")?"":name]=c;
                }
            }
            var workPeople=currentPeople.Concat(oldColumns.Keys.Where(name=>name!=""&&name!=CarryRemainderLabel))
                .Concat(carriedNames.Where(n=>n==OtherReviewersLabel)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if(needsRemainder(workPeople,3)||oldColumns.ContainsKey(CarryRemainderLabel))workPeople.Add(CarryRemainderLabel);
            workPeople.Add("");
            var work=new Grid();var wm=new List<string>();int ww=2+workPeople.Count*2;start(work,wm,"СВОДНАЯ ТАБЛИЦА ПО ИТОГАМ РАБОТЫ ПРОВЕРЯЮЩИХ",ww);
            // The title of the work totals is not merged: it starts in A1 and runs over the empty cells to the right.
            wm.Remove("A1:"+MergeEngine.ExcelColumn(ww)+"1");work.Rows[1][1].SetAttributeValue("s",LeftAligned(title));work.Set(4,1,"Этап",header);work.Set(4,2,"Дата",header);wm.Add("A4:A5");wm.Add("B4:B5");work.Set(6,1,stageLabel,plain);work.Set(6,2,"Всего",header);
            // The final pair counts unique boxes/volumes directly, just like the dated summary.
            // It must not add box and volume units together or duplicate a shared box.
            for(int i=0;i<workPeople.Count;i++){int c=3+2*i;string who=workPeople[i];work.Set(4,c,who==""?"ВСЕГО":who,header);wm.Add(MergeEngine.ExcelColumn(c)+"4:"+MergeEngine.ExcelColumn(c+1)+"4");work.Set(5,c,"коробов",header);work.Set(5,c+1,"томов",header);for(int j=0;j<2;j++){var total=metric(2+j,asOf.ToOADate(),cutoff,who,false);set(work,6,c+j,total,green,total.Item1!=0,false);}}
            int balanceIndex=workPeople.IndexOf(CarryRemainderLabel);
            if(balanceIndex>=0) {
                int col=3+balanceIndex*2;
                string last=MergeEngine.ExcelColumn(col-1);
                for(int j=0;j<2;j++) {
                    string formula=MergeEngine.ExcelColumn(ww-1+j)+"6";
                    if(balanceIndex>0)formula+="-SUMIF(C5:"+last+"5,"+MergeEngine.ExcelColumn(col+j)+"5,C6:"+last+"6)";
                    double amount=remainder(workPeople.Where(n=>n!=""),2+j);
                    set(work,6,col+j,Tuple.Create(amount,formula),green,amount!=0,false);
                }
            }
            for(int d=0;d<days.Count;d++) {
                int r=7+d;double serial=days[d];bool gray=d%2==1;
                work.Set(r,2,serial,RecreatedStyle(black,false,df,gray));
                var published=keepReviews(serial)?publishedRows(workHistory,serial):null;
                for(int i=0;i<workPeople.Count;i++)for(int j=0;j<2;j++) {
                    string who=workPeople[i];int column=3+2*i+j;
                    bool future=serial>reportDay;var v=metric(2+j,serial,"$B"+r,who,true);
                    work.Set(r,column,future?(object)"":v.Item1,RecreatedStyle(who==""?green:black,!future&&v.Item1!=0,1,gray),"IF($B"+r+">"+cutoff+",\"\","+v.Item2+")");
                    int oldColumn;
                    if(published!=null&&oldColumns.TryGetValue(who,out oldColumn))
                        CopyReportCell(work,r,column,ReportCell(published[0],oldColumn+j));
                }
            }
            // A long name (a full name of namesakes) wraps in its pair of columns: the header row grows to show it whole.
            double headerHeight=workPeople.Select(w=>NameHeight(w,2*(7*8.9+5),true)).DefaultIfEmpty(0).Max();if(headerHeight>0)work.Heights[4]=headerHeight;
            int matrixLast=6+days.Count;wm.Add("A6:A"+matrixLast);TableEdges(work,4,matrixLast,ww,null,Enumerable.Range(0,workPeople.Count).Select(i=>3+2*i));
            // A merged header carries its whole group's right edge, not the thin inner divider.
            for(int i=0;i<workPeople.Count;i++){var cell=work.Rows[4][3+2*i];cell.SetAttributeValue("s",ReportStyle((int)cell.Attribute("s"),right:i==workPeople.Count-1?"thick":"medium"));}
            var stage=work.Rows[6][1];stage.SetAttributeValue("s",ReportStyle((int)stage.Attribute("s"),bottom:"thick"));
            int alt=matrixLast+3;work.Set(alt,1,"Альтернативное представление по проверяющим",RecreatedStyle(black,true,table:false));wm.Add("A"+alt+":H"+alt);int ar=alt+1;
            string[] ah={"Этап","Проверяющий / дата","Проверено томов","Томов с замечаниями","Томов за день","Проверено файлов","Файлов без даты","Проверено коробов"};for(int c=1;c<=8;c++)work.Set(ar,c,ah[c-1],header);work.Heights[ar]=60;ar++;
            var reviewerWorkHistory=ReadReviewerWorkHistory(priorWork);
            var workReviewers=workPeople.Where(n=>n!="").Concat(reviewerWorkHistory.Keys.Where(key=>keepStatistics(key.Item2)).Select(key=>key.Item1)).Distinct(StringComparer.OrdinalIgnoreCase);
            foreach(string who in workReviewers){int summary=ar++;work.Set(summary,2,who,header);if(NameHeight(who,7*16+5,true)>0)work.Heights[summary]=NameHeight(who,7*16+5,true);int[] kinds={3,7,9,5,20,2};for(int k=0;k<6;k++)set(work,summary,k+3,metric(kinds[k],asOf.ToOADate(),cutoff,who,k==2),green,true,false);
                if(who==CarryRemainderLabel&&balanceIndex>=0) {
                    for(int j=0;j<2;j++) {
                        int col=3+balanceIndex*2+j;
                        double amount=Convert.ToDouble(Value(work.Rows[6][col]),Inv);
                        set(work,summary,j==0?8:3,Tuple.Create(amount,MergeEngine.ExcelColumn(col)+"6"),green,true,false);
                    }
                }
                foreach(double serial in days) {
                    XElement published=null;
                    if(keepStatistics(serial))reviewerWorkHistory.TryGetValue(Tuple.Create(who,serial),out published);
                    if(published==null&&!owners(serial).Contains(who))continue;
                    int r=ar++;work.Set(r,2,serial,RecreatedStyle(black,false,df));
                    for(int k=0;k<6;k++) {
                        var v=metric(kinds[k],serial,"$B"+r,who,true);
                        work.Set(r,k+3,serial>reportDay?(object)"":v.Item1,RecreatedStyle(k==2?blue:black,false,1),"IF($B"+r+">"+cutoff+",\"\","+v.Item2+")");
                        if(published!=null&&(k==1?keepRemarks(serial):keepReviews(serial)))CopyReportCell(work,r,k+3,ReportCell(published,k+3));
                    }
                }group(work,summary+1,ar-1,"",false);
            }work.Set(alt+2,1,stageLabel,plain);if(ar>alt+3)wm.Add("A"+(alt+2)+":A"+(ar-1));TableEdges(work,alt+1,ar-1,8);
            // Non-zero boxes and volumes of the first table are bold; the rules keep it so when Excel recalculates.
            string values="C6:"+MergeEngine.ExcelColumn(ww)+matrixLast;
            var boldRules=new XElement(N+"conditionalFormatting",new XAttribute("sqref",values),
                new XElement(N+"cfRule",new XAttribute("type","cellIs"),new XAttribute("dxfId",Dxf(true)),new XAttribute("priority",1),new XAttribute("operator","notEqual"),new XElement(N+"formula","0")),
                new XElement(N+"cfRule",new XAttribute("type","cellIs"),new XAttribute("dxfId",Dxf(false)),new XAttribute("priority",2),new XAttribute("operator","equal"),new XElement(N+"formula","0")));
            SaveReport("Итоги работы",work,Math.Max(8,ww),new[]{Col(1,1,10),Col(2,2,16),Col(3,Math.Max(8,ww),ReportColumnWidth(8.9,ReportMaximumDigitWidth(result)))},wm,new[]{"A1:"+MergeEngine.ExcelColumn(ww)+matrixLast,"A"+alt+":H"+(ar-1)},boldRules);
        }
    }
}

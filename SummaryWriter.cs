using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ReviewMerge {
    public sealed partial class XlsxWriter {
        const string RemarksSnapshotName = "_ReviewMergeRemarksSnapshot";
        const string RemarksHistoryPrefix = RemarksSnapshotName + "_";
        string previousSummaryName;

        struct RemarkTotals {
            public readonly int Total, Resolved;
            public int Open { get { return Total - Resolved; } }
            public bool Valid { get { return Resolved >= 0 && Resolved <= Total; } }
            public RemarkTotals(int total,int resolved) { Total=total;Resolved=resolved; }
        }

        sealed class RemarksSnapshot {
            public DateTime Date;
            public RemarkTotals WithNotes,WithoutNotes,Reported;
            public int? WithNotesToday,WithoutNotesToday;
            public string BrochureGrouping;
            public int? Today(bool notes) { return notes?WithNotesToday:WithoutNotesToday; }
            public RemarkTotals Actual(bool notes) { return notes?WithNotes:WithoutNotes; }
        }

        RemarksSnapshot previousRemarks, lastPublishedRemarks;

        static bool HasPdRemark(MergedRow row,bool notes) {
            return row.Values.Skip(12).Take(6).Any(Rules.IsRemarkMark)||Text(row.Values[18])!=""||notes&&Text(row.Values[19])!="";
        }

        static bool IsRemarkedVolume(VolumeRecord volume,double cutoff) {
            return volume.IsVolume&&volume.Issue==1&&volume.Date.HasValue&&volume.Date.Value>0&&volume.Date.Value<=cutoff;
        }

        static RemarksSnapshot CountRemarkSnapshot(MergeResult result,IEnumerable<IEnumerable<int>> groups,DateTime date,bool hasResolved) {
            double cutoff=date.ToOADate();
            int withNotes=0,resolvedWithNotes=0,withoutNotes=0,resolvedWithoutNotes=0;
            int withNotesToday=0,withoutNotesToday=0;
            foreach(var group in groups) {
                var rows=group.Select(i=>result.Rows[i]).ToList();
                if(rows.Any(r=>Text(r.Values[8])=="" || !(XlsxReader.DateSerial(r.Values[9])<=cutoff)) ||
                   rows.All(r=>Rules.IsUl(r.Values[2],r.Values[3]))) continue;
                bool other=rows.Any(r=>HasPdRemark(r,false));
                if(!other&&!rows.Any(r=>Text(r.Values[19])!="")) continue;
                bool resolved=hasResolved&&rows.Any(r=>Rules.IsResolved(r.Resolved));
                bool today=rows.Any(r=>XlsxReader.DateSerial(r.Values[9])==cutoff);
                withNotes++;
                if(today)withNotesToday++;
                if(resolved)resolvedWithNotes++;
                if(other) {
                    withoutNotes++;
                    if(today)withoutNotesToday++;
                    if(resolved)resolvedWithoutNotes++;
                }
            }
            return new RemarksSnapshot{Date=date,WithNotes=new RemarkTotals(withNotes,resolvedWithNotes),
                WithoutNotes=new RemarkTotals(withoutNotes,resolvedWithoutNotes),WithNotesToday=withNotesToday,WithoutNotesToday=withoutNotesToday};
        }

        RemarksSnapshot ReadRemarkSnapshot() {
            var item=DefinedNames().Elements(N+"definedName").FirstOrDefault(e=>(string)e.Attribute("name")==RemarksSnapshotName &&
                e.Attribute("localSheetId")==null);
            return item==null?null:ParseRemarkSnapshot(item.Value);
        }

        static RemarksSnapshot ParseRemarkSnapshot(string value) {
            string[] fields=value.Trim('"').Split('|');
            DateTime date;
            bool withBrochures=fields.Length==11&&fields[0]=="3";
            bool withDay=withBrochures||fields.Length==10&&fields[0]=="2";
            if(!(withDay||fields.Length==8&&fields[0]=="1")||!DateTime.TryParseExact(fields[1],"yyyy-MM-dd",Inv,DateTimeStyles.None,out date))return null;
            var values=new int[withDay?8:6];
            for(int i=0;i<values.Length;i++)if(!int.TryParse(fields[i+2],NumberStyles.None,Inv,out values[i]))return null;
            var snapshot=new RemarksSnapshot{Date=date,WithNotes=new RemarkTotals(values[0],values[1]),
                WithoutNotes=new RemarkTotals(values[2],values[3]),Reported=new RemarkTotals(values[4],values[5]),
                BrochureGrouping=withBrochures?fields[10]:null};
            if(withDay) {
                snapshot.WithNotesToday=values[6];snapshot.WithoutNotesToday=values[7];
                if(values[6]>snapshot.WithNotes.Total||values[7]>snapshot.WithoutNotes.Total)return null;
            }
            return snapshot.WithNotes.Valid&&snapshot.WithoutNotes.Valid&&snapshot.Reported.Valid?snapshot:null;
        }

        static bool IsRemarkHistory(XElement item) {
            string name=(string)item.Attribute("name");
            return item.Attribute("localSheetId")==null&&name!=null&&name.Length==RemarksHistoryPrefix.Length+8&&
                name.StartsWith(RemarksHistoryPrefix,StringComparison.Ordinal);
        }

        static string RemarkHistoryName(DateTime date) { return RemarksHistoryPrefix+date.ToString("yyyyMMdd",Inv); }

        static void WriteRemarkSnapshot(XElement names,string name,RemarksSnapshot snapshot) {
            names.Elements(N+"definedName").Where(e=>(string)e.Attribute("name")==name&&e.Attribute("localSheetId")==null).Remove();
            var values=new List<int>{snapshot.WithNotes.Total,snapshot.WithNotes.Resolved,snapshot.WithoutNotes.Total,
                snapshot.WithoutNotes.Resolved,snapshot.Reported.Total,snapshot.Reported.Resolved};
            bool withDay=snapshot.WithNotesToday.HasValue&&snapshot.WithoutNotesToday.HasValue;
            if(withDay) {
                values.Add(snapshot.WithNotesToday.Value);
                values.Add(snapshot.WithoutNotesToday.Value);
            }
            bool withBrochures=withDay&&snapshot.BrochureGrouping!=null;
            string version=withBrochures?"3":withDay?"2":"1";
            string value=version+"|"+snapshot.Date.ToString("yyyy-MM-dd",Inv)+"|"+string.Join("|",values.Select(n=>n.ToString(Inv)));
            if(withBrochures)value+="|"+snapshot.BrochureGrouping;
            names.Add(new XElement(N+"definedName",new XAttribute("name",name),new XAttribute("hidden",1),"\""+value+"\""));
        }

        string BrochureGrouping() {
            string rule=(options.CountBrochuresAsVolumes?"separate":"grouped")+"|"+string.Join(";",Rules.BrochureMarkers(options.BrochureSuffixes));
            using(var hash=SHA256.Create())return Convert.ToBase64String(hash.ComputeHash(Encoding.UTF8.GetBytes(rule)));
        }

        void SaveRemarkSnapshot(RemarksSnapshot snapshot) {
            var names=DefinedNames();
            if(snapshot==null) {
                names.Elements(N+"definedName").Where(e=>IsRemarkHistory(e)||
                    (string)e.Attribute("name")==RemarksSnapshotName&&e.Attribute("localSheetId")==null).Remove();
                return;
            }
            if(lastPublishedRemarks!=null&&lastPublishedRemarks.Date!=snapshot.Date)
                WriteRemarkSnapshot(names,RemarkHistoryName(lastPublishedRemarks.Date),lastPublishedRemarks);
            snapshot.BrochureGrouping=BrochureGrouping();
            WriteRemarkSnapshot(names,RemarkHistoryName(snapshot.Date),snapshot);
            WriteRemarkSnapshot(names,RemarksSnapshotName,snapshot);
        }

        static int? PublishedCount(object value) {
            string text=Text(value);
            int colon=text.LastIndexOf(':');
            if(colon>=0)text=text.Substring(colon+1);
            int number;
            return int.TryParse(Regex.Replace(text,@"\s+",""),NumberStyles.None,Inv,out number)?(int?)number:null;
        }

        RemarkTotals? PriorReportedRemarks(XDocument prior,RemarksSnapshot saved) {
            var total=At(prior,4,4);
            var resolved=At(prior,4,8);
            if(saved!=null) {
                Func<XElement,int?> manual=cell=>cell!=null&&cell.Element(N+"f")==null?PublishedCount(Value(cell)):null;
                return new RemarkTotals(manual(total)??saved.Reported.Total,manual(resolved)??saved.Reported.Resolved);
            }
            if(!XlsxReader.Normal(Value(total)).StartsWith("ВСЕГО ЗАМЕЧАНИЙ",StringComparison.Ordinal)||
               !XlsxReader.Normal(Value(resolved)).StartsWith("УСТРАНЕНО ЗАМЕЧАНИЙ",StringComparison.Ordinal))return null;
            int? all=PublishedCount(Value(total))??PublishedCount(Value(At(prior,4,7)));
            int? done=PublishedCount(Value(resolved))??PublishedCount(Value(At(prior,4,11)));
            return all.HasValue&&done.HasValue?(RemarkTotals?)new RemarkTotals(all.Value,done.Value):null;
        }

        internal static DateTime? SummaryCaptionDate(string caption) {
            var m=Regex.Match(caption??"",@"^По состоянию на .*?(\d{2}\.\d{2}\.\d{4})\s*$",RegexOptions.IgnoreCase);
            DateTime date;
            return m.Success&&DateTime.TryParseExact(m.Groups[1].Value,"dd.MM.yyyy",Inv,DateTimeStyles.None,out date)?(DateTime?)date:null;
        }

        DateTime? PreviousReportDate(XDocument previous) {
            var caption=SummaryCaptionDate(Text(Value(At(previous,2,1))));
            if(caption.HasValue)return caption;
            string referencePath=PathFor("Справка по томам");
            if(referencePath==null)return null;
            var reference=Xml(referencePath);
            int helper=HelperStart(reference);
            double? serial=helper>0?XlsxReader.DateSerial(Value(At(reference,1,helper+1))):null;
            return serial.HasValue?(DateTime?)DateTime.FromOADate(serial.Value):null;
        }

        Tuple<DateTime,int> LastDatedRemarkTotal(Func<DateTime,bool> eligible) {
            var stats=PreviousReport("Стат. по зам.");
            if(stats==null||!Is(XlsxReader.Normal(Value(At(stats,4,11))),"ПРОВЕРЕННЫХ ТОМОВ С ЗАМЕЧАНИЯМИ"))return null;
            foreach(var day in ReadPublishedRows(stats,6).OrderByDescending(pair=>pair.Key)) {
                var date=DateTime.FromOADate(day.Key);
                if(!eligible(date))continue;
                int? total=PublishedCount(Value(ReportCell(day.Value[0],11)));
                if(total.HasValue)return Tuple.Create(date,total.Value);
            }
            return null;
        }

        void PrepareRemarksCarry(string firstFile,string mainName,string tracked,DateTime asOf,Action<int,string> progress,
            System.Threading.CancellationToken token) {
            if(options.KeepLegacyReport)return;
            bool trackedSource=tracked!=null&&Is(previousSummaryName,tracked);
            if(!trackedSource)DefinedNames().Elements(N+"definedName").Where(IsRemarkHistory).Remove();
            var latest=trackedSource?ReadRemarkSnapshot():null;
            lastPublishedRemarks=latest;
            if(latest==null&&!options.CarryForwardRemarks)return;
            string path=PathFor(summaryTab);
            var prior=path==null?null:Xml(path);
            var reported=PriorReportedRemarks(prior,latest);
            if(latest!=null&&reported.HasValue&&reported.Value.Valid)latest.Reported=reported.Value;
            if(!options.CarryForwardRemarks)return;

            var boundary=options.CarryForwardBefore;
            Func<DateTime,bool> eligible=day=>day<=asOf&&(!boundary.HasValue||day<boundary.Value.Date);
            var saved=latest;
            var date=saved==null?(prior==null?null:PreviousReportDate(prior)):(DateTime?)saved.Date;
            bool found=date.HasValue&&eligible(date.Value)&&reported.HasValue&&reported.Value.Valid;
            if(boundary.HasValue&&trackedSource) {
                var older=DefinedNames().Elements(N+"definedName").Where(IsRemarkHistory)
                    .Select(e=>ParseRemarkSnapshot(e.Value)).Where(value=>value!=null&&eligible(value.Date))
                    .OrderByDescending(value=>value.Date).FirstOrDefault();
                if(older!=null&&(!found||older.Date>date.Value)) {
                    saved=older;
                    date=older.Date;
                    reported=older.Reported;
                    found=true;
                }
            }
            var datedTotal=!found&&boundary.HasValue?LastDatedRemarkTotal(eligible):null;
            if(datedTotal!=null) {
                saved=null;
                date=datedTotal.Item1;
            } else if(!found) {
                progress(45,"Предыдущие итоги замечаний на подходящую дату не найдены. Итоги рассчитаны по реестру.");
                return;
            }
            bool regrouped=saved!=null&&saved.BrochureGrouping!=BrochureGrouping();
            if(saved==null||regrouped||date.Value==asOf.Date&&!saved.Today(options.NotesCount).HasValue) {
                // Missing baselines and grouping changes need the old register under the current rules.
                var original=MergeEngine.Collect(new[]{firstFile},mainName,date.Value,(n,s)=>{},token,
                    new MergeOptions{RecalculateHistory=true,KeepLegacyColumns=options.KeepLegacyColumns,
                        CountBrochuresAsVolumes=options.CountBrochuresAsVolumes,BrochureSuffixes=options.BrochureSuffixes},true);
                var groups=Enumerable.Range(0,original.Rows.Count).GroupBy(i=>original.VolumeKeys[i],StringComparer.Ordinal);
                var baseline=CountRemarkSnapshot(original,groups,date.Value,true);
                if(saved==null||regrouped)saved=baseline;
                else {
                    saved.WithNotesToday=baseline.WithNotesToday;
                    saved.WithoutNotesToday=baseline.WithoutNotesToday;
                }
            }
            if(datedTotal!=null) {
                reported=new RemarkTotals(datedTotal.Item2,saved.Actual(options.NotesCount).Resolved);
                if(!reported.Value.Valid) {
                    progress(45,"Сохранённое число томов с замечаниями меньше числа устранённых по реестру. Итоги рассчитаны по реестру.");
                    return;
                }
                progress(45,"Перенесено опубликованное число томов с замечаниями за "+date.Value.ToString("dd.MM.yyyy",Inv)+
                    ". Устранённые замечания рассчитаны по реестру.");
            } else progress(45,"Перенос итогов замечаний из свода на "+date.Value.ToString("dd.MM.yyyy",Inv)+".");
            saved.Reported=reported.Value;
            previousRemarks=saved;
        }

        List<string> sharedStrings;
        object Value(XElement cell) {
            if(cell==null)return null;
            if(sharedStrings==null)sharedStrings=entries.ContainsKey("xl/sharedStrings.xml")?Xml("xl/sharedStrings.xml").Root.Elements(N+"si").Select(e=>string.Concat(e.Descendants(N+"t").Select(t=>t.Value))).ToList():new List<string>();
            string type=(string)cell.Attribute("t"),raw=(string)cell.Element(N+"v");
            if(type=="inlineStr")return string.Concat(cell.Descendants(N+"t").Select(t=>t.Value));
            int id;if(type=="s"&&int.TryParse(raw,out id)&&id>=0&&id<sharedStrings.Count)return sharedStrings[id];
            double n;if(type!="str"&&type!="e"&&double.TryParse(raw,NumberStyles.Float,Inv,out n))return n;
            return raw;
        }
        static XElement At(XDocument sheet,int row,int col) {return sheet==null?null:sheet.Root.Element(N+"sheetData").Elements(N+"row").Where(e=>(int)e.Attribute("r")==row).Elements(N+"c").FirstOrDefault(e=>Column((string)e.Attribute("r"))==col);}
        int StyleAt(XDocument sheet,int row,int col,int fallback) {var c=At(sheet,row,col);return c==null?fallback:(int?)c.Attribute("s")??fallback;}
        void RemoveLegacyHelpers(XDocument main,int first) {
            int last=first+6;
            main.Root.Element(N+"sheetData").Elements(N+"row").Elements(N+"c").Where(e=>Column((string)e.Attribute("r"))>=first&&Column((string)e.Attribute("r"))<=last).Remove();
            var cols=main.Root.Element(N+"cols");if(cols==null)return;
            foreach(var c in cols.Elements().Where(e=>(int)e.Attribute("max")>=first&&(int)e.Attribute("min")<=last).ToList()) {
                int min=(int)c.Attribute("min"),max=(int)c.Attribute("max");
                if(max>last){var tail=new XElement(c);tail.SetAttributeValue("min",last+1);c.AddAfterSelf(tail);}
                if(min<first)c.SetAttributeValue("max",first-1);else c.Remove();
            }
        }
        int SummaryStyle(int font,int fill,int num,int border,bool left) {
            int id=AddStyle(font,fill,num,true);var xf=styles.Root.Element(N+"cellXfs").Elements().Last();
            xf.SetAttributeValue("borderId",border);xf.SetAttributeValue("applyBorder",1);xf.Element(N+"alignment").SetAttributeValue("horizontal",left?"left":"center");return id;
        }
        int[] SummaryStyles() {
            var fonts=styles.Root.Element(N+"fonts");int font=fonts.Elements().Count();
            fonts.Add(new XElement(N+"font",new XElement(N+"b"),new XElement(N+"sz",new XAttribute("val",10)),new XElement(N+"name",new XAttribute("val","Times New Roman")),new XElement(N+"color",new XAttribute("rgb","FF000000"))));fonts.SetAttributeValue("count",font+1);
            var fills=styles.Root.Element(N+"fills");int green=fills.Elements().Count();
            foreach(string rgb in new[]{"FFDAF2D0","FFFBE2D5"})fills.Add(new XElement(N+"fill",new XElement(N+"patternFill",new XAttribute("patternType","solid"),new XElement(N+"fgColor",new XAttribute("rgb",rgb)),new XElement(N+"bgColor",new XAttribute("indexed",64)))));
            fills.SetAttributeValue("count",green+2);var borders=styles.Root.Element(N+"borders");int border=borders.Elements().Count();
            borders.Add(new XElement(N+"border",new[]{"left","right","top","bottom"}.Select(v=>new XElement(N+v,new XAttribute("style","thin"),new XElement(N+"color",new XAttribute("rgb","FF000000")))),new XElement(N+"diagonal")));borders.SetAttributeValue("count",border+1);
            return new[]{SummaryStyle(font,0,0,border,true),SummaryStyle(font,0,1,border,false),SummaryStyle(font,green,0,border,true),SummaryStyle(font,green,1,border,false),SummaryStyle(font,green+1,0,border,true),SummaryStyle(font,green+1,1,border,false),SummaryStyle(font,0,14,0,false),SummaryStyle(font,0,20,0,false),SummaryStyle(font,0,0,0,true),SummaryStyle(font,0,1,0,false)};
        }
        static string LocalRange(int col,int first,int last) {string c=MergeEngine.ExcelColumn(col);return "$"+c+"$"+first+":$"+c+"$"+last;}
        static string MainCell(string name,string col,int row) {return "'"+name.Replace("'","''")+"'!"+col+row;}
        static string GroupCells(int col,IEnumerable<int> indices) {
            var rows=indices.Select(i=>i+7).OrderBy(i=>i).ToList();var ranges=new List<string>();string c="$"+MergeEngine.ExcelColumn(col)+"$";
            for(int n=0;n<rows.Count;n++){int first=rows[n],last=first;while(n+1<rows.Count&&rows[n+1]==last+1){last=rows[++n];}ranges.Add(c+first+(last==first?"":":"+c+last));}return string.Join(",",ranges);
        }
        // The largest value of a field over the records of a volume. A volume of more than 60 records is found by its key in a range,
        // so the formula stays within the 255 arguments and 8192 characters of Excel.
        static string GroupMax(int h,int rn,int col,List<int> indices) {
            if(indices.Count<=60)return "MAX("+GroupCells(col,indices)+")";
            int last=indices.Max()+7;return "_xlfn.AGGREGATE(14,6,"+LocalRange(col,7,last)+"/("+LocalRange(h+28,7,last)+"="+MergeEngine.ExcelColumn(h+12)+rn+"),1)";
        }
        static string GroupCount(int h,int rn,int col,List<int> indices) {
            if(indices.Count<=60)return "COUNT("+GroupCells(col,indices)+")";
            int last=indices.Max()+7;return "SUMPRODUCT(("+LocalRange(h+28,7,last)+"="+MergeEngine.ExcelColumn(h+12)+rn+")*ISNUMBER("+LocalRange(col,7,last)+"))";
        }
        // Excel limits a text constant in a formula to 255 characters.
        static string Literal(string s) {
            s=s??"";var parts=new List<string>();
            for(int i=0;i<s.Length;i+=200)parts.Add("\""+s.Substring(i,Math.Min(200,s.Length-i)).Replace("\"","\"\"")+"\"");
            return parts.Count==0?"\"\"":string.Join("&",parts);
        }
        // Keep single box identifiers and simple lists live in Excel. The parsed template also
        // handles mixed lists and ranges such as "45-47, 1А" while the cell text remains the same.
        static string BoxListFormula(string box,string normal,string item,string numbers,string savedText,string savedList) {
            string listPositions="ROW($A$1:INDEX($A:$A,LEN("+normal+")))";
            string listChars="MID("+normal+","+listPositions+",1)",tokenStart="MID(\",\"&"+normal+","+listPositions+",1)=\",\"";
            string validList="AND(SUMPRODUCT(--("+tokenStart+"),--ISERROR(FIND("+listChars+",\"123456789\")))=0"+
                ",SUMPRODUCT(--ISERROR(FIND("+listChars+","+Literal(Rules.BoxCharacters+",")+")))=0"+
                ",ISERROR(FIND(\"..\","+normal+")),ISERROR(FIND(\".,\","+normal+")),RIGHT("+normal+",1)<>\".\")";
            string list="IF("+validList+",SUBSTITUTE("+item+"&SUBSTITUTE("+normal+",\",\","+item+")&\";\","+item+"&\";\",\";\"),\"\")";
            string first="LEFT("+normal+",FIND(\"-\","+normal+")-1)",last="MID("+normal+",FIND(\"-\","+normal+")+1,9)";
            string from="FIND(\";\"&"+first+"&\";\","+numbers+")",to="FIND(\";\"&"+last+"&\";\","+numbers+")";
            string range="IFERROR(IF(AND("+to+">="+from+","+last+"-"+first+"<"+Rules.MaxBoxesInCell+"),SUBSTITUTE(MID("+numbers+","+from+","+to+"-"+from+"+LEN("+last+")+1),\";\","+item+")&\";\",\"\"),\"\")";
            string length=Rules.MaxBoxIdLength.ToString(Inv);
            string positions="ROW($A$1:$A$"+length+")";
            string chars="MID("+normal+","+positions+",1)";
            string dot="FIND(\".\","+normal+"&\".\")",baseNumber="LEFT("+normal+","+dot+"-1)",tail="MID("+normal+","+dot+"+1,"+length+")";
            string basePositions="ROW($A$1:$A$6)",baseChars="MID("+baseNumber+","+basePositions+",1)";
            string integerAlias="AND("+tail+"<>\"\",SUBSTITUTE("+tail+",\"0\",\"\")=\"\",SUMPRODUCT(--("+basePositions+"<=LEN("+baseNumber+")),--ISERROR(FIND("+baseChars+",\"0123456789\")))=0)";
            string valid="AND(ISNUMBER(FIND(LEFT("+normal+",1),\"123456789\")),LEN("+normal+")<="+length+
                ",RIGHT("+normal+",1)<>\".\",ISERROR(FIND(\"..\","+normal+")),SUMPRODUCT(--("+positions+"<=LEN("+normal+")),--ISERROR(FIND("+chars+","+Literal(Rules.BoxCharacters)+")))=0"+
                ",OR(LEN("+normal+")<7,SUMPRODUCT(--ISERROR(FIND(MID("+normal+",ROW($A$1:$A$7),1),\"0123456789\")))>0))";
            string single="IF("+valid+","+item+"&IF("+integerAlias+","+baseNumber+","+normal+")&\";\",\"\")";
            string live="IF("+normal+"=\"\",\"\",IF(ISERROR(FIND(\"-\","+normal+")),IF(ISERROR(FIND(\",\","+normal+")),"+single+","+list+"),IF(ISERROR(FIND(\",\","+normal+")),"+range+",\"\")))";
            return "IF("+BoxCellText(box)+"="+savedText+",SUBSTITUTE("+savedList+",\"@\","+item+"),"+live+")";
        }
        static string BoxCellText(string box) {
            // Excel displays numeric cells using its locale, but commas in text remain list separators.
            return "IF(ISNUMBER("+box+"),SUBSTITUTE("+box+"&\"\",MID(1/2,2,1),\".\"),"+Rules.ExcelText(box)+")";
        }
        static string BoxNormalFormula(string box) {
            string f="\",\"&UPPER("+BoxCellText(box)+")";
            foreach(var pair in Rules.BoxSigns)f="SUBSTITUTE("+f+","+Literal(pair[0])+","+Literal(pair[1])+")";
            // Remove leading zeros from the base numbers, including the endpoints of ranges.
            for(int i=0;i<6;i++)f="SUBSTITUTE(SUBSTITUTE("+f+",\",0\",\",\"),\"-0\",\"-\")";
            return "REPLACE("+f+",1,1,\"\")";
        }
        static string BoxNormal(object value) {
            return Regex.Replace(","+Rules.BoxNormal(value),@"(?<=[,-])0{1,6}","").Substring(1);
        }
        // A new <mergeCells> goes after the elements that the worksheet schema puts before it (an autoFilter of the user, for example).
        static XElement MergeCells(XDocument doc) {
            var merges=doc.Root.Element(N+"mergeCells");if(merges!=null)return merges;merges=new XElement(N+"mergeCells");
            var before=new[]{"sheetData","sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter","sortState","dataConsolidate","customSheetViews"};
            doc.Root.Elements().Last(e=>e.Name.Namespace==N&&before.Contains(e.Name.LocalName)).AddAfterSelf(merges);return merges;
        }
        // <dimension> is optional in a sheet made by another program; it goes after <sheetPr>.
        static XElement Dimension(XDocument doc) {
            var dimension=doc.Root.Element(N+"dimension");if(dimension!=null)return dimension;dimension=new XElement(N+"dimension");
            var sheetPr=doc.Root.Element(N+"sheetPr");if(sheetPr!=null)sheetPr.AddAfterSelf(dimension);else doc.Root.AddFirst(dimension);return dimension;
        }
        static void MergeTitle(XDocument doc,int row,int end) {
            var merges=MergeCells(doc);
            merges.Elements().Where(e=>((string)e.Attribute("ref")??"").StartsWith("A"+row+":",StringComparison.Ordinal)).Remove();
            if(end>1)merges.Add(new XElement(N+"mergeCell",new XAttribute("ref","A"+row+":"+MergeEngine.ExcelColumn(end)+row)));
            merges.SetAttributeValue("count",merges.Elements().Count());
        }
        void WriteCurrentSummary(string name,MergeResult result,DateTime asOf,List<int> rowNumbers,List<List<string>> keys,List<double?> dates,List<int> issues,List<int> checked_,string reportFileName,string firstFile,System.Threading.CancellationToken token) {
            string oldPath=PathFor(summaryTab);XDocument previous=oldPath==null?null:Xml(oldPath);
            int? stage=ReportStage(previous,reportFileName,firstFile);
            bool reference=previous!=null&&XlsxReader.Normal(Value(At(previous,7,1))).Contains("ПОЛУЧЕНО КОРОБ")&&XlsxReader.Normal(Value(At(previous,8,1))).Contains("ТОМОВ ПО АКТУ");
            bool formatted=previous!=null&&previous.Root.Element(N+"sheetData").Elements(N+"row").Where(r=>(int)r.Attribute("r")<=10).Any(r=>
                XlsxReader.Normal(Value(r.Elements(N+"c").FirstOrDefault(c=>Column((string)c.Attribute("r"))==1)))=="ЭТАП"&&
                XlsxReader.Normal(Value(r.Elements(N+"c").FirstOrDefault(c=>Column((string)c.Attribute("r"))==2))).Contains("ДАТА"));
            // The dates of an old «Свод» are its columns. A date after the report date without checks is not a day of the recreated reports:
            // the next build would not have it.
            var calendar=new List<double>();
            if(reference)foreach(var cell in previous.Root.Element(N+"sheetData").Elements(N+"row").Where(e=>(int)e.Attribute("r")==5).Elements(N+"c").OrderBy(e=>Column((string)e.Attribute("r")))) {
                if(Column((string)cell.Attribute("r"))<2)continue;double? d=XlsxReader.DateSerial(Value(cell));if(d.HasValue&&(options.KeepLegacyReport||d.Value<=asOf.ToOADate()||dates.Contains(d.Value)))calendar.Add(d.Value);
            }
            if(calendar.Count==0)calendar.AddRange(result.Dates.Where(d=>d.DayOfWeek!=DayOfWeek.Saturday&&d.DayOfWeek!=DayOfWeek.Sunday||d.Date==asOf.Date||dates.Contains(d.ToOADate())).Select(d=>d.ToOADate()));
            if(!calendar.Contains(asOf.ToOADate()))calendar.Add(asOf.ToOADate());calendar=reference?calendar.Distinct().ToList():calendar.Distinct().OrderBy(d=>d).ToList();
            int end=calendar.Count+1,oldHelper=HelperStart(previous);
            int templateEnd=previous==null?0:previous.Root.Element(N+"sheetData").Elements(N+"row").Elements(N+"c").Where(c=>c.Element(N+"v")!=null||c.Element(N+"f")!=null||c.Element(N+"is")!=null)
                .Select(c=>Column((string)c.Attribute("r"))).Where(c=>oldHelper==0||c<oldHelper).DefaultIfEmpty(0).Max();
            // Calculation columns start to the right of every date column and every filled cell of the summary.
            referenceLayout=PrepareReference(result,dates,issues,asOf,Math.Max(end,templateEnd)+3);
            ResolveBoxAssignments(result,asOf,token);
            int h=referenceLayout.Helper,last=result.Rows.Count+6,vh=h+12;
            var g=new Grid();var defaults=SummaryStyles();
            int label=reference?StyleAt(previous,7,1,defaults[0]):defaults[0],number=reference?StyleAt(previous,7,2,defaults[1]):defaults[1];
            int greenLabel=reference?StyleAt(previous,9,1,defaults[2]):defaults[2],greenNumber=reference?StyleAt(previous,9,2,defaults[3]):defaults[3];
            int orangeLabel=reference?StyleAt(previous,11,1,defaults[4]):defaults[4],orangeNumber=reference?StyleAt(previous,11,2,defaults[5]):defaults[5];
            int oldReportEnd=oldHelper>0?Convert.ToInt32(Value(At(previous,1,oldHelper+2))??49,Inv):49;
            int generatedTo=Math.Max(end,7);
            if(reference)foreach(var row in previous.Root.Element(N+"sheetData").Elements(N+"row")) {
                int rn=(int)row.Attribute("r");double height;if(double.TryParse((string)row.Attribute("ht"),NumberStyles.Float,Inv,out height))g.Heights[rn]=height;
                g.Templates[rn]=new XElement(row);
                foreach(var c in row.Elements(N+"c")) {int col=Column((string)c.Attribute("r"));if(oldHelper>0&&col>=oldHelper&&col<=oldHelper+36)continue;if(rn>=20&&rn<=49&&col<=generatedTo)continue;
                    if((oldHelper>0||referenceLayout.OldHelper>0)&&rn>=50&&rn<=Math.Max(oldReportEnd,referenceLayout.OldHelper>0?Convert.ToInt32(Value(At(referenceLayout.Previous,1,referenceLayout.OldHelper+2))??49,Inv):49)&&col<=7)continue;
                    if(!g.Rows.ContainsKey(rn))g.Rows[rn]=new SortedDictionary<int,XElement>();g.Rows[rn][col]=new XElement(c);
                }
            }
            if(!reference) {g.Set(1,1,"СВОДНАЯ ТАБЛИЦА ПО РЕЗУЛЬТАТАМ ПРОВЕРКИ ДОКУМЕНТАЦИИ",defaults[8]);g.Heights[1]=30;g.Set(4,1,"Кол-во дней проверки:",defaults[8]);g.Set(5,1,"По состоянию на:",defaults[8]);}
            g.Set(1,h,CalculationMarker,bodyStyle);g.Set(1,h+1,asOf.ToOADate(),dateStyle);
            string[] helperNames={"Ключ короба","Проверяющий для статистики","Считается томом","Файл проверен","Дата для статистики","Есть замечания","Запись дня тома","Новый проверяющий","Вид документации","Проверяющий","Строка основного листа","Имя файла"};
            for(int k=0;k<helperNames.Length;k++)g.Set(6,h+k,helperNames[k],bodyStyle);g.Set(6,h+49,"Отмечено устранение",bodyStyle);g.Set(6,h+50,"Замечания тома устранены",bodyStyle);g.Set(6,h+25,"Новый короб",bodyStyle);g.Set(6,h+30,"Номер короба без слов",bodyStyle);g.Set(6,h+48,"Начало ключа короба",bodyStyle);
            // Box numbers 1-1000 in one cell: a range "45-48" is cut out of it.
            string numbers="$"+MergeEngine.ExcelColumn(h+30)+"$2";g.Set(2,h+30,";"+string.Join(";",Enumerable.Range(1,1000))+";",bodyStyle);
            g.Set(6,h+SavedBoxText,"Номер короба при сборке",bodyStyle);g.Set(6,h+SavedBoxList,"Короба, прочитанные при сборке",bodyStyle);
            string yr=LocalRange(h+4,7,last),nameTable=NamesRange(h),rawNames=LocalRange(h+9,7,last),boxLists=LocalRange(h,7,last);
            string knownNames=LocalRange(h+45,7,Math.Max(7,referenceLayout.NameTable.Count+6)),knownBoxes=referenceLayout.BoxCount>0?LocalRange(h+44,referenceLayout.ManifestStart,referenceLayout.BoxEnd):LocalRange(h+44,4,4);
            var volumeKeys=result.VolumeKeys;
            var estimateFiles=result.Rows.Select(r=>Text(r.Values[1]).IndexOf(EstimateSection,StringComparison.OrdinalIgnoreCase)>=0).ToArray();
            g.Set(6,h+EstimateFile,"Файл сметного раздела",bodyStyle);
            g.Set(6,h+EstimateVolume,EstimateVolumeHeader,bodyStyle);
            string validKinds=string.Join(",",Rules.DocumentationKinds.Select(Literal));
            for(int i=0;i<result.Rows.Count;i++) {
                int rn=i+7,mr=rowNumbers[i];var row=result.Rows[i];string x=MergeEngine.ExcelColumn(h+3)+rn,rawRef=MergeEngine.ExcelColumn(h+9)+rn;
                string kind=MainCell(name,"K",mr),box=MainCell(name,"L",mr),who=MainCell(name,"I",mr),file=MainCell(name,"C",mr),date=MainCell(name,"J",mr);
                g.Set(rn,h+EstimateFile,estimateFiles[i]?1:0,intStyle,
                    "IF(ISNUMBER(SEARCH("+Literal(EstimateSection)+","+MainCell(name,"B",mr)+")),1,0)");
                string normal=MergeEngine.ExcelColumn(h+30)+rn,item=MergeEngine.ExcelColumn(h+48)+rn,kindRef=MergeEngine.ExcelColumn(h+8)+rn;
                g.Set(rn,h+30,BoxNormal(row.Values[11]),bodyStyle,BoxNormalFormula(box));
                string inferredKind=Literal(";"+Rules.Kind(Rules.BoxKind(null,row.Values[2]))+"|");
                g.Set(rn,h+48,";"+Rules.Kind(Rules.BoxKind(row.Values[10],row.Values[2]))+"|",bodyStyle,
                    "IF("+kindRef+"=\"\","+inferredKind+",\";\"&"+kindRef+"&\"|\")");
                g.Set(rn,h+SavedBoxText,Rules.CleanName(row.Values[11]),bodyStyle);
                string savedList=keys[i].Count==0?"":string.Concat(keys[i].Select(k=>"@"+k.Substring(k.IndexOf('|')+1)))+";";
                g.Set(rn,h+SavedBoxList,savedList,bodyStyle);
                g.Set(rn,h,Rules.BoxList(keys[i]),bodyStyle,BoxListFormula(box,normal,item,numbers,MergeEngine.ExcelColumn(h+SavedBoxText)+rn,MergeEngine.ExcelColumn(h+SavedBoxList)+rn));
                g.Set(rn,h+1,StatKeyOfRaw(row.Values[8]),bodyStyle,"IF("+rawRef+"=\"\",\"\",IFERROR(VLOOKUP("+Exact(rawRef)+","+nameTable+",3,FALSE),"+rawRef+"))");
                g.Set(rn,h+3,checked_[i],intStyle,"IF(AND("+file+"<>\"\",LEN("+Rules.ExcelText(who)+")>0),1,0)");
                g.Set(rn,h+4,dates[i].HasValue?(object)dates[i].Value:"",dateStyle,"IF(AND("+x+"=1,ISNUMBER("+date+"),"+date+">=36526,"+date+"<109575),INT("+date+"),\"\")");
                string marks=MainCell(name,mainColumns.Letter(13),mr)+":"+mainColumns.Letter(18)+mr;
                string normalizedMarks=MergeEngine.ExcelColumn(h+31)+rn+":"+MergeEngine.ExcelColumn(h+36)+rn;
                g.Set(rn,h+5,issues[i],intStyle,"IF(OR(COUNTIF("+normalizedMarks+",1)>0,LEN("+Rules.ExcelText(MainCell(name,mainColumns.Letter(19),mr))+")>0"+(options.NotesCount?",LEN("+Rules.ExcelText(MainCell(name,mainColumns.Letter(20),mr))+")>0":"")+"),1,0)");
                // A mark in «Замечания устранены» (anything but empty, 0 or «нет»); mirrors Rules.IsResolved.
                string resolvedCell=resolvedColumn>0?MainCell(name,MergeEngine.ExcelColumn(resolvedColumn),mr):"\"\"";
                g.Set(rn,h+49,resolvedColumn>0&&Rules.IsResolved(row.Resolved)?1:0,intStyle,Rules.ResolvedFormula(resolvedCell));
                // Reviewers and boxes typed in the main sheet after the build: the first row of each that the reference sheet does not list yet.
                string boxRef=MergeEngine.ExcelColumn(h)+rn;
                g.Set(rn,h+7,0,intStyle,"IF("+rawRef+"=\"\",0,IF(COUNTIF("+knownNames+","+Exact(rawRef)+")>0,0,IF(MATCH("+Exact(rawRef)+","+rawNames+",0)="+(i+1)+",1,0)))");
                g.Set(rn,h+25,0,intStyle,"IF(OR("+boxRef+"=\"\",LEN("+boxRef+")-LEN(SUBSTITUTE("+boxRef+",\";\",\"\"))<>2),0,IF(COUNTIF("+knownBoxes+","+boxRef+")>0,0,IF(MATCH("+boxRef+","+boxLists+",0)="+(i+1)+",1,0)))");
                g.Set(rn,h+28,volumeKeys[i],bodyStyle);
                // A filled S or T field is one remark, however many items its text has; T is not a remark when the option says so.
                for(int t=0;t<2;t++){string source=MainCell(name,mainColumns.Letter(19+t),mr);bool remark=t==0||options.NotesCount;g.Set(rn,h+23+t,remark&&Text(row.Values[18+t])!=""?1:0,intStyle,remark?"IF(LEN("+Rules.ExcelText(source)+")>0,1,0)":null);}
                for(int t=0;t<6;t++)g.Set(rn,h+31+t,Rules.IsRemarkMark(row.Values[12+t])?1:0,intStyle,Rules.RemarkMarkFormula(MainCell(name,mainColumns.Letter(13+t),mr)));
                // The file name is cached as the cell holds it: with its spaces, and a number stays a number.
                string kindMatch="MATCH("+Exact(Rules.ExcelText(kind))+",{"+validKinds+"},0)";
                g.Set(rn,h+8,Rules.DocumentationKind(row.Values[10]),bodyStyle,"IFERROR(CHOOSE("+kindMatch+","+validKinds+"),\"\")");
                g.Set(rn,h+9,Rules.CleanName(row.Values[8]),bodyStyle,Rules.ExcelText(who));g.Set(rn,h+10,mr,intStyle);g.Set(rn,h+11,row.Values[2] is double||row.Values[2] is string?row.Values[2]:Text(row.Values[2]),bodyStyle,"IF("+file+"=\"\",\"\","+file+")");
            }
            WriteVolumeBoxUnions(g,h);
            var volumes=referenceLayout.VolumeGroups;
            var volumeDates=new List<double?>();var volumeIssues=new List<int>();var counted=new List<bool>();var typeCounts=new List<int[]>();
            g.Set(6,vh,"Том (фрагменты и ИУЛ объединены)",bodyStyle);g.Set(6,vh+1,"Первая проверка тома",bodyStyle);g.Set(6,vh+2,"Есть замечания в томе",bodyStyle);
            string[] typeNames={"Несоответствие наименования тома","Несоответствие шифра тома","Несоответствие количества страниц","Отсутствуют подписи или печати на титуле","Несоответствие контрольной суммы в ИУЛ","Отсутствуют подписи в таблице ИУЛ","Текстовые замечания в описи","Текстовые дополнительные замечания"};
            for(int t=0;t<8;t++)g.Set(6,vh+3+t,typeNames[t],bodyStyle);
            for(int j=0;j<volumes.Count;j++) {
                // A group made only of ИУЛ is not a volume: its files and remarks are counted, the volume is not.
                int rn=j+7;var indices=volumes[j];var record=referenceLayout.Volumes[j];double? d=record.Date;int issue=record.Issue;bool isVolume=record.IsVolume;
                record.Estimate=indices.Any(i=>estimateFiles[i]);
                g.Set(rn,h+EstimateVolume,record.Estimate?1:0,intStyle,GroupMax(h,rn,h+EstimateFile,indices));
                volumeDates.Add(d);volumeIssues.Add(issue);counted.Add(isVolume);var counts=new int[8];typeCounts.Add(counts);
                g.Set(rn,vh,volumeKeys[indices[0]],bodyStyle);g.Set(rn,vh+1,d.HasValue?(object)d.Value:"",dateStyle,"IF("+GroupCount(h,rn,h+4,indices)+"="+indices.Count+","+GroupMax(h,rn,h+4,indices)+",\"\")");g.Set(rn,vh+2,issue,intStyle,GroupMax(h,rn,h+5,indices));g.Set(rn,h+2,isVolume?1:0,intStyle);
                // Remarks of the volume are resolved when any of its parts (the volume, a fragment or its ИУЛ) is marked in «Замечания устранены».
                record.Resolved=issue==1&&resolvedColumn>0&&indices.Any(i=>Rules.IsResolved(result.Rows[i].Resolved))?1:0;
                string marked=GroupMax(h,rn,h+49,indices);if(marked.Length>8192)throw new System.IO.InvalidDataException("Слишком много фрагментов в одном томе для формулы Excel: "+volumeKeys[indices[0]]);
                g.Set(rn,h+50,record.Resolved,intStyle,"IF(AND("+MergeEngine.ExcelColumn(vh+2)+rn+"=1,"+marked+"=1),1,0)");
                // Every type counts once per volume: a mark M:R or a filled field S:T in any of its parts.
                for(int t=0;t<8;t++) {
                    int col=t<6?12+t:18+t-6;counts[t]=t==7&&!options.NotesCount?0:indices.Any(i=>t<6?Text(result.Rows[i].Values[col])=="1":Text(result.Rows[i].Values[col])!="")?1:0;
                    string f=GroupMax(h,rn,t<6?h+31+t:h+23+t-6,indices);
                    if(f.Length>8192)throw new System.IO.InvalidDataException("Слишком много фрагментов в одном томе для формулы Excel: "+volumeKeys[indices[0]]);
                    g.Set(rn,vh+3+t,counts[t],intStyle,f);
                }
                ReferenceVolume(g,h,rn,j,indices);
            }
            int vlast=volumes.Count+6;
            string xr=LocalRange(h+3,7,last),zr=LocalRange(h+5,7,last),cr=LocalRange(h+11,7,last),vdr=LocalRange(vh+1,7,vlast),vir=LocalRange(vh+2,7,vlast),isv=","+LocalRange(h+2,7,vlast)+",1";
            if(!options.KeepLegacyReport) {
                WriteReference(g,h,1);
                WriteRecreatedReports(result,calendar,asOf,dates,issues,typeCounts,stage??1,previous);
                return;
            }
            if(formatted) {
                WriteReference(g,h,previous.Root.Element(N+"sheetData").Elements(N+"row").Select(r=>(int)r.Attribute("r")).DefaultIfEmpty(1).Max());
                RefreshFormattedSummary(previous,h,last,vlast);
                SplitFormattedReport(previous,stage);
                return;
            }
            g.Set(20,1,"СТАТИСТИКА ПО ОСНОВНОМУ ЛИСТУ",defaults[8]);g.Heights[20]=24;
            g.Set(21,1,"Показатель",greenLabel);g.Set(22,1,"Файлов в реестре",label);g.Set(23,1,"Проверено файлов нарастающим итогом",greenLabel);g.Set(24,1,"Проверено томов (фрагменты и ИУЛ объединены)",greenLabel);g.Set(25,1,"Проверенных файлов с замечаниями",label);g.Set(26,1,"Проверенных томов с замечаниями",label);g.Set(27,1,"Впервые проверено файлов за сутки",label);g.Set(28,1,"Впервые проверено томов за сутки",label);
            g.Set(30,1,"КОЛИЧЕСТВО ЗАМЕЧАНИЙ ПО ТИПАМ",defaults[8]);g.Heights[30]=24;g.Set(31,1,"Тип замечания",greenLabel);
            for(int t=0;t<8;t++)g.Set(32+t,1,typeNames[t],label);g.Set(40,1,"Всего отметок и текстовых замечаний",greenLabel);g.Set(41,1,"Томов с любыми замечаниями",orangeLabel);
            g.Set(42,1,"Замечания считаются по томам: отметка "+mainColumns.Marks+" или заполненное поле "+(options.NotesCount?mainColumns.Notes:mainColumns.Letter(19))+" в любой части тома — одно замечание этого типа. ИУЛ без основного файла томом не считается.",noteStyle);g.Heights[42]=32;
            for(int i=0;i<calendar.Count;i++) {
                int c=i+2;double serial=calendar[i];string cs=MergeEngine.ExcelColumn(c),d=cs+"$5",criteria=",\">0\","+yr+",\"<=\"&"+d,vc=",\">0\","+vdr+",\"<=\"&"+d;bool future=serial>asOf.ToOADate();
                g.Set(21,c,serial,StyleAt(previous,5,c,defaults[6]));g.Set(31,c,serial,StyleAt(previous,5,c,defaults[6]));
                Func<int,bool> done=j=>counted[j]&&volumeDates[j].HasValue&&volumeDates[j].Value<=serial;
                int reviewed=dates.Count(v=>v.HasValue&&v.Value<=serial),vcount=Enumerable.Range(0,volumes.Count).Count(done),fileIssue=dates.Select((v,j)=>new{v,j}).Count(v=>v.v.HasValue&&v.v.Value<=serial&&issues[v.j]==1),volIssue=Enumerable.Range(0,volumes.Count).Count(j=>done(j)&&volumeIssues[j]==1);
                string guard="IF("+d+">$"+MergeEngine.ExcelColumn(h+1)+"$1,\"\",";
                Action<int,int,string,int> set=(r,value,formula,style)=>g.Set(r,c,future?(object)"":value,style,guard+formula+")");
                set(22,result.Documents,"COUNTA("+cr+")",number);set(23,reviewed,"COUNTIFS("+xr+",1,"+yr+criteria+")",greenNumber);set(24,vcount,"COUNTIFS("+vdr+vc+isv+")",greenNumber);set(25,fileIssue,"COUNTIFS("+xr+",1,"+yr+criteria+","+zr+",1)",number);set(26,volIssue,"COUNTIFS("+vdr+vc+","+vir+",1"+isv+")",number);set(27,dates.Count(v=>v==serial),"COUNTIFS("+xr+",1,"+yr+","+d+")",number);set(28,Enumerable.Range(0,volumes.Count).Count(j=>counted[j]&&volumeDates[j]==serial),"COUNTIFS("+vdr+","+d+isv+")",number);
                int total=0;for(int t=0;t<8;t++) {int count=volumeDates.Select((v,j)=>new{v,j}).Where(v=>v.v.HasValue&&v.v.Value<=serial).Sum(v=>typeCounts[v.j][t]);total+=count;string range=LocalRange(vh+3+t,7,vlast);set(32+t,count,"COUNTIFS("+vdr+vc+","+range+",1)",number);}
                set(40,total,"SUM("+cs+"32:"+cs+"39)",greenNumber);set(41,volIssue,cs+"26",orangeNumber);
            }
            g.Set(44,1,"Вид документации",greenLabel);g.Set(44,2,"Файлов в реестре",greenLabel);g.Set(44,3,"Проверено файлов",greenLabel);g.Set(44,4,"С замечаниями",greenLabel);g.Heights[44]=36;
            string[] kinds={"ИИ","ПД","ДПТ"};string kindRange=LocalRange(h+8,7,last),lastDate="$"+MergeEngine.ExcelColumn(h+1)+"$1";
            for(int k=0;k<3;k++) {int r=45+k;string kind=kinds[k];var indices=Enumerable.Range(0,result.Rows.Count).Where(i=>Text(result.Rows[i].Values[10])==kind).ToList();int count=indices.Count(i=>dates[i].HasValue&&dates[i].Value<=asOf.ToOADate()),issue=indices.Count(i=>dates[i].HasValue&&dates[i].Value<=asOf.ToOADate()&&issues[i]==1);g.Set(r,1,kind,label);g.Set(r,2,indices.Count,number,"COUNTIF("+kindRange+",A"+r+")");g.Set(r,3,count,number,"COUNTIFS("+kindRange+",A"+r+","+xr+",1,"+yr+",\">0\","+yr+",\"<=\"&"+lastDate+")");g.Set(r,4,issue,number,"COUNTIFS("+kindRange+",A"+r+","+xr+",1,"+yr+",\">0\","+yr+",\"<=\"&"+lastDate+","+zr+",1)");}
            int notChecked=result.Documents-dates.Count(v=>v.HasValue&&v.Value<=asOf.ToOADate());
            g.Set(48,1,"Не проверено",label);g.Set(48,2,notChecked,number,"COUNTA("+cr+")-COUNTIFS("+xr+",1,"+yr+",\">0\","+yr+",\"<=\"&"+lastDate+")");g.Set(48,3,null,number);g.Set(48,4,null,number);
            for(int r=22;r<=41;r++)if(r!=29&&r!=30&&r!=31)g.Heights[r]=r==35?45:32;
            string[] reviewerHeads={"Фамилия проверяющего","Проверено томов","Томов с замечаниями","Томов за дату свода","Проверено файлов","Файлов без даты","Проверено коробов"};for(int c=0;c<reviewerHeads.Length;c++)g.Set(50,c+1,reviewerHeads[c],greenLabel);g.Heights[50]=48;
            var reviewers=result.Rows.Select(r=>StatKeyOfRaw(r.Values[8])).Where(v=>v!="").Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(v=>v,StringComparer.CurrentCulture).ToList();string fileFamily=LocalRange(h+1,7,last),family=LocalRange(h+43,7,vlast);
            WriteReference(g,h,50+reviewers.Count);
            WritePhysicalTotals(g,previous,reference,calendar,asOf,defaults,label,number,greenLabel,greenNumber,orangeLabel,orangeNumber,cr,xr,yr,vdr,isv,result,dates);
            for(int n=0;n<reviewers.Count;n++) {
                int r=51+n;string who=reviewers[n];var indices=Enumerable.Range(0,result.Rows.Count).Where(i=>string.Equals(StatKeyOfRaw(result.Rows[i].Values[8]),who,StringComparison.OrdinalIgnoreCase)).ToList();
                var members=referenceLayout.Volumes.Where(v=>v.IsVolume&&string.Equals(StatKeyOf(v.Who),who,StringComparison.OrdinalIgnoreCase)&&v.Date.HasValue&&v.Date.Value<=asOf.ToOADate()).ToList();
                string crit="SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($A"+r+",\"~\",\"~~\"),\"*\",\"~*\"),\"?\",\"~?\")";
                g.Set(r,1,who,label);g.Set(r,2,members.Count,number,"COUNTIFS("+family+","+crit+","+vdr+",\">0\","+vdr+",\"<=\"&"+lastDate+isv+")");g.Set(r,3,members.Count(v=>v.Issue==1),number,"COUNTIFS("+family+","+crit+","+vdr+",\">0\","+vdr+",\"<=\"&"+lastDate+","+vir+",1"+isv+")");g.Set(r,4,members.Count(v=>v.Date==asOf.ToOADate()),number,"COUNTIFS("+family+","+crit+","+vdr+","+lastDate+isv+")");
                g.Set(r,5,indices.Count(i=>dates[i].HasValue&&dates[i].Value<=asOf.ToOADate()),number,"COUNTIFS("+fileFamily+","+crit+","+yr+",\">0\","+yr+",\"<=\"&"+lastDate+")");
                g.Set(r,6,indices.Count(i=>!dates[i].HasValue),number,"COUNTIFS("+fileFamily+","+crit+","+xr+",1)-COUNTIFS("+fileFamily+","+crit+","+yr+",\">0\")");
                var people=referenceLayout.Names.Values.Where(v=>string.Equals(StatKeyOf(v),who,StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();if(people.Count==0)people.Add(who);
                string done="'Справка по томам'!"+LocalRange(6,referenceLayout.ManifestStart,referenceLayout.ManifestEnd),completedBy="'Справка по томам'!"+LocalRange(8,referenceLayout.ManifestStart,referenceLayout.ManifestEnd);
                int completedCount=referenceLayout.Completed.Count(v=>v.Value.HasValue&&v.Value.Value<=asOf.ToOADate()&&people.Contains(referenceLayout.CompletedBy[v.Key],StringComparer.OrdinalIgnoreCase));
                string list="{"+string.Join(",",people.Select(v=>"\""+v.Replace("\"","\"\"")+"\""))+"}";
                g.Set(r,7,completedCount,number,"SUMPRODUCT(ISNUMBER(MATCH("+completedBy+","+list+",0))*("+done+">0)*("+done+"<="+lastDate+"))");g.Heights[r]=30;
            }
            foreach(var row in g.Rows.Values)foreach(var c in row.Values.ToList())if(Column((string)c.Attribute("r"))<h){var f=c.Element(N+"f");if(f!=null)f.Value=ReferenceFormula(f.Value,h);}
            foreach(var row in g.Rows.Values)foreach(var key in row.Keys.Where(c=>c>=h&&c<h+HelperWidth).ToList())row.Remove(key);
            foreach(int rn in g.Rows.Where(r=>r.Value.Count==0).Select(r=>r.Key).ToList())g.Rows.Remove(rn);
            MoveSummaryStatistics(g,end);
            XDocument doc=reference?new XDocument(previous):Sheet(g,new[]{Col(1,1,35),Col(2,end,11)},false,end);
            if(reference)doc.Root.Element(N+"sheetData").ReplaceWith(g.Data());
            var dimension=Dimension(doc);dimension.SetAttributeValue("ref","A1:"+MergeEngine.ExcelColumn(Math.Max(end,g.Rows.Values.SelectMany(r=>r.Keys).DefaultIfEmpty(end).Max()))+g.Rows.Keys.Max());
            var columns=doc.Root.Element(N+"cols");if(columns==null){columns=new XElement(N+"cols");doc.Root.Element(N+"sheetData").AddBeforeSelf(columns);}
            var visible=reference?columns.Elements().Where(e=>(int)e.Attribute("min")<=end).Select(e=>new XElement(e)).ToList():new List<XElement>{Col(1,1,35),Col(2,end,11)};
            foreach(var col in visible)if((int)col.Attribute("max")>end)col.SetAttributeValue("max",end);
            columns.RemoveNodes();columns.Add(visible);for(int c=2;c<=end;c++)if(!visible.Any(e=>(int)e.Attribute("min")<=c&&(int)e.Attribute("max")>=c))columns.Add(Col(c,c,11));
            var sortedCols=columns.Elements().OrderBy(e=>(int)e.Attribute("min")).ToList();sortedCols.Remove();columns.Add(sortedCols);
            var oldMerges=doc.Root.Element(N+"mergeCells");if(oldMerges!=null)oldMerges.Elements().Where(e=>Regex.IsMatch((string)e.Attribute("ref")??"",@"^A(?:20|30|32|34|42):")).Remove();
            if(Is(summaryTab,SummaryTab.Standard))summaryTab="Свод";
            MergeTitle(doc,1,end);MergeTitle(doc,20,end);MergeTitle(doc,34,end);MergeTitle(doc,32,end);PutSheet(summaryTab,doc);
            int sheetIndex=SheetIndex(summaryTab);
            var names=book.Root.Element(N+"definedNames");if(names==null){names=new XElement(N+"definedNames");var calc=book.Root.Element(N+"calcPr");if(calc!=null)calc.AddBeforeSelf(names);else book.Root.Add(names);}
            names.Elements().Where(e=>(string)e.Attribute("name")=="_xlnm.Print_Area"&&(int?)e.Attribute("localSheetId")==sheetIndex).Remove();
            names.Add(new XElement(N+"definedName",new XAttribute("name","_xlnm.Print_Area"),new XAttribute("localSheetId",sheetIndex),Sheet(summaryTab)+"$A$1:$"+MergeEngine.ExcelColumn(g.Rows.Values.SelectMany(r=>r.Keys).DefaultIfEmpty(end).Max())+"$"+g.Rows.Keys.Max()));
        }
        // The user's transposed report is a template: update its links, retaining its
        // cells, styles, dates, outlines, page breaks, print areas and alternative views.
        void RefreshFormattedSummary(XDocument doc,int h,int fileLast,int volumeLast) {
            ExpandSharedFormulas(doc);
            var layout=referenceLayout;int oldH=layout.OldHelper;
            if(oldH==0)throw new System.IO.InvalidDataException("В оформленном «Своде» не найдены исходные формулы «Справки по томам». Сводный документ не изменён.");
            var old=layout.Previous;
            var oldRows=old.Root.Element(N+"sheetData").Elements(N+"row").ToList();
            Func<int,int> last=col=>oldRows.Where(r=>r.Elements(N+"c").Any(c=>Column((string)c.Attribute("r"))==col&&Text(Value(c))!="")).Select(r=>(int)r.Attribute("r")).DefaultIfEmpty(6).Max();
            int oldFileLast=last(oldH+11),oldVolumeLast=last(oldH+12);
            int oldManifestStart=Convert.ToInt32(Value(At(old,1,oldH+3))??layout.ManifestStart,Inv);
            var pattern=new Regex(@"""(?:[^""]|"""")*""|'Справка по томам'!(?<c1>\$?[A-Z]{1,3})(?<r1>\$?\d+)(?::(?<c2>\$?[A-Z]{1,3})(?<r2>\$?\d+))?",RegexOptions.IgnoreCase);
            Func<string,int,int,string> address=(c,r,col)=> (c.StartsWith("$",StringComparison.Ordinal)?"$":"")+MergeEngine.ExcelColumn(col)+(r<0?"$":"")+Math.Abs(r).ToString(Inv);
            foreach(var cell in doc.Root.Element(N+"sheetData").Elements(N+"row").Elements(N+"c")) {
                var f=cell.Element(N+"f");if(f==null)continue;
                f.Value=pattern.Replace(f.Value,m=>{
                    if(!m.Groups["c1"].Success)return m.Value;
                    string c1=m.Groups["c1"].Value,c2=m.Groups["c2"].Value,r1=m.Groups["r1"].Value,r2=m.Groups["r2"].Value;
                    int a=Column(c1.TrimStart('$')),b=c2==""?a:Column(c2.TrimStart('$')),top=int.Parse(r1.TrimStart('$'),Inv),bottom=r2==""?top:int.Parse(r2.TrimStart('$'),Inv);
                    if(a>=oldH&&a<oldH+layout.OldHelperWidth) {
                        if(top==7&&bottom==oldFileLast)bottom=fileLast;
                        else if(top==7&&bottom==oldVolumeLast)bottom=volumeLast;
                        a+=h-oldH;b+=h-oldH;
                    } else if(top>=oldManifestStart&&top<=layout.OldEnd) {
                        if(top==oldManifestStart&&r2!=""&&bottom>=layout.OldEnd-SpareBoxes){top=layout.ManifestStart;bottom=layout.ManifestEnd;}
                    } else {
                        int mapped;if(layout.RowMap.TryGetValue(top,out mapped))top=mapped;if(layout.RowMap.TryGetValue(bottom,out mapped))bottom=mapped;
                        var block=layout.OldBlocks.FirstOrDefault(x=>a>=x.Start&&a<=x.Note);
                        var next=block==null?null:layout.Blocks.FirstOrDefault(x=>x.Date==block.Date);
                        if(block!=null&&next!=null){a=a==block.Note?next.Note:a==block.Total?next.Total:next.Start+a-block.Start;b=b==block.Note?next.Note:b==block.Total?next.Total:next.Start+b-block.Start;}
                    }
                    return "'Справка по томам'!"+address(c1,r1.StartsWith("$",StringComparison.Ordinal)?-top:top,a)+(r2==""?"":":"+address(c2,r2.StartsWith("$",StringComparison.Ordinal)?-bottom:bottom,b));
                });
                // Every report formula recalculates from the updated reference on open.
                var cached=cell.Element(N+"v");if(cached!=null)cached.Remove();
            }
        }
        static void MoveSummaryStatistics(Grid g,int end) {
            var map=new Dictionary<int,int>{{20,34},{21,35},{30,20},{31,21},{42,32}};for(int i=22;i<=28;i++)map[i]=i+14;for(int i=32;i<=41;i++)map[i]=i-10;
            var moved=g.Rows.Where(r=>map.ContainsKey(r.Key)).Select(r=>new{Row=r.Key,Cells=r.Value.Values.Select(e=>new XElement(e)).ToList()}).ToList();
            foreach(var item in moved)g.Rows.Remove(item.Row);
            foreach(var item in moved){int row=map[item.Row];var cells=new SortedDictionary<int,XElement>();foreach(var c in item.Cells){int col=Column((string)c.Attribute("r"));c.SetAttributeValue("r",MergeEngine.ExcelColumn(col)+row);cells[col]=c;}g.Rows[row]=cells;}
            var heights=g.Heights.Where(r=>map.ContainsKey(r.Key)).ToList();foreach(var item in heights)g.Heights.Remove(item.Key);foreach(var item in heights)g.Heights[map[item.Key]]=item.Value;
            foreach(var c in g.Rows.Values.SelectMany(r=>r.Values)){var f=c.Element(N+"f");if(f==null)continue;f.Value=Regex.Replace(f.Value,@"(?<sheet>'[^']+'!)?\$?(?<col>[A-Z]{1,3})\$?(?<row>\d+)",m=>{if(m.Groups["sheet"].Success||Column(m.Groups["col"].Value)>Math.Max(7,end))return m.Value;int row=int.Parse(m.Groups["row"].Value);return map.ContainsKey(row)?m.Value.Substring(0,m.Value.Length-m.Groups["row"].Length)+map[row]:m.Value;});}
        }
        void WritePhysicalTotals(Grid g,XDocument previous,bool reference,List<double> calendar,DateTime asOf,int[] defaults,int label,int number,int greenLabel,int greenNumber,int orangeLabel,int orangeNumber,string cr,string xr,string yr,string vdr,string isv,MergeResult result,List<double?> dates) {
            string physicalPath=PathFor("Справка по томам");var physical=physicalPath==null?null:Xml(physicalPath);bool usePhysical=physical!=null&&XlsxReader.Normal(Value(At(physical,1,1))).Contains("КОРОБ");
            if(!reference) {string[] labels=usePhysical?new[]{"Получено коробов","Кол-во томов по акту","Проверено коробов нарастающим итогом","Проверено томов нарастающим итогом","Осталось проверить коробов","Осталось проверить томов","Дельта за сутки проверенных коробов","Дельта за сутки проверенных томов"}:new[]{"Коробов указано в реестре","Файлов в реестре","Коробов с проверенными файлами","Проверено файлов нарастающим итогом","Коробов без проверенных файлов","Осталось проверить файлов","Впервые отмечено коробов за сутки","Впервые проверено файлов за сутки"};for(int r=7;r<=14;r++){g.Set(r,1,labels[r-7],r==9||r==10?greenLabel:r==11||r==12?orangeLabel:label);g.Heights[r]=32;}}
            var l=referenceLayout;string boxDates="'Справка по томам'!"+LocalRange(6,l.ManifestStart,l.ManifestEnd);
            var previousSums=new double[2];
            for(int i=0;i<calendar.Count;i++) {
                int c=i+2;string cs=MergeEngine.ExcelColumn(c),prev=MergeEngine.ExcelColumn(c-1),d=cs+"$5";double serial=calendar[i];
                if(!reference||At(previous,5,c)==null) {g.Set(4,c,c-1,StyleAt(previous,4,2,defaults[9]));g.Set(5,c,serial,StyleAt(previous,5,2,defaults[6]));g.Set(6,c,17.0/24,StyleAt(previous,6,2,defaults[7]));}
                if(usePhysical) {
                    // Cached values let viewers that do not recalculate show the same numbers as Excel.
                    var received=new double[2];for(int r=7;r<=8;r++){object v=Value(At(physical,r-6,2));received[r-7]=v is double?(double)v:0;g.Set(r,c,v is double?v:0.0,number,"'Справка по томам'!B"+(r-6));}
                    if(serial>asOf.ToOADate())continue;
                    // Checked boxes and volumes up to the date, wherever their dates are in the main sheet.
                    var sums=new double[]{l.Completed.Count(v=>v.Value.HasValue&&v.Value.Value<=serial),l.Volumes.Count(v=>v.IsVolume&&v.Date.HasValue&&v.Date.Value<=serial)};
                    g.Set(9,c,sums[0],greenNumber,"COUNTIFS("+boxDates+",\">0\","+boxDates+",\"<=\"&"+d+")");g.Set(10,c,sums[1],greenNumber,"COUNTIFS("+vdr+",\">0\","+vdr+",\"<=\"&"+d+isv+")");
                    for(int r=11;r<=14;r++) {
                        string f=r==11?cs+"7-"+cs+"9":r==12?cs+"8-"+cs+"10":r==13?(i==0?cs+"9":cs+"9-"+prev+"9"):(i==0?cs+"10":cs+"10-"+prev+"10");
                        double value=r==11?received[0]-sums[0]:r==12?received[1]-sums[1]:sums[r-13]-(i==0?0:previousSums[r-13]);
                        g.Set(r,c,value,r==11||r==12?orangeNumber:number,f);
                    }
                    previousSums=sums;
                } else if(!reference) {
                    // Boxes come from the box table of the reference sheet, where a list cell such as "45 и 46" gives two boxes.
                    int checkedCount=dates.Count(v=>v.HasValue&&v.Value<=serial),boxCount=l.Completed.Count(v=>v.Value.HasValue&&v.Value.Value<=serial);
                    g.Set(7,c,l.BoxCount,number,RegisterBoxes());g.Set(8,c,result.Documents,number,"COUNTA("+cr+")");g.Set(9,c,boxCount,greenNumber,"COUNTIFS("+boxDates+",\">0\","+boxDates+",\"<=\"&"+d+")");g.Set(10,c,checkedCount,greenNumber,"COUNTIFS("+xr+",1,"+yr+",\">0\","+yr+",\"<=\"&"+d+")");g.Set(11,c,l.BoxCount-boxCount,orangeNumber,cs+"7-"+cs+"9");g.Set(12,c,result.Documents-checkedCount,orangeNumber,cs+"8-"+cs+"10");g.Set(13,c,l.Completed.Count(v=>v.Value==serial),number,"COUNTIF("+boxDates+","+d+")");g.Set(14,c,dates.Count(v=>v==serial),number,"COUNTIF("+yr+","+d+")");
                }
            }
        }
    }
}

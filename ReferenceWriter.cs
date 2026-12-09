using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ReviewMerge {
    public sealed partial class XlsxWriter {
        const string CalculationMarker="ReviewMerge.FirstDates.v3";
        const string ReceivedTotalsMarker="ReviewMerge.ReceivedTotals.v1";
        const string LegacyReviewersSheet="Проверяющие";
        const int ReceivedTotalsColumn=5;
        const int AssignedBoxReviewer=51,AssignedBoxDate=52,SavedBoxText=53,SavedBoxList=54,
            EstimateFile=55,EstimateVolume=56,PartBoxes=57,UnionInput=58,UnionKeys=59,UnionLabels=60,BoxCaption=61,HelperWidth=62,MinSlots=7,SpareDays=2,SparePeople=2,SpareBoxes=3;
        const string PartBoxesHeader="Короба всех частей тома";
        const string EstimateSection="смет", EstimateVolumeHeader="Том сметного раздела";
        const string OtherReviewersLabel="Прочие", OtherReviewersKey="\u001f";
        sealed class VolumeRecord {public string List="",Who,Raw="",Kind="";public List<string> Boxes=new List<string>();public double? Date;public int Issue,Resolved;public bool IsVolume=true,Estimate;}
        // One day of the reference sheet: box slots, the "boxes / volumes" total and the note column. A spare day gets a date when a new date appears in the main sheet.
        sealed class DayBlock {public double? Date;public int Start,Slots;public int Total{get{return Start+Slots;}}public int Note{get{return Start+Slots+1;}}}
        sealed class Person {public string Name;public int Row;public bool FromSheet,Used;}
        sealed class ReferenceLayout {
            public XDocument Previous;
            public double? ReceivedBoxes,ReceivedVolumes;
            public bool ReceivedTotalsMigrated;
            // Totals: the rows "ИТОГО проверено коробов / томов" below the reviewers; OldDayEnd is the last row of reviewers and totals in the previous sheet.
            public int Helper,End,OldHelper,OldHelperWidth,OldEnd,OldTotals=42,OldDayEnd=43,Totals=42,ManifestStart,BoxEnd,ManifestEnd,BoxCount,OldBlocksEnd=1,BlocksEnd=1,Shift,ManifestColumn=5,OldStart;
            // A sheet of this version: its generated cells are formulas, so a typed value among them is user text.
            public bool Ours;
            public readonly List<DayBlock> Blocks=new List<DayBlock>(),OldBlocks=new List<DayBlock>();
            public readonly List<List<int>> VolumeGroups=new List<List<int>>();
            public readonly SortedDictionary<int,string> People=new SortedDictionary<int,string>();
            // Rows for reviewers who appear in the main sheet after the build: their names are formulas.
            public readonly List<int> SpareRows=new List<int>();
            // Where rows of the previous sheet went: a moved reviewer, a short spelling ("АА Яковлева") merged into its person, the totals. Notes follow.
            public readonly Dictionary<int,int> RowMap=new Dictionary<int,int>();
            public readonly List<string> Boxes=new List<string>();
            public readonly Dictionary<int,string> SpareNames=new Dictionary<int,string>();
            // Reviewer as written in the files -> person of the reference sheet; person -> row label of the surname statistics.
            public readonly Dictionary<string,string> Names=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string,string> StatKeys=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            // The matching table of the sheet: every spelling of the files and every name of column A, so a name typed later in the main sheet finds its row.
            public readonly List<KeyValuePair<string,string>> NameTable=new List<KeyValuePair<string,string>>();
            public readonly Dictionary<string,object> Expected=new Dictionary<string,object>(StringComparer.OrdinalIgnoreCase);
            public readonly List<VolumeRecord> Volumes=new List<VolumeRecord>();
            public readonly Dictionary<string,double?> Completed=new Dictionary<string,double?>();
            public readonly Dictionary<string,string> CompletedBy=new Dictionary<string,string>();
            public readonly List<VolumeRecord> BoxFiles=new List<VolumeRecord>();
            public readonly HashSet<string> EarlierReviewerKeys=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            public readonly HashSet<string> RecentReviewerKeys=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            public readonly List<string> EarlierBoxOwners=new List<string>();
            public readonly Dictionary<string,BoxReviewer> AssignedBoxes=new Dictionary<string,BoxReviewer>(StringComparer.OrdinalIgnoreCase);
        }
        void ResolveBoxAssignments(MergeResult result,DateTime asOf,System.Threading.CancellationToken token) {
            var layout=referenceLayout;
            double cutoff=asOf.ToOADate();
            var checkedByBox=layout.BoxFiles.Where(file=>file.Date.HasValue&&file.Date.Value<=cutoff&&file.Who!="")
                .SelectMany(file=>file.Boxes.Select(box=>new {Box=box,File=file})).ToLookup(row=>row.Box,row=>row.File,StringComparer.OrdinalIgnoreCase);
            foreach(string key in layout.Boxes) {
                token.ThrowIfCancellationRequested();
                var reviewers=checkedByBox[key].GroupBy(file=>file.Who,StringComparer.OrdinalIgnoreCase)
                    .Select(g=>new BoxReviewer(g.Key,g.Count(),g.Min(file=>file.Date.Value)))
                    .OrderByDescending(who=>who.Files).ThenBy(who=>who.FirstDate).ThenBy(who=>who.Name,StringComparer.OrdinalIgnoreCase).ToList();
                if(reviewers.Count<2)continue;
                int bar=key.IndexOf('|');
                string box=key.Substring(0,bar)+" №"+key.Substring(bar+1);
                var conflict=new BoxAssignmentConflict(box,reviewers);
                string chosen=options.ChooseBoxReviewer==null?reviewers[0].Name:options.ChooseBoxReviewer(conflict);
                token.ThrowIfCancellationRequested();
                if(chosen==null)throw new OperationCanceledException();
                var reviewer=reviewers.FirstOrDefault(who=>string.Equals(who.Name,chosen,StringComparison.OrdinalIgnoreCase));
                if(reviewer==null)throw new InvalidOperationException("Выбранный проверяющий не проверял файлы короба "+box+".");
                layout.AssignedBoxes[key]=reviewer;
                result.BoxAssignments.Add("Короб "+box+" закреплён за «"+reviewer.Name+"». Проверено файлов: "+
                    string.Join(", ",reviewers.Select(who=>who.Name+" — "+who.Files))+".");
            }
        }
        ReferenceLayout referenceLayout;
        int HelperStart(XDocument doc) {
            var marker=doc==null?null:doc.Root.Element(N+"sheetData").Elements(N+"row").Where(e=>(int)e.Attribute("r")==1).Elements(N+"c").FirstOrDefault(e=>Text(Value(e)).StartsWith("ReviewMerge.FirstDates.v",StringComparison.Ordinal));
            return marker==null?0:Column((string)marker.Attribute("r"));
        }
        XDocument ReferenceHeader(string path) {
            var data=new XElement(N+"sheetData");
            using(var stream=new MemoryStream(entries[path]))
            using(var reader=XmlReader.Create(stream,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null})) {
                if(reader.ReadToFollowing("sheetData",N.NamespaceName)&&reader.ReadToDescendant("row",N.NamespaceName)) {
                    for(int i=0;i<2&&reader.IsStartElement("row",N.NamespaceName);i++)data.Add((XElement)XNode.ReadFrom(reader));
                }
            }
            var header=new XDocument(new XElement(N+"worksheet",data));Rules.NumberCells(header);return header;
        }
        bool BlankReceivedTotal(XElement cell) {return cell==null||cell.Element(N+"f")==null&&Text(Value(cell))=="";}
        bool IsGeneratedReferenceHeader(XDocument header) {
            return HelperStart(header)>0&&XlsxReader.Normal(Value(At(header,1,1)))=="КОРОБОВ ПОЛУЧЕНО"&&
                XlsxReader.Normal(Value(At(header,2,1)))=="ТОМОВ ПО ПРОЕКТУ АКТА";
        }
        void ReadReceivedTotals(ReferenceLayout layout,string standardPath) {
            var boxesCell=At(layout.Previous,1,2);var volumesCell=At(layout.Previous,2,2);
            layout.ReceivedBoxes=Value(boxesCell) as double?;layout.ReceivedVolumes=Value(volumesCell) as double?;
            layout.ReceivedTotalsMigrated=layout.OldHelper>0&&Text(Value(At(layout.Previous,1,layout.OldHelper+ReceivedTotalsColumn)))==ReceivedTotalsMarker;
            if(layout.ReceivedTotalsMigrated)return;
            bool needBoxes=BlankReceivedTotal(boxesCell),needVolumes=BlankReceivedTotal(volumesCell);
            if(!needBoxes&&!needVolumes){layout.ReceivedTotalsMigrated=true;return;}

            // A renamed generated reference can hold the manual plan. Read its first two rows without loading old calculations.
            var plans=new HashSet<Tuple<double?,double?>>();
            foreach(var sheet in book.Root.Element(N+"sheets").Elements(N+"sheet")) {
                string path=PathFor((string)sheet.Attribute("name"));
                if(path==standardPath||path==null||!entries.ContainsKey(path))continue;
                var header=ReferenceHeader(path);
                if(!IsGeneratedReferenceHeader(header))continue;
                double? boxes=needBoxes?Value(At(header,1,2)) as double?:null;
                double? volumes=needVolumes?Value(At(header,2,2)) as double?:null;
                if(boxes.HasValue||volumes.HasValue)plans.Add(Tuple.Create(boxes,volumes));
            }
            if(plans.Count!=1)return;
            var plan=plans.Single();
            layout.ReceivedBoxes=layout.ReceivedBoxes??plan.Item1;layout.ReceivedVolumes=layout.ReceivedVolumes??plan.Item2;
            layout.ReceivedTotalsMigrated=true;
        }

        static readonly string[] LegacyReviewerLinks={LegacyReviewersSheet+"!",LegacyReviewersSheet+"'!",
            LegacyReviewersSheet+"&apos;!","sheet=\""+LegacyReviewersSheet+"\"","sheet='"+LegacyReviewersSheet+"'","INDIRECT"};

        static bool CouldReadLegacyReviewers(string text) {
            return LegacyReviewerLinks.Any(link=>text.IndexOf(link,StringComparison.OrdinalIgnoreCase)>=0);
        }

        static bool CouldReadLegacyReviewers(byte[] xml) {
            using(var reader=new StreamReader(new MemoryStream(xml),Encoding.UTF8,true)) {
                var buffer=new char[32768];string tail="";int length;
                int overlap=LegacyReviewerLinks.Max(link=>link.Length)-1;
                while((length=reader.Read(buffer,0,buffer.Length))>0) {
                    string text=tail+new string(buffer,0,length);
                    if(CouldReadLegacyReviewers(text))return true;
                    tail=text.Substring(Math.Max(0,text.Length-overlap));
                }
            }
            return false;
        }

        string UnusedLegacyReviewersPath() {
            if(!options.LightweightSummary||options.KeepLegacyReport)return null;
            string path=PathFor(LegacyReviewersSheet);
            if(path==null||path==mainPath||!IsGeneratedReferenceHeader(ReferenceHeader(path)))return null;
            int index=SheetIndex(LegacyReviewersSheet);
            var names=book.Root.Element(N+"definedNames");
            string[] localNames={"_xlnm.Print_Area","_xlnm.Print_Titles","_xlnm._FilterDatabase"};
            if(names!=null&&names.Elements(N+"definedName").Any(n=>CouldReadLegacyReviewers(n.Value)&&
                !((int?)n.Attribute("localSheetId")==index&&localNames.Contains((string)n.Attribute("name")))))return null;
            string[] parts={"xl/worksheets/","xl/charts/","xl/tables/","xl/pivotTables/","xl/pivotCache/"};
            if(entries.Any(e=>e.Key!=path&&e.Key.EndsWith(".xml",StringComparison.Ordinal)&&parts.Any(p=>e.Key.StartsWith(p,StringComparison.Ordinal))&&
                CouldReadLegacyReviewers(e.Value)))return null;
            return path;
        }

        // Keep the old reference and its cached values. Its generated helpers no longer need to evaluate on open.
        int CacheLegacyReviewersCalculations(XDocument doc) {
            int helper=HelperStart(doc);
            var columns=doc.Root.Element(N+"cols");
            if(helper==0||columns==null)return 0;
            var hidden=columns.Elements(N+"col").FirstOrDefault(c=>(int?)c.Attribute("min")==helper&&
                ((string)c.Attribute("hidden")=="1"||(string)c.Attribute("hidden")=="true"));
            int end=hidden==null?0:(int?)hidden.Attribute("max")??0;
            if(end<helper||end>=helper+HelperWidth)return 0;

            var formulas=doc.Root.Element(N+"sheetData").Descendants(N+"f").ToList();
            Func<XElement,bool> eligible=f=>{
                int column=Column((string)f.Parent.Attribute("r"));
                string type=(string)f.Attribute("t");
                var value=f.Parent.Element(N+"v");
                bool hasCache=value!=null&&(value.Value!=""||(string)f.Parent.Attribute("t")=="str");
                return column>=helper&&column<=end&&hasCache&&(type==null||type=="normal"||type=="shared");
            };
            var skipShared=new HashSet<string>(formulas.Where(f=>(string)f.Attribute("t")=="shared"&&!eligible(f))
                .Select(f=>(string)f.Attribute("si")));
            int cached=0;
            foreach(var formula in formulas.Where(eligible)) {
                string shared=(string)formula.Attribute("si");
                if((string)formula.Attribute("t")=="shared"&&(shared==null||skipShared.Contains(shared)))continue;
                var cell=formula.Parent;
                formula.Remove();
                if((string)cell.Attribute("t")=="str") {
                    var value=cell.Element(N+"v");
                    cell.SetAttributeValue("t","inlineStr");
                    value.ReplaceWith(new XElement(N+"is",new XElement(N+"t",new XAttribute(XNamespace.Xml+"space","preserve"),value.Value)));
                }
                cached++;
            }
            return cached;
        }
        string NamesRange(int h){return "$"+MergeEngine.ExcelColumn(h+45)+"$7:$"+MergeEngine.ExcelColumn(h+47)+"$"+Math.Max(7,referenceLayout.NameTable.Count+6);}
        string StatKeyOf(string who){string key;return string.IsNullOrEmpty(who)?"":referenceLayout.StatKeys.TryGetValue(who,out key)?key:who;}
        string StatKeyOfRaw(object raw){string name=Rules.CleanName(raw),who;if(name=="")return "";if(!referenceLayout.Names.TryGetValue(name,out who))who=name;return StatKeyOf(who);}
        // A reviewer of the main sheet becomes a person of the reference sheet. A full name already there is kept: "АА Яковлева" and "Яковлева А.А." go to
        // "Яковлева Александра Алексеевна" when the initials agree; other people with the same surname are merged when the operator confirms it.
        Person ResolvePerson(string raw,List<Person> persons,MergeResult result) {
            var exact=persons.FirstOrDefault(p=>Rules.NameKey(p.Name)==Rules.NameKey(raw));
            if(!options.MatchSurnames) {
                if(exact!=null)return exact;
                // Only full names count: a short spelling ("АА Яковлева") added by an earlier build is not a second candidate.
                var bySurname=persons.Where(p=>Rules.Fullness(p.Name)>0&&string.Equals(Rules.Surname(p.Name),raw,StringComparison.OrdinalIgnoreCase)).ToList();
                return bySurname.Count==1?bySurname[0]:null;
            }
            string surname=Rules.SurnameKey(raw);if(surname=="")return exact;
            int fullness=exact==null?-1:Rules.Fullness(exact.Name);
            var others=persons.Where(p=>p!=exact&&Rules.SurnameKey(p.Name)==surname&&Rules.Fullness(p.Name)>fullness).OrderByDescending(p=>Rules.Fullness(p.Name)).ToList();
            var agreeing=others.Where(p=>Rules.InitialsAgree(raw,p.Name)).ToList();
            foreach(var p in others) {
                bool auto=agreeing.Count==1&&agreeing[0]==p&&(options.SavedSamePerson==null||options.SavedSamePerson(raw,p.Name)!=false);
                if(!auto&&options.SamePerson!=null&&!options.SamePerson(raw,p.Name))continue;
                // A short spelling of the sheet ("Галышева Е.И.") takes the full name from the files.
                string before=p.Name;if(Rules.Fullness(p.Name)==0&&Rules.Fullness(raw)>0)p.Name=raw;
                result.PeopleMerges.Add("«"+raw+"» → «"+p.Name+"»"+(before!=p.Name?" (было «"+before+"»)":"")+(auto?", инициалы совпадают":""));
                return p;
            }
            return exact;
        }
        // Days of the previous sheet: box slots, the total ("ИТОГО" in a manual sheet or "Коробов / томов") and the note column. Spare days without a date follow the dated ones.
        void ReadOldBlocks(ReferenceLayout layout) {
            var old=layout.Previous;Func<int,IEnumerable<XElement>> cells=r=>old.Root.Element(N+"sheetData").Elements(N+"row").Where(e=>(int)e.Attribute("r")==r).Elements(N+"c");
            Func<int,bool> inside=c=>c>=2&&(layout.OldHelper==0||c<layout.OldHelper);
            var days=new SortedDictionary<int,double>();
            foreach(var c in cells(8)){int col=Column((string)c.Attribute("r"));double? day=XlsxReader.DateSerial(Value(c));if(day.HasValue&&inside(col))days[col]=day.Value;}
            var heads=new Dictionary<int,string>();foreach(var c in cells(9)){int col=Column((string)c.Attribute("r"));if(inside(col))heads[col]=XlsxReader.Normal(Value(c));}
            Func<int,bool> isTotal=c=>{string t;return heads.TryGetValue(c,out t)&&(t.Contains("ИТОГО")||t.Contains("КОРОБОВ / ТОМОВ"));};
            var starts=days.Keys.ToList();
            for(int k=0;k<starts.Count;k++){
                int start=starts[k],next=k+1<starts.Count?starts[k+1]:int.MaxValue;
                int total=heads.Keys.Where(c=>c>start&&c<next-1&&isTotal(c)).DefaultIfEmpty(start+5).Min();
                layout.OldBlocks.Add(new DayBlock{Date=days[start],Start=start,Slots=Math.Max(1,total-start)});
            }
            int col2=layout.OldBlocks.Select(x=>x.Note+1).DefaultIfEmpty(2).Max();
            while(true){
                string head;if(!heads.TryGetValue(col2,out head)||!head.Contains("КОРОБ")||isTotal(col2))break;
                int start=col2,total=heads.Keys.Where(c=>c>start&&isTotal(c)).DefaultIfEmpty(0).Min();if(total==0||total-start>200)break;
                layout.OldBlocks.Add(new DayBlock{Start=start,Slots=total-start});col2=total+2;
            }
            layout.OldBlocksEnd=layout.OldBlocks.Select(x=>x.Note).DefaultIfEmpty(1).Max();
        }
        ReferenceLayout PrepareReference(MergeResult result,List<double?> dates,List<int> issues,DateTime asOf,int minHelper) {
            string path=PathFor("Справка по томам");var layout=new ReferenceLayout{Previous=path==null?null:Xml(path)};var old=layout.Previous;layout.OldHelper=HelperStart(old);
            layout.OldHelperWidth=layout.OldHelper>0&&Text(Value(At(old,6,layout.OldHelper+PartBoxes)))==PartBoxesHeader?HelperWidth:
                layout.OldHelper>0&&Text(Value(At(old,6,layout.OldHelper+EstimateVolume)))==EstimateVolumeHeader?EstimateVolume+1:EstimateFile;
            ReadReceivedTotals(layout,path);
            layout.OldEnd=layout.OldHelper>0?Convert.ToInt32(Value(At(old,1,layout.OldHelper+4))??43,Inv):43;
            if(old!=null) {
                ReadOldBlocks(layout);
                // Names typed in column A are kept; a formula there is a spare row of the previous build. Reviewers are the rows above "ИТОГО проверено коробов",
                // wherever it is after rows were inserted in Excel, and, in sheets of versions 1.4-1.5, the rows between the totals and the box table.
                bool ours=layout.OldHelper>0&&Text(Value(At(old,1,layout.OldHelper)))==CalculationMarker;int start=ours?Convert.ToInt32(Value(At(old,1,layout.OldHelper+3))??48,Inv):0;
                Func<int,string> text=r=>{var c=At(old,r,1);return c==null||c.Element(N+"f")!=null?"":Rules.CleanName(Value(c));};
                Func<string,bool> label=t=>{string n=XlsxReader.Normal(t).Replace('Ё','Е');return n.Contains("ИТОГО")||n.Contains("УЧЕТ ПРОВЕРЕННЫХ")||n.Contains("ФИО ПРОВЕРЯЮЩЕГО");};
                // Numeric metadata does not move when Excel inserts rows. Find the visible table and totals in the actual cells instead.
                var visibleRows=old.Root.Element(N+"sheetData").Elements(N+"row").Where(e=>(int)e.Attribute("r")>=12).ToList();
                var boxHeader=visibleRows.FirstOrDefault(e=>XlsxReader.Normal(Value(e.Elements(N+"c").FirstOrDefault(c=>Column((string)c.Attribute("r"))==1)))=="ВИД"
                    &&XlsxReader.Normal(Value(e.Elements(N+"c").FirstOrDefault(c=>Column((string)c.Attribute("r"))==2)))=="КОРОБ");
                if(ours&&boxHeader!=null) {
                    start=(int)boxHeader.Attribute("r")+1;layout.OldEnd=start-1;
                    foreach(var row in visibleRows.Where(e=>(int)e.Attribute("r")>=start)) {
                        var cells=row.Elements(N+"c").Where(c=>Column((string)c.Attribute("r"))<=8).ToList();
                        var a=cells.FirstOrDefault(c=>Column((string)c.Attribute("r"))==1);var b=cells.FirstOrDefault(c=>Column((string)c.Attribute("r"))==2);
                        bool valid;var boxes=Rules.ParseBoxes(Value(b),out valid);
                        if(a!=null&&a.Element(N+"f")!=null||Text(Value(a))!=""&&valid&&boxes.Count==1)layout.OldEnd=(int)row.Attribute("r");
                        else if(cells.Any(c=>c.Element(N+"f")!=null||Text(Value(c))!=""))break;
                    }
                }
                layout.Ours=ours;layout.OldStart=start;
                layout.OldTotals=visibleRows.Where(e=>start==0||(int)e.Attribute("r")<start).Where(e=>XlsxReader.Normal(Value(e.Elements(N+"c").FirstOrDefault(c=>Column((string)c.Attribute("r"))==1))).Contains("ИТОГО ПРОВЕРЕНО КОРОБОВ"))
                    .Select(e=>(int)e.Attribute("r")).FirstOrDefault();if(layout.OldTotals==0)layout.OldTotals=42;
                layout.OldDayEnd=Math.Max(layout.OldTotals+1,ours?start-3:0);
                for(int r=12;r<=layout.OldDayEnd;r++){if(r==layout.OldTotals||r==layout.OldTotals+1||(!ours&&r>layout.OldTotals))continue;string who=text(r);if(who!=""&&!label(who))layout.People[r]=who;}
                // A spare row of the previous build shows a reviewer typed after the build; its notes go to the row that reviewer gets now.
                for(int r=layout.OldTotals+2;ours&&r<=layout.OldDayEnd;r++){var c=At(old,r,1);if(c!=null&&c.Element(N+"f")!=null&&Rules.CleanName(Value(c))!="")layout.SpareNames[r]=Rules.CleanName(Value(c));}
                // «Всего томов по описи» is found by its header: a column deleted or inserted in Excel moves it.
                int manifest=layout.ManifestColumn;if(ours&&boxHeader!=null){var cell=boxHeader.Elements(N+"c").FirstOrDefault(c=>XlsxReader.Normal(Value(c)).Contains("ПО ОПИСИ"));manifest=cell==null?0:Column((string)cell.Attribute("r"));if(manifest>0)layout.ManifestColumn=manifest;
                    if(manifest==0)result.Problems.Add(new Problem{File="Справка по томам",Row=(int)boxHeader.Attribute("r"),Detail="В учёте проверенных коробов нет столбца «Всего томов по описи»: столбец восстановлен пустым, введите количество томов заново."});}
                if(ours&&manifest>0)for(int r=start;r<=layout.OldEnd;r++) {
                    object kind=Value(At(old,r,1));
                    if(Text(kind)=="")continue;
                    var previousKeys=Rules.BoxKeys(kind,Value(At(old,r,2)));
                    if(previousKeys.Count==1)layout.Expected[previousKeys[0]]=Value(At(old,r,manifest));
                }
            }
            this.referenceLayout=layout;
            // Reviewers come from the main sheet; fuller spellings go first, so a new "Петров П.П." joins "Петров Пётр Петрович" of the same files.
            var persons=layout.People.Select(p=>new Person{Name=p.Value,Row=p.Key,FromSheet=true}).ToList();var map=new Dictionary<string,Person>(StringComparer.OrdinalIgnoreCase);
            foreach(string raw in result.Rows.Select(r=>Rules.CleanName(r.Values[8])).Where(v=>v!="").Distinct(StringComparer.OrdinalIgnoreCase).OrderByDescending(Rules.Fullness).ToList()) {
                var p=ResolvePerson(raw,persons,result);if(p==null){p=new Person{Name=raw};persons.Add(p);}p.Used=true;map[raw]=p;
            }
            // A row of a short spelling that no reviewer uses any more ("АА Яковлева" next to "Яковлева Александра Алексеевна") is merged into its person.
            var mergedInto=new Dictionary<int,Person>();
            if(options.MatchSurnames)foreach(var p in persons.Where(p=>p.FromSheet&&!p.Used&&Rules.Fullness(p.Name)==0&&Rules.SurnameKey(p.Name)!="").ToList()) {
                var same=persons.Where(o=>o.Used&&Rules.SurnameKey(o.Name)==Rules.SurnameKey(p.Name)&&(Rules.Initials(p.Name)==""||Rules.InitialsAgree(o.Name,p.Name))).ToList();
                if(same.Count!=1)continue;
                persons.Remove(p);mergedInto[p.Row]=same[0];result.PeopleMerges.Add("Строка справки «"+p.Name+"» объединена со строкой «"+same[0].Name+"»");
            }
            // Reviewers keep their rows above the totals; a row right under another reviewer, reviewers below the totals (versions 1.4-1.5) and new reviewers
            // take the first free pair of rows. The totals follow the last reviewer, spare rows follow the totals.
            var taken=new List<int>();var moved=new List<Person>();
            foreach(var p in persons.Where(p=>p.FromSheet).OrderBy(p=>p.Row).ToList()){if(p.Row<layout.OldTotals&&taken.All(t=>p.Row>=t+2))taken.Add(p.Row);else moved.Add(p);}
            Func<int> nextRow=()=>{int r=12;while(taken.Any(t=>Math.Abs(t-r)<2))r+=2;taken.Add(r);return r;};
            foreach(var p in moved){int was=p.Row;p.Row=nextRow();layout.RowMap[was]=p.Row;}
            foreach(var p in persons.Where(p=>!p.FromSheet))p.Row=nextRow();
            layout.Totals=Math.Max(42,taken.DefaultIfEmpty(0).Max()+2);
            for(int i=0;i<SparePeople;i++)layout.SpareRows.Add(layout.Totals+2+2*i);
            layout.People.Clear();foreach(var p in persons)layout.People[p.Row]=p.Name;
            foreach(var pair in mergedInto)layout.RowMap[pair.Key]=pair.Value.Row;
            foreach(var pair in layout.SpareNames){Person p;if(map.TryGetValue(pair.Value,out p))layout.RowMap[pair.Key]=p.Row;}
            if(layout.Previous!=null){layout.RowMap[layout.OldTotals]=layout.Totals;layout.RowMap[layout.OldTotals+1]=layout.Totals+1;}
            foreach(var pair in map)layout.Names[pair.Key]=pair.Value.Name;
            layout.NameTable.AddRange(layout.Names);layout.NameTable.AddRange(layout.People.Values.Where(v=>!layout.Names.ContainsKey(v)).Select(v=>new KeyValuePair<string,string>(v,v)));
            // Statistics show the surname; the full name only when two different people share it.
            var used=layout.Names.Values.Concat(options.KeepLegacyReport?Enumerable.Empty<string>():layout.People.Values).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            foreach(string who in used){string surname=Rules.Surname(who);layout.StatKeys[who]=surname==""||used.Count(o=>Rules.SurnameKey(o)==Rules.SurnameKey(who))>1?who:surname;}
            var keys=new List<List<string>>();
            for(int i=0;i<result.Rows.Count;i++){string raw=Rules.CleanName(result.Rows[i].Values[8]),who;if(!layout.Names.TryGetValue(raw,out who))who=raw;var boxes=Rules.BoxKeys(result.Rows[i]);keys.Add(boxes);layout.BoxFiles.Add(new VolumeRecord{Boxes=boxes,List=Rules.BoxList(boxes),Who=who,Date=dates[i]});}
            if(options.ReportReviewersSince.HasValue&&!options.KeepLegacyReport) {
                double since=options.ReportReviewersSince.Value.Date.ToOADate(), cutoff=asOf.ToOADate();
                var reviews=layout.BoxFiles.Where(file=>file.Date.HasValue&&file.Date.Value<=cutoff);
                foreach(var person in reviews.GroupBy(file=>StatKeyOf(file.Who),StringComparer.OrdinalIgnoreCase)) {
                    if(person.Any(file=>file.Date.Value>=since))layout.RecentReviewerKeys.Add(person.Key);
                    else {
                        layout.EarlierReviewerKeys.Add(person.Key);
                        layout.EarlierBoxOwners.AddRange(person.Select(file=>file.Who).Distinct(StringComparer.OrdinalIgnoreCase));
                    }
                }
            }
            // Volumes: date of the last part when every part is checked, reviewer of that part, the first filled kind and boxes.
            foreach(var g in Enumerable.Range(0,result.Rows.Count).GroupBy(i=>result.VolumeKeys[i],StringComparer.Ordinal)) {
                var indices=g.ToList();double? d=indices.All(i=>dates[i].HasValue)?(double?)indices.Max(i=>dates[i].Value):null;int chosen=d.HasValue?indices.First(i=>dates[i]==d):indices[0];
                string raw=d.HasValue?Rules.CleanName(result.Rows[chosen].Values[8]):"",who;if(!layout.Names.TryGetValue(raw,out who))who=raw;
                var boxes=indices.SelectMany(i=>keys[i]).Distinct(StringComparer.Ordinal).ToList();
                if(indices.Count>1)boxes=boxes.OrderBy(k=>k.Substring(0,k.IndexOf('|')),StringComparer.Ordinal).ThenBy(BoxSortKey,StringComparer.Ordinal).ToList();
                layout.VolumeGroups.Add(indices);
                layout.Volumes.Add(new VolumeRecord{Boxes=boxes,List=Rules.BoxList(boxes),Who=who,Raw=raw,Date=d,Issue=indices.Any(i=>issues[i]==1)?1:0,Kind=indices.Select(i=>Text(result.Rows[i].Values[10])).FirstOrDefault(v=>v!="")??"",
                    IsVolume=indices.Any(i=>!Rules.IsUl(result.Rows[i].Values[2],result.Rows[i].Values[3]))});
            }
            // Days are the dates of the main sheet in date order, each with the same number of box slots (at least seven); spare days take dates added after the build.
            var days=dates.Where(v=>v.HasValue).Select(v=>v.Value).Distinct().OrderBy(v=>v).Select(v=>(double?)v).ToList();
            int slots=Math.Max(MinSlots,layout.Volumes.Where(v=>v.IsVolume&&v.Date.HasValue&&v.List!="").GroupBy(v=>v.Date.Value.ToString(Inv)+"|"+v.Who).Select(x=>x.Select(v=>v.List).Distinct().Count()).DefaultIfEmpty(0).Max());
            int col=2;
            foreach(double? day in days.Concat(Enumerable.Repeat((double?)null,SpareDays))){layout.Blocks.Add(new DayBlock{Date=day,Start=col,Slots=slots});col+=slots+2;}
            layout.BlocksEnd=col-1;layout.Shift=layout.OldBlocks.Count>0?layout.BlocksEnd-layout.OldBlocksEnd:0;
            layout.Boxes.AddRange(layout.BoxFiles.SelectMany(v=>v.Boxes).Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(v=>v.Substring(0,v.IndexOf('|')),StringComparer.Ordinal).ThenBy(BoxSortKey,StringComparer.Ordinal));
            layout.BoxCount=layout.Boxes.Count;layout.ManifestStart=Math.Max(48,layout.SpareRows.Max()+6);layout.BoxEnd=layout.ManifestStart+layout.Boxes.Count-1;layout.ManifestEnd=layout.BoxEnd+SpareBoxes;
            int existingEnd=old==null?1:old.Root.Element(N+"sheetData").Elements(N+"row").Elements(N+"c").Select(e=>Column((string)e.Attribute("r")))
                .Where(c=>layout.OldHelper==0||c<layout.OldHelper||c>=layout.OldHelper+layout.OldHelperWidth).DefaultIfEmpty(1).Max();
            if(layout.OldBlocks.Count>0&&existingEnd>layout.OldBlocksEnd)existingEnd+=layout.Shift;
            layout.End=Math.Max(existingEnd,layout.BlocksEnd);
            layout.Helper=Math.Min(16384-HelperWidth,Math.Max(Math.Max(96,layout.End+3),minHelper));return layout;
        }
        DayBlock OldBlockAt(int col){return referenceLayout.OldBlocks.FirstOrDefault(x=>col>=x.Start&&col<=x.Note);}
        string ChooseVolumeField(int h,int rn,List<int> indices,int field,bool reviewedOnly) {
            string d=MergeEngine.ExcelColumn(h+13)+rn,fallback=reviewedOnly?"\"\"":MergeEngine.ExcelColumn(h+field)+(indices[0]+7);
            if(indices.Count>60) {
                string match="MATCH(1,INDEX(("+LocalRange(h+28,7,indices.Max()+7)+"="+MergeEngine.ExcelColumn(h+12)+rn+")*("+LocalRange(h+4,7,indices.Max()+7)+"="+d+"),0),0)";
                return "IF("+d+"=\"\","+fallback+",IFERROR(INDEX("+LocalRange(h+field,7,indices.Max()+7)+","+match+"),"+fallback+"))";
            }
            string f=fallback;foreach(int i in indices.AsEnumerable().Reverse()){string date=MergeEngine.ExcelColumn(h+4)+(i+7);f="IF(AND("+date+"<>\"\","+date+"="+d+"),"+MergeEngine.ExcelColumn(h+field)+(i+7)+","+f+")";}return f;
        }
        // The first filled value among the records of a volume: its kind or boxes, also when the ИУЛ row has none.
        string FirstFilled(int h,int rn,List<int> indices,int field) {
            if(indices.Count>60) {
                int lastRow=indices.Max()+7;string values=LocalRange(h+field,7,lastRow);
                return "IFERROR(INDEX("+values+",MATCH(1,INDEX(("+LocalRange(h+28,7,lastRow)+"="+MergeEngine.ExcelColumn(h+12)+rn+")*("+values+"<>\"\"),0),0)),\"\")";
            }
            string f="\"\"";foreach(int i in indices.AsEnumerable().Reverse()){string c=MergeEngine.ExcelColumn(h+field)+(i+7);f="IF("+c+"<>\"\","+c+","+f+")";}return f;
        }
        // A volume belongs to every box on any of its parts. Build the membership once, then
        // select each manifest key once, including the spare boxes filled by edits in Excel.
        void WriteVolumeBoxUnions(Grid grid,int h) {
            var l=referenceLayout;
            grid.Set(6,h+PartBoxes,PartBoxesHeader,bodyStyle);
            var volumes=Enumerable.Range(0,l.VolumeGroups.Count).Where(j=>l.VolumeGroups[j].Count>1).ToList();
            if(volumes.Count==0)return;
            const int perChunk=64;
            int manifestSize=l.ManifestEnd-l.ManifestStart+1;
            int chunks=(manifestSize+perChunk-1)/perChunk;
            if((long)chunks*volumes.Count+6>1048576)
                throw new InvalidDataException("Число сочетаний томов и коробов превышает вместимость справки Excel.");
            int firstShared=l.Previous==null?0:l.Previous.Descendants(N+"f")
                .Where(f=>(string)f.Attribute("t")=="shared")
                .Where(f=>{int col=Column((string)f.Parent.Attribute("r"));return col<l.OldHelper||col>=l.OldHelper+l.OldHelperWidth;})
                .Select(f=>(int?)f.Attribute("si")??-1).DefaultIfEmpty(-1).Max()+1;
            string keyCol=MergeEngine.ExcelColumn(h),partsCol=MergeEngine.ExcelColumn(h+PartBoxes);
            for(int n=0;n<volumes.Count;n++) {
                int j=volumes[n];var indices=l.VolumeGroups[j];
                string packed=l.BoxFiles[indices[0]].List, previous=keyCol+(indices[0]+7);
                foreach(int i in indices.Skip(1)) {
                    int row=i+7;string current=keyCol+row,list=l.BoxFiles[i].List;
                    if(list!=""&&!packed.Contains(list))packed=packed==""?list:packed+list.Substring(1);
                    if(packed.Length>32767)throw new InvalidDataException("Список коробов одного тома превышает длину ячейки Excel.");
                    grid.Set(row,h+PartBoxes,packed,bodyStyle,"IF(OR("+current+"=\"\",ISNUMBER(FIND("+current+","+previous+"))),"+
                        previous+",IF("+previous+"=\"\","+current+","+previous+"&MID("+current+",2,32767)))");
                    previous=partsCol+row;
                }
                var keyCells=new List<string>();var labels=new List<string>();
                var members=new HashSet<string>(l.Volumes[j].Boxes,StringComparer.Ordinal);
                for(int k=0;k<chunks;k++) {
                    int start=7+k*volumes.Count,row=start+n;
                    grid.Set(row,h+UnionInput,packed,bodyStyle,previous);
                    string input=MergeEngine.ExcelColumn(h+UnionInput)+row;
                    var keys=new List<string>();var captions=new List<string>();
                    var cached=new List<string>();
                    for(int b=k*perChunk;b<Math.Min(manifestSize,(k+1)*perChunk);b++) {
                        if(b<l.Boxes.Count&&members.Contains(l.Boxes[b]))cached.Add(l.Boxes[b]);
                        if(n!=0)continue;  // the rest of this range uses the same relative Excel formula
                        string manifest="$"+MergeEngine.ExcelColumn(h+44)+"$"+(l.ManifestStart+b);
                        string present="ISNUMBER(FIND("+manifest+","+input+"))";
                        keys.Add("IF("+present+",MID("+manifest+",2,99),\"\")");
                        captions.Add("IF("+present+",$"+MergeEngine.ExcelColumn(h+BoxCaption)+"$"+(l.ManifestStart+b)+",\"\")");
                    }
                    WriteUnionChunk(grid,row,h+UnionKeys,start,volumes.Count,firstShared+2*k,
                        string.Concat(cached.Select(key=>key+";")),keys);
                    WriteUnionChunk(grid,row,h+UnionLabels,start,volumes.Count,firstShared+2*k+1,
                        string.Concat(cached.Select(key=>", "+Rules.BoxDisplay(key))),captions);
                    keyCells.Add(MergeEngine.ExcelColumn(h+UnionKeys)+row);
                    labels.Add(MergeEngine.ExcelColumn(h+UnionLabels)+row);
                }
                var volume=l.Volumes[j];string union=string.Join("&",keyCells);
                grid.Set(j+7,h+39,volume.List,bodyStyle,"IF(("+union+")=\"\","+previous+",\";\"&"+union+")");
                grid.Set(j+7,h+41,Rules.BoxListDisplay(volume.List),bodyStyle,"MID("+string.Join("&",labels)+",3,32767)");
            }
        }

        void WriteUnionChunk(Grid grid,int row,int col,int start,int count,int id,string cache,List<string> terms) {
            grid.Set(row,col,cache,bodyStyle,string.Join("&",terms));
            if(count<=1)return;
            var f=grid.Rows[row][col].Element(N+"f");string letter=MergeEngine.ExcelColumn(col);
            f.SetAttributeValue("t","shared");f.SetAttributeValue("si",id);
            if(row==start)f.SetAttributeValue("ref",letter+start+":"+letter+(start+count-1));
        }

        void ReferenceVolume(Grid grid,int h,int rn,int j,List<int> indices) {
            var v=referenceLayout.Volumes[j];string display=Rules.BoxListDisplay(v.List);
            grid.Set(rn,h+37,v.Raw,bodyStyle,ChooseVolumeField(h,rn,indices,9,true));grid.Set(rn,h+38,v.Kind,bodyStyle,FirstFilled(h,rn,indices,8));
            string rawRef=MergeEngine.ExcelColumn(h+37)+rn,keyRef=MergeEngine.ExcelColumn(h+39)+rn,whoRef=MergeEngine.ExcelColumn(h+40)+rn,dRef=MergeEngine.ExcelColumn(h+13)+rn,volumeRef=MergeEngine.ExcelColumn(h+2)+rn,names=NamesRange(h);
            grid.Set(rn,h+40,v.Who,bodyStyle,"IF("+rawRef+"=\"\",\"\",IFERROR(VLOOKUP("+Exact(rawRef)+","+names+",2,FALSE),"+rawRef+"))");
            // Boxes are shown as "45пд" or "45пд, 46пд": ";ПД|45;ПД|46;" without the kind keys, the kind in lower case after each number.
            if(indices.Count==1) {
                string fileBoxes=MergeEngine.ExcelColumn(h)+(indices[0]+7);
                grid.Set(rn,h+39,v.List,bodyStyle,"IF("+fileBoxes+"=\"\",\"\","+fileBoxes+")");
                string kindOf="MID("+keyRef+",2,FIND(\"|\","+keyRef+")-2)",numbersOf="SUBSTITUTE("+keyRef+",\";\"&"+kindOf+"&\"|\",\";\")";
                grid.Set(rn,h+41,display,bodyStyle,"IF("+keyRef+"=\"\",\"\",SUBSTITUTE(MID("+numbersOf+",2,LEN("+numbersOf+")-2),\";\",LOWER("+kindOf+")&\", \")&LOWER("+kindOf+"))");
            }
            bool dated=v.IsVolume&&v.Date.HasValue&&v.Who!="";int unique=dated&&v.List!=""&&!referenceLayout.Volumes.Take(j).Any(o=>o.IsVolume&&o.List==v.List&&o.Who==v.Who&&o.Date==v.Date)?1:0;
            // Keys "date|reviewer" let the day cells compare one column instead of three; a record of the day is shown once per box list.
            string day=dated?v.Date.Value.ToString(Inv)+"|"+v.Who:"",tripleRef=MergeEngine.ExcelColumn(h+6)+rn,dayKey=dRef+"&\"|\"&"+whoRef;
            grid.Set(rn,h+6,dated&&v.List!=""?v.List+"|"+day:"",bodyStyle,"IF(OR("+volumeRef+"=0,"+dRef+"=\"\","+keyRef+"=\"\","+whoRef+"=\"\"),\"\","+keyRef+"&\"|\"&"+dayKey+")");
            grid.Set(rn,h+42,unique,intStyle,"IF("+tripleRef+"=\"\",0,IF(MATCH("+tripleRef+","+LocalRange(h+6,7,rn)+",0)="+(j+1)+",1,0))");
            grid.Set(rn,h+26,unique==1?day:"",bodyStyle,"IF("+MergeEngine.ExcelColumn(h+42)+rn+"=1,"+dayKey+",\"\")");
            grid.Set(rn,h+27,day,bodyStyle,"IF(OR("+volumeRef+"=0,"+dRef+"=\"\","+whoRef+"=\"\"),\"\","+dayKey+")");
            grid.Set(rn,h+43,StatKeyOf(v.Who),bodyStyle,"IF("+rawRef+"=\"\",\"\",IFERROR(VLOOKUP("+Exact(rawRef)+","+names+",3,FALSE),"+rawRef+"))");
        }
        static string EscapeCriterion(string text){return text.Replace("~","~~").Replace("*","~*").Replace("?","~?");}
        // A text used as a COUNTIF criterion or a lookup value matches itself only: ~ * ? are escaped.
        static string Exact(string text){return "SUBSTITUTE(SUBSTITUTE(SUBSTITUTE("+text+",\"~\",\"~~\"),\"*\",\"~*\"),\"?\",\"~?\")";}
        // The number of boxes named in the main sheet, kept live by the reference sheet.
        string RegisterBoxes(){return "'Справка по томам'!$"+MergeEngine.ExcelColumn(referenceLayout.Helper+44)+"$3";}
        static string BoxSortKey(string key){return Regex.Replace(key.Substring(key.IndexOf('|')+1),@"[0-9]+",m=>m.Value.PadLeft(Rules.MaxBoxIdLength,'0'));}
        static object BoxLabel(string key) {
            string id=key.Substring(key.IndexOf('|')+1);int number;
            return int.TryParse(id,NumberStyles.None,Inv,out number)?(object)number:id;
        }
        void WriteReference(Grid calculations,int h,int summaryReportEnd) {
            var l=referenceLayout;var g=new Grid();var old=l.Previous;var notes=new List<Tuple<int,DayBlock,XElement>>();var kept=new List<Tuple<int,int,XElement>>();
            Func<XElement,bool> typed=c=>c.Element(N+"f")==null&&Text(Value(c))!="";
            if(old!=null)foreach(var row in old.Root.Element(N+"sheetData").Elements(N+"row")){
                int rn=(int)row.Attribute("r");g.Templates[rn]=new XElement(row);
                foreach(var c in row.Elements(N+"c")){
                    int col=Column((string)c.Attribute("r"));if(l.OldHelper>0&&col>=l.OldHelper&&col<l.OldHelper+l.OldHelperWidth)continue;
                    // Notes stay with their day and person; other cells of the days are rebuilt, text typed among them is kept.
                    var block=rn>=8&&rn<=l.OldDayEnd?OldBlockAt(col):null;
                    if(block!=null){if(col==block.Note&&rn>=10)notes.Add(Tuple.Create(rn,block,c));else if(l.Ours&&rn>=12&&typed(c))kept.Add(Tuple.Create(rn,col,c));continue;}
                    // User cells beside the box table move with it, cells below it move down as it grows.
                    if(l.OldHelper>0&&rn>l.OldDayEnd&&rn<=l.OldEnd&&col<=Math.Max(l.End,l.OldBlocksEnd)){if(l.Ours&&col>8&&typed(c))kept.Add(Tuple.Create(rn+l.ManifestStart-l.OldStart,col,c));continue;}
                    if(l.Ours&&rn>l.OldEnd){kept.Add(Tuple.Create(rn+Math.Max(0,l.ManifestEnd-l.OldEnd),col,c));continue;}
                    if(rn>=8&&rn<=l.OldDayEnd) {
                        // Names and totals labels of column A are written anew.
                        if(col==1&&rn>=12)continue;
                        if(l.OldBlocks.Count>0&&col>l.OldBlocksEnd)col+=l.Shift;
                    }
                    var cell=new XElement(c);cell.SetAttributeValue("r",MergeEngine.ExcelColumn(col)+rn);
                    if(!g.Rows.ContainsKey(rn))g.Rows[rn]=new SortedDictionary<int,XElement>();g.Rows[rn][col]=cell;
                }
            }
            foreach(var row in calculations.Rows)foreach(var cell in row.Value.Where(c=>c.Key>=h&&c.Key<h+HelperWidth)){if(!g.Rows.ContainsKey(row.Key))g.Rows[row.Key]=new SortedDictionary<int,XElement>();g.Rows[row.Key][cell.Key]=new XElement(cell.Value);}
            g.Set(6,h+45,"Проверяющий в файлах",bodyStyle);g.Set(6,h+46,"Проверяющий в справке",bodyStyle);g.Set(6,h+47,"Фамилия в статистике",bodyStyle);g.Set(6,h+29,"Новый короб в учёте",bodyStyle);g.Set(6,h+44,"Ключ короба в учёте",bodyStyle);g.Set(6,h+26,"Запись дня для ячеек коробов",bodyStyle);g.Set(6,h+27,"Дата и проверяющий тома",bodyStyle);
            int n=7;foreach(var map in l.NameTable){g.Set(n,h+45,map.Key,bodyStyle);g.Set(n,h+46,map.Value,bodyStyle);g.Set(n++,h+47,StatKeyOf(map.Value),bodyStyle);}
            // The criteria ranges for «Прочие» start after the regular lookup table.
            int otherStart=n;
            foreach(string key in l.EarlierReviewerKeys)g.Set(n++,h+45,EscapeCriterion(key),bodyStyle);
            n=otherStart;
            foreach(string owner in l.EarlierBoxOwners)g.Set(n++,h+46,EscapeCriterion(owner),bodyStyle);
            int last=l.Volumes.Count+6;string volumeFlags=LocalRange(h+2,7,last);
            string dates=LocalRange(h+13,7,last),keys=LocalRange(h+39,7,last),display=LocalRange(h+41,7,last),slotKeys=LocalRange(h+26,7,last),dayKeys=LocalRange(h+27,7,last),isv=","+volumeFlags+",1";
            // The first day of the previous sheet is the style template of every day.
            var first=l.OldBlocks.FirstOrDefault()??new DayBlock{Start=2,Slots=MinSlots};
            int label=StyleAt(old,12,1,bodyStyle),num=StyleAt(old,13,first.Total,intStyle),boxStyle=StyleAt(old,12,first.Start,bodyStyle),countStyle=StyleAt(old,13,first.Start,intStyle),head=StyleAt(old,9,first.Start,headStyle);
            if(old==null){g.Set(1,1,"Коробов получено",bodyStyle);g.Set(2,1,"Томов по проекту акта",bodyStyle);g.Set(8,1,"ФИО проверяющего",headStyle);}
            if(l.ReceivedBoxes.HasValue&&BlankReceivedTotal(At(old,1,2)))g.Set(1,2,l.ReceivedBoxes.Value,StyleAt(old,1,2,intStyle));
            if(l.ReceivedVolumes.HasValue&&BlankReceivedTotal(At(old,2,2)))g.Set(2,2,l.ReceivedVolumes.Value,StyleAt(old,2,2,intStyle));
            g.Set(3,1,"ИТОГО коробов проверить",bodyStyle);g.Set(4,1,"ИТОГО томов проверить",bodyStyle);g.Set(l.Totals,1,"ИТОГО проверено коробов",StyleAt(old,l.OldTotals,1,headStyle));g.Set(l.Totals+1,1,"ИТОГО проверено томов",StyleAt(old,l.OldTotals+1,1,headStyle));
            int title=l.ManifestStart-2,header=l.ManifestStart-1;g.Set(title,1,"УЧЁТ ПРОВЕРЕННЫХ КОРОБОВ",headStyle);
            string[] headers={"Вид","Короб","Томов в реестре","Проверено томов","Всего томов по описи","Дата проверки короба","Состояние","Проверил короб"};for(int c=0;c<headers.Length;c++)g.Set(header,c+1,headers[c],headStyle);g.Heights[header]=75;
            var completion=l.Completed;var completedBy=l.CompletedBy;int fileLast=l.BoxFiles.Count+6;string fileDates=LocalRange(h+4,7,fileLast),fileKeys=LocalRange(h,7,fileLast),fileOwners=LocalRange(h+9,7,fileLast);
            if(l.AssignedBoxes.Count>0) {
                g.Set(6,h+AssignedBoxReviewer,"Назначенный проверяющий короба",bodyStyle);
                g.Set(6,h+AssignedBoxDate,"Первая проверка короба назначенным проверяющим",bodyStyle);
            }
            for(int i=0;i<=l.ManifestEnd-l.ManifestStart;i++) {
                int row=l.ManifestStart+i;bool spare=i>=l.Boxes.Count;string key=spare?"":l.Boxes[i],a="$A"+row;
                // A file belongs to every box of its list: ";ПД|45;ПД|46;" contains ";ПД|45;".
                string k=a+"&\"|\"&UPPER($B"+row+"&\"\")",inList="ISNUMBER(SEARCH(\";\"&"+k+"&\";\","+fileKeys+"))",volumeCriteria="\"*;\"&"+k+"&\";*\"";
                Func<string,string> live=f=>spare?"IF("+a+"=\"\",\"\","+f+")":f;
                object volumes="",checkedVolumes="",date="",state="";
                string owner="";
                BoxReviewer assigned=null;
                if(spare) {
                    // A box typed in the main sheet after the build: the next number that the table does not have yet.
                    string found=MergeEngine.ExcelColumn(h+29)+row;
                    g.Set(row,h+29,"",bodyStyle,"IFERROR(INDEX("+fileKeys+",_xlfn.AGGREGATE(15,6,(ROW("+fileKeys+")-6)/("+LocalRange(h+25,7,fileLast)+"=1),"+(i-l.Boxes.Count+1)+")),\"\")");
                    g.Set(row,1,"",bodyStyle,"IF("+found+"=\"\",\"\",MID("+found+",2,FIND(\"|\","+found+")-2))");
                    string id="MID("+found+",FIND(\"|\","+found+")+1,LEN("+found+")-FIND(\"|\","+found+")-1)",number="VALUE("+id+")";
                    g.Set(row,2,"",intStyle,"IF("+found+"=\"\",\"\",IFERROR(IF(TEXT("+number+",\"0\")="+id+","+number+","+id+"),"+id+"))");
                    g.Set(row,5,null,StyleAt(old,row,l.ManifestColumn,intStyle));
                } else {
                    var members=l.Volumes.Where(v=>v.IsVolume&&v.Boxes.Contains(key)).ToList();
                    var files=l.BoxFiles.Where(v=>v.Boxes.Contains(key)).ToList();
                    var checkedFiles=files.Where(v=>v.Date.HasValue).ToList();
                    int completeVolumes=members.Count(v=>v.Date.HasValue);
                    bool complete=checkedFiles.Count==files.Count&&files.Count>0&&completeVolumes==members.Count;
                    double? finished=complete?(double?)files.Concat(members).Max(v=>v.Date.Value):null;
                    l.AssignedBoxes.TryGetValue(key,out assigned);
                    if(finished.HasValue)
                        owner=assigned!=null?assigned.Name:checkedFiles.OrderBy(v=>v.Date.Value).First().Who;
                    completion[key]=finished;
                    completedBy[key]=owner;
                    object expected;l.Expected.TryGetValue(key,out expected);
                    g.Set(row,1,key.Split('|')[0],bodyStyle);g.Set(row,2,BoxLabel(key),intStyle);g.Set(row,5,expected,StyleAt(old,row,l.ManifestColumn,intStyle));g.Set(row,h+44,";"+key+";",bodyStyle,"\";\"&"+k+"&\";\"");
                    volumes=members.Count;checkedVolumes=completeVolumes;date=finished.HasValue?(object)finished.Value:"";
                    state=complete?"Проверен":checkedFiles.Count>0?"Проверен частично":"Нет даты и фамилии";
                }
                if(spare)g.Set(row,h+44,"",bodyStyle,"IF("+a+"=\"\",\"\",\";\"&"+k+"&\";\")");
                g.Set(row,h+BoxCaption,spare?"":", "+Rules.BoxDisplay(key),bodyStyle,
                    "IF("+a+"=\"\",\"\",\", \"&$B"+row+"&LOWER("+a+"))");
                string fileCount="COUNTIF("+fileKeys+","+volumeCriteria+")";
                string checkedCount="COUNTIFS("+fileKeys+","+volumeCriteria+","+fileDates+",\">0\")";
                string datedFiles=fileDates+"/("+inList+"*("+fileDates+">0))";
                string datedVolumes=dates+"/(ISNUMBER(SEARCH(\";\"&"+k+"&\";\","+keys+"))*("+volumeFlags+"=1)*("+dates+">0))";
                string firstDate="_xlfn.AGGREGATE(15,6,"+datedFiles+",1)";
                string lastDate="MAX(IFERROR(_xlfn.AGGREGATE(14,6,"+datedFiles+",1),0),IFERROR(_xlfn.AGGREGATE(14,6,"+datedVolumes+",1),0))";
                string dateFormula="IF(AND(C"+row+"=D"+row+","+fileCount+">0,"+checkedCount+"="+fileCount+"),"+lastDate+",\"\")";
                string rawOwner="INDEX("+fileOwners+",MATCH(1,INDEX("+inList+"*("+fileDates+"="+firstDate+"),0),0))";
                string ownerFormula="IFERROR(VLOOKUP("+Exact(rawOwner)+","+NamesRange(h)+",2,FALSE),IFERROR("+rawOwner+",\"\"))";
                if(assigned!=null) {
                    string chosen=MergeEngine.ExcelColumn(h+AssignedBoxReviewer)+row,firstAssigned=MergeEngine.ExcelColumn(h+AssignedBoxDate)+row;
                    string statName="IFERROR(VLOOKUP("+Exact(chosen)+","+NamesRange(h)+",3,FALSE),"+chosen+")";
                    string match=LocalRange(h+1,7,fileLast)+"="+statName;
                    string assignedDate="IFERROR(_xlfn.AGGREGATE(15,6,"+fileDates+"/("+inList+"*("+match+")*("+fileDates+">0)),1),\"\")";
                    g.Set(row,h+AssignedBoxReviewer,assigned.Name,bodyStyle);
                    g.Set(row,h+AssignedBoxDate,assigned.FirstDate,dateStyle,assignedDate);
                    ownerFormula="IF(ISNUMBER("+firstAssigned+"),"+chosen+","+ownerFormula+")";
                }
                g.Set(row,3,volumes,intStyle,live("COUNTIFS("+keys+","+volumeCriteria+isv+")"));g.Set(row,4,checkedVolumes,intStyle,live("COUNTIFS("+keys+","+volumeCriteria+","+dates+",\">0\""+isv+")"));
                g.Set(row,6,date,dateStyle,live(dateFormula));
                g.Set(row,7,state,noteStyle,live("IF(F"+row+"<>\"\",\"Проверен\",IF("+checkedCount+">0,\"Проверен частично\",\"Нет даты и фамилии\"))"));
                g.Set(row,8,owner,bodyStyle,live("IF(F"+row+"=\"\",\"\","+ownerFormula+")"));g.Heights[row]=36;
            }
            // Boxes of the register: a row of the table counts while a file of the main sheet still names its box; a spare row shows a new box.
            string boxKeys=LocalRange(h+44,l.ManifestStart,l.BoxEnd),spareNumbers=LocalRange(2,l.BoxEnd+1,l.ManifestEnd);
            g.Set(2,h+44,"Коробов в реестре",bodyStyle);g.Set(3,h+44,l.BoxCount,intStyle,(l.Boxes.Count==0?"":"SUMPRODUCT(--(COUNTIF("+fileKeys+",\"*\"&"+Exact(boxKeys)+"&\"*\")>0))+")+"SUMPRODUCT(--("+spareNumbers+"<>\"\"))");
            string completed=LocalRange(6,l.ManifestStart,l.ManifestEnd),finishedWho=LocalRange(8,l.ManifestStart,l.ManifestEnd);
            // Reviewers: names of column A stay; spare rows show reviewers that appear in the main sheet after the build.
            foreach(var person in l.People)g.Set(person.Key,1,person.Value,label);
            for(int i=0;i<l.SpareRows.Count;i++)g.Set(l.SpareRows[i],1,"",label,"IFERROR(INDEX("+fileOwners+",_xlfn.AGGREGATE(15,6,(ROW("+fileOwners+")-6)/("+LocalRange(h+7,7,fileLast)+"=1),"+(i+1)+")),\"\")");
            var rows=l.People.Keys.Concat(l.SpareRows).OrderBy(r=>r).ToList();
            for(int b=0;b<l.Blocks.Count;b++) {
                // A day of the build keeps its date, so its notes stay under it. A spare day shows the next date of the main sheet that has no day yet:
                // a date changed to a new day moves its boxes there at once.
                var block=l.Blocks[b];int start=block.Start;string d="$"+MergeEngine.ExcelColumn(start)+"$8";
                if(block.Date.HasValue)g.Set(8,start,block.Date.Value,StyleAt(old,8,first.Start,dateHeadStyle));
                else {
                    var fixedDays=l.Blocks.Where(x=>x.Date.HasValue).ToList();string previous=b>0&&!l.Blocks[b-1].Date.HasValue?"$"+MergeEngine.ExcelColumn(l.Blocks[b-1].Start)+"$8":null;
                    string fresh=fixedDays.Count==0?"":"*ISNA(MATCH("+fileDates+",$B$8:$"+MergeEngine.ExcelColumn(fixedDays.Last().Note)+"$8,0))";
                    string next="IFERROR(_xlfn.AGGREGATE(15,6,"+fileDates+"/(("+fileDates+">"+(previous??"0")+")"+fresh+"),1),\"\")";
                    g.Set(8,start,"",StyleAt(old,8,first.Start,dateHeadStyle),previous==null?next:"IF("+previous+"=\"\",\"\","+next+")");
                }
                for(int slot=0;slot<block.Slots;slot++){int like=first.Start+Math.Min(slot,first.Slots-1);g.Set(9,start+slot,"Короб, вид",StyleAt(old,9,like,head));g.Set(10,start+slot,"Томов за сутки",StyleAt(old,10,like,head));g.Set(11,start+slot,slot+1,StyleAt(old,11,like,intStyle));}
                g.Set(9,block.Total,"Коробов / томов",StyleAt(old,9,first.Total,head));g.Set(9,block.Note,"Примечание",StyleAt(old,9,first.Note,head));
                foreach(int row in rows) {
                    string who;l.People.TryGetValue(row,out who);bool shown=who!=null&&block.Date.HasValue;string personRef="$A"+row,blank="IF(OR("+d+"=\"\","+personRef+"=\"\"),\"\",",dayKey=d+"&\"|\"&"+personRef,dayCriteria=Exact(dayKey);
                    var items=shown?l.Volumes.Where(v=>v.IsVolume&&v.Date==block.Date&&v.Who==who).ToList():new List<VolumeRecord>();var boxList=items.Where(v=>v.List!="").Select(v=>v.List).Distinct().ToList();
                    for(int slot=0;slot<block.Slots;slot++) {
                        int col=start+slot;string cell=MergeEngine.ExcelColumn(col)+row;string list=boxList.Count>slot?boxList[slot]:"";
                        g.Set(row,col,Rules.BoxListDisplay(list),boxStyle,blank+"IFERROR(INDEX("+display+",_xlfn.AGGREGATE(15,6,(ROW("+slotKeys+")-6)/("+slotKeys+"="+dayKey+"),"+(slot+1)+")),\"\"))");
                        // COUNTIFS does not match a criterion over 255 characters (a long box list): such a cell is counted by SUMPRODUCT.
                        g.Set(row+1,col,list==""?(object)"":items.Count(v=>v.List==list),countStyle,"IF("+cell+"=\"\",\"\",IF(LEN("+cell+")>255,SUMPRODUCT(("+display+"="+cell+")*("+dayKeys+"="+dayKey+")),COUNTIFS("+display+","+cell+","+dayKeys+","+dayCriteria+")))");
                    }
                    g.Set(row,block.Total,shown?(object)completion.Count(v=>v.Value==block.Date&&completedBy[v.Key]==who):"",num,blank+"COUNTIFS("+completed+","+d+","+finishedWho+","+Exact(personRef)+"))");
                    g.Set(row+1,block.Total,shown?(object)items.Count:"",num,blank+"COUNTIF("+dayKeys+","+dayCriteria+"))");
                }
                g.Set(l.Totals,block.Total,block.Date.HasValue?(object)completion.Count(v=>v.Value==block.Date):"",StyleAt(old,l.OldTotals,first.Total,num),"IF("+d+"=\"\",\"\",COUNTIF("+completed+","+d+"))");
                g.Set(l.Totals+1,block.Total,block.Date.HasValue?(object)l.Volumes.Count(v=>v.IsVolume&&v.Date==block.Date):"",StyleAt(old,l.OldTotals+1,first.Total,num),"IF("+d+"=\"\",\"\",COUNTIFS("+dates+","+d+isv+"))");
            }
            PlaceNotes(g,notes);
            object receivedBoxes=g.Rows.ContainsKey(1)&&g.Rows[1].ContainsKey(2)?Value(g.Rows[1][2]):null,receivedVolumes=g.Rows.ContainsKey(2)&&g.Rows[2].ContainsKey(2)?Value(g.Rows[2][2]):null;
            g.Set(3,2,receivedBoxes is double?(object)((double)receivedBoxes-completion.Count(v=>v.Value.HasValue)):"",intStyle,"IF(ISNUMBER(B1),B1-COUNTIF("+completed+",\">0\"),\"\")");
            g.Set(4,2,receivedVolumes is double?(object)((double)receivedVolumes-l.Volumes.Count(v=>v.IsVolume&&v.Date.HasValue)):"",intStyle,"IF(ISNUMBER(B2),B2-COUNTIFS("+dates+",\">0\""+isv+"),\"\")");
            g.Set(1,h,CalculationMarker,bodyStyle);g.Set(1,h+2,summaryReportEnd,intStyle);g.Set(1,h+3,l.ManifestStart,intStyle);g.Set(1,h+4,l.ManifestEnd,intStyle);
            if(l.ReceivedTotalsMigrated)g.Set(1,h+ReceivedTotalsColumn,ReceivedTotalsMarker,bodyStyle);
            // A kept cell that would cover a generated one goes down to the first free row of its column; an empty one is dropped.
            foreach(var item in kept) {
                int rn=item.Item1,col=item.Item2;Func<int,bool> taken=r=>g.Rows.ContainsKey(r)&&g.Rows[r].ContainsKey(col);
                if(taken(rn)){if(item.Item3.Element(N+"f")==null&&Text(Value(item.Item3))=="")continue;while(taken(rn))rn++;}
                var cell=new XElement(item.Item3);cell.SetAttributeValue("r",MergeEngine.ExcelColumn(col)+rn);
                if(!g.Rows.ContainsKey(rn))g.Rows[rn]=new SortedDictionary<int,XElement>();g.Rows[rn][col]=cell;
            }
            var doc=old==null?Sheet(g,new[]{Col(1,1,32),Col(2,l.End,14)},false,l.End):new XDocument(old);if(old!=null)doc.Root.Element(N+"sheetData").ReplaceWith(g.Data());
            Dimension(doc).SetAttributeValue("ref","A1:"+MergeEngine.ExcelColumn(h+HelperWidth-1)+g.Rows.Keys.Max());
            var cols=doc.Root.Element(N+"cols");if(cols==null){cols=new XElement(N+"cols");doc.Root.Element(N+"sheetData").AddBeforeSelf(cols);}
            var oldCols=cols.Elements().Where(c=>l.OldHelper==0||(int)c.Attribute("min")<l.OldHelper).ToList();
            Func<int,XElement> oldCol=c=>oldCols.FirstOrDefault(e=>(int)e.Attribute("min")<=c&&(int)e.Attribute("max")>=c);
            // Column widths follow the role of the column in its day (box slot, total or note) as in the first day of the previous sheet.
            var widths=new List<XElement>();
            for(int c=1;c<=l.End;c++) {
                var block=l.Blocks.FirstOrDefault(x=>c>=x.Start&&c<=x.Note);int like=c;
                if(block!=null)like=l.OldBlocks.Count==0?0:c==block.Note?first.Note:c==block.Total?first.Total:first.Start+Math.Min(c-block.Start,first.Slots-1);
                else if(l.OldBlocks.Count>0&&c>l.BlocksEnd)like=c-l.Shift;
                var source=like>0?oldCol(like):null;var e=source!=null?new XElement(source):Col(c,c,c==1?32:block!=null&&c==block.Note?30:14);
                e.SetAttributeValue("min",c);e.SetAttributeValue("max",c);widths.Add(e);
            }
            cols.RemoveNodes();cols.Add(widths);cols.Add(Col(h,h+HelperWidth-1,18,true));
            var merges=MergeCells(doc);
            // Old seven-column days can overlap the rebuilt nine-column days and hide formulas (e.g. BE36:BE37 hides BE37).
            // Rebuild merges only in the generated tables; unrelated user merges above or beside them stay intact.
            int dayArea=Math.Max(l.OldBlocksEnd,l.BlocksEnd),dayEnd=Math.Max(l.OldDayEnd,l.SpareRows.Max()+1);
            merges.Elements().Where(m=>{var r=Regex.Match((string)m.Attribute("ref")??"",@"^([A-Z]+)(\d+):([A-Z]+)(\d+)$");if(!r.Success)return false;
                int left=Column(r.Groups[1].Value),top=int.Parse(r.Groups[2].Value,Inv),bottom=int.Parse(r.Groups[4].Value,Inv);
                return left<=dayArea&&top<=dayEnd&&bottom>=8||left<=8&&top<=Math.Max(l.OldEnd,l.ManifestEnd)&&bottom>=Math.Min(l.OldDayEnd+1,l.ManifestStart-2);}).Remove();
            foreach(var block in l.Blocks)merges.Add(new XElement(N+"mergeCell",new XAttribute("ref",MergeEngine.ExcelColumn(block.Start)+"8:"+MergeEngine.ExcelColumn(block.Note)+"8")));
            Action<int,int,int,int> mergeIfEmpty=(top,left,bottom,right)=>{bool empty=true;for(int r=top;r<=bottom;r++)for(int c=left;c<=right;c++) {
                if(r==top&&c==left)continue;XElement cell;if(g.Rows.ContainsKey(r)&&g.Rows[r].TryGetValue(c,out cell)&&(cell.Element(N+"f")!=null||Text(Value(cell))!=""))empty=false;
            }if(empty)merges.Add(new XElement(N+"mergeCell",new XAttribute("ref",MergeEngine.ExcelColumn(left)+top+":"+MergeEngine.ExcelColumn(right)+bottom)));};
            mergeIfEmpty(8,1,11,1);
            foreach(int row in rows){mergeIfEmpty(row,1,row+1,1);foreach(var block in l.Blocks)mergeIfEmpty(row,block.Note,row+1,block.Note);}
            foreach(var block in l.Blocks){mergeIfEmpty(9,block.Total,11,block.Total);mergeIfEmpty(9,block.Note,11,block.Note);}
            mergeIfEmpty(title,1,title,8);
            merges.SetAttributeValue("count",merges.Elements().Count());PutSheet("Справка по томам",doc);
        }
        // A note goes to the same date (a spare day to a spare day) and to the row of its person. When its date is gone, it joins the note of the previous day with its date in front.
        void PlaceNotes(Grid g,List<Tuple<int,DayBlock,XElement>> notes) {
            var l=referenceLayout;var oldSpare=l.OldBlocks.Where(b=>!b.Date.HasValue).ToList();var newSpare=l.Blocks.Where(b=>!b.Date.HasValue).ToList();var dated=l.Blocks.Where(b=>b.Date.HasValue).ToList();
            foreach(var note in notes) {
                int rn=note.Item1,target;var from=note.Item2;var source=note.Item3;
                if(l.RowMap.TryGetValue(rn,out target))rn=target;else if(l.RowMap.TryGetValue(rn-1,out target)&&rn-1!=l.OldTotals)rn=target+1;
                int spareIndex=oldSpare.IndexOf(from);var to=from.Date.HasValue?l.Blocks.FirstOrDefault(b=>b.Date==from.Date):spareIndex<newSpare.Count?newSpare[spareIndex]:null;string prefix="";
                if(to==null){to=dated.LastOrDefault(b=>from.Date.HasValue&&b.Date<from.Date)??dated.FirstOrDefault()??l.Blocks[0];if(from.Date.HasValue)prefix=DateTime.FromOADate(from.Date.Value).ToString("dd.MM.yyyy",Inv)+": ";}
                if(!g.Rows.ContainsKey(rn))g.Rows[rn]=new SortedDictionary<int,XElement>();
                XElement existing;g.Rows[rn].TryGetValue(to.Note,out existing);string text=Text(Value(source)),before=existing==null?"":Text(Value(existing));
                if(text==""&&existing!=null)continue;
                if(before==""&&prefix==""){var moved=new XElement(source);moved.SetAttributeValue("r",MergeEngine.ExcelColumn(to.Note)+rn);g.Rows[rn][to.Note]=moved;}
                else g.Set(rn,to.Note,before==""?prefix+text:before+"\n"+prefix+text,(int?)source.Attribute("s")??noteStyle);
            }
        }
        static string ReferenceFormula(string formula,int h) {
            return Regex.Replace(formula,@"(?<![A-Z0-9_!])\$?([A-Z]{1,3})\$?\d+(?::\$?([A-Z]{1,3})\$?\d+)?",m=>Column(m.Groups[1].Value)>=h&&Column(m.Groups[1].Value)<h+HelperWidth?"'Справка по томам'!"+m.Value:m.Value);
        }
    }
}

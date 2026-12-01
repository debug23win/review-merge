using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace ReviewMerge {
    // Native XLSX packaging. Formulas are retained; cached values make the file readable before Excel recalculates it.
    public sealed partial class XlsxWriter {
        static readonly XNamespace N="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly XNamespace P="http://schemas.openxmlformats.org/package/2006/relationships";
        static readonly XNamespace C="http://schemas.openxmlformats.org/package/2006/content-types";
        static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
        readonly Dictionary<string,byte[]> entries=new Dictionary<string,byte[]>(StringComparer.Ordinal);
        readonly MergeOptions options;
        public XlsxWriter(MergeOptions options=null){this.options=options??new MergeOptions();}
        XDocument book,rels,types,styles;
        int bodyStyle,headStyle,dateStyle,dateHeadStyle,intStyle,percentStyle,titleStyle,noteStyle;
        readonly Dictionary<int,int> mainDateStyles=new Dictionary<int,int>();
        readonly Dictionary<int,int> mainTextStyles=new Dictionary<int,int>();
        readonly Dictionary<int,int> mainNumberStyles=new Dictionary<int,int>();
        int MainNumberStyle(int original) {
            int id;if(mainNumberStyles.TryGetValue(original,out id))return id;
            var xfs=styles.Root.Element(N+"cellXfs");var xf=new XElement(xfs.Elements().ElementAt(original));
            xf.SetAttributeValue("numFmtId",1);xf.SetAttributeValue("applyNumberFormat",1);
            id=xfs.Elements().Count();xfs.Add(xf);xfs.SetAttributeValue("count",id+1);mainNumberStyles[original]=id;return id;
        }
        RegisterColumns mainColumns;
        // Column of «Замечания устранены» on the main sheet.
        int resolvedColumn;
        int MainTextStyle(int original) {
            int id;if(mainTextStyles.TryGetValue(original,out id))return id;
            var xfs=styles.Root.Element(N+"cellXfs");var xf=new XElement(xfs.Elements().ElementAt(original));
            xf.SetAttributeValue("numFmtId",49);xf.SetAttributeValue("applyNumberFormat",1);
            id=xfs.Elements().Count();xfs.Add(xf);xfs.SetAttributeValue("count",id+1);mainTextStyles[original]=id;return id;
        }
        int MainDateStyle(int original) {
            int id;if(mainDateStyles.TryGetValue(original,out id))return id;
            var xfs=styles.Root.Element(N+"cellXfs");var source=xfs.Elements().ElementAt(original);var xf=new XElement(source);xf.SetAttributeValue("numFmtId",(int)xfs.Elements().ElementAt(dateStyle).Attribute("numFmtId"));xf.SetAttributeValue("applyNumberFormat",1);id=xfs.Elements().Count();xfs.Add(xf);xfs.SetAttributeValue("count",id+1);mainDateStyles[original]=id;return id;
        }
        string mainPath;
        static string Text(object v) {return XlsxReader.Text(v);}
        XDocument Xml(string path) {
            XDocument doc;using(var m=new MemoryStream(entries[path]))using(var r=XmlReader.Create(m,new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null}))doc=XDocument.Load(r);
            if(path.StartsWith("xl/worksheets/",StringComparison.Ordinal))Rules.NumberCells(doc);
            return doc;
        }
        void Store(string path,XDocument xml) {using(var m=new MemoryStream()){xml.Save(m,SaveOptions.DisableFormatting);entries[path]=m.ToArray();}}
        int AddStyle(int font,int fill,int num,bool wrap) {
            var xfs=styles.Root.Element(N+"cellXfs");int id=xfs.Elements().Count();
            xfs.Add(new XElement(N+"xf",new XAttribute("numFmtId",num),new XAttribute("fontId",font),new XAttribute("fillId",fill),new XAttribute("borderId",0),new XAttribute("xfId",0),new XAttribute("applyNumberFormat",1),new XAttribute("applyAlignment",1),new XElement(N+"alignment",new XAttribute("vertical","center"),new XAttribute("wrapText",wrap?1:0))));
            xfs.SetAttributeValue("count",id+1);return id;
        }
        void SetupStyles() {
            styles=Xml("xl/styles.xml");var fonts=styles.Root.Element(N+"fonts");var fills=styles.Root.Element(N+"fills");
            int normal=fonts.Elements().Count();fonts.Add(new XElement(N+"font",new XElement(N+"sz",new XAttribute("val",10)),new XElement(N+"name",new XAttribute("val","Arial")),new XElement(N+"color",new XAttribute("rgb","FF1C2E41"))));
            int bold=normal+1;fonts.Add(new XElement(N+"font",new XElement(N+"b"),new XElement(N+"sz",new XAttribute("val",10)),new XElement(N+"name",new XAttribute("val","Arial")),new XElement(N+"color",new XAttribute("rgb","FFFFFFFF"))));
            int title=normal+2;fonts.Add(new XElement(N+"font",new XElement(N+"b"),new XElement(N+"sz",new XAttribute("val",16)),new XElement(N+"name",new XAttribute("val","Arial"))));fonts.SetAttributeValue("count",normal+3);
            int dark=fills.Elements().Count();fills.Add(new XElement(N+"fill",new XElement(N+"patternFill",new XAttribute("patternType","solid"),new XElement(N+"fgColor",new XAttribute("rgb","FF234564")),new XElement(N+"bgColor",new XAttribute("indexed",64)))));fills.SetAttributeValue("count",dark+1);
            var formats=styles.Root.Element(N+"numFmts");if(formats==null){formats=new XElement(N+"numFmts");styles.Root.AddFirst(formats);}
            int fmt=Math.Max(164,formats.Elements().Select(e=>(int)e.Attribute("numFmtId")).DefaultIfEmpty(163).Max()+1);
            formats.Add(new XElement(N+"numFmt",new XAttribute("numFmtId",fmt),new XAttribute("formatCode","dd.mm.yyyy")));formats.SetAttributeValue("count",formats.Elements().Count());
            bodyStyle=AddStyle(normal,0,0,false);noteStyle=AddStyle(normal,0,0,true);headStyle=AddStyle(bold,dark,0,true);dateStyle=AddStyle(normal,0,fmt,false);dateHeadStyle=AddStyle(bold,dark,fmt,false);intStyle=AddStyle(normal,0,1,false);percentStyle=AddStyle(normal,0,10,false);titleStyle=AddStyle(title,0,0,false);
        }
        static XElement Cell(int row,int col,object value,int style,string formula=null) {
            var cell=new XElement(N+"c",new XAttribute("r",MergeEngine.ExcelColumn(col)+row),new XAttribute("s",style));
            if(formula!=null) {
                cell.Add(new XElement(N+"f",formula.TrimStart('=')));
                if(value is string || value==null)cell.SetAttributeValue("t","str");
                cell.Add(new XElement(N+"v",value==null?"":Convert.ToString(value,Inv)));return cell;
            }
            if(value==null)return cell;
            if(value is double || value is int || value is long || value is decimal)cell.Add(new XElement(N+"v",Convert.ToString(value,Inv)));
            else {cell.SetAttributeValue("t","inlineStr");cell.Add(new XElement(N+"is",new XElement(N+"t",new XAttribute(XNamespace.Xml+"space","preserve"),Convert.ToString(value,Inv))));}
            return cell;
        }
        sealed class Grid {
            public readonly SortedDictionary<int,SortedDictionary<int,XElement>> Rows=new SortedDictionary<int,SortedDictionary<int,XElement>>();
            public readonly Dictionary<int,double> Heights=new Dictionary<int,double>();
            public readonly Dictionary<int,XElement> Templates=new Dictionary<int,XElement>();
            public void Set(int r,int c,object v,int style,string f=null) {if(!Rows.ContainsKey(r))Rows[r]=new SortedDictionary<int,XElement>();Rows[r][c]=Cell(r,c,v,style,f);}
            public XElement Data() {return new XElement(N+"sheetData",Rows.Select(r=>{XElement template;bool exists=Templates.TryGetValue(r.Key,out template);var row=exists?new XElement(N+"row",template.Attributes()):new XElement(N+"row",new XAttribute("r",r.Key));if(Heights.ContainsKey(r.Key)||!exists){row.SetAttributeValue("ht",Heights.ContainsKey(r.Key)?Heights[r.Key]:24);row.SetAttributeValue("customHeight",1);}row.Add(r.Value.Values);return row;}));}
        }
        static XElement Col(int from,int to,double width,bool hidden=false){return new XElement(N+"col",new XAttribute("min",from),new XAttribute("max",to),new XAttribute("width",width),new XAttribute("customWidth",1),new XAttribute("hidden",hidden?1:0));}
        XDocument Sheet(Grid grid,IEnumerable<XElement> columns,bool freeze,int lastCol) {
            int last=grid.Rows.Keys.DefaultIfEmpty(1).Max();
            return new XDocument(new XDeclaration("1.0","utf-8","yes"),new XElement(N+"worksheet",
              new XElement(N+"sheetPr",new XElement(N+"tabColor",new XAttribute("rgb","FF234564"))),
              new XElement(N+"dimension",new XAttribute("ref","A1:"+MergeEngine.ExcelColumn(lastCol)+last)),
              new XElement(N+"sheetViews",new XElement(N+"sheetView",new XAttribute("workbookViewId",0),new XAttribute("showGridLines",0),freeze?new XElement(N+"pane",new XAttribute("ySplit",5),new XAttribute("xSplit",1),new XAttribute("topLeftCell","B6"),new XAttribute("activePane","bottomRight"),new XAttribute("state","frozen")):null)),
              new XElement(N+"sheetFormatPr",new XAttribute("defaultRowHeight",24)),new XElement(N+"cols",columns),grid.Data()));
        }
        string PathFor(string sheetName) {
            var sh=book.Root.Element(N+"sheets").Elements().FirstOrDefault(e=>string.Equals(((string)e.Attribute("name")).Trim(),sheetName.Trim(),StringComparison.OrdinalIgnoreCase));
            if(sh==null)return null;string id=(string)sh.Attribute(R+"id");string p=(string)rels.Root.Elements().First(e=>(string)e.Attribute("Id")==id).Attribute("Target");return p.StartsWith("/")?p.TrimStart('/') : "xl/"+p;
        }
        void PutSheet(string name,XDocument data) {
            string path=PathFor(name);
            if(path!=null)book.Root.Element(N+"sheets").Elements().First(e=>PathFor((string)e.Attribute("name"))==path).SetAttributeValue("name",name);
            if(path==null){
                int n=1;while(entries.ContainsKey("xl/worksheets/sheet"+n+".xml"))n++;
                path="xl/worksheets/sheet"+n+".xml";string rid="mergeSheet"+n;
                while(rels.Root.Elements().Any(e=>(string)e.Attribute("Id")==rid))rid+="x";
                int sid=book.Root.Element(N+"sheets").Elements().Select(e=>(int)e.Attribute("sheetId")).DefaultIfEmpty(0).Max()+1;
                book.Root.Element(N+"sheets").Add(new XElement(N+"sheet",new XAttribute("name",name),new XAttribute("sheetId",sid),new XAttribute(R+"id",rid)));
                rels.Root.Add(new XElement(P+"Relationship",new XAttribute("Id",rid),new XAttribute("Type","http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),new XAttribute("Target","worksheets/sheet"+n+".xml")));
                types.Root.Add(new XElement(C+"Override",new XAttribute("PartName","/"+path),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
            }
            Store(path,data);
        }
        void RemoveGeneratedLogs() {
            foreach(var sheet in book.Root.Element(N+"sheets").Elements().ToList()) {
                string name=(string)sheet.Attribute("name"),path=PathFor(name);string[] expected=null;
                if(name=="История проверок")expected=new[]{"Исходный файл","Полный путь"};
                if(name=="Конфликты свода")expected=new[]{"Документ","Поле","Различия в источниках","Применённое правило"};
                if(name=="Проблемы данных")expected=new[]{"Исходный файл","Строка","Документ","Проблема"};
                if(expected==null)continue;
                var first=Xml(path).Descendants(N+"sheetData").Elements(N+"row").FirstOrDefault();
                var headers=first==null?new string[0]:first.Elements(N+"c").Take(expected.Length).Select(e=>string.Concat(e.Descendants(N+"t").Select(t=>t.Value))).ToArray();
                if(!headers.SequenceEqual(expected))continue;
                RemoveSheet(sheet,path);
            }
        }
        void RemoveSheet(XElement sheet,string path) {
            int index=book.Root.Element(N+"sheets").Elements().TakeWhile(e=>e!=sheet).Count();
            foreach(var n in book.Descendants(N+"definedName").Where(e=>e.Attribute("localSheetId")!=null).ToList()) {
                int local=(int)n.Attribute("localSheetId");if(local==index)n.Remove();else if(local>index)n.SetAttributeValue("localSheetId",local-1);
            }
            string id=(string)sheet.Attribute(R+"id");sheet.Remove();rels.Root.Elements().Where(e=>(string)e.Attribute("Id")==id).Remove();
            types.Root.Elements().Where(e=>(string)e.Attribute("PartName")=="/"+path).Remove();entries.Remove(path);
            entries.Remove(Path.GetDirectoryName(path).Replace('\\','/')+"/_rels/"+Path.GetFileName(path)+".rels");
        }
        static void SetCell(XElement row,XElement value) {
            var old=row.Elements(N+"c").FirstOrDefault(e=>(string)e.Attribute("r")== (string)value.Attribute("r"));
            if(old!=null)old.ReplaceWith(value);else row.Add(value);
        }
        string Ref(string name,string col,int start,int last){return "'"+name.Replace("'","''")+"'!$"+col+"$"+start+":$"+col+"$"+last;}
        public void Save(string firstFile,string output,string mainName,DateTime asOf,MergeResult result,Action<int,string> progress,CancellationToken token,string reportFileName=null) {
            using(var s=File.OpenRead(firstFile))using(var z=new ZipArchive(s,ZipArchiveMode.Read))foreach(var e in z.Entries){using(var m=new MemoryStream())using(var es=e.Open()){es.CopyTo(m);entries[e.FullName]=m.ToArray();}}
            book=Xml("xl/workbook.xml");rels=Xml("xl/_rels/workbook.xml.rels");types=Xml("[Content_Types].xml");
            var pr=book.Root.Element(N+"workbookPr");if(pr!=null && ((string)pr.Attribute("date1904")=="1" || (string)pr.Attribute("date1904")=="true"))throw new InvalidDataException("Первый файл использует систему дат 1904. Выберите первым файл с системой дат 1900.");
            string tracked=SummaryTab.Tracked(book);
            PrepareSummaryTab(mainName);
            PrepareRemarksCarry(firstFile,mainName,tracked,asOf,progress,token);
            if(options.KeepLegacyReport)SaveRemarkSnapshot(null);
            SetupStyles();mainColumns=result.Columns;mainPath=PathFor(mainName);var main=Xml(mainPath);string actualName=(string)book.Root.Element(N+"sheets").Elements().First(e=>PathFor((string)e.Attribute("name"))==mainPath).Attribute("name");
            string volumeHeader=XlsxReader.Normal(Value(At(main,result.HeaderRow,13))).Replace(" ","");
            if(mainColumns.HasVolumeNumber&&volumeHeader!="НОМЕРТОМА"&&volumeHeader!="№ТОМА")InsertVolumeColumn(main,actualName,result.HeaderRow,result.StartRow);
            int first=result.StartRow;var data=main.Root.Element(N+"sheetData");
            var existing=data.Elements(N+"row").ToDictionary(e=>(int)e.Attribute("r"));
            // New documents follow the last row that holds a value or a formula; rows below it that only carry formatting are reused.
            Func<XElement,bool> holds=e=>e.Elements(N+"c").Any(c=>c.Element(N+"f")!=null||!string.IsNullOrEmpty(Convert.ToString(Value(c),Inv)));
            int next=Math.Max(first-1,existing.Where(p=>holds(p.Value)).Select(p=>p.Key).DefaultIfEmpty(first-1).Max())+1;
            var rowNumbers=result.Rows.Select(r=>r.TargetRow!=null?r.TargetRow.Row:next++).ToList();
            int last=Math.Max(existing.Keys.DefaultIfEmpty(first).Max(),rowNumbers.DefaultIfEmpty(first).Max());
            if(last>1048576)throw new InvalidDataException("В сводном документе недостаточно свободных строк Excel для новых документов.");
            string[] legacyHeaders={"Ключ короба (формула)","Первая строка короба","Первая проверка короба","Документ проверен","Дата для статистики","Есть замечания","Первая дата из источников"};
            bool ourHelpers=Enumerable.Range(0,7).All(i=>Text(Value(At(main,result.HeaderRow,mainColumns.Count+1+i)))==legacyHeaders[i]);
            if(ourHelpers) RemoveLegacyHelpers(main,mainColumns.Count+1);
            FormatIdentifierColumn(main,first,12);
            if(mainColumns.HasVolumeNumber) FormatIdentifierColumn(main,first,13);
            resolvedColumn=ResolvedColumn(main,result.HeaderRow,first);
            var sourceStyles=new Dictionary<int,int>();
            var sample=data.Elements(N+"row").FirstOrDefault(e=>(int)e.Attribute("r")==first);
            if(sample!=null)foreach(var c in sample.Elements(N+"c")){int col=Column((string)c.Attribute("r"));sourceStyles[col]=(int?)c.Attribute("s")??0;}
            var boxKeys=new List<List<string>>();var dates=new List<double?>();var issues=new List<int>();var checkedFlags=new List<int>();
            foreach(var r in result.Rows){
                int checked_=Text(r.Values[8])!=""?1:0;double? date=checked_==1?XlsxReader.DateSerial(r.Values[9]):null;
                // «Примечание» (T) is a remark only when the option says so.
                int issue=HasPdRemark(r,options.NotesCount)?1:0;
                boxKeys.Add(Rules.BoxKeys(r.Values[10],r.Values[11]));dates.Add(date);issues.Add(issue);checkedFlags.Add(checked_);
            }
            for(int i=0;i<result.Rows.Count;i++){
                token.ThrowIfCancellationRequested();int rn=rowNumbers[i];var row=result.Rows[i];XElement xmlrow;
                bool keep=existing.TryGetValue(rn,out xmlrow);if(!keep){xmlrow=new XElement(N+"row",new XAttribute("r",rn));existing[rn]=xmlrow;data.Add(xmlrow);}
                WriteMainRow(xmlrow,rn,keep&&row.TargetRow!=null,row,row.TargetRow,sourceStyles);
                // A document repeated in the consolidated book gets the same review data in every repeated row.
                foreach(var copy in row.TargetDuplicates){XElement other;if(existing.TryGetValue(copy.Row,out other))WriteMainRow(other,copy.Row,true,row,copy,sourceStyles);}
            }
            // A row of column numbers among the data keeps its numbers: 10 in J, where an earlier build could put a date.
            foreach(int rn in result.NumberRows){XElement numbers;if(!existing.TryGetValue(rn,out numbers))continue;var j=numbers.Elements(N+"c").FirstOrDefault(e=>Column((string)e.Attribute("r"))==10);
                if(j!=null&&Text(Value(j))!="10"){SetCell(numbers,Cell(rn,10,10.0,StyleAt(main,rn,9,bodyStyle)));var sorted=numbers.Elements(N+"c").OrderBy(e=>Column((string)e.Attribute("r"))).ToList();sorted.Remove();numbers.Add(sorted);}}
            int maxCol=Math.Max(mainColumns.Count,data.Elements(N+"row").Elements(N+"c").Select(e=>Column((string)e.Attribute("r"))).DefaultIfEmpty(mainColumns.Count).Max());
            var dimension=main.Root.Element(N+"dimension");if(dimension==null){dimension=new XElement(N+"dimension");var sheetPr=main.Root.Element(N+"sheetPr");if(sheetPr!=null)sheetPr.AddAfterSelf(dimension);else main.Root.AddFirst(dimension);}dimension.SetAttributeValue("ref","A1:"+MergeEngine.ExcelColumn(maxCol)+last);
            var filter=main.Root.Element(N+"autoFilter");
            if(filter!=null){string right=Regex.Match((string)filter.Attribute("ref")??"",@":\$?([A-Z]+)").Groups[1].Value;filter.SetAttributeValue("ref","A"+result.HeaderRow+":"+MergeEngine.ExcelColumn(Math.Max(Math.Max(mainColumns.Count,resolvedColumn),Column(right)))+last);}
            Store(mainPath,main);progress(65,"Данные проверки объединены. Статистика рассчитывается на листе «"+summaryTab+"»");
            RemoveGeneratedLogs();WriteCurrentSummary(actualName,result,asOf,rowNumbers,boxKeys,dates,issues,checkedFlags,reportFileName??output,firstFile,token);
            if(!options.KeepLegacyReport&&HighlightEstimates(main,result,rowNumbers,asOf.ToOADate()))Store(mainPath,main);
            if(!options.KeepLegacyReport)progress(82,"Пересозданы 4 отчётных листа: "+summaryTab+", Стат. по типам, Стат. по зам., Итоги работы.");
            Finish(output,result,asOf,progress,token);
        }
        const string EstimateHighlight="N(\"ReviewMerge.EstimateRemarks\")=0";
        bool HighlightEstimates(XDocument main,MergeResult result,List<int> rowNumbers,double cutoff) {
            bool changed=false;
            var formats=main.Root.Elements(N+"conditionalFormatting").ToList();
            foreach(var format in formats) {
                var rules=format.Elements(N+"cfRule").Where(r=>(string)r.Element(N+"formula")==EstimateHighlight).ToList();
                if(rules.Count==0)continue;
                rules.Remove();
                if(!format.Elements(N+"cfRule").Any())format.Remove();
                changed=true;
            }

            var selected=new SortedSet<int>();
            for(int i=0;i<referenceLayout.Volumes.Count;i++) {
                var volume=referenceLayout.Volumes[i];
                if(!volume.Estimate||!IsRemarkedVolume(volume,cutoff))continue;
                foreach(int file in referenceLayout.VolumeGroups[i]) {
                    selected.Add(rowNumbers[file]);
                    foreach(var copy in result.Rows[file].TargetDuplicates)selected.Add(copy.Row);
                }
            }
            if(selected.Count==0)return changed;

            var rows=selected.ToList();
            var ranges=new List<string>();
            for(int i=0;i<rows.Count;i++) {
                int first=rows[i];
                while(i+1<rows.Count&&rows[i+1]==rows[i]+1)i++;
                ranges.Add("C"+first+(first==rows[i]?"":":C"+rows[i]));
            }
            // Keep each disjoint range list small and preserve the priority order of the other rules.
            const int chunkSize=150;
            int ruleCount=(ranges.Count+chunkSize-1)/chunkSize;
            int priority=ruleCount;
            foreach(var existing in main.Root.Descendants().Where(e=>e.Name.LocalName=="cfRule"&&e.Attribute("priority")!=null)
                .OrderBy(e=>(int)e.Attribute("priority")).ToList())existing.SetAttributeValue("priority",++priority);
            int color=RdPart("dxfs","pd-estimate-text",()=>new XElement(N+"dxf",
                new XElement(N+"font",new XElement(N+"color",new XAttribute("rgb",Blue)))));
            string[] following={"dataValidations","hyperlinks","printOptions","pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks",
                "customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects",
                "controls","webPublishItems","tableParts","extLst"};
            var before=main.Root.Elements().FirstOrDefault(e=>following.Contains(e.Name.LocalName));
            for(int i=0;i<ruleCount;i++) {
                var rule=new XElement(N+"conditionalFormatting",new XAttribute("sqref",string.Join(" ",ranges.Skip(i*chunkSize).Take(chunkSize))),
                    new XElement(N+"cfRule",new XAttribute("type","expression"),new XAttribute("dxfId",color),new XAttribute("priority",i+1),
                        new XElement(N+"formula",EstimateHighlight)));
                if(before==null)main.Root.Add(rule);else before.AddBeforeSelf(rule);
            }
            return true;
        }
        void WriteMainRow(XElement xmlrow,int rn,bool keep,MergedRow row,SourceRow source,Dictionary<int,int> sourceStyles) {
            object[] previous=source==null?null:source.Written??source.Values;
            int noteLines=Math.Max(Text(row.Values[18]).Split('\n').Length,Text(row.Values[19]).Split('\n').Length);
            bool notesChanged=!keep||previous==null||Text(previous[18])!=Text(row.Values[18])||Text(previous[19])!=Text(row.Values[19]);
            if(noteLines>1&&notesChanged){xmlrow.SetAttributeValue("ht",Math.Min(120,Math.Max(30,noteLines*15)));xmlrow.SetAttributeValue("customHeight",1);}
            for(int logical=keep?9:1;logical<=20;logical++){
                int col=mainColumns.Physical(logical);
                var old=xmlrow.Elements(N+"c").FirstOrDefault(e=>Column((string)e.Attribute("r"))==col);
                if(logical!=10&&keep&&previous!=null&&Text(previous[logical-1])==Text(row.Values[logical-1]))continue;
                int style=old!=null?(int?)old.Attribute("s")??0:sourceStyles.ContainsKey(col)?sourceStyles[col]:bodyStyle;
                if(old==null){if(logical==10)style=dateStyle;if(logical>=13&&logical<=18)style=intStyle;if(logical>=19)style=noteStyle;}
                if(logical==12)style=MainTextStyle(style);
                object value=row.Values[logical-1];if(logical==10){style=MainDateStyle(style);if(old!=null&&old.Element(N+"f")!=null&&previous!=null&&Text(previous[logical-1])==Text(value)){old.SetAttributeValue("s",style);continue;}double? serial=XlsxReader.DateSerial(value);if(serial.HasValue)value=serial.Value;}
                SetCell(xmlrow,Cell(rn,col,value,style));
            }
            if(resolvedColumn>0) {
                // «Замечания устранены»: 1 stays a number, a date gets the date format; an unchanged cell keeps its formatting.
                var old=xmlrow.Elements(N+"c").FirstOrDefault(e=>Column((string)e.Attribute("r"))==resolvedColumn);object value=row.Resolved;
                int oldStyle=old!=null?(int?)old.Attribute("s")??0:0;
                bool numericMark=(value is double||value is int||value is long)&&!XlsxReader.DateSerial(value).HasValue;
                bool repairNumberFormat=numericMark&&old!=null&&(int?)styles.Root.Element(N+"cellXfs").Elements().ElementAt(oldStyle).Attribute("numFmtId")!=1;
                if(repairNumberFormat||!(keep&&source!=null&&Text(source.Resolved)==Text(value))&&!(value==null&&old==null)) {
                    int style=old!=null?(int?)old.Attribute("s")??0:sourceStyles.ContainsKey(resolvedColumn)?sourceStyles[resolvedColumn]:bodyStyle;double? serial=XlsxReader.DateSerial(value);
                    if(serial.HasValue){value=serial.Value;style=MainDateStyle(style);}else{double n;if(value is string&&double.TryParse(((string)value).Replace(',','.'),NumberStyles.Float,Inv,out n))value=n;if(value is double||value is int||value is long)style=MainNumberStyle(style);}
                    SetCell(xmlrow,Cell(rn,resolvedColumn,value,style));
                }
            }
            if(mainColumns.HasVolumeNumber) {
                var old=xmlrow.Elements(N+"c").FirstOrDefault(e=>Column((string)e.Attribute("r"))==13);
                int style=MainTextStyle(old!=null?(int?)old.Attribute("s")??0:sourceStyles.ContainsKey(13)?sourceStyles[13]:bodyStyle);
                if(old!=null&&old.Element(N+"f")!=null&&source!=null&&Text(source.VolumeNumber)==Text(row.VolumeNumber))old.SetAttributeValue("s",style);
                else SetCell(xmlrow,Cell(rn,13,Text(row.VolumeNumber)==""?null:row.VolumeNumber,style));
            }
            /* Calculation cells belong on the reference sheet, outside the main register. */
            var sorted=xmlrow.Elements(N+"c").OrderBy(e=>Column((string)e.Attribute("r"))).ToList();sorted.Remove();xmlrow.Add(sorted);
        }
        // «Замечания устранены» is found by its header after the notes; a missing column is added after the last filled header,
        // so user columns stay where they are. The numbering row and the hint row above the header get its cells too.
        // The legacy layout (--keep-legacy-columns) gets no new column: 0 means there is none.
        int ResolvedColumn(XDocument main,int header,int first) {
            var rows=main.Root.Element(N+"sheetData").Elements(N+"row").ToDictionary(r=>(int)r.Attribute("r"));int notes=mainColumns.Physical(20);
            XElement head;if(!rows.TryGetValue(header,out head))return 0;
            foreach(var c in head.Elements(N+"c")){int col=Column((string)c.Attribute("r"));if(col>notes&&Rules.IsResolvedHeader(Value(c)))return col;}
            if(options.KeepLegacyColumns)return 0;
            int column=notes+1;
            foreach(var row in rows.Values)foreach(var c in row.Elements(N+"c"))if(Text(Value(c))!=""||c.Element(N+"f")!=null)column=Math.Max(column,Column((string)c.Attribute("r"))+1);
            if(column>16384)throw new InvalidDataException("Недостаточно столбцов Excel для добавления «Замечания устранены». Сводный документ не изменён.");
            SetCell(head,Cell(header,column,Rules.ResolvedHeader,StyleAt(main,header,notes,headStyle)));
            XElement numbers=null,hint=null,found;
            if(first==header+2&&rows.TryGetValue(header+1,out found)&&Text(Value(At(main,header+1,1)))=="1"){numbers=found;SetCell(numbers,Cell(header+1,column,column,StyleAt(main,header+1,notes,bodyStyle)));}
            if(rows.TryGetValue(header-2,out found)&&Text(Value(At(main,header-2,notes)))!=""){hint=found;SetCell(hint,Cell(header-2,column,"указать «1» или дату устранения замечаний",StyleAt(main,header-2,notes,bodyStyle)));}
            foreach(var row in new[]{head,numbers,hint}.Where(r=>r!=null)){var cells=row.Elements(N+"c").OrderBy(c=>Column((string)c.Attribute("r"))).ToList();cells.Remove();row.Add(cells);}
            var cols=main.Root.Element(N+"cols");if(cols==null){cols=new XElement(N+"cols");main.Root.Element(N+"sheetData").AddBeforeSelf(cols);}
            if(!cols.Elements(N+"col").Any(c=>(int)c.Attribute("min")<=column&&(int)c.Attribute("max")>=column)){cols.Add(Col(column,column,16));var sorted=cols.Elements().OrderBy(c=>(int)c.Attribute("min")).ToList();sorted.Remove();cols.Add(sorted);}
            return column;
        }
        void FormatIdentifierColumn(XDocument main,int first,int column) {
            var cols=main.Root.Element(N+"cols");
            if(cols==null){cols=new XElement(N+"cols");main.Root.Element(N+"sheetData").AddBeforeSelf(cols);}
            var current=cols.Elements(N+"col").FirstOrDefault(c=>(int)c.Attribute("min")<=column&&(int)c.Attribute("max")>=column);
            var identifier=current==null?Col(column,column,14):new XElement(current);
            if(current!=null){int min=(int)current.Attribute("min"),max=(int)current.Attribute("max");
                if(min<column){var left=new XElement(current);left.SetAttributeValue("max",column-1);current.AddBeforeSelf(left);}
                if(max>column){var right=new XElement(current);right.SetAttributeValue("min",column+1);current.AddAfterSelf(right);}current.Remove();}
            identifier.SetAttributeValue("min",column);identifier.SetAttributeValue("max",column);identifier.SetAttributeValue("style",MainTextStyle((int?)identifier.Attribute("style")??0));cols.Add(identifier);
            var sorted=cols.Elements().OrderBy(c=>(int)c.Attribute("min")).ToList();sorted.Remove();cols.Add(sorted);
            foreach(var cell in main.Root.Element(N+"sheetData").Elements(N+"row").Where(r=>(int)r.Attribute("r")>=first).Elements(N+"c").Where(c=>Column((string)c.Attribute("r"))==column))
                cell.SetAttributeValue("s",MainTextStyle((int?)cell.Attribute("s")??0));
        }
        void Finish(string output,MergeResult result,DateTime asOf,Action<int,string> progress,CancellationToken token) {
            // Excel recalculates on open; a stored forced full calculation would recalculate the whole book after every edit.
            var calc=book.Root.Element(N+"calcPr");
            if(calc==null){
                calc=new XElement(N+"calcPr");string[] after={"oleSize","customWorkbookViews","pivotCaches","smartTagPr","smartTagTypes","webPublishing","fileRecoveryPr","webPublishObjects","extLst"};
                var before=book.Root.Elements().FirstOrDefault(e=>e.Name.Namespace==N&&after.Contains(e.Name.LocalName));if(before!=null)before.AddBeforeSelf(calc);else book.Root.Add(calc);
            }calc.SetAttributeValue("calcMode","auto");calc.SetAttributeValue("fullCalcOnLoad",1);calc.SetAttributeValue("forceFullCalc",null);calc.SetAttributeValue("calcId",0);
            rels.Root.Elements().Where(e=>((string)e.Attribute("Type")??"").EndsWith("/calcChain")).Remove();types.Root.Elements().Where(e=>((string)e.Attribute("PartName")??"").EndsWith("/calcChain.xml")).Remove();entries.Remove("xl/calcChain.xml");
            int svIndex=SheetIndex(summaryTab);
            var view=book.Root.Element(N+"bookViews");if(view==null){view=new XElement(N+"bookViews");book.Root.Element(N+"sheets").AddBeforeSelf(view);}if(!view.Elements().Any())view.Add(new XElement(N+"workbookView"));
            foreach(var workbookView in view.Elements()){workbookView.SetAttributeValue("activeTab",svIndex);workbookView.SetAttributeValue("firstSheet",null);}
            string legacyReviewers=UnusedLegacyReviewersPath();
            foreach(var sheet in book.Root.Element(N+"sheets").Elements()) {
                string sheetName=(string)sheet.Attribute("name"),path=PathFor(sheetName);var doc=Xml(path);
                bool changed=RefreshSummaryLinks(doc);
                if(path==legacyReviewers) {
                    int cached=CacheLegacyReviewersCalculations(doc);
                    if(cached>0) {
                        progress(89,"Архивные расчёты листа «"+sheetName+"» сохранены как значения. Ячеек: "+cached+".");
                        changed=true;
                    }
                }
                foreach(var sheetView in doc.Descendants(N+"sheetView")) {
                    string selected=Is(sheetName,summaryTab)?"1":null;
                    if((string)sheetView.Attribute("tabSelected")!=selected){sheetView.SetAttributeValue("tabSelected",selected);changed=true;}
                }
                if(changed)Store(path,doc);
            }
            Store("xl/workbook.xml",book);Store("xl/_rels/workbook.xml.rels",rels);Store("[Content_Types].xml",types);CompactStyles();Store("xl/styles.xml",styles);
            progress(90,"Сохранение XLSX с формулами");using(var s=new FileStream(output,FileMode.CreateNew))using(var z=new ZipArchive(s,ZipArchiveMode.Create)){foreach(var item in entries){token.ThrowIfCancellationRequested();var e=z.CreateEntry(item.Key,CompressionLevel.Optimal);using(var stream=e.Open())stream.Write(item.Value,0,item.Value.Length);}}
            result.Boxes=referenceLayout.Completed.Count(e=>e.Value.HasValue&&e.Value.Value<=asOf.Date.ToOADate());
        }
        static int Column(string s){int n=0;foreach(char c in s){if(c<'A'||c>'Z')break;n=n*26+c-'A'+1;}return n;}
    }
}

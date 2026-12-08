using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace ReviewMerge {
    static partial class Program {
        [STAThread]
        static int Main(string[] args) {
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            try {
                if(args.Length>0&&args[0]=="--apply-update")return DesktopUpdates.Updates.Apply(args);
                // --pdf книга.xlsx yyyy-MM-dd [A4|A4-landscape|A3|A3-landscape] [PDF switches]: the PDF of an existing workbook, without a build.
                if(args.Length>=3&&args[0]=="--pdf"){
                    string summarySheet=SummarySwitch(ref args);
                    var pdf=PdfSwitches(ref args);if(args.Length>4)throw new ArgumentException("--pdf книга.xlsx yyyy-MM-dd [A4|A4-landscape|A3|A3-landscape] [--summary-sheet=имя] [--pdf-combined] [--pdf-name=…] [--pdf-name-summary=…] [--pdf-name-work=…]");
                    if(args.Length==4)pdf.Paper=PdfPapers.Parse(args[3]);
                    string book=InputFile(args[1],"книги");pdf.CheckReportDate=true;
                    // The messages of the PDF (missing sheet, other date, long name) are Russian: written without the stack trace.
                    List<PdfFile> files;try{files=PdfReport.Write(book,InputDate(args[2]),pdf,summarySheet);}catch(InvalidDataException ex){throw new InputError("PDF не создан: "+ex.Message);}catch(IOException ex){throw new InputError("PDF не создан: "+ex.Message);}
                    foreach(var file in files)Console.WriteLine(file.Path);
                    return 0;
                }
                if (args.Length > 0 && args[0] == "--batch") {
                    // Options of the batch mode answer every question with "yes": --match-surnames merges people with one surname, --fill-incomplete fills the remaining rows of partly checked boxes.
                    const string noLightweightSummary="--no-lightweight-summary", reportDateForNew="--report-date-for-new", carryReviews="--carry-forward-reviews";
                    const string brochuresAsVolumes="--brochures-as-volumes";
                    const string reviewsBeforeReportDay="--review-totals-before-report-day";
                    bool useReportDate=args.Contains(reportDateForNew);
                    string[] switches={"--current-date-for-new","--match-surnames","--fill-incomplete","--convert-marks","--keep-legacy-columns","--keep-legacy-report","--remarks-with-borders","--remarks-without-borders","--recalculate-history","--rd","--notes-as-remarks","--notes-not-remarks","--update-existing-reviews","--count-all-volumes","--carry-forward-remarks",noLightweightSummary,reportDateForNew,carryReviews,brochuresAsVolumes,reviewsBeforeReportDay};
                    var options=new MergeOptions{CurrentDateForNewReviews=useReportDate||args.Contains(switches[0]),MatchSurnames=args.Contains(switches[1]),KeepLegacyColumns=args.Contains(switches[4]),KeepLegacyReport=args.Contains(switches[5]),RemarksWithBorders=args.Contains(switches[6]),RecalculateHistory=args.Contains(switches[8]),Rd=args.Contains(switches[9]),UpdateExistingReviews=args.Contains(switches[12]),CountAllVolumes=args.Contains(switches[13])};
                    // «Примечание» as a remark: PD yes and RD no unless a switch says otherwise; --rd-base=файл.xlsx updates «Ведомость» from «База» (empty: no base).
                    if(args.Contains(switches[10]))options.NotesAsRemarks=true;if(args.Contains(switches[11]))options.NotesAsRemarks=false;
                    string baseSwitch=args.FirstOrDefault(a=>a.StartsWith("--rd-base=",StringComparison.Ordinal));if(baseSwitch!=null){string value=MainForm.CleanPath(baseSwitch.Substring(10));options.RdBase=value==""||!options.Rd?null:InputFile(value,"базы элементов");args=args.Where(a=>a!=baseSwitch).ToArray();}
                    if(args.Contains(switches[2]))options.FillIncomplete=list=>list;
                    if(args.Contains(switches[3]))options.ConvertMark=(mark,count)=>true;
                    options.SummarySheetName=SummarySwitch(ref args);
                    options.SummaryTitle=SummarySwitch(ref args,"--summary-title=");
                    options.CountBrochuresAsVolumes=!options.Rd&&args.Contains(brochuresAsVolumes);
                    options.BrochureSuffixes=SummarySwitch(ref args,"--brochure-suffixes=");
                    options.CarryForwardRemarks=args.Contains(switches[14]);
                    options.CarryForwardReviews=args.Contains(carryReviews);
                    options.ReviewTotalsBeforeReportDay=args.Contains(reviewsBeforeReportDay);
                    string carryBefore=SummarySwitch(ref args,"--carry-forward-before=");
                    if(carryBefore!=null&&!options.Rd)options.CarryForwardBefore=InputDate(carryBefore);
                    string reviewersSince=SummarySwitch(ref args,"--reviewers-since=");
                    if(reviewersSince!=null&&!options.Rd)options.ReportReviewersSince=InputDate(reviewersSince);
                    options.LightweightSummary=!args.Contains(noLightweightSummary);
                    options.Pdf=PdfSwitches(ref args);
                    args=args.Where(a=>!switches.Contains(a)).ToArray();
                    // Working documentation (--rd) may be built from the consolidated book alone: the reports are calculated again.
                    if (args.Length < (options.Rd ? 4 : 5)) throw new ArgumentException("--batch результат.xlsx yyyy-MM-dd основной-лист файл1.xlsx [файл2.xlsx ...] [--rd] [--rd-base=база.xlsx] [--summary-sheet=имя] [--notes-as-remarks|--notes-not-remarks] [--current-date-for-new|--report-date-for-new] [--match-surnames] [--fill-incomplete] [--convert-marks] [--remarks-with-borders] [--recalculate-history] [--summary-title=текст] [--update-existing-reviews] [--count-all-volumes] [--brochures-as-volumes] [--brochure-suffixes=суффиксы] [--carry-forward-remarks] [--carry-forward-reviews] [--review-totals-before-report-day] [--carry-forward-before=yyyy-MM-dd] [--reviewers-since=yyyy-MM-dd] [--no-lightweight-summary] [--pdf-paper=A4|A4-landscape|A3|A3-landscape] [--pdf-combined] [--pdf-name=…] [--pdf-name-summary=…] [--pdf-name-work=…]");
                    DateTime date = InputDate(args[2]);
                    if(useReportDate)options.NewReviewDate=date;
                    var sources = args.Skip(4).Select(a => InputFile(a, "проверяющего")).ToList();
                    var logs = new List<string>();
                    var result = MergeEngine.Run(sources, args[1], args[3], date, (n,s) => logs.Add(n+"%: "+s), CancellationToken.None, options);
                    var report = new { result.Files, result.Documents, result.Reviewed, result.WithIssues, result.Boxes, result.Elements, result.Rd, result.DatesAssignedToday, result.FilledRows, Conflicts=result.Conflicts.Count, Problems=result.Problems.Count, ProblemList=result.Problems.Select(p=>Path.GetFileName(p.File)+", строка "+p.Row+": "+p.Detail).ToList(), ConflictList=result.Conflicts.Select(c=>c.Document+" | "+c.Field+" | "+c.Details.Replace("\n"," / ")).ToList(),
                        IncompleteBoxes=result.IncompleteBoxes.Select(v=>v.ToString()).ToList(), FilledBoxes=result.FilledBoxes.Select(v=>v.ToString()).ToList(), result.PeopleMerges, result.ConvertedMarks, result.VolumeMerges, result.BoxAssignments, result.Output, result.Pdf, result.Pdfs, result.PdfError, Log=logs };
                    File.WriteAllText(args[1]+".run.json", new JavaScriptSerializer().Serialize(report), new UTF8Encoding(false));
                    return 0;
                }
                if (args.Length > 1 && args[0] == "--snapshot") {
                    using (var form = new MainForm()) {
                        foreach (string file in args.Skip(2)) form.AddPath(file);
                        form.Opacity=0; form.Show(); Application.DoEvents(); form.PerformLayout();
                        using (var bitmap = new Bitmap(form.Width,form.Height)) { form.DrawToBitmap(bitmap,new Rectangle(0,0,form.Width,form.Height)); bitmap.Save(args[1]); }
                    }
                    return 0;
                }
                Application.Run(new MainForm()); return 0;
            } catch(Exception ex) {
                // A wrong argument is written as its message; other errors with the stack trace.
                if(args.Length>1 && (args[0]=="--batch"||args[0]=="--pdf")) File.WriteAllText(args[1]+".error.txt",ex is InputError?ex.Message:ex.ToString(),Encoding.UTF8);
                else MessageBox.Show(ex.Message,"Свод проверки",MessageBoxButtons.OK,MessageBoxIcon.Error);
                return 1;
            }
        }
    }
    static partial class Program {
        static string SummarySwitch(ref string[] args,string prefix="--summary-sheet=") {
            string setting=args.FirstOrDefault(a=>a.StartsWith(prefix,StringComparison.Ordinal));
            if(setting==null)return null;
            args=args.Where(a=>!a.StartsWith(prefix,StringComparison.Ordinal)).ToArray();
            return setting.Substring(prefix.Length);
        }

        // PDF switches of the batch and --pdf modes, taken out of the arguments: --pdf-paper=A3-landscape, --pdf-combined (one file
        // instead of two), --pdf-name=… (the one file), --pdf-name-summary=… and --pdf-name-work=… (the two files); names may use {книга} and {дата}.
        static PdfSettings PdfSwitches(ref string[] args) {
            var pdf=new PdfSettings();var rest=new List<string>();
            foreach(string a in args) {
                if(a.StartsWith("--pdf-paper=",StringComparison.Ordinal))pdf.Paper=PdfPapers.Parse(a.Substring(12));
                else if(a=="--pdf-combined")pdf.Combined=true;
                else if(a.StartsWith("--pdf-name=",StringComparison.Ordinal))pdf.CombinedName=a.Substring(11);
                else if(a.StartsWith("--pdf-name-summary=",StringComparison.Ordinal))pdf.SummaryName=a.Substring(19);
                else if(a.StartsWith("--pdf-name-work=",StringComparison.Ordinal))pdf.WorkName=a.Substring(16);
                else rest.Add(a);
            }
            args=rest.ToArray();return pdf;
        }
        // Arguments of the batch and --pdf modes: the date as yyyy-MM-dd and existing files, with Russian messages.
        static DateTime InputDate(string text) {
            DateTime date;if(DateTime.TryParseExact(text,"yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.None,out date))return date;
            throw new InputError("Дата «"+text+"» не в формате ГГГГ-ММ-ДД, например "+DateTime.Today.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture)+".");
        }
        static string InputFile(string text,string what) {
            string path=MainForm.CleanPath(text);
            try{path=Path.GetFullPath(path);}catch(Exception ex){if(ex is ArgumentException||ex is NotSupportedException||ex is PathTooLongException)throw new InputError("Недопустимый путь к файлу "+what+": «"+text+"».");throw;}
            if(!File.Exists(path))throw new InputError("Не найден файл "+what+": "+path);
            return path;
        }
    }
    sealed class InputError : ArgumentException { public InputError(string message):base(message){} }
    public sealed class MainForm : Form {
        readonly List<string> paths = new List<string>();
        readonly ListView files = new ListView();
        readonly TextBox output = new TextBox(), sheetName = new TextBox(), summarySheetName = new TextBox();
        readonly DateTimePicker asOf = new DateTimePicker();
        readonly ComboBox paper = new ComboBox(), pdfMode = new ComboBox();
        readonly TextBox summaryName = new TextBox(), workName = new TextBox(), combinedName = new TextBox();
        readonly Label firstName = new Label(), secondName = new Label();
        // RD: the stage list file with «База»; when given, «Ведомость» is updated from it at every build.
        readonly TextBox basePath = new TextBox();
        readonly TableLayoutPanel baseLine = new TableLayoutPanel();
        readonly Button settingsButton;
        // ПД — volumes and boxes of the PD register; РД — sets and elements of the RD check sheet. The choice is kept between runs.
        readonly RadioButton pdMode = new RadioButton(), rdMode = new RadioButton();
        readonly Label subtitle = new Label();
        readonly LinkLabel forgetNames = new LinkLabel();
        readonly RichTextBox log = new RichTextBox();
        readonly ProgressBar progress = new ProgressBar();
        readonly Label totals = new Label(), rule = new Label();
        readonly Button build = new Button(), cancel = new Button(), open = new Button(), recalculate = new Button();
        readonly DataGridView conflicts = new DataGridView();
        readonly List<Button> editingButtons = new List<Button>();
        readonly TabControl tabs = new TabControl();
        CancellationTokenSource cancellation;
        bool running;
        string lastOutput;
        public MainForm() {
            Text="Свод проверки документации"; Font=new Font("Segoe UI",10); BackColor=Color.FromArgb(246,248,250);
            ClientSize=new Size(1060,820);MinimumSize=new Size(980,815);StartPosition=FormStartPosition.CenterScreen;
            AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;AllowDrop=true;
            var layout=new TableLayoutPanel { Dock=DockStyle.Fill,Padding=new Padding(22),ColumnCount=1,RowCount=4 };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,38));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);
            var titleBar=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true};titleBar.Controls.Add(new Label {Text="Свод проверки документации",Font=new Font("Segoe UI",19,FontStyle.Bold),AutoSize=true,ForeColor=Color.FromArgb(28,46,65)});titleBar.Controls.Add(DesktopUpdates.Updates.Attach(this,()=>running));layout.Controls.Add(titleBar,0,0);
            subtitle.AutoSize=true;subtitle.ForeColor=Color.FromArgb(73,91,108);layout.Controls.Add(subtitle,0,1);
            tabs.Dock=DockStyle.Fill;layout.Controls.Add(tabs,0,2);
            var page=new TabPage("Сборка свода") {Padding=new Padding(14),BackColor=Color.White,AutoScroll=true};tabs.TabPages.Add(page);
            var content=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=10};
            content.RowStyles.Add(new RowStyle(SizeType.Absolute,38));content.RowStyles.Add(new RowStyle(SizeType.Percent,48));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute,78));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));content.RowStyles.Add(new RowStyle(SizeType.Absolute,66));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute,44));content.RowStyles.Add(new RowStyle(SizeType.Absolute,40));content.RowStyles.Add(new RowStyle(SizeType.Absolute,28));
            content.RowStyles.Add(new RowStyle(SizeType.Percent,52));content.RowStyles.Add(new RowStyle(SizeType.Absolute,31));page.Controls.Add(content);
            var buttons=new FlowLayoutPanel {Dock=DockStyle.Fill,WrapContents=false,Margin=new Padding(3,0,3,0)};
            buttons.Controls.Add(EditButton("Добавить файлы",130,(s,e)=>ChooseFiles()));
            buttons.Controls.Add(EditButton("Добавить папку",135,(s,e)=>ChooseFolder()));
            buttons.Controls.Add(EditButton("Удалить",90,(s,e)=>RemoveSelected()));
            buttons.Controls.Add(EditButton("Выше",74,(s,e)=>MoveSelected(-1)));
            buttons.Controls.Add(EditButton("Ниже",74,(s,e)=>MoveSelected(1)));
            buttons.Controls.Add(new Label {Text="Документация:",AutoSize=true,Margin=new Padding(36,8,6,0)});
            pdMode.Text="ПД (тома)";rdMode.Text="РД (комплекты)";
            foreach(var mode in new[]{pdMode,rdMode}){mode.AutoSize=true;mode.Margin=new Padding(4,6,8,0);buttons.Controls.Add(mode);}
            content.Controls.Add(buttons,0,0);
            files.Dock=DockStyle.Fill;files.View=View.Details;files.FullRowSelect=true;files.MultiSelect=true;files.HideSelection=false;
            files.Columns.Add("№",38);files.Columns.Add("Файл",265);files.Columns.Add("Папка",630);content.Controls.Add(files,0,1);
            var parameters=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=6,RowCount=2};parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,120));parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,125));parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,150));parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,115));parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,150));
            parameters.RowStyles.Add(new RowStyle(SizeType.Percent,50));parameters.RowStyles.Add(new RowStyle(SizeType.Percent,50));
            parameters.Controls.Add(new Label {Text="Основной лист:",AutoSize=true,Anchor=AnchorStyles.Left},0,0);
            sheetName.Text="Все загруженные файлы";sheetName.Dock=DockStyle.Fill;parameters.Controls.Add(sheetName,1,0);
            parameters.Controls.Add(new Label {Text="Дата свода:",AutoSize=true,Anchor=AnchorStyles.Left},2,0);
            asOf.Format=DateTimePickerFormat.Custom;asOf.CustomFormat="dd.MM.yyyy";asOf.Dock=DockStyle.Fill;parameters.Controls.Add(asOf,3,0);
            // Paper of the PDF made after the build; the choice is kept between runs.
            parameters.Controls.Add(new Label {Text="Формат PDF:",AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(10,3,0,3)},4,0);
            paper.DropDownStyle=ComboBoxStyle.DropDownList;paper.Dock=DockStyle.Fill;paper.Items.AddRange(PdfPapers.Names);paper.SelectedIndex=(int)SavedPaper();
            paper.SelectedIndexChanged+=(s,e)=>{try{UserSettings.SetText("PdfPaper",PdfPapers.Key((PdfPaper)paper.SelectedIndex));}catch(Exception ex){Append("Не удалось сохранить настройку: "+ex.Message);}};parameters.Controls.Add(paper,5,0);content.Controls.Add(parameters,0,2);
            baseLine.AutoSize=true;baseLine.Dock=DockStyle.Fill;baseLine.ColumnCount=3;baseLine.RowCount=1;
            baseLine.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,120));
            baseLine.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            baseLine.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,115));
            baseLine.Controls.Add(new Label {Text="База элементов:",AutoSize=true,Anchor=AnchorStyles.Left},0,0);
            basePath.Anchor=AnchorStyles.Left|AnchorStyles.Right;baseLine.Controls.Add(basePath,1,0);
            baseLine.Controls.Add(EditButton("Обзор…",105,(s,e)=>ChooseBase()),2,0);
            basePath.TextChanged+=(s,e)=>{if(switching)return;try{UserSettings.SetText("RdBase",basePath.Text.Trim());}catch(Exception ex){Append("Не удалось сохранить настройку: "+ex.Message);}};
            content.Controls.Add(baseLine,0,3);
            forgetNames.AutoSize=true;forgetNames.Anchor=AnchorStyles.Left;
            forgetNames.LinkClicked+=(s,e)=>{if(MessageBox.Show(this,"Забыть сохранённые ответы о совпадающих фамилиях и отметках «да», «+», «х»? При следующей сборке программа спросит снова.",Text,MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;try{UserSettings.ForgetAnswers();}catch(Exception ex){Append("Не удалось сбросить ответы: "+ex.Message);}RefreshForget();};RefreshForget();
            parameters.Controls.Add(forgetNames,2,1);parameters.SetColumnSpan(forgetNames,3);
            settingsButton=EditButton("Настройки…",130,(s,e)=>ShowBuildSettings());
            settingsButton.Anchor=AnchorStyles.Left|AnchorStyles.Right;parameters.Controls.Add(settingsButton,5,1);
            parameters.Controls.Add(new Label{Text="Сводная вкладка:",AutoSize=true,Anchor=AnchorStyles.Left},0,1);
            summarySheetName.Anchor=AnchorStyles.Left|AnchorStyles.Right;
            summarySheetName.Text=UserSettings.GetText("SummarySheetName")??SummaryTab.Archive;
            summarySheetName.TextChanged+=(s,e)=>{
                try{UserSettings.SetText("SummarySheetName",summarySheetName.Text.Trim());}
                catch(Exception ex){Append("Не удалось сохранить настройку: "+ex.Message);}
            };
            parameters.Controls.Add(summarySheetName,1,1);
            rule.Dock=DockStyle.Fill;rule.ForeColor=Color.FromArgb(73,91,108);UpdateRule();content.Controls.Add(rule,0,4);
            var save=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=3};save.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,120));save.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));save.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,115));
            save.Controls.Add(new Label {Text="Сводный документ:",AutoSize=true,Anchor=AnchorStyles.Left},0,0);output.Dock=DockStyle.Fill;save.Controls.Add(output,1,0);
            save.Controls.Add(EditButton("Обзор…",105,(s,e)=>ChooseOutput()),2,0);content.Controls.Add(save,0,5);
            // PDF after the build: two files (the default) or one, and their names; {книга} and {дата} are filled in. Kept between runs.
            var pdfRow=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=6,RowCount=1,Margin=new Padding(0)};pdfRow.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            foreach(var style in new[]{new ColumnStyle(SizeType.Absolute,120),new ColumnStyle(SizeType.Absolute,165),new ColumnStyle(SizeType.Absolute,105),new ColumnStyle(SizeType.Percent,50),new ColumnStyle(SizeType.Absolute,115),new ColumnStyle(SizeType.Percent,50)})pdfRow.ColumnStyles.Add(style);
            pdfRow.Controls.Add(new Label {Text="PDF:",AutoSize=true,Anchor=AnchorStyles.Left},0,0);
            pdfMode.DropDownStyle=ComboBoxStyle.DropDownList;pdfMode.Dock=DockStyle.Fill;pdfMode.Items.AddRange(new object[]{"Отдельные файлы","Один файл"});pdfMode.SelectedIndex=UserSettings.GetFlag("PdfCombined",false)?1:0;pdfRow.Controls.Add(pdfMode,1,0);
            foreach(var label in new[]{firstName,secondName}){label.AutoSize=true;label.Anchor=AnchorStyles.Left;label.Margin=new Padding(10,3,0,3);}
            var names=new Panel {Height=26,Anchor=AnchorStyles.Left|AnchorStyles.Right,Margin=new Padding(3,3,3,0)};
            var hint=new ToolTip();
            hint.SetToolTip(summarySheetName,"Имя листа, куда программа запишет свод. Если указан «СВОД для архива» и такого листа нет, используется «СВОД».");
            hint.SetToolTip(basePath,"Необязательно. Файл этапа с листом «База»: при каждой сборке данные листа «Ведомость» (столбцы A–AE) заменяются данными базы.\nПусто — «Ведомость» не меняется.");
            foreach(var item in new[]{Tuple.Create(summaryName,"PdfSummaryName",PdfSettings.SummaryDefault),Tuple.Create(workName,"PdfWorkName",PdfSettings.WorkDefault),Tuple.Create(combinedName,"PdfCombinedName",PdfSettings.CombinedDefault)}) {
                var box=item.Item1;string key=item.Item2;box.Dock=DockStyle.Fill;
                // The names of РД are kept apart from those of ПД («Rd» before the key).
                box.TextChanged+=(s,e)=>{if(switching)return;try{UserSettings.SetText((rdMode.Checked?"Rd":"")+key,box.Text);}catch(Exception ex){Append("Не удалось сохранить настройку: "+ex.Message);}};
                hint.SetToolTip(box,"Имя PDF без «.pdf». {книга} — имя сводного документа, {дата} — дата свода. Если файл открыт в другой программе, создаётся «имя (1).pdf».");
            }
            names.Controls.Add(summaryName);names.Controls.Add(combinedName);
            pdfRow.Controls.Add(firstName,2,0);pdfRow.Controls.Add(names,3,0);pdfRow.Controls.Add(secondName,4,0);pdfRow.Controls.Add(workName,5,0);
            pdfMode.SelectedIndexChanged+=(s,e)=>{ShowPdfNames();SaveFlag("PdfCombined",pdfMode.SelectedIndex==1);};content.Controls.Add(pdfRow,0,6);
            progress.Dock=DockStyle.Fill;progress.Maximum=100;progress.Margin=new Padding(0,3,0,6);content.Controls.Add(progress,0,7);
            log.Dock=DockStyle.Fill;log.ReadOnly=true;log.BackColor=Color.FromArgb(248,250,252);log.BorderStyle=BorderStyle.FixedSingle;log.Font=new Font("Segoe UI",9);
            content.Controls.Add(log,0,8);
            totals.Dock=DockStyle.Fill;totals.Text="Файлы не выбраны";totals.ForeColor=Color.FromArgb(28,46,65);content.Controls.Add(totals,0,9);
            var conflictPage=new TabPage("Конфликты") {Padding=new Padding(12),BackColor=Color.White};tabs.TabPages.Add(conflictPage);
            conflicts.Dock=DockStyle.Fill;conflicts.ReadOnly=true;conflicts.AllowUserToAddRows=false;conflicts.AllowUserToDeleteRows=false;conflicts.AutoGenerateColumns=false;conflicts.BackgroundColor=Color.White;conflicts.RowHeadersVisible=false;conflicts.AutoSizeRowsMode=DataGridViewAutoSizeRowsMode.DisplayedCells;
            conflicts.DefaultCellStyle.WrapMode=DataGridViewTriState.True;conflicts.DefaultCellStyle.Font=new Font("Segoe UI",9);conflicts.ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            foreach(var item in new [] {new [] {"Document","Документ"},new [] {"Field","Поле"},new [] {"Details","Различия в источниках"},new [] {"Decision","Применённое правило"}})
                conflicts.Columns.Add(new DataGridViewTextBoxColumn {DataPropertyName=item[0],HeaderText=item[1],AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill,FillWeight=item[0]=="Details"?160:100});
            conflictPage.Controls.Add(conflicts);
            var actions=new FlowLayoutPanel {Dock=DockStyle.Fill,AutoSize=true,FlowDirection=FlowDirection.RightToLeft,Padding=new Padding(0,6,0,0)};
            build.Text="Собрать свод";build.Width=160;build.Height=33;build.BackColor=Color.FromArgb(35,69,100);build.ForeColor=Color.White;build.FlatStyle=FlatStyle.Flat;build.Click+=(s,e)=>StartBuild(false);actions.Controls.Add(build);
            // The reports calculated again from the data of the consolidated book, without the reviewers' files.
            recalculate.Text="Пересчитать статистику";recalculate.Width=200;recalculate.Height=33;recalculate.Click+=(s,e)=>StartBuild(true);actions.Controls.Add(recalculate);
            cancel.Text="Отмена";cancel.Width=105;cancel.Height=33;cancel.Enabled=false;cancel.Click+=(s,e)=>CancelBuild();actions.Controls.Add(cancel);
            open.Text="Открыть результат";open.Width=175;open.Height=33;open.Enabled=false;open.Click+=(s,e)=> { if(File.Exists(lastOutput)) Process.Start(new ProcessStartInfo(lastOutput) {UseShellExecute=true}); };actions.Controls.Add(open);layout.Controls.Add(actions,0,3);
            DragEnter+=(s,e)=> { if(!running && e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect=DragDropEffects.Copy; };
            DragDrop+=(s,e)=> { if(running)return;foreach(string path in (string[])e.Data.GetData(DataFormats.FileDrop)) AddPath(path); };
            FormClosing+=(s,e)=> { if(running) {e.Cancel=true;CancelBuild();Append("Отмена запрошена. Дождитесь завершения текущей операции.");} };
            (UserSettings.GetText("Mode")=="РД"?rdMode:pdMode).Checked=true;ApplyMode();
            foreach(var mode in new[]{pdMode,rdMode})mode.CheckedChanged+=(s,e)=>{if(!((RadioButton)s).Checked)return;try{UserSettings.SetText("Mode",rdMode.Checked?"РД":"ПД");}catch(Exception ex){Append("Не удалось сохранить настройку: "+ex.Message);}ApplyMode();};
        }
        const string PdSheet="Все загруженные файлы",RdSheet="Проверка комплектов";
        const string PdIntro="Добавьте файлы проверяющих и выберите существующий сводный документ.\nЕго строки и оформление сохраняются; новые документы добавляются в конец. Перед записью создаётся резервная копия. Закройте документ в Excel на время сборки.";
        const string RdIntro="Добавьте файлы проверяющих (форма проверки РД) и выберите сводную книгу РД — форму с листами «"+RdSheet+"» и «Ведомость».\nКомплекты сопоставляются по шифру РД и номеру изменения; новые добавляются в конец листа. Перед записью создаётся резервная копия. Закройте книгу в Excel на время сборки.";
        bool switching;
        // After the scaling to the screen DPI: list columns grow with the fonts, and the window fits the working area
        // (at 150 % on a 1920×1080 screen the scaled minimum size would be taller than the screen).
        // The fixed rows of the page (412), four files and five lines of the log (230) and the padding (28): below that the page scrolls.
        const int PageMinimum=670;
        protected override void OnLoad(EventArgs e) {
            base.OnLoad(e);
            float scale=CurrentAutoScaleDimensions.Width/96f;
            if(scale>1.01f)foreach(ColumnHeader column in files.Columns)column.Width=(int)Math.Round(column.Width*scale);
            tabs.TabPages[0].AutoScrollMinSize=new Size((int)Math.Ceiling(876*scale),(int)Math.Ceiling(PageMinimum*CurrentAutoScaleDimensions.Height/96f));
            var area=Screen.FromControl(this).WorkingArea;
            if(Width>area.Width||Height>area.Height){
                MinimumSize=new Size(Math.Min(MinimumSize.Width,area.Width),Math.Min(MinimumSize.Height,area.Height));
                Size=new Size(Math.Min(Width,area.Width),Math.Min(Height,area.Height));
                Location=new Point(area.Left+(area.Width-Width)/2,area.Top+(area.Height-Height)/2);
            }
        }
        // The mode changes the main sheet, the PDF names and labels; options of PD volumes are not used for RD.
        void ApplyMode() {
            bool rd=rdMode.Checked;switching=true;
            try {
                if(sheetName.Text.Trim()==""||sheetName.Text==(rd?PdSheet:RdSheet))sheetName.Text=rd?RdSheet:PdSheet;
                var names=new[]{Tuple.Create(summaryName,"PdfSummaryName",PdfSettings.SummaryDefault),Tuple.Create(workName,"PdfWorkName",rd?"{книга} "+RdEngine.RdWork+" {дата}":PdfSettings.WorkDefault),Tuple.Create(combinedName,"PdfCombinedName",PdfSettings.CombinedDefault)};
                foreach(var item in names)item.Item1.Text=UserSettings.GetText((rd?"Rd":"")+item.Item2)??item.Item3;
            } finally {switching=false;}
            switching=true;try{basePath.Text=UserSettings.GetText("RdBase")??"";}finally{switching=false;}
            baseLine.Visible=rd;
            subtitle.Text=rd?"Рабочая документация: объединение проверок комплектов. Отчёты рассчитываются формулами из листа «"+RdSheet+"».":"Объединение отметок и замечаний. Статистика рассчитывается формулами из основного листа.";
            // The hint changes with the mode until the first message of a build is written.
            if(log.Text==""||log.Text==PdIntro||log.Text==RdIntro)log.Text=rd?RdIntro:PdIntro;
            ShowPdfNames();UpdateRule();
        }
        static string SummaryTitleSetting(string path) {
            return File.Exists(path)?"SummaryTitle:"+Path.GetFullPath(path).ToUpperInvariant():"SummaryTitle";
        }
        string WorkbookTitle(string path,string setting) {
            string edited=UserSettings.GetText(setting);
            if(edited!=null)return edited;
            if(File.Exists(path)) {
                try {
                    string title=XlsxReader.ReadSummaryTitle(path,summarySheetName.Text,sheetName.Text);
                    if(title!=null)return title;
                } catch(Exception ex) {Append("Не удалось прочитать заголовок свода: "+ex.Message);}
            }
            return UserSettings.GetText("SummaryTitle");
        }
        void ShowBuildSettings() {
            bool rd=rdMode.Checked;
            string path=CleanPath(output.Text);
            string titleSetting=rd?null:SummaryTitleSetting(path);
            using(var dialog=new BuildSettingsDialog(rd,rd?null:WorkbookTitle(path,titleSetting))) {
                if(dialog.ShowDialog(this)!=DialogResult.OK)return;
                try{dialog.Save(titleSetting);}
                catch(Exception ex){Append("Не удалось сохранить настройки: "+ex.Message);}
                UpdateRule();
            }
        }
        Button EditButton(string text,int width,EventHandler handler) {
            var b=new Button {Text=text,Width=width,Height=31,FlatStyle=FlatStyle.Standard};b.Click+=handler;editingButtons.Add(b);return b;
        }
        // A path pasted from Explorer («Копировать как путь») comes in quotes.
        public static string CleanPath(string text){string s=(text??"").Trim();if(s.Length>=2&&s[0]=='"'&&s[s.Length-1]=='"')s=s.Substring(1,s.Length-2).Trim();return s;}
        void ChooseFiles() { using(var dialog=new OpenFileDialog {Title="Выберите файлы проверяющих",Filter="Книги Excel (*.xlsx)|*.xlsx",Multiselect=true}) if(dialog.ShowDialog(this)==DialogResult.OK) foreach(string f in dialog.FileNames) AddPath(f); }
        void ChooseFolder() {using(var dialog=new FolderBrowserDialog {Description="Выберите папку с сохранёнными файлами проверяющих (включая вложенные папки)"}) if(dialog.ShowDialog(this)==DialogResult.OK) AddPath(dialog.SelectedPath);}
        public void AddPath(string path) {
            try {
                path=CleanPath(path);if(Directory.Exists(path)) { foreach(string f in Directory.EnumerateFiles(path,"*.xlsx",SearchOption.AllDirectories).OrderBy(f=>f,StringComparer.OrdinalIgnoreCase)) AddPath(f);return; }
                path=Path.GetFullPath(path);
                if(!File.Exists(path) || !path.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase) || Path.GetFileName(path).StartsWith("~",StringComparison.Ordinal))return;
                if(paths.Any(p=>string.Equals(p,path,StringComparison.OrdinalIgnoreCase)))return;
                if(string.Equals(path,CleanPath(output.Text),StringComparison.OrdinalIgnoreCase))return;
                paths.Add(path);RefreshList();
            } catch(Exception ex) {Append("Не удалось добавить: "+path+". "+ex.Message);}
        }
        void RefreshList() {
            files.Items.Clear();for(int i=0;i<paths.Count;i++)files.Items.Add(new ListViewItem(new [] {(i+1).ToString(),Path.GetFileName(paths[i]),Path.GetDirectoryName(paths[i])}));
            totals.Text="Выбрано файлов: "+paths.Count;
        }
        void RemoveSelected() {foreach(int index in files.SelectedIndices.Cast<int>().OrderByDescending(i=>i).ToArray())paths.RemoveAt(index);RefreshList();}
        void MoveSelected(int delta) {if(files.SelectedIndices.Count!=1)return;int a=files.SelectedIndices[0],b=a+delta;if(b<0 || b>=paths.Count)return;string p=paths[a];paths[a]=paths[b];paths[b]=p;RefreshList();files.Items[b].Selected=true;files.Items[b].Focused=true;}
        void ChooseBase() {using(var dialog=new OpenFileDialog {Title="Выберите файл базы элементов (лист «База»)",Filter="Книга Excel (*.xlsx)|*.xlsx",FileName=basePath.Text,CheckFileExists=true})if(dialog.ShowDialog(this)==DialogResult.OK)basePath.Text=dialog.FileName;}
        void ChooseOutput() {using(var dialog=new OpenFileDialog {Title="Выберите сводный документ для дополнения",Filter="Книга Excel (*.xlsx)|*.xlsx",FileName=output.Text,CheckFileExists=true})if(dialog.ShowDialog(this)==DialogResult.OK)output.Text=dialog.FileName;}
        void Append(string message) {log.AppendText("\n"+DateTime.Now.ToString("HH:mm:ss")+"  "+message);log.SelectionStart=log.TextLength;log.ScrollToCaret();}
        void Ui(Action action) {if(!IsDisposed && IsHandleCreated)BeginInvoke(action);}
        void Busy(bool value) {
            running=value;build.Enabled=!value;recalculate.Enabled=!value;cancel.Enabled=value;open.Enabled=!value && lastOutput!=null;
            foreach(var b in editingButtons)b.Enabled=!value;
            foreach(Control control in new Control[]{sheetName,summarySheetName,output,asOf,paper,files,basePath,pdfMode,summaryName,workName,combinedName,forgetNames,pdMode,rdMode})
                control.Enabled=!value;
        }
        void StartBuild(bool history) {
            if(!history&&paths.Count==0) {MessageBox.Show(this,"Добавьте файлы проверяющих.",Text,MessageBoxButtons.OK,MessageBoxIcon.Information);return;}
            if(string.IsNullOrWhiteSpace(output.Text) || string.IsNullOrWhiteSpace(sheetName.Text)) {MessageBox.Show(this,"Укажите основной лист и итоговый файл.",Text);return;}
            string destination;
            try {destination=Path.GetFullPath(CleanPath(output.Text));}catch(Exception ex){MessageBox.Show(this,ex.Message,Text);return;}
            if(!File.Exists(destination)){MessageBox.Show(this,"Выберите существующий сводный документ, в который нужно добавить данные.",Text);return;}
            bool rd=rdMode.Checked;string rdBase=null;
            if(rd&&CleanPath(basePath.Text)!=""){try{rdBase=Path.GetFullPath(CleanPath(basePath.Text));}catch(Exception ex){MessageBox.Show(this,ex.Message,Text);return;}if(!File.Exists(rdBase)){MessageBox.Show(this,"Не найден файл базы элементов:\n"+rdBase+"\n\nУкажите файл этапа с листом «База» или очистите поле.",Text);return;}}
            if(history&&MessageBox.Show(this,rd?"Пересчитать сводную вкладку, «Итоги проверки», «Статистику» и «Элементы» по данным сводной книги РД?\n\nФайлы проверяющих из списка не загружаются. Перед записью создаётся резервная копия.":"Пересчитать сводную вкладку, статистику и «Итоги работы» по данным сводного документа?\n\nФайлы проверяющих из списка не загружаются. Перед записью создаётся резервная копия.",Text,MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;
            var selected=history?new List<string>():paths.ToList();string main=sheetName.Text.Trim();DateTime date=asOf.Value.Date;
            var options=new MergeOptions{CurrentDateForNewReviews=UserSettings.GetFlag("CurrentDateForNewReviews",false),UpdateExistingReviews=UserSettings.GetFlag("UpdateExistingReviews",false),MatchSurnames=!rd&&UserSettings.GetFlag("MatchSurnames",true),CountAllVolumes=!rd&&UserSettings.GetFlag("CountAllVolumes",false),SamePerson=AskSamePerson,SavedSamePerson=(raw,known)=>UserSettings.GetAnswer("SamePerson",UserSettings.PairKey(raw,known)),FillIncomplete=AskFillIncomplete,ChooseBoxReviewer=AskBoxReviewer,ConvertMark=(mark,count)=>AskConvertMark(mark,count,rd),Pdf=new PdfSettings{Paper=(PdfPaper)paper.SelectedIndex,Combined=pdfMode.SelectedIndex==1,SummaryName=summaryName.Text,WorkName=workName.Text,CombinedName=combinedName.Text,WorkSheet=rd?RdEngine.RdWork:PdfSettings.PdWork},RemarksWithBorders=!rd&&UserSettings.GetFlag("RemarksWithBorders",false),RecalculateHistory=history,Rd=rd,NotesAsRemarks=UserSettings.GetFlag(rd?"RdNotesAsRemarks":"NotesAsRemarks",!rd),RdBase=rdBase};
            if(options.CurrentDateForNewReviews&&(!history||rd)) {
                DateTime today=DateTime.Today;
                using(var dialog=new NewReviewDateDialog(today,date)) {
                    DialogResult choice=dialog.ShowDialog(this);
                    if(choice!=DialogResult.Yes&&choice!=DialogResult.No)return;
                    options.NewReviewDate=choice==DialogResult.Yes?today:date;
                }
            }
            options.SummarySheetName=summarySheetName.Text;
            if(!rd) {
                options.CountBrochuresAsVolumes=UserSettings.GetFlag("CountBrochuresAsVolumes",false);
                options.BrochureSuffixes=UserSettings.GetText("BrochureSuffixes");
            }
            options.CarryForwardRemarks=!rd&&UserSettings.GetFlag("CarryForwardRemarks",false);
            options.CarryForwardReviews=!rd&&UserSettings.GetFlag("CarryForwardReviews",false);
            options.ReviewTotalsBeforeReportDay=!rd&&UserSettings.GetFlag("ReviewTotalsBeforeReportDay",false);
            if(!rd)options.CarryForwardBefore=UserSettings.GetDate("CarryForwardBefore");
            if(!rd)options.ReportReviewersSince=UserSettings.GetDate("ReportReviewersSince");
            options.LightweightSummary=UserSettings.GetFlag("LightweightSummary",true);
            string titleSetting=rd?null:SummaryTitleSetting(destination);
            options.SummaryTitle=rd?null:WorkbookTitle(destination,titleSetting);
            cancellation=new CancellationTokenSource();Busy(true);progress.Value=0;conflicts.DataSource=null;Append(history?(rd?"Пересчёт отчётов по сводной книге РД.":"Пересчёт статистики всех дней по сводному документу."):"Начата сборка "+selected.Count+" файлов"+(rd?" (РД).":"."));
            var worker=new Thread(()=> {
                try {
                    var result=MergeEngine.Run(selected,destination,main,date,(n,s)=>Ui(()=>{progress.Value=n;Append(s);}),cancellation.Token,options);
                    if(titleSetting!=null) {
                        try{UserSettings.ClearText(titleSetting,options.SummaryTitle);}
                        catch(Exception ex){Ui(()=>Append("Не удалось сохранить настройки заголовка: "+ex.Message));}
                    }
                    Ui(()=>{lastOutput=result.Output;conflicts.DataSource=result.Conflicts;totals.Text=result.Rd?"Комплектов: "+result.Documents+"   Проверено: "+result.Reviewed+"   Элементов: "+result.Elements+", проверено: "+result.Boxes+"   Конфликтов: "+result.Conflicts.Count+"   Проблем данных: "+result.Problems.Count
                            :"Документов: "+result.Documents+"   Проверено: "+result.Reviewed+"   Коробов проверено не полностью: "+result.IncompleteBoxes.Count+"   Конфликтов: "+result.Conflicts.Count+"   Проблем данных: "+result.Problems.Count;
                        Append("Дополнен сводный документ: "+result.Output);foreach(string pdf in result.Pdfs)Append("Создан PDF: "+pdf);foreach(var merge in result.VolumeMerges)Append("Один том по номеру тома "+merge);foreach(var merge in result.PeopleMerges)Append("Один проверяющий: "+merge);foreach(var mark in result.ConvertedMarks)Append("Отметка переведена в 1: "+mark);
                        foreach(var v in result.FilledBoxes)Append("Заполнены без замечаний остальные строки. "+v);foreach(var v in result.IncompleteBoxes)Append("Проверено не полностью, неотмеченные тома не входят в статистику. "+v);
                        foreach(string assignment in result.BoxAssignments)Append(assignment);
                        foreach(var problem in result.Problems)Append(Path.GetFileName(problem.File)+", строка "+problem.Row+": "+problem.Detail);Busy(false);cancellation.Dispose();cancellation=null;});
                } catch(OperationCanceledException) {Ui(()=>{Append("Сборка отменена. Итоговый файл не заменён.");Busy(false);cancellation.Dispose();cancellation=null;});}
                catch(Exception ex) {Ui(()=>{Append("Ошибка: "+ex.Message);Busy(false);cancellation.Dispose();cancellation=null;MessageBox.Show(this,ex.Message,"Не удалось собрать свод",MessageBoxButtons.OK,MessageBoxIcon.Error);});}
            });worker.SetApartmentState(ApartmentState.STA);worker.IsBackground=true;worker.Start();
        }
        // Two files show both names; one file shows its own name.
        void ShowPdfNames(){bool one=pdfMode.SelectedIndex==1;firstName.Text=one?"Имя файла:":"СВОД:";secondName.Text=(rdMode.Checked?RdEngine.RdWork:PdfSettings.PdWork)+":";summaryName.Visible=!one;combinedName.Visible=one;secondName.Visible=!one;workName.Visible=!one;}
        static PdfPaper SavedPaper(){try{string key=UserSettings.GetText("PdfPaper");return key==null?PdfPaper.A4Portrait:PdfPapers.Parse(key);}catch(ArgumentException){return PdfPaper.A4Portrait;}}
        void SaveFlag(string name,bool value){try{UserSettings.SetFlag(name,value);}catch(Exception ex){Append("Не удалось сохранить настройку: "+ex.Message);}}
        void RefreshForget(){int n=UserSettings.AnswerCount();forgetNames.Text=n==0?"":"Забыть сохранённые ответы ("+n+")";forgetNames.Visible=n>0;}
        // Called from the build thread: asks on the window thread and remembers the answer for the next evenings.
        bool AskSamePerson(string raw,string known) {
            bool? saved=UserSettings.GetAnswer("SamePerson",UserSettings.PairKey(raw,known));
            if(saved.HasValue){Ui(()=>Append("«"+raw+"» и «"+known+"»: "+(saved.Value?"один проверяющий":"разные проверяющие")+" (сохранённый ответ)."));return saved.Value;}
            var answer=DialogResult.None;
            Invoke((Action)(()=>{answer=MessageBox.Show(this,"У проверяющих одна фамилия:\n\n«"+raw+"» — в файле проверяющего\n«"+known+"» — уже в своде\n\nЭто один и тот же человек?\n\nДа — объединить в справке и статистике.\nНет — считать разными людьми.\nОтмена — прервать сборку.\n\nОтвет запомнится для следующих сборок.","Сопоставление по фамилии",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);}));
            if(answer==DialogResult.Cancel)throw new OperationCanceledException();
            bool same=answer==DialogResult.Yes;
            try{UserSettings.SetAnswer("SamePerson",UserSettings.PairKey(raw,known),same);}catch(Exception ex){Ui(()=>Append("Не удалось сохранить ответ: "+ex.Message));}
            Ui(RefreshForget);return same;
        }
        bool AskConvertMark(string mark,int count,bool rd) {
            string key=XlsxReader.Normal(mark);bool? saved=UserSettings.GetAnswer("Marks",key);
            if(saved.HasValue){Ui(()=>Append("Отметка «"+mark+"»: "+(saved.Value?"переводится в 1":"остаётся как есть")+" (сохранённый ответ)."));return saved.Value;}
            var answer=DialogResult.None;
            string columns=rd?"П1–П6, Э1–Э6, ПР":"M–R (N–S при столбце «Номер тома»)";
            Invoke((Action)(()=>{answer=MessageBox.Show(this,"В столбцах отметок "+columns+" встретилось «"+mark+"» (ячеек: "+count+").\n\nПеревести в «1» — считать это несоответствием?\n\nДа — заменить на 1.\nНет — оставить как есть; такая отметка не учитывается в статистике.\nОтмена — прервать сборку.\n\nОтвет запомнится для следующих сборок.","Отметка в столбцах "+(rd?"П1…ПР":"отметок"),MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);}));
            if(answer==DialogResult.Cancel)throw new OperationCanceledException();
            bool convert=answer==DialogResult.Yes;
            try{UserSettings.SetAnswer("Marks",key,convert);}catch(Exception ex){Ui(()=>Append("Не удалось сохранить ответ: "+ex.Message));}
            Ui(RefreshForget);return convert;
        }
        IList<IncompleteBox> AskFillIncomplete(IList<IncompleteBox> boxes) {
            IList<IncompleteBox> chosen=new List<IncompleteBox>();bool cancel=false;
            Invoke((Action)(()=>{using(var dialog=new IncompleteBoxesDialog(boxes)){var answer=dialog.ShowDialog(this);if(answer==DialogResult.OK)chosen=dialog.Selected;cancel=answer==DialogResult.Cancel;}}));
            if(cancel)throw new OperationCanceledException();
            return chosen;
        }
        string AskBoxReviewer(BoxAssignmentConflict conflict) {
            string chosen=null;
            Invoke((Action)(()=>{
                using(var dialog=new BoxAssignmentDialog(conflict)) {
                    if(dialog.ShowDialog(this)==DialogResult.OK)chosen=dialog.SelectedReviewer;
                }
            }));
            return chosen;
        }
        void UpdateRule(){rule.Text="Правило: сохранять все отметки «1» и все разные тексты замечаний"+(rdMode.Checked?"; комплект — шифр РД и «Изм.».\n":".\n")+(UserSettings.GetFlag("UpdateExistingReviews",false)?"Заполненные поля проверки обновляются из выбранных файлов.":UserSettings.GetFlag("CurrentDateForNewReviews",false)?"Для новых проверок выберите дату при сборке. Даты уже внесённых проверок сохраняются.":"Заполненные поля проверки сохраняются.")+"\nДанные дописываются в выбранный сводный документ. Статистика — на вкладке «"+(rdMode.Checked?"СВОД":"Свод")+"».";}
        void CancelBuild() {if(cancellation!=null) {cancellation.Cancel();cancel.Enabled=false;Append("Запрошена отмена.");}}
    }
    sealed class BoxAssignmentDialog : Form {
        readonly IList<BoxReviewer> reviewers;
        readonly ListBox list=new ListBox();

        public BoxAssignmentDialog(BoxAssignmentConflict conflict) {
            reviewers=conflict.Reviewers;
            Text="Закрепить короб "+conflict.Box;Font=new Font("Segoe UI",10);AutoScaleMode=AutoScaleMode.Dpi;
            ClientSize=new Size(540,300);MinimumSize=new Size(430,260);StartPosition=FormStartPosition.CenterParent;
            ShowInTaskbar=false;MinimizeBox=false;
            var layout=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(14),ColumnCount=1,RowCount=3};
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,77));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,46));
            string guidance=conflict.Recommended==null?"У лидеров поровну файлов. Выберите проверяющего.":"Предложен проверяющий с наибольшим числом файлов. Можно выбрать другого.";
            layout.Controls.Add(new Label {Dock=DockStyle.Fill,Text="Короб "+conflict.Box+" проверяли несколько человек. Закрепите его за одним для статистики.\n"+guidance},0,0);
            list.Dock=DockStyle.Fill;list.IntegralHeight=false;list.HorizontalScrollbar=true;
            foreach(var reviewer in reviewers)list.Items.Add(reviewer.Name+" — файлов: "+reviewer.Files);
            layout.Controls.Add(list,0,1);
            var buttons=new FlowLayoutPanel {Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,WrapContents=false,Padding=new Padding(0,6,0,0)};
            var assign=new Button {Text="Закрепить",Width=130,Height=32,DialogResult=DialogResult.OK};
            var stop=new Button {Text="Отменить сборку",Width=155,Height=32,DialogResult=DialogResult.Cancel};
            if(conflict.Recommended!=null)list.SelectedIndex=0;
            assign.Enabled=list.SelectedIndex>=0;
            list.SelectedIndexChanged+=(s,e)=>assign.Enabled=list.SelectedIndex>=0;
            buttons.Controls.AddRange(new Control[] {assign,stop});layout.Controls.Add(buttons,0,2);
            Controls.Add(layout);AcceptButton=assign;CancelButton=stop;
        }
        public string SelectedReviewer {get{return list.SelectedIndex<0?null:reviewers[list.SelectedIndex].Name;}}
    }
    sealed class IncompleteBoxesDialog : Form {
        readonly CheckedListBox list = new CheckedListBox();
        public IncompleteBoxesDialog(IList<IncompleteBox> boxes) {
            Text="Короба проверены не полностью";Font=new Font("Segoe UI",10);ClientSize=new Size(940,540);MinimumSize=new Size(720,420);StartPosition=FormStartPosition.CenterParent;ShowInTaskbar=false;MinimizeBox=false;
            var layout=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(14),ColumnCount=1,RowCount=3};
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,70));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,48));
            layout.Controls.Add(new Label {Dock=DockStyle.Fill,Text="В коробах ниже отмечены не все строки: ИУЛ, фрагменты или тома без фамилии и даты. Обычно так быть не должно; неотмеченные тома не входят в статистику.\nЗаполнить остальные строки короба без замечаний? Им будут поставлены проверяющий, дата, вид и короб проверенной части; замечания не добавляются."},0,0);
            list.Dock=DockStyle.Fill;list.CheckOnClick=true;list.HorizontalScrollbar=true;list.IntegralHeight=false;foreach(var v in boxes)list.Items.Add(v,true);layout.Controls.Add(list,0,1);
            var buttons=new FlowLayoutPanel {Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,WrapContents=false,Padding=new Padding(0,6,0,0)};
            var mark=new Button {Text="Заполнить выбранные",Width=190,Height=33,DialogResult=DialogResult.OK};
            var skip=new Button {Text="Не заполнять",Width=130,Height=33,DialogResult=DialogResult.No};
            var stop=new Button {Text="Отменить сборку",Width=160,Height=33,DialogResult=DialogResult.Cancel};
            var none=new Button {Text="Снять все",Width=110,Height=33};none.Click+=(s,e)=>{for(int i=0;i<list.Items.Count;i++)list.SetItemChecked(i,false);};
            var all=new Button {Text="Выбрать все",Width=120,Height=33};all.Click+=(s,e)=>{for(int i=0;i<list.Items.Count;i++)list.SetItemChecked(i,true);};
            buttons.Controls.AddRange(new Control[] {mark,skip,stop,none,all});layout.Controls.Add(buttons,0,2);
            Controls.Add(layout);AcceptButton=mark;CancelButton=stop;
        }
        public IList<IncompleteBox> Selected { get { return list.CheckedItems.Cast<IncompleteBox>().ToList(); } }
    }
    sealed class NewReviewDateDialog : Form {
        public NewReviewDateDialog(DateTime today,DateTime reportDate) {
            Text="Дата новых проверок";
            Font=new Font("Segoe UI",10);
            AutoScaleDimensions=new SizeF(96,96);
            AutoScaleMode=AutoScaleMode.Dpi;
            ClientSize=new Size(360,150);
            FormBorderStyle=FormBorderStyle.FixedDialog;
            StartPosition=FormStartPosition.CenterParent;
            ShowInTaskbar=false;MinimizeBox=false;MaximizeBox=false;

            var choices=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(12),ColumnCount=1,RowCount=3};
            for(int i=0;i<3;i++)choices.RowStyles.Add(new RowStyle(SizeType.Percent,100f/3));
            var current=new Button {Text="Сегодняшняя дата — "+today.ToString("dd.MM.yyyy"),Dock=DockStyle.Fill,DialogResult=DialogResult.Yes};
            var report=new Button {Text="Дата свода — "+reportDate.ToString("dd.MM.yyyy"),Dock=DockStyle.Fill,DialogResult=DialogResult.No};
            var cancel=new Button {Text="Отмена",AutoSize=true,Anchor=AnchorStyles.Right,DialogResult=DialogResult.Cancel};
            choices.Controls.Add(current,0,0);
            choices.Controls.Add(report,0,1);
            choices.Controls.Add(cancel,0,2);
            Controls.Add(choices);
            AcceptButton=report;
            CancelButton=cancel;
        }
    }

    sealed class BuildSettingsDialog : Form {
        readonly Dictionary<string,CheckBox> flags=new Dictionary<string,CheckBox>();
        readonly TextBox summaryTitle=new TextBox();
        readonly TextBox brochureSuffixes=new TextBox();
        readonly DateTimePicker reviewersSince=new DateTimePicker();
        readonly DateTimePicker carryBefore=new DateTimePicker();
        readonly ToolTip hints=new ToolTip();
        readonly bool rd;
        readonly string initialTitle;

        public BuildSettingsDialog(bool rd,string title) {
            this.rd=rd;
            Text="Настройки сборки";Font=new Font("Segoe UI",10);
            AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;
            ClientSize=new Size(610,rd?215:720);MinimumSize=new Size(340,220);
            StartPosition=FormStartPosition.CenterParent;ShowInTaskbar=false;MinimizeBox=false;

            var layout=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(14),ColumnCount=1,RowCount=2};
            layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);
            var scroll=new Panel {Dock=DockStyle.Fill,AutoScroll=true,Margin=new Padding(0)};
            var list=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1};
            list.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            scroll.Controls.Add(list);
            layout.Controls.Add(scroll,0,0);
            AddFlag(list,"CurrentDateForNewReviews",rd?"Ставить текущую дату новым проверенным комплектам":"Ставить текущую дату новым проверенным томам",
                false,"Перед сборкой предлагает выбрать сегодняшнюю дату или дату свода для новых проверок.");
            AddFlag(list,rd?"RdNotesAsRemarks":"NotesAsRemarks","Считать «Примечание» замечанием",!rd,
                "При включённом флажке текст в столбце «Примечание» входит в статистику замечаний.");
            AddFlag(list,"UpdateExistingReviews","Обновлять ранее заполненные поля",false,
                "Заполненные поля проверки обновляются по выбранным файлам. Пустые поля источника ничего не стирают.");
            if(!rd) {
                AddFlag(list,"MatchSurnames","Сопоставлять проверяющих по фамилии",true,
                    "При совпадении инициалов имена объединяются сразу, в остальных случаях программа уточняет.");
                AddFlag(list,"CountAllVolumes","Считать все тома без учета коробов",false,
                    "В общем объёме и проверенных учитываются тома без номера короба. План по акту задаёт общий объём, если он заполнен.");
                AddFlag(list,"CountBrochuresAsVolumes","Учитывать брошюры как том",false,
                    "Каждая распознанная брошюра считается отдельным томом вместе со своими фрагментами и ИУЛ.");
                var suffixRow=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                    ColumnCount=2,RowCount=1,Margin=new Padding(0)};
                suffixRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                suffixRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
                suffixRow.Controls.Add(new Label {Text="Суффиксы брошюр",AutoSize=true,Anchor=AnchorStyles.Left},0,0);
                brochureSuffixes.AccessibleName="Суффиксы брошюр";
                brochureSuffixes.AccessibleDescription="Перечислите обозначения через точку с запятой.";
                brochureSuffixes.Anchor=AnchorStyles.Left|AnchorStyles.Right;
                brochureSuffixes.Text=UserSettings.GetText("BrochureSuffixes")??Rules.DefaultBrochureSuffixes;
                hints.SetToolTip(brochureSuffixes,"Укажите обозначения через точку с запятой. «брошюра; бр.» распознаёт «Брошюра 1 из 5» и «бр. 1».");
                suffixRow.Controls.Add(brochureSuffixes,1,0);
                list.Controls.Add(suffixRow);
                AddFlag(list,"CarryForwardRemarks","Переносить итоги замечаний",false,
                    "Сохраняет опубликованные значения замечаний и прибавляет изменения за отчётный период.");
                AddFlag(list,"CarryForwardReviews","Переносить итоги проверки",false,
                    "Сохраняет опубликованные показатели и прибавляет новые проверки за отчётный период.");
                AddFlag(list,"ReviewTotalsBeforeReportDay","Короба и тома накопительно до даты свода",false,
                    "В накопительный итог входят проверки по предыдущий день. Проверки в дату свода отображаются в колонках «Проверено за сутки».");
                AddDateSetting(list,carryBefore,"CarryForwardBefore","Дата отсечки переноса итогов",
                    "Выбранные показатели переносятся за дни до этой даты. Начиная с неё данные пересчитываются по реестру.");
                var carryRemarks=flags["CarryForwardRemarks"];
                var carryReviews=flags["CarryForwardReviews"];
                var reviewsBeforeReportDay=flags["ReviewTotalsBeforeReportDay"];
                EventHandler updateCarryBefore=(sender,e)=> {
                    carryBefore.Enabled=carryRemarks.Checked||carryReviews.Checked;
                    reviewsBeforeReportDay.Enabled=carryReviews.Checked;
                };
                carryRemarks.CheckedChanged+=updateCarryBefore;
                carryReviews.CheckedChanged+=updateCarryBefore;
                updateCarryBefore(this,EventArgs.Empty);
                AddDateSetting(list,reviewersSince,"ReportReviewersSince","Включать в текущий отчёт проверяющих не ранее даты",
                    "Группирует проверяющих на дату отчёта. В «Прочие» входят те, чья последняя проверка была до выбранной даты.");
                AddFlag(list,"RemarksWithBorders","Замечания над «СВОД» в рамках",false,null);
                AddFlag(list,"LightweightSummary","Облегченный сводный xls",true,
                    "Сохраняет скрытые расчёты архивного листа «Проверяющие» как готовые значения, когда они используются только в архиве.");

                list.Controls.Add(new Label {Text="Заголовок свода",AutoSize=true,Margin=new Padding(3,10,3,0)});
                summaryTitle.Multiline=true;summaryTitle.AcceptsReturn=true;summaryTitle.ScrollBars=ScrollBars.Vertical;
                summaryTitle.Height=87;summaryTitle.Dock=DockStyle.Top;
                summaryTitle.Text=(title??"").Replace("\r\n","\n").Replace('\r','\n').Replace("\n",Environment.NewLine);
                initialTitle=summaryTitle.Text.Trim();
                hints.SetToolTip(summaryTitle,"Заголовок из выбранной сводной книги. Для переноса строки нажмите Enter.");
                list.Controls.Add(summaryTitle);
            }

            var buttons=new FlowLayoutPanel {Dock=DockStyle.Fill,AutoSize=true,FlowDirection=FlowDirection.RightToLeft,Padding=new Padding(0,7,0,0)};
            var save=new Button {Text="Сохранить",AutoSize=true,MinimumSize=new Size(106,30),DialogResult=DialogResult.OK};
            var cancel=new Button {Text="Отмена",AutoSize=true,MinimumSize=new Size(94,30),DialogResult=DialogResult.Cancel};
            buttons.Controls.Add(save);buttons.Controls.Add(cancel);
            layout.Controls.Add(buttons,0,1);AcceptButton=save;CancelButton=cancel;
        }

        void AddFlag(TableLayoutPanel list,string key,string caption,bool fallback,string tip) {
            var flag=new CheckBox {Text=caption,AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(3,5,3,5),
                Checked=UserSettings.GetFlag(key,fallback)};
            flags.Add(key,flag);
            list.Controls.Add(flag);
            if(tip!=null)hints.SetToolTip(flag,tip);
        }

        void AddDateSetting(TableLayoutPanel list,DateTimePicker picker,string setting,string caption,string tip) {
            list.Controls.Add(new Label {Text=caption,AutoSize=true,Margin=new Padding(3,6,3,0)});
            DateTime? savedDate=UserSettings.GetDate(setting);
            picker.Format=DateTimePickerFormat.Custom;
            picker.CustomFormat="dd.MM.yyyy";
            picker.ShowCheckBox=true;
            picker.Value=savedDate??DateTime.Today;
            picker.Checked=savedDate.HasValue;
            picker.Width=156;
            picker.Anchor=AnchorStyles.Left;
            picker.AccessibleName=caption;
            list.Controls.Add(picker);
            hints.SetToolTip(picker,tip);
        }

        static string DateSetting(DateTimePicker picker) {
            return picker.Checked?picker.Value.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture):null;
        }

        protected override void OnLoad(EventArgs e) {
            base.OnLoad(e);
            var area=Screen.FromControl(Owner??this).WorkingArea;
            MinimumSize=new Size(Math.Min(MinimumSize.Width,area.Width),Math.Min(MinimumSize.Height,area.Height));
            Size=new Size(Math.Min(Width,area.Width),Math.Min(Height,area.Height));
        }

        public void Save(string titleSetting) {
            var values=flags.ToDictionary(item=>item.Key,item=>(object)item.Value.Checked);
            if(!rd) {
                values["CarryForwardBefore"]=DateSetting(carryBefore);
                values["ReportReviewersSince"]=DateSetting(reviewersSince);
                values["BrochureSuffixes"]=string.IsNullOrWhiteSpace(brochureSuffixes.Text)?null:brochureSuffixes.Text.Trim();
            }
            if(!rd&&summaryTitle.Text.Trim()!=initialTitle) {
                string text=summaryTitle.Text.Trim();
                values[titleSetting]=text==""?null:text;
            }
            UserSettings.SetValues(values);
        }

        protected override void Dispose(bool disposing) {
            if(disposing)hints.Dispose();
            base.Dispose(disposing);
        }
    }

    static class UserSettings {
        static string PathName {get{return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ReviewMerge","settings.json");}}
        static Dictionary<string,object> Load(){try{if(!File.Exists(PathName))return new Dictionary<string,object>();return new JavaScriptSerializer().Deserialize<Dictionary<string,object>>(File.ReadAllText(PathName,Encoding.UTF8))??new Dictionary<string,object>();}catch{return new Dictionary<string,object>();}}
        static void Save(Dictionary<string,object> values){Directory.CreateDirectory(Path.GetDirectoryName(PathName));File.WriteAllText(PathName,new JavaScriptSerializer().Serialize(values),new UTF8Encoding(false));}
        public static bool GetFlag(string name,bool fallback){object value;return Load().TryGetValue(name,out value)&&value is bool?(bool)value:fallback;}
        public static void SetFlag(string name,bool value){var values=Load();values[name]=value;Save(values);}
        public static void SetValues(IDictionary<string,object> changes) {
            var values=Load();
            foreach(var entry in changes) {
                if(entry.Value==null)values.Remove(entry.Key);
                else values[entry.Key]=entry.Value;
            }
            Save(values);
        }
        public static void ClearText(string name,string expected) {
            var values=Load();
            object value;
            if(values.TryGetValue(name,out value)&&string.Equals(value as string,expected,StringComparison.Ordinal)) {
                values.Remove(name);
                Save(values);
            }
        }
        public static string GetText(string name){object value;return Load().TryGetValue(name,out value)?value as string:null;}
        public static DateTime? GetDate(string name) {
            DateTime date;
            return DateTime.TryParseExact(GetText(name),"yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.None,out date)?(DateTime?)date:null;
        }
        public static void SetText(string name,string value){var values=Load();values[name]=value;Save(values);}
        static Dictionary<string,object> Answers(Dictionary<string,object> values,string section){object map;return values.TryGetValue(section,out map)?map as Dictionary<string,object>??new Dictionary<string,object>():new Dictionary<string,object>();}
        public static string PairKey(string raw,string known){return Rules.NameKey(raw)+" = "+Rules.NameKey(known);}
        public static bool? GetAnswer(string section,string key){object value;return Answers(Load(),section).TryGetValue(key,out value)&&value is bool?(bool?)(bool)value:null;}
        public static void SetAnswer(string section,string key,bool answer){var values=Load();var answers=Answers(values,section);answers[key]=answer;values[section]=answers;Save(values);}
        public static int AnswerCount(){var values=Load();return Answers(values,"SamePerson").Count+Answers(values,"Marks").Count;}
        public static void ForgetAnswers(){var values=Load();values.Remove("SamePerson");values.Remove("Marks");Save(values);}
    }
}

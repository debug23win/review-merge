"""Main window, settings dialog and scrolling at reduced window sizes."""
import os, shutil, subprocess, uuid
from pathlib import Path
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'tests/.runs' / uuid.uuid4().hex
OUT.mkdir(parents=True)
# The harness opens the window, shows the link as after a saved answer (no settings are written) and checks the controls.
HARNESS = r'''
using System; using System.Collections.Generic; using System.Drawing; using System.IO; using System.Linq; using System.Reflection; using System.Windows.Forms; using ReviewMerge;
class UiTest {
    static MainForm f;
    static T Get<T>(string name){return (T)typeof(MainForm).GetField(name,BindingFlags.NonPublic|BindingFlags.Instance).GetValue(f);}
    static void Pump(){for(int i=0;i<20;i++){Application.DoEvents();System.Threading.Thread.Sleep(25);}}
    static void CheckBoxChoice(List<string> errors,bool tie) {
        const BindingFlags constructor=BindingFlags.Instance|BindingFlags.NonPublic;
        var reviewers=new List<BoxReviewer>();
        reviewers.Add((BoxReviewer)Activator.CreateInstance(typeof(BoxReviewer),constructor,null,new object[]{"Анна",2,46345.0},null));
        reviewers.Add((BoxReviewer)Activator.CreateInstance(typeof(BoxReviewer),constructor,null,new object[]{"Борис",tie?2:1,46345.0},null));
        var conflict=(BoxAssignmentConflict)Activator.CreateInstance(typeof(BoxAssignmentConflict),constructor,null,new object[]{"ПД №1",reviewers},null);
        Type type=typeof(MainForm).Assembly.GetType("ReviewMerge.BoxAssignmentDialog",true);
        using(var dialog=(Form)Activator.CreateInstance(type,new object[]{conflict})) {
            var boxes=(ListBox)type.GetField("list",constructor).GetValue(dialog);
            var assign=(Button)dialog.AcceptButton;
            if(boxes.SelectedIndex!=(tie?-1:0)||assign.Enabled==tie)errors.Add("incorrect automatic box selection");
            boxes.SelectedIndex=1;
            if(!assign.Enabled||(string)type.GetProperty("SelectedReviewer").GetValue(dialog,null)!="Борис")errors.Add("manual box selection failed");
        }
    }
    // Fully inside the client area of every parent up to the page, which scrolls.
    static bool Inside(Control c){var r=new Rectangle(Point.Empty,c.Size);for(Control k=c;k.Parent!=null&&!(k is TabPage);k=k.Parent){r.Offset(k.Location);if(r.Left<0||r.Top<0||r.Right>k.Parent.ClientSize.Width||r.Bottom>k.Parent.ClientSize.Height)return false;}return true;}
    static IEnumerable<Control> ControlsIn(Control parent) {
        foreach(Control child in parent.Controls) {
            yield return child;
            foreach(var item in ControlsIn(child))yield return item;
        }
    }
    static void CheckSettings(List<string> errors) {
        var button=Get<Button>("settingsButton");
        if(!button.Visible||!Inside(button))errors.Add("settings button clipped "+button.Bounds);
        if(ControlsIn(f).OfType<CheckBox>().Any())errors.Add("checkbox still in the main window");
        var readTitle=typeof(XlsxReader).GetMethod("ReadSummaryTitle",BindingFlags.Static|BindingFlags.NonPublic);
        Func<string,string,string> title=(file,sheet)=>(string)readTitle.Invoke(null,
            new object[]{Path.Combine(AppDomain.CurrentDomain.BaseDirectory,file),sheet,"Все загруженные файлы"});
        string archiveTitle=title("title-fixture.xlsx","СВОД для архива");
        if(archiveTitle!="Архивный заголовок\nВторая строка")errors.Add("archive title "+archiveTitle);
        if(title("title-fixture.xlsx","СВОД")!="Заголовок СВОД")errors.Add("explicit summary title");
        if(title("title-other.xlsx","СВОД для архива")!="Другой заголовок")errors.Add("fallback title for the next workbook");
        if(title("title-tracked.xlsx","Новое имя")!="Заголовок переименованного листа")errors.Add("tracked summary title");
        var type=typeof(MainForm).Assembly.GetType("ReviewMerge.BuildSettingsDialog",true);
        foreach(bool rd in new[]{false,true}) {
            using(var dialog=(Form)Activator.CreateInstance(type,new object[]{rd,archiveTitle})) {
                dialog.Show(f);Pump();
                var options=ControlsIn(dialog).OfType<CheckBox>().ToList();
                if(options.Count!=(rd?3:11))errors.Add("settings flags count "+options.Count);
                foreach(var option in options) {
                    if(!option.Visible||!Inside(option)||option.Width<option.PreferredSize.Width)
                        errors.Add("settings flag clipped "+option.Text+" "+option.Bounds);
                }
                var dates=ControlsIn(dialog).OfType<DateTimePicker>().ToList();
                if(dates.Count!=(rd?0:2)||dates.Any(d=>!d.ShowCheckBox||!Inside(d)))errors.Add("invalid date cutoffs");
                if(!rd&&dates.Count==2) {
                    var carryDate=dates.Single(d=>d.AccessibleName=="Дата отсечки переноса итогов");
                    var carryFlags=options.Where(c=>c.Text.StartsWith("Переносить итоги ")).ToList();
                    var previousDay=options.Single(c=>c.Text=="Короба и тома накопительно до даты свода");
                    foreach(var flag in carryFlags)flag.Checked=false;
                    if(carryDate.Enabled)errors.Add("carry cutoff enabled without carry flags");
                    if(previousDay.Enabled||previousDay.Checked)errors.Add("previous day option enabled by default");
                    foreach(var flag in carryFlags) {
                        flag.Checked=true;
                        if(!carryDate.Enabled)errors.Add("carry cutoff unavailable for "+flag.Text);
                        if(previousDay.Enabled!=(flag.Text=="Переносить итоги проверки"))errors.Add("invalid previous day option availability");
                        flag.Checked=false;
                    }
                }
                var editors=ControlsIn(dialog).OfType<TextBox>().ToList();
                var editor=editors.SingleOrDefault(t=>t.Multiline);
                var suffixes=editors.SingleOrDefault(t=>t.AccessibleName=="Суффиксы брошюр");
                if(rd?suffixes!=null:suffixes==null||!Inside(suffixes)||suffixes.Text!=Rules.DefaultBrochureSuffixes)errors.Add("invalid brochure suffixes editor");
                if(!rd&&options.Single(c=>c.Text=="Учитывать брошюры как том").Checked)errors.Add("brochures enabled by default");
                if(!rd&&editor!=null&&editor.Text!="Архивный заголовок"+Environment.NewLine+"Вторая строка")errors.Add("title field was not filled");
                if(rd?editor!=null:editor==null)errors.Add("invalid title editor");
                if(!rd&&editor!=null&&suffixes!=null) {
                    var scroll=ControlsIn(dialog).OfType<Panel>().Single(p=>p.AutoScroll);
                    dialog.Height=Math.Min(dialog.Height,(int)(420*dialog.CurrentAutoScaleDimensions.Height/96f));
                    Pump();
                    if(!scroll.VerticalScroll.Visible)errors.Add("short settings window does not scroll");
                    scroll.AutoScrollPosition=new Point(0,scroll.DisplayRectangle.Height);Pump();
                    if(!Inside(editor))errors.Add("title editor unreachable after scrolling down");
                    scroll.AutoScrollPosition=Point.Empty;Pump();
                    if(!Inside(suffixes))errors.Add("brochure suffixes editor unreachable after scrolling up");
                }
                if(!Inside((Control)dialog.AcceptButton)||!Inside((Control)dialog.CancelButton))errors.Add("settings buttons clipped");
            }
        }
    }
    static void CheckNewReviewDateDialog(List<string> errors) {
        var type=typeof(MainForm).Assembly.GetType("ReviewMerge.NewReviewDateDialog",true);
        using(var dialog=(Form)Activator.CreateInstance(type,new object[]{new DateTime(2026,12,7),new DateTime(2026,12,4)})) {
            dialog.Show(f);Pump();
            var choices=ControlsIn(dialog).OfType<Button>().ToDictionary(b=>b.DialogResult);
            if(!choices[DialogResult.Yes].Text.EndsWith("07.12.2026")||
               !choices[DialogResult.No].Text.EndsWith("04.12.2026")||
               dialog.CancelButton!=choices[DialogResult.Cancel]||choices.Values.Any(b=>!b.Visible||!Inside(b)))
                errors.Add("invalid date choices");
        }
    }
    [STAThread] static int Main() {
        f=new MainForm();f.StartPosition=FormStartPosition.Manual;f.Location=new Point(0,0);f.Show();Pump();
        float scale=f.CurrentAutoScaleDimensions.Height/96f;var errors=new List<string>();
        CheckBoxChoice(errors,false);CheckBoxChoice(errors,true);
        var link=Get<LinkLabel>("forgetNames");link.Text="Забыть сохранённые ответы (12)";link.Visible=true;f.PerformLayout();Pump();
        CheckSettings(errors);CheckNewReviewDateDialog(errors);
        Get<TableLayoutPanel>("baseLine").Visible=true;Pump();
        var basePath=Get<TextBox>("basePath");
        if(!basePath.Visible||!Inside(basePath))errors.Add("element base path clipped "+basePath.Bounds);
        var summarySheet=Get<TextBox>("summarySheetName");
        if(!summarySheet.Visible||!Inside(summarySheet))errors.Add("summary sheet name is hidden or clipped "+summarySheet.Bounds+" in "+summarySheet.Parent.ClientSize);
        if(!Inside(link)||link.Width<link.GetPreferredSize(Size.Empty).Width-1)errors.Add("forget link "+link.Bounds);
        int n=0;foreach(var b in Get<List<Button>>("editingButtons")){n++;if(b.Visible&&!Inside(b))errors.Add("button "+n+" clipped "+b.Bounds);}
        // A window as low as the working area of 1920x1080 at 150 %: the list and the log keep about four rows and the page scrolls.
        f.MinimumSize=Size.Empty;f.Size=new Size(f.Width,(int)(693*scale));Pump();
        var page=Get<TabControl>("tabs").TabPages[0];var files=Get<ListView>("files");var log=Get<RichTextBox>("log");
        if(files.Height<95*scale||log.Height<95*scale||!page.VerticalScroll.Visible)errors.Add("short window: list "+files.Height+", log "+log.Height+", scroll "+page.VerticalScroll.Visible);
        // A path copied in Explorer with «Копировать как путь» comes in quotes.
        if(MainForm.CleanPath(" \"C:\\Свод\\ПД.xlsx\" ")!="C:\\Свод\\ПД.xlsx"||MainForm.CleanPath(null)!="")errors.Add("quoted path not cleaned");
        foreach(string e in errors)Console.WriteLine(e);
        f.Close();return errors.Count;
    }
}
'''
book = Workbook()
book.active.title = 'СВОД'
book.active['A1'] = 'Заголовок СВОД'
archive = book.create_sheet('СВОД для архива')
archive['A1'] = 'Архивный заголовок\nВторая строка'
book.save(OUT / 'title-fixture.xlsx')
book.remove(archive)
book.active['A1'] = 'Другой заголовок'
book.save(OUT / 'title-other.xlsx')
book.active.title = 'Старое имя'
book.active['A1'] = 'Заголовок переименованного листа'
book.defined_names.add(DefinedName('_ReviewMergeSummarySheet', attr_text="'Старое имя'!$A$1"))
book.save(OUT / 'title-tracked.xlsx')
book.close()
shutil.copy(ROOT / 'Свод_проверки.exe', OUT / 'Свод_проверки.exe')
(OUT / 'UiTest.cs').write_text(HARNESS, encoding='utf-8')
# csc of the .NET Framework on Windows, mcs of Mono elsewhere; the same switches with «/» or «-».
windows = os.name == 'nt'
compiler = str(Path(os.environ.get('WINDIR', '')) / 'Microsoft.NET/Framework64/v4.0.30319/csc.exe') if windows else 'mcs'
flag = '/' if windows else '-'
subprocess.run([compiler, flag + 'nologo', flag + 'codepage:65001', flag + 'target:exe', flag + 'out:' + str(OUT / 'UiTest.exe'), flag + 'r:' + str(OUT / 'Свод_проверки.exe'),
                flag + 'r:System.Windows.Forms.dll', flag + 'r:System.Drawing.dll', str(OUT / 'UiTest.cs')], check=True, timeout=120)
run = [str(OUT / 'UiTest.exe')] if windows else ['mono', str(OUT / 'UiTest.exe')]
result = subprocess.run(run, cwd=OUT, capture_output=True, text=True, timeout=120)
assert result.returncode == 0, result.stdout + result.stderr
print('UI tests passed: box recommendation, tie and manual choice, visible controls, scroll layout and quoted paths')

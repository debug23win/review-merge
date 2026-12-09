"""«Замечания устранены» and the counters above «СВОД»; artificial data only."""
import json, shutil, subprocess, uuid
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
EXE = ROOT / 'Свод_проверки.exe'
MAIN = 'Все загруженные файлы'
B = ROOT / 'tests/.runs' / uuid.uuid4().hex
B.mkdir(parents=True)


def book(path, documents):
    w = load_workbook(ROOT / 'tests/fixtures/Анна.xlsx'); m = w[MAIN]; m.delete_rows(7, m.max_row)
    for r, doc in enumerate(documents, 7):
        values = {1: r - 6, 4: 'pdf', 6: '01.10.2026', 7: '10:00', 8: f'{r:08X}', 11: 'ПД'}; values.update(doc)
        for c, v in values.items(): m.cell(r, c, v)
    w.save(path); return path


def build(output, *sources, date='2026-10-04'):
    """Sources may include switches such as --remarks-with-borders."""
    subprocess.run([str(EXE), '--batch', str(output), date, MAIN, str(output), *map(str, sources)], check=True, timeout=120)
    return json.loads(Path(str(output) + '.run.json').read_text(encoding='utf-8-sig'))


def rows(path):
    """Main sheet rows by document name."""
    m = load_workbook(path)[MAIN]
    return {m.cell(r, 3).value: r for r in range(7, m.max_row + 1) if m.cell(r, 3).value}


def remarks(path, framed=False, sheet='СВОД'):
    """The three values right above the «СВОД» table, two lines each: cached texts, formulas, merges, colors and frames."""
    cached, formulas = load_workbook(path, data_only=True)[sheet], load_workbook(path)[sheet]
    row = next(r for r in range(1, formulas.max_row + 1) if str(cached.cell(r, 4).value or '').startswith('Всего\nзамечаний'))
    assert all(formulas.cell(row, c).alignment.wrap_text for c in (4, 8, 12)) and '&CHAR(10)&' in formulas.cell(row, 4).value, 'two lines in a cell'
    assert row == 4 and formulas.cell(5, 1).value == 'Этап' and formulas.cell(5, 4).value == 'Всего', 'the boxes are right above the table'
    edges = [getattr(formulas.cell(row, c).border, e).style for c in range(4, 16) for e in ('left', 'right', 'top', 'bottom')]
    if framed: assert all(formulas.cell(row, c).border.top.style == 'thin' and formulas.cell(row, c).border.bottom.style == 'thin' for c in range(4, 16)), edges
    else: assert all(e in (None, 'none') for e in edges), ('plain text without frames', edges)
    merges = set(map(str, formulas.merged_cells.ranges))
    for first in (4, 8, 12):
        assert '%s%d:%s%d' % (chr(64 + first), row, chr(64 + first + 3), row) in merges, (first, row)
    colors = [formulas.cell(row, c).font.color.rgb for c in (4, 8, 12)]
    assert colors == ['FF996600', 'FF00B050', 'FFFF0000'] and all(formulas.cell(row, c).font.b for c in (4, 8, 12)), colors
    assert all(formulas.cell(row, c).value.startswith('="') and 'COUNTIFS(' in formulas.cell(row, c).value for c in (4, 8, 12))
    removed = ('Расшифровка замечаний по реестру', 'Томов с замечаниями —',
               'Техническая часть и прочие разделы —', 'Сметные разделы —',
               'Прежние итоги на', 'Изменение за отчётный период —', 'Итог с переносом —',
               'Каждый проверенный том учитывается один раз.')
    assert all(not str(cell.value or '').startswith(removed) for cell in cached['A'])
    return [cached.cell(row, c).value for c in (4, 8, 12)]

documents = [{3: 'Том 1', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 13: 1},
             {2: 'Объектные и локальные сметные расчеты', 3: 'Том 2_фрагмент1', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 19: 'Ошибка описи'},
             {3: 'Том 2_фрагмент2', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 20: 'Примечание'},
             {3: 'Том 3', 9: 'Борис', 10: datetime(2026, 10, 3), 12: 2, 14: 1},
             {3: 'Том 3-УЛ', 9: 'Борис', 10: datetime(2026, 10, 3), 12: 2},
             {3: 'Том 4', 9: 'Борис', 10: datetime(2026, 10, 3), 12: 2},
             {2: 'Сметная документация', 3: 'Том 5', 9: 'Борис', 10: datetime(2026, 10, 5), 12: 3, 13: 1},
             {2: 'Сметная документация', 3: 'Том 6', 12: 3, 19: 'Не проверен'}]
output = book(B / 'svod.xlsx', documents)
build(output)

# The column is added after «Примечание» with the header, its number and an empty cell for every document.
m = load_workbook(output)[MAIN]
assert m['U5'].value == 'Примечание' and m['V5'].value == 'Замечания устранены' and m['V6'].value == 22, [m.cell(5, c).value for c in range(19, 24)]
assert all(m.cell(r, 22).value is None for r in range(7, 15))
assert m.auto_filter.ref is None or m.auto_filter.ref.split(':')[1].startswith('V')
# Checked up to 04.10 with remarks: Том 1, Том 2 (both fragments), Том 3 (with its ИУЛ). Том 5 is checked later, Том 6 is not checked.
assert remarks(output) == ['Всего\nзамечаний: 3', 'Устранено\nзамечаний: 0', 'Устраняется\nзамечаний: 3']

# Marks typed in the consolidated book: 1 and a date resolve, «нет» and 0 do not; a mark in any part resolves the volume.
w = load_workbook(output); m = w[MAIN]; r = rows(output)
m.cell(r['Том 1'], 22, 1); m.cell(r['Том 2_фрагмент1'], 22, datetime(2026, 10, 4)); m.cell(r['Том 2_фрагмент2'], 22, 'нет'); m.cell(r['Том 3'], 22, 0)
w.save(output)
build(output)
assert remarks(output) == ['Всего\nзамечаний: 3', 'Устранено\nзамечаний: 2', 'Устраняется\nзамечаний: 1']
m = load_workbook(output)[MAIN]
assert m.cell(r['Том 2_фрагмент1'], 22).value == datetime(2026, 10, 4) and m.cell(r['Том 2_фрагмент1'], 22).is_date, 'a date stays a date, its cell keeps its format'
assert m.cell(r['Том 1'], 22).value == 1 and m.cell(r['Том 2_фрагмент2'], 22).value == 'нет'

# A reviewer's file with the column updates the consolidated book: a filled value of a later file wins, an empty one changes nothing.
# The ИУЛ has no remarks of its own; its mark resolves Том 3 all the same.
reviewer = B / 'Борис.xlsx'; shutil.copy(output, reviewer)
w = load_workbook(reviewer); m = w[MAIN]
m.cell(r['Том 2_фрагмент2'], 22, 1); m.cell(r['Том 3-УЛ'], 22, 'да'); m.cell(r['Том 1'], 22, None); m.cell(r['Том 5'], 22, datetime(2026, 10, 6))
w.save(reviewer)
build(output, reviewer)
m = load_workbook(output)[MAIN]
assert [m.cell(r[name], 22).value for name in ('Том 1', 'Том 2_фрагмент2', 'Том 3', 'Том 3-УЛ')] == [1, 1, 0, 'да']
assert m.cell(r['Том 5'], 22).value == datetime(2026, 10, 6) and m.cell(r['Том 5'], 22).number_format.lower() == 'dd.mm.yyyy', 'a new date gets the date format'
assert remarks(output) == ['Всего\nзамечаний: 3', 'Устранено\nзамечаний: 3', 'Устраняется\nзамечаний: 0']

# The reference sheet keeps the rule as formulas: a mark per file and a resolved flag per volume.
reference = load_workbook(output)['Справка по томам']
heads = {reference.cell(6, c).value: c for c in range(1, reference.max_column + 1) if reference.cell(6, c).value}
assert 'Отмечено устранение' in heads and 'Замечания тома устранены' in heads, sorted(h for h in heads if isinstance(h, str))[:5]
mark_cell = reference.cell(7, heads['Отмечено устранение']).value
assert mark_cell.startswith('=IF(') and "'Все загруженные файлы'!V" in mark_cell and '"НЕТ"' in mark_cell, mark_cell
assert reference.cell(7, heads['Замечания тома устранены']).value.startswith('=IF(AND(')

# Plain text by default; the option frames the same values.
build(output, '--remarks-with-borders')
assert remarks(output, framed=True) == ['Всего\nзамечаний: 3', 'Устранено\nзамечаний: 3', 'Устраняется\nзамечаний: 0']

# «Итоги работы»: non-zero boxes and volumes of the first table are bold, zeros are not; rules keep it so in Excel.
work, values = load_workbook(output)['Итоги работы'], load_workbook(output, data_only=True)['Итоги работы']
last = 6  # the first table ends at its last date row; the alternative table below has dates too
while isinstance(values.cell(last + 1, 2).value, datetime): last += 1
checked = 0
for r in range(6, last + 1):
    for c in range(3, work.max_column + 1):
        v = values.cell(r, c).value
        if isinstance(v, (int, float)):
            assert bool(work.cell(r, c).font.b) == (v != 0), (r, c, v, work.cell(r, c).font.b); checked += 1
assert checked >= 20 and any(values.cell(r, c).value == 0 for r in range(7, last + 1) for c in range(3, 8))
rules = [(rule.operator, rule.formula) for cf in work.conditional_formatting for rule in cf.rules]
assert ('notEqual', ['0']) in rules and ('equal', ['0']) in rules, rules
total = next(c for c in range(3, work.max_column + 1) if work.cell(4, c).value == 'ВСЕГО')
assert any(str(cf.sqref) == 'C6:%s%d' % (get_column_letter(total + 1), last) for cf in work.conditional_formatting), [str(cf.sqref) for cf in work.conditional_formatting]

# The work totals title is not merged; the PDF shows the boxes on the first page.
work = load_workbook(output)['Итоги работы']
assert not any(str(x).startswith('A1:') for x in work.merged_cells.ranges) and work['A1'].alignment.horizontal == 'left'
report = json.loads(Path(str(output) + '.run.json').read_text(encoding='utf-8-sig'))
assert report['PdfError'] is None and Path(report['Pdf']).exists(), report

# «Примечание» is a remark in PD by default; --notes-not-remarks makes it a comment: no remark, no type, no volume with remarks.
notes = [{3: 'Том 7', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 20: 'выдан ранее'}, {3: 'Том 8', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 13: 1}]
counted = book(B / 'notes-on.xlsx', notes)
assert build(counted)['WithIssues'] == 2
assert remarks(counted)[0] == 'Всего\nзамечаний: 2'
comment = book(B / 'notes-off.xlsx', notes)
assert build(comment, '--notes-not-remarks')['WithIssues'] == 1
assert remarks(comment)[0] == 'Всего\nзамечаний: 1'
types = load_workbook(comment, data_only=True)['Стат. по типам']
head = next(c for c in range(1, types.max_column + 1) if types.cell(4, c).value == 'Дополнительные текстовые замечания')
assert all(types.cell(r, head).value in (0, None, '') for r in range(6, types.max_row + 1)), 'no type for a comment'
reference = load_workbook(comment)['Справка по томам']
heads = {reference.cell(6, c).value: c for c in range(1, reference.max_column + 1) if reference.cell(6, c).value}
issue = reference.cell(7, heads['Есть замечания']).value
assert "'Все загруженные файлы'!T7" in issue and "!U7" not in issue and '\u00a0' in issue and 'CHAR(160)' not in issue, issue
# A reviewer cell of spaces only is not a check, in the formula as in the program.
checked = reference.cell(7, heads['Файл проверен']).value
assert "LEN(TRIM(SUBSTITUTE(" in checked and "!I7&\"\"" in checked, checked

# The row of column numbers moved among the data by a sort has 22 in «Замечания устранены»: it is neither a volume with remarks nor resolved.
moved = book(B / 'numbers.xlsx', documents[:2]); build(moved)
w = load_workbook(moved); m = w[MAIN]
assert m['V5'].value == 'Замечания устранены'
for c in range(1, 23): m.cell(9, c, c)
w.save(moved)
assert build(moved)['Documents'] == 2
assert remarks(moved) == ['Всего\nзамечаний: 2', 'Устранено\nзамечаний: 0', 'Устраняется\nзамечаний: 2']

# A hand-entered archive supplies the starting totals. Later runs use the last saved register snapshot.
archive='СВОД для архива'
carry=book(B/'carry.xlsx',[
    {3: 'Технический том', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 13: 1},
    {2: 'Объектные и локальные сметные расчеты', 3: '960-01-6674-СМ1', 9: 'Анна',
     10: datetime(2026, 10, 4), 12: 2, 20: 'Есть замечание'},
])
w=load_workbook(carry)
s=w.create_sheet(archive)
s['A2']='По состоянию на 17:00 02.10.2026'
s['D4']='Всего замечаний'
s['H4']='Устранено замечаний'
s['L4']='Устраняется замечаний'
s['G4'],s['K4'],s['O4']=10,3,7
# Rebuilding a previously generated archive removes its breakdown beside the user's note.
s['A20']='Примечание: сохранить текст из книги'
s['A21']='Расшифровка замечаний по реестру на 02.10.2026'
s['A22']='Томов с замечаниями — 1, устранено — 0, устраняется — 1.'
s['A23']='Итог с переносом — 10, устранено — 3, устраняется — 7.'
s.merge_cells('A21:S21')
w.save(carry)

def carry_counts(total, resolved):
    assert remarks(carry,sheet=archive)==[
        f'Всего\nзамечаний: {total}',f'Устранено\nзамечаний: {resolved}',f'Устраняется\nзамечаний: {total-resolved}',
    ]

def blue_names(path):
    w=load_workbook(path)
    sheet=w[MAIN]
    rules=[(area,rule) for area in sheet.conditional_formatting for rule in area.rules
           if rule.formula==['N("ReviewMerge.EstimateRemarks")=0']]
    for _,rule in rules:
        assert rule.dxf.font.color.rgb=='FF0070C0'
    return [str(area.sqref) for area,_ in rules]

switch='--carry-forward-remarks'
build(carry,switch,'--recalculate-history')
carry_counts(11,3)
w=load_workbook(carry,data_only=True)
assert any(cell.value=='Примечание: сохранить текст из книги' for cell in w[archive]['A'])
assert blue_names(carry)==['C8']
build(carry,switch,'--recalculate-history')
carry_counts(11,3)
assert blue_names(carry)==['C8']

# A resolution on an earlier volume changes the result, even on a repeated report date.
w=load_workbook(carry)
sheet=w[MAIN]
column=next(c.column for c in sheet[5] if c.value=='Замечания устранены')
sheet.cell(7,column,'да')
w.save(carry)
build(carry,switch,'--recalculate-history')
carry_counts(11,4)
build(carry,switch,'--recalculate-history','--notes-not-remarks')
carry_counts(11,4)
assert not blue_names(carry)
build(carry,'--recalculate-history')
carry_counts(2,1)

today = datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)
published = today - timedelta(days=4)
older = {3: 'Старый том', 6: published, 9: 'Анна', 10: published, 12: 1}
fresh = {3: 'Новый том', 6: published, 12: 2}
period = book(B/'period.xlsx', [older, fresh])
w = load_workbook(period)
s = w.create_sheet(archive)
s['A2'] = f'По состоянию на 17:00 {published:%d.%m.%Y}'
s['D4'], s['G4'] = 'Всего замечаний:', 10
s['H4'], s['K4'] = 'Устранено замечаний:', 3
s['B8'], s['H8'], s['J8'] = published, 7, 42
placeholder = published + timedelta(days=1)
s['B9'], s['C9'] = placeholder, 17/24
stats = w.create_sheet('Стат. по зам.')
stats['B6'] = published
stats['B7'] = placeholder
stats['C6'], stats['E6'], stats['G6'] = 50, 42, 42
stats['I6'], stats['K6'] = 8, 9
types = w.create_sheet('Стат. по типам')
types['B6'], types['C6'] = published, 7
work = w.create_sheet('Итоги работы')
work['C4'] = 'ВСЕГО'
work['B7'], work['C7'], work['D7'] = published, 7, 42
work['B8'] = placeholder
w.save(period)
w.close()
incoming = book(B/'period-source.xlsx', [older, fresh])
w = load_workbook(incoming)
w[MAIN]['M7'] = 1  # A retroactive mark must not increase the published total.
w[MAIN]['I8'], w[MAIN]['J8'], w[MAIN]['M8'] = 'Анна', published, 1
w.save(incoming)
w.close()
report_date = published + timedelta(days=2)
for keep_remarks in (False, True):
    for keep_reviews in (False, True):
        dated = B/f'report-date-{keep_remarks}-{keep_reviews}.xlsx'
        shutil.copy(period,dated)
        flags = ['--report-date-for-new']
        if keep_remarks:
            flags.append(switch)
        if keep_reviews:
            flags.append('--carry-forward-reviews')
        build(dated, incoming, *flags, date=f'{report_date:%Y-%m-%d}')
        assert remarks(dated, sheet=archive)[0] == f'Всего\nзамечаний: {11 if keep_remarks else 2}'
        w = load_workbook(dated, data_only=True)
        assert (w[MAIN]['J7'].value,w[MAIN]['J8'].value)==(published,report_date)
        assert [c.value for c in w[archive]['B'] if isinstance(c.value,datetime)]==[published,report_date]
        expected_checks = (7,42) if keep_reviews else (1,1)
        assert (w[archive]['H8'].value,w[archive]['J8'].value)==expected_checks
        current = next(c.row for c in w[archive]['B'] if c.value == report_date)
        assert tuple(w[archive].cell(current,c).value for c in (8,10,16,18)) == ((8,43,1,1) if keep_reviews else (2,2,1,1))
        assert w[archive].cell(current,12).value>=0 and w[archive].cell(current,14).value>=0
        work = w['Итоги работы']
        total = next(c.column for c in work[4] if c.value=='ВСЕГО')
        assert (work.cell(7,total).value,work.cell(7,total+1).value)==expected_checks
        assert (work.cell(6,total).value,work.cell(6,total+1).value)==((8,43) if keep_reviews else (2,2))
        stats = w['Стат. по зам.']
        assert tuple(stats[c].value for c in ('C6','E6','G6')) == ((50,42,42) if keep_reviews else (2,1,1))
        current = next(c.row for c in stats['B'] if c.value == report_date)
        assert tuple(stats.cell(current,c).value for c in (5,7,13,15)) == ((43,43,1,1) if keep_reviews else (2,2,1,1))
        assert (stats['I6'].value,stats['K6'].value)==((8,9) if keep_remarks else (1,1))
        assert w['Стат. по типам']['C6'].value==(7 if keep_remarks else 1)
        w.close()

# A held publication retains its previous totals. Work on one day must never become another day's daily result.
lagged=B/'review-totals-before-report-day.xlsx'
shutil.copy(period,lagged)
review_flag='--carry-forward-reviews'
before_report_flag='--review-totals-before-report-day'
for previous_day in (False,True,False,True):
    flags=[review_flag,'--report-date-for-new']+([before_report_flag] if previous_day else [])
    build(lagged,incoming,*flags,date=f'{report_date:%Y-%m-%d}')
    w=load_workbook(lagged,data_only=True)
    current=next(row for row in w[archive].values if row[1]==report_date)
    assert (current[7],current[9],current[15],current[17])==((7,42,0,0) if previous_day else (8,43,1,1))
    stats=next(row for row in w['Стат. по зам.'].values if row[1]==report_date)
    assert (stats[4],stats[6],stats[12],stats[14])==((43,42,1,0) if previous_day else (43,43,1,1))
    w.close()

# A workbook created by v2.1.21 can already have prior work in the current dated row.
w=load_workbook(lagged)
s=w[archive]
current_row=next(cell.row for cell in s['B'] if cell.value==report_date)
s.cell(current_row,8,9)
s.cell(current_row,10,44)
s.cell(current_row,16,2)
s.cell(current_row,18,2)
w.defined_names[f'_ReviewMergeReviewsBefore_{report_date:%Y%m%d}'].attr_text='1'
w.save(lagged)
w.close()
build(lagged,review_flag,before_report_flag,'--recalculate-history',date=f'{report_date:%Y-%m-%d}')
w=load_workbook(lagged,data_only=True)
current=next(row for row in w[archive].values if row[1]==report_date)
assert (current[7],current[9],current[15],current[17])==(7,42,0,0)
w.close()
next_report=report_date+timedelta(days=1)
build(lagged,review_flag,before_report_flag,'--recalculate-history',date=f'{next_report:%Y-%m-%d}')
w=load_workbook(lagged,data_only=True)
current=next(row for row in w[archive].values if row[1]==next_report)
assert (current[7],current[9],current[15],current[17])==(7,42,0,0)
w.close()
build(lagged,review_flag,'--recalculate-history',date=f'{next_report:%Y-%m-%d}')
w=load_workbook(lagged,data_only=True)
current=next(row for row in w[archive].values if row[1]==next_report)
assert (current[7],current[9],current[15],current[17])==(7,42,0,0)
w.close()

direct = B/'carry-with-source-dates.xlsx'
shutil.copy(period,direct)
build(direct, incoming, switch, date=f'{report_date:%Y-%m-%d}')
w = load_workbook(direct, data_only=True)
assert (w[archive]['H8'].value,w[archive]['J8'].value)==(2,2)
assert w['Стат. по зам.']['G6'].value==2 and w['Стат. по зам.']['K6'].value==9
w.close()
for _ in range(2):
    build(period, incoming, switch, '--current-date-for-new', date=f'{today:%Y-%m-%d}')
    assert remarks(period, sheet=archive)[0] == 'Всего\nзамечаний: 11'
    w = load_workbook(period, data_only=True)
    s = w[archive]
    assert [c.value for c in s['B'] if isinstance(c.value, datetime)] == [published, today]
    assert (s['H8'].value,s['J8'].value)==(1,1)
    stats = w['Стат. по зам.']
    assert [c.value for c in stats['B'] if isinstance(c.value, datetime)] == [published, today]
    assert tuple(stats[c].value for c in ('C6','E6','G6','I6','K6')) == (2,1,1,8,9)
    current = next(c.row for c in stats['B'] if c.value == today)
    assert stats.cell(current,11).value == 11 and w['Стат. по типам']['C6'].value == 7
    w.close()

# Preserve the last publication strictly before the cutoff, including both remark counters.
dated_carry = book(B/'dated-carry.xlsx', [
    {3: f'Том {day}', 9: 'Анна', 10: datetime(2026,10,day), 12: day, 13: 1}
    for day in (2, 3, 4)
])
w = load_workbook(dated_carry)
s = w.create_sheet(archive)
s['A2'] = 'По состоянию на 17:00 02.10.2026'
s['D4'], s['H4'] = 'Всего замечаний: 10', 'Устранено замечаний: 3'
w.save(dated_carry)
w.close()
build(dated_carry,switch,'--recalculate-history',date='2026-10-02')
build(dated_carry,switch,'--carry-forward-reviews','--recalculate-history',date='2026-10-03')
w=load_workbook(dated_carry,data_only=True)
s=w[archive]
assert next((row[7],row[9]) for row in s.values if row[1]==datetime(2026,10,3))==(2,2)
w.close()
w = load_workbook(dated_carry)
s = w[archive]
s['D4'], s['H4'] = 'Всего замечаний: 40', 'Устранено замечаний: 6'
for day in (2,3):
    row = next(c.row for c in s['B'] if c.value==datetime(2026,10,day))
    s.cell(row,8,40+day)
    s.cell(row,10,40+day)
    stats = w['Стат. по зам.']
    row = next(c.row for c in stats['B'] if c.value==datetime(2026,10,day))
    stats.cell(row,11,40+day)
w.save(dated_carry)
w.close()
for current_minimum in ((44,44),(45,46)):
    build(dated_carry,switch,'--carry-forward-reviews','--carry-forward-before=2026-10-03',
          '--reviewers-since=2026-10-04','--recalculate-history',date='2026-10-04')
    assert remarks(dated_carry,sheet=archive)==['Всего\nзамечаний: 12','Устранено\nзамечаний: 3','Устраняется\nзамечаний: 9']
    w = load_workbook(dated_carry,data_only=True)
    s = w[archive]
    checks = {row[1].day:(row[7],row[9]) for row in s.values if isinstance(row[1],datetime)}
    assert checks == {2:(42,42),3:(2,2),4:current_minimum},checks
    totals = {row[1].day:row[10] for row in w['Стат. по зам.'].values if isinstance(row[1],datetime)}
    assert totals == {2:42,3:11,4:12},totals
    w.close()
    if current_minimum==(44,44):
        w=load_workbook(dated_carry)
        s=w[archive]
        day=next(c.row for c in s['B'] if c.value==datetime(2026,10,4))
        assert 'MAX(COUNTIFS(' in s.cell(day,8).value and 'MAX(' not in s.cell(day,16).value
        s.cell(day,8,45)
        s.cell(day,10,46)
        w.save(dated_carry)
        w.close()

brochures = book(B/'carry-brochures.xlsx', [
    {3: f'Том (Брошюра {n} из 2)', 9: 'Анна', 10: datetime(2026, 10, 2), 12: 1, 13: 1}
    for n in (1, 2)
])
build(brochures, date='2026-10-02')
w = load_workbook(brochures)
w[MAIN]['V7'] = w[MAIN]['V8'] = 1
w.save(brochures)
w.close()
build(brochures, date='2026-10-02')
published = ['Всего\nзамечаний: 1', 'Устранено\nзамечаний: 1', 'Устраняется\nзамечаний: 0']
assert remarks(brochures) == published
build(brochures, '--brochures-as-volumes', '--carry-forward-remarks', '--carry-forward-before=2026-10-03')
assert remarks(brochures) == published
build(brochures, '--brochures-as-volumes', '--carry-forward-remarks')
assert remarks(brochures) == published

# Manual archive correction and a carried aggregate with only part of its original breakdown.
frozen = book(B/'frozen-reviewers.xlsx', [
    {3:'Том А',9:'Анна',10:datetime(2026,10,2),12:1},
    {3:'Том Б',9:'Борис',10:datetime(2026,10,4),12:2}])
w=load_workbook(frozen)
s=w.create_sheet(archive)
for i,(name,boxes,volumes) in enumerate([
        (datetime(2026,10,2),12,120),(datetime(2026,10,3),8,80),
        ('Анна',4,35),('Прочие',1,14)],8):
    s.cell(i,2,name);s.cell(i,8,boxes);s.cell(i,10,volumes)
w.save(frozen);w.close()
for hold in (True,False,True):
    flags=['--carry-forward-reviews','--report-date-for-new','--reviewers-since=2026-10-02']
    if hold:flags.append('--review-totals-before-report-day')
    build(frozen,*flags,date='2026-10-04')
    w=load_workbook(frozen,data_only=True);s=w[archive]
    row=next(c.row for c in s['B'] if c.value==datetime(2026,10,4))
    values={s.cell(i,2).value:tuple(s.cell(i,c).value for c in (8,10,16,18)) for i in range(row+1,row+5)}
    assert values['Анна']==(4,35,0,0) and values['Прочие']==(1,14,0,0), values
    assert values['Борис']==((0,0,0,0) if hold else (1,1,1,1)),values
    assert values['Перенос без разбивки']==(3,31,0,0),values
    assert tuple(s.cell(row,c).value for c in (8,10,16,18))==tuple(map(sum,zip(*values.values())))
    work=w['Итоги работы'];last=next(c.column for c in work[4] if c.value=='ВСЕГО')
    assert [work.cell(6,last+j).value for j in range(2)]==[sum(work.cell(6,c+j).value for c in range(3,last,2)) for j in range(2)]
    w.close()

print('Remarks summary tests passed: resolved column, remarks, report formatting, carry-forward and changes to brochure grouping')

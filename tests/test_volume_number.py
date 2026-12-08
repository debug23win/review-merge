"""Synthetic regression cases for old/new register columns and formatted reports."""
from pathlib import Path
from copy import copy
from datetime import datetime
import hashlib
import json
import subprocess
import uuid
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
MAIN = 'Все загруженные файлы'
TEMP = ROOT / 'tests/.runs' / uuid.uuid4().hex
TEMP.mkdir(parents=True)


def make(path, new=False, number=None):
    w = load_workbook(ROOT / 'tests/fixtures/Анна.xlsx')
    s = w[MAIN]
    if new:
        s.insert_cols(13)
        s['M5'] = 'Номер\nтома'
        for col in range(13, 22):
            s.cell(6, col, col)
        if number is not None:
            s['M7'] = number
        s['V7'] = 'Пользовательский столбец'
        s.auto_filter.ref = 'A5:V11'
    w.save(path)
    return path


def run(target, *sources, success=True, legacy=False, flags=()):
    completed = subprocess.run([str(ROOT / 'Свод_проверки.exe'), '--batch', str(target),
                                '2026-10-04', MAIN, *map(str, sources), *(['--keep-legacy-report'] if legacy else []), *flags], timeout=90)
    assert (completed.returncode == 0) == success
    if success:
        return json.loads(Path(str(target) + '.run.json').read_text(encoding='utf-8-sig'))


def test_mixed_columns_and_text():
    target = make(TEMP / 'new-master.xlsx', True, '003.21.1.10')
    old = make(TEMP / 'old-source.xlsx')
    w = load_workbook(old)
    m = w[MAIN]
    for col in range(13, 19):
        m.cell(7, col, 1)
    m['S7'] = 'Замечание из старой описи'
    m['T7'] = '=Текст без вычисления'
    m['T7'].data_type = 's'
    m['C25'] = 'Новый документ'; m['D25'] = 'pdf'; m['H25'] = 'CAFEBABE'
    m['I25'] = 'Анна'; m['J25'] = datetime(2026, 10, 2); m['K25'] = 'ПД'; m['L25'] = 1
    m['R25'] = 1; m['T25'] = 'Новый текст'
    w.save(old)
    digest = hashlib.sha256(old.read_bytes()).hexdigest()
    report = run(target, old)
    w = load_workbook(target); m = w[MAIN]; ref = w['Справка по томам']
    assert m['M7'].value == '003.21.1.10' and m['M7'].number_format == '@'
    assert all(m.cell(7, c).value == 1 for c in range(14, 20))
    assert 'Замечание из старой описи' in m['T7'].value
    assert '=Текст без вычисления' in m['U7'].value and m['U7'].data_type != 'f'
    assert m['V7'].value == 'Пользовательский столбец' and m.auto_filter.ref.startswith('A5:W')
    assert m['W5'].value == 'Замечания устранены'
    appended = next(r for r in range(7, m.max_row + 1) if m.cell(r, 3).value == 'Новый документ')
    assert m.cell(appended, 19).value == 1 and m.cell(appended, 21).value == 'Новый текст'
    assert m.cell(appended, 13).number_format == '@'
    assert m['J7'].number_format.lower() == 'dd.mm.yyyy'
    h = next(c.column for c in ref[1] if c.value == 'ReviewMerge.FirstDates.v3')
    from openpyxl.utils import get_column_letter
    normalized = f'{get_column_letter(h+31)}7:{get_column_letter(h+36)}7'
    assert normalized in ref.cell(7, h + 5).value and '"?*"' not in ref.cell(7, h + 5).value
    assert f"'{MAIN}'!T7" in ref.cell(7, h + 23).value
    assert f"'{MAIN}'!U7" in ref.cell(7, h + 24).value
    assert all(f"'{MAIN}'!{chr(78 + n)}7" in ref.cell(7, h + 31 + n).value for n in range(6))
    assert hashlib.sha256(old.read_bytes()).hexdigest() == digest
    before = m['M7'].value, m['T7'].value, m['U7'].value
    run(target, old)
    m = load_workbook(target)[MAIN]
    assert before == (m['M7'].value, m['T7'].value, m['U7'].value)


def test_number_is_not_a_remark():
    source = make(TEMP / 'number-only.xlsx', True, '1')
    w = load_workbook(source); m = w[MAIN]
    for row in range(7, m.max_row + 1):
        for col in range(14, 22):
            m.cell(row, col).value = None
    m['M8'] = '01.02'; m['M9'] = '0001'; m['M10'] = '=A1'; m['M11'] = 'А/7-б'
    m['M10'].data_type = 's'
    w.save(source)
    target = TEMP / 'number-only-result.xlsx'
    assert run(target, source)['WithIssues'] == 0
    m = load_workbook(target)[MAIN]
    for row, value in [(7, '1'), (8, '01.02'), (9, '0001'), (10, '=A1'), (11, 'А/7-б')]:
        assert m.cell(row, 13).value == value and m.cell(row, 13).number_format == '@'
        assert m.cell(row, 13).data_type != 'f'


def test_number_conflict_and_legacy_target():
    target = make(TEMP / 'number-conflict.xlsx', True, '0007')
    source = make(TEMP / 'number-conflict-source.xlsx', True, '0008')
    report = run(target, source)
    assert report['Conflicts'] == 1 and load_workbook(target)[MAIN]['M7'].value == '0007'
    old = make(TEMP / 'legacy-master.xlsx')
    before = old.read_bytes()
    run(old, source)
    updated = load_workbook(old)[MAIN]
    assert updated['M5'].value == 'Номер тома' and updated['M7'].value == '0008'
    assert updated['M7'].number_format == '@'
    assert list(TEMP.glob('legacy-master.xlsx.backup-*'))[0].read_bytes() == before


def test_update_existing_review():
    target = make(TEMP / 'update-existing.xlsx', True)
    source = make(TEMP / 'correction.xlsx', True)
    before = ('Анна', datetime(2026, 10, 4), 'ПД', 1, '0007')
    corrected = ('Борис', datetime(2026, 10, 3), 'ИИ', '1а', '19.2')

    def set_review(path, values, mark=None):
        w = load_workbook(path)
        m = w[MAIN]
        for col, value in enumerate(values, 9):
            m.cell(7, col).value = value
        if mark is not None:
            m['N7'] = mark
        w.save(path)

    def review():
        w = load_workbook(target, read_only=True, data_only=True)
        result = next(w[MAIN].iter_rows(min_row=7, max_row=7, min_col=9, max_col=13, values_only=True))
        w.close()
        return result

    set_review(target, before)
    set_review(source, corrected)
    run(target, source)
    assert review() == before
    run(target, source, flags=('--update-existing-reviews', '--current-date-for-new'))
    assert review() == corrected
    set_review(source, (None, None, None, None, None), 1)
    run(target, source, flags=('--update-existing-reviews',))
    assert review() == corrected and load_workbook(target)[MAIN]['N7'].value == 1
    set_review(source, before)
    run(target, source, flags=('--update-existing-reviews', '--recalculate-history'))
    assert review() == corrected


def test_stage_and_numbers_shared_by_documentation_kinds():
    target = make(TEMP / 'stage-report.xlsx', True)
    book = load_workbook(target)
    register = book[MAIN]
    register.delete_rows(7, register.max_row - 6)
    records = [
        ('Том ПД Фрагмент 1', 'ПД', '1.1.1', 'Анна'),
        ('Том ПД Фрагмент 2', 'ПД', '1.1.1', 'Анна'),
        ('Том ПД-ИУЛ', None, None, 'Анна'),
        ('Том ИИ', 'ИИ', '1.1.1', 'Борис'),
    ]
    for row, (name, kind, number, reviewer) in enumerate(records, 7):
        for col, value in {3: name, 4: 'pdf', 8: f'{row:08X}', 9: reviewer,
                           10: datetime(2026, 10, 4), 11: kind, 12: 1, 13: number}.items():
            register.cell(row, col, value)
    book.create_sheet('Свод')['A2'] = 'Этап 1 ВСМ-1'
    book.create_sheet('Хронология')['A2'] = 'ХРОНОЛОГИЯ ПРИЕМКИ ДОКУМЕНТАЦИИ 2 ЭТАПА ВСМ-1'
    book.save(target)

    run(target, target)
    report = load_workbook(target, data_only=True)
    for name in ('СВОД', 'Стат. по типам', 'Стат. по зам.', 'Итоги работы'):
        sheet = report[name]
        assert sheet['A2'].value == ('По состоянию на 17:00 04.10.2026' if name == 'СВОД' else 'Этап 2 ВСМ-1')
        labels = [cell.value for cell in sheet['A'] if str(cell.value).startswith('Этап ')]
        assert set(labels) == ({'Этап 2'} if name == 'СВОД' else {'Этап 2 ВСМ-1', 'Этап 2'}), (name, labels)
    assert report['СВОД']['F8'].value == report['СВОД']['J8'].value == 2
    assert report['Итоги работы']['D6'].value == report['Итоги работы']['F6'].value == 1


def test_brochures_as_volumes():
    def calculate(filename, records, *flags):
        target = make(TEMP / filename, True)
        book = load_workbook(target)
        register = book[MAIN]
        register.delete_rows(7, register.max_row - 6)
        for row, (name, extension, number, checked) in enumerate(records, 7):
            for col, value in {3: name, 4: extension, 8: f'{row:08X}', 9: 'Анна' if checked else None,
                               10: datetime(2026, 10, 4) if checked else None, 11: 'ПД', 12: 47,
                               13: number}.items():
                register.cell(row, col, value)
        book.save(target)
        run(target, target, flags=('--count-all-volumes', *flags))
        summary = load_workbook(target, data_only=True)['СВОД']
        return summary['F8'].value, summary['J8'].value, summary['H8'].value

    simple = [
        ('Том (Брошюра 1 из 2)', 'pdf', '1', True),
        ('Том (Брошюра 2 из 2)', 'pdf', '1', True),
    ]
    assert calculate('grouped-brochures.xlsx', simple) == (1, 1, 1)
    assert calculate('separate-brochures.xlsx', simple, '--brochures-as-volumes') == (2, 2, 1)

    numbered_attachments = [
        ('Том 9.2.2.2.1 (Брошюра 1 из 2)', 'pdf', None, True),
        ('СМ2.2.2.1_ЛСР-01', 'gge', '9.2.2.2.1, бр. 1', True),
        ('Том 9.2.2.2.1 (Брошюра 2 из 2)', 'pdf', None, False),
        ('СМ2.2.2.1_ЛСР-02', 'gge', '9.2.2.2.1 Брошюра2из2', True),
    ]
    assert calculate('numbered-brochures-grouped.xlsx', numbered_attachments) == (1, 0, 0)
    assert calculate('numbered-brochures-separate.xlsx', numbered_attachments, '--brochures-as-volumes') == (2, 1, 0)

    mixed = [
        ('СМ2.9.2 (Брошюра 1 из 3)', 'pdf', None, True),
        ('СМ2.9.2-бр.1-ИУЛ', 'pdf', None, True),
        ('СМ2.9.2_ЛСР-01', 'gge', '9.2.9.2, бр. 1', True),
        ('СМ2.9.2 (Брошюра 2 из 3)', 'pdf', 'Том 9.2.9.2', True),
        ('СМ2.9.2_ЛСР-02', 'gge', '9.2.9.2, бр. 2', True),
        ('СМ2.9.2_бр.2_Фрагмент 2', 'pdf', 'Том 9.2.9.2', False),
        ('СМ2.9.2 (Листок 3 из 3)', 'pdf', 'Том 9.2.9.2', True),
        ('СМ2.9.2-Листок3-ИУЛ', 'pdf', None, True),
    ]
    assert calculate('custom-brochures.xlsx', mixed, '--brochures-as-volumes',
                     '--brochure-suffixes=брошюра; бр.; -листок') == (3, 2, 0)


def test_formatted_summary_is_preserved():
    target = make(TEMP / 'formatted.xlsx', True, '01.02')
    run(target, target, legacy=True)
    w = load_workbook(target); ref = w['Справка по томам']; h = next(c.column for c in ref[1] if c.value == 'ReviewMerge.FirstDates.v3')
    from openpyxl.utils import get_column_letter as letter
    file_last = max(c.row for row in ref for c in row if c.column == h + 11 and c.value)
    volume_last = max(c.row for row in ref for c in row if c.column == h + 12 and c.value)
    start = ref.cell(1, h + 3).value; end = ref.cell(1, h + 4).value
    w.remove(w['Свод']); s = w.create_sheet('Свод')
    s['A1'] = 'Оформленный пользователем свод'; s.merge_cells('A1:V1')
    s['A4'] = 'Этап'; s['B4'] = 'Дата / проверяющий'; s['A6'] = 'Этап 1'; s['B6'] = datetime(2026, 10, 4)
    s['H6'] = f'=COUNTIFS(\'Справка по томам\'!$F${start}:$F${end},">0")'
    s['J6'] = f'=COUNTIFS(\'Справка по томам\'!${letter(h+13)}$7:${letter(h+13)}${volume_last},">0",\'Справка по томам\'!${letter(h+2)}$7:${letter(h+2)}${volume_last},1)'
    s['C8'] = f'=COUNTA(\'Справка по томам\'!${letter(h+11)}$7:${letter(h+11)}${file_last})'
    s['C9'] = f'="\'Справка по томам\'!${letter(h+11)}$7:${letter(h+11)}${file_last}"'
    s['H6'].font = Font(name='Times New Roman', color='FF0000', bold=True)
    s['B6'].fill = PatternFill('solid', fgColor='AABBCC'); s.column_dimensions['B'].width = 38
    s.row_dimensions.group(7, 8, hidden=True); s.print_area = ['A1:V6', 'A8:V9']
    # The look of the cell, not its style number: identical styles are merged on every build.
    look = lambda c: (repr(c.font), repr(c.fill), repr(c.border), c.number_format, repr(c.alignment), repr(c.protection))
    saved_style = look(s['H6']); saved_merges = list(map(str, s.merged_cells.ranges)); saved_print = str(s.print_area)
    literal = s['C9'].value; w.save(target)
    source = make(TEMP / 'formatted-source.xlsx', False)
    w = load_workbook(source); m = w[MAIN]
    m['C30'] = 'Новый том'; m['D30'] = 'pdf'; m['H30'] = 'AABBCCDD'
    m['I30'] = 'Анна'; m['J30'] = datetime(2026, 10, 3); m['L30'] = 2
    w.save(source); run(target, source, legacy=True)
    w = load_workbook(target); s = w['СВОД']; ref = w['Справка по томам']
    assert s['A1'].value == 'Оформленный пользователем свод'
    assert look(s['H6']) == saved_style and list(map(str, s.merged_cells.ranges)) == saved_merges
    assert str(s.print_area).upper() == saved_print.upper() and s.column_dimensions['B'].width == 38
    assert s.row_dimensions[7].hidden and s['B6'].fill.fgColor.rgb == '00AABBCC'
    assert s['C9'].value == literal, 'References inside quoted text must not change'
    h = next(c.column for c in ref[1] if c.value == 'ReviewMerge.FirstDates.v3')
    assert f'${letter(h+11)}${file_last + 1}' in s['C8'].value, s['C8'].value
    assert sum(bool(view.tabSelected) for sh in w for view in sh.views.sheetView) == 1


if __name__ == '__main__':
    test_mixed_columns_and_text()
    test_number_is_not_a_remark()
    test_number_conflict_and_legacy_target()
    test_update_existing_review()
    test_stage_and_numbers_shared_by_documentation_kinds()
    test_brochures_as_volumes()
    test_formatted_summary_is_preserved()
    print('Volume column tests passed: mixed schemas, text identifiers, brochure grouping, marks, notes, conflicts, repeat merge and formatted summary')

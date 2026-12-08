#!/usr/bin/env python3
"""Regression test: a merge must leave the off-limits tabs and the tab order
completely untouched.

Builds a throwaway copy of the master workbook with stand-in "Price Extremes"
tabs after Summary (formulas, merged cells, fills, a cell note, conditional
formatting, data validation), runs a real --apply merge over it in a temp
directory, and asserts nothing in those tabs or the sheet order moved.

Usage:  python3 test_protected_tabs.py
Exit 0 = pass.  Needs openpyxl and numbers-parser, like the other scripts.
"""
import glob, os, shutil, subprocess, sys, tempfile
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
WB = 'Eastern Suburbs - Sold Properties 2026.xlsx'
TABS = ['Price Extremes', 'Price Extremes (values)']


def add_stand_in_tabs(path):
    wb = openpyxl.load_workbook(path)
    for title in TABS:
        if title in wb.sheetnames:          # real ones present: test them as-is
            continue
        ws = wb.create_sheet(title)
        ws['A1'] = 'PRICE EXTREMES & VALUE CHANGE'
        ws['A1'].font = Font(name='Arial', size=20, bold=True)
        ws.merge_cells('A1:E1')
        ws['A4'] = 'REPORTING PERIODS'
        ws['A4'].fill = PatternFill('solid', start_color='FF93C47D')
        for r in range(6, 10):
            ws.cell(r, 1, '1 Jan - 30 Nov 2026')
            c = ws.cell(r, 2, '01 Jan 2026')
            c.font = Font(color='FF1155CC'); c.fill = PatternFill('solid', start_color='FFFFF2CC')
            ws.cell(r, 5, 6850000).number_format = '"$"#,##0'
            ws.cell(r, 8, f'=E{r}-G{r}')
        ws['C14'] = '18 Rae Street'
        ws['D19'].comment = Comment('hand-entered note', 'JK')
        ws.conditional_formatting.add('I14:I20', CellIsRule(
            operator='greaterThan', formula=['1'], font=Font(color='FF006100')))
        dv = DataValidation(type='list', formula1='"Highest,Lowest"', allow_blank=True)
        ws.add_data_validation(dv); dv.add('B14:B20')
        ws.freeze_panes = 'A14'
    wb.save(path)
    return wb.sheetnames


def fingerprint(path):
    wb = openpyxl.load_workbook(path)
    out = {'order': list(wb.sheetnames), 'tabs': {}}
    for t in TABS:
        if t not in wb.sheetnames:
            continue
        ws = wb[t]
        out['tabs'][t] = {
            'cells': {c.coordinate: c.value for row in ws.iter_rows() for c in row
                      if c.value is not None},
            'merges': sorted(str(r) for r in ws.merged_cells.ranges),
            'notes': sorted(c.coordinate for row in ws.iter_rows() for c in row if c.comment),
            'condfmt': len(list(ws.conditional_formatting)),
            'dv': len(ws.data_validations.dataValidation),
            'freeze': ws.freeze_panes,
        }
    wb.close()
    return out


def main():
    exports = sorted(glob.glob(os.path.join(HERE, 'processed-recentSaleExport_*')))
    if not exports:
        print('SKIP: no processed export to replay'); return 0
    export = exports[-1]

    tmp = tempfile.mkdtemp(prefix='protected-tabs-')
    try:
        for f in ('update_workbook.py', 'build_summary.py'):
            shutil.copy(os.path.join(HERE, f), tmp)
        wb_copy = os.path.join(tmp, WB)
        shutil.copy(os.path.join(HERE, WB), wb_copy)
        shutil.copy(export, os.path.join(tmp, os.path.basename(export)))

        add_stand_in_tabs(wb_copy)
        before = fingerprint(wb_copy)
        if not before['tabs']:
            print('FAIL: no protected tabs in the test workbook'); return 1

        r = subprocess.run([sys.executable, 'update_workbook.py',
                            os.path.basename(export), '--apply',
                            '--report', 'report.json'],
                           cwd=tmp, capture_output=True, text=True)
        if r.returncode != 0:
            print('FAIL: merge exited %d\n%s\n%s' % (r.returncode, r.stdout, r.stderr))
            return 1

        after = fingerprint(wb_copy)
        bad = []
        if before['order'] != after['order']:
            bad.append('tab order changed:\n  before %s\n  after  %s'
                       % (before['order'], after['order']))
        for t, b in before['tabs'].items():
            a = after['tabs'].get(t)
            if a is None:
                bad.append('%s disappeared' % t); continue
            for k in ('merges', 'notes', 'condfmt', 'dv', 'freeze'):
                if a[k] != b[k]:
                    bad.append('%s: %s changed %r -> %r' % (t, k, b[k], a[k]))
            for coord in sorted(set(b['cells']) | set(a['cells'])):
                if b['cells'].get(coord) != a['cells'].get(coord):
                    bad.append('%s!%s changed %r -> %r'
                               % (t, coord, b['cells'].get(coord), a['cells'].get(coord)))

        wb = openpyxl.load_workbook(wb_copy)
        if 'Summary' in wb.sheetnames:
            leak = [c.coordinate for row in wb['Summary'].iter_rows() for c in row
                    if c.value and 'price extreme' in str(c.value).lower()]
            if leak:
                bad.append('Summary counted the protected tabs as suburbs at %s' % leak)
        wb.close()

        if bad:
            print('FAIL'); [print('  -', x) for x in bad]; return 1
        print('PASS: %s left untouched, tab order preserved, Summary clean'
              % ', '.join(sorted(before['tabs'])))
        print('      (replayed %s)' % os.path.basename(export))
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == '__main__':
    sys.exit(main())

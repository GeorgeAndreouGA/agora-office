"""
Fixtures for tests/features_e2e.py (Office feature parity checks), built with openpyxl.

  python3 tests/make_feature_fixtures.py
"""
import os
from openpyxl import Workbook
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn, Filters

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
os.makedirs(FIX, exist_ok=True)


def filters_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Cities'
    rows = [
        ('City', 'Qty', 'Region'),
        ('Athens', 12, 'Attica'),
        ('Sparta', 3, 'Laconia'),
        ('Thebes', 7, 'Boeotia'),
        ('Corinth', 9, 'Corinthia'),
        ('Argos', 1, 'Argolis'),
        ('Delphi', 15, 'Phocis'),
    ]
    for r in rows:
        ws.append(r)
    # Value filter on City (Athens, Sparta, Delphi) AND custom filter Qty > 2.
    ws.auto_filter.ref = 'A1:C7'
    ws.auto_filter.filterColumn.append(FilterColumn(colId=0, filters=Filters(filter=['Athens', 'Sparta', 'Delphi'])))
    ws.auto_filter.filterColumn.append(FilterColumn(colId=1, customFilters=CustomFilters(customFilter=[CustomFilter(operator='greaterThan', val='2')])))
    # As Excel saves it: the rows the filter hides are hidden.
    for r in (4, 5, 6):  # Thebes, Corinth, Argos
        ws.row_dimensions[r].hidden = True
    # A row hidden by hand, outside the filter range: must stay hidden.
    ws['A10'] = 'hidden by hand'
    ws.row_dimensions[10].hidden = True

    # A sheet to sort, with no filter.
    s = wb.create_sheet('Sort')
    s.append(('Name', 'Score'))
    for name, score in [('Kappa', 30), ('Alpha', 10), ('Omega', 20), ('Beta', 40)]:
        s.append((name, score))

    # A filter whose criteria column lies outside its own range (malformed by hand edits): ignored, file still opens.
    e = wb.create_sheet('Odd')
    e.append(('x', 'y'))
    e.append((1, 2))
    e.auto_filter.ref = 'A1:B2'
    e.auto_filter.filterColumn.append(FilterColumn(colId=7, filters=Filters(filter=['nope'])))
    wb.save(os.path.join(FIX, 'features_filter.xlsx'))


if __name__ == '__main__':
    filters_workbook()
    print('feature fixtures written to', FIX)

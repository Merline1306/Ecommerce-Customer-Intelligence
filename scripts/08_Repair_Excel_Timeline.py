"""Reset the timeline in the existing interactive workbook using desktop Excel.
Requires Windows and pywin32. Saves a separate copy; original stays unchanged.
"""
from pathlib import Path
import sys
import pythoncom
import win32com.client as win32

PIVOT_SHEETS = ('Pivot Analysis', 'Pivot Country', 'Pivot Device', 'Pivot Spending')


def repair(source):
    if not source.is_file():
        raise FileNotFoundError(source)
    output = source.with_name(source.stem + '_Repaired.xlsx')
    if output.exists():
        raise FileExistsError(f'Rename or remove existing output: {output}')
    excel = win32.DispatchEx('Excel.Application')
    wb = None
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        wb = excel.Workbooks.Open(str(source), 0, True)
        timeline = wb.SlicerCaches('scEcomTimeline')
        print('Clearing incorrect timeline date filter ...', flush=True)
        timeline.ClearDateFilter()
        # Reset the four connected transaction slicers to the full period.
        for field in ('country', 'device_type', 'year_month', 'spending_segment'):
            wb.SlicerCaches('scEcom_' + field).ClearAllFilters()
        # Refresh and verify the four existing pivots. Do not clear their
        # row-field filters: the country Top 10 filter should remain intact.
        for name in PIVOT_SHEETS:
            pt = wb.Worksheets(name).PivotTables(1)
            pt.RefreshTable()
            body = pt.DataBodyRange
            if body is None or body.Rows.Count < 1:
                raise RuntimeError(f'{name} still has no data rows.')
            print(f'{name}: {body.Rows.Count} data rows', flush=True)
        if not timeline.FilterCleared:
            raise RuntimeError('Timeline filter is still active; output not saved.')
        wb.Worksheets('Interactive Dashboard').Activate()
        excel.Calculate()
        wb.SaveAs(str(output), 51)
        print(f'\nSaved repaired workbook: {output}', flush=True)
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        finally:
            excel.Quit()


if __name__ == '__main__':
    source = (Path(sys.argv[1]) if len(sys.argv) > 1 else
              Path(__file__).resolve().parent / 'Ecommerce_Customer_Intelligence_Interactive.xlsx')
    pythoncom.CoInitialize()
    try:
        repair(source.expanduser().resolve())
    finally:
        pythoncom.CoUninitialize()

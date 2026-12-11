"""Add native Excel PivotTables, PivotCharts, slicers and a timeline.
Run on Windows with desktop Excel 2016 or newer and pywin32 installed.
Usage: python 07_Excel_Interactive_Dashboard.py [input.xlsx]
The original workbook is never overwritten. No macros are required.
"""
from pathlib import Path
import sys
import pythoncom
import win32com.client as win32

MISSING = pythoncom.Missing
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_PAGE_FIELD = 3
XL_SUM = -4157
XL_COUNT = -4112
XL_AVERAGE = -4106
XL_LINE = 4
XL_COLUMN = 51
XL_BAR = 57
XL_DOUGHNUT = -4120
XL_DESCENDING = 2
XL_AUTOMATIC = -4105
XL_TOP = -4160
XL_TOP_COUNT = 1
XL_TIMELINE = 2
XL_LOCATION_AS_OBJECT = 2
XL_XLSX = 51


def rgb(r, g, b):
    return r + 256*g + 65536*b


def add_sheet(wb, name):
    ws = wb.Worksheets.Add(MISSING, wb.Worksheets(wb.Worksheets.Count))
    ws.Name = name
    return ws


def band(ws, address, title):
    r = ws.Range(address)
    r.Merge()
    r.Value = title
    r.Interior.Color = rgb(16, 42, 67)
    r.Font.Color = rgb(255, 255, 255)
    r.Font.Bold = True
    r.Font.Size = 14
    r.RowHeight = 24


def build(source):
    output = source.with_name(source.stem + '_Interactive.xlsx')
    if not source.is_file():
        raise FileNotFoundError(f'Cannot find input: {source}')
    if output.exists():
        raise FileExistsError(f'Output already exists: {output}. Rename or remove it before rerunning.')
    excel = win32.DispatchEx('Excel.Application')
    wb = None
    warnings = []
    native_charts = 0
    slicer_count = 0
    timeline_created = False
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        # Open read-only to ensure the input remains untouched.
        wb = excel.Workbooks.Open(str(source), 0, True)
        sources = {'Transactions':'tbl_Transactions', 'Products':'tbl_Products',
                   'Customers':'tbl_Customers', 'Sessions':'tbl_Sessions'}
        for sheet, table in sources.items():
            lo = wb.Worksheets(sheet).ListObjects(table)
            if lo.DataBodyRange is None:
                raise ValueError(f'{table} contains no data.')
        # Each source shares exactly one cache, allowing cross-pivot slicers.
        caches = {sheet: wb.PivotCaches().Create(XL_DATABASE, table, 5)
                  for sheet, table in sources.items()}
        dash = add_sheet(wb, 'Interactive Dashboard')
        dash.Range('A:V').ColumnWidth = 10
        band(dash, 'A1:V2', 'E-COMMERCE | INTERACTIVE CUSTOMER INTELLIGENCE')
        dash.Range('A3').Value = 'Nov 2020 - Jan 2021 | Historical GA4 data | USD'
        dash.Range('A4').Value = 'Transaction slicers and timeline control the four sales charts only.'
        dash.Range('A5').Value = 'Product, customer and session charts use separate data sources.'
        # sheet, pivot sheet, row field, value field, caption, aggregation,
        # title, chart type, validity filter, top-N, format
        specs = [
            ('Transactions','Pivot Analysis','year_month','recognized_revenue','Revenue (USD)',XL_SUM,'Monthly revenue',XL_LINE,None,None,'$#,##0.00'),
            ('Transactions','Pivot Country','country','recognized_revenue','Revenue (USD)',XL_SUM,'Top 10 countries by revenue',XL_BAR,None,10,'$#,##0.00'),
            ('Transactions','Pivot Device','device_type','recognized_revenue','Revenue (USD)',XL_SUM,'Revenue by device',XL_COLUMN,None,None,'$#,##0.00'),
            ('Transactions','Pivot Spending','spending_segment','recognized_revenue','Average order value',XL_AVERAGE,'Average spending by segment',XL_COLUMN,None,None,'$#,##0.00'),
            ('Products','Pivot Categories','category','product_revenue','Item revenue (USD)',XL_SUM,'Top 10 categories by revenue',XL_BAR,'valid_product_revenue',10,'$#,##0.00'),
            ('Products','Pivot Popularity','product_name','quantity','Units sold',XL_SUM,'Top 10 products by units',XL_BAR,'valid_quantity',10,'#,##0'),
            ('Customers','Pivot RFM','customer_segment','customer_id','Customers',XL_COUNT,'RFM customer segments',XL_DOUGHNUT,None,None,'#,##0'),
            ('Customers','Pivot Clusters','cluster_label','monetary','Observed revenue (USD)',XL_SUM,'Revenue by cluster',XL_COLUMN,None,None,'$#,##0.00'),
            ('Sessions','Pivot Conversion','device_type','converted','Conversion rate',XL_AVERAGE,'Conversion by device',XL_BAR,None,None,'0.00%'),
        ]
        pivots = []
        for i, (sheet, p_name, row, value, caption, agg, title, ctype, valid, top_n, fmt) in enumerate(specs):
            print(f'Creating {title} ...', flush=True)
            ws = add_sheet(wb, p_name)
            ws.Range('A1').Value = title
            ws.Range('A1').Font.Bold = True
            pt = caches[sheet].CreatePivotTable(ws.Range('A5'), f'ptEcom{i+1}')
            pf = pt.PivotFields(row)
            pf.Orientation = XL_ROW_FIELD
            pf.Position = 1
            df = pt.AddDataField(pt.PivotFields(value), caption, agg)
            df.NumberFormat = fmt
            if valid:
                vf = pt.PivotFields(valid)
                vf.Orientation = XL_PAGE_FIELD
                # The workbook may store flags as Excel booleans or text.
                items = vf.PivotItems()
                truth = next((str(items(j).Name) for j in range(1, items.Count+1)
                              if str(items(j).Name).strip().lower() in ('true','1')), None)
                if truth is None:
                    raise ValueError(f'No TRUE records found in {valid}; cannot create a valid {title} pivot.')
                vf.CurrentPage = truth
            pt.RowGrand = False
            pt.ColumnGrand = False
            if top_n:
                pf.AutoSort(XL_DESCENDING, df.Name)
                if pf.PivotItems().Count > top_n:
                    # xlTop is -4160, not xlTopCount (1).
                    try:
                        pf.AutoShow(XL_AUTOMATIC, XL_TOP, top_n, df.Name)
                    except Exception as auto_error:
                        try:
                            # PivotFilters.Add: Type, DataField, Value1.
                            pf.PivotFilters.Add(XL_TOP_COUNT, df, top_n)
                        except Exception as filter_error:
                            warnings.append(
                                f'{title}: Top {top_n} filter failed; '
                                f'showing all sorted items. AutoShow: {auto_error}; '
                                f'PivotFilters.Add: {filter_error}'
                            )
                            title = title.replace(f'Top {top_n} ', '') + ' (all items)'
                            ws.Range('A1').Value = title
                            print(f'Warning: {title}', flush=True)
            ws.Columns('A:B').AutoFit()
            pivots.append(pt)
            # Select a cell inside the pivot before creating the chart. Verify
            # the chart's PivotLayout actually refers to the intended pivot.
            ws.Activate()
            pt.TableRange1.Cells(1,1).Select()
            chart = None
            try:
                chart = wb.Charts.Add()
                chart.ChartType = ctype
                if chart.PivotLayout.PivotTable.Name != pt.Name:
                    raise RuntimeError('Chart did not attach to the intended PivotTable')
                chart = chart.Location(XL_LOCATION_AS_OBJECT, dash.Name)
                if chart.PivotLayout.PivotTable.Name != pt.Name:
                    raise RuntimeError('Chart lost its PivotTable connection')
                native_charts += 1
            except Exception as error:
                if chart is not None:
                    try:
                        chart.Delete()
                    except Exception:
                        pass
                # Try Excel's range-based chart creation as an alternative.
                obj = ws.ChartObjects().Add(10, 10, 420, 235)
                chart = obj.Chart
                chart.SetSourceData(pt.TableRange1)
                chart.ChartType = ctype
                chart = chart.Location(XL_LOCATION_AS_OBJECT, dash.Name)
                try:
                    if chart.PivotLayout.PivotTable.Name != pt.Name:
                        raise RuntimeError('Wrong PivotTable')
                    native_charts += 1
                except Exception:
                    warnings.append(f'{title}: regular chart linked to pivot range, not a verified native PivotChart. Range expansion may require refresh or adjustment. First attempt: {error}')
            chart.HasTitle = True
            chart.ChartTitle.Text = title
            chart.HasLegend = (ctype == XL_DOUGHNUT)
            obj = chart.Parent
            obj.Left = 10 + (i % 2)*455
            obj.Top = 370 + (i//2)*255
            obj.Width = 440
            obj.Height = 240
            try:
                chart.ShowAllFieldButtons = False
            except Exception:
                pass
        # Create slicers using the same transaction PivotCache.
        dash.Activate()
        for i, (field, title) in enumerate([
            ('country','Country'), ('device_type','Device'),
            ('year_month','Month'), ('spending_segment','Spending segment')
        ]):
            try:
                sc = wb.SlicerCaches.Add(pivots[0], field, 'scEcom_'+field)
                for pt in pivots[1:4]:
                    sc.PivotTables.AddPivotTable(pt)
                sc.Slicers.Add(dash, MISSING, 'slEcom_'+field, title,
                               100, 10+i*225, 210, 150)
                slicer_count += 1
            except Exception as error:
                warnings.append(f'Slicer {field}: {error}')
        # Excel 2013+ supports native timeline caches. The date column must
        # contain genuine Excel dates, not strings.
        try:
            sc = wb.SlicerCaches.Add2(pivots[0], 'purchase_date', 'scEcomTimeline', XL_TIMELINE)
            for pt in pivots[1:4]:
                sc.PivotTables.AddPivotTable(pt)
            sc.Slicers.Add(dash, MISSING, 'slEcomTimeline', 'Purchase date', 260, 10, 885, 95)
            timeline_created = True
        except Exception as error:
            warnings.append(f'Date timeline not created (check Excel version and purchase_date data type): {error}')
        dash.Activate()
        excel.ActiveWindow.DisplayGridlines = False
        excel.ActiveWindow.Zoom = 75
        dash.Range('A1').Select()
        wb.SaveAs(str(output), XL_XLSX)
        print(f'\nSaved: {output}')
        print(f'PivotTables: {len(pivots)}; verified native PivotCharts: {native_charts}/{len(specs)}')
        print(f'Slicers: {slicer_count}/4; timeline: {timeline_created}')
        if warnings:
            print('\nWarnings (review before claiming all features are complete):')
            for warning in warnings:
                print(' -', warning)
        else:
            print('All requested interactive features created without reported errors.')
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        finally:
            excel.Quit()


if __name__ == '__main__':
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent / 'Ecommerce_Customer_Intelligence.xlsx'
    pythoncom.CoInitialize()
    try:
        build(path.expanduser().resolve())
    finally:
        pythoncom.CoUninitialize()

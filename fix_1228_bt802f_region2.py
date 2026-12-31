# -*- coding: utf-8 -*-
"""把汇总 Sheet1 里 粤BT802F 的区域列全部改为「华南」(用户 12-28 确认)。
同时刷新 Sheet3 的区域统计透视表。
"""
import win32com.client as wc

SUMMARY = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
app = wc.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False
wb = app.Workbooks.Open(SUMMARY, 0, False)
if wb.ReadOnly:
    raise SystemExit('汇总表被占用(只读)')
try:
    ws = wb.Worksheets('Sheet1')
    ur = ws.UsedRange
    last = ur.Row + ur.Rows.Count - 1
    data = ws.Range(ws.Cells(2, 1), ws.Cells(last, 4)).Value2
    n = 0
    for idx, row in enumerate(data, start=2):
        if len(row) > 2 and str(row[2]).strip() == '粤BT802F':
            cur = row[1]
            if cur != '华南':
                ws.Cells(idx, 2).Value = '华南'
                n += 1
    print('changed rows', n, 'last row', last)
    # 刷新 Sheet3 的透视表
    try:
        ws3 = wb.Worksheets('Sheet3')
        for i in range(1, ws3.PivotTables().Count + 1):
            ws3.PivotTables(i).RefreshTable()
        print('pivots refreshed on Sheet3:', ws3.PivotTables().Count)
    except Exception as e:
        print('pivot refresh skipped:', e)
    app.Calculate()
    wb.Save()
finally:
    wb.Close(True)
    try:
        app.Quit()
    except Exception:
        pass

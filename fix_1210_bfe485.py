# -*- coding: utf-8 -*-
"""修正 BFE485 12-09 结算：模板已改好，这里回填考核表 + 汇总表。"""
import win32com.client as w
import time

TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B11-9.6米-粤BFE485.xlsx'
KH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
SUM = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'

app = w.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False

# 1) 读模板 248 行 A..V
wb = app.Workbooks.Open(TPL, ReadOnly=True)
ws = wb.Worksheets('计算模板')
vals = [ws.Cells(248, c).Value2 for c in range(1, 23)]
wb.Close(False)
print('模板248:', vals)

# 2) 写考核表 3895（保留第 23 列日期）
wb2 = app.Workbooks.Open(KH, ReadOnly=False)
try:
    k = wb2.Worksheets('每日油耗数据')
    print('改前3895:', [k.Cells(3895, c).Value2 for c in (9, 10, 16, 18)])
    for i, v in enumerate(vals, start=1):
        if i == 23:
            continue
        k.Cells(3895, i).Value2 = v
    wb2.Application.CalculateFullRebuild()
    time.sleep(0.3)
    print('改后3895:', [k.Cells(3895, c).Value2 for c in range(1, 24)])
    wb2.Save()
finally:
    wb2.Close(False)

# 3) 写汇总 1007
mile = 1353.0
oil = 23.632668144863267
std = 22.0
price = 2456.81 / 319.75
rate = 2 - oil / std
over = (oil - std) / 100 * mile
wb3 = app.Workbooks.Open(SUM, ReadOnly=False)
try:
    s = wb3.Worksheets('Sheet1')
    print('改前1007:', [s.Cells(1007, c).Value2 for c in range(1, 21)])
    s.Cells(1007, 8).Value2 = 2456.81
    s.Cells(1007, 9).Value2 = 319.75
    s.Cells(1007, 10).Value2 = mile
    s.Cells(1007, 11).Value2 = oil
    s.Cells(1007, 12).Value2 = '不达标'
    s.Cells(1007, 15).Value2 = rate
    s.Cells(1007, 16).Value2 = round(price, 2)
    s.Cells(1007, 17).Value2 = round(over, 2)
    s.Cells(1007, 18).Value2 = round(over * price, 2)
    wb3.Application.CalculateFullRebuild()
    time.sleep(0.3)
    print('改后1007:', [s.Cells(1007, c).Value2 for c in range(1, 21)])
    wb3.Save()
finally:
    wb3.Close(False)

app.Quit()
print('完成')

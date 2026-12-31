# -*- coding: utf-8 -*-
"""BFM072 12-11 结算修正：模板已改好，回填考核表 + 汇总。"""
import win32com.client as w
import time

TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\A1-挂车-粤BFM072.xlsx'
KH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
SUM = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
SID = '261211010896'

app = w.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False

# 1) 读模板行 189 的 A..V
wb = app.Workbooks.Open(TPL, ReadOnly=True)
c = wb.Worksheets('计算模板')
vals = [c.Cells(189, i).Value2 for i in range(1, 23)]
wb.Close(False)
print('模板189:', vals)

# 2) 找考核表里同编号的行并覆盖 1..22 列
wb2 = app.Workbooks.Open(KH, ReadOnly=False)
try:
    k = wb2.Worksheets('每日油耗数据')
    last = k.Cells(k.Rows.Count, 1).End(-4162).Row
    target = None
    for r in range(last, max(1, last - 60), -1):
        v = k.Cells(r, 1).Value2
        if v is not None and str(v).strip().startswith(SID):
            target = r
            break
    print('考核表目标行:', target)
    if target:
        print('改前:', [k.Cells(target, i).Value2 for i in (9, 10, 16, 18)])
        for i, v in enumerate(vals, start=1):
            if i == 23:
                continue
            k.Cells(target, i).Value2 = v
        wb2.Application.CalculateFullRebuild()
        time.sleep(0.3)
        print('改后:', [k.Cells(target, i).Value2 for i in range(1, 24)])
    wb2.Save()
finally:
    wb2.Close(False)

# 3) 回填汇总 1015
mile = 8201.0
oil = 31.1256
std = 28.0
amt = 19714.1
lit = 2552.61
price = amt / lit
rate = 2 - oil / std
over = (oil - std) / 100 * mile
wb3 = app.Workbooks.Open(SUM, ReadOnly=False)
try:
    s = wb3.Worksheets('Sheet1')
    print('改前1015:', [s.Cells(1015, i).Value2 for i in range(1, 21)])
    s.Cells(1015, 9).Value2 = lit
    s.Cells(1015, 10).Value2 = mile
    s.Cells(1015, 11).Value2 = oil
    s.Cells(1015, 12).Value2 = '不达标'
    s.Cells(1015, 15).Value2 = rate
    s.Cells(1015, 16).Value2 = round(price, 2)
    s.Cells(1015, 17).Value2 = round(over, 2)
    s.Cells(1015, 18).Value2 = round(over * price, 2)
    wb3.Application.CalculateFullRebuild()
    time.sleep(0.3)
    print('改后1015:', [s.Cells(1015, i).Value2 for i in range(1, 21)])
    wb3.Save()
finally:
    wb3.Close(False)

app.Quit()
print('完成')

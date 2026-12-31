# -*- coding: utf-8 -*-
"""补齐 2026-12-28 宏补写那一行 粤BT802F 的区域列(汇总 Sheet1 B1096)。
区域取「华东」——与 region_map.py 及该车历史汇总行一致(注:该车行实际在华南油耗表里,属既有口径分歧)
"""
import win32com.client as wc

SUMMARY = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
app = wc.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False
wb = app.Workbooks.Open(SUMMARY, 0, False)
if wb.ReadOnly:
    raise SystemExit('汇总表被占用(只读)')
ws = wb.Worksheets('Sheet1')
ur = ws.UsedRange
last = ur.Row + ur.Rows.Count - 1
print('last row', last, ws.Cells(last, 3).Value2, ws.Cells(last, 14).Value2, '| B=', repr(ws.Cells(last, 2).Value2))
if str(ws.Cells(last, 3).Value2).strip() == '粤BT802F' and ws.Cells(last, 2).Value2 in (None, ''):
    ws.Cells(last, 2).Value = '华东'
    wb.Save()
    print('已补 B 列 = 华东')
else:
    print('无需处理')
wb.Close(True)
try:
    app.Quit()
except Exception:
    pass

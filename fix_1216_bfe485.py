# -*- coding: utf-8 -*-
"""修正 粤BFE485 12-16 结算：源记录 GPS里程 为空（12-09 起点 316808.3 -> 止 0）
   P = -316808.3 / R = -0.116。改用仪表里程 309923 -> 311447 = 1524 km。
   1) 计算模板 P250 = 1524（Q250 已是 1524）
   2) 回填考核表 每日油耗数据 3933 行（保留第 23 列日期）
"""
import os
import shutil
import time

import win32com.client as w

TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B11-9.6米-粤BFE485.xlsx'
KH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
BAK = r'E:\WorkSpace\workbuddy\2026-09-18-16-38-15\backup_fix_1216_bfe485'

os.makedirs(BAK, exist_ok=True)
for src in (TPL, KH):
    shutil.copy2(src, os.path.join(BAK, os.path.basename(src)))
print('备份 ->', BAK, os.listdir(BAK))

app = w.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False

vals = None
wb = app.Workbooks.Open(TPL, ReadOnly=False)
try:
    c = wb.Worksheets('计算模板')
    print('改前 P250/Q250:', c.Range('P250').Value2, c.Range('Q250').Value2)
    c.Range('P250').Value2 = 1524.0
    c.Range('Q250').Value2 = 1524.0
    wb.Application.CalculateFullRebuild()
    time.sleep(0.5)
    vals = [c.Cells(250, col).Value2 for col in range(1, 23)]
    print('行250:', vals)
    print('R250 =', c.Cells(250, 18).Value2)
    wb.Save()
    print('模板已保存')
finally:
    wb.Close(False)

wb2 = app.Workbooks.Open(KH, ReadOnly=False)
try:
    k = wb2.Worksheets('每日油耗数据')
    print('改前3933:', [k.Cells(3933, cc).Value2 for cc in (4, 9, 10, 16, 17, 18)])
    for i, v in enumerate(vals, start=1):
        if i == 23:
            continue
        k.Cells(3933, i).Value2 = v
    wb2.Application.CalculateFullRebuild()
    time.sleep(0.3)
    print('改后3933:', [k.Cells(3933, cc).Value2 for cc in (4, 9, 10, 16, 17, 18)], '日期', k.Cells(3933, 23).Value2)
    wb2.Save()
    print('考核表已保存')
finally:
    wb2.Close(False)

app.Quit()
print('完成')

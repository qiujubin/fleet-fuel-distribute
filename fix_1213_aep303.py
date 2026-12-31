# -*- coding: utf-8 -*-
"""修正 京AEP303 12-13 结算：金额/油量两列被互换，且 GPS 终点为空。
   1) 加油数据 261213012413: 金额 526.24->4046.78, 油量 4046.78->526.24
   2) 计算模板 302 行 GPS 终点缺失 -> P/Q 用仪表里程 8565
   3) 回填考核表 每日油耗数据 3920 行（保留第 23 列日期）
"""
import os
import shutil
import time

import win32com.client as w

TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B7-9.6米-京AEP303.xlsx'
KH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
BAK = r'E:\WorkSpace\workbuddy\2026-09-18-16-38-15\backup_fix_1213_aep303'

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
    gs = wb.Worksheets('加油数据')
    last = gs.Cells(gs.Rows.Count, 1).End(-4162).Row
    for r in range(2, last + 1):
        v = gs.Cells(r, 1).Value2
        if v is not None and str(v).strip().startswith('261213012413'):
            print('row', r, '金额', gs.Cells(r, 6).Value2, '油量', gs.Cells(r, 7).Value2,
                  '单价', gs.Cells(r, 8).Value2)
            gs.Cells(r, 6).Value2 = 4046.78
            gs.Cells(r, 7).Value2 = 526.24
            print('改为 金额 4046.78 / 油量 526.24')
            break
    c = wb.Worksheets('计算模板')
    c.Range('P302').Value2 = 8565.0
    c.Range('Q302').Value2 = 8565.0
    wb.Application.CalculateFullRebuild()
    time.sleep(0.5)
    vals = [c.Cells(302, col).Value2 for col in range(1, 23)]
    print('行302:', vals)
    print('R302 =', c.Cells(302, 18).Value2)
    wb.Save()
    print('模板已保存')
finally:
    wb.Close(False)

wb2 = app.Workbooks.Open(KH, ReadOnly=False)
try:
    k = wb2.Worksheets('每日油耗数据')
    print('改前3920:', [k.Cells(3920, cc).Value2 for cc in (4, 9, 10, 16, 17, 18)])
    for i, v in enumerate(vals, start=1):
        if i == 23:
            continue
        k.Cells(3920, i).Value2 = v
    wb2.Application.CalculateFullRebuild()
    time.sleep(0.3)
    print('改后3920:', [k.Cells(3920, cc).Value2 for cc in range(1, 24)])
    wb2.Save()
    print('考核表已保存')
finally:
    wb2.Close(False)

app.Quit()
print('完成')

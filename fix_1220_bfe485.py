# -*- coding: utf-8 -*-
"""修正 粤BFE485 12-20 06:35 油量录成 266.25（应为 332.03）：模板加油数据 + 考核表同步"""
import os, shutil, time
import win32com.client as w

TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B11-9.6米-粤BFE485.xlsx'
KH  = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
DST = r'E:\WorkSpace\workbuddy\2026-09-18-16-38-15\backup_fix_1220_bfe485'
SID = '261220021072'
NEW_VOL = 332.03

os.makedirs(DST, exist_ok=True)
for s in (TPL, KH):
    shutil.copy2(s, os.path.join(DST, os.path.basename(s)))
print('备份 ->', DST)

app = w.Dispatch('Ket.Application'); app.Visible = False; app.DisplayAlerts = False
# 1) 模板加油数据
wb = app.Workbooks.Open(TPL, 0, False)
try:
    gs = wb.Worksheets('加油数据')
    last = gs.Cells(gs.Rows.Count, 1).End(-4162).Row
    hit = None
    for r in range(2, last + 1):
        v = gs.Cells(r, 1).Value2
        if v is not None and str(v).strip().startswith(SID):
            hit = r
            print('加油数据 row', r, '改前', [gs.Cells(r, c).Value2 for c in (5, 6, 7, 8, 9)])
            gs.Cells(r, 7).Value2 = NEW_VOL
            print('改后', [gs.Cells(r, c).Value2 for c in (5, 6, 7, 8, 9)])
            break
    if hit is None:
        raise RuntimeError('未找到 12-20 记录 ' + SID)
    wb.Application.CalculateFullRebuild(); time.sleep(0.5)
    c = wb.Worksheets('计算模板')
    tr = None
    for r in range(2, c.Cells(c.Rows.Count, 1).End(-4162).Row + 1):
        v = c.Cells(r, 1).Value2
        if v is not None and str(v).strip().startswith(SID):
            tr = r; break
    print('计算模板 row', tr, 'I', c.Cells(tr, 9).Value2, 'J', c.Cells(tr, 10).Value2,
          'P', c.Cells(tr, 16).Value2, 'Q', c.Cells(tr, 17).Value2, 'R', c.Cells(tr, 18).Value2)
    tpl_vals = [c.Cells(tr, cc).Value2 for cc in range(1, 23)]
    wb.Save(); print('模板已保存')
finally:
    wb.Close(False)

# 2) 考核表：定位该编号行并回填
wb2 = app.Workbooks.Open(KH, 0, False)
try:
    k = wb2.Worksheets('每日油耗数据')
    last2 = k.Cells(k.Rows.Count, 1).End(-4162).Row
    kr = None
    for r in range(2, last2 + 1):
        v = k.Cells(r, 1).Value2
        if v is not None and str(v).strip().startswith(SID):
            kr = r; break
    if kr is None:
        raise RuntimeError('考核表未找到 ' + SID)
    i_amt = float(k.Cells(kr, 9).Value2)
    j_old = float(k.Cells(kr, 10).Value2)
    j_new = round(j_old - 266.25 + NEW_VOL, 2)
    p = float(k.Cells(kr, 16).Value2)
    q = float(k.Cells(kr, 17).Value2)
    r_new = j_new / p * 100
    per_l = i_amt / j_new
    r_meter = j_new / q * 100
    print('考核表 row', kr, '改前 J', j_old, 'R', k.Cells(kr, 18).Value2)
    k.Cells(kr, 10).Value2 = j_new
    k.Cells(kr, 18).Value2 = r_new
    k.Cells(kr, 19).Value2 = r_new * per_l / 100
    k.Cells(kr, 20).Value2 = r_meter
    k.Cells(kr, 21).Value2 = r_meter * per_l / 100
    k.Cells(kr, 22).Value2 = (r_new + r_meter) / 2
    wb2.Application.CalculateFullRebuild(); time.sleep(0.3)
    print('考核表改后', [round(k.Cells(kr, c).Value2, 4) for c in range(16, 23)])
    wb2.Save(); print('考核表已保存')
finally:
    wb2.Close(False)
app.Quit()
print('完成')

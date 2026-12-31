# -*- coding: utf-8 -*-
"""修复 2026-12-28：每日油耗透视表「车牌号码」字段里 粤BT802F 被单项隐藏
→ 该车 12-27 的加满记录没进透视表 → 华南油耗行显示"当日未加油" → 宏同步漏写汇总。
处理：备份 → 取消隐藏该透视项 → 刷新透视表 → 保存 → 供 rerun_macro_sync.py 重跑同步。
"""
import os, shutil, datetime
import pythoncom
import win32com.client as wc

KAOHE = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
SUMMARY = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
HERE = os.path.dirname(os.path.abspath(__file__))
BK = os.path.join(HERE, 'backup_fix_1228_bt802f')

os.makedirs(BK, exist_ok=True)
for f in (KAOHE, SUMMARY):
    dst = os.path.join(BK, os.path.basename(f))
    if not os.path.exists(dst):
        shutil.copyfile(f, dst)
        print('备份 ->', dst)

pythoncom.CoInitialize()
app = wc.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False
try:
    app.ScreenUpdating = False
except Exception:
    pass

wb = app.Workbooks.Open(KAOHE, 0, False)
if wb.ReadOnly:
    raise SystemExit('考核表被占用(只读)')
ws = wb.Worksheets('每日油耗')
pt = ws.PivotTables(1)
pf = pt.PivotFields('车牌号码')

# 先看当前过滤状态
hidden = []
try:
    n = pf.PivotItems().Count
except Exception:
    n = 0
for i in range(1, n + 1):
    try:
        it = pf.PivotItems(i)
        if not it.Visible:
            hidden.append(it.Name)
    except Exception:
        pass
print('隐藏的车牌项:', hidden)

for nm in hidden:
    try:
        pf.PivotItems(nm).Visible = True
        print('已取消隐藏:', nm)
    except Exception as e:
        print('取消隐藏失败:', nm, e)

pt.RefreshTable()
try:
    app.Calculate()
except Exception:
    pass
print('透视表已刷新')

# 回读核对
rows = ws.UsedRange.Value
print('每日油耗 行(前 8):')
for r in rows[:8]:
    print('  ', [str(x)[:19] for x in r[:11]])
ws2 = wb.Worksheets('华南油耗')
print('华南油耗 BT802F:', [str(ws2.Cells(12, c).Value)[:19] for c in (2, 5, 6, 11, 14)])

wb.Save()
print('考核表已保存')
wb.Close(True)
try:
    app.Quit()
except Exception:
    pass

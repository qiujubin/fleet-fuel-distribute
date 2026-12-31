# -*- coding: utf-8 -*-
"""修正 12-17 粤BFE485 结算（考核表 3938 / 汇总 1049 未同步昨日模板 P=1476 的手工值）

背景：12-17 模板 P252 已手工改成 1476（GPS 起点记录 12-16 00:24 的 GPS 为空），
但考核表 3938 行是分发时写入的快照（P=320011.6），昨天没回填 →
今天宏同步把 320011.6 km / 0.1085 L/100km / 达标 写进了汇总 1049。

另：新记录 261218018713（12-18 07:20，是）单价录成 77.3（应 7.73：
227.24 × 7.73 = 1756.57 ≈ 金额 1756.56），改模板加油数据 + 考核表 3949 K。
"""
import os
import shutil
import time

import win32com.client as w

TP = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B11-9.6米-粤BFE485.xlsx'
KH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
SUM = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
BAK = r'E:\WorkSpace\workbuddy\2026-09-18-16-38-15\backup_fix_1218_bfe485'

os.makedirs(BAK, exist_ok=True)
for s in (TP, KH, SUM):
    shutil.copy2(s, os.path.join(BAK, os.path.basename(s)))
print('备份 ->', BAK, os.listdir(BAK))

# 计算结果
oil = 347.21
mile = 1476.0
amt = 2664.26
rate = oil / mile * 100           # 23.5237
price = amt / oil                 # 7.6734
over = (rate - 22) / 100 * mile   # 22.49
over_amt = over * price           # 172.57
print('目标: 里程 %.0f 油耗 %.4f 单价 %.4f 超量 %.2f 超价 %.2f' % (mile, rate, price, over, over_amt))

app = w.Dispatch('Ket.Application')
app.Visible = False
app.DisplayAlerts = False

# 1) 模板：单价 77.3 -> 7.73
wb = app.Workbooks.Open(TP, ReadOnly=False)
try:
    gs = wb.Worksheets('加油数据')
    last = gs.Cells(gs.Rows.Count, 1).End(-4162).Row
    for r in range(2, last + 1):
        v = gs.Cells(r, 1).Value2
        if v is not None and str(v).strip().startswith('261218018713'):
            print('加油数据行', r, '原 金额/油量/单价:', gs.Cells(r, 6).Value2, gs.Cells(r, 7).Value2, gs.Cells(r, 8).Value2)
            gs.Cells(r, 8).Value2 = 7.73
            print('  改后单价:', gs.Cells(r, 8).Value2)
            break
    wb.Application.CalculateFullRebuild(); time.sleep(0.5)
    c = wb.Worksheets('计算模板')
    print('模板 254 行 K(单价)=', c.Cells(254, 11).Value2, ' J=', c.Cells(254, 10).Value2, ' R=', round(c.Cells(254, 18).Value2, 4))
    print('模板 252 行 P=', c.Cells(252, 16).Value2, ' R=', round(c.Cells(252, 18).Value2, 4))
    wb.Save(); print('模板已保存')
finally:
    wb.Close(False)

# 2) 考核表 3938 / 3949
wb = app.Workbooks.Open(KH, ReadOnly=False)
try:
    k = wb.Worksheets('每日油耗数据')
    print('3938 改前:', [k.Cells(3938, cc).Value2 for cc in (16, 17, 18, 19, 22)])
    k.Cells(3938, 16).Value2 = mile
    k.Cells(3938, 18).Value2 = rate
    k.Cells(3938, 19).Value2 = amt / mile      # S GPS每公里油费
    k.Cells(3938, 22).Value2 = rate            # V 平均 = (R+T)/2
    print('3938 改后:', [k.Cells(3938, cc).Value2 for cc in (15, 16, 17, 18, 19, 20, 21, 22)])
    print('3949 改前单价 K:', k.Cells(3949, 11).Value2)
    k.Cells(3949, 11).Value2 = 7.73
    print('3949 改后单价 K:', k.Cells(3949, 11).Value2)
    wb.Application.CalculateFullRebuild(); time.sleep(0.3)
    wb.Save(); print('考核表已保存')
finally:
    wb.Close(False)

# 3) 汇总 1049
wb = app.Workbooks.Open(SUM, ReadOnly=False)
try:
    s = wb.Worksheets('Sheet1')
    print('1049 改前:', [s.Cells(1049, cc).Value2 for cc in (3, 10, 11, 12, 15, 16, 17, 18)])
    assert s.Cells(1049, 3).Value2 == '粤BFE485', 'row 1049 不是 BFE485'
    s.Cells(1049, 10).Value2 = mile
    s.Cells(1049, 11).Value2 = rate
    s.Cells(1049, 12).Value2 = '不达标'
    s.Cells(1049, 15).Value2 = 2 - rate / 22.0
    s.Cells(1049, 16).Value2 = price
    s.Cells(1049, 17).Value2 = over
    s.Cells(1049, 18).Value2 = over_amt
    wb.Application.CalculateFullRebuild(); time.sleep(0.3)
    print('1049 改后:', [s.Cells(1049, cc).Value2 for cc in (3, 10, 11, 12, 13, 15, 16, 17, 18)])
    wb.Save(); print('汇总已保存')
finally:
    wb.Close(False)

app.Quit()
print('完成')

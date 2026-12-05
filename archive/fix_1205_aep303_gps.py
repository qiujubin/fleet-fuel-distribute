# -*- coding: utf-8 -*-
"""修正 2026-12-05：京AEP303 GPS 里程缺失 -> P=0 -> R 除零溢出(-2146826281)

根因：源数据 12-01 / 12-02 / 12-04 三笔的 GPS 里程字段全为空，模板
      P = N - L = 0，R = J/P*100 除零溢出。
口径：GPS 缺失时用仪表里程兜底（与粤BN2S63「里程列写GPS、油耗按仪表算」同类处理）。

修复：
  1) 模板 行297：P 公式 -> =IF(N-L>0, N-L, Q)   （GPS 缺失自动用仪表增量）
                 R 公式 -> =IF(P>0, J/P*100, 0)
  2) 考核表 行3874：P=1704, R=27.0087336241016
  3) 汇总   行976：里程=1704, 油耗=27.0087336, 结论=不达标, 达标率=0.9612
用法: python archive/fix_1205_aep303_gps.py [--check]
"""
import os, sys, shutil, datetime
import pythoncom, win32com.client as wc

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B7-9.6米-京AEP303.xlsx'
KAH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
SUM = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
CHECK = '--check' in sys.argv

TPL_ROW = 297
KAH_ROW = 3874
SUM_ROW = 976
MILE = 1704.0
OIL = 460.22
STD = 26.0
RATE = OIL / MILE * 100


def main():
    bak = os.path.join(ROOT, 'backup_fix_1205_aep303')
    if not CHECK:
        os.makedirs(bak, exist_ok=True)
        for p in (TPL, KAH, SUM):
            shutil.copy2(p, os.path.join(bak, os.path.basename(p)))
        print(f'备份 -> {bak}')

    pythoncom.CoInitialize()
    app = None
    try:
        app = wc.DispatchEx('Ket.Application')
        app.Visible = False
        app.DisplayAlerts = False

        # ---- 模板 ----
        wb = app.Workbooks.Open(TPL, 0, CHECK)
        ws = wb.Worksheets('计算模板')
        print(f'[模板] 行{TPL_ROW}: N={ws.Cells(TPL_ROW,14).Value2} L={ws.Cells(TPL_ROW,12).Value2} '
              f'Q={ws.Cells(TPL_ROW,17).Value2} P={ws.Cells(TPL_ROW,16).Value2} R={ws.Cells(TPL_ROW,18).Value2}')
        if not CHECK:
            ws.Range(f'P{TPL_ROW}').Formula = f'=IF(N{TPL_ROW}-L{TPL_ROW}>0,N{TPL_ROW}-L{TPL_ROW},Q{TPL_ROW})'
            ws.Range(f'R{TPL_ROW}').Formula = f'=IF(P{TPL_ROW}>0,J{TPL_ROW}/P{TPL_ROW}*100,0)'
            app.CalculateFull()
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(TPL, 0, True)
            ws = wb.Worksheets('计算模板')
            print(f'   回读: P={ws.Cells(TPL_ROW,16).Value2} R={ws.Cells(TPL_ROW,18).Value2}')
            wb.Close(False)

        # ---- 考核表 ----
        wb = app.Workbooks.Open(KAH, 0, CHECK)
        ws = wb.Worksheets('每日油耗数据')
        print(f'[考核表] 行{KAH_ROW}: P={ws.Cells(KAH_ROW,16).Value2} R={ws.Cells(KAH_ROW,18).Value2}')
        if not CHECK:
            ws.Cells(KAH_ROW, 16).Value2 = MILE
            ws.Cells(KAH_ROW, 18).Value2 = round(RATE, 10)
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(KAH, 0, True)
            ws = wb.Worksheets('每日油耗数据')
            print(f'   回读: P={ws.Cells(KAH_ROW,16).Value2} R={ws.Cells(KAH_ROW,18).Value2}')
            wb.Close(False)

        # ---- 汇总 ----
        rate = 2 - RATE / STD
        wb = app.Workbooks.Open(SUM, 0, CHECK)
        ws = wb.Worksheets('Sheet1')
        print(f'[汇总] 行{SUM_ROW}: 里程={ws.Cells(SUM_ROW,10).Value2} 油耗={ws.Cells(SUM_ROW,11).Value2} '
              f'结论={ws.Cells(SUM_ROW,12).Value2!r}')
        print(f'       改为: 里程={MILE} 油耗={RATE:.6f} 结论=不达标 达标率={rate:.6f}')
        if not CHECK:
            ws.Cells(SUM_ROW, 10).Value2 = MILE
            ws.Cells(SUM_ROW, 11).Value2 = round(RATE, 10)
            ws.Cells(SUM_ROW, 12).Value = '不达标'
            ws.Cells(SUM_ROW, 15).Value2 = round(rate, 10)
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(SUM, 0, True)
            ws = wb.Worksheets('Sheet1')
            print(f'   回读: 升={ws.Cells(SUM_ROW,9).Value2} 里程={ws.Cells(SUM_ROW,10).Value2} '
                  f'油耗={ws.Cells(SUM_ROW,11).Value2} 结论={ws.Cells(SUM_ROW,12).Value2!r} '
                  f'达标率={ws.Cells(SUM_ROW,15).Value2}')
            wb.Close(False)

        print('完成' if not CHECK else '预检完成（未写入）')
    finally:
        if app is not None:
            try: app.Quit()
            except Exception: pass
        try: pythoncom.CoUninitialize()
        except Exception: pass


if __name__ == '__main__':
    main()

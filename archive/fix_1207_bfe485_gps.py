# -*- coding: utf-8 -*-
"""修正 2026-12-07：粤BFE485 12-07 那笔 GPS 里程录错(66072.5) -> P 变负

根因：261207004999 那笔 GPS 里程 = 66072.5，但这台车之前是 31 万多
      （314341.5），明显是录错。模板 P = N-L = 66072.5-312398.9 = -246326.4，
      R = -0.2679。仪表增量 Q = 2844 是正常的。
口径：GPS 异常/缺失时用仪表里程兜底（同 AEP303 处理）。

修复：
  1) 模板 行245：P -> =IF(N-L>0, N-L, Q) ；R -> =IF(P>0, J/P*100, 0)
  2) 考核表 行3883：P=2844, R=23.2018...
（汇总明天才写入，届时即是正确值）
用法: python archive/fix_1207_bfe485_gps.py [--check]
"""
import os, sys, shutil
import pythoncom, win32com.client as wc

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B11-9.6米-粤BFE485.xlsx'
KAH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
CHECK = '--check' in sys.argv

TPL_ROW = 245
KAH_ROW = 3883
OIL = 659.86
MILE = 2844.0
RATE = OIL / MILE * 100


def main():
    bak = os.path.join(ROOT, 'backup_fix_1207_bfe485')
    if not CHECK:
        os.makedirs(bak, exist_ok=True)
        for p in (TPL, KAH):
            shutil.copy2(p, os.path.join(bak, os.path.basename(p)))
        print(f'备份 -> {bak}')

    pythoncom.CoInitialize()
    app = None
    try:
        app = wc.DispatchEx('Ket.Application')
        app.Visible = False
        app.DisplayAlerts = False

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

        print(f'目标值: 里程={MILE} 油耗={RATE:.4f} (标准22, 不达标 +{(RATE/22-1)*100:.1f}%)')
        print('完成' if not CHECK else '预检完成（未写入）')
    finally:
        if app is not None:
            try: app.Quit()
            except Exception: pass
        try: pythoncom.CoUninitialize()
        except Exception: pass


if __name__ == '__main__':
    main()

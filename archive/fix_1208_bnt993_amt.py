# -*- coding: utf-8 -*-
"""修正 2026-12-08：粤BNT993 金额多打 400

261208006603：油量 290.21L × 单价 7.74 = 2246.23，录成 2646.22（差整 400）
油量与单价自洽，只改金额；油耗 R 不受影响。

修复：模板「加油数据」F列、模板计算行211 I列、考核表行3890 I列 -> 2246.22
用法: python archive/fix_1208_bnt993_amt.py [--check]
"""
import os, sys, shutil, datetime
import pythoncom, win32com.client as wc

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\B13-9.6米-粤BNT993.xlsx'
KAH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
CHECK = '--check' in sys.argv

SID = '261208006603'
NEW_AMT = 2246.22
TPL_ROW = 211
KAH_ROW = 3890


def find_gas_row(ws, sid):
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    for r in range(2, last + 1):
        v = ws.Cells(r, 1).Value2
        s = str(int(v)) if isinstance(v, float) and v == int(v) else str(v)
        if s.split('.')[0] == sid:
            return r
    return None


def main():
    bak = os.path.join(ROOT, 'backup_fix_1208_bnt993')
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
        ws = wb.Worksheets('加油数据')
        gr = find_gas_row(ws, SID)
        print(f'[模板] 加油数据 行{gr}: 金额={ws.Cells(gr,6).Value2} 油量={ws.Cells(gr,7).Value2} 单价={ws.Cells(gr,8).Value2}')
        if gr and not CHECK:
            ws.Cells(gr, 6).Value2 = NEW_AMT
        ws2 = wb.Worksheets('计算模板')
        print(f'[模板] 计算模板 行{TPL_ROW}: 金额={ws2.Cells(TPL_ROW,9).Value2} 升={ws2.Cells(TPL_ROW,10).Value2} R={ws2.Cells(TPL_ROW,18).Value2}')
        if not CHECK:
            ws2.Cells(TPL_ROW, 9).Value2 = NEW_AMT
            app.CalculateFull()
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(TPL, 0, True)
            ws2 = wb.Worksheets('计算模板')
            print(f'   回读: 金额={ws2.Cells(TPL_ROW,9).Value2} R={ws2.Cells(TPL_ROW,18).Value2}')
            wb.Close(False)

        wb = app.Workbooks.Open(KAH, 0, CHECK)
        ws = wb.Worksheets('每日油耗数据')
        print(f'[考核表] 行{KAH_ROW}: 金额={ws.Cells(KAH_ROW,9).Value2} 升={ws.Cells(KAH_ROW,10).Value2}')
        if not CHECK:
            ws.Cells(KAH_ROW, 9).Value2 = NEW_AMT
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(KAH, 0, True)
            ws = wb.Worksheets('每日油耗数据')
            print(f'   回读: 金额={ws.Cells(KAH_ROW,9).Value2} 升={ws.Cells(KAH_ROW,10).Value2}')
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

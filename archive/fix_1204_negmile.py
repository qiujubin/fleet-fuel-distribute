# -*- coding: utf-8 -*-
"""修正 2026-12-04 发现的两条负里程记录
1) 粤BMM265 (261119000712, 11-19)：源数据 GPS 里程为空 -> 模板 N198=0 -> P=-785328.3
   修法：在模板「加油数据」里补 GPS=785800.3（= 仪表792921 - 历史偏移7120.7），公式自动重算
2) 京AEP303 (261202000042, 12-02)：模板/考核表正确(P=36162.1 R=26.20)，汇总写成了 -L
   修法：直接修汇总行
用法: python archive/fix_1204_negmile.py [--check]
"""
import os, sys, shutil, datetime
import pythoncom, win32com.client as wc

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TPL = r'C:\Users\Jubin\Desktop\车辆维修，油耗\车辆油耗计算模板\C1-7.6米-粤BMM265.xlsx'
KAH = r'C:\Users\Jubin\Desktop\车辆维修，油耗\油耗考核10月_宏.xlsm'
SUM = r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm'
CHECK = '--check' in sys.argv

BMM = dict(sid='261119000712', gps=785800.3, mile=472.0, oil=152.24)
AEP = dict(mile=36162.1, oil_km=26.203013652415, std=26.0)
BMM_STD = 24.0

# 考核表行号（1-based）
KAH_ROW_BMM = 3774
SUM_ROW_BMM = 883
SUM_ROW_AEP = 959


def find_gas_row(ws, plate='粤BMM265', date_str='2026-11-19'):
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    for r in range(2, last + 1):
        b = str(ws.Cells(r, 2).Value or '').strip()
        if b != plate:
            continue
        c = ws.Cells(r, 3).Value2
        try:
            if isinstance(c, (int, float)):
                d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(c))
                s = d.strftime('%Y-%m-%d')
            else:
                s = str(c)[:10]
        except Exception:
            s = str(c)[:10]
        if s == date_str:
            return r
    return None


def main():
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M')
    bak = os.path.join(ROOT, f'backup_fix_1204_negmile')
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

        # ---- 1. 模板：补 GPS 里程 ----
        wb = app.Workbooks.Open(TPL, 0, CHECK)
        ws = wb.Worksheets('加油数据')
        gr = find_gas_row(ws)
        print(f'[模板] 加油数据 行 {gr} (粤BMM265 2026-11-19)')
        if gr:
            cur = ws.Cells(gr, 5).Value2
            print(f'   E(当前 GPS) = {cur!r} -> {BMM["gps"]}')
            if not CHECK:
                ws.Cells(gr, 5).Value2 = BMM['gps']
        ws2 = wb.Worksheets('计算模板')
        print(f'   计算模板 行198: N={ws2.Range("N198").Value2} P={ws2.Range("P198").Value2} R={ws2.Range("R198").Value2}')
        if not CHECK:
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(TPL, 0, True)
            ws2 = wb.Worksheets('计算模板')
            print(f'   回读: N={ws2.Range("N198").Value2} P={ws2.Range("P198").Value2} R={ws2.Range("R198").Value2}')
            wb.Close(False)

        # ---- 2. 考核表 ----
        wb = app.Workbooks.Open(KAH, 0, CHECK)
        ws = wb.Worksheets('每日油耗数据')
        print(f'[考核表] 行{KAH_ROW_BMM} 原: N={ws.Cells(KAH_ROW_BMM,14).Value2} P={ws.Cells(KAH_ROW_BMM,16).Value2} R={ws.Cells(KAH_ROW_BMM,18).Value2}')
        if not CHECK:
            ws.Cells(KAH_ROW_BMM, 14).Value2 = BMM['gps']
            ws.Cells(KAH_ROW_BMM, 16).Value2 = BMM['mile']
            ws.Cells(KAH_ROW_BMM, 18).Value2 = round(BMM['oil'] / BMM['mile'] * 100, 10)
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(KAH, 0, True)
            ws = wb.Worksheets('每日油耗数据')
            print(f'   回读: N={ws.Cells(KAH_ROW_BMM,14).Value2} P={ws.Cells(KAH_ROW_BMM,16).Value2} R={ws.Cells(KAH_ROW_BMM,18).Value2}')
            wb.Close(False)

        # ---- 3. 汇总 ----
        bmm_rate = 2 - (BMM['oil'] / BMM['mile'] * 100) / BMM_STD
        aep_rate = 2 - AEP['oil_km'] / AEP['std']
        wb = app.Workbooks.Open(SUM, 0, CHECK)
        ws = wb.Worksheets('Sheet1')
        print(f'[汇总] 行{SUM_ROW_BMM} 原: 里程={ws.Cells(SUM_ROW_BMM,10).Value2} 油耗={ws.Cells(SUM_ROW_BMM,11).Value2} 结论={ws.Cells(SUM_ROW_BMM,12).Value2!r}')
        print(f'        改为: 里程={BMM["mile"]} 油耗={BMM["oil"]/BMM["mile"]*100:.6f} 结论=不达标 达标率={bmm_rate:.6f}')
        print(f'[汇总] 行{SUM_ROW_AEP} 原: 里程={ws.Cells(SUM_ROW_AEP,10).Value2} 油耗={ws.Cells(SUM_ROW_AEP,11).Value2} 结论={ws.Cells(SUM_ROW_AEP,12).Value2!r}')
        print(f'        改为: 里程={AEP["mile"]} 油耗={AEP["oil_km"]:.6f} 结论=不达标 达标率={aep_rate:.6f}')
        if not CHECK:
            ws.Cells(SUM_ROW_BMM, 10).Value2 = BMM['mile']
            ws.Cells(SUM_ROW_BMM, 11).Value2 = round(BMM['oil'] / BMM['mile'] * 100, 10)
            ws.Cells(SUM_ROW_BMM, 12).Value = '不达标'
            ws.Cells(SUM_ROW_BMM, 15).Value2 = round(bmm_rate, 10)
            ws.Cells(SUM_ROW_AEP, 10).Value2 = AEP['mile']
            ws.Cells(SUM_ROW_AEP, 11).Value2 = round(AEP['oil_km'], 10)
            ws.Cells(SUM_ROW_AEP, 12).Value = '不达标'
            ws.Cells(SUM_ROW_AEP, 15).Value2 = round(aep_rate, 10)
            wb.Save()
        wb.Close(False)
        if not CHECK:
            wb = app.Workbooks.Open(SUM, 0, True)
            ws = wb.Worksheets('Sheet1')
            for r in (SUM_ROW_BMM, SUM_ROW_AEP):
                print(f'   回读 行{r}: 升={ws.Cells(r,9).Value2} 里程={ws.Cells(r,10).Value2} 油耗={ws.Cells(r,11).Value2} 结论={ws.Cells(r,12).Value2!r} 达标率={ws.Cells(r,15).Value2}')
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

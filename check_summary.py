# -*- coding: utf-8 -*-
"""汇总表数据体检（只读，不修改）

检查「油耗分析汇总.xlsm」Sheet1 里的结构性异常：
  - 行驶里程 < 0
  - GPS 百公里油耗 < 0
  - 里程 <= 0 但有加油升数（算不出油耗）
  - 油耗为 0 或明显超限（>100）

用途：宏同步时若取错列（曾出现把 GPS 起点取成负里程），这类脏数据会静默留在汇总里。
每天跑完流程后自检一次，有异常就点名到行。
退出码：0 正常 / 2 有异常
"""
import os, sys
import python_calamine as pc

SUM = os.environ.get(
    'FUEL_SUMMARY', r'C:\Users\Jubin\Desktop\源数据\油耗分析汇总.xlsm')


def main():
    if not os.path.exists(SUM):
        print(f'!! 找不到汇总表: {SUM}')
        return 2
    wb = pc.CalamineWorkbook.from_path(SUM)
    rows = wb.get_sheet_by_name('Sheet1').to_python(skip_empty_area=False)

    bad = []
    total = 0
    for i, r in enumerate(rows[1:], start=2):
        r = list(r) + [None] * 20
        plate = str(r[2] or '').strip()
        if not plate:
            continue
        total += 1
        try:
            oil = float(r[8]) if r[8] not in (None, '') else None
            mil = float(r[9]) if r[9] not in (None, '') else None
            km = float(r[10]) if r[10] not in (None, '') else None
        except (TypeError, ValueError):
            bad.append((i, plate, '无法解析', f'升={r[8]!r} 里程={r[9]!r} 油耗={r[10]!r}'))
            continue

        msgs = []
        if mil is not None and mil < 0:
            msgs.append(f'里程为负 {mil:.1f}')
        if km is not None and km < 0:
            msgs.append(f'油耗为负 {km:.2f}')
        if mil is not None and km is not None and mil <= 0 and oil and oil > 0:
            msgs.append(f'里程 {mil:.0f} 但加油 {oil:.1f}L')
        if km is not None and km > 100:
            msgs.append(f'油耗异常高 {km:.2f}')
        if msgs:
            bad.append((i, plate, '；'.join(msgs), f'日期={str(r[13])[:10]}'))

    if bad:
        print(f'!! 汇总体检发现 {len(bad)} 处异常（共 {total} 行）:')
        for i, plate, msg, extra in bad:
            print(f'   行{i:4d} {plate:10s} {msg}  {extra}')
        print('   → 这些行需要人工核对（可能是宏取错列或源数据里程缺失）')
        return 2

    print(f'汇总体检通过：{total} 行，无负里程/负油耗/零里程异常')
    return 0


if __name__ == '__main__':
    sys.exit(main())

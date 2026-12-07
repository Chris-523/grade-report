# -*- coding: utf-8 -*-
"""
学期成绩分析报告生成器

读一份学生成绩 csv，自动生成一个带格式、图表和结论的 Excel 报告。

用法：
    python main.py              # 用同目录下的 成绩.csv
    python main.py 别的文件.csv   # 指定输入文件
"""

import sys
import time
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference

HERE = Path(__file__).parent
开始时间 = time.perf_counter()

# 命令行可以指定输入文件，不给就用默认的
输入文件 = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "成绩.csv"


def 读表格(路径):
    """读 csv，自动兼容 UTF-8 和 GBK（记事本可能把文件存成 GBK）。"""
    for 编码 in ("utf-8-sig", "gbk"):
        try:
            return pd.read_csv(路径, encoding=编码)
        except UnicodeDecodeError:
            continue
    raise RuntimeError(f"读不了 {路径}，请用 VS Code 把它另存为 UTF-8")


def 算统计(df, 科目):
    """返回 (总分/平均分已写入的 df, 每科统计, 不及格名单, 偏科名单)。"""
    df = df.copy()
    df["总分"] = df[科目].sum(axis=1)
    df["平均分"] = df[科目].mean(axis=1).round(1)

    科目统计 = pd.DataFrame({
        "平均分": df[科目].mean().round(1),
        "最高分": df[科目].max(),
        "最低分": df[科目].min(),
    })

    不及格 = {}
    for _, 行 in df.iterrows():
        挂 = [k for k in 科目 if 行[k] < 60]
        if 挂:
            不及格[行["姓名"]] = 挂

    偏科 = {}
    for _, 行 in df.iterrows():
        差 = [k for k in 科目 if 行["平均分"] - 行[k] >= 15]
        if 差:
            偏科[行["姓名"]] = 差

    return df, 科目统计, 不及格, 偏科


def 画明细表(wb, df, 科目):
    ws = wb.active
    ws.title = "成绩明细"

    表头 = ["姓名"] + 科目 + ["总分", "平均分"]
    ws.append(表头)

    头填充 = PatternFill("solid", fgColor="16305A")
    头字体 = Font(bold=True, color="FFFFFF", size=11)
    细线 = Side(style="thin", color="D7DFEA")
    边框 = Border(left=细线, right=细线, top=细线, bottom=细线)
    for 格 in ws[1]:
        格.fill = 头填充
        格.font = 头字体
        格.alignment = Alignment(horizontal="center", vertical="center")
        格.border = 边框

    for _, 行 in df.sort_values("总分", ascending=False).iterrows():
        ws.append([行["姓名"]] + [int(行[k]) for k in 科目] +
                  [int(行["总分"]), float(行["平均分"])])

    红字 = Font(color="C00000", bold=True)
    红底 = PatternFill("solid", fgColor="FDE2E2")
    for r in range(2, len(df) + 2):
        for c in range(2, len(科目) + 2):
            格 = ws.cell(row=r, column=c)
            格.border = 边框
            格.alignment = Alignment(horizontal="center")
            if isinstance(格.value, int) and 格.value < 60:
                格.font = 红字
                格.fill = 红底

    # 列宽按表头实际显示宽度算：中文字符占 2 个宽度单位
    表头们 = ["姓名"] + 科目 + ["总分", "平均分"]
    for i, 名 in enumerate(表头们):
        显示宽 = sum(2 if ord(字) > 127 else 1 for 字 in str(名))
        ws.column_dimensions[chr(ord("A") + i)].width = max(10, 显示宽 + 4)

    ws.freeze_panes = "B2"
    return ws


def 画统计表(wb, 科目统计):
    ws = wb.create_sheet("各科平均分")
    ws.append(["科目", "平均分"])
    for 课, 分 in 科目统计["平均分"].items():
        ws.append([课, float(分)])

    chart = BarChart()
    chart.type = "bar"
    chart.title = "各科平均分"
    # 注意：x_axis 是「类别轴」（科目名），y_axis 是「数值轴」（分数）。
    # 这里容易搞反，写反了图上就会出现"分数"标在科目那边。
    chart.x_axis.title = "科目"
    chart.y_axis.title = "分数"
    数据 = Reference(ws, min_col=2, min_row=1, max_row=len(科目统计) + 1)
    标签 = Reference(ws, min_col=1, min_row=2, max_row=len(科目统计) + 1)
    chart.add_data(数据, titles_from_data=True)
    chart.set_categories(标签)
    chart.height = 9
    chart.width = 16
    ws.add_chart(chart, "E2")
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 10
    return ws


def 画结论表(wb, df, 不及格, 偏科):
    ws = wb.create_sheet("结论")
    ws.append(["项目", "数值"])
    ws["A1"].font = Font(bold=True, size=12)
    ws["B1"].font = Font(bold=True, size=12)
    ws.append(["班级人数", len(df)])
    ws.append(["班级平均总分", round(float(df["总分"].mean()), 1)])
    ws.append(["总分最高", f"{df.loc[df['总分'].idxmax(), '姓名']}（{int(df['总分'].max())} 分）"])
    ws.append(["总分最低", f"{df.loc[df['总分'].idxmin(), '姓名']}（{int(df['总分'].min())} 分）"])
    ws.append(["有不及格科目的人数", len(不及格)])
    ws.append(["明显偏科的人数", len(偏科)])
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28
    return ws


def 摘要(名单, 最多=8):
    """名单太长就截断，避免刷屏。"""
    名字 = list(名单)
    if not 名字:
        return "无"
    if len(名字) <= 最多:
        return "、".join(名字)
    return "、".join(名字[:最多]) + f" 等 {len(名字)} 人"


def 保存报告(wb, 输出文件):
    """保存报告。

    如果文件正被 WPS / Excel 打开，就停下来等用户关掉再重试。
    以前的做法是"偷偷换个文件名"，结果用户打开的还是旧文件，白折腾 —— 所以改成现在的行为。
    """
    for 尝试 in range(1, 4):
        try:
            wb.save(输出文件)
            return 输出文件
        except PermissionError:
            print()
            print(f"⚠️  {输出文件.name} 正被别的程序打开（多半是 WPS / Excel）。")
            if 尝试 == 3:
                raise SystemExit(f"连续 3 次保存失败。请先关掉 {输出文件.name} 再运行。")
            try:
                input("    → 请关掉它，然后按回车重试……")
            except EOFError:
                raise SystemExit(f"保存失败：请先关掉 {输出文件.name} 再运行。")
    return 输出文件


def main():
    df = 读表格(输入文件)
    科目 = df.columns[1:].tolist()

    if not 科目:
        raise SystemExit("这个 csv 里没有科目列，检查一下表头")

    df, 科目统计, 不及格, 偏科 = 算统计(df, 科目)

    wb = Workbook()
    画明细表(wb, df, 科目)
    画统计表(wb, 科目统计)
    画结论表(wb, df, 不及格, 偏科)

    输出文件 = HERE / "学期报告.xlsx"
    输出文件 = 保存报告(wb, 输出文件)

    用时 = time.perf_counter() - 开始时间

    print("=" * 56)
    print("学期成绩分析报告 —— 已生成")
    print("=" * 56)
    print(f"输入文件：{输入文件.name}")
    print(f"数据规模：{len(df)} 名学生 × {len(科目)} 门科目")
    print(f"输出文件：{输出文件.name}（{输出文件.stat().st_size / 1024:.1f} KB）")
    print(f"包含：3 个工作表 + 1 张图表")
    print(f"耗时：{用时:.3f} 秒")
    print()
    print(f"不及格：{len(不及格)} 人 —— {摘要(不及格)}")
    print(f"偏科：  {len(偏科)} 人 —— {摘要(偏科)}")


if __name__ == "__main__":
    main()

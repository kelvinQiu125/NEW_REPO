#!/usr/bin/env python3
"""合并员工基本信息与2024年第4季度绩效，导出完整 Excel。"""

from pathlib import Path

import pandas as pd

DATA_DIR = Path(__file__).resolve().parent
BASIC_INFO_FILE = DATA_DIR / "员工基本信息表.xlsx"
PERFORMANCE_FILE = DATA_DIR / "员工绩效表.xlsx"
OUTPUT_FILE = DATA_DIR / "员工信息及2024Q4绩效.xlsx"

PERF_YEAR = 2024
PERF_QUARTER = 4
PERF_COLUMN = "2024年第4季度绩效评分"


def merge_employee_data() -> pd.DataFrame:
    basic_info = pd.read_excel(BASIC_INFO_FILE)
    performance = pd.read_excel(PERFORMANCE_FILE)

    q4_perf = performance[
        (performance["年度"] == PERF_YEAR) & (performance["季度"] == PERF_QUARTER)
    ][["员工ID", "绩效评分"]].rename(columns={"绩效评分": PERF_COLUMN})

    merged = basic_info.merge(q4_perf, on="员工ID", how="left")
    return merged


def main() -> None:
    merged = merge_employee_data()
    merged.to_excel(OUTPUT_FILE, index=False, engine="openpyxl")

    print(f"合并完成，共 {len(merged)} 条记录")
    print(f"输出文件: {OUTPUT_FILE}")
    print("\n预览前5行:")
    print(merged.head().to_string(index=False))


if __name__ == "__main__":
    main()

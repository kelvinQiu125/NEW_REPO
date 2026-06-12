#!/usr/bin/env python3
"""读取员工基本信息表和员工绩效表的前5行数据。"""

from pathlib import Path

import pandas as pd

# 数据文件所在目录（与脚本同目录）
DATA_DIR = Path(__file__).resolve().parent

FILES = {
    "员工基本信息表": DATA_DIR / "员工基本信息表.xlsx",
    "员工绩效表": DATA_DIR / "员工绩效表.xlsx",
}


def read_first_n_rows(file_path: Path, n: int = 5) -> pd.DataFrame:
    """读取 Excel 文件的前 n 行数据（含表头）。"""
    return pd.read_excel(file_path, nrows=n)


def main() -> None:
    for name, path in FILES.items():
        print(f"\n{'=' * 50}")
        print(f"{name}（前5行）")
        print(f"文件路径: {path}")
        print("=" * 50)

        if not path.exists():
            print(f"错误: 文件不存在 -> {path}")
            continue

        df = read_first_n_rows(path, n=5)
        print(df.to_string(index=False))


if __name__ == "__main__":
    main()

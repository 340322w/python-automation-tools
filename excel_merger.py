# -*- coding: utf-8 -*-
"""
Excel 批量合并工具
功能: 将指定文件夹内所有 Excel/CSV 文件合并为一张表，支持去重和格式统一
适用场景: 财务报表合并、销售数据汇总、多部门数据整合
"""

import pandas as pd
import os
import sys
import argparse
from datetime import datetime


def merge_excel_files(input_dir, output_file, sheet_name=0, remove_duplicates=True,
                      add_source_column=True, file_pattern="*.xlsx"):
    """
    批量合并 Excel/CSV 文件

    Args:
        input_dir: 输入文件夹路径
        output_file: 输出文件路径 (支持 .xlsx / .csv)
        sheet_name: Excel 工作表索引或名称 (默认第一个表)
        remove_duplicates: 是否去重
        add_source_column: 是否添加"来源文件"列
        file_pattern: 文件匹配模式 (默认 *.xlsx)

    Returns:
        tuple: (合并后行数, 处理文件数)
    """
    import glob

    # 收集所有匹配文件
    patterns = file_pattern.split(",")
    all_files = []
    for pattern in patterns:
        pattern = pattern.strip()
        all_files.extend(glob.glob(os.path.join(input_dir, pattern)))

    if not all_files:
        print(f"❌ 在 {input_dir} 中未找到匹配 {file_pattern} 的文件")
        return 0, 0

    print(f"📂 找到 {len(all_files)} 个文件，开始合并...")

    # 逐个读取并合并
    merged_data = []
    for i, file_path in enumerate(all_files, 1):
        try:
            if file_path.endswith('.csv'):
                # 自动检测编码
                try:
                    df = pd.read_csv(file_path, encoding='utf-8')
                except UnicodeDecodeError:
                    df = pd.read_csv(file_path, encoding='gbk')
            else:
                df = pd.read_excel(file_path, sheet_name=sheet_name)

            if add_source_column:
                df['来源文件'] = os.path.basename(file_path)

            merged_data.append(df)
            print(f"  ✅ [{i}/{len(all_files)}] {os.path.basename(file_path)} — {len(df)} 行")
        except Exception as e:
            print(f"  ⚠️ [{i}/{len(all_files)}] {os.path.basename(file_path)} — 读取失败: {e}")

    if not merged_data:
        print("❌ 没有成功读取任何文件")
        return 0, 0

    # 合并
    result = pd.concat(merged_data, ignore_index=True)
    before_dedup = len(result)

    # 去重
    if remove_duplicates:
        result = result.drop_duplicates()
        after_dedup = len(result)
        print(f"\n📊 去重: {before_dedup} → {after_dedup} 行 (移除 {before_dedup - after_dedup} 行重复)")

    # 导出
    if output_file.endswith('.csv'):
        result.to_csv(output_file, index=False, encoding='utf-8-sig')
    else:
        result.to_excel(output_file, index=False, engine='openpyxl')

    # 统计
    print(f"\n🎉 合并完成!")
    print(f"   输入文件: {len(all_files)} 个")
    print(f"   总行数: {len(result)}")
    print(f"   总列数: {len(result.columns)}")
    print(f"   输出文件: {output_file}")
    print(f"   文件大小: {os.path.getsize(output_file) / 1024:.1f} KB")

    return len(result), len(all_files)


def main():
    parser = argparse.ArgumentParser(
        description="Excel 批量合并工具 — 将多个表格合并为一份",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 合并当前目录下所有 xlsx
  python excel_merger.py ./data ./output/合并结果.xlsx

  # 合并 csv 文件, 不去重
  python excel_merger.py ./csv_files ./merged.csv --pattern "*.csv" --no-dedup

  # 合并 xlsx 和 csv
  python excel_merger.py ./mix ./result.xlsx --pattern "*.xlsx,*.csv"
        """
    )
    parser.add_argument("input_dir", help="输入文件夹路径")
    parser.add_argument("output", help="输出文件路径 (.xlsx 或 .csv)")
    parser.add_argument("--pattern", default="*.xlsx", help="文件匹配模式 (默认: *.xlsx)")
    parser.add_argument("--sheet", default=0, help="工作表索引/名称 (默认: 0)")
    parser.add_argument("--no-dedup", action="store_true", help="跳过去重")
    parser.add_argument("--no-source", action="store_true", help="不添加来源文件列")

    args = parser.parse_args()

    if not os.path.isdir(args.input_dir):
        print(f"❌ 文件夹不存在: {args.input_dir}")
        sys.exit(1)

    start_time = datetime.now()
    rows, files = merge_excel_files(
        input_dir=args.input_dir,
        output_file=args.output,
        sheet_name=args.sheet,
        remove_duplicates=not args.no_dedup,
        add_source_column=not args.no_source,
        file_pattern=args.pattern,
    )
    elapsed = (datetime.now() - start_time).total_seconds()

    if rows > 0:
        print(f"\n⏱ 耗时: {elapsed:.1f} 秒")


if __name__ == "__main__":
    main()

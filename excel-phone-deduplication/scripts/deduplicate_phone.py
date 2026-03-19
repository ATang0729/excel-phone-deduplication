#!/usr/bin/env python3
"""
Excel 电话号码去重脚本

功能：对 Excel 文件中的指定列进行去重，每个值仅保留一条记录

参数：
- input_file: 输入 Excel 文件路径
- output_file: 输出 Excel 文件路径
- column_name: 需要去重的列名
- keep: 保留策略，'first' 保留第一条，'last' 保留最后一条（默认：first）

示例：
python deduplicate_phone.py --input_file data.xlsx --output_file data_dedup.xlsx --column_name "客户真实号码"
python deduplicate_phone.py --input_file data.xlsx --output_file data_dedup.xlsx --column_name "客户ID" --keep last
"""

import argparse
import sys
import pandas as pd


def deduplicate_excel(input_file, output_file, column_name, keep='first'):
    """
    对 Excel 文件中的指定列进行去重

    参数:
        input_file: 输入 Excel 文件路径
        output_file: 输出 Excel 文件路径
        column_name: 需要去重的列名
        keep: 保留策略，'first' 或 'last'

    返回:
        去重前后的行数统计
    """
    try:
        # 读取 Excel 文件
        print(f"正在读取文件: {input_file}")
        df = pd.read_excel(input_file)

        original_count = len(df)
        print(f"原始数据行数: {original_count}")

        # 检查指定的列是否存在
        if column_name not in df.columns:
            raise ValueError(f"列 '{column_name}' 不存在于文件中。\n可用的列名: {', '.join(df.columns.tolist())}")

        print(f"去重列: {column_name}")

        # 执行去重
        print(f"保留策略: {keep}")
        df_dedup = df.drop_duplicates(subset=[column_name], keep=keep)

        dedup_count = len(df_dedup)
        removed_count = original_count - dedup_count

        print(f"去重后行数: {dedup_count}")
        print(f"删除重复记录数: {removed_count}")

        if removed_count == 0:
            print("未发现重复记录，数据已保持原样。")
        else:
            print(f"重复率: {removed_count / original_count * 100:.2f}%")

        # 保存到新文件
        print(f"正在保存到: {output_file}")
        df_dedup.to_excel(output_file, index=False, engine='openpyxl')
        print("去重完成！")

        return {
            'original_count': original_count,
            'dedup_count': dedup_count,
            'removed_count': removed_count
        }

    except FileNotFoundError:
        raise FileNotFoundError(f"输入文件不存在: {input_file}")
    except Exception as e:
        raise Exception(f"处理文件时发生错误: {str(e)}")


def main():
    """主函数：解析参数并执行去重操作"""
    parser = argparse.ArgumentParser(
        description='对 Excel 文件中的指定列进行去重',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例：
  python deduplicate_phone.py --input_file data.xlsx --output_file data_dedup.xlsx --column_name "客户真实号码"
  python deduplicate_phone.py --input_file data.xlsx --output_file data_dedup.xlsx --column_name "客户ID" --keep last
        """
    )

    parser.add_argument(
        '--input_file',
        required=True,
        help='输入 Excel 文件路径'
    )

    parser.add_argument(
        '--output_file',
        required=True,
        help='输出 Excel 文件路径'
    )

    parser.add_argument(
        '--column_name',
        required=True,
        help='需要去重的列名'
    )

    parser.add_argument(
        '--keep',
        choices=['first', 'last'],
        default='first',
        help='保留策略：first 保留第一条（默认），last 保留最后一条'
    )

    args = parser.parse_args()

    try:
        # 执行去重
        stats = deduplicate_excel(
            input_file=args.input_file,
            output_file=args.output_file,
            column_name=args.column_name,
            keep=args.keep
        )

        # 输出结果摘要
        print("\n" + "="*50)
        print("去重摘要")
        print("="*50)
        print(f"原始记录数: {stats['original_count']}")
        print(f"去重后记录数: {stats['dedup_count']}")
        print(f"删除记录数: {stats['removed_count']}")
        print("="*50)

        return 0

    except Exception as e:
        print(f"\n错误: {str(e)}", file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())

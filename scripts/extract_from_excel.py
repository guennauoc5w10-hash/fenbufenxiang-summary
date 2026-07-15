#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从Excel文件夹中提取所有"分部分项工程量清单与计价表"，
按单位工程/单项工程/专业分别生成sheet，汇总为一个Excel文件。
保留原始格式：合并单元格、字体、边框、对齐、填充、列宽、行高。

用法：
    python extract_from_excel.py --input <Excel文件夹路径> --output <输出文件路径>
"""
import os
import sys
import copy
import argparse
import openpyxl

TARGET_SHEET_KEYWORD = "分部分项工程量清单与计价表"


def copy_cell(src_cell, dst_cell):
    """复制单元格的值和样式"""
    dst_cell.value = src_cell.value
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.number_format = src_cell.number_format
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.protection = copy.copy(src_cell.protection)


def copy_sheet(src_ws, dst_ws):
    """完整复制一个工作表（值、样式、合并单元格、列宽、行高）"""
    max_row = src_ws.max_row
    max_col = src_ws.max_column

    # 复制单元格
    for row in src_ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
        for cell in row:
            dst_cell = dst_ws.cell(row=cell.row, column=cell.column)
            copy_cell(cell, dst_cell)

    # 复制合并单元格
    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))

    # 复制列宽
    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dst_ws.column_dimensions[col_letter].width = col_dim.width
        if col_dim.hidden:
            dst_ws.column_dimensions[col_letter].hidden = col_dim.hidden

    # 复制行高
    for row_idx, row_dim in src_ws.row_dimensions.items():
        if row_dim.height:
            dst_ws.row_dimensions[row_idx].height = row_dim.height

    # 复制页面设置（注意：data_only模式下page_setup可能报错）
    try:
        if src_ws.page_setup:
            dst_ws.page_setup.orientation = src_ws.page_setup.orientation
            dst_ws.page_setup.paperSize = src_ws.page_setup.paperSize
    except Exception:
        pass
    try:
        if src_ws.page_margins:
            dst_ws.page_margins = copy.copy(src_ws.page_margins)
    except Exception:
        pass
    if src_ws.print_area:
        dst_ws.print_area = src_ws.print_area

    # 复制冻结窗格
    if src_ws.freeze_panes:
        dst_ws.freeze_panes = src_ws.freeze_panes


def find_target_sheet(wb):
    """在工作簿中查找包含目标关键字的sheet"""
    for name in wb.sheetnames:
        if TARGET_SHEET_KEYWORD in name:
            return name
    return None


def sanitize_sheet_name(name):
    """处理sheet名称：截断到31字符，替换非法字符"""
    if len(name) > 31:
        name = name[:31]
    for ch in ['\\', '/', '?', '*', '[', ']']:
        name = name.replace(ch, '_')
    return name


def main():
    parser = argparse.ArgumentParser(description='从Excel文件夹提取分部分项工程量清单与计价表汇总')
    parser.add_argument('--input', required=True, help='Excel文件夹路径')
    parser.add_argument('--output', required=True, help='输出Excel文件路径')
    args = parser.parse_args()

    excel_dir = args.input
    output_file = args.output

    if not os.path.isdir(excel_dir):
        print(f"错误：输入路径不是文件夹: {excel_dir}")
        sys.exit(1)

    # 收集所有需要处理的文件
    files_to_process = []

    for root, dirs, files in os.walk(excel_dir):
        for f in sorted(files):
            if not f.endswith('.xlsx') or f.startswith('~$'):
                continue
            filepath = os.path.join(root, f)
            rel_path = os.path.relpath(filepath, excel_dir)

            # 跳过顶层文件（没有分部分项表）
            if os.path.dirname(rel_path) == '':
                continue

            # 解析路径: Excel/单项工程/专业/专业.xlsx
            parts = rel_path.replace('\\', '/').split('/')
            if len(parts) >= 3:
                single_project = parts[0]
                specialty = parts[1]
            else:
                single_project = '未分类'
                specialty = os.path.splitext(f)[0]

            files_to_process.append((single_project, specialty, filepath))

    files_to_process.sort(key=lambda x: (x[0], x[1]))

    print(f"找到 {len(files_to_process)} 个文件需要处理:")
    for sp, spec, fp in files_to_process:
        print(f"  单项工程={sp}, 专业={spec}, 文件={os.path.basename(fp)}")

    # 创建输出工作簿
    dst_wb = openpyxl.Workbook()
    dst_wb.remove(dst_wb.active)

    success_count = 0
    fail_count = 0

    for single_project, specialty, filepath in files_to_process:
        try:
            src_wb = openpyxl.load_workbook(filepath, data_only=True)
            target_sheet_name = find_target_sheet(src_wb)

            if not target_sheet_name:
                print(f"  [警告] 文件 {filepath} 中未找到分部分项工程量清单与计价表")
                fail_count += 1
                src_wb.close()
                continue

            src_ws = src_wb[target_sheet_name]

            sheet_name = sanitize_sheet_name(f"{single_project}-{specialty}")
            dst_ws = dst_wb.create_sheet(title=sheet_name)
            copy_sheet(src_ws, dst_ws)

            print(f"  [成功] {sheet_name} ({src_ws.max_row}行)")
            success_count += 1
            src_wb.close()

        except Exception as e:
            print(f"  [失败] {single_project}-{specialty}: {e}")
            fail_count += 1

    # 确保输出目录存在
    output_dir = os.path.dirname(output_file)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir)

    dst_wb.save(output_file)
    dst_wb.close()

    print(f"\n汇总完成！成功 {success_count} 个，失败 {fail_count} 个")
    print(f"输出文件: {output_file}")


if __name__ == '__main__':
    main()

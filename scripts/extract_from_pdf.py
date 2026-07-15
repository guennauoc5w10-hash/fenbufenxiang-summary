#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从PDF文件中提取所有"分部分项工程量清单与计价表"，
按专业分别生成sheet，保留原始格式（合并单元格、字体、边框、列宽、行高）。
使用10列结构（A-J），与原始Excel格式一致。

用法：
    python extract_from_pdf.py --input <PDF文件路径> --output <输出Excel文件路径> [--bid-name <标段名称>]
"""
import os
import sys
import re
import argparse
import fitz  # PyMuPDF
import openpyxl
from openpyxl.styles import Font, Border, Side, Alignment

# ============ 样式定义（与原始Excel一致）============
FONT_TITLE = Font(name='宋体', size=18, bold=True)
FONT_NORMAL = Font(name='宋体', size=10, bold=False)
FONT_HEADER = Font(name='宋体', size=10, bold=False)

ALIGN_CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
ALIGN_LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
ALIGN_LEFT_BOTTOM = Alignment(horizontal='left', vertical='bottom', wrap_text=True)

SIDE_MEDIUM = Side(style='medium')
SIDE_THIN = Side(style='thin')

# 列宽（与原始Excel一致）
COL_WIDTHS = {
    'A': 5.5, 'B': 12.0, 'C': 7.75, 'D': 5.5, 'E': 19.13,
    'F': 7.25, 'G': 6.63, 'H': 1.88, 'I': 9.13, 'J': 10.13
}


def make_border(col_idx, is_top=False, is_bottom=False):
    """生成边框，col_idx为1-based列号"""
    left = SIDE_MEDIUM if col_idx == 1 else SIDE_THIN
    right = SIDE_THIN if col_idx < 10 else SIDE_MEDIUM
    top = SIDE_MEDIUM if is_top else SIDE_THIN
    bottom = SIDE_MEDIUM if is_bottom else SIDE_THIN
    return Border(left=left, right=right, top=top, bottom=bottom)


def extract_pages_by_specialty(doc):
    """扫描PDF，按专业分组返回页面信息"""
    specialty_pages = {}

    for i in range(doc.page_count):
        page = doc[i]
        text = page.get_text()
        if '分部分项工程量清单与计价表' not in text:
            continue

        eng_name = ''
        for line in text.strip().split('\n'):
            if '工程名称：' in line:
                eng_name = line.replace('工程名称：', '').strip()
                break
        if not eng_name:
            continue

        if eng_name not in specialty_pages:
            specialty_pages[eng_name] = []
        specialty_pages[eng_name].append(i)

    return specialty_pages


def extract_table_from_page(doc, page_idx):
    """从单页PDF提取表格数据，返回行列表"""
    page = doc[page_idx]
    tables = page.find_tables()
    if not tables.tables:
        return []

    table = tables.tables[0]
    raw_data = table.extract()

    cleaned = []
    for row in raw_data:
        cleaned_row = [str(c).strip() if c else '' for c in row]
        cleaned.append(cleaned_row)

    return cleaned


def is_header_row(row):
    """判断是否为表头行"""
    return row[0] == '序号' or (len(row) > 7 and row[6] == '综合单价' and row[7] == '合价')


def is_page_subtotal(row):
    """判断是否为本页小计行"""
    return len(row) > 0 and '本页小计' in row[0]


def is_grand_total(row):
    """判断是否为合计行"""
    return len(row) > 0 and '合' in row[0] and '计' in row[0] and '小' not in row[0]


def is_category_row(row):
    """判断是否为分类标题行（只有项目名称列有内容）"""
    return (not row[0] and not row[1] and row[2] and
            not row[3] and not row[4] and not row[5] and
            not row[6] and not row[7])


def is_continuation_row(row):
    """判断是否为续行（只有项目特征列有内容）"""
    return (not row[0] and not row[1] and not row[2] and
            row[3] and not row[4] and not row[5] and
            not row[6] and not row[7])


def is_data_row(row):
    """判断是否为数据行（有序号）"""
    return bool(row[0]) and row[0] not in ['序号', '本页小计', '合 计', '合计']


def process_specialty_pages(doc, page_indices):
    """处理一个专业的所有页面，返回合并后的行数据列表"""
    all_rows = []

    for page_idx in page_indices:
        raw_rows = extract_table_from_page(doc, page_idx)

        for row in raw_rows:
            if is_header_row(row):
                continue
            if not any(row):
                continue

            if is_continuation_row(row) and all_rows:
                for prev_idx in range(len(all_rows) - 1, -1, -1):
                    prev = all_rows[prev_idx]
                    if prev[0] == 'DATA' and prev[4]:
                        prev[4] = prev[4] + '\n' + row[3]
                        break
                continue

            if is_category_row(row):
                all_rows.append(['CATEGORY', '', row[2], '', '', '', '', ''])
            elif is_page_subtotal(row):
                all_rows.append(['SUBTOTAL', '本页小计', '', '', '', '', '', ''])
            elif is_grand_total(row):
                all_rows.append(['TOTAL', '合 计', '', '', '', '', '', ''])
            elif is_data_row(row):
                all_rows.append(['DATA', row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]])
            else:
                if any(row):
                    all_rows.append(['DATA', row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]])

    return all_rows


def write_sheet(wb, sheet_name, eng_name, all_rows, bid_name=''):
    """将一个专业的数据写入Excel sheet"""
    ws = wb.create_sheet(title=sheet_name)

    # 设置列宽
    for col_letter, width in COL_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    # ============ 标题区域 ============
    ws.merge_cells('A1:J1')
    cell = ws['A1']
    cell.value = '分部分项工程量清单与计价表'
    cell.font = FONT_TITLE
    cell.alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 30

    # 工程名称
    ws.merge_cells('A2:G2')
    cell = ws['A2']
    cell.value = f'工程名称：{eng_name}'
    cell.font = FONT_NORMAL
    cell.alignment = ALIGN_LEFT_BOTTOM
    ws.row_dimensions[2].height = 28.5

    ws.merge_cells('H2:J3')
    cell = ws['H2']
    total_pages = sum(1 for r in all_rows if r[0] == 'SUBTOTAL') + 1
    cell.value = f'第 1 页  共 {total_pages} 页'
    cell.font = FONT_NORMAL
    cell.alignment = ALIGN_CENTER

    # 标段名称
    ws.merge_cells('A3:G3')
    cell = ws['A3']
    cell.value = f'标段名称：{bid_name}' if bid_name else '标段名称：'
    cell.font = FONT_NORMAL
    cell.alignment = ALIGN_LEFT_BOTTOM
    ws.row_dimensions[3].height = 18

    # ============ 表头 (Row 4-5) ============
    merge_ranges = [
        ('A4:A5', 1, '序号'),
        ('B4:B5', 2, '项目编码'),
        ('C4:D5', 3, '项目名称'),
        ('E4:E5', 5, '项目特征'),
        ('F4:F5', 6, '计量\n单位'),
        ('G4:H5', 7, '工程\n数量'),
    ]

    for merge_range, col_idx, title in merge_ranges:
        ws.merge_cells(merge_range)
        cell = ws.cell(row=4, column=col_idx)
        cell.value = title
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER

    ws.merge_cells('I4:J4')
    cell = ws['I4']
    cell.value = '金额（元）'
    cell.font = FONT_HEADER
    cell.alignment = ALIGN_CENTER

    ws['I5'] = '综合单价'
    ws['I5'].font = FONT_HEADER
    ws['I5'].alignment = ALIGN_CENTER
    ws['J5'] = '合价'
    ws['J5'].font = FONT_HEADER
    ws['J5'].alignment = ALIGN_CENTER

    for col_idx in range(1, 11):
        for row_idx in [4, 5]:
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = make_border(col_idx, is_top=True)
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 18

    # ============ 数据行 ============
    current_row = 6

    for row_data in all_rows:
        row_type = row_data[0]

        if row_type == 'CATEGORY':
            ws.merge_cells(f'A{current_row}:G{current_row}')
            cell = ws[f'A{current_row}']
            cell.value = row_data[2]
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            for col_idx in range(1, 11):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.border = make_border(col_idx)
                if col_idx > 7:
                    cell.font = FONT_NORMAL
                    cell.alignment = ALIGN_CENTER
            ws.row_dimensions[current_row].height = 18
            current_row += 1

        elif row_type == 'SUBTOTAL':
            ws.merge_cells(f'A{current_row}:I{current_row}')
            cell = ws[f'A{current_row}']
            cell.value = '本页小计'
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            for col_idx in range(1, 11):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.border = make_border(col_idx, is_top=True)
            ws.row_dimensions[current_row].height = 18
            current_row += 1

        elif row_type == 'TOTAL':
            ws.merge_cells(f'A{current_row}:I{current_row}')
            cell = ws[f'A{current_row}']
            cell.value = '合 计'
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            for col_idx in range(1, 11):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.border = make_border(col_idx, is_top=True, is_bottom=True)
            ws.row_dimensions[current_row].height = 18
            current_row += 1

        elif row_type == 'DATA':
            values = row_data[1:]

            cell = ws.cell(row=current_row, column=1, value=values[0])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            cell.border = make_border(1)

            cell = ws.cell(row=current_row, column=2, value=values[1])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            cell.border = make_border(2)

            ws.merge_cells(f'C{current_row}:D{current_row}')
            cell = ws.cell(row=current_row, column=3, value=values[2])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_LEFT
            cell.border = make_border(3)
            ws.cell(row=current_row, column=4).border = make_border(4)

            cell = ws.cell(row=current_row, column=5, value=values[3])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_LEFT
            cell.border = make_border(5)

            cell = ws.cell(row=current_row, column=6, value=values[4])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            cell.border = make_border(6)

            ws.merge_cells(f'G{current_row}:H{current_row}')
            cell = ws.cell(row=current_row, column=7, value=values[5])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            cell.border = make_border(7)
            ws.cell(row=current_row, column=8).border = make_border(8)

            cell = ws.cell(row=current_row, column=9, value=values[6])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            cell.border = make_border(9)

            cell = ws.cell(row=current_row, column=10, value=values[7])
            cell.font = FONT_NORMAL
            cell.alignment = ALIGN_CENTER
            cell.border = make_border(10)

            # 根据项目特征文本长度估算行高
            feature_text = values[3] or ''
            line_count = feature_text.count('\n') + 1
            char_per_line = 25
            est_lines = max(1, (len(feature_text) + char_per_line - 1) // char_per_line)
            est_lines = max(est_lines, line_count)
            row_height = max(18, min(est_lines * 14, 400))
            ws.row_dimensions[current_row].height = row_height

            current_row += 1

    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = 9  # A4

    return current_row - 6


def parse_specialty_name(eng_name):
    """从工程名称解析单项工程和专业名称"""
    # 常见的单项工程前缀
    prefixes = [
        '整修改造工程', '附属配套工程', '主体工程', '基础工程',
        '装饰装修工程', '安装工程', '室外工程', '配套工程',
    ]
    for prefix in prefixes:
        if eng_name.startswith(prefix):
            return prefix, eng_name[len(prefix):]
    return '工程', eng_name


def sanitize_sheet_name(name):
    """处理sheet名称"""
    if len(name) > 31:
        name = name[:31]
    for ch in ['\\', '/', '?', '*', '[', ']']:
        name = name.replace(ch, '_')
    return name


def main():
    parser = argparse.ArgumentParser(description='从PDF提取分部分项工程量清单与计价表汇总')
    parser.add_argument('--input', required=True, help='PDF文件路径')
    parser.add_argument('--output', required=True, help='输出Excel文件路径')
    parser.add_argument('--bid-name', default='', help='标段名称（可选）')
    args = parser.parse_args()

    pdf_file = args.input
    output_file = args.output
    bid_name = args.bid_name

    if not os.path.isfile(pdf_file):
        print(f"错误：PDF文件不存在: {pdf_file}")
        sys.exit(1)

    print(f"打开PDF: {pdf_file}")
    doc = fitz.open(pdf_file)
    print(f"总页数: {doc.page_count}")

    # 按专业分组页面
    specialty_pages = extract_pages_by_specialty(doc)
    print(f"\n找到 {len(specialty_pages)} 个专业的分部分项工程量清单与计价表:")

    sorted_specialties = []
    for eng_name, pages in specialty_pages.items():
        sp, spec = parse_specialty_name(eng_name)
        sorted_specialties.append((sp, spec, eng_name, pages))
    sorted_specialties.sort(key=lambda x: (x[0], x[1]))

    for sp, spec, eng_name, pages in sorted_specialties:
        print(f"  {sp}-{spec}: 页 {[p+1 for p in pages[:3]]}{'...' if len(pages) > 3 else ''} (共{len(pages)}页)")

    # 如果没有提供标段名称，尝试从PDF第一页提取
    if not bid_name:
        first_page_text = doc[0].get_text() if doc.page_count > 0 else ''
        for line in first_page_text.strip().split('\n'):
            if '标段名称：' in line:
                bid_name = line.replace('标段名称：', '').strip()
                break
        if not bid_name:
            # 尝试从文件名提取
            bid_name = os.path.splitext(os.path.basename(pdf_file))[0]

    # 创建输出工作簿
    dst_wb = openpyxl.Workbook()
    dst_wb.remove(dst_wb.active)

    success_count = 0
    fail_count = 0

    for sp, spec, eng_name, pages in sorted_specialties:
        sheet_name = sanitize_sheet_name(f"{sp}-{spec}")

        try:
            print(f"\n处理: {sheet_name} ({len(pages)}页)")
            all_rows = process_specialty_pages(doc, pages)
            data_count = sum(1 for r in all_rows if r[0] == 'DATA')
            print(f"  数据行: {data_count}")

            row_count = write_sheet(dst_wb, sheet_name, eng_name, all_rows, bid_name)
            print(f"  [成功] {row_count}行数据写入sheet '{sheet_name}'")
            success_count += 1

        except Exception as e:
            import traceback
            print(f"  [失败] {sheet_name}: {e}")
            traceback.print_exc()
            fail_count += 1

    doc.close()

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

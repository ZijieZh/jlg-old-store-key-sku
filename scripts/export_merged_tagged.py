# -*- coding: utf-8 -*-
"""
导出三维度合并打标明细文件
生成：老店重点SKU明细已打标.xlsx
"""
import pandas as pd
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, r'C:\AI\exes\milk-tag')
from core.classifier import MilkClassifier


def export_merged_tagged(file_path, sku_file_path, output_file_path, sheet_mapping):
    """
    导出三维度合并打标明细

    Args:
        file_path: 源数据Excel路径
        sku_file_path: 重点sku.xlsx路径
        output_file_path: 输出文件路径
        sheet_mapping: dict, 如 {'当期(26.5.1-5.12)': '26.5.1-26.5.12', ...}
    """
    # 读取三个sheet
    dfs = {}
    for period, sheet_name in sheet_mapping.items():
        dfs[period] = pd.read_excel(file_path, sheet_name=sheet_name, header=0)
        dfs[period].columns = dfs[period].columns.str.strip()
        dfs[period]['商品ID'] = dfs[period]['商品ID'].astype(str).str.strip()

    # 读取重点SKU
    sku_df = pd.read_excel(sku_file_path)
    key_skus = set(sku_df['重点商品ID'].astype(str).str.strip())

    # 商品智能打标（当期）
    classifier = MilkClassifier(rules_path=r'C:\AI\exes\milk-tag\奶粉打标规则.xlsx')
    df_current = dfs[list(sheet_mapping.keys())[0]].copy()
    df_current['是否为重点sku'] = df_current['商品ID'].apply(lambda x: '重点' if x in key_skus else '非重点')
    product_col = classifier.find_product_column(df_current)
    df_current = classifier.process_dataframe(df_current, product_col=product_col, brand_col=None)
    df_current = df_current.drop_duplicates(subset=['商品ID'], keep='first')

    # 打标映射到环比和同比
    tag_cols = ['系列_自动', '品牌_自动', '段位_自动', '规格_自动', '克重_自动', '罐数_自动',
                '总克重_自动', '厂商_自动', '类目_自动', '月龄_自动', '育龄_自动', '特殊成分_自动']
    tag_map = df_current.set_index('商品ID')[tag_cols].to_dict('index')

    for period in list(sheet_mapping.keys())[1:]:
        dfs[period] = dfs[period].drop_duplicates(subset=['商品ID'], keep='first')
        for col in tag_cols:
            dfs[period][col] = dfs[period]['商品ID'].map(lambda x: tag_map.get(x, {}).get(col, '未知'))
        dfs[period]['是否为重点sku'] = dfs[period]['商品ID'].apply(lambda x: '重点' if x in key_skus else '非重点')

    # 添加周期列并合并
    for period, df in dfs.items():
        df['数据周期'] = period

    all_cols = list(dfs[list(sheet_mapping.keys())[0]].columns)
    ordered_cols = ['数据周期'] + [c for c in all_cols if c != '数据周期']

    for period in dfs:
        dfs[period] = dfs[period][ordered_cols]

    merged_df = pd.concat(list(dfs.values()), ignore_index=True)

    # 写入Excel
    wb = Workbook()
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']

    ws = wb.create_sheet(title='重点SKU明细已打标')

    font_header = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    font_data = Font(name='微软雅黑', size=11, color='000000')
    fill_header = PatternFill(start_color='003366', end_color='003366', fill_type='solid')
    fill_alt = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))

    # 表头
    for col_idx, col_name in enumerate(merged_df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = thin_border

    # 数据
    for row_idx, row_data in enumerate(merged_df.values, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = font_data
            cell.alignment = align_center if isinstance(value, (int, float)) else align_left
            cell.border = thin_border
            if row_idx % 2 == 0:
                cell.fill = fill_alt

    # ID列文本格式
    for col_name in ['商品ID', '主商品ID']:
        if col_name in merged_df.columns:
            col_idx = list(merged_df.columns).index(col_name) + 1
            for row in range(2, len(merged_df) + 2):
                ws.cell(row=row, column=col_idx).number_format = '@'

    # 列宽
    for col_idx in range(1, len(merged_df.columns) + 1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = min(16, 50)

    ws.freeze_panes = 'A2'
    wb.save(output_file_path)
    print(f"合并打标明细已保存: {output_file_path}")
    return merged_df

import pandas as pd
import numpy as np
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter

sys.path.insert(0, r'C:\AI\exes\milk-tag')
from core.classifier import MilkClassifier

# ============================================================
# Step 1: 读取并合并数据
# ============================================================
file1 = r'C:\AAA\jlg\5.监测类\周会\0508老店 - 副本\数据源\【生意参谋平台】商品_全部_2026-02-01_2026-02-28.xls'
file2 = r'C:\AAA\jlg\5.监测类\周会\0508老店 - 副本\数据源\【生意参谋平台】商品_全部_2026-03-01_2026-03-31.xls'
key_sku_file = r'C:\AAA\jlg\5.监测类\周会\0508老店 - 副本\重点sku.xlsx'
output_file = r'C:\AAA\jlg\5.监测类\周会\0508老店 - 副本\老店重点SKU分析.xlsx'

print("Step 1: 读取数据...")
df1 = pd.read_excel(file1, header=4)
df2 = pd.read_excel(file2, header=4)
print(f"  2月数据: {df1.shape[0]} 行")
print(f"  3月数据: {df2.shape[0]} 行")

# 合并
df = pd.concat([df1, df2], ignore_index=True)
print(f"  合并后: {df.shape[0]} 行, {df.shape[1]} 列")

# ============================================================
# Step 2: 新增"是否为重点sku"列
# ============================================================
print("Step 2: 标记重点SKU...")
key_sku_df = pd.read_excel(key_sku_file)
key_sku_ids = set(key_sku_df['重点商品ID'].astype(str))
print(f"  重点SKU清单: {len(key_sku_ids)} 个")

# 在商品ID列后插入新列
id_col_idx = df.columns.get_loc('商品ID')
df.insert(id_col_idx + 1, '是否为重点sku', df['商品ID'].astype(str).apply(lambda x: '重点' if x in key_sku_ids else '非重点'))
print(f"  重点SKU: {(df['是否为重点sku'] == '重点').sum()} 个")

# ============================================================
# Step 3: 商品智能打标
# ============================================================
print("Step 3: 商品智能打标...")
rules_path = r'C:\AI\exes\milk-tag\奶粉打标规则.xlsx'
classifier = MilkClassifier(rules_path=rules_path)

product_col = classifier.find_product_column(df)
brand_col = classifier.find_brand_column(df)
print(f"  商品名称列: {product_col}")
print(f"  品牌列: {brand_col}")

df = classifier.process_dataframe(df, product_col=product_col, brand_col=brand_col)
print(f"  打标完成，新增 {len([c for c in df.columns if c.endswith('_自动')])} 个自动字段")

# ============================================================
# Step 4: 保存合并数据sheet
# ============================================================
print("Step 4: 保存合并数据...")

# 创建Excel writer
wb = Workbook()
wb.remove(wb.active)  # 删除默认sheet

# --- Sheet: 合并数据 ---
ws_data = wb.create_sheet("合并数据")

# 写入数据
for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
    for c_idx, value in enumerate(row, 1):
        cell = ws_data.cell(row=r_idx, column=c_idx, value=value)
        cell.font = Font(name='微软雅黑', size=11)
        if r_idx == 1:  # 表头
            cell.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='003366', end_color='003366', fill_type='solid')
        elif r_idx % 2 == 0:
            cell.fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

# ID列设为文本格式
for col_name in ['商品ID', '主商品ID']:
    if col_name in df.columns:
        col_idx = df.columns.get_loc(col_name) + 1
        for row in range(2, ws_data.max_row + 1):
            ws_data.cell(row=row, column=col_idx).number_format = '@'

# 列宽自动调整
for col_idx in range(1, ws_data.max_column + 1):
    col_letter = get_column_letter(col_idx)
    max_length = 0
    for row in range(1, min(ws_data.max_row + 1, 100)):  # 采样前100行
        cell_value = ws_data.cell(row=row, column=col_idx).value
        if cell_value:
            max_length = max(max_length, len(str(cell_value)))
    adjusted_width = min(max_length + 2, 50)
    ws_data.column_dimensions[col_letter].width = adjusted_width

# 冻结首行
ws_data.freeze_panes = 'A2'

print(f"  合并数据sheet完成: {ws_data.max_row} 行 x {ws_data.max_column} 列")

# ============================================================
# Step 5: 生成"老店重点SKU分析"sheet
# ============================================================
print("Step 5: 生成老店重点SKU分析...")

# 数据预处理：将数值列转换为数字
numeric_cols = ['商品访客数', '商品浏览量', '商品收藏人数', '商品加购件数', '商品加购人数',
                '下单买家数', '下单件数', '下单金额', '支付买家数', '支付件数', '支付金额',
                '支付新买家数', '支付老买家数', '老买家支付金额', '聚划算支付金额',
                '访客平均价值', '成功退款金额', '搜索引导访客数', '搜索引导支付买家数']

for col in numeric_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

# 百分比列转换
pct_cols = ['商品详情页跳出率', '下单转化率', '商品支付转化率', '搜索引导支付转化率', '结构化详情引导转化率', '结构化详情引导成交占比']
for col in pct_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col].astype(str).str.replace(',', '').str.replace('%', ''), errors='coerce').fillna(0) / 100

# 按月份拆分
df['月份'] = df['统计日期'].astype(str).str[:7]
month_old = '2026-02'
month_new = '2026-03'

df_old = df[df['月份'] == month_old].copy()
df_new = df[df['月份'] == month_new].copy()

print(f"  {month_old}: {len(df_old)} 行")
print(f"  {month_new}: {len(df_new)} 行")

# ---- 创建分析sheet ----
ws_analysis = wb.create_sheet("老店重点SKU分析")
row_cursor = 1

def write_title(ws, row, text, font_size=14, bold=True, fill_color='1F4E79'):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name='微软雅黑', size=font_size, bold=bold, color='FFFFFF')
    cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    cell.alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    return row + 1

def write_header_row(ws, row, headers):
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c_idx, value=h)
        cell.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='003366', end_color='003366', fill_type='solid')
        cell.alignment = Alignment(horizontal='center', vertical='center')
    return row + 1

def write_data_rows(ws, start_row, data_df, is_pct=None, highlight_cols=None):
    if data_df.empty:
        return start_row
    for r_idx, (_, row_data) in enumerate(data_df.iterrows(), start_row):
        for c_idx, value in enumerate(row_data.values, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.font = Font(name='微软雅黑', size=11)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            if r_idx % 2 == 0:
                cell.fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
            if is_pct and c_idx in is_pct:
                cell.number_format = '0.00%'
    return start_row + len(data_df)

def write_summary(ws, row, text):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name='微软雅黑', size=11, italic=True)
    cell.fill = PatternFill(start_color='FFF8DC', end_color='FFF8DC', fill_type='solid')
    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    return row + 1

# ===== 大标题 =====
row_cursor = write_title(ws_analysis, row_cursor, "金领冠老店重点SKU运营分析", font_size=16)
row_cursor = write_title(ws_analysis, row_cursor, f"数据周期：{month_old} vs {month_new}", font_size=11, fill_color='2E5C8A')
row_cursor += 1

# ===== 汇总总结 =====
# 计算核心指标
df_key_old = df_old[df_old['是否为重点sku'] == '重点']
df_key_new = df_new[df_new['是否为重点sku'] == '重点']

total_uv_old = df_old['商品访客数'].sum()
total_uv_new = df_new['商品访客数'].sum()
key_uv_old = df_key_old['商品访客数'].sum()
key_uv_new = df_key_new['商品访客数'].sum()
key_uv_pct_old = key_uv_old / total_uv_old * 100 if total_uv_old > 0 else 0
key_uv_pct_new = key_uv_new / total_uv_new * 100 if total_uv_new > 0 else 0

total_gmv_old = df_old['支付金额'].sum()
total_gmv_new = df_new['支付金额'].sum()
key_gmv_old = df_key_old['支付金额'].sum()
key_gmv_new = df_key_new['支付金额'].sum()
key_gmv_pct_old = key_gmv_old / total_gmv_old * 100 if total_gmv_old > 0 else 0
key_gmv_pct_new = key_gmv_new / total_gmv_new * 100 if total_gmv_new > 0 else 0

# 30个重点SKU的GMV变化
key_skus_old = set(df_key_old['商品ID'].astype(str).unique())
key_skus_new = set(df_key_new['商品ID'].astype(str).unique())
all_key_skus = key_skus_old | key_skus_new

# 计算每个重点SKU的GMV
sku_gmv_old = df_key_old.groupby('商品ID')['支付金额'].sum().to_dict()
sku_gmv_new = df_key_new.groupby('商品ID')['支付金额'].sum().to_dict()

gmv_up = 0
gmv_down = 0
for sku in all_key_skus:
    old_val = sku_gmv_old.get(sku, 0)
    new_val = sku_gmv_new.get(sku, 0)
    if new_val > old_val:
        gmv_up += 1
    elif new_val < old_val:
        gmv_down += 1

# 转化率变化
key_cvr_old = df_key_old['商品支付转化率'].mean() * 100 if len(df_key_old) > 0 else 0
key_cvr_new = df_key_new['商品支付转化率'].mean() * 100 if len(df_key_new) > 0 else 0

# 退款率
key_refund_old = (df_key_old['成功退款金额'].sum() / df_key_old['支付金额'].sum() * 100) if df_key_old['支付金额'].sum() > 0 else 0
key_refund_new = (df_key_new['成功退款金额'].sum() / df_key_new['支付金额'].sum() * 100) if df_key_new['支付金额'].sum() > 0 else 0
avg_refund = (key_refund_old + key_refund_new) / 2

# 新客占比
key_new_buyer_old = df_key_old['支付新买家数'].sum()
key_total_buyer_old = df_key_old['支付买家数'].sum()
key_new_pct_old = key_new_buyer_old / key_total_buyer_old * 100 if key_total_buyer_old > 0 else 0

key_new_buyer_new = df_key_new['支付新买家数'].sum()
key_total_buyer_new = df_key_new['支付买家数'].sum()
key_new_pct_new = key_new_buyer_new / key_total_buyer_new * 100 if key_total_buyer_new > 0 else 0

summary_text = (
    f"【汇总总结】重点SKU UV占比{key_uv_pct_new:.2f}%（环比{key_uv_pct_new - key_uv_pct_old:+.2f}pct），"
    f"GMV占比{key_gmv_pct_new:.2f}%（环比{key_gmv_pct_new - key_gmv_pct_old:+.2f}pct）。"
    f"30个重点SKU中GMV上涨{gmv_up}个、下跌{gmv_down}个。"
    f"平均转化率{key_cvr_new:.2f}%（环比{key_cvr_new - key_cvr_old:+.2f}pct）。"
    f"平均退款率{avg_refund:.2f}%。新客占比{key_new_pct_new:.2f}%（环比{key_new_pct_new - key_new_pct_old:+.2f}pct）。"
)
row_cursor = write_summary(ws_analysis, row_cursor, summary_text)
row_cursor += 1

# ===== 板块一：重点SKU占店铺整体比例 =====
row_cursor = write_title(ws_analysis, row_cursor, "一、重点SKU占店铺整体比例")

headers1 = ['指标', '2月数值', '2月占比', '3月数值', '3月占比', '占比变化(pct)', '环比变化']
row_cursor = write_header_row(ws_analysis, row_cursor, headers1)

# 计算指标
metrics = {
    'UV': ('商品访客数', False),
    'GMV': ('支付金额', False),
    '件数': ('支付件数', False),
    '买家数': ('支付买家数', False),
    '转化率': ('商品支付转化率', True),
    'UV价值': ('访客平均价值', False),
}

rows1 = []
for name, (col, is_pct) in metrics.items():
    total_old = df_old[col].sum() if not is_pct else df_old[col].mean()
    total_new = df_new[col].sum() if not is_pct else df_new[col].mean()
    key_old = df_key_old[col].sum() if not is_pct else df_key_old[col].mean()
    key_new = df_key_new[col].sum() if not is_pct else df_key_new[col].mean()

    pct_old = key_old / total_old * 100 if total_old > 0 else 0
    pct_new = key_new / total_new * 100 if total_new > 0 else 0
    pct_change = pct_new - pct_old

    if is_pct:
        val_old = key_old * 100
        val_new = key_new * 100
        change = val_new - val_old
    else:
        val_old = key_old
        val_new = key_new
        change = round((key_new - key_old) / key_old * 100, 2) if key_old > 0 else 0

    rows1.append({
        '指标': name,
        '2月数值': round(val_old, 2),
        '2月占比': round(pct_old, 2),
        '3月数值': round(val_new, 2),
        '3月占比': round(pct_new, 2),
        '占比变化(pct)': round(pct_change, 2),
        '环比变化': f"{change:+.2f}%" if is_pct else f"{change:+.2f}%",
    })

df_rows1 = pd.DataFrame(rows1)
row_cursor = write_data_rows(ws_analysis, row_cursor, df_rows1)
row_cursor += 1

# 小结
row_cursor = write_summary(ws_analysis, row_cursor, f"【小结】重点SKU在店铺中GMV占比{key_gmv_pct_new:.2f}%（{key_gmv_pct_new - key_gmv_pct_old:+.2f}pct），UV占比{key_uv_pct_new:.2f}%（{key_uv_pct_new - key_uv_pct_old:+.2f}pct）。")
row_cursor += 1

print("  板块一完成")

# ===== 板块二：重点SKU占各自系列比例 =====
row_cursor = write_title(ws_analysis, row_cursor, "二、重点SKU占各自系列比例（仅展示有重点SKU的系列）")

headers2 = ['系列', '2月系列GMV', '2月重点SKU GMV', '2月占比', '3月系列GMV', '3月重点SKU GMV', '3月占比', '占比变化(pct)', 'GMV环比']
row_cursor = write_header_row(ws_analysis, row_cursor, headers2)

# 只取有重点SKU的系列
df_key = df[df['是否为重点sku'] == '重点'].copy()
series_with_key = df_key['系列_自动'].dropna().unique()

rows2 = []
for series in sorted(series_with_key):
    if pd.isna(series) or series == '':
        continue
    series_old = df_old[df_old['系列_自动'] == series]
    series_new = df_new[df_new['系列_自动'] == series]
    key_series_old = series_old[series_old['是否为重点sku'] == '重点']
    key_series_new = series_new[series_new['是否为重点sku'] == '重点']

    gmv_series_old = series_old['支付金额'].sum()
    gmv_series_new = series_new['支付金额'].sum()
    gmv_key_old = key_series_old['支付金额'].sum()
    gmv_key_new = key_series_new['支付金额'].sum()

    if gmv_series_old == 0 and gmv_series_new == 0:
        continue

    pct_old = gmv_key_old / gmv_series_old * 100 if gmv_series_old > 0 else 0
    pct_new = gmv_key_new / gmv_series_new * 100 if gmv_series_new > 0 else 0
    gmv_change = round((gmv_series_new - gmv_series_old) / gmv_series_old * 100, 2) if gmv_series_old > 0 else 0

    rows2.append({
        '系列': series,
        '2月系列GMV': round(gmv_series_old, 2),
        '2月重点SKU GMV': round(gmv_key_old, 2),
        '2月占比': round(pct_old, 2),
        '3月系列GMV': round(gmv_series_new, 2),
        '3月重点SKU GMV': round(gmv_key_new, 2),
        '3月占比': round(pct_new, 2),
        '占比变化(pct)': round(pct_new - pct_old, 2),
        'GMV环比': f"{gmv_change:+.2f}%",
    })

# 按3月GMV排序
df_rows2 = pd.DataFrame(rows2).sort_values('3月系列GMV', ascending=False).reset_index(drop=True)
row_cursor = write_data_rows(ws_analysis, row_cursor, df_rows2)
row_cursor += 1

# 小结
if not df_rows2.empty:
    top_series = df_rows2.iloc[0]['系列']
    top_pct = df_rows2.iloc[0]['3月占比']
    row_cursor = write_summary(ws_analysis, row_cursor, f"【小结】{top_series}系列重点SKU占比最高（{top_pct:.2f}%），共{len(df_rows2)}个系列有重点SKU覆盖。")
else:
    row_cursor = write_summary(ws_analysis, row_cursor, "【小结】无系列数据。")
row_cursor += 1

print("  板块二完成")

# ===== 板块三：重点SKU明细及环比表现 =====
row_cursor = write_title(ws_analysis, row_cursor, "三、重点SKU明细及环比表现")

headers3 = ['商品ID', '商品名称', '系列', '段位', '2月GMV', '3月GMV', 'GMV环比', '2月转化率', '3月转化率', '转化率变化(pct)']
row_cursor = write_header_row(ws_analysis, row_cursor, headers3)

# 合并两个月份的重点SKU数据
key_merge = []
for sku in all_key_skus:
    old_data = df_key_old[df_key_old['商品ID'].astype(str) == sku]
    new_data = df_key_new[df_key_new['商品ID'].astype(str) == sku]

    sku_name = old_data['商品名称'].iloc[0] if len(old_data) > 0 else (new_data['商品名称'].iloc[0] if len(new_data) > 0 else '')
    series = old_data['系列_自动'].iloc[0] if len(old_data) > 0 else (new_data['系列_自动'].iloc[0] if len(new_data) > 0 else '')
    duan = old_data['段位_自动'].iloc[0] if len(old_data) > 0 else (new_data['段位_自动'].iloc[0] if len(new_data) > 0 else '')

    gmv_old = old_data['支付金额'].sum()
    gmv_new = new_data['支付金额'].sum()
    gmv_change = round((gmv_new - gmv_old) / gmv_old * 100, 2) if gmv_old > 0 else (999 if gmv_new > 0 else 0)

    cvr_old = old_data['商品支付转化率'].mean() * 100 if len(old_data) > 0 else 0
    cvr_new = new_data['商品支付转化率'].mean() * 100 if len(new_data) > 0 else 0

    key_merge.append({
        '商品ID': sku,
        '商品名称': sku_name,
        '系列': series,
        '段位': duan,
        '2月GMV': round(gmv_old, 2),
        '3月GMV': round(gmv_new, 2),
        'GMV环比': f"{gmv_change:+.2f}%",
        '2月转化率': round(cvr_old, 2),
        '3月转化率': round(cvr_new, 2),
        '转化率变化(pct)': round(cvr_new - cvr_old, 2),
    })

df_rows3 = pd.DataFrame(key_merge).sort_values('3月GMV', ascending=False).reset_index(drop=True)
row_cursor = write_data_rows(ws_analysis, row_cursor, df_rows3)
row_cursor += 1

# 小结
cvr_up = (df_rows3['转化率变化(pct)'] > 0).sum()
cvr_down = (df_rows3['转化率变化(pct)'] < 0).sum()
row_cursor = write_summary(ws_analysis, row_cursor, f"【小结】{len(df_rows3)}个重点SKU中，GMV上涨{gmv_up}个、下跌{gmv_down}个；转化率上涨{cvr_up}个、下跌{cvr_down}个。")
row_cursor += 1

print("  板块三完成")

# ===== 板块四：核心结论 =====
row_cursor = write_title(ws_analysis, row_cursor, "四、核心结论")

conclusions = [
    f"1. 重点SKU UV占比{key_uv_pct_new:.2f}%（{key_uv_pct_new - key_uv_pct_old:+.2f}pct），流量聚焦度{'提升' if key_uv_pct_new > key_uv_pct_old else '下降'}。",
    f"2. 重点SKU GMV占比{key_gmv_pct_new:.2f}%（{key_gmv_pct_new - key_gmv_pct_old:+.2f}pct），销售贡献{'增强' if key_gmv_pct_new > key_gmv_pct_old else '减弱'}。",
    f"3. {gmv_up}个重点SKU GMV环比上涨，{gmv_down}个下跌，{'涨多跌少' if gmv_up > gmv_down else '跌多涨少'}。",
    f"4. 转化率{cvr_up}涨{cvr_down}跌，平均转化率{key_cvr_new:.2f}%（{key_cvr_new - key_cvr_old:+.2f}pct）。",
    f"5. 平均退款率{avg_refund:.2f}%，需关注售后体验。",
    f"6. 新客占比{key_new_pct_new:.2f}%（{key_new_pct_new - key_new_pct_old:+.2f}pct），{'新客获取增强' if key_new_pct_new > key_new_pct_old else '需加强新客拉新'}。",
    f"7. 重点SKU在{len(df_rows2)}个系列中有分布，头部系列集中度高。",
    f"8. 整体GMV环比{round((total_gmv_new - total_gmv_old) / total_gmv_old * 100, 2):+.2f}%，重点SKU表现{'优于' if (key_gmv_new/key_gmv_old if key_gmv_old > 0 else 1) > (total_gmv_new/total_gmv_old if total_gmv_old > 0 else 1) else '劣于'}大盘。",
]

for conclusion in conclusions:
    cell = ws_analysis.cell(row=row_cursor, column=1, value=conclusion)
    cell.font = Font(name='微软雅黑', size=11)
    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws_analysis.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=10)
    row_cursor += 1

row_cursor += 1
print("  板块四完成")

# ===== 板块五：策略建议 =====
row_cursor = write_title(ws_analysis, row_cursor, "五、策略建议")

strategies = [
    "【P0-紧急】对GMV下跌的重点SKU逐一诊断，排查流量、价格、评价等核心因素，7日内出具整改方案。",
    "【P0-紧急】转化率低于大盘的重点SKU立即优化详情页和促销机制，A/B测试主图和卖点文案。",
    "【P1-重要】加大重点SKU的搜索和推荐流量投入，UV占比目标提升至50%以上。",
    "【P1-重要】针对退款率高的SKU分析退货原因，优化产品描述和物流体验。",
    "【P2-跟进】拓展重点SKU的新客获取渠道，通过内容种草和试用装降低首购门槛。",
    "【P2-跟进】建立重点SKU周报监控机制，追踪GMV/UV/转化率/退款率四项核心指标。",
]

for strategy in strategies:
    cell = ws_analysis.cell(row=row_cursor, column=1, value=strategy)
    cell.font = Font(name='微软雅黑', size=11)
    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws_analysis.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=10)
    row_cursor += 1

row_cursor += 1
print("  板块五完成")

# ===== 板块六：段位结构分析 =====
row_cursor = write_title(ws_analysis, row_cursor, "六、段位结构分析")

headers6 = ['段位', '2月GMV', '2月占比', '3月GMV', '3月占比', '占比变化(pct)', '2月转化率', '3月转化率', '转化率变化(pct)', '退款率']
row_cursor = write_header_row(ws_analysis, row_cursor, headers6)

rows6 = []
for duan in sorted(df_key['段位_自动'].dropna().unique()):
    if pd.isna(duan) or duan == '':
        continue
    old_data = df_key_old[df_key_old['段位_自动'] == duan]
    new_data = df_key_new[df_key_new['段位_自动'] == duan]

    gmv_old = old_data['支付金额'].sum()
    gmv_new = new_data['支付金额'].sum()
    cvr_old = old_data['商品支付转化率'].mean() * 100 if len(old_data) > 0 else 0
    cvr_new = new_data['商品支付转化率'].mean() * 100 if len(new_data) > 0 else 0
    refund = (new_data['成功退款金额'].sum() / new_data['支付金额'].sum() * 100) if new_data['支付金额'].sum() > 0 else 0

    gmv_pct_old = gmv_old / key_gmv_old * 100 if key_gmv_old > 0 else 0
    gmv_pct_new = gmv_new / key_gmv_new * 100 if key_gmv_new > 0 else 0

    rows6.append({
        '段位': duan,
        '2月GMV': round(gmv_old, 2),
        '2月占比': round(gmv_pct_old, 2),
        '3月GMV': round(gmv_new, 2),
        '3月占比': round(gmv_pct_new, 2),
        '占比变化(pct)': round(gmv_pct_new - gmv_pct_old, 2),
        '2月转化率': round(cvr_old, 2),
        '3月转化率': round(cvr_new, 2),
        '转化率变化(pct)': round(cvr_new - cvr_old, 2),
        '退款率': round(refund, 2),
    })

df_rows6 = pd.DataFrame(rows6).sort_values('3月GMV', ascending=False).reset_index(drop=True)
row_cursor = write_data_rows(ws_analysis, row_cursor, df_rows6)
row_cursor += 1

# 小结
if not df_rows6.empty:
    top_duan = df_rows6.iloc[0]['段位']
    top_duan_pct = df_rows6.iloc[0]['3月占比']
    row_cursor = write_summary(ws_analysis, row_cursor, f"【小结】{top_duan}段位GMV占比最高（{top_duan_pct:.2f}%），是重点SKU的核心销售段位。")
else:
    row_cursor = write_summary(ws_analysis, row_cursor, "【小结】无段位数据。")
row_cursor += 1

print("  板块六完成")

# ===== 板块七：规格结构分析 =====
row_cursor = write_title(ws_analysis, row_cursor, "七、规格结构分析")

headers7 = ['规格', '2月GMV', '2月占比', '3月GMV', '3月占比', '占比变化(pct)', '2月转化率', '3月转化率', '转化率变化(pct)', '件单价']
row_cursor = write_header_row(ws_analysis, row_cursor, headers7)

rows7 = []
for spec in sorted(df_key['规格_自动'].dropna().unique()):
    if pd.isna(spec) or spec == '':
        continue
    old_data = df_key_old[df_key_old['规格_自动'] == spec]
    new_data = df_key_new[df_key_new['规格_自动'] == spec]

    gmv_old = old_data['支付金额'].sum()
    gmv_new = new_data['支付金额'].sum()
    cvr_old = old_data['商品支付转化率'].mean() * 100 if len(old_data) > 0 else 0
    cvr_new = new_data['商品支付转化率'].mean() * 100 if len(new_data) > 0 else 0
    jian_old = gmv_old / old_data['支付件数'].sum() if old_data['支付件数'].sum() > 0 else 0
    jian_new = gmv_new / new_data['支付件数'].sum() if new_data['支付件数'].sum() > 0 else 0

    gmv_pct_old = gmv_old / key_gmv_old * 100 if key_gmv_old > 0 else 0
    gmv_pct_new = gmv_new / key_gmv_new * 100 if key_gmv_new > 0 else 0

    rows7.append({
        '规格': spec,
        '2月GMV': round(gmv_old, 2),
        '2月占比': round(gmv_pct_old, 2),
        '3月GMV': round(gmv_new, 2),
        '3月占比': round(gmv_pct_new, 2),
        '占比变化(pct)': round(gmv_pct_new - gmv_pct_old, 2),
        '2月转化率': round(cvr_old, 2),
        '3月转化率': round(cvr_new, 2),
        '转化率变化(pct)': round(cvr_new - cvr_old, 2),
        '件单价': round(jian_new, 2),
    })

df_rows7 = pd.DataFrame(rows7).sort_values('3月GMV', ascending=False).reset_index(drop=True)
row_cursor = write_data_rows(ws_analysis, row_cursor, df_rows7)
row_cursor += 1

# 小结
if not df_rows7.empty:
    top_spec = df_rows7.iloc[0]['规格']
    top_spec_pct = df_rows7.iloc[0]['3月占比']
    row_cursor = write_summary(ws_analysis, row_cursor, f"【小结】{top_spec}规格GMV占比最高（{top_spec_pct:.2f}%），是重点SKU的主力规格。")
else:
    row_cursor = write_summary(ws_analysis, row_cursor, "【小结】无规格数据。")
row_cursor += 1

print("  板块七完成")

# ===== 列宽调整 =====
for col_idx in range(1, 11):
    col_letter = get_column_letter(col_idx)
    max_length = 0
    for row in range(1, min(row_cursor, 50)):
        cell_value = ws_analysis.cell(row=row, column=col_idx).value
        if cell_value:
            max_length = max(max_length, len(str(cell_value)))
    adjusted_width = min(max_length + 2, 60)
    ws_analysis.column_dimensions[col_letter].width = adjusted_width

# 冻结首行
ws_analysis.freeze_panes = 'A2'

# ============================================================
# 保存文件
# ============================================================
print("Step 6: 保存文件...")
wb.save(output_file)
print(f"  输出文件: {output_file}")
print("\n===== 分析完成 =====")

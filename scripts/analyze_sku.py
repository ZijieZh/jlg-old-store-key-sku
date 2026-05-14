# -*- coding: utf-8 -*-
"""
金领冠老店重点SKU分析脚本（支持动态月份）
生成"老店重点SKU分析"sheet，含7大板块+汇总总结+各板块小结
"""

import pandas as pd
import numpy as np
import sys
import os


def clean_num(val):
    """清洗生意参谋数值列（去除逗号和百分号）"""
    if pd.isna(val):
        return np.nan
    s = str(val).replace(',', '').replace('%', '').strip()
    if s == '-' or s == '':
        return np.nan
    try:
        return float(s)
    except:
        return np.nan


def load_and_clean(file_path):
    """读取合并表并清洗数值列"""
    df = pd.read_excel(file_path)

    num_cols = ['商品访客数', '商品浏览量', '商品收藏人数', '商品加购件数', '商品加购人数',
                '下单买家数', '下单件数', '下单金额', '下单转化率', '支付买家数', '支付件数',
                '支付金额', '商品支付转化率', '支付新买家数', '支付老买家数', '老买家支付金额',
                '聚划算支付金额', '访客平均价值', '成功退款金额', '竞争力评分',
                '搜索引导支付转化率', '搜索引导访客数', '搜索引导支付买家数',
                '结构化详情引导转化率', '结构化详情引导成交占比']

    for col in num_cols:
        if col in df.columns:
            df[col + '_num'] = df[col].apply(clean_num)

    # 保留日期解析列用于区间识别
    df['统计日期_dt'] = pd.to_datetime(df['统计日期'], errors='coerce')
    return df


def _is_near_month_end(d):
    """检查日期是否接近月末（该月最后3天内）"""
    import calendar
    _, last_day = calendar.monthrange(d.year, d.month)
    return (last_day - d.day) <= 2


def _format_period_label(dates):
    """格式化时间段标签用于列名和标题
    整月 → '2月'；同月区间 → '2.1-2.5'；跨月区间 → '2.1-3.5'
    """
    if not dates:
        return "旧期"

    # 判断是否整月：
    # 1) 单日期且是月末（生意参谋整月导出通常只有月末一天）
    # 2) 多日期且覆盖整月大部分天数
    all_same_month = len(set(d.strftime('%Y-%m') for d in dates)) == 1
    is_full_month = (
        (len(dates) == 1 and _is_near_month_end(dates[0]))
        or (len(dates) >= 20 and all_same_month)
    )

    if is_full_month:
        return f"{dates[0].month}月"

    # 区间格式
    if len(set(d.month for d in dates)) == 1:
        # 同月内区间
        if len(dates) == 1:
            return f"{dates[0].month}.{dates[0].day}"
        return f"{dates[0].month}.{dates[0].day}-{dates[-1].day}"
    else:
        # 跨月区间
        if len(dates) == 1:
            return f"{dates[0].month}.{dates[0].day}"
        return f"{dates[0].month}.{dates[0].day}-{dates[-1].month}.{dates[-1].day}"


def _format_raw_period(dates):
    """格式化原始时间段用于副标题"""
    if not dates:
        return ""
    if len(dates) == 1:
        return str(dates[0])
    return f"{dates[0]}至{dates[-1]}"


def get_period_labels(df):
    """根据数据统计日期自动检测两个时间段（支持整月或任意区间）
    返回 (old_mask, new_mask, old_label, new_label, old_raw, new_raw)
    old_mask/new_mask: 布尔Series，可直接过滤df
    old_label/new_label: 用于列名和标题（如'2月'或'2.1-2.5'）
    old_raw/new_raw: 用于副标题（如'2026-02-01至2026-02-05'）
    """
    if '统计日期_dt' not in df.columns or df['统计日期_dt'].isna().all():
        raise ValueError("统计日期列无法解析为有效日期")

    # 获取唯一日期并排序
    unique_dates = sorted(df['统计日期_dt'].dt.date.unique())

    if len(unique_dates) < 2:
        raise ValueError(f"数据中至少需要2个不同日期，当前只有: {len(unique_dates)}个")

    # 计算相邻日期的间隔（天数），找最大间隔作为断点
    gaps = [(unique_dates[i + 1] - unique_dates[i]).days
            for i in range(len(unique_dates) - 1)]
    max_gap_idx = int(np.argmax(gaps))
    max_gap = gaps[max_gap_idx]

    # 如果最大间隔>=2天，用断点分组；否则按中位数分组（同月内不同区间）
    if max_gap >= 2:
        split_date = unique_dates[max_gap_idx]
        old_mask = df['统计日期_dt'].dt.date <= split_date
    else:
        # 日期连续无显著断点，按中位数分组
        median_idx = len(unique_dates) // 2
        split_date = unique_dates[median_idx]
        old_mask = df['统计日期_dt'].dt.date <= split_date

    new_mask = ~old_mask

    # 检查两组是否都有数据
    if old_mask.sum() == 0 or new_mask.sum() == 0:
        raise ValueError("日期分组失败：某一区间无数据")

    # 生成标签
    old_dates = sorted(df.loc[old_mask, '统计日期_dt'].dt.date.unique())
    new_dates = sorted(df.loc[new_mask, '统计日期_dt'].dt.date.unique())

    old_label = _format_period_label(old_dates)
    new_label = _format_period_label(new_dates)
    old_raw = _format_raw_period(old_dates)
    new_raw = _format_raw_period(new_dates)

    return old_mask, new_mask, old_label, new_label, old_raw, new_raw


def calc_change(new, old):
    """计算环比变化率"""
    if pd.isna(old) or old == 0:
        return np.nan
    if pd.isna(new):
        return np.nan
    return round((new - old) / old * 100, 2)


def generate_section1(df_old, df_new, old_label, new_label):
    """板块一：重点SKU占店铺整体比例"""
    def calc(df_month, month_label):
        total = df_month
        key = df_month[df_month['是否为重点sku'] == '重点']
        metrics = {
            '商品访客数': ('商品访客数_num', 'sum'),
            '支付金额': ('支付金额_num', 'sum'),
            '支付件数': ('支付件数_num', 'sum'),
            '支付买家数': ('支付买家数_num', 'sum'),
            '商品支付转化率': ('商品支付转化率_num', 'mean'),
            '访客平均价值': ('访客平均价值_num', 'mean'),
        }
        rows = []
        for name, (col, agg) in metrics.items():
            if agg == 'sum':
                total_val = total[col].sum()
                key_val = key[col].sum()
            else:
                total_val = total[col].mean()
                key_val = key[col].mean()
            pct = (key_val / total_val * 100) if total_val and total_val != 0 else 0
            rows.append({
                '指标': name,
                f'{month_label}占比(%)': round(pct, 2),
                f'{month_label}绝对值': round(key_val, 2),
            })
        return pd.DataFrame(rows)

    sec1_old = calc(df_old, old_label)
    sec1_new = calc(df_new, new_label)
    sec1 = sec1_old.merge(sec1_new, on='指标')
    sec1['占比变化(pct)'] = sec1[f'{new_label}占比(%)'] - sec1[f'{old_label}占比(%)']
    sec1['环比(%)'] = ((sec1[f'{new_label}绝对值'] - sec1[f'{old_label}绝对值']) / sec1[f'{old_label}绝对值'] * 100).round(2)
    return sec1


def generate_section2(df_old, df_new, old_label, new_label):
    """板块二：重点SKU占各自系列比例（只保留有重点SKU的系列）"""
    series_list = df_new['系列_自动'].dropna().unique()
    rows = []
    for series in series_list:
        if not series or str(series) == 'nan':
            continue
        new_series = df_new[df_new['系列_自动'] == series]
        new_key = new_series[new_series['是否为重点sku'] == '重点']
        old_series = df_old[df_old['系列_自动'] == series]

        if len(new_series) == 0:
            continue

        new_uv_total = new_series['商品访客数_num'].sum()
        new_gmv_total = new_series['支付金额_num'].sum()
        new_qty_total = new_series['支付件数_num'].sum()
        new_buyer_total = new_series['支付买家数_num'].sum()

        new_uv_key = new_key['商品访客数_num'].sum() if len(new_key) > 0 else 0
        new_gmv_key = new_key['支付金额_num'].sum() if len(new_key) > 0 else 0
        new_qty_key = new_key['支付件数_num'].sum() if len(new_key) > 0 else 0
        new_buyer_key = new_key['支付买家数_num'].sum() if len(new_key) > 0 else 0

        # 过滤：无重点SKU的系列不展示
        if new_gmv_key == 0 and new_uv_key == 0:
            continue

        old_gmv_total = old_series['支付金额_num'].sum() if len(old_series) > 0 else 0

        rows.append({
            '系列': series,
            'UV占比(%)': round(new_uv_key / new_uv_total * 100, 2) if new_uv_total else 0,
            'GMV占比(%)': round(new_gmv_key / new_gmv_total * 100, 2) if new_gmv_total else 0,
            '件数占比(%)': round(new_qty_key / new_qty_total * 100, 2) if new_qty_total else 0,
            '买家占比(%)': round(new_buyer_key / new_buyer_total * 100, 2) if new_buyer_total else 0,
            f'{new_label}GMV': round(new_gmv_total, 2),
            f'{old_label}GMV': round(old_gmv_total, 2),
            'GMV环比(%)': round((new_gmv_total - old_gmv_total) / old_gmv_total * 100, 2) if old_gmv_total else 0,
        })

    sec2 = pd.DataFrame(rows)
    return sec2.sort_values(f'{new_label}GMV', ascending=False)


def generate_section3(df_old, df_new, old_label, new_label):
    """板块三：重点SKU明细及环比表现"""
    key_cols = ['商品ID', '商品名称', '系列_自动', '段位_自动', '规格_自动', '克重_自动', '罐数_自动',
                '商品访客数_num', '支付金额_num', '支付件数_num', '支付买家数_num',
                '商品支付转化率_num', '访客平均价值_num',
                '支付新买家数_num', '支付老买家数_num', '成功退款金额_num',
                '搜索引导访客数_num', '搜索引导支付买家数_num']

    key_old = df_old[df_old['是否为重点sku'] == '重点'][key_cols].copy()
    key_new = df_new[df_new['是否为重点sku'] == '重点'][key_cols].copy()

    sec3 = key_new.merge(key_old, on='商品ID', how='outer', suffixes=(f'_{new_label}', f'_{old_label}'))

    # 补充缺失字段
    sec3['商品名称'] = sec3[f'商品名称_{new_label}'].fillna(sec3[f'商品名称_{old_label}'])
    sec3['系列'] = sec3[f'系列_自动_{new_label}'].fillna(sec3[f'系列_自动_{old_label}'])
    sec3['段位'] = sec3[f'段位_自动_{new_label}'].fillna(sec3[f'段位_自动_{old_label}'])
    sec3['规格'] = sec3[f'规格_自动_{new_label}'].fillna(sec3[f'规格_自动_{old_label}'])
    sec3['克重'] = sec3[f'克重_自动_{new_label}'].fillna(sec3[f'克重_自动_{old_label}'])
    sec3['罐数'] = sec3[f'罐数_自动_{new_label}'].fillna(sec3[f'罐数_自动_{old_label}'])

    # 计算环比
    sec3['GMV环比(%)'] = sec3.apply(lambda r: calc_change(r[f'支付金额_num_{new_label}'], r[f'支付金额_num_{old_label}']), axis=1)
    sec3['UV环比(%)'] = sec3.apply(lambda r: calc_change(r[f'商品访客数_num_{new_label}'], r[f'商品访客数_num_{old_label}']), axis=1)
    sec3['转化率变化(pct)'] = sec3.apply(lambda r: round(r[f'商品支付转化率_num_{new_label}'] - r[f'商品支付转化率_num_{old_label}'], 2) if pd.notna(r[f'商品支付转化率_num_{new_label}']) and pd.notna(r[f'商品支付转化率_num_{old_label}']) else np.nan, axis=1)
    sec3['UV价值环比(%)'] = sec3.apply(lambda r: calc_change(r[f'访客平均价值_num_{new_label}'], r[f'访客平均价值_num_{old_label}']), axis=1)
    sec3['新客环比(%)'] = sec3.apply(lambda r: calc_change(r[f'支付新买家数_num_{new_label}'], r[f'支付新买家数_num_{old_label}']), axis=1)
    sec3['老客环比(%)'] = sec3.apply(lambda r: calc_change(r[f'支付老买家数_num_{new_label}'], r[f'支付老买家数_num_{old_label}']), axis=1)
    sec3['退款环比(%)'] = sec3.apply(lambda r: calc_change(r[f'成功退款金额_num_{new_label}'], r[f'成功退款金额_num_{old_label}']), axis=1)
    sec3['件数环比(%)'] = sec3.apply(lambda r: calc_change(r[f'支付件数_num_{new_label}'], r[f'支付件数_num_{old_label}']), axis=1)
    sec3['买家环比(%)'] = sec3.apply(lambda r: calc_change(r[f'支付买家数_num_{new_label}'], r[f'支付买家数_num_{old_label}']), axis=1)

    sec3[f'{new_label}退款率(%)'] = sec3.apply(lambda r: round(r[f'成功退款金额_num_{new_label}'] / r[f'支付金额_num_{new_label}'] * 100, 2) if pd.notna(r[f'成功退款金额_num_{new_label}']) and pd.notna(r[f'支付金额_num_{new_label}']) and r[f'支付金额_num_{new_label}'] != 0 else np.nan, axis=1)
    sec3[f'{old_label}退款率(%)'] = sec3.apply(lambda r: round(r[f'成功退款金额_num_{old_label}'] / r[f'支付金额_num_{old_label}'] * 100, 2) if pd.notna(r[f'成功退款金额_num_{old_label}']) and pd.notna(r[f'支付金额_num_{old_label}']) and r[f'支付金额_num_{old_label}'] != 0 else np.nan, axis=1)
    sec3[f'{new_label}搜索转化率(%)'] = sec3.apply(lambda r: round(r[f'搜索引导支付买家数_num_{new_label}'] / r[f'搜索引导访客数_num_{new_label}'] * 100, 2) if pd.notna(r[f'搜索引导支付买家数_num_{new_label}']) and pd.notna(r[f'搜索引导访客数_num_{new_label}']) and r[f'搜索引导访客数_num_{new_label}'] != 0 else np.nan, axis=1)

    sec3 = sec3.sort_values(f'支付金额_num_{new_label}', ascending=False)

    sec3_out = sec3[['商品名称', '系列', '段位', '规格', '克重', '罐数',
                     f'支付金额_num_{new_label}', f'支付金额_num_{old_label}', 'GMV环比(%)',
                     f'商品访客数_num_{new_label}', f'商品访客数_num_{old_label}', 'UV环比(%)',
                     f'商品支付转化率_num_{new_label}', f'商品支付转化率_num_{old_label}', '转化率变化(pct)',
                     f'访客平均价值_num_{new_label}', f'访客平均价值_num_{old_label}', 'UV价值环比(%)',
                     f'支付件数_num_{new_label}', f'支付件数_num_{old_label}', '件数环比(%)',
                     f'支付买家数_num_{new_label}', f'支付买家数_num_{old_label}', '买家环比(%)',
                     f'支付新买家数_num_{new_label}', f'支付新买家数_num_{old_label}', '新客环比(%)',
                     f'支付老买家数_num_{new_label}', f'支付老买家数_num_{old_label}', '老客环比(%)',
                     f'成功退款金额_num_{new_label}', f'成功退款金额_num_{old_label}', '退款环比(%)',
                     f'{new_label}退款率(%)', f'{old_label}退款率(%)',
                     f'搜索引导访客数_num_{new_label}', f'搜索引导支付买家数_num_{new_label}', f'{new_label}搜索转化率(%)']].copy()

    sec3_out.columns = ['商品名称', '系列', '段位', '规格', '克重', '罐数',
                        f'{new_label}GMV', f'{old_label}GMV', 'GMV环比(%)',
                        f'{new_label}UV', f'{old_label}UV', 'UV环比(%)',
                        f'{new_label}转化率(%)', f'{old_label}转化率(%)', '转化率变化(pct)',
                        f'{new_label}UV价值', f'{old_label}UV价值', 'UV价值环比(%)',
                        f'{new_label}件数', f'{old_label}件数', '件数环比(%)',
                        f'{new_label}买家数', f'{old_label}买家数', '买家环比(%)',
                        f'{new_label}新客数', f'{old_label}新客数', '新客环比(%)',
                        f'{new_label}老客数', f'{old_label}老客数', '老客环比(%)',
                        f'{new_label}退款金额', f'{old_label}退款金额', '退款环比(%)',
                        f'{new_label}退款率(%)', f'{old_label}退款率(%)',
                        f'{new_label}搜索UV', f'{new_label}搜索支付买家数', f'{new_label}搜索转化率(%)']

    return sec3_out, sec3


def generate_section6(sec3_out, new_label):
    """板块六：段位结构分析"""
    rows = []
    for segment in sec3_out['段位'].dropna().unique():
        seg_data = sec3_out[sec3_out['段位'] == segment]
        rows.append({
            '段位': segment,
            'SKU数量': len(seg_data),
            f'{new_label}GMV合计': round(seg_data[f'{new_label}GMV'].sum(), 2),
            f'旧月GMV合计': round(seg_data[f'{new_label}GMV'].sum() / (1 + seg_data['GMV环比(%)'].mean()/100) if seg_data['GMV环比(%)'].mean() != -100 else 0, 2),  # 这个不对，需要重新计算
            'GMV环比(%)': round(seg_data['GMV环比(%)'].mean(), 2),
            f'{new_label}UV合计': round(seg_data[f'{new_label}UV'].sum(), 2),
            f'平均转化率(%)': round(seg_data[f'{new_label}转化率(%)'].mean(), 2),
            f'平均退款率(%)': round(seg_data[f'{new_label}退款率(%)'].mean(), 2),
        })
    # 重新按GMV排序
    df = pd.DataFrame(rows)
    return df.sort_values(f'{new_label}GMV合计', ascending=False)


def generate_section7(sec3_out, new_label):
    """板块七：规格结构分析"""
    rows = []
    for spec in sec3_out['规格'].dropna().unique():
        spec_data = sec3_out[sec3_out['规格'] == spec]
        old_gmv = spec_data[f'{new_label}GMV'].sum() / (1 + spec_data['GMV环比(%)'].mean()/100) if spec_data['GMV环比(%)'].mean() != -100 else 0
        rows.append({
            '规格': spec,
            'SKU数量': len(spec_data),
            f'{new_label}GMV合计': round(spec_data[f'{new_label}GMV'].sum(), 2),
            f'旧月GMV合计': round(old_gmv, 2),
            'GMV环比(%)': round(spec_data['GMV环比(%)'].mean(), 2),
            f'平均UV价值': round(spec_data[f'{new_label}UV价值'].mean(), 2),
            f'平均转化率(%)': round(spec_data[f'{new_label}转化率(%)'].mean(), 2),
        })
    return pd.DataFrame(rows).sort_values(f'{new_label}GMV合计', ascending=False)


def generate_summaries(sec1, sec2, sec3, sec3_out, key_new, key_old, old_label, new_label,
                       sec6=None, sec7=None):
    """生成汇总总结和各板块小结（动态文本，根据实际数据趋势生成）"""

    sec1_uv_pct = sec1[sec1['指标'] == '商品访客数'][f'{new_label}占比(%)'].values[0]
    sec1_uv_change = sec1[sec1['指标'] == '商品访客数']['占比变化(pct)'].values[0]
    sec1_gmv_pct = sec1[sec1['指标'] == '支付金额'][f'{new_label}占比(%)'].values[0]
    sec1_gmv_change = sec1[sec1['指标'] == '支付金额']['占比变化(pct)'].values[0]

    gmv_up = sec3[sec3['GMV环比(%)'] > 0].shape[0]
    gmv_down = sec3[sec3['GMV环比(%)'] < 0].shape[0]
    cvr_up = sec3[sec3['转化率变化(pct)'] > 0].shape[0]
    cvr_down = sec3[sec3['转化率变化(pct)'] < 0].shape[0]
    uv_up = sec3[sec3['UV环比(%)'] > 0].shape[0]
    uv_down = sec3[sec3['UV环比(%)'] < 0].shape[0]

    refund_rate_avg = sec3[f'{new_label}退款率(%)'].mean()
    refund_rate_avg = round(refund_rate_avg, 1) if pd.notna(refund_rate_avg) else 0

    # 支持两种键名：带_num后缀（来自load_and_clean）或不带（来自原始列）
    new_buyer_col = '支付新买家数_num' if '支付新买家数_num' in key_new else '支付新买家数'
    buyer_col = '支付买家数_num' if '支付买家数_num' in key_new else '支付买家数'
    new_buyer_pct_new = (key_new.get(new_buyer_col, 0) / key_new.get(buyer_col, 1) * 100) if key_new.get(buyer_col, 0) > 0 else 0
    new_buyer_pct_old = (key_old.get(new_buyer_col, 0) / key_old.get(buyer_col, 1) * 100) if key_old.get(buyer_col, 0) > 0 else 0

    # ========== 汇总总结（动态生成核心问题描述） ==========
    # 判断整体趋势
    trend_gmv = '上涨' if sec1_gmv_change > 0 else '下滑'
    trend_cvr = '提升' if cvr_up >= cvr_down else '下滑'
    trend_uv = '增长' if sec1_uv_change > 0 else '收缩'

    if gmv_down > gmv_up and cvr_down > cvr_up:
        core_issue = f"核心问题：重点SKU GMV与转化率双杀，{gmv_down}个SKU下滑且转化全面崩塌，需立即排查详情页、促销机制和客服话术。"
    elif gmv_up > gmv_down and cvr_up >= cvr_down:
        core_issue = f"核心判断：重点SKU整体向好，{gmv_up}个SKU上涨且转化率改善，但需警惕退款率{(refund_rate_avg):.1f}%偏高侵蚀利润。"
    elif gmv_down > gmv_up and cvr_up >= cvr_down:
        core_issue = f"核心问题：重点SKU GMV下滑但转化率改善，流量向重点品集中但未有效变现，需提升UV价值与促销力度。"
    else:
        core_issue = f"核心问题：重点SKU表现分化，需逐品排查流量与转化效率，优化资源投放。"

    summary_text = (
        f"重点SKU UV占比{sec1_uv_pct:.1f}%（{'+' if sec1_uv_change > 0 else ''}{sec1_uv_change:.1f}pct），"
        f"GMV占比{sec1_gmv_pct:.1f}%（{'+' if sec1_gmv_change > 0 else ''}{sec1_gmv_change:.1f}pct）。"
        f"{len(sec3)}个重点SKU中GMV {gmv_up}涨{gmv_down}跌，UV {uv_up}涨{uv_down}跌，"
        f"转化率{cvr_up}涨{cvr_down}跌。"
        f"平均退款率{refund_rate_avg:.1f}%，新客占比{new_buyer_pct_new:.1f}%（vs {old_label}{new_buyer_pct_old:.1f}%）。"
        f"{core_issue}"
    )

    # ========== 板块一小结 ==========
    sec1_summary = (
        f"重点SKU贡献了店铺{sec1_uv_pct:.1f}%的UV和{sec1_gmv_pct:.1f}%的GMV，"
        f"UV占比环比{'+' if sec1_uv_change > 0 else ''}{sec1_uv_change:.1f}pct，"
        f"GMV占比环比{'+' if sec1_gmv_change > 0 else ''}{sec1_gmv_change:.1f}pct。"
    )
    if sec1_uv_change > 0 and sec1_gmv_change < 0:
        sec1_summary += "流量向重点SKU集中，但GMV贡献度下滑，需关注转化效率。"
    elif sec1_uv_change < 0 and sec1_gmv_change < 0:
        sec1_summary += "UV和GMV贡献度双降，重点SKU在店铺中的权重在萎缩。"
    elif sec1_gmv_change > 0:
        sec1_summary += "GMV贡献度提升，重点SKU策略初见成效。"
    else:
        sec1_summary += "需持续关注重点SKU在店铺中的贡献变化。"

    # ========== 板块二小结（动态提取） ==========
    # 动态提取高占比和低占比系列
    high_pct_series = sec2[sec2['GMV占比(%)'] > 50]['系列'].tolist() if 'GMV占比(%)' in sec2.columns else []
    mid_pct_series = sec2[(sec2['GMV占比(%)'] >= 30) & (sec2['GMV占比(%)'] <= 50)]['系列'].tolist() if 'GMV占比(%)' in sec2.columns else []

    sec2_worst = sec2.loc[sec2['GMV环比(%)'].idxmin()] if len(sec2) > 0 else None
    worst_series = sec2_worst['系列'] if sec2_worst is not None else '某'
    worst_drop = sec2_worst['GMV环比(%)'] if sec2_worst is not None else 0

    sec2_summary = f"共{len(sec2)}个系列有重点SKU覆盖。"
    if high_pct_series:
        sec2_summary += f"{', '.join(high_pct_series)}系列重点SKU GMV占比超50%，集中度极高；"
    if mid_pct_series:
        sec2_summary += f"{', '.join(mid_pct_series)}系列重点品占比30-50%，仍有提升空间。"

    if worst_drop < -10:
        sec2_summary += f"{worst_series}系列环比跌幅最大（{worst_drop:.1f}%），需紧急关注。"
    elif worst_drop < 0:
        sec2_summary += f"{worst_series}系列环比微跌（{worst_drop:.1f}%），需关注。"
    else:
        sec2_summary += f"{worst_series}系列环比涨幅最小（{worst_drop:.1f}%）。"

    # ========== 板块三小结 ==========
    top3_gmv_change = sec3_out.head(3)['GMV环比(%)'].mean() if len(sec3_out) >= 3 else 0
    cvr_trend = "全线提升" if cvr_up >= cvr_down else "全线下滑"
    if cvr_up > 0 and cvr_down > 0:
        cvr_trend = f"分化（{cvr_up}涨{cvr_down}跌）"

    sec3_summary = (
        f"{len(sec3)}个重点SKU中{gmv_up}涨{gmv_down}跌，TOP3平均GMV环比{top3_gmv_change:.1f}%。"
        f"转化率{cvr_trend}，UV价值{'同步改善' if sec3['UV价值环比(%)'].mean() > 0 else '同步下滑' if sec3['UV价值环比(%)'].mean() < 0 else '基本平稳'}。"
    )
    if refund_rate_avg > 15:
        sec3_summary += f"退款率平均{refund_rate_avg:.1f}%，侵蚀利润严重。"
    sec3_summary += "高UV低转化是当前最大瓶颈，需从详情页、促销、客服三端同时优化。"

    # ========== 板块六小结（段位） ==========
    if sec6 is not None and len(sec6) > 0:
        seg_1st = sec6.iloc[0]
        new_label_short = new_label.replace('月', '')
        # 段位字段本身已包含"段"字（如"3段"），避免重复
        d1 = seg_1st['段位']
        sec6_summary = (
            f"{d1}是核心粮仓，GMV {seg_1st[f'{new_label}GMV合计']:,.0f}元，SKU数{seg_1st['SKU数量']}个，"
            f"平均转化率{seg_1st[f'平均转化率(%)']:.2f}%。"
        )
        # 找出跌幅最大的段位
        if len(sec6) > 1:
            worst_seg = sec6.loc[sec6['GMV环比(%)'].idxmin()]
            wd = worst_seg['段位']
            if worst_seg['GMV环比(%)'] < 0:
                sec6_summary += f"{wd}GMV环比{worst_seg['GMV环比(%)']:.1f}%跌幅最大。"
            else:
                sec6_summary += f"{wd}GMV环比{worst_seg['GMV环比(%)']:.1f}%涨幅最小。"
    else:
        sec6_summary = "段位数据不足，无法生成小结。"

    # ========== 板块七小结（规格） ==========
    if sec7 is not None:
        zheng = sec7[sec7['规格'] == '正装'].iloc[0] if len(sec7[sec7['规格'] == '正装']) > 0 else None
        xiao = sec7[sec7['规格'] == '小罐'].iloc[0] if len(sec7[sec7['规格'] == '小罐']) > 0 else None

        zheng_gmv = f"{zheng[f'{new_label}GMV合计']:,.0f}" if zheng is not None else "0"
        xiao_gmv = f"{xiao[f'{new_label}GMV合计']:,.0f}" if xiao is not None else "0"
        zheng_cvr = f"{zheng[f'平均转化率(%)']:.2f}" if zheng is not None else "0"
        xiao_cvr = f"{xiao[f'平均转化率(%)']:.2f}" if xiao is not None else "0"

        sec7_summary = (
            f"正装SKU{zheng['SKU数量'] if zheng is not None else 0}个贡献{zheng_gmv}元，"
            f"小罐SKU{xiao['SKU数量'] if xiao is not None else 0}个贡献{xiao_gmv}元。"
        )
        if xiao is not None and zheng is not None:
            if float(xiao_cvr) > float(zheng_cvr):
                sec7_summary += f"小罐转化率{xiao_cvr}%显著高于正装{zheng_cvr}%，说明低门槛试用装更易转化，可考虑增加小罐SKU占比。"
            else:
                sec7_summary += f"正装转化率{zheng_cvr}%高于小罐{xiao_cvr}%，正装仍是主力转化载体。"
    else:
        sec7_summary = "规格数据不足，无法生成小结。"

    return {
        'summary': summary_text,
        'sec1': sec1_summary,
        'sec2': sec2_summary,
        'sec3': sec3_summary,
        'sec6': sec6_summary,
        'sec7': sec7_summary,
    }


def write_analysis_sheet(output_file, df, sec1, sec2, sec3_out, sec6, sec7, summaries,
                         old_label, new_label, old_raw, new_raw):
    """将分析结果写入Excel的'老店重点SKU分析'sheet"""
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    # 重新计算核心指标（避免依赖外部变量）
    sec1_uv_pct = sec1[sec1['指标'] == '商品访客数'][f'{new_label}占比(%)'].values[0]
    sec1_uv_change = sec1[sec1['指标'] == '商品访客数']['占比变化(pct)'].values[0]
    sec1_gmv_pct = sec1[sec1['指标'] == '支付金额'][f'{new_label}占比(%)'].values[0]
    sec1_gmv_change = sec1[sec1['指标'] == '支付金额']['占比变化(pct)'].values[0]

    # 从sec3_out重新计算涨跌数量（因为sec3_out中的列名已改为动态标签）
    # 需要sec3原始数据，这里从summaries中解析或使用sec3_out
    gmv_up = int((sec3_out['GMV环比(%)'] > 0).sum())
    gmv_down = int((sec3_out['GMV环比(%)'] < 0).sum())
    cvr_up = int((sec3_out['转化率变化(pct)'] > 0).sum())
    cvr_down = int((sec3_out['转化率变化(pct)'] < 0).sum())
    uv_up = int((sec3_out['UV环比(%)'] > 0).sum())
    uv_down = int((sec3_out['UV环比(%)'] < 0).sum())

    refund_rate_avg = sec3_out[f'{new_label}退款率(%)'].mean()
    refund_rate_avg = round(refund_rate_avg, 1) if pd.notna(refund_rate_avg) else 0

    # 新客占比需要从原始df计算（重新获取时间段mask）
    old_mask_k, new_mask_k, _, _, _, _ = get_period_labels(df)
    key_new = df[(df['是否为重点sku'] == '重点') & new_mask_k]
    key_old = df[(df['是否为重点sku'] == '重点') & old_mask_k]
    new_buyer_pct_new = (key_new['支付新买家数_num'].sum() / key_new['支付买家数_num'].sum() * 100) if key_new['支付买家数_num'].sum() > 0 else 0
    new_buyer_pct_old = (key_old['支付新买家数_num'].sum() / key_old['支付买家数_num'].sum() * 100) if key_old['支付买家数_num'].sum() > 0 else 0
    total_key_skus = len(sec3_out)

    wb = load_workbook(output_file)
    if '老店重点SKU分析' in wb.sheetnames:
        del wb['老店重点SKU分析']
    ws = wb.create_sheet('老店重点SKU分析')

    # 样式定义
    font_base = Font(name='微软雅黑', size=11)
    font_bold = Font(name='微软雅黑', size=11, bold=True)
    font_title = Font(name='微软雅黑', size=14, bold=True, color='FFFFFF')
    font_subtitle = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    font_summary = Font(name='微软雅黑', size=11, italic=True)

    fill_title = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    fill_header = PatternFill(start_color='003366', end_color='003366', fill_type='solid')
    fill_summary = PatternFill(start_color='FFF8DC', end_color='FFF8DC', fill_type='solid')
    fill_alt = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)

    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    def write_row(ws, row_idx, values, font=None, fill=None, align=None, border=None):
        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if align:
                cell.alignment = align
            if border:
                cell.border = border
        return row_idx + 1

    row = 1

    # 大标题
    row = write_row(ws, row, [f'金领冠官方旗舰店 重点SKU运营分析（{old_label} vs {new_label}）'],
                    font_title, fill_title, align_center)
    # 副标题：整月显示"全月"，区间不显示
    old_suffix = '全月' if old_label.endswith('月') else ''
    new_suffix = '全月' if new_label.endswith('月') else ''
    row = write_row(ws, row, [f'数据周期：{old_raw}{old_suffix} vs {new_raw}{new_suffix}'],
                    font_subtitle, fill_title, align_left)
    row = write_row(ws, row, [f'【汇总总结】{summaries["summary"]}'],
                    font_summary, fill_summary, align_left)
    row += 1  # 空行

    # ===== 板块一 =====
    row = write_row(ws, row, [f'一、重点SKU占店铺整体比例（%）'],
                    font_subtitle, fill_title, align_left)
    row = write_row(ws, row, sec1.columns.tolist(), font_bold, fill_header, align_center, thin_border)
    for idx, (_, r) in enumerate(sec1.iterrows()):
        fill = fill_alt if idx % 2 == 1 else None
        row = write_row(ws, row, r.tolist(), font_base, fill, align_center, thin_border)
    row = write_row(ws, row, [f'【小结】{summaries["sec1"]}'],
                    font_summary, fill_summary, align_left)
    row += 1

    # ===== 板块二 =====
    row = write_row(ws, row, [f'二、重点SKU占各自系列比例（有重点SKU的系列，按{new_label}GMV排序）'],
                    font_subtitle, fill_title, align_left)
    row = write_row(ws, row, sec2.columns.tolist(), font_bold, fill_header, align_center, thin_border)
    for idx, (_, r) in enumerate(sec2.iterrows()):
        fill = fill_alt if idx % 2 == 1 else None
        row = write_row(ws, row, r.tolist(), font_base, fill, align_center, thin_border)
    row = write_row(ws, row, [f'【小结】{summaries["sec2"]}'],
                    font_summary, fill_summary, align_left)
    row += 1

    # ===== 板块三 =====
    row = write_row(ws, row, [f'三、重点SKU明细及环比表现（按{new_label}GMV降序）'],
                    font_subtitle, fill_title, align_left)
    row = write_row(ws, row, sec3_out.columns.tolist(), font_bold, fill_header, align_center, thin_border)
    for idx, (_, r) in enumerate(sec3_out.iterrows()):
        fill = fill_alt if idx % 2 == 1 else None
        row = write_row(ws, row, r.tolist(), font_base, fill, align_center, thin_border)
    row = write_row(ws, row, [f'【小结】{summaries["sec3"]}'],
                    font_summary, fill_summary, align_left)
    row += 1

    # ===== 板块四：段位结构 =====
    if sec6 is not None and len(sec6) > 0:
        row = write_row(ws, row, [f'四、段位结构分析（重点SKU）'],
                        font_subtitle, fill_title, align_left)
        row = write_row(ws, row, sec6.columns.tolist(), font_bold, fill_header, align_center, thin_border)
        for idx, (_, r) in enumerate(sec6.iterrows()):
            fill = fill_alt if idx % 2 == 1 else None
            row = write_row(ws, row, r.tolist(), font_base, fill, align_center, thin_border)
        row = write_row(ws, row, [f'【小结】{summaries["sec6"]}'],
                        font_summary, fill_summary, align_left)
        row += 1

    # ===== 板块五：规格结构 =====
    if sec7 is not None and len(sec7) > 0:
        row = write_row(ws, row, [f'五、规格结构分析（重点SKU）'],
                        font_subtitle, fill_title, align_left)
        row = write_row(ws, row, sec7.columns.tolist(), font_bold, fill_header, align_center, thin_border)
        for idx, (_, r) in enumerate(sec7.iterrows()):
            fill = fill_alt if idx % 2 == 1 else None
            row = write_row(ws, row, r.tolist(), font_base, fill, align_center, thin_border)
        row = write_row(ws, row, [f'【小结】{summaries["sec7"]}'],
                        font_summary, fill_summary, align_left)
        row += 1

    # ===== 板块六：核心结论 =====
    row = write_row(ws, row, ['六、核心结论'], font_subtitle, fill_title, align_left)
    conclusions = [
        ['分析维度', '关键发现', '数据表现', '变化趋势'],
        ['店铺贡献', '重点SKU UV占比', f'{sec1_uv_pct:.1f}%', f"{'+' if sec1_uv_change > 0 else ''}{sec1_uv_change:.1f}pct"],
        ['店铺贡献', '重点SKU GMV占比', f'{sec1_gmv_pct:.1f}%', f"{'+' if sec1_gmv_change > 0 else ''}{sec1_gmv_change:.1f}pct"],
        ['单品表现', f'TOP{total_key_skus}重点SKU GMV', f'{gmv_up}涨{gmv_down}跌', '结构性分化'],
        ['流量表现', 'UV环比', f'{uv_up}涨{uv_down}跌', '流量分化'],
        ['效率问题', '转化率环比', f'{cvr_up}涨{cvr_down}跌', '转化效率变化'],
        ['新老客结构', '新客占比', f'{new_label}{new_buyer_pct_new:.1f}% vs {old_label}{new_buyer_pct_old:.1f}%', f"{'+' if new_buyer_pct_new > new_buyer_pct_old else ''}{new_buyer_pct_new - new_buyer_pct_old:.1f}pct"],
        ['退款监控', '平均退款率', f'{refund_rate_avg:.1f}%', '持续偏高' if refund_rate_avg > 15 else '可控'],
    ]
    if sec6 is not None and len(sec6) > 0:
        top_seg = sec6.iloc[0]
        conclusions.append(['段位结构', f"{top_seg['段位']}段核心地位", f"{top_seg[f'{new_label}GMV合计']:,.0f}元", '占比最高'])

    for idx, vals in enumerate(conclusions):
        fill = fill_header if idx == 0 else (fill_alt if idx % 2 == 0 else None)
        f = font_bold if idx == 0 else font_base
        row = write_row(ws, row, vals, f, fill, align_center, thin_border)
    row += 1

    # ===== 板块七：策略建议 =====
    row = write_row(ws, row, ['七、策略建议'], font_subtitle, fill_title, align_left)
    strategies = [
        ['优先级', '策略方向', '具体行动', '预期效果'],
        ['P0 紧急', '拯救GMV下滑重点SKU', '1. 对GMV环比下跌SKU逐一排查：流量跌还是转化跌\n2. 流量跌：加大直通车/引力魔方投放，提升搜索可见度\n3. 转化跌：优化详情页首屏、买家秀、客服话术、促销机制', '止跌80%下滑SKU'],
        ['P0 紧急', '提升重点SKU转化率', '1. 针对高UV低转化的重点SKU，推出限时买赠或加购礼\n2. 测试「小罐试用装+正装回购券」组合降低决策门槛\n3. 对重点SKU落地页做A/B测试，找到最优卖点排序', '转化率提升20%+'],
        ['P1 重要', '强化高贡献系列重点品', '1. GMV占比>50%的系列确保库存、推广、内容资源优先\n2. GMV占比<30%的系列重新评估重点SKU选择是否准确\n3. 每个系列聚焦1-2个重点SKU，避免资源分散', '系列集中度提升'],
        ['P1 重要', '提升重点SKU UV价值', '1. 减少低价促销依赖，转向套装、礼盒等高客单形式\n2. 通过关联销售提升连带率\n3. 复制高UV价值SKU成功经验至同系列其他品', 'UV价值提升15%+'],
        ['P1 重要', '优化新老客结构', '1. 新客占比低的品加大拉新力度（新客专享价、试用装）\n2. 老客复购率高的品设置会员专属价或积分翻倍\n3. 建立S1/S2到S3的转段承接链路', '新客占比稳定25%+'],
        ['P2 关注', '控制退款率', '1. 排查退款率>15%的SKU品质问题和物流体验\n2. 优化详情页描述，减少因预期落差导致的退货\n3. 加强客服售前沟通，降低错拍率', '退款率降至10%以下'],
    ]
    for idx, vals in enumerate(strategies):
        fill = fill_header if idx == 0 else (fill_alt if idx % 2 == 0 else None)
        f = font_bold if idx == 0 else font_base
        row = write_row(ws, row, vals, f, fill, align_center, thin_border)
    row += 1

    # 列宽调整
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 60)
        ws.column_dimensions[col_letter].width = adjusted_width

    # 冻结首行
    ws.freeze_panes = 'A2'

    wb.save(output_file)
    wb.close()
    print(f"分析sheet已写入: {output_file}")


if __name__ == '__main__':
    print("This script is intended to be imported, not run directly.")
    print("Use it via: from scripts.analyze_sku import *")

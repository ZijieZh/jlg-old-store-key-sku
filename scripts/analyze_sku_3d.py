# -*- coding: utf-8 -*-
"""
金领冠老店重点SKU三维度分析脚本（当期/环比/同比）
生成"老店重点SKU分析_5月MTD"sheet，含7大板块+汇总总结+各板块小结
"""

import pandas as pd
import numpy as np
import sys


def calc_pct_change(new_val, old_val):
    """计算百分比变化"""
    if pd.isna(old_val) or old_val == 0 or pd.isna(new_val):
        return np.nan
    return round((new_val - old_val) / old_val * 100, 2)


def calc_ratio(part, total):
    """计算占比"""
    if pd.isna(total) or total == 0:
        return 0
    return round(part / total * 100, 2)


def generate_section1(store_current, store_hb, store_tb, key_current, key_hb, key_tb):
    """板块一：重点SKU占店铺整体比例（三维度）"""
    metrics = [
        ('商品访客数', '商品访客数'),
        ('支付金额', '支付金额'),
        ('支付件数', '支付件数'),
        ('支付买家数', '支付买家数'),
    ]

    rows = []
    for label, col in metrics:
        curr_abs = key_current[col]
        curr_ratio = calc_ratio(key_current[col], store_current[col])
        hb_ratio = calc_ratio(key_hb[col], store_hb[col])
        tb_ratio = calc_ratio(key_tb[col], store_tb[col])
        hb_pct = calc_pct_change(curr_abs, key_hb[col])
        tb_pct = calc_pct_change(curr_abs, key_tb_tb[col] if col in key_tb else 0)

        rows.append({
            '指标': label,
            '当期绝对值': round(curr_abs, 2),
            '环比(%)': hb_pct,
            '同比(%)': tb_pct,
            '当期占比(%)': curr_ratio,
            '占比环比变化(pct)': round(curr_ratio - hb_ratio, 2),
            '占比同比变化(pct)': round(curr_ratio - tb_ratio, 2),
        })

    # 转化率
    key_cvr_current = calc_ratio(key_current['支付买家数'], key_current['商品访客数'])
    key_cvr_hb = calc_ratio(key_hb['支付买家数'], key_hb['商品访客数'])
    key_cvr_tb = calc_ratio(key_tb['支付买家数'], key_tb['商品访客数'])
    store_cvr_current = calc_ratio(store_current['支付买家数'], store_current['商品访客数'])

    rows.append({
        '指标': '支付转化率',
        '当期绝对值': round(key_cvr_current, 2),
        '环比(%)': calc_pct_change(key_cvr_current, key_cvr_hb),
        '同比(%)': calc_pct_change(key_cvr_current, key_cvr_tb),
        '当期占比(%)': calc_ratio(key_cvr_current, store_cvr_current),
        '占比环比变化(pct)': round(key_cvr_current - key_cvr_hb, 2),
        '占比同比变化(pct)': round(key_cvr_current - key_cvr_tb, 2),
    })

    # UV价值
    key_uv_current = key_current['支付金额'] / key_current['商品访客数'] if key_current['商品访客数'] > 0 else 0
    key_uv_hb = key_hb['支付金额'] / key_hb['商品访客数'] if key_hb['商品访客数'] > 0 else 0
    key_uv_tb = key_tb['支付金额'] / key_tb['商品访客数'] if key_tb['商品访客数'] > 0 else 0
    store_uv_current = store_current['支付金额'] / store_current['商品访客数'] if store_current['商品访客数'] > 0 else 0

    rows.append({
        '指标': 'UV价值',
        '当期绝对值': round(key_uv_current, 2),
        '环比(%)': calc_pct_change(key_uv_current, key_uv_hb),
        '同比(%)': calc_pct_change(key_uv_current, key_uv_tb),
        '当期占比(%)': calc_ratio(key_uv_current, store_uv_current),
        '占比环比变化(pct)': round(calc_ratio(key_uv_current - key_uv_hb, store_uv_current), 2),
        '占比同比变化(pct)': round(calc_ratio(key_uv_current - key_uv_tb, store_uv_current), 2),
    })

    return pd.DataFrame(rows)


def generate_section2(df_current, df_hb, df_tb):
    """板块二：重点SKU占各自系列比例（三维度）"""
    series_list = df_current[df_current['是否为重点sku'] == '重点']['系列_自动'].dropna().unique()
    rows = []

    for series in series_list:
        if pd.isna(series) or series == '未知':
            continue

        # 当期
        s_all_curr = df_current[df_current['系列_自动'] == series]
        s_key_curr = s_all_curr[s_all_curr['是否为重点sku'] == '重点']
        # 环比
        s_all_hb = df_hb[df_hb['系列_自动'] == series]
        s_key_hb = s_all_hb[s_all_hb['是否为重点sku'] == '重点']
        # 同比
        s_all_tb = df_tb[df_tb['系列_自动'] == series]
        s_key_tb = s_all_tb[s_all_tb['是否为重点sku'] == '重点']

        if len(s_key_curr) == 0:
            continue

        s_uv_ratio = calc_ratio(s_key_curr['商品访客数'].sum(), s_all_curr['商品访客数'].sum())
        s_gmv_ratio = calc_ratio(s_key_curr['支付金额'].sum(), s_all_curr['支付金额'].sum())
        s_piece_ratio = calc_ratio(s_key_curr['支付件数'].sum(), s_all_curr['支付件数'].sum())
        s_buyer_ratio = calc_ratio(s_key_curr['支付买家数'].sum(), s_all_curr['支付买家数'].sum())
        s_gmv = s_key_curr['支付金额'].sum()
        s_gmv_hb = s_key_hb['支付金额'].sum() if len(s_key_hb) > 0 else 0
        s_gmv_tb = s_key_tb['支付金额'].sum() if len(s_key_tb) > 0 else 0

        rows.append({
            '系列': series,
            'UV占比(%)': s_uv_ratio,
            'GMV占比(%)': s_gmv_ratio,
            '件数占比(%)': s_piece_ratio,
            '买家占比(%)': s_buyer_ratio,
            '当期GMV': round(s_gmv, 2),
            '环比(%)': calc_pct_change(s_gmv, s_gmv_hb),
            '同比(%)': calc_pct_change(s_gmv, s_gmv_tb),
        })

    return pd.DataFrame(rows).sort_values('当期GMV', ascending=False)


def generate_section3(df_current, df_hb, df_tb):
    """板块三：重点SKU明细及多期表现"""
    key_detail = []

    for _, row in df_current[df_current['是否为重点sku'] == '重点'].iterrows():
        sku_id = row['商品ID']
        name = row['商品名称']
        series = row['系列_自动']
        level = row['段位_自动']
        spec = row['规格_自动']

        hb_row = df_hb[df_hb['商品ID'] == sku_id]
        tb_row = df_tb[df_tb['商品ID'] == sku_id]

        curr_gmv = row['支付金额']
        curr_uv = row['商品访客数']
        curr_cvr = row['支付转化率'] * 100
        curr_refund = row['退款金额'] / row['支付金额'] * 100 if row['支付金额'] > 0 else 0

        hb_gmv = hb_row['支付金额'].values[0] if len(hb_row) > 0 else np.nan
        hb_uv = hb_row['商品访客数'].values[0] if len(hb_row) > 0 else np.nan
        hb_cvr = hb_row['支付转化率'].values[0] * 100 if len(hb_row) > 0 else np.nan
        hb_refund = hb_row['退款金额'].values[0] / hb_row['支付金额'].values[0] * 100 if len(hb_row) > 0 and hb_row['支付金额'].values[0] > 0 else np.nan

        tb_gmv = tb_row['支付金额'].values[0] if len(tb_row) > 0 else np.nan
        tb_uv = tb_row['商品访客数'].values[0] if len(tb_row) > 0 else np.nan
        tb_cvr = tb_row['支付转化率'].values[0] * 100 if len(tb_row) > 0 else np.nan
        tb_refund = tb_row['退款金额'].values[0] / tb_row['支付金额'].values[0] * 100 if len(tb_row) > 0 and tb_row['支付金额'].values[0] > 0 else np.nan

        key_detail.append({
            '商品名称': name,
            '系列': series,
            '段位': level,
            '规格': spec,
            '当期支付金额': round(curr_gmv, 2),
            '环比(%)': calc_pct_change(curr_gmv, hb_gmv),
            '同比(%)': calc_pct_change(curr_gmv, tb_gmv),
            '当期UV': int(curr_uv),
            'UV环比(%)': calc_pct_change(curr_uv, hb_uv),
            'UV同比(%)': calc_pct_change(curr_uv, tb_uv),
            '当期转化率(%)': round(curr_cvr, 2),
            '转化率环比(pct)': round(curr_cvr - hb_cvr, 2) if not pd.isna(hb_cvr) else np.nan,
            '转化率同比(pct)': round(curr_cvr - tb_cvr, 2) if not pd.isna(tb_cvr) else np.nan,
            '当期退款率(%)': round(curr_refund, 2),
            '退款率环比(pct)': round(curr_refund - hb_refund, 2) if not pd.isna(hb_refund) else np.nan,
            '退款率同比(pct)': round(curr_refund - tb_refund, 2) if not pd.isna(tb_refund) else np.nan,
        })

    return pd.DataFrame(key_detail).sort_values('当期支付金额', ascending=False)


def generate_section6(df_current, df_hb, df_tb, key_current):
    """板块六：段位结构分析（三维度）"""
    level_data = []
    for level in ['1段', '2段', '3段', '4段']:
        l_key_curr = df_current[(df_current['段位_自动'] == level) & (df_current['是否为重点sku'] == '重点')]
        l_key_hb = df_hb[(df_hb['段位_自动'] == level) & (df_hb['是否为重点sku'] == '重点')]
        l_key_tb = df_tb[(df_tb['段位_自动'] == level) & (df_tb['是否为重点sku'] == '重点')]

        if len(l_key_curr) == 0:
            continue

        gmv = l_key_curr['支付金额'].sum()
        uv = l_key_curr['商品访客数'].sum()
        cvr = calc_ratio(l_key_curr['支付买家数'].sum(), l_key_curr['商品访客数'].sum())
        uv_val = gmv / uv if uv > 0 else 0
        refund = l_key_curr['退款金额'].sum() / gmv * 100 if gmv > 0 else 0

        gmv_hb = l_key_hb['支付金额'].sum()
        gmv_tb = l_key_tb['支付金额'].sum()

        level_data.append({
            '段位': level,
            'SKU数': len(l_key_curr),
            '当期GMV': round(gmv, 2),
            '环比(%)': calc_pct_change(gmv, gmv_hb),
            '同比(%)': calc_pct_change(gmv, gmv_tb),
            'GMV占比(%)': calc_ratio(gmv, key_current['支付金额']),
            'UV': int(uv),
            '转化率(%)': round(cvr, 2),
            'UV价值': round(uv_val, 2),
            '退款率(%)': round(refund, 2),
        })

    return pd.DataFrame(level_data).sort_values('当期GMV', ascending=False)


def generate_section7(df_current, df_hb, df_tb, key_current):
    """板块七：规格结构分析（三维度）"""
    spec_data = []
    for spec in df_current[df_current['是否为重点sku'] == '重点']['规格_自动'].dropna().unique():
        if pd.isna(spec) or spec == '未知':
            continue

        s_key_curr = df_current[(df_current['规格_自动'] == spec) & (df_current['是否为重点sku'] == '重点')]
        s_key_hb = df_hb[(df_hb['规格_自动'] == spec) & (df_hb['是否为重点sku'] == '重点')]
        s_key_tb = df_tb[(df_tb['规格_自动'] == spec) & (df_tb['是否为重点sku'] == '重点')]

        gmv = s_key_curr['支付金额'].sum()
        uv = s_key_curr['商品访客数'].sum()
        cvr = calc_ratio(s_key_curr['支付买家数'].sum(), s_key_curr['商品访客数'].sum())
        uv_val = gmv / uv if uv > 0 else 0
        refund = s_key_curr['退款金额'].sum() / gmv * 100 if gmv > 0 else 0

        gmv_hb = s_key_hb['支付金额'].sum()
        gmv_tb = s_key_tb['支付金额'].sum()

        spec_data.append({
            '规格': spec,
            'SKU数': len(s_key_curr),
            '当期GMV': round(gmv, 2),
            '环比(%)': calc_pct_change(gmv, gmv_hb),
            '同比(%)': calc_pct_change(gmv, gmv_tb),
            'GMV占比(%)': calc_ratio(gmv, key_current['支付金额']),
            'UV': int(uv),
            '转化率(%)': round(cvr, 2),
            'UV价值': round(uv_val, 2),
            '退款率(%)': round(refund, 2),
        })

    return pd.DataFrame(spec_data).sort_values('当期GMV', ascending=False)


def generate_summaries_3d(sec1, sec2, sec3, sec6, sec7, key_current, key_hb, key_tb, refund_current, refund_hb, refund_tb):
    """生成三维度模式的汇总总结和各板块小结"""

    # 核心指标提取
    uv_ratio = sec1[sec1['指标'] == '商品访客数']['当期占比(%)'].values[0]
    uv_ratio_hb_chg = sec1[sec1['指标'] == '商品访客数']['占比环比变化(pct)'].values[0]
    uv_ratio_tb_chg = sec1[sec1['指标'] == '商品访客数']['占比同比变化(pct)'].values[0]

    gmv_ratio = sec1[sec1['指标'] == '支付金额']['当期占比(%)'].values[0]
    gmv_ratio_hb_chg = sec1[sec1['指标'] == '支付金额']['占比环比变化(pct)'].values[0]
    gmv_ratio_tb_chg = sec1[sec1['指标'] == '支付金额']['占比同比变化(pct)'].values[0]

    gmv_hb_pct = sec1[sec1['指标'] == '支付金额']['环比(%)'].values[0]
    gmv_tb_pct = sec1[sec1['指标'] == '支付金额']['同比(%)'].values[0]

    # GMV涨跌统计
    df_s3_valid = sec3.dropna(subset=['环比(%)'])
    gmv_up = int((df_s3_valid['环比(%)'] > 0).sum())
    gmv_down = int((df_s3_valid['环比(%)'] < 0).sum())

    cvr_up = int((sec3['转化率环比(pct)'] > 0).sum())
    cvr_down = int((sec3['转化率环比(pct)'] < 0).sum())

    # 核心问题动态判断
    if not pd.isna(gmv_hb_pct) and gmv_hb_pct >= 15 and not pd.isna(gmv_tb_pct) and gmv_tb_pct >= 30:
        core_issue = f"重点SKU增长强劲，GMV环比+{gmv_hb_pct:.1f}%、同比+{gmv_tb_pct:.1f}%，需趁势加大流量投放，巩固优势。"
    elif not pd.isna(gmv_hb_pct) and gmv_hb_pct < 0 and not pd.isna(gmv_tb_pct) and gmv_tb_pct < 0:
        core_issue = f"重点SKU双降，GMV环比{gmv_hb_pct:.1f}%、同比{gmv_tb_pct:.1f}%，需紧急排查竞品冲击和价格带竞争力。"
    else:
        core_issue = f"重点SKU表现分化，GMV环比{gmv_hb_pct:.1f}%、同比{gmv_tb_pct:.1f}%，需针对涨跌SKU分别施策。"

    # 汇总总结
    summary_text = (
        f"重点SKU UV占比{uv_ratio:.1f}%（环比{uv_ratio_hb_chg:+.1f}pct/同比{uv_ratio_tb_chg:+.1f}pct），"
        f"GMV占比{gmv_ratio:.1f}%（环比{gmv_ratio_hb_chg:+.1f}pct/同比{gmv_ratio_tb_chg:+.1f}pct）。"
        f"{len(sec3)}个重点SKU中GMV {gmv_up}涨{gmv_down}跌，转化率{cvr_up}涨{cvr_down}跌。"
        f"平均退款率{refund_current:.1f}%（环比{refund_current-refund_hb:+.1f}pct/同比{refund_current-refund_tb:+.1f}pct）。"
        f"核心问题：{core_issue}"
    )

    # 板块一小结
    if uv_ratio_hb_chg >= 0 and gmv_ratio_hb_chg >= 0:
        s1_summary = f"重点SKU贡献店铺{uv_ratio:.1f}%的UV和{gmv_ratio:.1f}%的GMV，UV占比环比{uv_ratio_hb_chg:+.1f}pct、GMV占比环比{gmv_ratio_hb_chg:+.1f}pct，流量和GMV贡献度同步提升，重点SKU拉力增强。"
    elif uv_ratio_hb_chg >= 0 and gmv_ratio_hb_chg < 0:
        s1_summary = f"重点SKU贡献店铺{uv_ratio:.1f}%的UV和{gmv_ratio:.1f}%的GMV，UV占比环比{uv_ratio_hb_chg:+.1f}pct但GMV占比环比{gmv_ratio_hb_chg:+.1f}pct，流量向重点SKU集中但GMV转化效率下滑，需关注详情页和促销机制。"
    else:
        s1_summary = f"重点SKU贡献店铺{uv_ratio:.1f}%的UV和{gmv_ratio:.1f}%的GMV，UV占比环比{uv_ratio_hb_chg:+.1f}pct、GMV占比环比{gmv_ratio_hb_chg:+.1f}pct，需关注流量分配和转化效率。"

    # 板块二小结
    top_series = sec2.iloc[0]['系列'] if len(sec2) > 0 else '未知'
    top_series_gmv = sec2.iloc[0]['当期GMV'] if len(sec2) > 0 else 0
    s2_summary = f"{top_series}为重点SKU GMV最高的系列（{top_series_gmv:,.0f}元），重点SKU在其系列内GMV占比达{sec2.iloc[0]['GMV占比(%)']:.1f}%。{len(sec2)}个有重点SKU的系列中，{'、'.join(sec2['系列'].tolist())}系列均需关注重点SKU的转化效率提升。"

    # 板块三小结
    if len(df_s3_valid) > 0:
        top_gmv_sku = df_s3_valid.loc[df_s3_valid['环比(%)'].idxmax()]
        bottom_gmv_sku = df_s3_valid.loc[df_s3_valid['环比(%)'].idxmin()]
        s3_summary = (
            f"{len(sec3)}个重点SKU中，GMV环比涨幅最大的是{top_gmv_sku['系列']}{top_gmv_sku['段位']}（+{top_gmv_sku['环比(%)']:.1f}%），"
            f"跌幅最大的是{bottom_gmv_sku['系列']}{bottom_gmv_sku['段位']}（{bottom_gmv_sku['环比(%)']:.1f}%）。"
            f"转化率环比{cvr_up}涨{cvr_down}跌，需对下跌SKU逐一诊断详情页和促销机制。"
        )
    else:
        s3_summary = "重点SKU明细数据完整，建议逐SKU分析涨跌原因。"

    # 板块六小结
    if len(sec6) > 0:
        top_lvl = sec6.iloc[0]
        lvl_name = top_lvl['段位'].replace('段', '')
        s6_summary = (
            f"{top_lvl['段位']}为重点SKU GMV主力，占比{top_lvl['GMV占比(%)']:.1f}%（{top_lvl['当期GMV']:,.0f}元），UV价值{top_lvl['UV价值']:.2f}元。"
            f"各段位中{lvl_name}段转化效率{'最高' if len(sec6) == 1 or top_lvl['转化率(%)'] == sec6['转化率(%)'].max() else '领先'}，建议优先投入资源。"
        )
    else:
        s6_summary = "段位数据不足，无法生成小结。"

    # 板块七小结
    spec_big = sec7[sec7['规格'] == '正装'] if len(sec7) > 0 else pd.DataFrame()
    spec_small = sec7[sec7['规格'] == '小罐'] if len(sec7) > 0 else pd.DataFrame()

    if len(spec_big) > 0 and len(spec_small) > 0:
        sb = spec_big.iloc[0]
        ss = spec_small.iloc[0]
        s7_summary = (
            f"正装规格占重点SKU GMV的{sb['GMV占比(%)']:.1f}%（{sb['当期GMV']:,.0f}元），UV价值{sb['UV价值']:.2f}元；"
            f"小罐规格占{ss['GMV占比(%)']:.1f}%，但转化率{ss['转化率(%)']:.2f}%高于正装的{sb['转化率(%)']:.2f}%，小罐可作为拉新试用抓手。"
        )
    elif len(spec_big) > 0:
        sb = spec_big.iloc[0]
        s7_summary = f"正装规格占重点SKU GMV的{sb['GMV占比(%)']:.1f}%（{sb['当期GMV']:,.0f}元），UV价值{sb['UV价值']:.2f}元，是GMV主力。"
    else:
        s7_summary = "规格数据不足，无法生成小结。"

    # 核心结论
    conclusions = []
    conclusions.append(f"1. 重点SKU GMV占比{gmv_ratio:.1f}%（环比{gmv_ratio_hb_chg:+.1f}pct/同比{gmv_ratio_tb_chg:+.1f}pct），UV占比{uv_ratio:.1f}%（环比{uv_ratio_hb_chg:+.1f}pct/同比{uv_ratio_tb_chg:+.1f}pct），{'GMV贡献度提升，拉力增强' if gmv_ratio_hb_chg > 0 else 'GMV贡献度下滑，需提升转化效率'}。")

    if len(sec2) > 0:
        top2_gmv = sec2.head(2)['当期GMV'].sum()
        total_gmv = sec2['当期GMV'].sum()
        conc = top2_gmv / total_gmv * 100 if total_gmv > 0 else 0
        conclusions.append(f"2. 系列集中度高：前2大系列（{sec2.iloc[0]['系列']}、{sec2.iloc[1]['系列']}）占重点SKU GMV的{conc:.1f}%，系列结构{'均衡' if conc < 60 else '偏集中'}。")

    conclusions.append(f"3. {len(sec3)}个重点SKU中，GMV环比{gmv_up}涨{gmv_down}跌，转化率环比{cvr_up}涨{cvr_down}跌，{'转化效率整体改善' if cvr_up > cvr_down else '转化效率承压，需重点排查'}。")
    conclusions.append(f"4. 重点SKU平均退款率{refund_current:.1f}%（环比{refund_current-refund_hb:+.1f}pct/同比{refund_current-refund_tb:+.1f}pct），{'退款率上升，需排查品控和物流' if refund_current > refund_hb else '退款率可控'}。")

    if len(sec6) > 0:
        top_lvl_name = sec6.iloc[0]['段位']
        conclusions.append(f"5. {top_lvl_name}GMV占比最高（{sec6.iloc[0]['GMV占比(%)']:.1f}%），是重点SKU核心成交段位，UV价值{sec6.iloc[0]['UV价值']:.2f}元。")

    if len(spec_big) > 0 and len(spec_small) > 0:
        sb_cvr = spec_big.iloc[0]['转化率(%)']
        ss_cvr = spec_small.iloc[0]['转化率(%)']
        conclusions.append(f"6. 正装规格占GMV {spec_big.iloc[0]['GMV占比(%)']:.1f}%，小罐规格转化率{ss_cvr:.2f}%{'高于' if ss_cvr > sb_cvr else '低于'}正装的{sb_cvr:.2f}%，{'小罐拉新效果突出' if ss_cvr > sb_cvr else '小罐转化需优化'}。")

    return {
        'summary': summary_text,
        'sec1': s1_summary,
        'sec2': s2_summary,
        'sec3': s3_summary,
        'sec6': s6_summary,
        'sec7': s7_summary,
        'conclusions': conclusions,
    }


def write_report_3d(output_file, sheet_name, sec1, sec2, sec3, sec6, sec7, summaries,
                    period_labels, df_current, df_hb, df_tb, key_current, key_hb, key_tb):
    """将三维度分析结果写入Excel sheet"""
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = load_workbook(output_file)
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    # 样式
    font_title = Font(name='微软雅黑', size=14, bold=True, color='FFFFFF')
    font_subtitle = Font(name='微软雅黑', size=11, bold=False, color='000000')
    font_header = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    font_data = Font(name='微软雅黑', size=11, color='000000')
    font_summary = Font(name='微软雅黑', size=11, bold=True, color='000000', italic=True)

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

    def write_section_title(ws, row, text):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
        cell = ws.cell(row=row, column=1, value=text)
        cell.font = font_title
        cell.fill = fill_title
        cell.alignment = align_left
        return row + 1

    def write_summary_row(ws, row, text, col_span=10):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_span)
        cell = ws.cell(row=row, column=1, value=text)
        cell.font = font_summary
        cell.fill = fill_summary
        cell.alignment = align_left
        return row + 1

    def write_dataframe(ws, start_row, df, start_col=1):
        for col_idx, col_name in enumerate(df.columns, start=start_col):
            cell = ws.cell(row=start_row, column=col_idx, value=col_name)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = thin_border
        for row_idx, row_data in enumerate(df.values, start=start_row+1):
            for col_idx, value in enumerate(row_data, start=start_col):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.font = font_data
                cell.alignment = align_center if isinstance(value, (int, float)) else align_left
                cell.border = thin_border
                if (row_idx - start_row) % 2 == 0:
                    cell.fill = fill_alt
        return start_row + len(df) + 1

    row = 1

    # 大标题
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    cell = ws.cell(row=row, column=1, value=f"金领冠官方旗舰店 重点SKU运营分析（{period_labels['current']} vs {period_labels['hb']} vs {period_labels['tb']}）")
    cell.font = Font(name='微软雅黑', size=16, bold=True)
    cell.alignment = align_left
    row += 1

    # 副标题
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    cell = ws.cell(row=row, column=1, value=f"数据周期：{period_labels['current_full']} vs {period_labels['hb_full']} vs {period_labels['tb_full']}")
    cell.font = font_subtitle
    cell.alignment = align_left
    row += 2

    # 汇总总结
    row = write_summary_row(ws, row, f"【汇总总结】{summaries['summary']}", 10)
    row += 1

    # 板块一
    row = write_section_title(ws, row, '一、重点SKU占店铺整体比例')
    row = write_dataframe(ws, row, sec1)
    row = write_summary_row(ws, row, f"【小结】{summaries['sec1']}", 10)
    row += 1

    # 板块二
    row = write_section_title(ws, row, '二、重点SKU占各自系列比例（有重点SKU的系列，按当期GMV排序）')
    row = write_dataframe(ws, row, sec2)
    row = write_summary_row(ws, row, f"【小结】{summaries['sec2']}", 10)
    row += 1

    # 板块三
    row = write_section_title(ws, row, '三、重点SKU明细及多期表现')
    row = write_dataframe(ws, row, sec3)
    row = write_summary_row(ws, row, f"【小结】{summaries['sec3']}", 10)
    row += 1

    # 板块四：核心结论
    row = write_section_title(ws, row, '四、核心结论')
    for c in summaries['conclusions']:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
        cell = ws.cell(row=row, column=1, value=c)
        cell.font = font_data
        cell.alignment = align_left
        row += 1
    row += 1

    # 板块五：段位结构
    if sec6 is not None and len(sec6) > 0:
        row = write_section_title(ws, row, '五、段位结构分析')
        row = write_dataframe(ws, row, sec6)
        row = write_summary_row(ws, row, f"【小结】{summaries['sec6']}", 10)
        row += 1

    # 板块六：规格结构
    if sec7 is not None and len(sec7) > 0:
        row = write_section_title(ws, row, '六、规格结构分析')
        row = write_dataframe(ws, row, sec7)
        row = write_summary_row(ws, row, f"【小结】{summaries['sec7']}", 10)
        row += 1

    # 板块七：策略建议（放最后）
    row = write_section_title(ws, row, '七、策略建议')
    strategies = [
        "P0 | 立即执行",
        "  1. 对转化率下跌的重点SKU逐一排查详情页加载速度、卖点呈现、促销信息清晰度",
        "  2. GMV下跌的SKU中，对跌幅>20%的SKU启动紧急价格诊断和竞品监控",
        "  3. 重点SKU推广ROI低于均值的，立即调整投放预算分配，优先保障高转化SKU",
        "P1 | 本周执行",
        "  4. 针对主力段位重点SKU，优化搜索关键词和推荐流量承接页面",
        "  5. 加大小罐规格在试用装/新客场景的投放力度，利用其高转化率优势拉新",
        "  6. 对退款率高于均值的重点SKU，联合客服和品控部门排查退货原因TOP3",
        "P2 | 本月规划",
        "  7. 建立重点SKU日监控机制，追踪UV、转化率、退款率三项核心指标异常波动",
        "  8. 针对重点SKU占比较低的系列，评估是否调整重点SKU清单",
    ]
    for s in strategies:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
        cell = ws.cell(row=row, column=1, value=s)
        cell.font = font_data
        cell.alignment = align_left
        if s.startswith('P'):
            cell.font = Font(name='微软雅黑', size=11, bold=True, color='1F4E79')
        row += 1

    # 列宽
    for col in range(1, 20):
        ws.column_dimensions[get_column_letter(col)].width = 18

    # 冻结首行
    ws.freeze_panes = 'A2'

    wb.save(output_file)
    print(f"三维度分析报告已写入: {output_file} -> {sheet_name}")

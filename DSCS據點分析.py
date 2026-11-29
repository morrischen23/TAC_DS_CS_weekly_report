"""DSCS據點分析 — DS + CS 三區週報圖表合併版.

由「三區週報圖表PY.py」(DS) 與「CS三區週報圖表PY.py」(CS) 機械合併,
繪圖函式各自保留 (DS_* / CS_* 命名空間), __main__ 依序執行 DS 段與 CS 段.
讀取: DSCS逾期比統計.XLSX (工作表 DS中古車/DS新車/DS機車/DS_區部/CS全/CS_區部/CS全_1/CS_區部_1).
輸出: DSCS據點週報PDF 資料夾 (DS 5 PDF + CS 3 PDF + CS PNG),
      DS_據點週報.html / CS_據點週報.html (根目錄).
"""
import sys
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    sys.stderr.reconfigure(encoding="utf-8", errors="backslashreplace")
except Exception:
    pass

BASE_DIR = r"D:\OPENCODE\TAC週報\DSCS據點週報"
PDF_DIR = BASE_DIR + r"\DSCS據點週報PDF"
DSCS_XLSX = BASE_DIR + r"\DSCS逾期比統計.XLSX"

import pandas as pd
import numpy as np
import os
import json

# --- PDF 繪圖所需套件 ---
import matplotlib.pyplot as plt
import matplotlib.patheffects as path_effects
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.lines import Line2D
from matplotlib.patches import Patch
from adjustText import adjust_text

# --- HTML 互動繪圖所需套件 ---
import plotly.graph_objects as go
from plotly.subplots import make_subplots

# --- 1. 設置 Matplotlib 字體 (PDF用) ---
try:
    plt.rcParams['font.sans-serif'] = ['Microsoft JhengHei']
    plt.rcParams['axes.unicode_minus'] = False
except Exception:
    print("警告：找不到微軟正黑體，PDF 中的中文字體可能無法正常顯示。")

# --- 設定常數 ---
DS_REGION_MAP = {
    'DS北一': '北一區', 'DS北二': '北一區', 'DS北三': '北一區', 'DS北四': '北一區', 'DS北五': '北一區', 'DS北六': '北一區', 'DS新北': '北一區',
    'DS桃一': '北二區', 'DS桃二': '北二區', 'DS桃三': '北二區', 'DS桃四': '北二區', 'DS桃五': '北二區', 'DS竹苗': '北二區',
    'DS中一': '中區', 'DS中二': '中區', 'DS中三': '中區', 'DS中四': '中區', 'DS彰投': '中區', 'DS雲嘉': '中區',
    'DS南一': '南區', 'DS南二': '南區', 'DS南三': '南區', 'DS南四': '南區', 'DS高一': '南區', 'DS高二': '南區', 'DS高三': '南區', 'DS高四': '南區', 'DS屏東': '南區'
}

DS_GROUPS_TO_PLOT = {
    "北一區A": ['DS北一', 'DS北二', 'DS北三'], "北一區B": ['DS北四', 'DS北五', 'DS北六', 'DS新北'],
    "北二區A": ['DS桃一', 'DS桃二', 'DS桃三'], "北二區B": ['DS桃四', 'DS桃五', 'DS竹苗'],
    "中區A": ['DS中一', 'DS中二', 'DS中三'], "中區B": ['DS中四', 'DS彰投', 'DS雲嘉'],
    "南區A": ['DS南一', 'DS南二', 'DS南三', 'DS南四'], "南區B": ['DS高一', 'DS高二', 'DS高三'], "南區C": ['DS高四', 'DS屏東']
}

REGION_SUBGROUPS = {
    "北一區": ["北一區A", "北一區B"], "北二區": ["北二區A", "北二區B"],
    "中區": ["中區A", "中區B"], "南區": ["南區A", "南區B", "南區C"]
}

DS_DATA_CATEGORIES = {
    "DS全車系": ["DS中古車", "DS新車", "DS機車"],
    "DS中古車": ["DS中古車"],
    "DS新車": ["DS新車"]
}

# --- 2. 資料讀取與彙總函數 ---
def load_and_aggregate_data(filepath, sheet_names_to_sum):
    combined_df = pd.DataFrame()
    for sheet_name in sheet_names_to_sum:
        try:
            df = pd.read_excel(filepath, sheet_name=sheet_name)
            if 'DS 組別' in df.columns:
                df = df[df['DS 組別'] != '小計'].copy()
                combined_df = pd.concat([combined_df, df], ignore_index=True)
        except Exception:
            continue
            
    if combined_df.empty: return None
    
    grouping_cols_ds = ['每年週數', '日期', 'DS 組別']
    agg_cols = {'總放款金額': 'sum', '30天以上逾期金額': 'sum', '當年新增呆帳金額': 'sum', '每週新增呆帳金額': 'sum'}
    for col in agg_cols.keys():
        if col in combined_df.columns:
            if pd.api.types.is_string_dtype(combined_df[col]):
                 combined_df[col] = combined_df[col].str.replace('[%,]', '', regex=True)
            combined_df[col] = pd.to_numeric(combined_df[col], errors='coerce')
            
    df_ds = combined_df.groupby(grouping_cols_ds).agg(agg_cols).reset_index()
    df_ds['year'] = pd.to_numeric(df_ds['每年週數'].str.extract(r'(\d+)年')[0], errors='coerce') + 2000
    df_ds['week'] = pd.to_numeric(df_ds['每年週數'].str.extract(r'第(\d+)週')[0], errors='coerce')
    df_ds = df_ds.dropna(subset=['year', 'week'])
    df_ds['DS區部'] = df_ds['DS 組別'].map(DS_REGION_MAP)
    df_ds['金額逾期比'] = df_ds['30天以上逾期金額'] / df_ds['總放款金額']
    df_ds['新增呆帳金額比'] = df_ds['當年新增呆帳金額'] / df_ds['總放款金額']
    df_ds['actual_periods'] = df_ds.groupby('DS 組別')['每年週數'].transform('nunique')
    df_ds['base_weeks'] = df_ds['actual_periods'].apply(lambda x: 52 if x >= 52 else x)
    df_ds['分母'] = df_ds.groupby('DS 組別')['總放款金額'].transform(lambda x: x.rolling(52, min_periods=1).mean())
    df_ds['分子'] = (df_ds['當年新增呆帳金額'] / df_ds['week']) * df_ds['base_weeks']
    df_ds['年化呆帳率'] = df_ds['分子'] / df_ds['分母']
    
    grouping_cols_region = ['每年週數', '日期', 'year', 'week', 'DS區部']
    df_region = df_ds.groupby(grouping_cols_region).agg(agg_cols).reset_index()
    df_region['金額逾期比'] = df_region['30天以上逾期金額'] / df_region['總放款金額']
    df_region['actual_periods'] = df_region.groupby('DS區部')['每年週數'].transform('nunique')
    df_region['base_weeks'] = df_region['actual_periods'].apply(lambda x: 52 if x >= 52 else x)
    df_region['分母'] = df_region.groupby('DS區部')['總放款金額'].transform(lambda x: x.rolling(52, min_periods=1).mean())
    df_region['分子'] = (df_region['當年新增呆帳金額'] / df_region['week']) * df_region['base_weeks']
    df_region['年化呆帳率'] = df_region['分子'] / df_region['分母']
    
    return df_ds, df_region

# ================== PDF 繪圖邏輯 (原封不動) ==================
def draw_single_chart_pdf(ax, chart_type, group_df, all_weeks, ylims, category_name):
    df_2025 = group_df[group_df['year'] == 2025].set_index('week')
    df_2026 = group_df[group_df['year'] == 2026].set_index('week')
    x_indices = np.arange(len(all_weeks))
    bar_width = 0.4
    
    label_fontsize = 9 if category_name == "DS新車" else 15
    label_font_props = {'fontsize': label_fontsize, 'fontweight': 'bold', 'color': 'black', 'ha': 'center', 'va': 'bottom', 'zorder': 5}
    line_pe = [path_effects.Stroke(linewidth=4, foreground='white'), path_effects.Normal()]
    texts_to_adjust = []
    
    last_week_2025 = df_2025.index.max() if not df_2025.empty else None
    last_week_2026 = df_2026.index.max() if not df_2026.empty else None
    
    if chart_type == 'asset':
        ax.set_title("【資產餘額】", fontsize=14, pad=10)
        ax.bar(x_indices - bar_width/2, df_2025.reindex(all_weeks)['總放款金額'], width=bar_width, color='darkgrey', zorder=2)
        ax.bar(x_indices + bar_width/2, df_2026.reindex(all_weeks)['總放款金額'], width=bar_width, color='red', zorder=2)
        y_max = ylims['asset_max'] if ylims['asset_max'] > 0 else 10000000
        ax.set_ylim(0, y_max * 1.25)
        ax.yaxis.set_major_formatter(lambda x, pos: f'{x/100000000:,.1f}億' if pd.notna(x) else '')
        if last_week_2025 and pd.notna(df_2025.loc[last_week_2025, '總放款金額']):
            texts_to_adjust.append(ax.text(all_weeks.index(last_week_2025) - bar_width/2, df_2025.loc[last_week_2025, '總放款金額'], f"{df_2025.loc[last_week_2025, '總放款金額']/100000000:.1f}億", **label_font_props))
        if last_week_2026 and pd.notna(df_2026.loc[last_week_2026, '總放款金額']):
            texts_to_adjust.append(ax.text(all_weeks.index(last_week_2026) + bar_width/2, df_2026.loc[last_week_2026, '總放款金額'], f"{df_2026.loc[last_week_2026, '總放款金額']/100000000:.1f}億", **label_font_props))
            
    elif chart_type == 'overdue':
        ax.set_title("【30+逾期比】", fontsize=14, pad=10)
        ax_twin = ax.twinx()
        ax_twin.bar(x_indices - bar_width/2, df_2025.reindex(all_weeks)['30天以上逾期金額'], width=bar_width, color='darkgrey', zorder=2)
        ax_twin.bar(x_indices + bar_width/2, df_2026.reindex(all_weeks)['30天以上逾期金額'], width=bar_width, color='red', zorder=2)
        ax_twin.set_ylim(0, (ylims['overdue_amount_max'] if ylims['overdue_amount_max'] > 0 else 1000000) * (1.0 if ylims.get('is_amount_override', False) else 1.25))
        ax_twin.yaxis.set_major_formatter(lambda x, pos: f'{x/1000000:,.1f}M' if pd.notna(x) else '')
        ax.plot(x_indices, df_2025.reindex(all_weeks)['金額逾期比'], color='royalblue', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        ax.plot(x_indices, df_2026.reindex(all_weeks)['金額逾期比'], color='red', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        ax.set_ylim(0, (ylims['overdue_rate_max'] if ylims['overdue_rate_max'] > 0 else 0.05) * 1.25)
        ax.yaxis.set_major_formatter(lambda x, pos: f'{x*100:.2f}%' if pd.notna(x) else '')
        if last_week_2025 and pd.notna(df_2025.loc[last_week_2025, '金額逾期比']):
            texts_to_adjust.append(ax.text(all_weeks.index(last_week_2025), df_2025.loc[last_week_2025, '金額逾期比'], f" {df_2025.loc[last_week_2025, '金額逾期比']:.2%}", **label_font_props))
        if last_week_2026 and pd.notna(df_2026.loc[last_week_2026, '金額逾期比']):
            texts_to_adjust.append(ax.text(all_weeks.index(last_week_2026), df_2026.loc[last_week_2026, '金額逾期比'], f" {df_2026.loc[last_week_2026, '金額逾期比']:.2%}", **label_font_props))
            
    elif chart_type == 'bad_debt':
        ax.set_title("【呆帳率】", fontsize=14, pad=10)
        ax_twin = ax.twinx()
        ax_twin.bar(x_indices - bar_width/2, df_2025.reindex(all_weeks)['每週新增呆帳金額'], width=bar_width, color='darkgrey', zorder=2)
        ax_twin.bar(x_indices + bar_width/2, df_2026.reindex(all_weeks)['每週新增呆帳金額'], width=bar_width, color='red', zorder=2)
        ax_twin.set_ylim(0, (ylims['weekly_bad_debt_max'] if ylims['weekly_bad_debt_max'] > 0 else 1000000) * 1.25)
        ax_twin.yaxis.set_major_formatter(lambda x, pos: f'{x/1000000:,.1f}M' if pd.notna(x) else '')
        ax.plot(x_indices, df_2025.reindex(all_weeks)['年化呆帳率'], color='royalblue', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        ax.plot(x_indices, df_2026.reindex(all_weeks)['年化呆帳率'], color='red', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        ax.set_ylim(0, ylims['annual_bad_debt_rate_max'])
        ax.yaxis.set_major_formatter(lambda x, pos: f'{x*100:.2f}%' if pd.notna(x) else '')
        if last_week_2025 and pd.notna(df_2025.loc[last_week_2025, '年化呆帳率']):
            texts_to_adjust.append(ax.text(all_weeks.index(last_week_2025), df_2025.loc[last_week_2025, '年化呆帳率'], f" {df_2025.loc[last_week_2025, '年化呆帳率']:.2%}", **label_font_props))
        if last_week_2026 and pd.notna(df_2026.loc[last_week_2026, '年化呆帳率']):
            texts_to_adjust.append(ax.text(all_weeks.index(last_week_2026), df_2026.loc[last_week_2026, '年化呆帳率'], f" {df_2026.loc[last_week_2026, '年化呆帳率']:.2%}", **label_font_props))
            
    ax.grid(axis='y', linestyle='--', alpha=0.7)
    ax.set_xticks(np.arange(len(all_weeks)))
    ax.set_xticklabels([f'W{i}' for i in all_weeks], rotation=90)
    for index, label in enumerate(ax.get_xticklabels()):
        if index % 2 != 0 and index != len(all_weeks) - 1: label.set_visible(False)
    if texts_to_adjust: adjust_text(texts_to_adjust, ax=ax)

def generate_pdf_figure(df_source, group_col_name, category_name, dashboard_title, target_entities):
    df_dashboard = df_source[df_source[group_col_name].isin(target_entities)].copy()
    if df_dashboard.empty: return None
        
    ylims = {
        'asset_max': df_dashboard.groupby(group_col_name)['總放款金額'].max().max() if pd.notna(df_dashboard['總放款金額'].max()) else 0,
        'overdue_amount_max': df_dashboard.groupby(group_col_name)['30天以上逾期金額'].max().max() if pd.notna(df_dashboard['30天以上逾期金額'].max()) else 0,
        'overdue_rate_max': df_dashboard.groupby(group_col_name)['金額逾期比'].max().max() if pd.notna(df_dashboard['金額逾期比'].max()) else 0,
        'weekly_bad_debt_max': df_dashboard.groupby(group_col_name)['每週新增呆帳金額'].max().max() if pd.notna(df_dashboard['每週新增呆帳金額'].max()) else 0,
        'annual_bad_debt_rate_max': 0.035, 'is_amount_override': False
    }
    
    if group_col_name == 'DS區部':
        ylims['overdue_amount_max'] = 225000000; ylims['is_amount_override'] = True
    elif category_name in ["DS全車系", "DS中古車"] and group_col_name == 'DS 組別':
        ylims['annual_bad_debt_rate_max'] = 0.06; ylims['overdue_amount_max'] = 70000000; ylims['is_amount_override'] = True
        
    num_cols = len(target_entities)
    fig = plt.figure(figsize=(10 * num_cols, 22))
    grid_spec = {}
    col_width = 0.8 / num_cols
    x_starts = [0.05 + i * (col_width + 0.03) for i in range(num_cols)]
    
    for row in range(3):
        y_starts = [0.68, 0.40, 0.12]
        for col in range(num_cols):
            grid_spec[(row, col)] = [x_starts[col], y_starts[row], col_width, 0.22]
            
    all_weeks_global = sorted(list(set(df_source['week'].astype(int))))
    for j, entity in enumerate(target_entities):
        entity_df = df_dashboard[df_dashboard[group_col_name] == entity].copy()
        draw_single_chart_pdf(fig.add_axes(grid_spec[(0, j)]), 'asset', entity_df, all_weeks_global, ylims, category_name)
        draw_single_chart_pdf(fig.add_axes(grid_spec[(1, j)]), 'overdue', entity_df, all_weeks_global, ylims, category_name)
        draw_single_chart_pdf(fig.add_axes(grid_spec[(2, j)]), 'bad_debt', entity_df, all_weeks_global, ylims, category_name)
        
    fig.suptitle(f'【{category_name}】{dashboard_title}', fontsize=40, y=0.99, fontweight='bold')
    for j, entity in enumerate(target_entities):
        fig.text(x_starts[j] + col_width/2, 0.92, f"【{entity}】", ha='center', fontsize=24, fontweight='bold', color='darkblue')
        
    legend_elements = [
        Patch(facecolor='darkgrey', label='2025年金額'), Patch(facecolor='red', label='2026年金額'),
        Line2D([0], [0], color='royalblue', lw=2.5, marker='.', label='2025年比率'), Line2D([0], [0], color='red', lw=2.5, marker='.', label='2026年比率')
    ]
    fig.legend(handles=legend_elements, loc='lower center', ncol=4, bbox_to_anchor=(0.5, 0.01), fontsize=18)
    return fig

# ================== 【終極修復】取得封裝好的 HTML 字串 ==================
def get_iframe_data(df_source, group_col_name, category_name, dashboard_title, target_entities_2d):
    all_target_entities = [ent for sublist in target_entities_2d for ent in sublist]
    df_dashboard = df_source[df_source[group_col_name].isin(all_target_entities)].copy()
    if df_dashboard.empty: return None
        
    ylims = {
        'asset_max': df_dashboard.groupby(group_col_name)['總放款金額'].max().max() if pd.notna(df_dashboard['總放款金額'].max()) else 0,
        'overdue_amount_max': df_dashboard.groupby(group_col_name)['30天以上逾期金額'].max().max() if pd.notna(df_dashboard['30天以上逾期金額'].max()) else 0,
        'overdue_rate_max': df_dashboard.groupby(group_col_name)['金額逾期比'].max().max() if pd.notna(df_dashboard['金額逾期比'].max()) else 0,
        'weekly_bad_debt_max': df_dashboard.groupby(group_col_name)['每週新增呆帳金額'].max().max() if pd.notna(df_dashboard['每週新增呆帳金額'].max()) else 0,
        'annual_bad_debt_rate_max': 0.035, 'is_amount_override': False
    }
    
    if group_col_name == 'DS區部':
        ylims['overdue_amount_max'] = 225000000; ylims['is_amount_override'] = True
    elif category_name in ["DS全車系", "DS中古車"] and group_col_name == 'DS 組別':
        ylims['annual_bad_debt_rate_max'] = 0.06; ylims['overdue_amount_max'] = 70000000; ylims['is_amount_override'] = True
    
    num_subgroups = len(target_entities_2d)
    max_cols = max(len(subgroup) for subgroup in target_entities_2d)
    total_rows = 3 * num_subgroups
    
    titles = []
    specs = []
    for sg_idx, subgroup in enumerate(target_entities_2d):
        specs.append([{"secondary_y": False}] * max_cols)
        for i in range(max_cols):
            titles.append(f"<span style='color:darkblue; font-size:24px;'><b>【{subgroup[i]}】</b></span><br>【資產餘額】" if i < len(subgroup) else "")
        specs.append([{"secondary_y": True}] * max_cols)
        for i in range(max_cols):
            titles.append("【30+逾期比】" if i < len(subgroup) else "")
        specs.append([{"secondary_y": True}] * max_cols)
        for i in range(max_cols):
            titles.append("【呆帳率】" if i < len(subgroup) else "")
            
    # 【版面間距設定】適中留白，避免擠壓
    fig = make_subplots(rows=total_rows, cols=max_cols, subplot_titles=titles, specs=specs, 
                        vertical_spacing=0.06, horizontal_spacing=0.04)
                        
    all_weeks = sorted(list(set(df_source['week'].astype(int))))
    x_tick_text = [f"W{w}" if i % 2 == 0 or i == len(all_weeks)-1 else "" for i, w in enumerate(all_weeks)]
    
    for sg_idx, subgroup in enumerate(target_entities_2d):
        row_offset = sg_idx * 3
        for j, entity in enumerate(subgroup):
            col = j + 1
            row_asset, row_overdue, row_bad_debt = row_offset + 1, row_offset + 2, row_offset + 3
            
            entity_df = df_dashboard[df_dashboard[group_col_name] == entity].copy()
            # 【安全讀取】使用 reset_index() 以利安全的數值擷取
            df_2025 = entity_df[entity_df['year'] == 2025].set_index('week').reindex(all_weeks).reset_index()
            df_2026 = entity_df[entity_df['year'] == 2026].set_index('week').reindex(all_weeks).reset_index()
            show_leg = (sg_idx == 0 and j == 0)
            
            fig.add_trace(go.Bar(x=df_2025['week'], y=df_2025['總放款金額'], name='2025年金額', marker_color='darkgrey', legendgroup='2025amt', showlegend=show_leg), row=row_asset, col=col)
            fig.add_trace(go.Bar(x=df_2026['week'], y=df_2026['總放款金額'], name='2026年金額', marker_color='red', legendgroup='2026amt', showlegend=show_leg), row=row_asset, col=col)
            fig.add_trace(go.Bar(x=df_2025['week'], y=df_2025['30天以上逾期金額'], name='2025逾期金額', marker_color='lightgrey', legendgroup='2025ov', showlegend=False), row=row_overdue, col=col, secondary_y=False)
            fig.add_trace(go.Bar(x=df_2026['week'], y=df_2026['30天以上逾期金額'], name='2026逾期金額', marker_color='lightcoral', legendgroup='2026ov', showlegend=False), row=row_overdue, col=col, secondary_y=False)
            fig.add_trace(go.Scatter(x=df_2025['week'], y=df_2025['金額逾期比'], name='2025年比率', line=dict(color='royalblue', width=3), legendgroup='2025rate', showlegend=show_leg), row=row_overdue, col=col, secondary_y=True)
            fig.add_trace(go.Scatter(x=df_2026['week'], y=df_2026['金額逾期比'], name='2026年比率', line=dict(color='darkred', width=3), legendgroup='2026rate', showlegend=show_leg), row=row_overdue, col=col, secondary_y=True)
            fig.add_trace(go.Bar(x=df_2025['week'], y=df_2025['每週新增呆帳金額'], name='2025呆帳金額', marker_color='lightgrey', legendgroup='2025bd', showlegend=False), row=row_bad_debt, col=col, secondary_y=False)
            fig.add_trace(go.Bar(x=df_2026['week'], y=df_2026['每週新增呆帳金額'], name='2026呆帳金額', marker_color='lightcoral', legendgroup='2026bd', showlegend=False), row=row_bad_debt, col=col, secondary_y=False)
            fig.add_trace(go.Scatter(x=df_2025['week'], y=df_2025['年化呆帳率'], name='2025呆帳率', line=dict(color='royalblue', width=3), legendgroup='2025rate_bd', showlegend=False), row=row_bad_debt, col=col, secondary_y=True)
            fig.add_trace(go.Scatter(x=df_2026['week'], y=df_2026['年化呆帳率'], name='2026呆帳率', line=dict(color='darkred', width=3), legendgroup='2026rate_bd', showlegend=False), row=row_bad_debt, col=col, secondary_y=True)
            
            # --- 【全新極度安全】數字標示邏輯，背景微白透明以防遮擋 ---
            def add_annotation(year_df, color, x_shift):
                if not year_df.empty:
                    # 過濾出有真實資料的行
                    valid_data = year_df.dropna(subset=['總放款金額', '金額逾期比', '年化呆帳率'], how='all')
                    if not valid_data.empty:
                        # 取得最後一筆有效資料 (2025的最後一週，或2026的最新一週)
                        last_row = valid_data.iloc[-1]
                        last_week = last_row['week']
                        
                        # 資產
                        asset_val = last_row['總放款金額']
                        if pd.notna(asset_val):
                            fig.add_annotation(x=last_week, y=asset_val, text=f"<b>{asset_val/1e8:.1f}億</b>", 
                                               showarrow=False, xshift=x_shift, yshift=15, 
                                               font=dict(color=color, size=14, family="Arial"), 
                                               bgcolor="rgba(255,255,255,0.75)", row=row_asset, col=col)
                        # 逾期
                        overdue_val = last_row['金額逾期比']
                        if pd.notna(overdue_val):
                            fig.add_annotation(x=last_week, y=overdue_val, text=f"<b>{overdue_val:.2%}</b>", 
                                               showarrow=False, xshift=x_shift, yshift=15, 
                                               font=dict(color=color, size=14, family="Arial"), 
                                               bgcolor="rgba(255,255,255,0.75)", row=row_overdue, col=col, secondary_y=True)
                        # 呆帳
                        bad_debt_val = last_row['年化呆帳率']
                        if pd.notna(bad_debt_val):
                            fig.add_annotation(x=last_week, y=bad_debt_val, text=f"<b>{bad_debt_val:.2%}</b>", 
                                               showarrow=False, xshift=x_shift, yshift=15, 
                                               font=dict(color=color, size=14, family="Arial"), 
                                               bgcolor="rgba(255,255,255,0.75)", row=row_bad_debt, col=col, secondary_y=True)
            
            # 2025 往左平移，2026 往右平移，保證視覺上絕不重疊
            add_annotation(df_2025, 'royalblue', -28)
            add_annotation(df_2026, 'darkred', 28)
            
            y_max_asset = ylims['asset_max'] if ylims['asset_max'] > 0 else 10000000
            fig.update_yaxes(range=[0, y_max_asset * 1.25], tickformat=".2s", row=row_asset, col=col)
            y_max_ov_amt = ylims['overdue_amount_max'] if ylims['overdue_amount_max'] > 0 else 1000000
            mul_amt = 1.0 if ylims.get('is_amount_override', False) else 1.25
            fig.update_yaxes(range=[0, y_max_ov_amt * mul_amt], tickformat=".2s", secondary_y=False, row=row_overdue, col=col)
            y_max_ov_rate = ylims['overdue_rate_max'] if ylims['overdue_rate_max'] > 0 else 0.05
            fig.update_yaxes(range=[0, y_max_ov_rate * 1.25], tickformat=".2%", secondary_y=True, row=row_overdue, col=col)
            y_max_bd_amt = ylims['weekly_bad_debt_max'] if ylims['weekly_bad_debt_max'] > 0 else 1000000
            fig.update_yaxes(range=[0, y_max_bd_amt * 1.25], tickformat=".2s", secondary_y=False, row=row_bad_debt, col=col)
            fig.update_yaxes(range=[0, ylims['annual_bad_debt_rate_max']], tickformat=".2%", secondary_y=True, row=row_bad_debt, col=col)
            
            # 關閉上半部的 X 軸標籤，保持畫面清爽
            fig.update_xaxes(showticklabels=False, row=row_asset, col=col)
            fig.update_xaxes(showticklabels=False, row=row_overdue, col=col)
            fig.update_xaxes(tickvals=all_weeks, ticktext=x_tick_text, row=row_bad_debt, col=col)

    # 關閉空白子圖
    for sg_idx, subgroup in enumerate(target_entities_2d):
        row_offset = sg_idx * 3
        for j in range(len(subgroup), max_cols):
            col = j + 1
            for r in [row_offset + 1, row_offset + 2, row_offset + 3]:
                fig.update_xaxes(visible=False, row=r, col=col)
                fig.update_yaxes(visible=False, secondary_y=False, row=r, col=col)
                fig.update_yaxes(visible=False, secondary_y=True, row=r, col=col)
    
    # 【高度縮減設計】符合要求，較原版 2200 縮短
    height_per_subgroup = 825 
    total_height = max(900, height_per_subgroup * num_subgroups)
    fixed_width = max(1200, 500 * max_cols)
    
    fig.update_layout(height=total_height, width=fixed_width, title_text=f"<b>【{category_name}】{dashboard_title}</b>", 
                      title_x=0.5, title_y=0.98, title_font=dict(size=32, color='black'), 
                      barmode='group', hovermode='x unified', 
                      legend=dict(orientation="h", yanchor="top", y=-0.04, xanchor="center", x=0.5), 
                      margin=dict(t=120, b=150, l=40, r=40))
    
    # 【終極防呆修復】: 安全地將子圖標題稍微往下挪，利用原本圖表頂部的空白收納標題，避免與上方重疊
    for ann in fig.layout.annotations:
        if getattr(ann, 'text', None) and "【DS" in ann.text:
            if getattr(ann, 'y', None) is not None:
                ann.y -= 0.012  # 安全微調，絕不會報錯當機
    
    html_str = fig.to_html(full_html=True, include_plotlyjs='cdn')
    html_str = html_str.replace('</head>', '<style>body{margin:0;padding:0;background:white;}</style></head>')
    
    return {"html": html_str, "height": total_height, "width": fixed_width}

# ================== 單一 HTML 檔建構 (使用 Iframe 沙盒技術) ==================
def build_single_html_dashboard(filepath, charts_data):
    safe_json_data = json.dumps(charts_data).replace('</script>', '<\\/script>')
    
    cat_tabs_html = ""
    for idx, cat in enumerate(charts_data.keys()):
        active_class = " active" if idx == 0 else ""
        cat_tabs_html += f'<button class="tablinks cat-link{active_class}" id="btn-{cat}" onclick="openCat(\'{cat}\')">{cat}</button>\n'
        
    subtabs_html = ""
    for cat in charts_data.keys():
        subtabs_html += f'<div class="sub-tab-group" id="subtabs-{cat}" style="display:none;">\n'
        for reg in charts_data[cat].keys():
            subtabs_html += f'<button class="tablinks reg-link" onclick="showChart(\'{cat}\', \'{reg}\', event)">{reg}</button>\n'
        subtabs_html += '</div>\n'

    full_html = f"""
    <!DOCTYPE html>
    <html lang="zh-TW">
    <head>
        <meta charset="utf-8">
        <title>📊 DS_據點週報</title>
        <style>
            body {{ font-family: 'Microsoft JhengHei', Arial, sans-serif; background-color: #f0f2f5; margin: 0; padding: 20px; }}
            h1 {{ text-align: center; color: #2c3e50; margin-bottom: 20px; }}
            .tab {{ overflow: hidden; background-color: #34495e; border-radius: 8px 8px 0 0; display: flex; justify-content: center; }}
            .tab button {{ background-color: inherit; border: none; outline: none; cursor: pointer; padding: 14px 30px; transition: 0.3s; font-size: 18px; color: white; font-weight: bold; }}
            .tab button:hover {{ background-color: #2c3e50; }}
            .tab button.active {{ background-color: #e74c3c; }}
            .sub-tab-group {{ display: flex; justify-content: center; background-color: #ecf0f1; border-bottom: 2px solid #bdc3c7; margin-bottom: 20px; }}
            .sub-tab-group button {{ background-color: inherit; border: none; outline: none; cursor: pointer; padding: 10px 20px; transition: 0.3s; font-size: 16px; color: #34495e; font-weight: bold; }}
            .sub-tab-group button:hover {{ background-color: #bdc3c7; }}
            .sub-tab-group button.active {{ color: #e74c3c; border-bottom: 3px solid #e74c3c; }}
            .iframe-wrapper {{ width: 100%; background: white; border-radius: 0 0 8px 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); overflow-x: auto; -webkit-overflow-scrolling: touch; }}
            iframe {{ border: none; display: block; transition: height 0.3s ease; }}
        </style>
    </head>
    <body>
        <h1>📊 DS_據點週報</h1>
        <div class="tab">{cat_tabs_html}</div>
        {subtabs_html}
        <div class="iframe-wrapper"><iframe id="main-iframe" srcdoc=""></iframe></div>
        <script>
            const chartsData = {safe_json_data};
            function openCat(catName) {{
                document.querySelectorAll('.cat-link').forEach(btn => btn.classList.remove('active'));
                document.getElementById('btn-' + catName).classList.add('active');
                document.querySelectorAll('.sub-tab-group').forEach(grp => {{
                    grp.style.display = (grp.id === 'subtabs-' + catName) ? 'flex' : 'none';
                }});
                const firstBtn = document.querySelector('#subtabs-' + catName + ' .reg-link');
                if (firstBtn) firstBtn.click();
            }}
            function showChart(catName, regName, evt) {{
                document.querySelectorAll('#subtabs-' + catName + ' .reg-link').forEach(btn => btn.classList.remove('active'));
                if (evt) evt.currentTarget.classList.add('active');
                const data = chartsData[catName][regName];
                const iframe = document.getElementById('main-iframe');
                iframe.style.height = data.height + 'px';
                iframe.style.width = Math.max(document.querySelector('.iframe-wrapper').clientWidth, data.width) + 'px';
                iframe.srcdoc = data.html;
            }}
            window.onload = function() {{
                const firstCatBtn = document.querySelector('.cat-link');
                if (firstCatBtn) firstCatBtn.click();
            }};
        </script>
    </body>
    </html>
    """
    with open(filepath, 'w', encoding='utf-8') as f:
        f.write(full_html)
    return True



# ================= CS 區 =================
import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
import os
import json
import matplotlib.patheffects as path_effects
from adjustText import adjust_text
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import Patch
from matplotlib.lines import Line2D

# --- CS 組別與區部設定 ---
CS_GROUPS_TO_PLOT = {
    "北區": ['北區電銷一課', '北區電銷二課', '北區電銷三課', '北區電銷四課'],
    "中區": ['中區電銷一課', '中區電銷二課', '中區電銷三課'],
    "南區": ['南區電銷一課', '南區電銷二課', '南區電銷三課']
}

CS_DATA_CATEGORIES = {
    "CS全": ["CS全"]
}

CS_REGION_MAP = {
    '北區電銷一課': '北區', '北區電銷二課': '北區', '北區電銷三課': '北區', '北區電銷四課': '北區',
    '中區電銷一課': '中區', '中區電銷二課': '中區', '中區電銷三課': '中區',
    '南區電銷一課': '南區', '南區電銷二課': '南區', '南區電銷三課': '南區'
}

# --- 2. 讀取並清理資料 ---
def load_and_clean_sheet(filepath, sheet_name):
    try:
        df = pd.read_excel(filepath, sheet_name=sheet_name)
        print(f"-> 成功讀取工作表: '{sheet_name}'")
    except Exception as e:
        print(f"錯誤：讀取檔案 '{filepath}' 的工作表 '{sheet_name}' 失敗: {e}")
        return None

    group_col = 'CS區部' if 'CS區部' in df.columns else 'CS 組別'
    df = df[df[group_col] != '小計'].copy()
    df['year'] = pd.to_numeric(df['每年週數'].str.extract(r'(\d+)年')[0], errors='coerce') + 2000
    df['week'] = pd.to_numeric(df['每年週數'].str.extract(r'第(\d+)週')[0], errors='coerce')
    
    for col in ['金額逾期比', '新增呆帳金額比', '年化呆帳率']:
        if pd.api.types.is_string_dtype(df[col]):
            df[col] = df[col].str.replace('%', '', regex=True)
        df[col] = pd.to_numeric(df[col], errors='coerce')
        if not df[col].empty and not df[col].isnull().all() and df[col].max() > 1:
            df[col] /= 100
              
    return df.dropna(subset=['year', 'week'])

# --- 3. 單一格狀圖繪製邏輯 (Matplotlib for PDF/PNG - 維持不變) ---
def draw_single_chart(ax, chart_type, group_df, all_weeks, ylims, category_name):
    df_2025 = group_df[group_df['year'] == 2025].set_index('week')
    df_2026 = group_df[group_df['year'] == 2026].set_index('week')
    x_indices = np.arange(len(all_weeks))
    bar_width = 0.4
    label_fontsize = 15
    label_font_props = {'fontsize': label_fontsize, 'fontweight': 'bold', 'color': 'black', 'ha': 'center', 'va': 'bottom', 'zorder': 5}
    line_pe = [path_effects.Stroke(linewidth=4, foreground='white'), path_effects.Normal()]
    texts_to_adjust = []
    
    last_week_2025 = df_2025.index.max() if not df_2025.empty else None
    last_week_2026 = df_2026.index.max() if not df_2026.empty else None
    
    if chart_type == 'asset':
        ax.set_title("【資產餘額】", fontsize=14, pad=10)
        ax.bar(x_indices - bar_width/2, df_2025.reindex(all_weeks)['總放款金額'], width=bar_width, color='darkgrey', label='2025年', zorder=2)
        ax.bar(x_indices + bar_width/2, df_2026.reindex(all_weeks)['總放款金額'], width=bar_width, color='red', label='2026年', zorder=2)
        y_max = ylims.get('asset_max', 10000000)
        multiplier_asset = 1.0 if ylims.get('is_asset_override', False) else 1.25
        ax.set_ylim(0, y_max * multiplier_asset)
        ax.yaxis.set_major_formatter(lambda x, pos: f'{x/100000000:,.1f}億' if pd.notna(x) else '')
        ax.legend(loc='upper left')
        
        if last_week_2025 and pd.notna(df_2025.loc[last_week_2025, '總放款金額']):
            idx = all_weeks.index(last_week_2025); val = df_2025.loc[last_week_2025, '總放款金額']
            texts_to_adjust.append(ax.text(idx - bar_width/2, val, f'{val/100000000:.1f}億', **label_font_props))
        if last_week_2026 and pd.notna(df_2026.loc[last_week_2026, '總放款金額']):
            idx = all_weeks.index(last_week_2026); val = df_2026.loc[last_week_2026, '總放款金額']
            texts_to_adjust.append(ax.text(idx + bar_width/2, val, f'{val/100000000:.1f}億', **label_font_props))
            
    elif chart_type == 'overdue':
        ax.set_title("【30+逾期比】", fontsize=14, pad=10)
        ax_twin = ax.twinx()
        ax_twin.bar(x_indices - bar_width/2, df_2025.reindex(all_weeks)['30天以上逾期金額'], width=bar_width, color='darkgrey', zorder=2)
        ax_twin.bar(x_indices + bar_width/2, df_2026.reindex(all_weeks)['30天以上逾期金額'], width=bar_width, color='red', zorder=2)
        y_max_amt = ylims.get('overdue_amount_max', 1000000)
        multiplier_amt = 1.0 if ylims.get('is_amount_override', False) else 1.25
        ax_twin.set_ylim(0, y_max_amt * multiplier_amt)
        ax_twin.yaxis.set_major_formatter(lambda x, pos: f'{x/1000000:,.1f}M' if pd.notna(x) else '')
        
        ax.plot(x_indices, df_2025.reindex(all_weeks)['金額逾期比'], color='royalblue', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        ax.plot(x_indices, df_2026.reindex(all_weeks)['金額逾期比'], color='red', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        y_max_rate = ylims.get('overdue_rate_max', 0.05)
        multiplier_rate = 1.0 if ylims.get('is_rate_override', False) else 1.25
        ax.set_ylim(0, y_max_rate * multiplier_rate)
        ax.yaxis.set_major_formatter(lambda x, pos: f'{x*100:.2f}%' if pd.notna(x) else '')
        
        if last_week_2025 and pd.notna(df_2025.loc[last_week_2025, '金額逾期比']):
            idx = all_weeks.index(last_week_2025); val_line = df_2025.loc[last_week_2025, '金額逾期比']
            texts_to_adjust.append(ax.text(idx, val_line, f" {val_line:.2%}", **label_font_props))
            val_bar = df_2025.loc[last_week_2025, '30天以上逾期金額']
            if pd.notna(val_bar): texts_to_adjust.append(ax_twin.text(idx - bar_width/2, val_bar, f'{val_bar/1000000:.1f}M', **label_font_props))
        if last_week_2026 and pd.notna(df_2026.loc[last_week_2026, '金額逾期比']):
            idx = all_weeks.index(last_week_2026); val_line = df_2026.loc[last_week_2026, '金額逾期比']
            texts_to_adjust.append(ax.text(idx, val_line, f" {val_line:.2%}", **label_font_props))
            val_bar = df_2026.loc[last_week_2026, '30天以上逾期金額']
            if pd.notna(val_bar): texts_to_adjust.append(ax_twin.text(idx + bar_width/2, val_bar, f'{val_bar/1000000:.1f}M', **label_font_props))
            
    elif chart_type == 'bad_debt':
        ax.set_title("【呆帳率】", fontsize=14, pad=10)
        ax_twin = ax.twinx()
        ax_twin.bar(x_indices - bar_width/2, df_2025.reindex(all_weeks)['每週新增呆帳金額'], width=bar_width, color='darkgrey', zorder=2)
        ax_twin.bar(x_indices + bar_width/2, df_2026.reindex(all_weeks)['每週新增呆帳金額'], width=bar_width, color='red', zorder=2)
        y_max_amt = ylims.get('weekly_bad_debt_max', 1000000)
        multiplier_amt = 1.0 if ylims.get('is_amount_override', False) else 1.25
        ax_twin.set_ylim(0, y_max_amt * multiplier_amt)
        ax_twin.yaxis.set_major_formatter(lambda x, pos: f'{x/1000000:,.1f}M' if pd.notna(x) else '')
        
        ax.plot(x_indices, df_2025.reindex(all_weeks)['年化呆帳率'], color='royalblue', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        ax.plot(x_indices, df_2026.reindex(all_weeks)['年化呆帳率'], color='red', marker='.', ls='-', lw=2.5, path_effects=line_pe, zorder=3)
        y_max_rate = ylims.get('annual_bad_debt_rate_max', 0.035)
        multiplier_rate = 1.0 if ylims.get('is_rate_override', False) else 1.25
        ax.set_ylim(0, y_max_rate * multiplier_rate)
        ax.yaxis.set_major_formatter(lambda x, pos: f'{x*100:.2f}%' if pd.notna(x) else '')
        
        if last_week_2025 and pd.notna(df_2025.loc[last_week_2025, '年化呆帳率']):
            idx = all_weeks.index(last_week_2025); val_line = df_2025.loc[last_week_2025, '年化呆帳率']
            texts_to_adjust.append(ax.text(idx, val_line, f" {val_line:.2%}", **label_font_props))
            val_bar = df_2025.loc[last_week_2025, '每週新增呆帳金額']
            if pd.notna(val_bar): texts_to_adjust.append(ax_twin.text(idx - bar_width/2, val_bar, f'{val_bar/1000000:.1f}M', **label_font_props))
        if last_week_2026 and pd.notna(df_2026.loc[last_week_2026, '年化呆帳率']):
            idx = all_weeks.index(last_week_2026); val_line = df_2026.loc[last_week_2026, '年化呆帳率']
            texts_to_adjust.append(ax.text(idx, val_line, f" {val_line:.2%}", **label_font_props))
            val_bar = df_2026.loc[last_week_2026, '每週新增呆帳金額']
            if pd.notna(val_bar): texts_to_adjust.append(ax_twin.text(idx + bar_width/2, val_bar, f'{val_bar/1000000:.1f}M', **label_font_props))
            
    ax.grid(axis='y', linestyle='--', alpha=0.7)
    x_ticks = [f'W{i}' for i in all_weeks]
    ax.set_xticks(np.arange(len(all_weeks)))
    ax.set_xticklabels(x_ticks, rotation=90)
    for index, label in enumerate(ax.get_xticklabels()):
        if index % 2 != 0 and index != len(all_weeks) - 1:
            label.set_visible(False)
    if texts_to_adjust:
        adjust_text(texts_to_adjust, ax=ax)

# --- 4. 生成整個儀表板共用函式 (Matplotlib for PDF/PNG - 維持不變) ---
def generate_dashboard(df_source, group_col_name, category_name, dashboard_title, target_entities, output_dir, file_prefix, pdf_pages=None):
    df_dashboard = df_source[df_source[group_col_name].isin(target_entities)].copy()
    if df_dashboard.empty:
        print(f"  -> 找不到 {dashboard_title} 相關資料，跳過。")
        return
    # --- Y 軸上限設定 ---
    ylims = {
        'asset_max': df_dashboard.groupby(group_col_name)['總放款金額'].max().max() if pd.notna(df_dashboard['總放款金額'].max()) else 0,
        'overdue_amount_max': df_dashboard.groupby(group_col_name)['30天以上逾期金額'].max().max() if pd.notna(df_dashboard['30天以上逾期金額'].max()) else 0,
        'overdue_rate_max': df_dashboard.groupby(group_col_name)['金額逾期比'].max().max() if pd.notna(df_dashboard['金額逾期比'].max()) else 0,
        'weekly_bad_debt_max': df_dashboard.groupby(group_col_name)['每週新增呆帳金額'].max().max() if pd.notna(df_dashboard['每週新增呆帳金額'].max()) else 0,
        'annual_bad_debt_rate_max': 0.035, 'is_amount_override': False, 'is_rate_override': False, 'is_asset_override': False
    }
    if group_col_name == 'CS區部':
        ylims['annual_bad_debt_rate_max'] = 0.06      
        ylims['overdue_rate_max'] = 0.035             
        ylims['overdue_amount_max'] = 500000000       
        ylims['is_amount_override'] = True
        ylims['is_rate_override'] = True
        print(f"    (套用 '區部總覽' 的固定Y軸刻度)")
    elif category_name == "CS全" and group_col_name == 'CS 組別':
        ylims['asset_max'] = 3000000000
        ylims['overdue_rate_max'] = 0.035
        ylims['overdue_amount_max'] = 120000000
        ylims['annual_bad_debt_rate_max'] = 0.08
        ylims['weekly_bad_debt_max'] = 10000000
        ylims['is_asset_override'] = True; ylims['is_rate_override'] = True; ylims['is_amount_override'] = True
        print(f"    (套用 'CS組別' 固定Y軸刻度)")

    # --- 繪圖 ---
    num_cols = len(target_entities)
    fig_width = 10 * num_cols
    fig = plt.figure(figsize=(fig_width, 22))
    grid_spec = {}
    col_width = 0.8 / num_cols
    x_starts = [0.05 + i * (col_width + 0.03) for i in range(num_cols)]
    
    for row in range(3):
        y_starts = [0.68, 0.40, 0.12]
        for col in range(num_cols): 
            grid_spec[(row, col)] = [x_starts[col], y_starts[row], col_width, 0.22]
            
    all_weeks_global = sorted(list(set(df_source['week'].astype(int))))
    
    for j, entity in enumerate(target_entities):
        entity_df = df_dashboard[df_dashboard[group_col_name] == entity].copy()
        draw_single_chart(fig.add_axes(grid_spec[(0, j)]), 'asset', entity_df, all_weeks_global, ylims, category_name)
        draw_single_chart(fig.add_axes(grid_spec[(1, j)]), 'overdue', entity_df, all_weeks_global, ylims, category_name)
        draw_single_chart(fig.add_axes(grid_spec[(2, j)]), 'bad_debt', entity_df, all_weeks_global, ylims, category_name)
    
    fig.suptitle(f'【{category_name}】{dashboard_title}', fontsize=40, y=0.99, fontweight='bold')
    for j, entity in enumerate(target_entities):
        fig.text(x_starts[j] + col_width/2, 0.92, f"【{entity}】", ha='center', fontsize=24, fontweight='bold', color='darkblue')
        
    legend_elements = [
        Patch(facecolor='darkgrey', label='2025年金額'), Patch(facecolor='red', label='2026年金額'), 
        Line2D([0], [0], color='royalblue', lw=2.5, marker='.', label='2025年比率'), 
        Line2D([0], [0], color='red', lw=2.5, marker='.', label='2026年比率')
    ]
    fig.legend(handles=legend_elements, loc='lower center', ncol=4, bbox_to_anchor=(0.5, 0.01), fontsize=18)
    
    # 存檔
    output_filename = os.path.join(output_dir, f"{file_prefix}_{category_name}_績效分析.png")
    plt.savefig(output_filename, dpi=300, bbox_inches='tight')
    
    if pdf_pages is not None:
        if isinstance(pdf_pages, list):
            for pdf in pdf_pages:
                pdf.savefig(fig, bbox_inches='tight')
        else:
            pdf_pages.savefig(fig, bbox_inches='tight')
            
    plt.close(fig)
    print(f"  -> ✓ 已產出 PNG: {output_filename}")

# =========================================================================================
# --- 【全新注入】 IFRAME SANDBOX 互動網頁產生器 (PLOTLY) ---
# =========================================================================================
from plotly.subplots import make_subplots
import plotly.graph_objects as go

def get_iframe_data_cs(df_source, group_col_name, category_name, dashboard_title, target_entities):
    df_dashboard = df_source[df_source[group_col_name].isin(target_entities)].copy()
    if df_dashboard.empty: return None

    # --- Y 軸上限設定 ---
    ylims = {
        'asset_max': df_dashboard.groupby(group_col_name)['總放款金額'].max().max() if pd.notna(df_dashboard['總放款金額'].max()) else 0,
        'overdue_amount_max': df_dashboard.groupby(group_col_name)['30天以上逾期金額'].max().max() if pd.notna(df_dashboard['30天以上逾期金額'].max()) else 0,
        'overdue_rate_max': df_dashboard.groupby(group_col_name)['金額逾期比'].max().max() if pd.notna(df_dashboard['金額逾期比'].max()) else 0,
        'weekly_bad_debt_max': df_dashboard.groupby(group_col_name)['每週新增呆帳金額'].max().max() if pd.notna(df_dashboard['每週新增呆帳金額'].max()) else 0,
        'annual_bad_debt_rate_max': 0.035, 'is_amount_override': False, 'is_rate_override': False, 'is_asset_override': False
    }
    if group_col_name == 'CS區部':
        ylims['annual_bad_debt_rate_max'] = 0.06; ylims['overdue_rate_max'] = 0.035; ylims['overdue_amount_max'] = 500000000;
        ylims['is_amount_override'] = True; ylims['is_rate_override'] = True
    elif category_name == "CS全" and group_col_name == 'CS 組別':
        ylims['asset_max'] = 3000000000; ylims['overdue_rate_max'] = 0.035; ylims['overdue_amount_max'] = 120000000;
        ylims['annual_bad_debt_rate_max'] = 0.08; ylims['weekly_bad_debt_max'] = 10000000;
        ylims['is_asset_override'] = True; ylims['is_rate_override'] = True; ylims['is_amount_override'] = True

    # --- Plotly 繪圖 ---
    num_cols = len(target_entities)
    fig = make_subplots(rows=3, cols=num_cols, 
                        subplot_titles=[f"【{entity}】" for entity in target_entities] * 3,
                        specs=[[{"secondary_y": False}] * num_cols, [{"secondary_y": True}] * num_cols, [{"secondary_y": True}] * num_cols],
                        vertical_spacing=0.05, horizontal_spacing=0.05)
    
    all_weeks = sorted(list(set(df_source['week'].astype(int))))
    x_tick_text = [f"W{w}" if i % 2 == 0 or i == len(all_weeks) - 1 else "" for i, w in enumerate(all_weeks)]
    
    for j, entity in enumerate(target_entities):
        col = j + 1
        entity_df = df_dashboard[df_dashboard[group_col_name] == entity].copy()
        df_2025 = entity_df[entity_df['year'] == 2025].set_index('week').reindex(all_weeks)
        df_2026 = entity_df[entity_df['year'] == 2026].set_index('week').reindex(all_weeks)
        show_leg = (j == 0)

        # 1. 資產餘額
        fig.add_trace(go.Bar(x=df_2025.index, y=df_2025['總放款金額'], name='2025年金額', marker_color='darkgrey', legendgroup='amt', showlegend=show_leg), row=1, col=col)
        fig.add_trace(go.Bar(x=df_2026.index, y=df_2026['總放款金額'], name='2026年金額', marker_color='red', legendgroup='amt', showlegend=show_leg), row=1, col=col)
        
        # 2. 逾期比
        fig.add_trace(go.Bar(x=df_2025.index, y=df_2025['30天以上逾期金額'], name='2025逾期金額', marker_color='lightgrey', legendgroup='ov_amt', showlegend=False), row=2, col=col, secondary_y=False)
        fig.add_trace(go.Bar(x=df_2026.index, y=df_2026['30天以上逾期金額'], name='2026逾期金額', marker_color='lightcoral', legendgroup='ov_amt', showlegend=False), row=2, col=col, secondary_y=False)
        fig.add_trace(go.Scatter(x=df_2025.index, y=df_2025['金額逾期比'], name='2025年比率', line=dict(color='royalblue', width=3), legendgroup='rate', showlegend=show_leg), row=2, col=col, secondary_y=True)
        fig.add_trace(go.Scatter(x=df_2026.index, y=df_2026['金額逾期比'], name='2026年比率', line=dict(color='darkred', width=3), legendgroup='rate', showlegend=show_leg), row=2, col=col, secondary_y=True)
        
        # 3. 呆帳率
        fig.add_trace(go.Bar(x=df_2025.index, y=df_2025['每週新增呆帳金額'], name='2025呆帳金額', marker_color='lightgrey', legendgroup='bd_amt', showlegend=False), row=3, col=col, secondary_y=False)
        fig.add_trace(go.Bar(x=df_2026.index, y=df_2026['每週新增呆帳金額'], name='2026呆帳金額', marker_color='lightcoral', legendgroup='bd_amt', showlegend=False), row=3, col=col, secondary_y=False)
        fig.add_trace(go.Scatter(x=df_2025.index, y=df_2025['年化呆帳率'], name='2025呆帳率', line=dict(color='royalblue', width=3), legendgroup='bd_rate', showlegend=False), row=3, col=col, secondary_y=True)
        fig.add_trace(go.Scatter(x=df_2026.index, y=df_2026['年化呆帳率'], name='2026呆帳率', line=dict(color='darkred', width=3), legendgroup='bd_rate', showlegend=False), row=3, col=col, secondary_y=True)

        # 【全新】數字標示邏輯
        def add_annotation(year_df, year_str, color, y_offset):
            if not year_df.empty:
                last_week = year_df.dropna(subset=['總放款金額', '金額逾期比', '年化呆帳率'], how='all').index.max()
                if pd.notna(last_week):
                    # 資產
                    asset_val = year_df.loc[last_week, '總放款金額']
                    if pd.notna(asset_val):
                        fig.add_annotation(x=last_week, y=asset_val, text=f"{asset_val/1e8:.1f}億", showarrow=False, yshift=10, font=dict(color=color, size=14), row=1, col=col)
                    # 逾期
                    overdue_val = year_df.loc[last_week, '金額逾期比']
                    if pd.notna(overdue_val):
                        fig.add_annotation(x=last_week, y=overdue_val, text=f"{overdue_val:.2%}", showarrow=False, yshift=10, font=dict(color=color, size=14), row=2, col=col, secondary_y='y2')
                    # 呆帳
                    bad_debt_val = year_df.loc[last_week, '年化呆帳率']
                    if pd.notna(bad_debt_val):
                        fig.add_annotation(x=last_week, y=bad_debt_val, text=f"{bad_debt_val:.2%}", showarrow=False, yshift=10, font=dict(color=color, size=14), row=3, col=col, secondary_y='y3')

        add_annotation(df_2025, '2025', 'royalblue', 10)
        add_annotation(df_2026, '2026', 'darkred', -20)

        # 格式化 Y 軸
        fig.update_yaxes(title_text="【資產餘額】", range=[0, ylims.get('asset_max', 10000000) * (1.0 if ylims.get('is_asset_override') else 1.25)], tickformat=".2s", row=1, col=col)
        fig.update_yaxes(title_text="【30+逾期金額】", secondary_y=False, range=[0, ylims.get('overdue_amount_max', 1000000) * (1.0 if ylims.get('is_amount_override') else 1.25)], tickformat=".2s", row=2, col=col)
        fig.update_yaxes(title_text="【30+逾期比】", secondary_y=True, range=[0, ylims.get('overdue_rate_max', 0.05) * (1.0 if ylims.get('is_rate_override') else 1.25)], tickformat=".2%", row=2, col=col)
        fig.update_yaxes(title_text="【每週新增呆帳】", secondary_y=False, range=[0, ylims.get('weekly_bad_debt_max', 1000000) * (1.0 if ylims.get('is_amount_override') else 1.25)], tickformat=".2s", row=3, col=col)
        fig.update_yaxes(title_text="【年化呆帳率】", secondary_y=True, range=[0, ylims.get('annual_bad_debt_rate_max', 0.035) * (1.0 if ylims.get('is_rate_override') else 1.25)], tickformat=".2%", row=3, col=col)
        
        # 格式化 X 軸
        fig.update_xaxes(showticklabels=False, row=1, col=col) 
        fig.update_xaxes(showticklabels=False, row=2, col=col)
        fig.update_xaxes(tickvals=all_weeks, ticktext=x_tick_text, row=3, col=col)

    # --- 整體版面 ---
    total_height = 1650
    fixed_width = max(1200, 500 * num_cols)
    fig.update_layout(height=total_height, width=fixed_width, title_text=f"<b>【{category_name}】{dashboard_title}</b>", 
                      title_x=0.5, title_y=0.98, title_font=dict(size=32, color='black'), 
                      barmode='group', hovermode='x unified',
                      legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

    html_str = fig.to_html(full_html=True, include_plotlyjs='cdn')
    html_str = html_str.replace('</head>', '<style>body{margin:0;padding:0;background:white;}</style></head>')
    return {"html": html_str, "height": total_height, "width": fixed_width}

def build_single_html_dashboard_cs(filepath, charts_data):
    safe_json_data = json.dumps(charts_data).replace('</script>', '<\\/script>')
    
    cat_tabs_html = ""
    for idx, cat in enumerate(charts_data.keys()):
        active_class = " active" if idx == 0 else ""
        cat_tabs_html += f'<button class="tablinks cat-link{active_class}" id="btn-{cat}" onclick="openCat(\'{cat}\')">{cat}</button>\n'
        
    subtabs_html = ""
    for cat in charts_data.keys():
        subtabs_html += f'<div class="sub-tab-group" id="subtabs-{cat}" style="display:none;">\n'
        for reg in charts_data[cat].keys():
            subtabs_html += f'<button class="tablinks reg-link" onclick="showChart(\'{cat}\', \'{reg}\', event)">{reg}</button>\n'
        subtabs_html += '</div>\n'

    full_html = f"""
    <!DOCTYPE html><html lang="zh-TW"><head><meta charset="utf-8">
    <title>📊 CS_據點週報</title>
    <style>
        body {{ font-family: 'Microsoft JhengHei', Arial, sans-serif; background-color: #f0f2f5; margin: 0; padding: 20px; }}
        h1 {{ text-align: center; color: #2c3e50; margin-bottom: 20px; }}
        .tab {{ overflow: hidden; background-color: #34495e; border-radius: 8px 8px 0 0; display: flex; justify-content: center; }}
        .tab button {{ background-color: inherit; border: none; outline: none; cursor: pointer; padding: 14px 30px; transition: 0.3s; font-size: 18px; color: white; font-weight: bold; }}
        .tab button:hover {{ background-color: #2c3e50; }}
        .tab button.active {{ background-color: #e74c3c; }}
        .sub-tab-group {{ display: flex; justify-content: center; background-color: #ecf0f1; border-bottom: 2px solid #bdc3c7; margin-bottom: 20px; }}
        .sub-tab-group button {{ background-color: inherit; border: none; outline: none; cursor: pointer; padding: 10px 20px; transition: 0.3s; font-size: 16px; color: #34495e; font-weight: bold; }}
        .sub-tab-group button:hover {{ background-color: #bdc3c7; }}
        .sub-tab-group button.active {{ color: #e74c3c; border-bottom: 3px solid #e74c3c; }}
        .iframe-wrapper {{ width: 100%; background: white; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); overflow-x: auto; -webkit-overflow-scrolling: touch; }}
        iframe {{ border: none; display: block; transition: height 0.3s ease; }}
    </style>
    </head><body>
    <h1>📊 CS_據點週報</h1>
    <div class="tab">{cat_tabs_html}</div>
    {subtabs_html}
    <div class="iframe-wrapper"><iframe id="main-iframe" srcdoc=""></iframe></div>
    <script>
        const chartsData = {safe_json_data};
        function openCat(catName) {{
            document.querySelectorAll('.cat-link').forEach(btn => btn.classList.remove('active'));
            document.getElementById('btn-' + catName).classList.add('active');
            document.querySelectorAll('.sub-tab-group').forEach(grp => {{
                grp.style.display = (grp.id === 'subtabs-' + catName) ? 'flex' : 'none';
            }});
            const firstBtn = document.querySelector('#subtabs-' + catName + ' .reg-link');
            if (firstBtn) firstBtn.click();
        }}
        function showChart(catName, regName, evt) {{
            document.querySelectorAll('#subtabs-' + catName + ' .reg-link').forEach(btn => btn.classList.remove('active'));
            if (evt) evt.currentTarget.classList.add('active');
            const data = chartsData[catName][regName];
            const iframe = document.getElementById('main-iframe');
            iframe.style.height = data.height + 'px';
            iframe.style.width = Math.max(document.querySelector('.iframe-wrapper').clientWidth, data.width) + 'px';
            iframe.srcdoc = data.html;
        }}
        window.onload = function() {{
            const firstCatBtn = document.querySelector('.cat-link');
            if (firstCatBtn) firstCatBtn.click();
        }};
    </script>
    </body></html>
    """
    with open(filepath, 'w', encoding='utf-8') as f:
        f.write(full_html)
    return True

# =========================================================================================


# ================= 執行入口 =================
def run_ds():
        filepath = DSCS_XLSX
    
        # 📍 絕對路徑設定
        dir_pdf = PDF_DIR
        dir_html = BASE_DIR
    
        for d in [dir_pdf, dir_html]:
            if not os.path.exists(d): 
                os.makedirs(d)
        
        print("開始讀取 Excel 資料並進行資料聚合計算...")
        all_data = {}
        for category_name, sheets_to_sum in DS_DATA_CATEGORIES.items():
            result = load_and_aggregate_data(filepath, sheets_to_sum)
            if result:
                all_data[category_name] = result
                print(f"  ✓ 成功處理【{category_name}】數據資料")
            
        if not all_data:
            print("警告：沒有成功讀取到任何資料，程式將終止！")
        else:
            print("\n開始同步產出 PDF 報表 與 單一 HTML 網頁...")
        
            charts_data_dict = {}
        
            # --- 產出 A：區部總覽 ---
            with PdfPages(os.path.join(dir_pdf, "01_區部總覽.pdf")) as pdf:
                for category_name in DS_DATA_CATEGORIES.keys():
                    if category_name in all_data:
                        df_region = all_data[category_name][1]
                        target_regions = ['北一區', '北二區', '中區', '南區']
                    
                        fig_pdf = generate_pdf_figure(df_region, 'DS區部', category_name, "區部總覽", target_regions)
                        if fig_pdf: pdf.savefig(fig_pdf); plt.close(fig_pdf)
                        
                        iframe_data = get_iframe_data(df_region, 'DS區部', category_name, "四大區部總覽", [target_regions])
                        if iframe_data:
                            if category_name not in charts_data_dict: charts_data_dict[category_name] = {}
                            charts_data_dict[category_name]["區部總覽"] = iframe_data
                    
            print("  -> ✓ [01_區部總覽] PDF 與網頁資料打包完成")
        
            # --- 產出 B：各區部分組 ---
            file_prefix_map = {"北一區": "02", "北二區": "03", "中區": "04", "南區": "05"}
        
            for region, subgroups in REGION_SUBGROUPS.items():
                with PdfPages(os.path.join(dir_pdf, f"{file_prefix_map[region]}_{region}.pdf")) as pdf:
                    for category_name in DS_DATA_CATEGORIES.keys():
                        if category_name in all_data:
                            df_ds = all_data[category_name][0]
                        
                            # PDF 產出
                            for subgroup in subgroups:
                                target_entities_pdf = DS_GROUPS_TO_PLOT[subgroup] 
                                fig_pdf = generate_pdf_figure(df_ds, 'DS 組別', category_name, f"{subgroup} ", target_entities_pdf)
                                if fig_pdf: pdf.savefig(fig_pdf); plt.close(fig_pdf)
                            
                            # HTML (Iframe) 資料打包
                            target_entities_html_2d = []
                            for subgroup in subgroups:
                                target_entities_html_2d.append(DS_GROUPS_TO_PLOT[subgroup])
                            
                            iframe_data = get_iframe_data(df_ds, 'DS 組別', category_name, f"{region} ", target_entities_html_2d)
                            if iframe_data:
                                if category_name not in charts_data_dict: charts_data_dict[category_name] = {}
                                charts_data_dict[category_name][region] = iframe_data
                                
                print(f"  -> ✓ [{file_prefix_map[region]}_{region}] PDF 與網頁資料打包完成")
            
            # --- 最後：組裝成終極單一檔案 ---
            single_html_path = os.path.join(dir_html, "DS_據點週報.html")
            build_single_html_dashboard(single_html_path, charts_data_dict)
        
            print(f"\n🎉 任務全數成功完成！")
            print(f"📄 【靜態列印用】所有 PDF 檔案已存於：'{dir_pdf}' 資料夾 (維持不變)")
            print(f"🌐 【動態互動用】請開啟並發送：'{single_html_path}' (Iframe 終極防呆版！)")


def run_cs():
        filepath = DSCS_XLSX
        output_dir = PDF_DIR
    
        pdf_filename_all = os.path.join(output_dir, "CS績效分析總覽報告.pdf")
        pdf_filename_region = os.path.join(output_dir, "CS全區部_績效分析.pdf")
        pdf_filename_region_full = os.path.join(output_dir, "CS全完整區部_績效分析.pdf")
    
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        if not os.path.exists(filepath):
            print(f"錯誤：找不到資料來源檔案 '{filepath}'。請確認檔案路徑是否正確。")
        else:
            print("開始大量產生 CS 圖表...")
        
            charts_data_dict = {}

            with PdfPages(pdf_filename_all) as pdf_all, \
                 PdfPages(pdf_filename_region) as pdf_region, \
                 PdfPages(pdf_filename_region_full) as pdf_region_full:
             
                df_cs_level = load_and_clean_sheet(filepath, 'CS全')
                if df_cs_level is not None:
                    print("\n====================================")
                    print(f"正在處理【CS組別】細部分析圖...")
                    print("====================================")
                
                    if "CS全" not in charts_data_dict: charts_data_dict["CS全"] = {}
                
                    for group_name, target_groups in CS_GROUPS_TO_PLOT.items():
                        print(f"繪製 CS全 - {group_name} 版面...")
                        # 1. 產出靜態 PDF/PNG (維持不變)
                        generate_dashboard(df_cs_level, 'CS 組別', "CS全", f"{group_name} 績效比較", target_groups, output_dir, group_name, pdf_pages=[pdf_all])
                    
                        # 2. 打包 Iframe 互動網頁所需資料
                        iframe_data = get_iframe_data_cs(df_cs_level, 'CS 組別', "CS全", f"{group_name} 績效比較", target_groups)
                        if iframe_data:
                            charts_data_dict["CS全"][group_name] = iframe_data

                else:
                    print("  !! 找不到 'CS全' 工作表資料。")

                df_region_level = load_and_clean_sheet(filepath, 'CS_區部')
                if df_region_level is not None:
                    print("\n====================================")
                    print(f"正在處理【區部總覽圖 (核心組別)】...")
                    print("====================================")
                    regions = ['北區', '中區', '南區']
                    generate_dashboard(df_region_level, 'CS區部', "CS全", "區部績效總覽", regions, output_dir, "00_區部總覽", pdf_pages=[pdf_all, pdf_region])
                
                    iframe_data = get_iframe_data_cs(df_region_level, 'CS區部', "CS全", "區部績效總覽", regions)
                    if iframe_data:
                        if "CS全" not in charts_data_dict: charts_data_dict["CS全"] = {}
                        charts_data_dict["CS全"]["區部總覽"] = iframe_data
                else:
                    print("  !! 找不到 'CS_區部' 工作表資料。")

                df_region_level_1 = load_and_clean_sheet(filepath, 'CS_區部_1')
                if df_region_level_1 is not None:
                    print("\n====================================")
                    print(f"正在處理【區部總覽圖 (完整版)】...")
                    print("====================================")
                    regions = ['北區', '中區', '南區']
                    generate_dashboard(df_region_level_1, 'CS區部', "CS全(完整)", "區部績效總覽(完整版)", regions, output_dir, "01_區部總覽(完整版)", pdf_pages=[pdf_all, pdf_region_full])

                    iframe_data = get_iframe_data_cs(df_region_level_1, 'CS區部', "CS全(完整)", "區部績效總覽(完整版)", regions)
                    if iframe_data:
                        if "CS全(完整)" not in charts_data_dict: charts_data_dict["CS全(完整)"] = {}
                        charts_data_dict["CS全(完整)"]["區部總覽(完整)"] = iframe_data
                else:
                    print("  !! 找不到 'CS_區部_1' 工作表資料。")

            if charts_data_dict:
                single_html_path = os.path.join(os.path.dirname(output_dir), "CS_據點週報.html")
                build_single_html_dashboard_cs(single_html_path, charts_data_dict)
                print("\n--- 互動儀表板已成功產出！ ---")
                print(f"🌐 【動態互動用】請開啟並發送：'{single_html_path}' (Iframe 終極版)")
        
            print("\n--- 所有繪圖任務已全數完成！ ---")
            print(f"✅ PNG 圖檔已分別儲存於 '{output_dir}' 資料夾中。")
            print(f"✅ PDF 檔案已產出至 '{output_dir}' 資料夾。")


if __name__ == "__main__":
    print("=" * 50)
    print("DSCS據點分析 (DS + CS 合併版)")
    print("=" * 50)
    print("\n##### [DS] 開始 #####")
    run_ds()
    print("\n##### [CS] 開始 #####")
    run_cs()
    print("=" * 50)
    print("DS + CS 分析任務全數完成！")

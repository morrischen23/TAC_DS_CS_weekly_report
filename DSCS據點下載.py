"""DSCS據點下載 — DS + CS 三區週報下載合併版.

由「三區週報下載PY.py」(DS) 與「CS三區週報下載PY.py」(CS) 合併,
兩段管線原樣保留 (僅重新命名衝突符號), __main__ 問一次日期後依序執行.
輸出合併為本科目錄單一檔案: DSCS逾期比統計.XLSX
(工作表: DS中古車/DS新車/DS機車/DS_區部/CS全/CS_區部/CS全_1/CS_區部_1).
讀取源 (\\tacInstFile01\\mountFiles\\publicReport\\逾期比統計) 不變.
"""
import pandas as pd
from datetime import datetime, timedelta
import glob
import os
import sys
import bs4
import numpy as np
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

import warnings
from bs4 import XMLParsedAsHTMLWarning
warnings.filterwarnings("ignore", category=UserWarning, module='bs4')
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

# 主控台為 Big5(cp950)時印出 ✓ 等符號會炸, 統一切 UTF-8 (失敗則忽略)
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    sys.stderr.reconfigure(encoding="utf-8", errors="backslashreplace")
except Exception:
    pass

BASE_DIR = r"D:\OPENCODE\TAC週報\DSCS據點週報"
SRC_BASE = r"\\tacInstFile01\mountFiles\publicReport\逾期比統計"
MERGED_XLSX = os.path.join(BASE_DIR, "DSCS逾期比統計.XLSX")

# ================= DS 組別設定 =================
DS_SORT_ORDER = {
    'DS北一': 101, 'DS北二': 102, 'DS北三': 103, 'DS北四': 104, 'DS北五': 105, 'DS北六': 106, 'DS新北': 107,
    'DS桃一': 201, 'DS桃二': 202, 'DS桃三': 203, 'DS桃四': 204, 'DS桃五': 205,
    'DS竹苗': 301,
    'DS中一': 401, 'DS中二': 402, 'DS中三': 403, 'DS中四': 404,
    'DS彰投': 501,
    'DS雲嘉': 601,
    'DS南一': 701, 'DS南二': 702, 'DS南三': 703, 'DS南四': 704,
    'DS高一': 801, 'DS高二': 802, 'DS高三': 803, 'DS高四': 804,
    'DS屏東': 901,
    '裕富': 999,
    '小計': 10000
}

DS_REGION_MAP = {
    'DS北一': '北一區', 'DS北二': '北一區', 'DS北三': '北一區', 'DS北四': '北一區', 'DS北五': '北一區', 'DS北六': '北一區', 'DS新北': '北一區',
    'DS桃一': '北二區', 'DS桃二': '北二區', 'DS桃三': '北二區', 'DS桃四': '北二區', 'DS桃五': '北二區', 'DS竹苗': '北二區',
    'DS中一': '中區', 'DS中二': '中區', 'DS中三': '中區', 'DS中四': '中區', 'DS彰投': '中區', 'DS雲嘉': '中區',
    'DS南一': '南區', 'DS南二': '南區', 'DS南三': '南區', 'DS南四': '南區', 'DS高一': '南區', 'DS高二': '南區', 'DS高三': '南區', 'DS高四': '南區', 'DS屏東': '南區'
}

DS_REGION_SORT_ORDER = {'北一區': 1, '北二區': 2, '中區': 3, '南區': 4, '小計': 10000}

def get_ds_sort_weight(ds_name):
    return DS_SORT_ORDER.get(ds_name, 9999)

def parse_ds_file(file_path):
    df_raw = pd.DataFrame()
    try:
        if file_path.lower().endswith('.xlsx'):
            df_raw = pd.read_excel(file_path, header=None, engine='openpyxl')
        elif file_path.lower().endswith('.xls'):
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            if not content.strip().startswith('<?xml'):
                df_raw = pd.read_excel(file_path, header=None, engine='xlrd')
            else:
                soup = bs4.BeautifulSoup(content, 'lxml-xml')
                rows_data = [[cell.find('Data').text.strip() if cell.find('Data') else '' for cell in row.find_all('Cell')] for row in soup.find_all('Row')]
                df_raw = pd.DataFrame(rows_data)
    except Exception as e:
        print(f"  > 檔案讀取失敗: {e}")
        return pd.DataFrame()

    if df_raw.empty: return pd.DataFrame()

    all_data = []
    current_category = ''

    for index, row in df_raw.iterrows():
        row_str = ' '.join([str(v) for v in row if pd.notna(v) and str(v).strip() != ''])
        if '中古車' in row_str: current_category = 'DS中古車'
        elif '新車' in row_str: current_category = 'DS新車'
        elif '機車' in row_str: current_category = 'DS機車'
        elif '乘用車' in row_str: current_category = None

        first_val = str(row[0]).strip()
        if (first_val.startswith('DS') or first_val.startswith('裕富')) and index + 1 < len(df_raw):
            next_row = df_raw.iloc[index + 1]
            try:
                float(next_row[1])
            except (ValueError, TypeError, IndexError):
                continue

            amount_values = [str(v).replace(',', '') for v in next_row if pd.notna(v)]
            if len(amount_values) > 5 and current_category is not None:
                ds_group = first_val
                try:
                    total_loan_amount = int(float(amount_values[0]))
                    total_overdue_amount = int(float(amount_values[9])) if len(amount_values) > 9 else 0
                    new_bad_debt_amount = int(float(amount_values[15])) if len(amount_values) > 15 else 0

                    if total_loan_amount > 0:
                        all_data.append([current_category, ds_group, total_loan_amount, total_overdue_amount, new_bad_debt_amount])
                except (ValueError, IndexError):
                    continue

    if not all_data: return pd.DataFrame()
    return pd.DataFrame(all_data, columns=['類別', 'DS 組別', '總放款金額', '30天以上逾期金額', '當年新增呆帳金額'])

# ================= CS 組別設定 =================
CS_GROUPS_TO_PROCESS = [
    '北區電銷一課', '北區電銷二課', '北區電銷三課', '北區電銷四課',
    '中區電銷一課', '中區電銷二課', '中區電銷三課',
    '南區電銷一課', '南區電銷二課', '南區電銷三課'
]

def assign_region_by_keyword(group_name):
    """根據組別名稱中的關鍵字指派區部"""
    if '北' in str(group_name):
        return '北區'
    elif '中' in str(group_name):
        return '中區'
    elif '南' in str(group_name):
        return '南區'
    else:
        return '未分類'

CS_SORT_ORDER = {
    '北區電銷一課': 101, '北區電銷二課': 102, '北區電銷三課': 103, '北區電銷四課': 104,
    '中區電銷一課': 201, '中區電銷二課': 202, '中區電銷三課': 203,
    '南區電銷一課': 301, '南區電銷二課': 302, '南區電銷三課': 303,
    '小計': 10000
}

CS_REGION_SORT_ORDER = {'北區': 1, '中區': 2, '南區': 3, '未分類': 99, '小計': 10000}

def get_cs_sort_weight(cs_name):
    return CS_SORT_ORDER.get(cs_name, 9999)

def parse_cs_file(file_path):
    df_raw = pd.DataFrame()
    try:
        if file_path.lower().endswith('.xlsx'):
            df_raw = pd.read_excel(file_path, header=None, engine='openpyxl')
        elif file_path.lower().endswith('.xls'):
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            if not content.strip().startswith('<?xml'):
                df_raw = pd.read_excel(file_path, header=None, engine='xlrd')
            else:
                soup = bs4.BeautifulSoup(content, 'lxml-xml')
                rows_data = [[cell.find('Data').text.strip() if cell.find('Data') else '' for cell in row.find_all('Cell')] for row in soup.find_all('Row')]
                df_raw = pd.DataFrame(rows_data)
    except Exception as e:
        print(f"  > 檔案讀取失敗: {e}")
        return pd.DataFrame()

    if df_raw.empty: return pd.DataFrame()

    all_data = []
    for index, row in df_raw.iterrows():
        first_val = str(row[0]).strip()
        if "電銷" in first_val and index + 1 < len(df_raw):
            next_row = df_raw.iloc[index + 1]
            try:
                float(next_row[1])
            except (ValueError, TypeError, IndexError):
                continue

            amount_values = [str(v).replace(',', '') for v in next_row if pd.notna(v)]
            if len(amount_values) > 5:
                cs_group = first_val
                try:
                    total_loan_amount = int(float(amount_values[0]))
                    total_overdue_amount = int(float(amount_values[9])) if len(amount_values) > 9 else 0
                    new_bad_debt_amount = int(float(amount_values[15])) if len(amount_values) > 15 else 0

                    if total_loan_amount > 0:
                        all_data.append([cs_group, total_loan_amount, total_overdue_amount, new_bad_debt_amount])
                except (ValueError, IndexError):
                    continue

    if not all_data: return pd.DataFrame()
    return pd.DataFrame(all_data, columns=['CS 組別', '總放款金額', '30天以上逾期金額', '當年新增呆帳金額'])

# ================= 共用小工具 =================
def _lookup_saturday_file(base_path, date_str, label):
    dir_path = os.path.join(base_path, date_str)
    for ext in (f"逾期比統計表({label})_{date_str}_tac.xls",
                f"逾期比統計表({label})_{date_str}_tac.xlsx"):
        files = glob.glob(os.path.join(dir_path, ext))
        if files:
            return files[0]
    return None

def _write_ratio_sheet(wb, file_exists, output_filename, sheet_name, new_df,
                       group_col, sort_key_fn, is_region_sheet_unused=None):
    """共用寫入＋比率計算 (DS/CS 管線共用, 行為與原兩支程式一致)."""
    final_df = new_df
    if file_exists and sheet_name in wb.sheetnames:
        try:
            old_df = pd.read_excel(output_filename, sheet_name=sheet_name, dtype={'每年週數': str})
            if not new_df.empty:
                new_dates = new_df['日期'].unique()
                old_df = old_df[~old_df['日期'].isin(new_dates)]
                final_df = pd.concat([old_df, new_df], ignore_index=True)
            else:
                final_df = old_df
        except Exception as e:
            print(f"讀取舊工作表 {sheet_name} 時發生錯誤: {e}")

    if final_df.empty:
        return

    final_df['sort_weight'] = final_df[group_col].apply(sort_key_fn)
    final_df['date_sort'] = pd.to_datetime(final_df['日期'], errors='coerce')
    final_df = final_df.sort_values(by=['date_sort', 'sort_weight']).reset_index(drop=True)

    date_not_null = final_df['date_sort'].notna()
    final_df.loc[date_not_null, 'year'] = final_df.loc[date_not_null, 'date_sort'].dt.isocalendar().year
    final_df.loc[date_not_null, 'week_num'] = final_df.loc[date_not_null, 'date_sort'].dt.isocalendar().week

    final_df['year'] = final_df['year'].ffill()
    final_df['week_num'] = final_df['week_num'].ffill()
    final_df['每年週數'] = final_df.apply(
        lambda row: f"{int(row['year'] - 2000)}年第{int(row['week_num'])}週"
        if pd.notna(row['year']) and pd.notna(row['week_num']) else '',
        axis=1
    )

    final_df['每週新增呆帳金額'] = final_df.groupby(group_col)['當年新增呆帳金額'].diff().fillna(0)
    daily_sum_map = final_df[final_df[group_col] != '小計'].groupby('日期')['每週新增呆帳金額'].sum()
    final_df.loc[final_df[group_col] == '小計', '每週新增呆帳金額'] = \
        final_df.loc[final_df[group_col] == '小計', '日期'].map(daily_sum_map).fillna(0)

    final_df['actual_periods'] = final_df.groupby(group_col)['日期'].transform('nunique')
    final_df['base_weeks'] = final_df['actual_periods'].apply(lambda x: 52 if x >= 52 else x)
    final_df['分母'] = final_df.groupby(group_col)['總放款金額'].transform(lambda x: x.rolling(52, min_periods=1).mean())
    final_df['分子'] = (final_df['當年新增呆帳金額'] / final_df['week_num']) * final_df['base_weeks']
    final_df['年化呆帳率'] = final_df['分子'] / final_df['分母']
    final_df['金額逾期比'] = final_df['30天以上逾期金額'] / final_df['總放款金額']
    final_df['新增呆帳金額比'] = final_df['當年新增呆帳金額'] / final_df['總放款金額']

    display_cols = ['每年週數', '日期', group_col, '總放款金額', '30天以上逾期金額', '當年新增呆帳金額',
                    '金額逾期比', '新增呆帳金額比', '年化呆帳率', '每週新增呆帳金額']
    final_df = final_df[display_cols]

    is_new_sheet = False
    if sheet_name not in wb.sheetnames:
        ws = wb.create_sheet(sheet_name)
        is_new_sheet = True
    else:
        ws = wb[sheet_name]

    for c_idx, col_name in enumerate(final_df.columns, 1):
        ws.cell(row=1, column=c_idx, value=col_name)

    df_cleaned = final_df.astype(object).where(pd.notnull(final_df), None)
    expected_max_row = len(final_df) + 1
    group_col_idx = display_cols.index(group_col)
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    no_fill = PatternFill(fill_type=None)

    for r_idx, row in enumerate(df_cleaned.values, 2):
        is_subtotal = (row[group_col_idx] == '小計')
        for c_idx, value in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.fill = yellow_fill if is_subtotal else no_fill

    current_max_row = ws.max_row
    if current_max_row > expected_max_row:
        for r_idx in range(expected_max_row + 1, current_max_row + 1):
            for c_idx in range(1, len(final_df.columns) + 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=None)
                cell.fill = no_fill

    money_cols = ['總放款金額', '30天以上逾期金額', '當年新增呆帳金額', '每週新增呆帳金額']
    for col_name in money_cols:
        if col_name in display_cols:
            col_num = display_cols.index(col_name) + 1
            for r in range(2, expected_max_row + 1):
                ws.cell(row=r, column=col_num).number_format = '#,##0'

    percent_cols = ['金額逾期比', '新增呆帳金額比', '年化呆帳率']
    for col_name in percent_cols:
        if col_name in display_cols:
            col_num = display_cols.index(col_name) + 1
            for r in range(2, expected_max_row + 1):
                ws.cell(row=r, column=col_num).number_format = '0.00%'

    if is_new_sheet:
        for col_num, col_name in enumerate(display_cols, 1):
            col_letter = get_column_letter(col_num)
            ws.column_dimensions[col_letter].width = 15
            if col_name in money_cols:
                ws.column_dimensions[col_letter].width = 18
            elif col_name in percent_cols:
                ws.column_dimensions[col_letter].width = 12
    print(f"  -> ✓ 工作表 '{sheet_name}' 已更新。")

def _iterate_saturdays(start_date, end_date):
    if start_date == end_date and start_date.weekday() != 5:
        print(f"\n指定的日期 {start_date.strftime('%Y-%m-%d')} 不是週六，無檔案可處理。")
        return
    cur = start_date
    if cur.weekday() != 5:
        cur += timedelta(days=(5 - cur.weekday() + 7) % 7)
    while cur <= end_date:
        yield cur
        cur += timedelta(weeks=1)

# ================= DS 管線 =================
def process_ds_files(start_date, end_date):
    base_path = SRC_BASE
    output_filename = MERGED_XLSX

    sheet_names = ['DS中古車', 'DS新車', 'DS機車']
    master_data = {name: pd.DataFrame() for name in sheet_names}

    for current_date in _iterate_saturdays(start_date, end_date):
        if current_date is None:
            return
        date_str = current_date.strftime('%Y%m%d')
        source_file = _lookup_saturday_file(base_path, date_str, 'DS組別')
        if not source_file:
            print(f"\n在 {date_str} 的資料夾中找不到 .xls 或 .xlsx 檔案，已跳過。")
            continue

        print(f"\n正在處理檔案: {source_file}")
        full_df = parse_ds_file(source_file)

        if full_df.empty:
            print("  > 未能從檔案中解析出數據。")
            continue

        for category in sheet_names:
            category_df = full_df[full_df['類別'] == category].copy()
            if not category_df.empty:
                subtotal_row = pd.DataFrame([{
                    'DS 組別': '小計',
                    '總放款金額': category_df['總放款金額'].sum(),
                    '30天以上逾期金額': category_df['30天以上逾期金額'].sum(),
                    '當年新增呆帳金額': category_df['當年新增呆帳金額'].sum()}])
                daily_block = pd.concat([category_df, subtotal_row], ignore_index=True)
                daily_block.insert(0, '日期', current_date.strftime('%Y/%m/%d'))
                master_data[category] = pd.concat([master_data[category], daily_block], ignore_index=True)

    all_new_data_combined = pd.concat(master_data.values(), ignore_index=True)
    region_df = pd.DataFrame()
    if not all_new_data_combined.empty:
        df_for_region = all_new_data_combined[all_new_data_combined['DS 組別'] != '小計'].copy()
        df_for_region['DS區部'] = df_for_region['DS 組別'].map(DS_REGION_MAP)
        region_grouped = df_for_region.groupby(['日期', 'DS區部'])[['總放款金額', '30天以上逾期金額', '當年新增呆帳金額']].sum().reset_index()

        daily_region_blocks = []
        for date, group in region_grouped.groupby('日期'):
            subtotal_row = pd.DataFrame([{
                '日期': date, 'DS區部': '小計',
                '總放款金額': group['總放款金額'].sum(),
                '30天以上逾期金額': group['30天以上逾期金額'].sum(),
                '當年新增呆帳金額': group['當年新增呆帳金額'].sum()}])
            daily_region_blocks.append(pd.concat([group, subtotal_row], ignore_index=True))

        if daily_region_blocks:
            region_df = pd.concat(daily_region_blocks, ignore_index=True)

    master_data['DS_區部'] = region_df
    final_sheet_names = ['DS中古車', 'DS新車', 'DS機車', 'DS_區部']

    file_exists = os.path.exists(output_filename)
    if file_exists:
        print(f"\n已找到現有檔案 '{output_filename}'，將直接更新數值以保留原有格式...")
        wb = openpyxl.load_workbook(output_filename)
    else:
        print(f"\n未找到現有檔案，將建立全新的 '{output_filename}'...")
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

    for category in final_sheet_names:
        new_df = master_data[category]
        is_region_sheet = (category == 'DS_區部')
        group_col = 'DS區部' if is_region_sheet else 'DS 組別'
        sort_fn = (lambda v: DS_REGION_SORT_ORDER.get(v)) if is_region_sheet else get_ds_sort_weight
        _write_ratio_sheet(wb, file_exists, output_filename, category, new_df, group_col, sort_fn)

    try:
        wb.save(output_filename)
        print(f"\n-> ✓ DS資料已成功整合並寫入至 '{output_filename}'！")
    except PermissionError:
        print(f"\n!! 錯誤: 無法儲存檔案。請確認 '{output_filename}' 是否正被開啟中，請關閉後再試。")

# ================= CS 管線 =================
def process_cs_files(start_date, end_date):
    base_path = SRC_BASE
    output_filename = MERGED_XLSX

    master_data_filtered = pd.DataFrame()
    master_data_all = pd.DataFrame()

    for current_date in _iterate_saturdays(start_date, end_date):
        if current_date is None:
            return
        date_str = current_date.strftime('%Y%m%d')
        source_file = _lookup_saturday_file(base_path, date_str, 'CS組別')
        if not source_file:
            print(f"\n在 {date_str} 的資料夾中找不到 '逾期比統計表(CS組別)' 的Excel檔案，已跳過。")
            continue

        print(f"\n正在處理檔案: {source_file}")
        daily_df_raw = parse_cs_file(source_file)

        if daily_df_raw.empty:
            print("  > 未能從檔案中解析出數據。")
            continue

        subtotal_row_all = pd.DataFrame([{
            'CS 組別': '小計',
            '總放款金額': daily_df_raw['總放款金額'].sum(),
            '30天以上逾期金額': daily_df_raw['30天以上逾期金額'].sum(),
            '當年新增呆帳金額': daily_df_raw['當年新增呆帳金額'].sum()}])
        daily_block_all = pd.concat([daily_df_raw, subtotal_row_all], ignore_index=True)
        daily_block_all.insert(0, '日期', current_date.strftime('%Y/%m/%d'))
        master_data_all = pd.concat([master_data_all, daily_block_all], ignore_index=True)

        daily_df_filtered = daily_df_raw[daily_df_raw['CS 組別'].isin(CS_GROUPS_TO_PROCESS)].copy()
        if not daily_df_filtered.empty:
            subtotal_row_filt = pd.DataFrame([{
                'CS 組別': '小計',
                '總放款金額': daily_df_filtered['總放款金額'].sum(),
                '30天以上逾期金額': daily_df_filtered['30天以上逾期金額'].sum(),
                '當年新增呆帳金額': daily_df_filtered['當年新增呆帳金額'].sum()}])
            daily_block_filtered = pd.concat([daily_df_filtered, subtotal_row_filt], ignore_index=True)
            daily_block_filtered.insert(0, '日期', current_date.strftime('%Y/%m/%d'))
            master_data_filtered = pd.concat([master_data_filtered, daily_block_filtered], ignore_index=True)

    if master_data_all.empty:
        print("\n在指定日期範圍內未處理任何有效數據，程式結束.")
        return

    final_data_map = {}
    final_data_map['CS全_1'] = master_data_all
    df_for_region_1 = master_data_all[master_data_all['CS 組別'] != '小計'].copy()
    df_for_region_1['CS區部'] = df_for_region_1['CS 組別'].apply(assign_region_by_keyword)
    region_grouped_1 = df_for_region_1.groupby(['日期', 'CS區部'])[['總放款金額', '30天以上逾期金額', '當年新增呆帳金額']].sum().reset_index()

    daily_region_blocks_1 = []
    for date, group in region_grouped_1.groupby('日期'):
        subtotal_row = pd.DataFrame([{
            '日期': date, 'CS區部': '小計',
            '總放款金額': group['總放款金額'].sum(),
            '30天以上逾期金額': group['30天以上逾期金額'].sum(),
            '當年新增呆帳金額': group['當年新增呆帳金額'].sum()}])
        daily_region_blocks_1.append(pd.concat([group, subtotal_row], ignore_index=True))
    final_data_map['CS_區部_1'] = pd.concat(daily_region_blocks_1, ignore_index=True) if daily_region_blocks_1 else pd.DataFrame()

    if not master_data_filtered.empty:
        final_data_map['CS全'] = master_data_filtered
        df_for_region = master_data_filtered[master_data_filtered['CS 組別'] != '小計'].copy()
        df_for_region['CS區部'] = df_for_region['CS 組別'].apply(assign_region_by_keyword)
        region_grouped = df_for_region.groupby(['日期', 'CS區部'])[['總放款金額', '30天以上逾期金額', '當年新增呆帳金額']].sum().reset_index()

        daily_region_blocks = []
        for date, group in region_grouped.groupby('日期'):
            subtotal_row = pd.DataFrame([{
                '日期': date, 'CS區部': '小計',
                '總放款金額': group['總放款金額'].sum(),
                '30天以上逾期金額': group['30天以上逾期金額'].sum(),
                '當年新增呆帳金額': group['當年新增呆帳金額'].sum()}])
            daily_region_blocks.append(pd.concat([group, subtotal_row], ignore_index=True))
        final_data_map['CS_區部'] = pd.concat(daily_region_blocks, ignore_index=True) if daily_region_blocks else pd.DataFrame()

    file_exists = os.path.exists(output_filename)
    if file_exists:
        print(f"\n已找到現有檔案 '{output_filename}'，將直接更新數值以保留原有格式...")
        wb = openpyxl.load_workbook(output_filename)
    else:
        print(f"\n未找到現有檔案，將建立全新的 '{output_filename}'...")
        wb = openpyxl.Workbook()
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb.active)

    for sheet_name in ['CS全', 'CS_區部', 'CS全_1', 'CS_區部_1']:
        if sheet_name not in final_data_map:
            continue
        df_to_write = final_data_map[sheet_name]
        if df_to_write.empty:
            print(f"  - 工作表 '{sheet_name}' 無資料可寫入，已跳過.")
            continue
        is_region_sheet = (sheet_name in ['CS_區部', 'CS_區部_1'])
        group_col = 'CS區部' if is_region_sheet else 'CS 組別'
        sort_fn = (lambda v: CS_REGION_SORT_ORDER.get(v)) if is_region_sheet else get_cs_sort_weight
        _write_ratio_sheet(wb, file_exists, output_filename, sheet_name, df_to_write, group_col, sort_fn)

    try:
        wb.save(output_filename)
        print(f"\n-> ✓ 所有CS資料已成功整合並儲存至 '{output_filename}'！")
    except PermissionError:
        print(f"\n!! 錯誤: 無法儲存檔案。請確認 '{output_filename}' 檔案是否正被開啟中，請關閉後再試。")
    except Exception as e:
        print(f"\n!! 儲存檔案時發生未預期錯誤: {e}")

# ================= 主程式 =================
if __name__ == "__main__":
    print("=" * 50)
    print("DSCS據點下載 (DS + CS 合併版)")
    print("=" * 50)

    while True:
        try:
            start_date_str = input("請輸入開始日期 (格式 YYYYMMDD): ")
        except EOFError:
            print("無互動輸入，程式結束。")
            sys.exit(1)
        try:
            start_date = datetime.strptime(start_date_str, "%Y%m%d").date()
            break
        except ValueError:
            print("日期格式錯誤，請確保輸入8位數字 (例如: 20260601)。")

    while True:
        try:
            end_date_str = input("請輸入結束日期 (格式 YYYYMMDD) [若不輸入，則下載開始日之前一週的週六]: ")
        except EOFError:
            print("無互動輸入，程式結束。")
            sys.exit(1)
        if not end_date_str:
            days_since_monday = start_date.weekday()
            previous_saturday = start_date - timedelta(days=days_since_monday + 2)
            start_date = previous_saturday
            end_date = previous_saturday
            print(f"未輸入結束日期，將自動處理上一週的週六: {previous_saturday.strftime('%Y-%m-%d')}")
            break
        try:
            end_date = datetime.strptime(end_date_str, "%Y%m%d").date()
            if end_date < start_date:
                print("結束日期不能早於開始日期，請重新輸入。")
                continue
            break
        except ValueError:
            print("日期格式錯誤，請確保輸入8位數字 (例如: 20260630)。")

    print("\n" + "=" * 50)
    print(f"[DS] 處理期間: {start_date.strftime('%Y-%m-%d')} 至 {end_date.strftime('%Y-%m-%d')}")
    process_ds_files(start_date, end_date)
    print("\n" + "=" * 50)
    print(f"[CS] 處理期間: {start_date.strftime('%Y-%m-%d')} 至 {end_date.strftime('%Y-%m-%d')}")
    process_cs_files(start_date, end_date)
    print("=" * 50)
    print("DS + CS 下載任務全數完成！")

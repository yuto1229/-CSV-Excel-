import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import sys


INPUT_DIR = Path('input')
OUTPUT_DIR = Path('output')
OUTPUT_FILE = OUTPUT_DIR / '売上集計報告書.xlsx'
REQUIRED_COLS = [
  '売上日', '顧客コード', '支店名', '顧客名',
  '商品コード', '商品名', '数量', '単価',
  ]


#ゼロ落ちを防ぐ
STR_COLS = {
  '顧客コード' : str,
  '商品コード' : str,
 }


def validate_columns(df, file_name):

  missing = [col for col in REQUIRED_COLS if col not in df.columns]
  if missing:
    raise ValueError(
     f'{file_name} に必要な列が不足しています: {', '.join(missing)}'
    )

def read_csv_auto_encoding(file_path):

  for enc in ('utf-8-sig', 'cp932'):

    try:

      return pd.read_csv(file_path, dtype=STR_COLS, encoding=enc)

    except UnicodeDecodeError:

      continue

  raise ValueError(f'文字コードを判別できませんでした: {file_path.name}')


def load_all_files(input_dir):

  df_list = []

  for file_path in sorted(input_dir.iterdir()):

    if not file_path.is_file():
      continue

    suffix = file_path.suffix.lower()
    if suffix == '.csv':
      df = read_csv_auto_encoding(file_path)
    elif suffix == '.xlsx':
      df = pd.read_excel(file_path, dtype=STR_COLS)
    else:
      continue

    df['元ファイル名'] = file_path.name
    df_list.append(df)
    print(f'読み込み完了: {file_path.name} ({len(df)}行)')

  if not df_list:
    raise FileNotFoundError(f'{input_dir}に読み込めるファイルがありません。')

  return pd.concat(df_list, ignore_index=True)


def clean_data(df):

  df = df.copy()

  text_cols = ['支店名', '顧客名', '商品名', '顧客コード', '商品コード']

  #文字列の空白除去と全角スペースを半角スペースに一致
  for col in text_cols:

    df[col] = (
     df[col]
     .astype(str)
     .str.replace('\u3000', '', regex=False)
     .str.strip()
    )

  #表記ゆれの統一
  df['支店名'] = df['支店名'].apply(
   lambda x: x if x.endswith('支店') else f'{x}支店')

  df['顧客名'] = (df['顧客名']
                  .str.replace('(株)', '株式会社', regex=False)
                  .str.replace('㈱', '株式会社', regex=False)
     )

  df['商品名'] = df['商品名'].str.replace(r'\s+', '', regex=True)

  date_str = (
   df['売上日']
   .astype(str)
   .str.replace('年', '/', regex=False)
   .str.replace('月', '/', regex=False)
   .str.replace('日', '', regex=False)
   )

  df['売上日'] = pd.to_datetime(date_str, format='mixed')

  df['単価'] = (
   df['単価']
   .astype(str)
   .str.replace(',', '', regex=False)
   .str.replace('円', '', regex=False)
   .str.strip()
  )

  df['単価'] = pd.to_numeric(df['単価'], errors='raise').astype(int)
  df['数量'] = pd.to_numeric(df['数量'], errors='raise').astype(int)

  df['売上金額'] = df['数量'] * df['単価']

  before_count = len(df)
  dup_subset = ['売上日', '顧客コード', '支店名', '顧客名', '商品コード', '商品名', '数量', '単価']
  df = df.drop_duplicates(subset=dup_subset, keep='first')
  removed_count = before_count - len(df)
  print(f'重複削除: {removed_count}行を削除 (残り {len(df)}行)')

  df = df.sort_values(['売上日', '支店名', '顧客コード']).reset_index(drop=True)

  return df

#集計処理
def create_summaries(df):

  work_df = df.copy()

  work_df['売上月'] = work_df['売上日'].dt.strftime('%Y年%m月')

  #支店別集計
  by_branch = (
    work_df.groupby('支店名', as_index=False)
    .agg(
      取引件数=('売上金額', 'count'),
      販売数量=('数量', 'sum'),
      売上金額=('売上金額', 'sum'),
    )
    .sort_values('売上金額', ascending=False)
    .reset_index(drop=True)
  )

  #月別集計
  by_month = (
    work_df.groupby('売上月', as_index=False)
    .agg(
      取引件数=('売上金額', 'count'),
      販売数量=('数量', 'sum'),
      売上金額=('売上金額', 'sum'),
    )
    .sort_values('売上月')
    .reset_index(drop=True)
  )

  #商品別集計
  by_product = (
    work_df.groupby(['商品コード', '商品名'], as_index=False)
    .agg(
      取引件数=('売上金額', 'count'),
      販売数量=('数量', 'sum'),
      売上金額=('売上金額', 'sum'),
    )
    .sort_values('売上金額', ascending=False)
    .reset_index(drop=True)
  )

  return {
    'branch' : by_branch,
    'month' : by_month,
    'product' : by_product,
    }


#デザイン整形
FONT_NAME = 'Meiryo UI'
TITLE_FONT = Font(name=FONT_NAME, size=14, bold=True, color='1F4E78')
SECTION_FONT = Font(name=FONT_NAME, size=11, bold=True, color='1F4E78')
HEADER_FONT = Font(name=FONT_NAME, size=10, bold=True, color='FFFFFF')
BODY_FONT = Font(name=FONT_NAME, size=10, color='000000')

HEADER_FILL = PatternFill(fill_type='solid', start_color='1F4E78', end_color='1F4E78')
SUB_FILL = PatternFill(fill_type='solid', start_color='E9EFF7', end_color='E9EFF7')

THIN_SIDE = Side(style='thin', color='BFBFBF')
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def calc_display_width(value):

  text = '' if value is None else str(value)
  width = 0
  for ch in text:
    width += 2 if ord(ch) > 127 else 1
  return width


def auto_fit_columns(ws, min_width: int = 10, max_width: int = 35):

  for col_idx in range(1, ws.max_column + 1):
    max_len = 0
    for row_idx in range(1, ws.max_row + 1):
      val = ws.cell(row=row_idx, column=col_idx).value
      if val is not None:
        max_len = max(max_len, calc_display_width(val))
    col_letter = get_column_letter(col_idx)
    ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 4, max_width))


def write_table(
  ws,
  start_row: int,
  df,
  currency_cols: set[str] |  None = None,
  number_cols: set[str] | None = None,
  text_cols: set[str] | None = None,
  date_cols: set[str] | None = None,
  ):

  currency_cols = currency_cols or set()
  number_cols = number_cols or set()
  text_cols = text_cols or set()
  date_cols = date_cols or set()

  #ヘッダーの書き込み
  for col_idx, col_name in enumerate(df.columns, start=1):
    cell = ws.cell(row=start_row, column=col_idx, value=col_name)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.border = BORDER_ALL
    cell.alignment = Alignment(horizontal='center', vertical='center')

  for row_offset, row_values in enumerate(df.itertuples(index=False), start=1):
    current_row = start_row + row_offset
    for col_idx, (col_name, value) in enumerate(zip(df.columns, row_values), start=1):
      cell = ws.cell(row=current_row, column=col_idx, value=value)
      cell.font = BODY_FONT
      cell.border = BORDER_ALL

      if col_name in currency_cols:
        cell.number_format = '"￥"#,##0'
        cell.alignment = Alignment(horizontal='right', vertical='center')
      elif col_name in number_cols:
        cell.number_format = '#,##0'
        cell.alignment = Alignment(horizontal='right', vertical='center')
      elif col_name in date_cols:
        cell.number_format = 'yyyy/mm/dd'
        cell.alignment = Alignment(horizontal='center', vertical='center')
      elif col_name in text_cols:
        cell.number_format = '@'
        cell.alignment = Alignment(horizontal='center', vertical='center')
      else:
        cell.alignment = Alignment(horizontal='left', vertical='center')

  return start_row + len(df) + 1


def export_report(df, summaries, output_path):

  output_path.parent.mkdir(parents=True, exist_ok=True)

  wb = Workbook()

  ws_sum = wb.active
  ws_sum.title = '集計サマリー'
  ws_sum.views.sheetView[0].showGridLines = False #Excel背景の薄い線を消す

  ws_sum['A1'] = '売上集計サマリー報告書'
  ws_sum['A1'].font = TITLE_FONT

  kpi_items = [
    ('総売上金額', int(df['売上金額'].sum()), '"￥"#,##0'),
    ('総販売数量', int(df['数量'].sum()), '#,##0'),
    ('有効取引件数', len(df), '#,##0'),
   ]

  for idx, (label, val, fmt) in enumerate(kpi_items, start=1):
    label_cell = ws_sum.cell(row=3, column=idx, value=label)
    label_cell.font = Font(name=FONT_NAME, size=9, bold=True, color='1F4E78')
    label_cell.fill = SUB_FILL
    label_cell.border = BORDER_ALL
    label_cell.alignment = Alignment(horizontal='center', vertical='center')

    val_cell = ws_sum.cell(row=4, column=idx, value=val)
    val_cell.font = Font(name=FONT_NAME, size=12, bold=True)
    val_cell.border = BORDER_ALL
    val_cell.number_format = fmt
    val_cell.alignment = Alignment(horizontal='right', vertical='center')

  next_row = 6
  sections = [
    ('■支店別売上集計', summaries['branch']),
    ('■月別売上集計', summaries['month']),
    ('■商品別売上集計', summaries['product']),
  ]

  for title, summary_df in sections:

    title_cell = ws_sum.cell(row=next_row, column=1, value=title)
    title_cell.font = SECTION_FONT
    next_row = write_table(
      ws_sum,
      start_row=next_row + 1,
      df = summary_df,
      currency_cols={'売上金額'},
      number_cols={'取引件数', '販売数量'},
      text_cols={'商品コード'},
    )
    next_row += 1

  auto_fit_columns(ws_sum)

  ws_det = wb.create_sheet(title='売上明細')

  detail_cols = [
    '売上日', '支店名', '顧客コード', '顧客名',
    '商品コード', '商品名', '数量', '単価', '売上金額', '元ファイル名',
  ]
  detail_df = df[detail_cols]

  write_table(
    ws_det,
    start_row=1,
    df=detail_df,
    currency_cols={'単価', '売上金額'},
    number_cols={'数量'},
    text_cols={'顧客コード', '商品コード'},
    date_cols={'売上日'},
  )

  last_col_letter = get_column_letter(len(detail_cols))
  ws_det.auto_filter.ref = f'A1:{last_col_letter}{len(detail_df) + 1}'
  ws_det.freeze_panes = 'A2'

  auto_fit_columns(ws_det)

  wb.save(output_path)
  print(f'報告書を出力しました: {output_path.resolve()}')


def main():

  try:

    if not INPUT_DIR.exists():
      raise FileNotFoundError(
        f"'{INPUT_DIR}' フォルダが見つかりません。フォルダを作成してCSV/Excelを入れてください。"
      )

    raw_df = load_all_files(INPUT_DIR)
    validate_columns(raw_df, '結合データ')
    cleaned_df = clean_data(raw_df)
    summaries = create_summaries(cleaned_df)

    export_report(cleaned_df, summaries, OUTPUT_FILE)
    print('すべての処理が正常に完了しました。')

  except PermissionError:

    print(
      f"[エラー] '{OUTPUT_FILE}' に書き込めませんでした。\n"
       "Excelでファイルを開いている場合は、閉じてからもう一度実行してください。"
    )
    sys.exit(1)

  except (FileFoundError, ValueError) as e:

    print(f'[エラー] {e}')
    sys.exit(1)

  except Exception as e:

    print(f'[想定外のエラー] 処理を中断しました: {e}')
    sys.exit(1)



if __name__ == '__main__':

  main()


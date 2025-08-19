
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import PatternFill

#для преобразования месяцев
def month_rus_to_datetime(month_str):
    months_map = {
        'январь': 1, 'февраль': 2, 'март': 3, 'апрель': 4, 'май': 5, 'июнь': 6,
        'июль': 7, 'август': 8, 'сентябрь': 9, 'октябрь': 10, 'ноябрь': 11, 'декабрь': 12
    }
    parts = month_str.lower().split()
    if len(parts) == 2:
        month = months_map.get(parts[0])
        year = int(parts[1])
        return pd.Timestamp(year=year, month=month, day=1)
    else:
        return pd.NaT

def colname_to_datetime(col):
    parts = col.split()
    if len(parts) == 2:
        month = parts[0].lower()
        year = int(parts[1])
        months_map = {
            'январь': 1, 'февраль': 2, 'март': 3, 'апрель': 4, 'май': 5, 'июнь': 6,
            'июль': 7, 'август': 8, 'сентябрь': 9, 'октябрь': 10, 'ноябрь': 11, 'декабрь': 12
        }
        return pd.Timestamp(year=year, month=months_map[month], day=1)
    else:
        return pd.NaT
def fix_v_nol_row(row, month_cols):
    """
    для строки с проектом проверяем колонки месяцев слева направо.
    если значение 'в ноль' и сумма по всем месяцам == 0, заменяем на значение предыдущего месяца.
    """
    values = row[month_cols].tolist()
    #ессли все оплаты == 0 или 'в ноль' (будем считать 'в ноль' как 0)
    all_zero = True
    for v in values:
        if isinstance(v, str):
            if v.lower() not in ['в ноль', '0', '0.0', '', '0,0']:
                all_zero = False
                break
        else:
            if v != 0 and not pd.isna(v):
                all_zero = False
                break
    if not all_zero:
        return row  # не меняем

    # проходим по месяцам и заменяем 'в ноль' на предыдущий месяц
    for i in range(1, len(month_cols)):
        current_val = row[month_cols[i]]
        if isinstance(current_val, str) and current_val.lower() == 'в ноль':
            prev_val = row[month_cols[i - 1]]
            # если предыдущий val - число, берем его, иначе 0
            if isinstance(prev_val, (int, float)) and not pd.isna(prev_val):
                row[month_cols[i]] = prev_val
            else:
                row[month_cols[i]] = 0.0
    return row

def clean_amount(x):
    if pd.isna(x):
        return 0.0
    if isinstance(x, str):
        x = x.replace('\xa0', '').replace(' ', '').replace(',', '.')
        try:
            return float(x)
        except:
            return 0.0
    return float(x)

#загрузка
prolongations = pd.read_csv('prolongations.csv')
financial = pd.read_csv('financial_data.csv')

#определяем месячные колонки
month_cols = [col for col in financial.columns if col not in ['id', 'Причина дубля', 'Account']]

#фильтрация проектов с 'стоп' или 'end' 

#создадим булеву маску для строк, где в любом месяце есть 'стоп' или 'end'
def has_stop_or_end(row):
    for col in month_cols:
        val = row[col]
        if isinstance(val, str):
            if val.lower() in ['стоп', 'end']:
                return True
    return False

mask_stop_end = financial.apply(has_stop_or_end, axis=1)
financial = financial[~mask_stop_end].copy()  # исключаем такие проекты

#обработка значений 'в ноль'

#заменим все 'в ноль' на строку 'в ноль' (если есть разная капитализация)
for col in month_cols:
    financial[col] = financial[col].astype(str).str.lower()

# Применяем функцию по строкам
financial = financial.apply(lambda row: fix_v_nol_row(row, month_cols), axis=1)

#приведение к числовому типу

def clean_amount(x):
    if pd.isna(x):
        return 0.0
    if isinstance(x, str):
        x = x.replace('\xa0', '').replace(' ', '').replace(',', '.')
        try:
            return float(x)
        except:
            return 0.0
    return float(x)

for col in month_cols:
    financial[col] = financial[col].apply(clean_amount)

financial_agg = financial.groupby(['id', 'Account'])[month_cols].sum().reset_index()

prolongations['month_dt'] = prolongations['month'].apply(month_rus_to_datetime)

df = pd.merge(prolongations[['id', 'month_dt', 'AM']], financial_agg, on='id', how='left')
df.rename(columns={'AM': 'manager'}, inplace=True)

df['manager'] = df['manager'].replace(['', 'без А/М', None], np.nan)
df = df[df['manager'].notna()]

month_cols_dt = {col: colname_to_datetime(col) for col in month_cols}

def calculate_prolongation_coefficients(df, month_cols_dt, year=2023):
    results = []
    months_2023 = [m for m in month_cols_dt.values() if m.year == year]
    months_2023.sort()

    for current_month in months_2023:
        prev_month = current_month - pd.DateOffset(months=1)
        prev_2_month = current_month - pd.DateOffset(months=2)

        current_col = [k for k,v in month_cols_dt.items() if v == current_month]
        prev_col = [k for k,v in month_cols_dt.items() if v == prev_month]
        prev_2_col = [k for k,v in month_cols_dt.items() if v == prev_2_month]

        if not current_col or not prev_col or not prev_2_col:
            continue

        current_col = current_col[0]
        prev_col = prev_col[0]
        prev_2_col = prev_2_col[0]

        for manager in df['manager'].unique():
            df_m = df[df['manager'] == manager]

            df_prev = df_m[df_m['month_dt'] == prev_month]
            sum_last_month = df_prev[prev_col].sum()
            sum_first_prolong = df_prev[current_col].sum()
            coef_first = sum_first_prolong / sum_last_month if sum_last_month > 0 else np.nan

            df_prev_2 = df_m[df_m['month_dt'] == prev_2_month]
            mask_no_first_prolong = df_prev_2[prev_col] == 0
            df_no_first_prolong = df_prev_2[mask_no_first_prolong]
            sum_last_month_2 = df_no_first_prolong[prev_2_col].sum()
            sum_second_prolong = df_no_first_prolong[current_col].sum()
            coef_second = sum_second_prolong / sum_last_month_2 if sum_last_month_2 > 0 else np.nan

            results.append({
                'month': current_month.strftime('%Y-%m'),
                'manager': manager,
                'coef_first_month': coef_first,
                'coef_second_month': coef_second
            })

            #берётся срез данных за предыдущий месяц (сверху +/- пояснения такие же, но тут по отделу в целом, а там под каждого человека)
        df_prev_all = df[df['month_dt'] == prev_month]
        sum_last_month_all = df_prev_all[prev_col].sum()
        sum_first_prolong_all = df_prev_all[current_col].sum()
        # рассчитывается коэффициент пролонгации первого месяца:  
        coef_first_all = sum_first_prolong_all / sum_last_month_all if sum_last_month_all > 0 else np.nan

        # берётся срез данных за два месяца назад
        df_prev_2_all = df[df['month_dt'] == prev_2_month]
        mask_no_first_prolong_all = df_prev_2_all[prev_col] == 0
        # отбираются строки, где первого пролонга не было:
        df_no_first_prolong_all = df_prev_2_all[mask_no_first_prolong_all]
        sum_last_month_2_all = df_no_first_prolong_all[prev_2_col].sum()
        sum_second_prolong_all = df_no_first_prolong_all[current_col].sum()
        # рассчитывается коэффициент пролонгации второго месяца:
        coef_second_all = sum_second_prolong_all / sum_last_month_2_all if sum_last_month_2_all > 0 else np.nan

        results.append({
            'month': current_month.strftime('%Y-%m'),
            'manager': 'Отдел в целом',
            'coef_first_month': coef_first_all,
            'coef_second_month': coef_second_all
        })

    return pd.DataFrame(results)

report_df = calculate_prolongation_coefficients(df, month_cols_dt, year=2023)

report_df['coef_first_month'] = pd.to_numeric(report_df['coef_first_month'], errors='coerce')
report_df['coef_second_month'] = pd.to_numeric(report_df['coef_second_month'], errors='coerce')

year_summary = report_df[report_df['manager'] != 'Отдел в целом'].groupby('manager').agg({
    'coef_first_month': 'mean',
    'coef_second_month': 'mean'
}).reset_index()

coef_first_dept = report_df[report_df['manager'] == 'Отдел в целом']['coef_first_month'].mean()
coef_second_dept = report_df[report_df['manager'] == 'Отдел в целом']['coef_second_month'].mean()

year_summary = pd.concat([
    year_summary,
    pd.DataFrame([['Отдел в целом', coef_first_dept, coef_second_dept]], columns=year_summary.columns)
], ignore_index=True)

#объединяем детальный и итоговый отчёт в один DataFrame с разделителем
separator_row = pd.DataFrame([['', '', '']], columns=year_summary.columns)
final_report = pd.concat([report_df, separator_row, year_summary], ignore_index=True)

#всё в Excel
excel_filename = 'prolongation_report_combined.xlsx'
final_report.to_excel(excel_filename, sheet_name='Итог за 2023', index=False)

#подсветка
wb = openpyxl.load_workbook(excel_filename)
ws = wb['Итог за 2023']

yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

#сёрф индекса колонки менеджера
header = [cell.value for cell in ws[1]]
manager_col_idx = header.index('manager') + 1

for row in ws.iter_rows(min_row=2):
    cell = row[manager_col_idx - 1]
    if cell.value == 'Отдел в целом':
        for c in row:
            c.fill = yellow_fill

wb.save(excel_filename)
print(f"Отчёт с подсветкой итогов отдела сохранён в {excel_filename}")



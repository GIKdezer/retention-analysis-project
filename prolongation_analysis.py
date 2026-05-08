import pandas as pd
import os

# =========================
# 0. Работаем из папки скрипта
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def path(file_name):
    return os.path.join(BASE_DIR, file_name)

# =========================
# 1. Загрузка данных
# =========================
fin = pd.read_csv(path('financial_data.csv')).rename(columns=lambda x: x.strip())
prol = pd.read_csv(path('prolongations.csv')).rename(columns=lambda x: x.strip())

# =========================
# 2. Очистка данных
# =========================

# Удаляем проекты со stop/end
mask_stop = fin.isin(['стоп', 'end']).any(axis=1)
fin = fin[~mask_stop].copy()

# Колонки месяцев
month_cols = [c for c in fin.columns if '2022' in c or '2023' in c]

# Очистка значений
def clean_money(val):
    if pd.isna(val):
        return 0.0
    s = str(val).strip().lower()

    if s in ['вноль', 'в ноль', 'нет', '-', 'none', '']:
        return 0.0

    s = s.replace('\xa0', '').replace(' ', '').replace(',', '.')
    try:
        return float(s)
    except:
        return 0.0

for col in month_cols:
    fin[col] = fin[col].apply(clean_money)

# =========================
# 3. Агрегация
# =========================
fin_agg = fin.groupby('id')[month_cols].sum().reset_index()

# Приведение типов
fin_agg['id'] = fin_agg['id'].astype(str).str.strip()
prol['id'] = prol['id'].astype(str).str.strip()
prol['month'] = prol['month'].astype(str).str.strip().str.capitalize()

# =========================
# 4. Месяцы
# =========================
months_rus = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
              'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']

results = []

# =========================
# 5. Расчёт
# =========================
for m in range(1, 13):

    curr_m = f"{months_rus[m-1]} 2023"
    prev_m = f"{months_rus[11]} 2022" if m == 1 else f"{months_rus[m-2]} 2023"

    pprev_m = (
        f"{months_rus[10]} 2022" if m == 1 else
        f"{months_rus[11]} 2022" if m == 2 else
        f"{months_rus[m-3]} 2023"
    )

    for manager in prol['AM'].unique():

        # -------- К1 --------
        ids_k1 = prol[
            (prol['AM'] == manager) &
            (prol['month'] == prev_m)
        ]['id'].unique()

        df_k1 = fin_agg[fin_agg['id'].isin(ids_k1)]

        k1_base = df_k1[prev_m].sum() if prev_m in df_k1.columns else 0
        k1_fact = df_k1[curr_m].sum() if curr_m in df_k1.columns else 0

        k1_count_base = len(df_k1)
        k1_count_fact = len(df_k1[df_k1[curr_m] > 0]) if curr_m in df_k1.columns else 0

        # -------- К2 --------
        ids_k2 = prol[
            (prol['AM'] == manager) &
            (prol['month'] == pprev_m)
        ]['id'].unique()

        df_k2 = fin_agg[fin_agg['id'].isin(ids_k2)]

        # не продлились в первый месяц
        if prev_m in df_k2.columns:
            df_k2 = df_k2[df_k2[prev_m] == 0]

        k2_base = df_k2[pprev_m].sum() if pprev_m in df_k2.columns else 0

        # продлились во второй месяц
        df_k2_fact = df_k2[df_k2[curr_m] > 0] if curr_m in df_k2.columns else df_k2

        k2_fact = df_k2_fact[curr_m].sum() if curr_m in df_k2.columns else 0

        k2_count_base = len(df_k2)
        k2_count_fact = len(df_k2_fact)

        results.append({
            'Месяц': curr_m,
            'AM': manager,

            'k1_base': k1_base,
            'k1_fact': k1_fact,
            'k1_count_base': k1_count_base,
            'k1_count_fact': k1_count_fact,

            'k2_base': k2_base,
            'k2_fact': k2_fact,
            'k2_count_base': k2_count_base,
            'k2_count_fact': k2_count_fact
        })

df_res = pd.DataFrame(results)

# =========================
# 6. Отчёт
# =========================
# Путь к папке для отчетов
reports_dir = os.path.join(BASE_DIR, 'reports')

# Создаем папку reports, если её нет
os.makedirs(reports_dir, exist_ok=True)

output_file = os.path.join(reports_dir, 'Отчет_Финальный.xlsx')

with pd.ExcelWriter(output_file) as writer:

    # --- Весь отдел ---
    dept = df_res.groupby('Месяц').sum(numeric_only=True)

    dept['Коэффициент 1'] = dept['k1_fact'] / dept['k1_base']
    dept['Коэффициент 2'] = dept['k2_fact'] / dept['k2_base']

    dept = dept.fillna(0)

    # сортировка месяцев
    dept = dept.reindex([f"{m} 2023" for m in months_rus])

    dept[['Коэффициент 1', 'Коэффициент 2']].to_excel(writer, sheet_name='Весь отдел')

    # --- Менеджеры за год ---
    mgr = df_res.groupby('AM').sum(numeric_only=True)

    mgr['К1'] = mgr['k1_fact'] / mgr['k1_base']
    mgr['К2'] = mgr['k2_fact'] / mgr['k2_base']

    mgr = mgr.fillna(0)

    mgr[['К1', 'К2']].to_excel(writer, sheet_name='Менеджеры за год')

    # --- По месяцам ---
    df_res.to_excel(writer, sheet_name='Менеджеры по месяцам', index=False)

print(f"Готово! Файл сохранён: {output_file}")
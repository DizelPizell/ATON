import pandas as pd
import re
import os
import csv
from datetime import datetime
from io import StringIO
from typing import Optional


def normalize_date(date_val) -> Optional[str]:
    if pd.isna(date_val) or date_val == '':
        return pd.NA
    
    date_str = str(date_val).strip()
    date_str = re.sub(r'\s+.*$', '', date_str)
    
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(date_str, fmt).date().isoformat()
        except ValueError:
            continue
    
    print(f"Предупреждение: не удалось распарсить дату '{date_val}'")
    return pd.NA


def normalize_fio(fio) -> Optional[str]:
    if pd.isna(fio) or fio == '':
        return fio
    
    fio = str(fio).strip()
    fio = re.sub(r'\s+', ' ', fio)
    
    parts = fio.split()
    
    if len(parts) == 3:
        if all(len(p) == 2 and p.endswith('.') for p in parts[1:]):
            return fio
        return f"{parts[0]} {parts[1][0]}.{parts[2][0]}."
    
    elif len(parts) > 3:
        initials = parts[-2:]
        surname = ' '.join(parts[:-2])
        
        if all(len(p) == 2 and p.endswith('.') for p in initials):
            return f"{surname} {initials[0]} {initials[1]}"
        else:
            return f"{surname} {parts[-2][0]}.{parts[-1][0]}."
    
    return fio


def normalize_company(name) -> Optional[str]:
    if pd.isna(name) or name == '':
        return name
    
    name = str(name)
    name = re.sub(r'["\'"]', '', name)
    name = re.sub(r'\s+', ' ', name.strip())
    
    replacements = {
        r'Общество с ограниченной ответственностью': 'ООО',
        r'Закрытое акционерное общество': 'ЗАО',
        r'Публичное акционерное общество': 'ПАО',
        r'Индивидуальный предприниматель': 'ИП',
    }
    
    for pattern, replacement in replacements.items():
        name = re.sub(pattern, replacement, name, flags=re.IGNORECASE)
    
    return name


def normalize_ownership(val) -> Optional[float]:
    if pd.isna(val) or val == '':
        return pd.NA
    
    val = str(val).replace('%', '').replace(',', '.').strip()
    val = re.sub(r'\s+', '', val)
    
    try:
        num = float(val)
        if 0 < num <= 1:
            return round(num * 100, 2)
        elif 1 < num <= 100:
            return round(num, 2)
        else:
            print(f"Предупреждение: значение доли {val} вне допустимого диапазона")
            return pd.NA
    except ValueError:
        print(f"Ошибка: не удалось преобразовать '{val}' в число")
        return pd.NA


def read_excel(name: str) -> pd.DataFrame:
    
    if not os.path.exists(name):
        raise FileNotFoundError(f"Файл {name} не найден")
    
    df = pd.read_excel(name, engine='openpyxl', header=None)
    
    if df.empty:
        return pd.DataFrame()
    
    csv_text = '\n'.join(str(row[0]) for _, row in df.iterrows())
    
    reader = csv.reader(StringIO(csv_text))
    rows = list(reader)
    
    if not rows:
        return pd.DataFrame()
    
    headers = rows[0]
    data = rows[1:]
    
    max_cols = len(headers)
    normalized_data = []
    
    for row in data:
        if len(row) > max_cols:
            new_row = []
            i = 0
            while i < len(row):
                if i < max_cols - 1:
                    new_row.append(row[i])
                    i += 1
                else:
                    new_row.append(','.join(row[i:]))
                    break
            normalized_data.append(new_row)
        elif len(row) < max_cols:
            normalized_data.append(row + [''] * (max_cols - len(row)))
        else:
            normalized_data.append(row)
    
    df_clean = pd.DataFrame(normalized_data, columns=headers)
    df_clean.index = range(1, len(df_clean) + 1)
    
    return df_clean


def analyze_ownership(df: pd.DataFrame):
    
    print("Анализ данных")
    
    total_shares = df.groupby('Company_name')['Ownership'].sum().reset_index()
    over_100 = total_shares[total_shares['Ownership'] > 100]
    
    print("\n1. Компании с суммарной долей >100%:")
    if not over_100.empty:
        for _, row in over_100.iterrows():
            print(f"   {row['Company_name']}: {row['Ownership']:.1f}%")
    else:
        print("   Нет таких компаний")
    
    print("\n2. Компании, где доли менялись во времени:")
    changes_found = False
    
    for company in df['Company_name'].dropna().unique():
        company_data = df[df['Company_name'] == company].sort_values('Ownership_date')
        
        if len(company_data) > 1 and company_data['Ownership'].nunique() > 1:
            changes_found = True
            print(f"\n   {company}:")
            for _, row in company_data.iterrows():
                print(f"      {row['FIO_owner']}: {row['Ownership']}% ({row['Ownership_date']})")
    
    if not changes_found:
        print("   Нет таких компаний")
    
    print("\n3. Владельцы в нескольких компаниях:")
    owner_companies = df.groupby('FIO_owner')['Company_name'].nunique().reset_index()
    multi_owners = owner_companies[owner_companies['Company_name'] > 1]
    
    if not multi_owners.empty:
        for _, row in multi_owners.iterrows():
            companies = df[df['FIO_owner'] == row['FIO_owner']]['Company_name'].tolist()
            print(f"   {row['FIO_owner']}: {row['Company_name']} компаний")
            print(f"      Компании: {', '.join(companies)}")
    else:
        print("Нет таких владельцев")


def main():
    try:
        df_clean = read_excel('corporate_links_raw.xlsx')
        print(f"Загружено {len(df_clean)} записей")
        
        if df_clean.empty:
            print("Файл пуст")
            return
        
        df_clean['FIO_owner'] = df_clean['FIO_owner'].apply(normalize_fio)
        df_clean['Company_name'] = df_clean['Company_name'].apply(normalize_company)
        df_clean['INN_company'] = df_clean['INN_company'].astype(str).str.strip()
        df_clean['INN_company'] = df_clean['INN_company'].replace(['nan', 'None', ''], pd.NA)
        df_clean['Ownership'] = df_clean['Ownership'].apply(normalize_ownership)
        df_clean['Ownership_date'] = df_clean['Ownership_date'].apply(normalize_date)
        
        missing_inn = df_clean[df_clean['INN_company'].isna()]
        print(f"\nЗаписи без ИНН: {len(missing_inn)}")
        if not missing_inn.empty:
            print(missing_inn[['FIO_owner', 'Company_name']].to_string(index=False))
        print("\n")  
        
        print("Результат нормализации")
        print(df_clean.to_string())
        print("\n")

        analyze_ownership(df_clean)
        
        output_file = 'normalized_data.xlsx'
        df_clean.to_excel(output_file, index=False)
        print(f"\nРезультат сохранен в {output_file}")
        
    except Exception as e:
        print(f"Ошибка: {e}")
        return


if __name__ == "__main__":
    main()
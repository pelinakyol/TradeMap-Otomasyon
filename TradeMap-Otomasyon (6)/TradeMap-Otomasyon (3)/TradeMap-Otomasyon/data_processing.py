import os
import time
import io
import re
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# Googletrans güvenli yükleme: yoksa None bırak
try:
    from googletrans import Translator
    from googletrans.gtoken import TokenAcquirer
    # --- Googletrans client ---
    translator_client = Translator()
    try:
        acquirer = TokenAcquirer(client=translator_client)
    except Exception:
        # TokenAcquirer bazı kurulumlarda gerekmez veya hata verebilir; hata bastırma
        acquirer = None
except Exception:
    translator_client = None
    acquirer = None
    print("⚠ googletrans bulunamadı veya başlatılamadı — otomatik çeviri devre dışı bırakıldı.")

# --- Çeviri önbelleği ---
translation_cache = {
    "HS Code": "HS Kodu",
    "Reporter": "Raporlayan Ülke",
    "Partner": "Ortak Ülke",
    "Trade Value (US$ Thousand)": "Ticaret Değeri (Bin USD)",
    "Trade Balance": "Ticaret Dengesi",
    "Annual growth in value (%)": "Yıllık Değer Artışı (%)",
    "Annual growth in quantity (%)": "Yıllık Miktar Artışı (%)",
    "Share in world exports (%)": "Dünya İhracat Payı (%)",
    "Share in world imports (%)": "Dünya İthalat Payı (%)",
    "Value": "Değer",
    "Quantity": "Miktar",
    "Unit": "Birim",
    "Year": "Yıl",
    "Period": "Dönem",
    "Country": "Ülke",
    "World": "Dünya",
    "Product": "Ürün",
    "Code": "Kod",
    "Flow": "Akış",
    "Exporters": "İhracatçılar",
    "Importers": "İthalatçılar",
    "Partner code": "Ortak Kodu",
    "Reporter code": "Raporlayan Kodu",
    "Indicator": "Gösterge",
    "Trade Value": "Ticaret Değeri",
    "Growth in value, ": "Değerde Büyüme, ",
    "imported": "ithal",
    "exported": "ihraç",
    "Unit value (USD/unit)": "Birim Değer (USD/Birim)",
    "Quantity Unit": "Miktar Birimi",
    "Average distance of supplying countries (km)": "Tedarikçi Ülkelerin Ortalama Mesafesi (KM)",
    "Concentration of supplying countries": "Tedarik eden ülkelerin yoğunlaşması",
    "Average tariff (estimated) applied by the country (%)": "Ülke tarafından uygulanan ortalama tarife (tahmini) (%)",
    "Product category": "Ürün kategorisi",
    "Number of importing companies available in Trade Map": "Ticaret Haritasında Mevcut İthalat Şirketi Sayısı",
    "Average distance of importing countries (km)": "İthalatçı Ülkelerin Ortalama Mesafesi (KM)",
    "Concentration of importing countries": "İthalatçı ülkelerin yoğunluğu",
    "Number of exporting companies available in Trade Map": "Ticaret haritasında mevcut ihracat şirketlerinin sayısı"
}

# --- Regex desenleri ---
year_pattern = re.compile(r'(\d{4})')
quarter_pattern = re.compile(r'(\d{4}).*?(Q\d{1})')
month_pattern = re.compile(r'(\d{4}).*?(M\d{2})')

def normalize_turkish_chars(text):
    """Türkçe karakterleri İngilizce karşılıklarına çevirir"""
    if not isinstance(text, str):
        return text
    text = text.replace('İ', 'I').replace('ı', 'i').replace('ş', 's').replace('Ş', 'S')
    text = text.replace('ç', 'c').replace('Ç', 'C').replace('ö', 'o').replace('Ö', 'O')
    text = text.replace('ü', 'u').replace('Ü', 'U').replace('ğ', 'g').replace('Ğ', 'G')
    return text

def find_data_table(tables_list):
    """HTML tablolarından veri tablosunu bulur"""
    best_match_df = pd.DataFrame()
    max_rows = 0
    
    for df in tables_list:
        df = df.dropna(how='all', axis=0).dropna(how='all', axis=1)
        if len(df) > 1:
            for i in range(len(df)):
                current_row = df.iloc[i].dropna().astype(str)
                is_potential_header = any(
                    col.strip().lower() in ['yıl', 'ülke', 'değer'] for col in current_row.to_list()
                ) or pd.to_numeric(current_row.str.replace('.', '').str.replace(',', ''), errors='coerce').isna().sum() > (len(current_row) * 0.5)
                
                if is_potential_header:
                    if i + 1 < len(df):
                        next_row = df.iloc[i+1].dropna().astype(str)
                        non_numeric_count = pd.to_numeric(next_row.str.replace('.', '').str.replace(',', ''), errors='coerce').isna().sum()
                        is_data_next = (non_numeric_count / len(next_row)) < 0.75
                        if is_data_next:
                            header = df.iloc[i].copy()
                            data = df.iloc[i+1:].copy()
                            data.columns = header.to_list()
                            return data.reset_index(drop=True)
    
    if tables_list:
        for df in tables_list:
            num_rows = df.shape[0]
            if num_rows > max_rows:
                max_rows = num_rows
                best_match_df = df
        return best_match_df.dropna(how='all', axis=0).dropna(how='all', axis=1)
    
    return pd.DataFrame()

def translate_headers(df):
    """Sütun başlıklarını Türkçeye çevirir"""
    new_columns = []
    cols_to_drop = []
    max_retries = 3
    retry_delay = 2
    
    for idx, col in enumerate(df.columns):
        col_str = str(col).strip()
        if col_str.lower() in ["nan", "none", "", " "]:
            cols_to_drop.append(idx)
            continue
            
        if col_str in translation_cache:
            new_columns.append(translation_cache[col_str])
            continue
       
        translated_parts = []
        remaining_str = col_str
       
        patterns_to_check = [(month_pattern, "Ay"), (quarter_pattern, "Çeyrek"), (year_pattern, "Yıl")]
        for pattern, type_str in patterns_to_check:
            match = pattern.search(remaining_str)
            if match:
                year_part = match.group(1)
               
                if type_str != "Yıl" and len(match.groups()) > 1:
                    period_part = match.group(2)
                    if type_str == "Çeyrek":
                        translated_parts.append(f"{year_part} Yılı Q{period_part.replace('Q', '')}")
                    else:
                        translated_parts.append(f"{year_part} Yılı M{period_part.replace('M', '')}")
                else:
                    translated_parts.append(f"Yıl {year_part}")
               
                remaining_str = remaining_str.replace(match.group(0), '', 1).strip()
       
        base_translation = ""
        if remaining_str:
            # Eğer translator_client yoksa çeviri denemesi yapma, remaining_str'i olduğu gibi kullan
            if translator_client is None:
                base_translation = remaining_str
            else:
                for attempt in range(max_retries):
                    try:
                        base_translation = translator_client.translate(remaining_str, dest='tr').text.strip()
                        if base_translation.lower() == "içine":
                            base_translation = ""
                        break
                    except Exception:
                        time.sleep(retry_delay)
                        if attempt == max_retries - 1:
                            base_translation = remaining_str
       
        final_translation = f"{base_translation} ({' '.join(translated_parts)})".strip()
        final_translation = final_translation.replace("()", "").strip()
       
        if not final_translation:
            final_translation = col_str
       
        # Eğer çeviri, orijinal string ile anlamlı şekilde aynıysa orijinali kullan
        if final_translation.lower() == col_str.lower():
            new_columns.append(col_str)
        else:
            new_columns.append(final_translation)
        translation_cache[col_str] = final_translation
       
    if cols_to_drop:
        df = df.drop(df.columns[cols_to_drop], axis=1)
        df.columns = [c for i, c in enumerate(new_columns) if i not in cols_to_drop]
    else:
        df.columns = new_columns
    
    return df

def add_yearly_differences(file_path):
    """Yıllık fark sütunlarını ekler"""
    try:
        wb = load_workbook(file_path)
        ws = wb.active
        headers = [str(cell.value) if cell.value is not None else "" for cell in ws[1]]
        existing_headers_lower = {h.lower() for h in headers}
        year_columns = []
        
        for idx, h in enumerate(headers, start=1):
            match = re.search(r'(\d{4})', h)
            if match:
                year_columns.append((idx, h, int(match.group(1))))
        
        if len(year_columns) < 2:
            wb.close()
            print("⚠ Yıl sütunu bulunamadı veya yeterli yıl yok. Fark sütunu eklenmedi.")
            return
        
        year_columns_sorted = sorted(year_columns, key=lambda x: x[2])
        
        def to_number(v):
            if v is None: return None
            if isinstance(v, (int, float)): return float(v)
            s = str(v).strip().replace('.', '').replace(',', '')
            try: return float(s)
            except ValueError: return None
        
        for i in range(1, len(year_columns_sorted)):
            prev_idx, prev_header, prev_year = year_columns_sorted[i - 1]
            curr_idx, curr_header, curr_year = year_columns_sorted[i]
            diff_header = f"{curr_year} - {prev_year} Farkı"
            
            if diff_header.lower() in existing_headers_lower: 
                continue
            
            new_col_idx = ws.max_column + 1
            header_cell = ws.cell(row=1, column=new_col_idx, value=diff_header)
            header_cell.font = Font(bold=True, color="FF0000")
            
            for row in range(2, ws.max_row + 1):
                prev_val = ws.cell(row=row, column=prev_idx).value
                curr_val = ws.cell(row=row, column=curr_idx).value
                p = to_number(prev_val)
                c = to_number(curr_val)
                
                if p is None or c is None: 
                    diff = None
                else: 
                    diff = c - p
                
                ws.cell(row=row, column=new_col_idx, value=diff)
            
            existing_headers_lower.add(diff_header.lower())
        
        wb.save(file_path)
        wb.close()
        print(f"✅ Yıllık fark sütunları eklendi: {os.path.basename(file_path)}")
    
    except Exception as e:
        print(f"❌ Yıllık fark ekleme hatası: {e}")

def add_quarterly_differences(file_path):
    """Çeyreklik fark sütunlarını ekler"""
    try:
        wb = load_workbook(file_path)
        ws = wb.active
        headers = [str(cell.value) if cell.value is not None else "" for cell in ws[1]]
        existing_headers_lower = {h.lower() for h in headers}
        quarter_columns = []
        
        for idx, h in enumerate(headers, start=1):
            match = re.search(r'(\d{4}).*?(Q\d{1})', h)
            if match:
                year = int(match.group(1))
                quarter = int(match.group(2).replace('Q',''))
                quarter_columns.append({'index': idx, 'header': h, 'year': year, 'quarter': quarter})
       
        if len(quarter_columns) < 2:
            wb.close()
            print("⚠ Yeterli çeyrek sütunu bulunamadı. Fark sütunu eklenmedi.")
            return

        quarter_columns_sorted = sorted(quarter_columns, key=lambda x: (x['year'], x['quarter']))
       
        def to_number(v):
            if v is None: return None
            if isinstance(v, (int, float)): return float(v)
            s = str(v).strip().replace('.', '').replace(',', '')
            try: return float(s)
            except ValueError: return None
           
        # Ardışık çeyrekler arası fark hesaplama
        for i in range(1, len(quarter_columns_sorted)):
            prev_col = quarter_columns_sorted[i-1]
            curr_col = quarter_columns_sorted[i]
           
            if (curr_col['year'] == prev_col['year'] and curr_col['quarter'] == prev_col['quarter'] + 1) or \
               (curr_col['year'] == prev_col['year'] + 1 and curr_col['quarter'] == 1 and prev_col['quarter'] == 4):
                
                diff_header = f"{curr_col['year']}-Q{curr_col['quarter']} - {prev_col['year']}-Q{prev_col['quarter']} Farkı"
                if diff_header.lower() not in existing_headers_lower:
                    new_col_idx = ws.max_column + 1
                    ws.cell(row=1, column=new_col_idx, value=diff_header).font = Font(bold=True, color="FF0000")
                    
                    for row in range(2, ws.max_row + 1):
                        prev_val = to_number(ws.cell(row=row, column=prev_col['index']).value)
                        curr_val = to_number(ws.cell(row=row, column=curr_col['index']).value)
                        
                        if prev_val is not None and curr_val is not None:
                            ws.cell(row=row, column=new_col_idx, value=curr_val - prev_val)
                    
                    existing_headers_lower.add(diff_header.lower())

        # Aynı çeyrek, farklı yıllar arası fark hesaplama
        quarters = {}
        for col in quarter_columns:
            q_key = col['quarter']
            if q_key not in quarters: 
                quarters[q_key] = []
            quarters[q_key].append(col)
           
        for q_key in quarters:
            sorted_by_year = sorted(quarters[q_key], key=lambda x: x['year'])
            for i in range(1, len(sorted_by_year)):
                prev_col = sorted_by_year[i-1]
                curr_col = sorted_by_year[i]
                diff_header = f"{curr_col['year']}-Q{q_key} - {prev_col['year']}-Q{q_key} Farkı"
                
                if diff_header.lower() not in existing_headers_lower:
                    new_col_idx = ws.max_column + 1
                    ws.cell(row=1, column=new_col_idx, value=diff_header).font = Font(bold=True, color="FF0000")
                    
                    for row in range(2, ws.max_row + 1):
                        prev_val = to_number(ws.cell(row=row, column=prev_col['index']).value)
                        curr_val = to_number(ws.cell(row=row, column=curr_col['index']).value)
                        
                        if prev_val is not None and curr_val is not None:
                            ws.cell(row=row, column=new_col_idx, value=curr_val - prev_val)
                    
                    existing_headers_lower.add(diff_header.lower())

        wb.save(file_path)
        wb.close()
        print(f"✅ Üç aylık fark sütunları eklendi: {os.path.basename(file_path)}")
    
    except Exception as e:
        print(f"❌ Üç aylık fark ekleme hatası: {e}")

def add_monthly_differences(file_path):
    """Aylık fark sütunlarını ekler"""
    try:
        wb = load_workbook(file_path)
        ws = wb.active
        headers = [str(cell.value) if cell.value is not None else "" for cell in ws[1]]
        existing_headers_lower = {h.lower() for h in headers}
        monthly_columns = []
        
        for idx, h in enumerate(headers, start=1):
            match = re.search(r'(\d{4}).*?(M\d{2})', h)
            if match:
                year = int(match.group(1))
                month = int(match.group(2).replace('M', ''))
                monthly_columns.append({'index': idx, 'header': h, 'year': year, 'month': month})

        if len(monthly_columns) < 2:
            wb.close()
            print("⚠ Yeterli aylık sütun bulunamadı. Fark sütunu eklenmedi.")
            return

        monthly_columns_sorted = sorted(monthly_columns, key=lambda x: (x['year'], x['month']))
       
        def to_number(v):
            if v is None: return None
            if isinstance(v, (int, float)): return float(v)
            s = str(v).strip().replace('.', '').replace(',', '')
            try: return float(s)
            except ValueError: return None

        # Ardışık aylar arası fark hesaplama
        for i in range(1, len(monthly_columns_sorted)):
            prev_col = monthly_columns_sorted[i-1]
            curr_col = monthly_columns_sorted[i]
            
            if (curr_col['year'] == prev_col['year'] and curr_col['month'] == prev_col['month'] + 1) or \
               (curr_col['year'] == prev_col['year'] + 1 and curr_col['month'] == 1 and prev_col['month'] == 12):
                
                diff_header = f"{curr_col['year']}-M{curr_col['month']:02d} - {prev_col['year']}-M{prev_col['month']:02d} Farkı"
                if diff_header.lower() not in existing_headers_lower:
                    new_col_idx = ws.max_column + 1
                    ws.cell(row=1, column=new_col_idx, value=diff_header).font = Font(bold=True, color="FF0000")
                    
                    for row in range(2, ws.max_row + 1):
                        prev_val = to_number(ws.cell(row=row, column=prev_col['index']).value)
                        curr_val = to_number(ws.cell(row=row, column=curr_col['index']).value)
                        
                        if prev_val is not None and curr_val is not None:
                            ws.cell(row=row, column=new_col_idx, value=curr_val - prev_val)
                    
                    existing_headers_lower.add(diff_header.lower())

        # Aynı ay, farklı yıllar arası fark hesaplama
        months = {}
        for col in monthly_columns:
            m_key = col['month']
            if m_key not in months: 
                months[m_key] = []
            months[m_key].append(col)
       
        for m_key in months:
            sorted_by_year = sorted(months[m_key], key=lambda x: x['year'])
            for i in range(1, len(sorted_by_year)):
                prev_col = sorted_by_year[i-1]
                curr_col = sorted_by_year[i]
                diff_header = f"{curr_col['year']}-M{m_key:02d} - {prev_col['year']}-M{m_key:02d} Farkı"
                
                if diff_header.lower() not in existing_headers_lower:
                    new_col_idx = ws.max_column + 1
                    ws.cell(row=1, column=new_col_idx, value=diff_header).font = Font(bold=True, color="FF0000")
                    
                    for row in range(2, ws.max_row + 1):
                        prev_val = to_number(ws.cell(row=row, column=prev_col['index']).value)
                        curr_val = to_number(ws.cell(row=row, column=curr_col['index']).value)
                        
                        if prev_val is not None and curr_val is not None:
                            ws.cell(row=row, column=new_col_idx, value=curr_val - prev_val)
                    
                    existing_headers_lower.add(diff_header.lower())
       
        wb.save(file_path)
        wb.close()
        print(f"✅ Aylık fark sütunları eklendi: {os.path.basename(file_path)}")
    
    except Exception as e:
        print(f"❌ Aylık fark ekleme hatası: {e}")
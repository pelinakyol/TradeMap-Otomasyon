import os
import time
import io
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from selenium.common.exceptions import TimeoutException, WebDriverException
from data_processing import (
    find_data_table, translate_headers, add_yearly_differences,
    add_quarterly_differences, add_monthly_differences, normalize_turkish_chars
)

# Globals for buttons
trade_tabs = {
    "İthalat": "ctl00_PageContent_label_RadioButton_TradeType_Import",
    "İhracat": "ctl00_PageContent_label_RadioButton_TradeType_Export"
}

buttons_to_download = {
    "TicaretGostergeleri": "ctl00_PageContent_Button_TradeIndicators",
    "YillikZamanSerisi": "ctl00_PageContent_Button_TimeSeries",
    "UcAylikZamanSerisi": "ctl00_PageContent_Button_TimeSeries_Q",
    "AylikZamanSerisi": "ctl00_PageContent_Button_TimeSeries_M"
}

def setup_driver(download_directory):
    """Chrome WebDriver'ı ayarla ve yapılandır - Otomatik Chrome versiyonu algılaması ile"""
    from selenium import webdriver
    from selenium.webdriver.chrome.service import Service
    
    options = webdriver.ChromeOptions()
    prefs = {
        "download.default_directory": download_directory,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }
    options.add_experimental_option("prefs", prefs)
    
    # ChromeDriver otomatik yönetimi
    try:
        from webdriver_manager.chrome import ChromeDriverManager
        from webdriver_manager.core.os_manager import ChromeType
        
        try:
            driver_path = ChromeDriverManager().install()
            service = Service(driver_path)
            driver = webdriver.Chrome(service=service, options=options)
            print(f"✅ ChromeDriver başarıyla yüklendi: {driver_path}")
            return driver
        except Exception as e:
            print(f"⚠ Normal Chrome başarısız: {e}, Chromium deneniyor...")
            driver_path = ChromeDriverManager(chrome_type=ChromeType.CHROMIUM).install()
            service = Service(driver_path)
            driver = webdriver.Chrome(service=service, options=options)
            print(f"✅ Chromium ChromeDriver başarıyla yüklendi")
            return driver
                
    except ImportError:
        print("⚠ webdriver-manager bulunamadı, sistem ChromeDriver denenecek...")
        try:
            driver = webdriver.Chrome(options=options)
            print("✅ Sistem ChromeDriver kullanılıyor")
            return driver
        except Exception as e:
            print(f"❌ ChromeDriver başlatılamadı: {e}")
            print("\nÇözüm:")
            print("pip install webdriver-manager")
            raise

# Geri kalan kodunuz aynı kalacak...

def get_latest_file(directory, timeout=60, check_interval=1, existing_files=None):
    if existing_files is None:
        existing_files = set()
    start_time = time.time()
    while time.time() - start_time < timeout:
        current_files = set(os.listdir(directory))
        new_files = list(current_files - existing_files)
        downloaded_files = [f for f in new_files if (f.endswith('.xls') or f.endswith('.xlsx')) and not f.startswith('raw_')]
        if downloaded_files:
            latest_file_name = max(downloaded_files, key=lambda f: os.path.getctime(os.path.join(directory, f)))
            latest_file_path = os.path.join(directory, latest_file_name)
            try:
                file_size_1 = os.path.getsize(latest_file_path)
                time.sleep(check_interval)
                file_size_2 = os.path.getsize(latest_file_path)
                if file_size_1 == file_size_2 and file_size_1 > 0:
                    return latest_file_path
            except OSError:
                continue
        time.sleep(check_interval)
    return None

def style_excel_file(file_path):
    try:
        wb = load_workbook(file_path)
        ws = wb.active
       
        thin_border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )
        blue_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
        red_font = Font(bold=True, color="FF0000")
        dark_blue_font = Font(bold=True, color="000080")
       
        # A1 satırını maviye boyama
        for cell in ws[1]:
            cell.fill = blue_fill
            cell.font = dark_blue_font
       
        # A1-A3 arası hücreleri birleştirme ve stil verme
        try:
            ws.merge_cells("A1:C1")
            ws.cell(row=1, column=1).value = f"Ürün kodu: {ws.cell(row=1, column=1).value}"
        except Exception:
            pass

        try:
            ws.merge_cells("A2:C2")
            ws.cell(row=2, column=1).value = f"Raporlayan Ülke: {ws.cell(row=2, column=1).value}"
        except Exception:
            pass
       
        # Başlık satırlarını stilize etme (4, 5, 6. satırlar)
        for row_idx in range(4, 7):
            if row_idx <= ws.max_row:
                for col_idx in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                   
                    if cell.value is not None:
                        cell_value_str = str(cell.value)
                       
                        if "Farkı" in cell_value_str:
                            cell.font = red_font
                        else:
                            cell.font = Font(bold=True)
                       
                        cell.fill = blue_fill
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        cell.border = thin_border

        # Veri satırlarını stilize etme
        for row in ws.iter_rows(min_row=7):
            for cell in row:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = thin_border

        # Geliştirilmiş sütun genişliği hesaplama
        column_widths = {}
        for row in ws.iter_rows(min_row=6):
            for cell in row:
                if cell.value:
                    text_value = str(cell.value).strip()
                    if '\n' in text_value:
                        text_length = max(len(line) for line in text_value.split('\n'))
                    else:
                        text_length = len(text_value)
                   
                    col_letter = get_column_letter(cell.column)
                    current_width = column_widths.get(col_letter, 0)
                    column_widths[col_letter] = max(current_width, text_length)

        # Genişlikleri ayarla
        for col_letter, width in column_widths.items():
            adjusted_width = width + 2
           
            if col_letter == 'A':
                adjusted_width = max(adjusted_width, 25)

            adjusted_width = max(15, adjusted_width)
            if adjusted_width > 60:
                adjusted_width = 60
           
            ws.column_dimensions[col_letter].width = adjusted_width

        wb.save(file_path)
        wb.close()
    except Exception as e:
        print(f"❌ Excel stil hatası: {e}")

def process_and_save_data(trade_name, name, driver, wait, download_directory):
    try:
        print(f" - {name} indiriliyor...")
        indicator_button = wait.until(EC.element_to_be_clickable((By.ID, buttons_to_download[name])))
        driver.execute_script("arguments[0].click();", indicator_button)
        time.sleep(6)

        try:
            output_option_dropdown = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, "//select[contains(@id, 'DropDownList_OutputOption')]"))
            )
            select = Select(output_option_dropdown)
            select.select_by_value("ByCountry")
            print("✅ 'By country' seçeneği ayarlandı.")
            time.sleep(2)
        except Exception:
            print(f"ℹ '{name}' sayfasında 'by country' seçeneği bulunamadı, atlanıyor.")

        excel_button = wait.until(EC.element_to_be_clickable(
            (By.ID, "ctl00_PageContent_GridViewPanelControl_ImageButton_ExportExcel")
        ))
        excel_button.click()
        print(f" 📊 '{name}' için Excel indirme komutu gönderildi.")
        existing_files = set(os.listdir(download_directory))
        file_path = get_latest_file(download_directory, existing_files=existing_files)
        if file_path is None:
            print(f"❌ Hata: {name} için dosya indirilemedi (zaman aşımı).")
            return

        print(f" ✅ İndirildi: {os.path.basename(file_path)}")
        try:
            with open(file_path, 'rb') as f:
                file_content = io.BytesIO(f.read())
            tables_list = []
            try:
                tables_list = pd.read_html(file_content, header=None, encoding='utf-8')
                if not tables_list:
                    raise Exception("HTML tablosu bulunamadı")
            except Exception:
                file_content.seek(0)
                try:
                    tables_list = pd.read_html(file_content, header=None, encoding='cp1252')
                    if not tables_list:
                        raise Exception("HTML tablosu bulunamadı")
                except Exception:
                    file_content.seek(0)
                    tables_list = [pd.read_excel(file_content, header=None)]
            processed_df = find_data_table(tables_list)
            if processed_df.empty:
                print(f" ⚠ Dosya içinde veri tablosu bulunamadı: {os.path.basename(file_path)}")
                os.remove(file_path)
                return

            processed_df = translate_headers(processed_df)
            file_name_base = os.path.splitext(os.path.basename(file_path))[0]
            unique_name_part = f"{normalize_turkish_chars(trade_name).replace(' ', '')}{normalize_turkish_chars(name).replace(' ', '')}"
            raw_file_path = os.path.join(download_directory, f"raw{unique_name_part}.xlsx")
            processed_df.to_excel(raw_file_path, index=False)

            if name == "YillikZamanSerisi":
                add_yearly_differences(raw_file_path)
            elif name == "UcAylikZamanSerisi":
                add_quarterly_differences(raw_file_path)
            elif name == "AylikZamanSerisi":
                add_monthly_differences(raw_file_path)

            try:
                os.remove(file_path)
            except OSError:
                pass
            print(f" ✅ İşlendi: '{os.path.basename(raw_file_path)}'")
        except Exception as e:
            print(f"❌ İşleme hatası: {e}")
            try:
                os.remove(file_path)
            except:
                pass
    except Exception as e:
        print(f"⚠ İndirme başarısız: {trade_name} - {name}. Hata: {e}")

# combine_excel_files fonksiyonu aynı kalıyor - çok uzun olduğu için buraya kopyalamıyorum
# Mevcut kodunuzdaki combine_excel_files ve append_to_existing_file fonksiyonlarını aynen kullanın

def combine_excel_files(directory, product_code, reporter_country, append_mode=False, combined_filename="TradeMap_TumVeriler.xlsx"):
    """
    İkinci görüntüdeki gibi çok seviyeli başlık yapısı ile dosyaları birleştirir
    append_mode=True ise mevcut dosyaya arada boşluk bırakmadan yeni sütunları ekler
    """
    files = [f for f in os.listdir(directory) if f.startswith('raw') and f.endswith('.xlsx')]
   
    if not files:
        print("⚠ Birleştirilecek 'raw' dosyası bulunamadı.")
        return
   
    print(f"📁 Bulunan dosyalar: {files}")
   
    # Ana kategoriler sırası (şirketler hariç)
    main_categories = [
        ("Ithalat", "YillikZamanSerisi", "Dünya Yıllık İthalatı"),
        ("Ithalat", "UcAylikZamanSerisi", "Dünya Çeyreklik İthalatı"),
        ("Ithalat", "TicaretGostergeleri", "Dünya İthalat Ticaret Göstergeleri"),
        ("Ithalat", "AylikZamanSerisi", "Dünya Aylık İthalatı"),
        ("Ihracat", "YillikZamanSerisi", "Dünya Yıllık İhracatı"),
        ("Ihracat", "UcAylikZamanSerisi", "Dünya Çeyreklik İhracatı"),
        ("Ihracat", "TicaretGostergeleri", "Dünya İhracat Ticaret Göstergeleri"),
        ("Ihracat", "AylikZamanSerisi", "Dünya Aylık İhracatı")
    ]
   
    # Eğer reporter_country parametresi verilmişse "Dünya" kelimesini değiştir
    if reporter_country and reporter_country != "World":
        adjusted_main_categories = []
        for t, c, disp in main_categories:
            # Değiştirirken hem "Dünya" hem "World" olasılıklarını da göz önünde bulundur
            new_disp = disp.replace("Dünya", reporter_country).replace("World", reporter_country)
            adjusted_main_categories.append((t, c, new_disp))
        main_categories = adjusted_main_categories
   
    combined_path = os.path.join(directory, combined_filename)
    
    # APPEND MODE: Mevcut dosya varsa ve append_mode=True ise mevcut dosyayı güncelle
    if append_mode and os.path.exists(combined_path):
        return append_to_existing_file(combined_path, files, main_categories, directory, product_code, reporter_country)
    
    # Yeni dosya oluştur
    wb = Workbook()
    ws = wb.active
    ws.title = "Birleşik Veri"

    all_countries = set()
    all_column_data = {}  
    column_structure = []  
   
    # Her dosyayı işle ve veri topla
    for trade_type, category, display_name in main_categories:
        # Ülkeye özel dosyalar için prefix kontrolü
        matching_files = []
        
        if reporter_country and reporter_country != "World":
            # Ülkeye özel dosyalar için prefix ile ara
            country_prefix = f"{normalize_turkish_chars(reporter_country).replace(' ', '')}_"
            file_pattern = f"raw{country_prefix}{trade_type}{category}"
        else:
            # Dünya dosyaları için normal arama
            file_pattern = f"raw{trade_type}{category}"
        
        matching_files = [f for f in files if f.startswith(file_pattern)]
       
        if not matching_files:
            continue
           
        file_path = os.path.join(directory, matching_files[0])
       
        try:
            df = pd.read_excel(file_path)
            if df.empty:
                continue
               
            # İlk sütunu ülke olarak kabul et
            df.columns = ['ÜLKE'] + [f'COL_{i}' for i in range(1, len(df.columns))]
           
            # İlk sütundaki ülkeleri temizle
            df['ÜLKE'] = df['ÜLKE'].astype(str).str.strip()
            df = df[df['ÜLKE'].notna() & (df['ÜLKE'] != 'nan') & (df['ÜLKE'] != '')]
           
            # Orijinal sütun isimlerini geri al
            original_df = pd.read_excel(file_path)
            data_columns = list(original_df.columns[1:])
           
            # Her ülke için veri topla
            for _, row in df.iterrows():
                country = row['ÜLKE']
                if not country or country == 'nan':
                    continue
                   
                all_countries.add(country)
               
                if country not in all_column_data:
                    all_column_data[country] = {}
               
                # Her veri sütunu için
                for i, col_name in enumerate(data_columns, 1):
                    if f'COL_{i}' in row:
                        value = row[f'COL_{i}']
                        key = (trade_type, category, col_name)
                        all_column_data[country][key] = value
           
            # Sütun yapısını kaydet
            for col_name in data_columns:
                column_structure.append((trade_type, category, display_name, col_name))
               
        except Exception as e:
            print(f"❌ {matching_files[0]} dosyası işlenemedi: {e}")
            continue
   
    if not all_countries:
        print("❌ Hiç ülke verisi bulunamadı!")
        return

    # YENİ CANLI RENK PALETİ - Daha canlı ve çeşitli renkler
    header_colors = [
        "FF6B35",  # Turuncu - Yıllık İthalat
        "F7931E",  # Parlak Turuncu - Çeyreklik İthalat
        "FFD23F",  # Altın Sarısı - İthalat Ticaret Göstergeleri
        "FFA500",  # Portakal - Aylık İthalat
        "9B59B6",  # Mor - Yıllık İhracat
        "8E44AD",  # Koyu Mor - Çeyreklik İhracat
        "AF7AC5",  # Açık Mor - İhracat Ticaret Göstergeleri
        "BB8FCE"   # Lavanta - Aylık İhracat
    ]
   
    # Excel yapısını oluştur - ÇOK SEVİYELİ BAŞLIK
    current_col = 2  # B sütunundan başla
    main_header_ranges = []  
   
    # Ana başlık aralıklarını hesapla
    current_main_category = ""
    main_start_col = current_col
    color_index = 0
   
    for trade_type, category, display_name, column_name in column_structure:
        if display_name != current_main_category:
            # Önceki ana kategoriyi kaydet
            if current_main_category:
                main_header_ranges.append((main_start_col, current_col - 1, current_main_category, header_colors[color_index % len(header_colors)]))
                color_index += 1
           
            current_main_category = display_name
            main_start_col = current_col
       
        current_col += 1
   
    # Son ana kategoriyi kaydet
    if current_main_category:
        main_header_ranges.append((main_start_col, current_col - 1, current_main_category, header_colors[color_index % len(header_colors)]))
   
    # 1. SATIR - ÜRÜN KODU VE ANA BAŞLIKLAR
    # Önce ürün kodu hücresini oluştur
    ws.cell(row=1, column=1, value=f"Ürün kodu: {product_code}")
    product_cell = ws.cell(row=1, column=1)
    product_cell.font = Font(bold=True, size=14, color="FFFFFF")
    product_cell.fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")  # Koyu gri-mavi
    product_cell.alignment = Alignment(horizontal="center", vertical="center")
   
    # Daha sonra ana başlıkları ekle
    for start_col, end_col, title, color in main_header_ranges:
        # Ana başlık hücresini oluştur
        cell = ws.cell(row=1, column=start_col, value=title)
        cell.font = Font(bold=True, size=12, color="FFFFFF")
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
       
        # Birden fazla sütun varsa merge et
        if start_col != end_col:
            ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
   
    # 2. SATIR - "ÜLKELER" BAŞLIĞI VE ALT BAŞLIKLAR
    ws.cell(row=2, column=1, value="ÜLKELER")
    countries_cell = ws.cell(row=2, column=1)
    countries_cell.font = Font(bold=True, size=12, color="FFFFFF")
    countries_cell.fill = PatternFill(start_color="E74C3C", end_color="E74C3C", fill_type="solid")  # Kırmızı
    countries_cell.alignment = Alignment(horizontal="center", vertical="center")
   
    # Alt başlıkları ekle
    current_col = 2
    color_index = 0
    current_main_category = ""
   
    for trade_type, category, display_name, column_name in column_structure:
        if display_name != current_main_category:
            current_main_category = display_name
            color_index = (color_index + 1) if display_name != column_structure[0][2] else 0
       
        # Sütun başlığını daha okunabilir hale getir
        formatted_column_name = column_name.replace(" ", "\n") if len(column_name) > 15 else column_name
       
        cell = ws.cell(row=2, column=current_col, value=formatted_column_name)
        cell.font = Font(bold=True, size=9, color="FFFFFF")
        cell.fill = PatternFill(start_color=header_colors[color_index % len(header_colors)],
                               end_color=header_colors[color_index % len(header_colors)], fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        current_col += 1
   
    # Ülkeleri sırala: World en başta, sonra alfabetik
    def sort_countries(countries_list):
        world_variants = []
        other_countries = []
       
        for country in countries_list:
            if country and country.lower() in ['world', 'dünya', 'tüm dünya', 'global']:
                world_variants.append(country)
            else:
                other_countries.append(country)
       
        return sorted(world_variants) + sorted(other_countries)
   
    # VERİ SATIRLARI - 3. satırdan başlayarak
    sorted_countries = sort_countries([c for c in all_countries if c and c != 'nan'])
   
    # Ülkeler için yeni renk paleti - Daha canlı yeşil tonları
    country_row_fill = PatternFill(start_color="1ABC9C", end_color="1ABC9C", fill_type="solid")  # Turkuaz-yeşil
   
    for row_idx, country in enumerate(sorted_countries, start=3):
        # Ülke adını yaz - YENİ CANLI RENK
        country_cell = ws.cell(row=row_idx, column=1, value=country)
        country_cell.font = Font(bold=True, size=10, color="FFFFFF")  # Beyaz yazı
        country_cell.fill = country_row_fill  
        country_cell.alignment = Alignment(horizontal="center", vertical="center")
       
        # Her sütun için veriyi yaz - AÇIK YEŞİL ARKA PLAN
        data_row_fill = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")  # Çok açık mint yeşili
        current_col = 2
        for trade_type, category, display_name, column_name in column_structure:
            value = None
            if country in all_column_data:
                key = (trade_type, category, column_name)
                value = all_column_data[country].get(key)
           
            cell = ws.cell(row=row_idx, column=current_col, value=value)
            cell.fill = data_row_fill  
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = Font(size=9, color="2C3E50")  # Koyu gri yazı
            current_col += 1
   
    # SÜTUN GENİŞLİKLERİNİ AYARLA
    for col_idx in range(1, ws.max_column + 1):
        max_length = 0
        column_letter = get_column_letter(col_idx)
       
        # Başlık ve veri satırlarından maksimum uzunluğu bul
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15), min_col=col_idx, max_col=col_idx):
            for cell in row:
                if cell.value:
                    # Çok satırlı metinler için en uzun satırı al
                    text_lines = str(cell.value).split('\n')
                    max_line_length = max(len(line) for line in text_lines)
                    max_length = max(max_length, max_line_length)
       
        if col_idx == 1:  # Ülkeler sütunu
            ws.column_dimensions[column_letter].width = max(18, max_length + 2)
        else:  # Diğer sütunlar
            ws.column_dimensions[column_letter].width = max(10, min(max_length + 2, 20))

    # SATIR YÜKSEKLİKLERİNİ AYARLA - İkinci görüntüdeki gibi
    for row_idx in range(1, ws.max_row + 1):
        if row_idx == 1:  # Ana başlık + Ürün kodu satırı
            ws.row_dimensions[row_idx].height = 35
        elif row_idx == 2:  # Alt başlık satırı - ÇOK YÜKSEK (çok satırlı başlıklar için)
            ws.row_dimensions[row_idx].height = 80
        else:  # Veri satırları
            ws.row_dimensions[row_idx].height = 22

    # KENARLIKLARI EKLE
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )
   
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            cell.border = thin_border

    # ÜLKELER sütununu sabitle (A sütunu sabit kalsın, sağa kaydırmada görünür olsun)
    try:
        ws.freeze_panes = "B3"
    except Exception as e:
        print(f"⚠ freeze_panes uygularken hata: {e}")
   
    wb.save(combined_path)
    wb.close()
   
    print(f"🎉 Başarıyla birleştirildi: {combined_filename}")
    print(f"📊 Ülke sayısı: {len(sorted_countries)}, Sütun sayısı: {len(column_structure)}")

def append_to_existing_file(combined_path, files, main_categories, directory, product_code, reporter_country):
    """
    Mevcut Excel dosyasına yeni sütunları arada boşluk bırakmadan ekler
    """
    print(f"📝 Mevcut dosyaya ekleme yapılıyor: {os.path.basename(combined_path)}")
    
    try:
        # Mevcut dosyayı aç
        wb = load_workbook(combined_path)
        ws = wb.active
        
        # Mevcut sütun sayısını al
        existing_max_col = ws.max_column
        next_col_start = existing_max_col + 1
        
        # Yeni veri toplama
        all_countries = set()
        all_column_data = {}
        column_structure = []
        
        # Mevcut ülkeleri oku (A sütunundan)
        existing_countries = []
        for row_idx in range(3, ws.max_row + 1):
            country_cell = ws.cell(row=row_idx, column=1)
            if country_cell.value:
                existing_countries.append(str(country_cell.value).strip())
                all_countries.add(str(country_cell.value).strip())
        
        # Yeni dosyalardan veri topla
        for trade_type, category, display_name in main_categories:
            # Ülkeye özel dosyalar için prefix ile ara
            country_prefix = f"{normalize_turkish_chars(reporter_country).replace(' ', '')}_"
            file_pattern = f"raw{country_prefix}{trade_type}{category}"
            matching_files = [f for f in files if f.startswith(file_pattern)]
           
            if not matching_files:
                continue
               
            file_path = os.path.join(directory, matching_files[0])
           
            try:
                df = pd.read_excel(file_path)
                if df.empty:
                    continue
                   
                # İlk sütunu ülke olarak kabul et
                df.columns = ['ÜLKE'] + [f'COL_{i}' for i in range(1, len(df.columns))]
               
                # İlk sütundaki ülkeleri temizle
                df['ÜLKE'] = df['ÜLKE'].astype(str).str.strip()
                df = df[df['ÜLKE'].notna() & (df['ÜLKE'] != 'nan') & (df['ÜLKE'] != '')]
               
                # Orijinal sütun isimlerini geri al
                original_df = pd.read_excel(file_path)
                data_columns = list(original_df.columns[1:])
               
                # Her ülke için veri topla
                for _, row in df.iterrows():
                    country = row['ÜLKE']
                    if not country or country == 'nan':
                        continue
                       
                    all_countries.add(country)
                   
                    if country not in all_column_data:
                        all_column_data[country] = {}
                   
                    # Her veri sütunu için
                    for i, col_name in enumerate(data_columns, 1):
                        if f'COL_{i}' in row:
                            value = row[f'COL_{i}']
                            key = (trade_type, category, col_name)
                            all_column_data[country][key] = value
               
                # Sütun yapısını kaydet
                for col_name in data_columns:
                    column_structure.append((trade_type, category, display_name, col_name))
                   
            except Exception as e:
                print(f"❌ {matching_files[0]} dosyası işlenemedi: {e}")
                continue
        
        if not column_structure:
            print("❌ Eklenecek veri bulunamadı!")
            return
        
        # YENİ CANLI RENK PALETİ - Aynı renkler append mode için
        header_colors = [
            "FF6B35",  # Turuncu - Yıllık İthalat
            "F7931E",  # Parlak Turuncu - Çeyreklik İthalat
            "FFD23F",  # Altın Sarısı - İthalat Ticaret Göstergeleri
            "FFA500",  # Portakal - Aylık İthalat
            "9B59B6",  # Mor - Yıllık İhracat
            "8E44AD",  # Koyu Mor - Çeyreklik İhracat
            "AF7AC5",  # Açık Mor - İhracat Ticaret Göstergeleri
            "BB8FCE"   # Lavanta - Aylık İhracat
        ]
        
        # Yeni ana başlıkları ekle - 1. SATIR
        current_col = next_col_start
        main_header_ranges = []
        current_main_category = ""
        main_start_col = current_col
        color_index = 0
       
        for trade_type, category, display_name, column_name in column_structure:
            if display_name != current_main_category:
                # Önceki ana kategoriyi kaydet
                if current_main_category:
                    main_header_ranges.append((main_start_col, current_col - 1, current_main_category, header_colors[color_index % len(header_colors)]))
                    color_index += 1
               
                current_main_category = display_name
                main_start_col = current_col
           
            current_col += 1
       
        # Son ana kategoriyi kaydet
        if current_main_category:
            main_header_ranges.append((main_start_col, current_col - 1, current_main_category, header_colors[color_index % len(header_colors)]))
        
        # Ana başlıkları ekle
        for start_col, end_col, title, color in main_header_ranges:
            cell = ws.cell(row=1, column=start_col, value=title)
            cell.font = Font(bold=True, size=12, color="FFFFFF")
            cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
           
            if start_col != end_col:
                ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        
        # Alt başlıkları ekle - 2. SATIR
        current_col = next_col_start
        color_index = 0
        current_main_category = ""
       
        for trade_type, category, display_name, column_name in column_structure:
            if display_name != current_main_category:
                current_main_category = display_name
                color_index = (color_index + 1) if display_name != column_structure[0][2] else 0
           
            formatted_column_name = column_name.replace(" ", "\n") if len(column_name) > 15 else column_name
           
            cell = ws.cell(row=2, column=current_col, value=formatted_column_name)
            cell.font = Font(bold=True, size=9, color="FFFFFF")
            cell.fill = PatternFill(start_color=header_colors[color_index % len(header_colors)],
                                   end_color=header_colors[color_index % len(header_colors)], fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            current_col += 1
        
        # Veri satırlarını doldur - 3. satırdan başlayarak
        data_row_fill = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")  # Açık mint yeşili
        
        # Mevcut ülkeler için veri ekle
        for row_idx in range(3, ws.max_row + 1):
            country_cell = ws.cell(row=row_idx, column=1)
            if not country_cell.value:
                continue
                
            country = str(country_cell.value).strip()
            current_col = next_col_start
            
            for trade_type, category, display_name, column_name in column_structure:
                value = None
                if country in all_column_data:
                    key = (trade_type, category, column_name)
                    value = all_column_data[country].get(key)
               
                cell = ws.cell(row=row_idx, column=current_col, value=value)
                cell.fill = data_row_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(size=9, color="2C3E50")
                current_col += 1
        
        # Yeni ülkeler varsa ekle
        new_countries = all_countries - set(existing_countries)
        if new_countries:
            country_row_fill = PatternFill(start_color="1ABC9C", end_color="1ABC9C", fill_type="solid")  # Turkuaz-yeşil
            
            for country in sorted(new_countries):
                new_row = ws.max_row + 1
                
                # Ülke adını yaz
                country_cell = ws.cell(row=new_row, column=1, value=country)
                country_cell.font = Font(bold=True, size=10, color="FFFFFF")
                country_cell.fill = country_row_fill
                country_cell.alignment = Alignment(horizontal="center", vertical="center")
                
                # Veri sütunlarını doldur
                current_col = next_col_start
                for trade_type, category, display_name, column_name in column_structure:
                    value = None
                    if country in all_column_data:
                        key = (trade_type, category, column_name)
                        value = all_column_data[country].get(key)
                   
                    cell = ws.cell(row=new_row, column=current_col, value=value)
                    cell.fill = data_row_fill
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.font = Font(size=9, color="2C3E50")
                    current_col += 1
        
        # Sütun genişliklerini ayarla (sadece yeni sütunlar için)
        for col_idx in range(next_col_start, ws.max_column + 1):
            max_length = 0
            column_letter = get_column_letter(col_idx)
           
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15), min_col=col_idx, max_col=col_idx):
                for cell in row:
                    if cell.value:
                        text_lines = str(cell.value).split('\n')
                        max_line_length = max(len(line) for line in text_lines)
                        max_length = max(max_length, max_line_length)
           
            ws.column_dimensions[column_letter].width = max(10, min(max_length + 2, 20))
        
        # Kenarlıkları ekle (sadece yeni alanlar için)
        thin_border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )
       
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=next_col_start, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border
        
        wb.save(combined_path)
        wb.close()
        
        print(f"✅ Başarıyla eklendi: {len(column_structure)} yeni sütun")
        print(f"📊 Yeni ülke sayısı: {len(new_countries) if new_countries else 0}")
        
    except Exception as e:
        print(f"❌ Dosyaya ekleme hatası: {e}")
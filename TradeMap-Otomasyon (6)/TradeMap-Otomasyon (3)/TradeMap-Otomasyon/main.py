import os
import time
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC

# Import our custom modules
from web_automation import process_and_save_data, combine_excel_files, trade_tabs, buttons_to_download
from data_processing import normalize_turkish_chars

def setup_driver(download_directory):
    """Chrome WebDriver'ı ayarla ve yapılandır - Otomatik Chrome versiyonu algılaması ile"""
    options = webdriver.ChromeOptions()
    prefs = {
        "download.default_directory": download_directory,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }
    options.add_experimental_option("prefs", prefs)
   
    # Opsiyonel: Headless mode için (görünür tarayıcı istemiyorsanız)
    # options.add_argument("--headless")
   
    # ChromeDriver otomatik yönetimi için webdriver-manager kullan
    try:
        from webdriver_manager.chrome import ChromeDriverManager
        from webdriver_manager.core.os_manager import ChromeType
        
        # Önce normal Chrome dene
        try:
            driver_path = ChromeDriverManager().install()
            service = Service(driver_path)
            driver = webdriver.Chrome(service=service, options=options)
            print(f"✅ ChromeDriver başarıyla yüklendi: {driver_path}")
            return driver
        except Exception as e:
            print(f"⚠ Normal Chrome başarısız: {e}")
            # Chromium dene
            try:
                driver_path = ChromeDriverManager(chrome_type=ChromeType.CHROMIUM).install()
                service = Service(driver_path)
                driver = webdriver.Chrome(service=service, options=options)
                print(f"✅ Chromium ChromeDriver başarıyla yüklendi: {driver_path}")
                return driver
            except Exception as e2:
                print(f"⚠ Chromium da başarısız: {e2}")
                raise
                
    except ImportError:
        print("⚠ webdriver-manager bulunamadı, manuel kurulum denenecek...")
        # Fallback: Sistem PATH'inden ChromeDriver kullan
        try:
            driver = webdriver.Chrome(options=options)
            print("✅ Sistem ChromeDriver kullanılıyor")
            return driver
        except Exception as e:
            print(f"❌ ChromeDriver başlatılamadı: {e}")
            print("\nÇözüm önerileri:")
            print("1. Chrome tarayıcınızı güncelleyin")
            print("2. pip install --upgrade webdriver-manager çalıştırın")
            print("3. Manuel ChromeDriver indirin: https://chromedriver.chromium.org/")
            raise

def get_user_input():
    """Kullanıcıdan ürün kodu alır ve doğrular"""
    while True:
        product_code = input("Lütfen ürün kodunu girin (Örn: 440131): ").strip()
        if product_code:
            print(f"Girilen ürün kodu: {product_code}")
            return product_code
        else:
            print("Ürün kodu boş olamaz. Lütfen tekrar deneyin.")

def save_current_page_state(driver):
    """Mevcut sayfa durumunu kaydet"""
    try:
        current_url = driver.current_url
        # Sayfa başlığını al (ürün kodu ve ülke bilgisi için)
        page_title = driver.title
        return {'url': current_url, 'title': page_title}
    except Exception as e:
        print(f"Sayfa durumu kaydedilemedi: {e}")
        return None

def restore_page_state(driver, wait, page_state):
    """Sayfa durumunu geri yükle"""
    if not page_state:
        return False
    
    try:
        driver.get(page_state['url'])
        time.sleep(8)  # Sayfa yüklenmesi için ekstra bekle
        
        # Sayfa tamamen yüklendiğini kontrol et
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        
        print(f"Sayfa durumu geri yüklendi: {page_state['url'][:50]}...")
        return True
    except Exception as e:
        print(f"Sayfa durumu geri yüklenemedi: {e}")
        return False

def download_trade_data(driver, wait, download_directory, page_state, trade_prefix=""):
    """Belirtilen ticaret türü için tüm veriyi indir"""
    for trade_name, tab_id in trade_tabs.items():
        print(f"\n{trade_prefix}{trade_name} sekmesine geçiliyor...")
       
        # Her yeni ticaret sekmesine geçmeden önce sayfa durumunu geri yükle
        if not restore_page_state(driver, wait, page_state):
            print("Sayfa durumu geri yüklenemedi, işlem durduruluyor.")
            continue

        try:
            # Ticaret sekmesini tıklama
            trade_tab = wait.until(EC.element_to_be_clickable((By.ID, tab_id)))
            driver.execute_script("arguments[0].click();", trade_tab)
            print(f"'{trade_prefix}{trade_name}' seçildi.")
            time.sleep(6)

            # Tüm butonları işle
            remaining_buttons = list(buttons_to_download.keys())
           
            for name in remaining_buttons:
                try:
                    full_trade_name = f"{trade_prefix}{trade_name}" if trade_prefix else trade_name
                    process_and_save_data(full_trade_name, name, driver, wait, download_directory)
                except Exception as e:
                    print(f"{name} indirilemedi: {e}")
               
                # Her indirme işleminden sonra sayfa durumunu geri yükle (son button hariç)
                if name != remaining_buttons[-1]:
                    print(f"Sayfa durumu geri yükleniyor...")
                    if not restore_page_state(driver, wait, page_state):
                        print("Sayfa durumu geri yüklenemedi, devam ediliyor...")
                        # Ana URL'ye geri dön (fallback)
                        try:
                            driver.get(page_state['url'])
                            time.sleep(8)
                        except:
                            pass

        except Exception as e:
            print(f"Sekme seçilemedi: {trade_prefix}{trade_name}. Hata: {e}")
            continue

def automate_trademap():
    """Ana otomasyon fonksiyonu"""
    # İndirme dizinini oluştur
    download_directory = os.path.join(os.path.expanduser("~"), "Downloads", "TradeMap_Data")
    if not os.path.exists(download_directory):
        os.makedirs(download_directory)
        print(f"İndirme dizini oluşturuldu: {download_directory}")

    # WebDriver'ı ayarla
    driver = setup_driver(download_directory)
    wait = WebDriverWait(driver, 60)

    try:
        # Trade Map'i aç
        driver.get("https://www.trademap.org/Index.aspx")
        print("Trade Map açıldı. Lütfen tarayıcıda girişinizi ve aramanızı yapın.")
        print("İstikamet: 1) Ürün kodu gir 2) Arama yap 3) Bu terminale dön ENTER'a bas")

        while True:
            # Ürün kodunu kullanıcıdan al
            product_code = get_user_input()
            reporter_country = "World"
           
            input(f"\nHazır olduğunuzda ENTER'a basın ve indirme başlasın... "
                    f"(tarayıcıda {product_code} kodunu aramış olmalısın)")

            print("İndirme işlemi başlıyor...")
            print(f"İşlenecek ürün kodu: {product_code}")
           
            # Sayfa durumunu kaydet
            page_state = save_current_page_state(driver)
            if not page_state:
                print("Sayfa durumu kaydedilemedi, URL kullanılacak")
                page_state = {'url': driver.current_url, 'title': driver.title}

            # Ana (World) verilerini indir
            download_trade_data(driver, wait, download_directory, page_state)

            print(f"\nTüm indirmeler tamamlandı. Dosyalar işleniyor ve birleştiriliyor...")
            print(f"Ürün kodu {product_code} ile birleştirme başlıyor...")
           
            try:
                combine_excel_files(
                    directory=download_directory,
                    product_code=product_code,
                    reporter_country=reporter_country
                )
            except Exception as e:
                print(f"Birleştirme hatası: {e}")
                print("Yine de devam ediliyor...")

            # 1. Aşama bitince otomatik ana sayfaya dön
            print(f"\n1. Aşama tamamlandı, ana sayfaya dönülüyor...")
            if not restore_page_state(driver, wait, page_state):
                print("Ana sayfa yüklenemedi, mevcut URL'ye gidiliyor...")
                try:
                    driver.get(page_state['url'])
                    time.sleep(8)
                except:
                    pass

            # İkinci aşama - Ülkeye özel veri ekleme
            print("=" * 64)
            print("İkinci Aşama: Ülkeye Özel Veri Ekleme")
            secim_2 = input("Belirli bir ülke için de aynı verileri eklemek ister misiniz? (E/H): ").strip().upper()
           
            if secim_2 == "E":
                ulke_adi = get_country_name()
               
                print(f"{ulke_adi} ülkesi için veri toplama başlıyor...")
                print(f"ÖNEMLİ: Tarayıcıda SADECE ülkeyi '{ulke_adi}' olarak değiştirin.")
                print(f"Ürün kodu ({product_code}) sabit kalacak, sadece ülke seçimini yapın.")
                print(f"Hazır olduğunuzda ENTER'a basın...")
                input()
                
                # Ülke değişikliği sonrası yeni sayfa durumunu kaydet
                print(f"Ülke seçimi sonrası sayfa durumu kaydediliyor...")
                country_page_state = save_current_page_state(driver)
                if not country_page_state:
                    print("Ülke sayfası durumu kaydedilemedi, mevcut URL kullanılacak")
                    country_page_state = {'url': driver.current_url, 'title': driver.title}
               
                # Ülkeye özel veri toplama - aynı buton sırası
                print(f"\n{ulke_adi} için otomatik veri indirme başlıyor...")
                country_prefix = f"{normalize_turkish_chars(ulke_adi).replace(' ', '')}_"
                download_trade_data(driver, wait, download_directory, country_page_state, country_prefix)
               
                # Ülkeye özel verileri birleşik dosyaya ekle (arada boşluk olmadan)
                try:
                    print(f"{ulke_adi} verileri ana dosyaya ekleniyor...")
                    combine_excel_files(
                        directory=download_directory,
                        product_code=product_code,
                        reporter_country=ulke_adi,
                        append_mode=True  # Yeni parametre: ekleme modu
                    )
                    print(f"{ulke_adi} verileri başarıyla eklendi!")
                except Exception as e:
                    print(f"{ulke_adi} verileri eklenirken hata: {e}")
            else:
                print("2. Aşama atlandı, sadece Dünya verileri kullanılacak.")

            # Devam etme seçeneği
            print("=" * 64)
            if not ask_continue():
                print("Tarayıcı kapatılıyor ve program sonlandırılıyor.")
                break

    except Exception as e:
        print(f"Otomasyon sırasında genel hata: {e}")
        print("Lütfen tarayıcıda manuel olarak kontrol edin veya programı yeniden başlatın.")

    finally:
        try:
            driver.quit()
        except:
            pass
        print("Program sonlandırıldı.")

def get_country_name():
    """Kullanıcıdan ülke adını alır ve doğrular"""
    while True:
        ulke_adi = input("Lütfen ülke adını girin (Örn: Turkey, Germany): ").strip()
        if ulke_adi:
            print(f"Seçilen ülke: {ulke_adi}")
            return ulke_adi
        else:
            print("Ülke adı boş olamaz. Lütfen tekrar deneyin.")

def ask_continue():
    """Kullanıcıya devam etmek isteyip istemediğini sorar"""
    while True:
        secim = input("Başka bir ürün için devam etmek ister misiniz? (E/H): ").strip().upper()
        if secim == "H":
            return False
        elif secim == "E":
            print("\nYeni arama için tarayıcıya geri dönün, aramanızı yapın, bu konsola dönüp ENTER'a basın.")
            return True
        else:
            print("Geçersiz seçim. Lütfen 'E' (Evet) veya 'H' (Hayır) girin.")

def main():
    """Program giriş noktası"""
    print("=" * 64)
    print("Trade Map Otomatik Veri İndirme Aracı")
    print("=" * 64)
    print("Bu araç Trade Map'ten otomatik veri indirmeyi sağlar.")
    print("Başlamadan önce lütfen Trade Map hesabınıza giriş yapın.")
    print("=" * 64)
   
    try:
        automate_trademap()
    except KeyboardInterrupt:
        print("\nProgram kullanıcı tarafından durduruldu.")
    except Exception as e:
        print(f"\nBeklenmeyen hata: {e}")
        print("Lütfen programı yeniden başlatın veya hata raporunu geliştiriciye iletin.")

if __name__== "__main__":
    main()
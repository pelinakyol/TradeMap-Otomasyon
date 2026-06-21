@echo off
echo ====================================
echo Trade Map Web Uygulamasi Baslatiliyor
echo ====================================
echo.
echo Python kontrolu yapiliyor...
python --version >nul 2>&1
if errorlevel 1 (
    echo HATA: Python bulunamadi!
    echo Lutfen Python 3.7+ kurulu oldugundan emin olun.
    echo.
    pause
    exit /b 1
)
echo Python bulundu!
echo.
echo Gerekli kutuphaneler kontrol ediliyor...
pip install -r requirements.txt
echo.
echo Web sunucusu baslatiliyor...
echo Tarayici otomatik olarak acilacak.
echo Kapatmak icin bu pencerede Ctrl+C yapin.
echo.
python app.py
echo.
echo Uygulama kapatildi.
pause
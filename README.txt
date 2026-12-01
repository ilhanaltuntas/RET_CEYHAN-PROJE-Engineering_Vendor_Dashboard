RET ENGINEERING + VENDOR DASHBOARD
==================================

PAKET ICERIGI
--------------
- app.py
  Yalnizca iki dashboard arasindaki sol menu navigasyonunu yonetir.

- RET_Engineering_Dashboard.py
  RET Engineering dashboard kaynak kodu (gonderdiginiz kod degistirilmeden).

- Vendor_Dashboard.py
  Vendor dashboard kaynak kodu (gonderdiginiz kod degistirilmeden).

- Document Status Report_EPC1&EPC2 ENGINEERING LOG.xlsx
  Engineering dashboard Excel logu (DETAIL_REPORT sayfasi).

- Document Status Report_EPC1&EPC2 VENDOR LOG.xlsx
  Vendor dashboard Excel logu (Vendor Log Detail sayfasi).

- START_DASHBOARD.bat
  Iki dashboard'u tek calistirmayla acar.

- requirements.txt ve .streamlit/config.toml
  Projeye ozel kurulum ve Streamlit ayarlari.

CALISTIRMA
----------
1. ZIP dosyasini tamamen normal bir klasore cikartin.
2. START_DASHBOARD.bat dosyasina cift tiklayin.
3. Ilk calistirmada internet baglantisini acik tutun; projeye ozel .venv kurulur.
4. Tarayici acildiginda sol menuden sunlar arasinda gecis yapin:
   - RET Engineering Dashboard
   - Vendor Dashboard
5. Sol menuyu kapatirsaniz sol ustteki ok ile yeniden acabilirsiniz.

ONEMLI
------
- Siyah komut penceresini dashboard'u kullandiginiz surece kapatmayin.
- Excel loglarinin adlarini degistirmeyin ve Python dosyalariyla ayni klasorde tutun.
- Python 3.11, 3.12 veya 3.13 gerekir. Onerilen surum Python 3.12'dir.
- Bu proje kendi .venv klasorunu kullanir; bilgisayardaki diger Python projelerini degistirmez.
- 8501 portu kullanimdaysa o programi kapatip START_DASHBOARD.bat dosyasini yeniden acin.

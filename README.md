# Tablo Otopsi

`tablo-otopsi`, küçük ve orta ölçekli işletmelerin kritik iş mantığını barındıran `.xlsx` ve
`.csv` tablolarını inceleyen sıfır bağımlılıklı bir Python 3.12 CLI aracıdır.

## Özellikler

- **Sıfır Çalışma Zamanı Bağımlılığı:** Yalnızca Python 3.12 standart kütüphanesi (`zipfile`,
  `xml.etree.ElementTree`, `csv`, `argparse`, `ast`, `dataclasses`, `json`, `pathlib`) kullanır.
- **Derin Tablo Analizi:** Gizli sütun/satır/sayfaları, dış bağlantıları, tanımlı adları,
  koşullu formül zincirlerini ve elle yazılmış istisnaları (manual override) tespit eder.
- **Risk Sıralaması:** Hücre düzeyinde bağımlılık grafiği ve etki yarıçapı (blast radius) ile
  0–100 puanlı "Bu Hücreye Dokunma" listesi üretir.
- **Gölge Çalıştırma ve Çıktılar:** Tablo mantığını bağımsız Python koduna dönüştürür, geçmiş
  veri üzerinde paralel çalıştırarak satır/sütun bazında fark raporu, Türkçe davranış
  spesifikasyonu ve uç durumlu `pytest` paketi üretir.

## Proje Yapısı

```text
src/tablo_otopsi/
  __init__.py
  models.py          # Çekirdek veri modelleri
tests/
  __init__.py
  fixtures_xlsx.py   # Saf Python ZIP+XML tabanlı .xlsx test üreticisi
  test_models.py     # Model ve fixture birim testleri
```

## Geliştirme

```bash
pip install -e ".[dev]"
pytest -q
ruff check .
```

## Planlanan CLI Komutları

- `tablo-otopsi inspect <dosya>` — Tablo yapısını, riskli hücreleri ve bulguları raporlar.
- `tablo-otopsi replay <dosya>` — Üretilen Python mantığını geçmiş veriyle gölge çalıştırır.
- `tablo-otopsi export <dosya>` — Davranış spesifikasyonu, JSON raporları, kod ve test üretir.

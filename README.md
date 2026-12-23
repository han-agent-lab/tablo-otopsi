# Tablo Otopsi (`tablo-otopsi`)

**Tablo Otopsi**, küçük ve orta ölçekli işletmelerin kritik iş mantığını barındıran `.xlsx` ve `.csv` tablolarını inceleyip gizli sütunları, dış bağlantıları, koşullu formül zincirlerini ve elle yazılmış istisnaları ortaya çıkaran sıfır bağımlılıklı bir Python 3.12 CLI aracıdır.

Tablo mantığını bağımsız Python koduna dönüştürür, geçmiş veri üzerinde paralel (shadow) çalıştırarak satır bazında kök nedenli fark raporu çıkarır ve beraberinde Türkçe davranış spesifikasyonu, **"Bu Hücreye Dokunma"** risk listesi ve uç durumları kapsayan otomatik `pytest` paketi üretir.

## Özellikler

- **Sıfır Çalışma Zamanı Bağımlılığı:** Yalnızca Python 3.12 standart kütüphanesini (`zipfile`, `xml.etree.ElementTree`, `csv`, `argparse`, `ast`, `dataclasses`, `json`, `pathlib`) kullanır.
- **OOXML (`.xlsx`) ve `.csv` Ayrıştırıcı:** Paylaşımlı metinler, paylaşımlı/tekil formüller, önbellek değerleri, gizli sayfa/satır/sütunlar, tanımlı adlar ve dış bağlantıları okur.
- **Formül AST ve Örüntü Normalleştirici:** Excel formüllerini sözcükleyip AST'ye dönüştürür, satırlar arası kıyaslama için göreli örüntü normalleştirme yapar ve `IF` / `IFS` / `IFERROR` koşullu dallarını/eşiklerini çıkarır.
- **Bağımlılık Grafiği ve Risk Motoru:** Hücre düzeyinde yönlü bağımlılık grafiği, Tarjan SCC tabanlı döngü tespiti, etki yarıçapı (blast radius) hesabı ve 0–100 risk puanlı `Bu Hücreye Dokunma` sıralaması üretir.
- **Deterministik Değerlendirici:** Excel hata yayılımı (`#DIV/0!`, `#VALUE!`, `#REF!`, `#N/A` vb.) dahil temel mantıksal, matematiksel ve arama fonksiyonlarını topolojik sırada değerlendirir.
- **Kod Üretimi ve Gölge Çalıştırma (Shadow Replay):** Baskın sütun formül örüntülerinden bağımsız `generated_logic.py` üretir ve eski tablo veya geçmiş `.csv` kayıtlarıyla karşılaştırıp kök neden (`MANUAL_OVERRIDE`, `FORMULA_DEVIATION`, `CACHED_VALUE_STALE`, `EXTERNAL_LINK_MISSING`, `FLOATING_POINT_DRIFT`) raporlar.
- **Otomatik Spesifikasyon ve Test Üretimi:** Türkçe `behavior_spec.md`, makine okunabilir JSON raporları ve AST eşik değerlerinden (eşik-1, eşik, eşik+1) sentezlenen uç durumlu `test_generated_logic.py` oluşturur.

## Kurulum

Python 3.12 veya üzeri gereklidir.

```bash
python3.12 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
```

## CLI Kullanımı

Araç `tablo-otopsi` komutu veya `python -m tablo_otopsi` olarak çalıştırılabilir.

### 1. İnceleme (`inspect`)

Tablo yapısını, gizli öğeleri, dış bağlantıları ve yüksek riskli hücreleri özetler:

```bash
tablo-otopsi inspect satis_prim.xlsx
tablo-otopsi inspect satis_prim.xlsx --json
```

### 2. Gölge Çalıştırma (`replay`)

Baskın formül mantığını Python koduna dönüştürür ve çalışma kitabı ile isteğe bağlı geçmiş `.csv` kayıtları üzerinde paralel çalıştırır:

```bash
tablo-otopsi replay satis_prim.xlsx --sheet SatisPrim --history gecmis.csv
tablo-otopsi replay satis_prim.xlsx --sheet SatisPrim --tolerance 1e-6 --strict --json
```

### 3. Dışa Aktarma (`export`)

Tüm raporları, Türkçe davranış spesifikasyonunu, bağımsız Python mantık modülünü ve otomatik `pytest` paketini hedef dizine yazar:

```bash
tablo-otopsi export satis_prim.xlsx --out ./otopsi_raporu --sheet SatisPrim --history gecmis.csv
tablo-otopsi export satis_prim.xlsx --out ./otopsi_raporu --strict
```

### Çıkış Kodları

| Kod | Anlamı |
| :---: | :--- |
| `0` | Başarılı tamamlandı (`--strict` kipinde fark yok). |
| `2` | Hatalı argüman, geçersiz tolerans, eksik sayfa veya okunamayan dosya. |
| `3` | `--strict` kipinde gölge çalıştırma farkı tespit edildi. |

## Üretilen Çıktılar

`export` alt komutu hedef dizinde aşağıdaki dosyaları oluşturur:

| Dosya | Açıklama |
| :--- | :--- |
| `audit_report.json` | Tüm denetim bulguları, döngüler, bağımlılık istatistikleri ve özet metrikler. |
| `do_not_touch.json` | Risk puanına (0–100) ve etki yarıçapına göre sıralanmış **Bu Hücreye Dokunma** listesi. |
| `shadow_diff.json` | Satır/hücre bazında beklenen vs. üretilen değerler ve kök neden dağılımı. |
| `behavior_spec.md` | Sayfa şeması, girdi/çıktı sütunları, koşullu kurallar, gizli/dış bağlantılar ve risk özeti içeren Türkçe spesifikasyon. |
| `generated_logic.py` | Tablo bağımlılığı olmadan çalıştırılabilen bağımsız Python mantık modülü (`calculate_row`). |
| `test_generated_logic.py` | Geçmiş satır, eşik sınır (`eşik-1`, `eşik`, `eşik+1`), sıfır/negatif/boş girdi ve belgelenmiş istisna testlerini içeren `pytest` paketi. |

## Mimari Özeti

```text
src/tablo_otopsi/
├── __init__.py        # Paket sürümü ve genel model dışa aktarımları
├── __main__.py        # python -m tablo_otopsi giriş noktası
├── models.py          # Çekirdek veri modelleri (Workbook, Sheet, Cell, AuditReport, ShadowReport)
├── loader.py          # Saf Python OOXML (.xlsx) ve CSV okuyucu katmanı
├── formula_parser.py  # Excel formül lexer, AST ayrıştırıcı, normalleştirici ve eşik çıkarıcı
├── auditor.py         # Bağımlılık grafiği (DAG), döngü tespiti ve 'Bu Hücreye Dokunma' risk motoru
├── evaluator.py       # Topolojik ve hata yayılımlı deterministik AST değerlendirici
├── transpiler.py      # Baskın formül örüntülerinden bağımsız Python kod üreticisi
├── shadow.py          # Paralel (shadow) çalıştırma ve kök neden sınıflandırıcı
├── generator.py       # behavior_spec.md, JSON raporlar ve uç durum pytest üreticisi
└── cli.py             # argparse tabanlı inspect, replay ve export komutları
```

## Test ve Statik Analiz

```bash
pytest -q
ruff check .
```

## Geliştirme İlerlemesi

| ID | Görev | Durum |
| :--- | :--- | :--- |
| T1 | Proje iskeleti, çekirdek modeller ve `.xlsx` test üreticisi | Tamamlandı |
| T2 | Saf Python OOXML (`.xlsx`) ve CSV okuyucu katmanı | Tamamlandı |
| T3 | Excel formül AST ayrıştırıcı ve örüntü normalleştirici | Tamamlandı |
| T4 | Bağımlılık grafiği, yapısal denetçi ve 'Dokunma' risk motoru | Tamamlandı |
| T5 | Deterministik Excel AST formül değerlendiricisi | Tamamlandı |
| T6 | Bağımsız Python mantık üreticisi ve paralel gölge çalıştırıcı | Tamamlandı |
| T7 | Davranış spesifikasyonu, risk raporu ve uç durum `pytest` üreticisi | Tamamlandı |
| T8 | CLI arayüzü, uçtan uca KOBİ entegrasyon testleri ve dokümantasyon | Tamamlandı |

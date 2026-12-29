# Graph Report - sefer_aktarim_bosaltma_kontrol_destekli  (2026-12-29)

## Corpus Check
- 16 files · ~25,172 words
- Verdict: corpus is large enough that graph structure adds value.
- Unclassified: 3 file(s) not represented in the graph (top: (none) 3)

## Summary
- 228 nodes · 416 edges · 15 communities (9 shown, 6 thin omitted)
- Extraction: 99% EXTRACTED · 1% INFERRED · 0% AMBIGUOUS · INFERRED: 4 edges (avg confidence: 0.9)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `1512cb77`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- core_logic.py
- export_islem.py
- docx_doldur.py
- gonderim_excel.py
- gonderim_doldur.py
- test_islem.py
- Yuk
- services
- Sefer Aktarım — Boşaltma Kontrol Destekli (Web Sürümü)
- bos_gonderim_sablon_3f74073e.md
- bos_sablon_4a18649b.md
- app.py
- AtikGonderim

## God Nodes (most connected - your core abstractions)
1. `process_pdfs()` - 19 edges
2. `AtikGonderim` - 19 edges
3. `kontrol_dokumani_olustur()` - 14 edges
4. `_export_dosyasi_oku()` - 13 edges
5. `Yuk` - 12 edges
6. `tarih_coz()` - 12 edges
7. `process_export()` - 12 edges
8. `extract_pdf_data()` - 11 edges
9. `gonderim_dokumani_olustur()` - 11 edges
10. `docx_to_pdf_batch()` - 9 edges

## Surprising Connections (you probably didn't know these)
- `test_kontrol_formu_onayi()` --indirect_call--> `kontrol_dokumani_olustur()`  [INFERRED]
  tests/test_islem.py → docx_doldur.py
- `yuk()` --calls--> `Yuk`  [EXTRACTED]
  tests/test_islem.py → core_logic.py
- `pdf_yukler()` --calls--> `extract_pdf_data()`  [EXTRACTED]
  tests/test_islem.py → core_logic.py
- `test_basarisiz_donusumde_eski_pdf_verilmez()` --calls--> `docx_to_pdf_batch()`  [EXTRACTED]
  tests/test_islem.py → core_logic.py
- `test_eski_gecici_klasorler()` --calls--> `eski_klasorleri_temizle()`  [EXTRACTED]
  tests/test_islem.py → core_logic.py

## Import Cycles
- None detected.

## Communities (15 total, 6 thin omitted)

### Community 0 - "core_logic.py"
Cohesion: 0.09
Nodes (20): akaryakit_muafiyet_metinleri(), _apply_style(), docx_to_pdf(), docx_to_pdf_batch(), eski_klasorleri_temizle(), extract_pdf_data(), gecerlilik_uyarilari(), _miktar_coz() (+12 more)

### Community 1 - "export_islem.py"
Cohesion: 0.10
Nodes (14): _1136_puan_hesapla(), _atik_adr_bul(), _export_dosyasi_oku(), export_oku(), gelen_oku(), _muafiyet_metni(), _normalize_atik_kodu(), _parse_miktar() (+6 more)

### Community 2 - "docx_doldur.py"
Cohesion: 0.13
Nodes (7): _append_isim_to_cell(), _append_to_cell(), kontrol_dokumani_olustur(), _logo_degistir(), _replace_tarih_placeholder(), _set_cell_text_keep_format(), _ust_secimler()

### Community 3 - "gonderim_excel.py"
Cohesion: 0.12
Nodes (6): _excel_logo_ekle(), process_export(), _read_existing(), _rewrite(), _template_style(), _zebra_fill()

### Community 4 - "gonderim_doldur.py"
Cohesion: 0.14
Nodes (6): _dup_element(), _fill_checkbox(), gonderim_dokumani_olustur(), _logo_degistir(), _write_cell(), test_kontrol_formu_onayi()

### Community 5 - "test_islem.py"
Cohesion: 0.10
Nodes (18): yuk_gruplari_gelen_excelden(), export(), giden(), pdf_yukler(), test_ayni_gun_plaka_farkli_tasiyici_dosya_adi(), test_bilinmeyen_kod_puani_asmissa_hayir(), test_bos_tarih_cokmez(), test_gelen_kismen_mevcut_grup() (+10 more)

### Community 6 - "Yuk"
Cohesion: 0.19
Nodes (4): Yuk, test_bosaltma_guncelleme_mevcut_satiri_korur(), yuk(), test_gecerlilik_uyarisi_sonuca_yansir()

### Community 7 - "services"
Cohesion: 0.18
Nodes (10): key, value, services, dockerfilePath, envVars, healthCheckPath, name, plan (+2 more)

### Community 8 - "Sefer Aktarım — Boşaltma Kontrol Destekli (Web Sürümü)"
Cohesion: 0.40
Nodes (4): Sefer Aktarım — Boşaltma Kontrol Destekli (Web Sürümü), Testler, Çalıştırma, Şifre koruması

## Knowledge Gaps
- **6 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `AtikGonderim` connect `AtikGonderim` to `export_islem.py`, `gonderim_excel.py`?**
  _High betweenness centrality (0.108) - this node is a cross-community bridge._
- **Are the 2 inferred relationships involving `AtikGonderim` (e.g. with `process_export()` and `_rewrite()`) actually correct?**
  _`AtikGonderim` has 2 INFERRED edges - model-reasoned connections that need verification._
- **Should `core_logic.py` be split into smaller, more focused modules?**
  _Cohesion score 0.08658536585365853 - nodes in this community are weakly interconnected._
- **Why does `Yuk` connect `Yuk` to `core_logic.py`, `test_islem.py`?**
  _High betweenness centrality (0.067) - this node is a cross-community bridge._
- **Should `export_islem.py` be split into smaller, more focused modules?**
  _Cohesion score 0.09885057471264368 - nodes in this community are weakly interconnected._
- **Why does `kontrol_dokumani_olustur()` connect `docx_doldur.py` to `core_logic.py`, `gonderim_doldur.py`, `test_islem.py`, `app.py`?**
  _High betweenness centrality (0.063) - this node is a cross-community bridge._
- **Should `docx_doldur.py` be split into smaller, more focused modules?**
  _Cohesion score 0.12987012987012986 - nodes in this community are weakly interconnected._
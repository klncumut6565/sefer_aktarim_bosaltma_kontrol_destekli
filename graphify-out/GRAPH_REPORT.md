# Graph Report - sefer_aktarim_bosaltma_kontrol_destekli  (2026-12-29)

## Corpus Check
- 15 files · ~20,530 words
- Verdict: corpus is large enough that graph structure adds value.
- Unclassified: 3 file(s) not represented in the graph (top: (none) 3)

## Summary
- 204 nodes · 365 edges · 15 communities (10 shown, 5 thin omitted)
- Extraction: 99% EXTRACTED · 1% INFERRED · 0% AMBIGUOUS · INFERRED: 4 edges (avg confidence: 0.9)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `6c2fa9a1`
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
1. `AtikGonderim` - 17 edges
2. `process_pdfs()` - 16 edges
3. `kontrol_dokumani_olustur()` - 14 edges
4. `tarih_coz()` - 12 edges
5. `_export_dosyasi_oku()` - 12 edges
6. `Yuk` - 11 edges
7. `extract_pdf_data()` - 11 edges
8. `gonderim_dokumani_olustur()` - 11 edges
9. `process_export()` - 11 edges
10. `services` - 8 edges

## Surprising Connections (you probably didn't know these)
- `test_kontrol_formu_onayi()` --indirect_call--> `kontrol_dokumani_olustur()`  [INFERRED]
  tests/test_islem.py → docx_doldur.py
- `test_kontrol_formu_onayi()` --indirect_call--> `gonderim_dokumani_olustur()`  [INFERRED]
  tests/test_islem.py → gonderim_doldur.py
- `test_gelen_uretici_satir_bazinda()` --calls--> `yuk_gruplari_gelen_excelden()`  [EXTRACTED]
  tests/test_islem.py → core_logic.py
- `yuk()` --calls--> `Yuk`  [EXTRACTED]
  tests/test_islem.py → core_logic.py
- `pdf_yukler()` --calls--> `extract_pdf_data()`  [EXTRACTED]
  tests/test_islem.py → core_logic.py

## Import Cycles
- None detected.

## Communities (15 total, 5 thin omitted)

### Community 0 - "core_logic.py"
Cohesion: 0.12
Nodes (14): akaryakit_muafiyet_metinleri(), _apply_style(), docx_to_pdf(), docx_to_pdf_batch(), extract_pdf_data(), _miktar_coz(), process_pdfs(), _re() (+6 more)

### Community 1 - "export_islem.py"
Cohesion: 0.13
Nodes (10): _atik_adr_bul(), _export_dosyasi_oku(), export_oku(), gelen_oku(), _normalize_atik_kodu(), _parse_miktar(), tarih_coz(), test_atik_kodu_bicimleri() (+2 more)

### Community 2 - "docx_doldur.py"
Cohesion: 0.13
Nodes (7): _append_isim_to_cell(), _append_to_cell(), kontrol_dokumani_olustur(), _logo_degistir(), _replace_tarih_placeholder(), _set_cell_text_keep_format(), _ust_secimler()

### Community 3 - "gonderim_excel.py"
Cohesion: 0.12
Nodes (6): _excel_logo_ekle(), process_export(), _read_existing(), _rewrite(), _template_style(), _zebra_fill()

### Community 4 - "gonderim_doldur.py"
Cohesion: 0.14
Nodes (5): _dup_element(), _fill_checkbox(), gonderim_dokumani_olustur(), _logo_degistir(), _write_cell()

### Community 5 - "test_islem.py"
Cohesion: 0.12
Nodes (15): _temizle_firma(), export(), giden(), pdf_yukler(), test_bilinmeyen_kod_puani_asmissa_hayir(), test_bos_tarih_cokmez(), test_firma(), test_gelen_uretici_satir_bazinda() (+7 more)

### Community 6 - "Yuk"
Cohesion: 0.18
Nodes (4): Yuk, yuk_gruplari_gelen_excelden(), test_bosaltma_guncelleme_mevcut_satiri_korur(), yuk()

### Community 7 - "services"
Cohesion: 0.18
Nodes (10): key, value, services, dockerfilePath, envVars, healthCheckPath, name, plan (+2 more)

### Community 8 - "Sefer Aktarım — Boşaltma Kontrol Destekli (Web Sürümü)"
Cohesion: 0.40
Nodes (4): Sefer Aktarım — Boşaltma Kontrol Destekli (Web Sürümü), Testler, Çalıştırma, Şifre koruması

### Community 14 - "AtikGonderim"
Cohesion: 0.12
Nodes (3): _1136_puan_hesapla(), AtikGonderim, _muafiyet_metni()

## Knowledge Gaps
- **5 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `AtikGonderim` connect `AtikGonderim` to `export_islem.py`, `gonderim_excel.py`?**
  _High betweenness centrality (0.106) - this node is a cross-community bridge._
- **Are the 2 inferred relationships involving `AtikGonderim` (e.g. with `process_export()` and `_rewrite()`) actually correct?**
  _`AtikGonderim` has 2 INFERRED edges - model-reasoned connections that need verification._
- **Should `core_logic.py` be split into smaller, more focused modules?**
  _Cohesion score 0.11954022988505747 - nodes in this community are weakly interconnected._
- **Why does `Yuk` connect `Yuk` to `core_logic.py`?**
  _High betweenness centrality (0.073) - this node is a cross-community bridge._
- **Should `export_islem.py` be split into smaller, more focused modules?**
  _Cohesion score 0.13438735177865613 - nodes in this community are weakly interconnected._
- **Why does `kontrol_dokumani_olustur()` connect `docx_doldur.py` to `core_logic.py`, `gonderim_doldur.py`, `test_islem.py`, `app.py`?**
  _High betweenness centrality (0.070) - this node is a cross-community bridge._
- **Should `docx_doldur.py` be split into smaller, more focused modules?**
  _Cohesion score 0.13333333333333333 - nodes in this community are weakly interconnected._
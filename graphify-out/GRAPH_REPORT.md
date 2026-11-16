# Graph Report - sefer_aktarim_bosaltma_kontrol_destekli  (2026-11-16)

## Corpus Check
- 13 files · ~19,402 words
- Verdict: corpus is large enough that graph structure adds value.
- Unclassified: 4 file(s) not represented in the graph (top: (none) 4)

## Summary
- 162 nodes · 264 edges · 13 communities (8 shown, 5 thin omitted)
- Extraction: 100% EXTRACTED · 0% INFERRED · 0% AMBIGUOUS · INFERRED: 1 edges (avg confidence: 0.95)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `d4d6db60`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- core_logic.py
- app.py
- docx_doldur.py
- gonderim_excel.py
- gonderim_doldur.py
- AtikGonderim
- Yuk
- services
- Sefer Aktarım — Boşaltma Kontrol Destekli (Web Sürümü)
- bos_gonderim_sablon_3f74073e.md
- bos_sablon_4a18649b.md

## God Nodes (most connected - your core abstractions)
1. `process_pdfs()` - 15 edges
2. `AtikGonderim` - 15 edges
3. `kontrol_dokumani_olustur()` - 12 edges
4. `process_export()` - 11 edges
5. `Yuk` - 10 edges
6. `export_oku()` - 10 edges
7. `gelen_oku()` - 10 edges
8. `gonderim_dokumani_olustur()` - 9 edges
9. `extract_pdf_data()` - 8 edges
10. `services` - 8 edges

## Surprising Connections (you probably didn't know these)
- `_rewrite()` --uses--> `AtikGonderim`  [INFERRED]
  gonderim_excel.py → export_islem.py
- `process_pdfs()` --calls--> `kontrol_dokumani_olustur()`  [EXTRACTED]
  core_logic.py → docx_doldur.py
- `process_export()` --calls--> `AtikGonderim`  [EXTRACTED]
  gonderim_excel.py → export_islem.py

## Import Cycles
- None detected.

## Communities (13 total, 5 thin omitted)

### Community 0 - "core_logic.py"
Cohesion: 0.12
Nodes (11): _apply_style(), docx_to_pdf(), docx_to_pdf_batch(), _excel_logo_ekle(), extract_pdf_data(), process_pdfs(), _re(), _resource_path() (+3 more)

### Community 1 - "app.py"
Cohesion: 0.16
Nodes (6): _atik_adr_bul(), export_oku(), gelen_oku(), _normalize_atik_kodu(), _parse_miktar(), _temizle_firma()

### Community 2 - "docx_doldur.py"
Cohesion: 0.13
Nodes (7): _append_isim_to_cell(), _append_to_cell(), kontrol_dokumani_olustur(), _logo_degistir(), _replace_tarih_placeholder(), _set_cell_text_keep_format(), _ust_secimler()

### Community 3 - "gonderim_excel.py"
Cohesion: 0.13
Nodes (6): _excel_serial_to_datetime(), process_export(), _read_existing(), _rewrite(), _template_style(), _zebra_fill()

### Community 4 - "gonderim_doldur.py"
Cohesion: 0.14
Nodes (5): _dup_element(), _fill_checkbox(), gonderim_dokumani_olustur(), _logo_degistir(), _write_cell()

### Community 5 - "AtikGonderim"
Cohesion: 0.12
Nodes (3): _1136_puan_hesapla(), AtikGonderim, _muafiyet_metni()

### Community 6 - "Yuk"
Cohesion: 0.18
Nodes (3): _read_existing(), Yuk, yuk_gruplari_gelen_excelden()

### Community 7 - "services"
Cohesion: 0.18
Nodes (10): key, value, services, dockerfilePath, envVars, healthCheckPath, name, plan (+2 more)

## Knowledge Gaps
- **5 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `AtikGonderim` connect `AtikGonderim` to `app.py`, `gonderim_excel.py`?**
  _High betweenness centrality (0.130) - this node is a cross-community bridge._
- **Should `core_logic.py` be split into smaller, more focused modules?**
  _Cohesion score 0.1168091168091168 - nodes in this community are weakly interconnected._
- **Why does `Yuk` connect `Yuk` to `core_logic.py`?**
  _High betweenness centrality (0.095) - this node is a cross-community bridge._
- **Should `docx_doldur.py` be split into smaller, more focused modules?**
  _Cohesion score 0.12554112554112554 - nodes in this community are weakly interconnected._
- **Why does `kontrol_dokumani_olustur()` connect `docx_doldur.py` to `core_logic.py`, `app.py`, `gonderim_doldur.py`?**
  _High betweenness centrality (0.078) - this node is a cross-community bridge._
- **Should `gonderim_excel.py` be split into smaller, more focused modules?**
  _Cohesion score 0.12857142857142856 - nodes in this community are weakly interconnected._
- **Should `gonderim_doldur.py` be split into smaller, more focused modules?**
  _Cohesion score 0.1437908496732026 - nodes in this community are weakly interconnected._
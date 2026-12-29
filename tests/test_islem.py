"""Muafiyet, tarih/miktar okuma ve liste güncelleme regresyon testleri."""
import io
import json
import os
import re
from datetime import datetime
from pathlib import Path

import docx
import openpyxl
import pdfplumber
import pytest
from PIL import Image

import core_logic as c
import docx_doldur
import export_islem as e
import gonderim_doldur
import gonderim_excel as gx
from docx_doldur import kontrol_dokumani_olustur
from gonderim_doldur import gonderim_dokumani_olustur

KOK = Path(__file__).resolve().parent.parent
T = datetime(2026, 9, 5, 10)


def export(yol, satirlar, firma="Alıcı", zaman="Boşaltma Zamanı"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Taşıma Numarası", "Atık", "Miktar (kg)", "Taşıyıcı", "Plaka", firma, zaman])
    for s in satirlar:
        ws.append(s)
    wb.save(yol)
    return yol


def giden(tmp_path, *satirlar):
    """satır: (no, kod, miktar, plaka, tarih)"""
    return e.export_oku(export(tmp_path / "x.xlsx", [
        [no, kod, mik, "1234 - T", plaka, "1234 - A", tarih] for no, kod, mik, plaka, tarih in satirlar]))


@pytest.mark.parametrize("ham,beklenen", [
    ("6.620", 6620), ("1.040,5", 1040.5), ("1.250,00", 1250), ("12.500.000", 12500000),
    ("6.62", 6.62), ("1040.0", 1040), ("12,5", 12.5), ("1250.50", 1250.5), ("1,250.50", 1250.5)])
def test_miktar(ham, beklenen):
    assert e._parse_miktar(ham) == beklenen


@pytest.mark.parametrize("ham", ["05.09.2026", "05.09.2026 14:30", "05/09/2026", "2026-09-05 00:00:00",
                                 "46270", "46270.6", datetime(2026, 9, 5)])
def test_tarih_gun_ay_karismaz(ham):
    assert e.tarih_coz(ham).strftime("%d.%m.%Y") == "05.09.2026"


@pytest.mark.parametrize("ham", [None, "nan", "", "yok", "99.99.2026"])
def test_tarih_okunamazsa_none(ham):
    assert e.tarih_coz(ham) is None


def test_bos_tarih_cokmez(tmp_path):
    g, u = giden(tmp_path, ("E1", "08 01 11*", 100, "34A", None))
    assert g[0].tarih_str == "" and any("Tarih" in x for x in u)


@pytest.mark.parametrize("kod", ["080111", "080111*", "08.01.11*", "08 01 11*", "80111", "08 01 11 *"])
def test_atik_kodu_bicimleri(kod):
    assert e._atik_adr_bul(kod)["un_no"] == "3077"


@pytest.mark.parametrize("ham,beklenen", [
    ("ATA-34-243 - EKO A.Ş.", "EKO A.Ş."), ("111838 - EKO A.Ş. (ÇKN: 22)", "EKO A.Ş."),
    ("E-KİM KİMYA A.Ş.", "E-KİM KİMYA A.Ş."), ("BIO-TEK LTD", "BIO-TEK LTD"),
    ("EKO - ÇEVRE A.Ş.", "EKO - ÇEVRE A.Ş.")])
def test_firma(ham, beklenen):
    assert e._temizle_firma(ham) == beklenen


@pytest.mark.parametrize("kod,miktar,beklenen", [
    ("13 01 01*", 1, "HAYIR"),              # kategori 0
    ("99 99 99*", 900, e.KONTROL_ET),       # bilinmeyen kod
    ("08 01 19*", 200, "EVET"), ("08 01 19*", 333, "EVET"), ("08 01 19*", 334, "HAYIR"),
    ("16 01 11*", 5, e.KONTROL_ET),         # Tablo A'da kategori yok
    ("10 01 04*", 1000, "EVET"), ("10 01 04*", 1001, "HAYIR"),
    ("10 01 04*", None, e.KONTROL_ET), ("10 01 04*", "abc", e.KONTROL_ET),
    ("15 01 10*", 9000, "EVET")])           # kategori 4
def test_muafiyet(tmp_path, kod, miktar, beklenen):
    assert giden(tmp_path, ("E1", kod, miktar, "34A", T))[0][0].muafiyet == beklenen


def test_bilinmeyen_kod_puani_asmissa_hayir(tmp_path):
    g, _ = giden(tmp_path, ("E1", "10 01 04*", 1500, "34A", T), ("E2", "99 99 99*", 5, "34A", T))
    assert g[0].muafiyet == "HAYIR"


def test_adr_tablosu_bicimi():
    assert len(e.ATIK_ADR) == 408
    for kod, v in e.ATIK_ADR.items():
        assert re.fullmatch(r"\d{4}", v["un_no"]), kod
        assert "SINIFLANDI" not in v["sevkiyat_adi"], kod


def test_adr_tablosu_yonetim_sistemiyle_ayni():
    veri = json.loads((KOK / "tests" / "tablo_a.json").read_text(encoding="utf-8"))
    assert set(veri["katalog"]) == set(e.ATIK_ADR)
    for kod, (un, pg) in veri["katalog"].items():
        v = e.ATIK_ADR[kod]
        kategori = "" if v["tasimaKategorisi"] is None else str(v["tasimaKategorisi"])
        assert v["un_no"] == un, kod
        assert [v["sinif"], v["pg"], kategori] in veri["tablo_a"][un], kod
        assert pg in (None, v["pg"]), kod


def pdf_yukler(monkeypatch, tmp_path, *detaylar):
    metin = "SEFER NO 1\nPLAKA 34A BELGE\n" + "\n".join("Yük Detayı " + d for d in detaylar)

    class Sahte:
        pages = property(lambda self: [self])
        extract_text = lambda self: metin
        __enter__ = lambda self: self
        __exit__ = lambda self, *a: None
    monkeypatch.setattr(pdfplumber, "open", lambda p: Sahte())
    (tmp_path / "z.pdf").write_bytes(b"")
    return c.extract_pdf_data(tmp_path / "z.pdf")[0]


@pytest.mark.parametrize("detay,miktar,birim,kapsam", [
    ("MOTORIN (UN No: 1202) - 5 TON", 5000, "KG", "HAYIR"),
    ("MOTORIN (UN No: 1202) - 1.5 TON", 1500, "KG", "HAYIR"),
    ("MOTORIN (UN No: 1202) - 1.500 TON", 1500, "KG", "HAYIR"),
    ("MOTORIN (UN No: 1202) - 0,8 TON", 800, "KG", "EVET"),
    ("MOTORIN (UN No: 1202) - 950.50 LT", 950.5, "Lt", "EVET"),
    ("MOTORIN (UN No: 1202) - 1.400 LT", 1400, "Lt", "HAYIR"),
    ("BENZIN (UN No: 1203) - 333 LT", 333, "Lt", "EVET"),
    ("BENZIN (UN No: 1203) - 334 LT", 334, "Lt", "HAYIR")])
def test_pdf_miktar_muafiyet(monkeypatch, tmp_path, detay, miktar, birim, kapsam):
    y, = pdf_yukler(monkeypatch, tmp_path, detay)
    assert (y.miktar, y.birim, y.muafiyet.split("\n")[0]) == (miktar, birim, kapsam)


def test_pdf_puanlar_sefer_bazinda_toplanir(monkeypatch, tmp_path):
    y = pdf_yukler(monkeypatch, tmp_path, "MOTORIN (UN No: 1202) - 900 LT", "BENZIN (UN No: 1203) - 300 LT")
    assert [x.muafiyet.split("\n")[0] for x in y] == ["HAYIR", "HAYIR"]


def test_pdf_kategorisi_bilinmeyen_un(monkeypatch, tmp_path):
    y = pdf_yukler(monkeypatch, tmp_path, "MOTORIN (UN No: 1202) - 100 LT", "BOYA (UN No: 1263) - 50 KG")
    assert [x.muafiyet.split("\n")[0] for x in y] == [e.KONTROL_ET, ""]


def test_gelen_uretici_satir_bazinda(tmp_path):
    g, _ = e.gelen_oku(export(tmp_path / "y.xlsx", [
        ["G1", "080111", 100, "1234 - T", "34A", "1234 - URETICI A", T],
        ["G2", "080111", 100, "1234 - T", "34A", "1235 - URETICI B", T]], "Üretici", "Yükleme Zamanı"))
    assert g[0].gonderen == "URETICI A, URETICI B"
    (_, yukler, _), = c.yuk_gruplari_gelen_excelden(g, "TESIS")
    assert [y.gonderen for y in yukler] == ["URETICI A", "URETICI B"]


def test_gonderim_guncelleme_mevcut_satiri_korur(tmp_path):
    g1, _ = giden(tmp_path, ("E1", "10 01 09*", 500, "34A", T))
    o1, o2 = tmp_path / "o1.xlsx", tmp_path / "o2.xlsx"
    gx.process_export(KOK / "bos_gonderim_sablon.xlsx", g1, o1, "AAA", yeni_liste=True)
    wb = openpyxl.load_workbook(o1)
    ws = wb.active
    ws["D6"], ws["P6"] = "0123", "SRC"
    ws["G6"] = datetime(2027, 1, 2)
    ws["G6"].number_format = "dd.mm.yyyy"
    onceki = [x.value for x in ws[6]]
    wb.save(o1)
    yeni, _ = giden(tmp_path, *[(f"F{i}", "080111", 10, f"34B{i}", datetime(2026, 9, 1 + i)) for i in range(3)])
    sonuc = gx.process_export(o1, yeni, o2, "BBB")
    assert (sonuc["eklenen"], sonuc["atlanan"], sonuc["toplam"]) == (3, 0, 4)
    ws = openpyxl.load_workbook(o2).active
    satir, = [r for r in ws.iter_rows(min_row=6) if r[13].value == "E1"]
    assert [x.value for x in satir][1:] == onceki[1:]
    assert satir[14].value == "HAYIR" and satir[6].number_format == "dd.mm.yyyy"
    imza = [x.row for r in ws.iter_rows(min_row=6) for x in r if str(x.value).startswith("KONTROL EDEN")]
    assert imza == [6 + 4 + 2]


def test_bosaltma_guncelleme_mevcut_satiri_korur(tmp_path):
    def yuk(no, bildirim=None):
        return (no, [c.Yuk(no, "34A", T, "1", "T", "1", "G", "2", "A", "1203", "X", 500,
                           plaka_sabit="34A", bildirim=bildirim)], "34A")
    b1, b2 = tmp_path / "b1.xlsx", tmp_path / "b2.xlsx"
    c.process_pdfs(KOK / "bos_sablon.xlsx", [], b1, sefer_gruplari=[yuk("100", datetime(2026, 9, 5, 12))])
    wb = openpyxl.load_workbook(b1)
    for k in (14, 15, 17, 18):
        wb.active.cell(6, k).value = f"ELLE{k}"
    onceki = [x.value for x in wb.active[6]]
    wb.save(b1)
    c.process_pdfs(b1, [], b2, sefer_gruplari=[yuk("101")])
    ws = openpyxl.load_workbook(b2).active
    assert [x.value for x in ws[6]] == onceki
    assert onceki[20].startswith("HATALI") and ws["A6"].fill.start_color.rgb.endswith("FFF200")
    assert ws["I7"].value == "101"


@pytest.mark.parametrize("onayli", [True, False])
def test_kontrol_formu_onayi(tmp_path, onayli):
    for f, sablon in ((kontrol_dokumani_olustur, "Bosaltma"), (gonderim_dokumani_olustur, "Gonderim")):
        yol = f(KOK / f"{sablon}_Kontrol_Sablonu.docx", tmp_path / "k.docx", plaka="34A", kontroller_onayli=onayli)
        d = docx.Document(str(yol))
        metin = "".join(h.text for t in d.tables for r in t.rows for h in r.cells)
        assert ("✓" in metin) == onayli and ("[X] Evet" in metin) == onayli
        assert "[X] İlgili Değil" in metin


def test_logosuz_form_pikseli_saydam():
    for m in (docx_doldur, gonderim_doldur):
        assert Image.open(io.BytesIO(m._SAYDAM_PIKSEL)).convert("RGBA").getpixel((0, 0))[3] == 0


def test_yildiz_yalniz_tehlikeli_koda():
    assert e._normalize_atik_kodu("150101") == "15 01 01"
    assert e._normalize_atik_kodu("15 01 10") == "15 01 10*"
    assert e._normalize_atik_kodu("99 99 99*") == "99 99 99*"


def test_ayni_gun_plaka_farkli_tasiyici_dosya_adi(tmp_path):
    g, _ = e.export_oku(export(tmp_path / "x.xlsx", [
        ["E1", "13 02 05*", 1, "1234 - T1", "34A", "1234 - A", T],
        ["E2", "13 02 05*", 1, "1234 - T2", "34A", "1234 - A", T]]))
    assert len({x.dosya_adi_parcasi for x in g}) == 2


def test_gonderim_kismen_mevcut_grup(tmp_path):
    ilk, _ = giden(tmp_path, ("E1", "13 02 05*", 600, "34A", T))
    o1, o2 = tmp_path / "o1.xlsx", tmp_path / "o2.xlsx"
    gx.process_export(KOK / "bos_gonderim_sablon.xlsx", ilk, o1, yeni_liste=True)
    tam, _ = giden(tmp_path, ("E1", "13 02 05*", 600, "34A", T), ("E2", "13 02 05*", 600, "34A", T))
    r = gx.process_export(o1, tam, o2)
    assert (r["eklenen"], r["atlanan"], r["toplam"]) == (1, 0, 2)
    satirlar = [[x[c - 1].value for c in (14, 15, 19)] for x in openpyxl.load_workbook(o2).active.iter_rows(min_row=6)]
    assert ["E1", "EVET", 600] in satirlar                  # eski satır aynen
    assert ["E2", "HAYIR", 600] in satirlar                 # araç toplamı 1200
    assert len(r["uyarilar"]) == 1 and "E1" in r["uyarilar"][0]
    tekrar = gx.process_export(o2, tam, tmp_path / "o3.xlsx")
    assert (tekrar["eklenen"], tekrar["atlanan"], tekrar["yeni_gruplar"]) == (0, 1, [])


def test_gelen_kismen_mevcut_grup(tmp_path):
    def gruplar(*nolar):
        g, _ = e.gelen_oku(export(tmp_path / "y.xlsx", [
            [n, "13 02 05*", 600, "1234 - T", "34A", "1234 - U", T] for n in nolar], "Üretici", "Yükleme Zamanı"))
        return c.yuk_gruplari_gelen_excelden(g, "TESIS")
    b1, b2 = tmp_path / "b1.xlsx", tmp_path / "b2.xlsx"
    c.process_pdfs(KOK / "bos_sablon.xlsx", [], b1, sefer_gruplari=gruplar("G1"))
    r = c.process_pdfs(b1, [], b2, sefer_gruplari=gruplar("G1", "G2"))
    ws = openpyxl.load_workbook(b2).active
    assert [(ws.cell(s, 9).value, ws.cell(s, 19).value) for s in (6, 7)] == [("G1", "EVET"), ("G2", "HAYIR")]
    assert ws["I8"].value is None and len(r["uyarilar"]) == 1
    assert c.process_pdfs(b2, [], tmp_path / "b3.xlsx", sefer_gruplari=gruplar("G1", "G2"))["atlanan"] == 1


def test_basarisiz_donusumde_eski_pdf_verilmez(tmp_path, monkeypatch):
    sahte = tmp_path / "soffice"
    sahte.write_text("#!/bin/sh\nexit 1\n")
    sahte.chmod(0o755)
    monkeypatch.setenv("PATH", f"{tmp_path}:{os.environ['PATH']}")
    (tmp_path / "k.docx").write_bytes(b"yeni")
    (tmp_path / "k.pdf").write_bytes(b"eski")
    assert c.docx_to_pdf_batch([tmp_path / "k.docx"], tmp_path) == {tmp_path / "k.docx": None}


@pytest.mark.parametrize("tarihler,adet", [
    ({}, 0),
    ({"tmfb": "05.09.2026", "yangin_tup": "06.09.2026"}, 0),           # sefer günü hâlâ geçerli
    ({"tmfb": "04.09.2026"}, 1), ({"yangin_tup": "2026-09-06"}, 1),
    ({"ara_muayene": "01.01.2022", "periyodik_muayene": "01.01.2025"}, 0),
    ({"ara_muayene": "01.01.2023"}, 1), ({"periyodik_muayene": "01.01.2020"}, 1),
    ({"ara_muayene": "01.01.2025", "periyodik_muayene": "01.01.2022"}, 0),
    ({"ara_muayene": "29.02.2024"}, 0), ({"periyodik_muayene": "01.01.2030"}, 0)])
def test_gecerlilik_uyarilari(tarihler, adet):
    assert len(c.gecerlilik_uyarilari(tarihler, T)) == adet


def test_gecerlilik_uyarisi_sonuca_yansir(tmp_path):
    yuk = c.Yuk("1", "34A", T, "", "T", "", "G", "", "A", "3082", "X", 5, plaka_sabit="34A")
    r = c.process_pdfs(KOK / "bos_sablon.xlsx", [], tmp_path / "b.xlsx", sefer_gruplari=[("1", [yuk], "34A")],
                       ek_tarihler={"34A": {"tmfb": "01.01.2026"}})
    assert len(r["uyarilar"]) == 1 and r["uyarilar"][0].startswith("34A / 1: TMFB süresi dolmuş")


def test_eski_gecici_klasorler(tmp_path):
    for ad, yas in ((c.GECICI_ONEK + "eski", 13), (c.GECICI_ONEK + "yeni", 1), ("baska", 99)):
        (tmp_path / ad).mkdir()
        (tmp_path / ad / "f").write_text("x")
        zaman = (tmp_path / ad).stat().st_mtime - yas * 3600
        os.utime(tmp_path / ad, (zaman, zaman))
    assert c.eski_klasorleri_temizle(tmp_path) == 1
    assert {x.name for x in tmp_path.iterdir()} == {c.GECICI_ONEK + "yeni", "baska"}

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF Sefer Raporu → Excel Taşıma Kontrol Listesi + Boşaltma Kontrol Dökümanı
Çekirdek iş mantığı (UI bağımsız). Hem masaüstü (Tkinter) hem web (Streamlit)
arayüzleri tarafından ortak kullanılır.

Gereksinimler:
    pip install openpyxl pdfplumber python-docx
"""

from __future__ import annotations

import io
import logging
import os
import re
import shutil
import sys
import time
from copy import copy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import PatternFill, Font, Border, Alignment, Protection
from openpyxl.drawing.image import Image as XLImage

from export_islem import KONTROL_ET, sayi_coz, tarih_coz

try:
    from docx_doldur import kontrol_dokumani_olustur
    _DOCX_DESTEGI = True
except Exception:
    _DOCX_DESTEGI = False


def yuk_gruplari_gelen_excelden(gonderimler: list, alici_unvan: str,
                                 tasima_turu: str = "ADR-AMBALAJLI") -> list:
    """export_islem.gelen_oku() ile okunan tesise GELEN atık gruplarını,
    process_pdfs() ile aynı Excel/Kontrol Dökümanı üretim mantığını
    kullanabilmek için (sefer_no, yukler, plaka_sabit) üçlülerine çevirir.

    Her AtikGonderim grubundaki HER HAM SATIR (her Taşıma Numarası/atık
    kodu) ayrı bir Yuk satırı olur — PDF'den okunan bir seferin birden
    fazla yük satırı taşıyabilmesiyle aynı mantık.
    alici_unvan: Tesisin kendi unvanı (dosyada yok, arayüzden gelir; tüm
        satırlara uygulanır).
    """
    sonuc = []
    for g in gonderimler:
        yukler = []
        for s in g._satirlar:
            yukler.append(Yuk(
                sefer_no=g.tasima_nolari_str,
                tasima_no=s['tasima_no'],
                plaka=g.plaka,
                tarih=g.tarih,
                src_sofor="",
                tasiyici_unvan=g.tasiyici,
                gonderen_vn="",
                gonderen=s.get('gonderen') or g.gonderen,
                alici_vn="",
                alici=alici_unvan,
                un_no=s.get('un_no', ''),
                urun_adi=s.get('urun_adi', ''),
                miktar=s.get('miktar', 0),
                birim="Kg",
                tasima_turu=tasima_turu,
                plaka_sabit=g.plaka,
                muafiyet=g.muafiyet,
            ))
        if yukler:
            sonuc.append((g.tasima_nolari_str, yukler, g.plaka))
    return sonuc


def _resource_path(relative_path: str) -> Path:
    """Hem `python sefer_aktarim_zebra.py` ile hem de PyInstaller exe içinde
    çalışırken aynı dosyayı (örn. logo.ico) doğru konumdan bulur."""
    base_path = getattr(sys, "_MEIPASS", None)
    if base_path is None:
        base_path = Path(__file__).resolve().parent
    return Path(base_path) / relative_path

# ---------------------------------------------------------------------------
# Loglama (hem konsola hem arayüze)
# ---------------------------------------------------------------------------
log = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-8s %(message)s", datefmt="%H:%M:%S")

# ---------------------------------------------------------------------------
# Sabitler
# ---------------------------------------------------------------------------
SCRIPT_DIR     = Path(__file__).parent
DATA_START_ROW = 6
HEADER_ROW     = 5
MAX_COL        = 22

ZEBRA_COLORS = [
    PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
    PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"),
    PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
    PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
    PatternFill(start_color="E1D5E7", end_color="E1D5E7", fill_type="solid"),
]

COL = {
    "sira_no": 1, "tasima_tarihi": 2, "tasiyici_unvan": 3,
    "gonderen": 4, "alici": 5, "vergi_no": 6, "plaka": 7,
    "tasima_turu": 8, "sefer_no": 9, "un_no": 10, "urun_adi": 11,
    "miktar": 12, "birim": 13, "src_sofor": 20, "muayene_tarihi": 16,
    "muafiyet": 19, "bildirim_denetim": 21,
}
# Programın doldurmadığı sütunlar: kullanıcı elle girer, güncellemede korunur
ELLE_SUTUNLAR = [c for c in range(1, MAX_COL + 1) if c not in COL.values()]

# UN no → (taşıma kategorisi, ADR 1.1.3.6 puan çarpanı, tek başına sınır miktar)
AKARYAKIT_MUAFIYET = {"1203": (2, 3, 333), "1202": (3, 1, 1000)}


def akaryakit_muafiyet_metinleri(kalemler: list[tuple[str, float]]) -> list[str]:
    """Aynı seferdeki (un_no, miktar) kalemleri için muafiyet metinleri.

    ADR 1.1.3.6 puanı taşıma ünitesinin TOPLAMINA bakar: UN 1202 ve UN 1203
    aynı seferdeyse puanları toplanır ve karar ikisi için ortaktır. Seferde
    kategorisi bilinmeyen başka bir UN varsa toplam bilinemez → KONTROL ET.
    UN 1202/1203 dışındaki kalemlerin metni boş döner.
    """
    puan = sum(m * AKARYAKIT_MUAFIYET[un][1] for un, m in kalemler if un in AKARYAKIT_MUAFIYET)
    eksik = any((un and un not in AKARYAKIT_MUAFIYET) or (un in AKARYAKIT_MUAFIYET and m <= 0)
                for un, m in kalemler)
    kapsam = "HAYIR" if puan > 1000 else KONTROL_ET if eksik else "EVET"
    return [
        f"{kapsam}\n-TAŞIMA KATEGORİSİ-{AKARYAKIT_MUAFIYET[un][0]}\nSINIR {AKARYAKIT_MUAFIYET[un][2]}"
        if un in AKARYAKIT_MUAFIYET else ""
        for un, _ in kalemler
    ]


# ---------------------------------------------------------------------------
# Veri modeli
# ---------------------------------------------------------------------------
@dataclass
class Yuk:
    sefer_no: str; plaka: str; tarih: Optional[datetime]; src_sofor: str
    tasiyici_unvan: str; gonderen_vn: str; gonderen: str
    alici_vn: str; alici: str; un_no: str; urun_adi: str; miktar: float
    birim: str = "Lt"; tasima_turu: str = "ADR-TANK"
    plaka_sabit: str = ""           # PDF'den okunan orijinal plaka
    muayene_tarihi: Optional[datetime] = None
    muafiyet: str = ""
    bildirim: Optional[datetime] = None   # Sefer bildirim tarih/saati
    tasima_no: str = ""               # Gelen atık: satırın kendi taşıma no'su
    mevcut_denetim: str = ""          # Mevcut listeden okunan bildirim denetim metni
    elle_hucreler: Optional[dict] = None   # ELLE_SUTUNLAR: sütun → (değer, sayı biçimi)
    kontrol_dokumani_yolu: str = ""   # Sefer No hücresine eklenecek köprünün hedef yolu (göreceli)

    @property
    def bildirim_hatali(self) -> bool:
        """Bildirim, başlangıç (tarih) tarih-saatinden SONRA yapılmışsa hatalı."""
        if self.tarih is None or self.bildirim is None:
            return self.mevcut_denetim.startswith("HATALI")
        return self.bildirim > self.tarih

    @property
    def bildirim_denetim_metni(self) -> str:
        """Excel'in denetim sütununa yazılacak Türkçe açıklama."""
        if self.tarih is None or self.bildirim is None:
            return self.mevcut_denetim
        if self.bildirim > self.tarih:
            b_str = self.bildirim.strftime("%d.%m.%Y %H:%M")
            t_str = self.tarih.strftime("%d.%m.%Y %H:%M")
            return (f"HATALI: Bildirim ({b_str}), başlangıçtan ({t_str}) sonra yapılmış. "
                    f"Sefer bildirimi başlamadan önce yapılmalıdır.")
        return "Uygun"

    @property
    def sefer_no_int(self):
        try: return int(self.sefer_no)
        except ValueError: return 0

    def sort_key(self):
        return (self.tarih or datetime.min, self.sefer_no_int, self.urun_adi)

    def to_excel_map(self, sira_no: int) -> dict:
        # Sefer No ve UN No: Excel'de scientific notation'a dönüşmemesi için STRING tutulmalı
        sefer_val = self.sefer_no
        un_val    = self.un_no
        # UN No 1203 ise ürün adı BENZIN olarak sabitlenir
        urun = "BENZIN" if self.un_no == "1203" else self.urun_adi
        # Plaka: sabit plaka varsa onu kullan (artırılmamış orijinal)
        plaka_val = self.plaka_sabit if self.plaka_sabit else self.plaka
        # Muafiyet metni
        muafiyet_text = self.muafiyet if self.muafiyet else self._default_muafiyet()
        return {
            COL["sira_no"]: sira_no, COL["tasima_tarihi"]: self.tarih.date() if self.tarih else None,
            COL["tasiyici_unvan"]: self.tasiyici_unvan, COL["gonderen"]: self.gonderen,
            COL["alici"]: self.alici, COL["vergi_no"]: self.gonderen_vn,
            COL["plaka"]: plaka_val, COL["tasima_turu"]: self.tasima_turu,
            COL["sefer_no"]: sefer_val, COL["un_no"]: un_val,
            COL["urun_adi"]: urun, COL["miktar"]: self.miktar,
            COL["birim"]: self.birim, COL["src_sofor"]: self.src_sofor,
            COL["muayene_tarihi"]: self.muayene_tarihi.date() if self.muayene_tarihi else None,
            COL["muafiyet"]: muafiyet_text,
            COL["bildirim_denetim"]: self.bildirim_denetim_metni,
        }

    def _default_muafiyet(self) -> str:
        """Muafiyet metni verilmemişse kalemi tek başına değerlendirir."""
        return akaryakit_muafiyet_metinleri([(self.un_no, self.miktar)])[0]


# ---------------------------------------------------------------------------
# PDF çıkarma (pdfplumber ile - pdftotext gerektirmez)
# ---------------------------------------------------------------------------
def _re(pattern, text, group=1, flags=0):
    m = re.search(pattern, text, flags)
    return m.group(group).strip() if m else ""

def _miktar_coz(metin: str, ton: bool = False) -> float:
    """PDF'deki miktarı çözer; okunamazsa 0. Ton, kg'a çevrilir.

    Tonajda tek nokta ondalık sayılır ('1.500 TON' = 1500 kg), diğer
    birimlerde Türkçe binlik ayracıdır ('1.500 LT' = 1500 Lt).
    """
    metin = metin.strip(".,")
    try:
        if ton and re.fullmatch(r"\d+\.\d+", metin):
            mik = float(metin)
        else:
            mik = sayi_coz(metin)
    except ValueError:
        return 0
    if ton:
        mik = round(mik * 1000, 3)
    return int(mik) if mik == int(mik) else mik


def extract_pdf_data(pdf_path: Path, tasima_turu_secimi: str = "ADR-AMBALAJLI") -> tuple[list[Yuk], str]:
    """PDF'den veri çıkarır. (yükler_listesi, plaka_sabit) döner.

    tasima_turu_secimi: Arayüzde seçilen taşıma türü. UN 1202/1203 için
    seçimden bağımsız olarak her zaman ADR-TANK kullanılır.
    """
    if not pdf_path.is_file():
        raise FileNotFoundError(f"PDF bulunamadı: {pdf_path}")

    try:
        import pdfplumber
    except ImportError:
        raise ImportError("pdfplumber kurulu değil. Kurulum: pip install pdfplumber")

    text = ""
    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"

    if not text.strip():
        return [], ""

    sefer_no = _re(r"SEFER NO\s+(\d+)", text)
    plaka    = _re(r"PLAKA\s+(.+?)\s+BELGE", text)
    # Plaka sabit: PDF'den okunan orijinal plaka (örn: "39SG206 / 39ACV713")
    plaka_sabit = plaka
    src      = _re(r"PERSONEL\s+(\d+)", text)
    f1       = _re(r"TAŞIYAN FİRMA\s+(.+?)\s+UNVAN", text, flags=re.DOTALL)
    f2       = _re(r"UNVAN\s+(.+)", text)
    unvan    = f"{f1} {f2}".strip()
    m_t = re.search(r"BAŞLANGIÇ\s+(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2})", text)
    tarih = datetime.strptime(m_t.group(1), "%d/%m/%Y %H:%M") if m_t else None
    # BİLDİRİM tarih/saati — "SON YÜK BİLDİRİM" değil, ilk (normal) BİLDİRİM alınır.
    # Metinde "SON YÜK BİLDİRİM" da geçtiği için onu hariç tutuyoruz.
    bildirim = None
    for bm in re.finditer(r"(SON YÜK\s+)?B[İI]LD[İI]R[İI]M\s+(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2})", text):
        if bm.group(1):          # "SON YÜK BİLDİRİM" → atla
            continue
        try:
            bildirim = datetime.strptime(bm.group(2), "%d/%m/%Y %H:%M")
        except ValueError:
            bildirim = None
        break
    m_g = re.search(r"Gönderen\s+\((\d+)\)\s+(.+)", text)
    gvn, g = (m_g.group(1), m_g.group(2).strip()) if m_g else ("", "")
    m_a = re.search(r"Alıcı\s+\((\d+)\)\s+(.+)", text)
    avn, a = (m_a.group(1), m_a.group(2).strip()) if m_a else ("", "")
    # FIX: KG / LT / Litre / TON + UN No boşluklu/boşluksuz + ondalıklı sayı desteği
    matches = re.findall(
        r"Yük Detayı\s+(.+?)(?:\(UN No:\s*(\d+)\))?\s*-\s*([\d.,]+)\s*"
        r"(KG|Kg|kg|LT|Lt|lt|L\b|Litre|LİTRE|litre|TON|Ton|ton|Adet|adet|ADET|Parça|parça|PARÇA|Set|set|SET)",
        text, re.DOTALL
    )
    if not matches:
        return [], plaka_sabit
    yukler = []
    for ur, un, mik_str, birim_ham in matches:
        urun  = " ".join(re.sub(r"\s*\(UN No:\s*\d+\)\s*", "", ur).split())
        un_no = un or ""
        # Birimi standartlaştır
        birim_upper = birim_ham.upper()
        if birim_upper in ("LT", "LİTRE", "LITRE", "L"):
            birim = "Lt"
        elif birim_upper == "TON":
            birim = "KG"          # miktar aşağıda kg'a çevrilir
        elif birim_upper in ("ADET", "PARÇA", "SET"):
            birim = "Adet"
        else:
            birim = "KG"
        mik = _miktar_coz(mik_str, ton=birim_upper == "TON")
        # Taşıma türü: UN 1202/1203 her zaman ADR-TANK, diğerleri arayüzden seçilen tür
        tasima_turu = "ADR-TANK" if un_no in ("1202", "1203") else tasima_turu_secimi
        yukler.append(Yuk(sefer_no=sefer_no, plaka=plaka, tarih=tarih, src_sofor=src,
                          tasiyici_unvan=unvan, gonderen_vn=gvn, gonderen=g,
                          alici_vn=avn, alici=a, un_no=un_no, urun_adi=urun, miktar=mik,
                          birim=birim, plaka_sabit=plaka_sabit,
                          tasima_turu=tasima_turu, bildirim=bildirim))
    for y, metin in zip(yukler, akaryakit_muafiyet_metinleri([(y.un_no, y.miktar) for y in yukler])):
        y.muafiyet = metin
    return yukler, plaka_sabit


# ---------------------------------------------------------------------------
# Excel işlemleri
# ---------------------------------------------------------------------------
def _read_existing(ws):
    yukler, sefer_nolar = [], set()
    for row in range(DATA_START_ROW, ws.max_row + 1):
        raw = ws.cell(row=row, column=COL["sefer_no"]).value
        if raw is None and not isinstance(ws.cell(row=row, column=COL["sira_no"]).value, (int, float)):
            continue        # boş satır veya imza bloğu
        sn = "" if raw is None else str(raw)
        if sn:
            sefer_nolar.update(n.strip() for n in sn.split(",") if n.strip())
        tv = ws.cell(row=row, column=COL["tasima_tarihi"]).value
        def cv(c): return ws.cell(row=row, column=c).value
        mik = cv(COL["miktar"]) or 0
        if not isinstance(mik, (int, float)):
            mik = _miktar_coz(str(mik))
        mevcut_plaka = str(cv(COL["plaka"]) or "")
        muayene_t = cv(COL["muayene_tarihi"])
        muafiyet_val = str(cv(COL["muafiyet"]) or "")
        # Sefer No hücresinde mevcut bir köprü varsa koru (yeniden yazma sırasında kaybolmasın)
        sefer_no_cell = ws.cell(row=row, column=COL["sefer_no"])
        mevcut_kontrol_yolu = sefer_no_cell.hyperlink.target if sefer_no_cell.hyperlink else ""
        yukler.append(Yuk(
            sefer_no=sn, plaka=mevcut_plaka,
            tarih=tarih_coz(tv),
            src_sofor=str(cv(COL["src_sofor"]) or ""),
            tasiyici_unvan=str(cv(COL["tasiyici_unvan"]) or ""),
            gonderen_vn=str(cv(COL["vergi_no"]) or ""),
            gonderen=str(cv(COL["gonderen"]) or ""), alici_vn="",
            alici=str(cv(COL["alici"]) or ""),
            un_no=str(cv(COL["un_no"]) or ""),
            urun_adi=str(cv(COL["urun_adi"]) or ""),
            miktar=mik, birim=str(cv(COL["birim"]) or "Lt"),
            tasima_turu=str(cv(COL["tasima_turu"]) or "ADR-TANK"),
            plaka_sabit=mevcut_plaka,
            muayene_tarihi=tarih_coz(muayene_t),
            kontrol_dokumani_yolu=mevcut_kontrol_yolu,
            muafiyet=muafiyet_val,
            mevcut_denetim=str(cv(COL["bildirim_denetim"]) or ""),
            elle_hucreler={c: (cv(c), ws.cell(row=row, column=c).number_format)
                           for c in ELLE_SUTUNLAR if cv(c) is not None},
        ))
    return yukler, sefer_nolar

def _template_style(ws):
    tr = HEADER_ROW
    for row in range(ws.max_row, DATA_START_ROW - 1, -1):
        if ws.cell(row=row, column=COL["sefer_no"]).value is not None:
            tr = row; break
    s = {}
    for c in range(1, MAX_COL + 1):
        cell = ws.cell(row=tr, column=c)
        s[c] = {"font": copy(cell.font), "border": copy(cell.border),
                 "number_format": cell.number_format,
                 "protection": copy(cell.protection), "alignment": copy(cell.alignment)}
    return s

def _apply_style(ws, row, style):
    for c, a in style.items():
        cell = ws.cell(row=row, column=c)
        cell.font = copy(a["font"]); cell.border = copy(a["border"])
        cell.number_format = a["number_format"]
        cell.protection = copy(a["protection"]); cell.alignment = copy(a["alignment"])

def _zebra_map(yukler):
    cm, idx = {}, 0
    for y in yukler:
        if y.sefer_no not in cm:
            cm[y.sefer_no] = ZEBRA_COLORS[idx % len(ZEBRA_COLORS)]; idx += 1
    return cm

def _excel_logo_ekle(ws, logo_bytes: Optional[bytes]) -> None:
    """Excel'in sol üst köşesindeki (A1:C4 birleşik) logo alanına, verilen
    logo görselini ekler/değiştirir. Önceki logo (şablonda gömülü olan dahil)
    HER ZAMAN önce kaldırılır; logo_bytes verilmemişse alan boş kalır."""
    if hasattr(ws, "_images"):
        ws._images = [img for img in ws._images if getattr(img, "anchor", None) != "A1"]
    if not logo_bytes:
        return
    img = XLImage(io.BytesIO(logo_bytes))
    img.width = 140
    img.height = 70
    ws.add_image(img, "A1")


def _rewrite(ws, yukler, style):
    for row in range(ws.max_row, DATA_START_ROW - 1, -1):
        ws.delete_rows(row)
    cm = _zebra_map(yukler)
    for i, y in enumerate(yukler, 1):
        row = DATA_START_ROW + i - 1
        _apply_style(ws, row, style)
        for c, v in y.to_excel_map(i).items():
            cell = ws.cell(row=row, column=c)
            cell.value = v
            # Sefer No ve UN No: Text format (scientific notation'a dönüşmesin)
            if c in (COL["sefer_no"], COL["un_no"]):
                cell.number_format = "@"
            # Muayene tarihi: tarih değeri olarak sakla, GG.AA.YYYY göster
            if c == COL["muayene_tarihi"] and v is not None:
                cell.number_format = "DD.MM.YYYY"
            if c == COL["tasima_tarihi"] and v is not None:
                cell.number_format = "DD.MM.YYYY"   
            # Çok satırlı metinler için wrap_text
            if isinstance(v, str) and "\n" in v:
                cell.alignment = Alignment(wrapText=True)
        # Kullanıcının elle doldurduğu sütunlar aynen korunur
        for c, (v, bicim) in (y.elle_hucreler or {}).items():
            cell = ws.cell(row=row, column=c)
            cell.value = v
            cell.number_format = bicim
        # Sefer No hücresine kontrol dökümanı köprüsü (varsa)
        if y.kontrol_dokumani_yolu:
            sefer_no_cell = ws.cell(row=row, column=COL["sefer_no"])
            sefer_no_cell.hyperlink = y.kontrol_dokumani_yolu
            sefer_no_cell.font = copy(sefer_no_cell.font)
            sefer_no_cell.font = Font(
                name=sefer_no_cell.font.name, size=sefer_no_cell.font.size,
                bold=sefer_no_cell.font.bold, italic=sefer_no_cell.font.italic,
                color="0563C1", underline="single",
            )
        # Bildirim hatalıysa tüm satır sarı; değilse normal zebra rengi
        if y.bildirim_hatali:
            fill = PatternFill(start_color="FFF200", end_color="FFF200", fill_type="solid")
            son_sutun = COL["bildirim_denetim"]   # denetim sütunu da (21) sarıya boyansın
        else:
            fill = cm[y.sefer_no]
            son_sutun = MAX_COL - 2               # 1-20 arası (denetim sütunu boş kalır)
        for c in range(1, son_sutun + 1):
            ws.cell(row=row, column=c).fill = fill
        ws.row_dimensions[row].height = 54.75

def docx_to_pdf(docx_path: Path, cikti_klasor: Path = None) -> Optional[Path]:
    """LibreOffice (soffice) kullanarak .docx dosyasını .pdf'e çevirir.
    LibreOffice kurulu değilse veya çeviri başarısız olursa None döner."""
    sonuc = docx_to_pdf_batch([docx_path], cikti_klasor or docx_path.parent)
    return sonuc.get(docx_path)


def docx_to_pdf_batch(docx_paths: list[Path], cikti_klasor: Path, parca_boyu: int = 80) -> dict:
    """Birden fazla .docx dosyasını LibreOffice (soffice) ile toplu olarak
    .pdf'e çevirir.

    Her .docx için ayrı ayrı soffice başlatmak (eski yöntem), LibreOffice'in
    her seferinde yeniden başlatılmasından dolayı çok yavaştı. Tüm dosyaları
    TEK komutta vermek ise büyük hacimlerde (test: 362 dosyada 114'ü)
    LibreOffice'in belirli bir noktadan sonra SESSİZCE dönüşümü bırakmasına
    yol açabiliyor (veri KARIŞMIYOR, sadece bazı PDF'ler hiç üretilmiyor).
    Bu yüzden dosyalar makul büyüklükte gruplara (parça) bölünüp her grup
    ayrı soffice çağrısıyla çevriliyor ve her grubun TAMAMLANDIĞI
    doğrulanıyor; eksik çıkan dosyalar o an tek tek yeniden denenir.

    dict[Path, Optional[Path]] döner: her giriş .docx yolu -> üretilen .pdf
    yolu (başarısızsa None).
    """
    import subprocess

    sonuc: dict = {p: None for p in docx_paths}
    if not docx_paths:
        return sonuc

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return sonuc

    cikti_klasor.mkdir(parents=True, exist_ok=True)
    gecerli = [p for p in docx_paths if p.is_file()]
    if not gecerli:
        return sonuc

    def _soffice_cagir(dosyalar, timeout_sn):
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(cikti_klasor)]
                + [str(p) for p in dosyalar],
                check=True, capture_output=True, timeout=timeout_sn,
            )
        except Exception as exc:
            # Sonuç aşağıda dosya varlığıyla kontrol ediliyor; neden loga düşsün
            log.warning("LibreOffice dönüşüm hatası: %s", exc)

    # Önceki çalıştırmadan kalan PDF, başarısız dönüşümde yenisi sanılmasın
    for p in gecerli:
        (cikti_klasor / (p.stem + ".pdf")).unlink(missing_ok=True)

    for i in range(0, len(gecerli), parca_boyu):
        parca = gecerli[i:i + parca_boyu]
        timeout_sn = 60 + 15 * len(parca)
        _soffice_cagir(parca, timeout_sn)

        eksikler = [p for p in parca if not (cikti_klasor / (p.stem + ".pdf")).is_file()]
        if eksikler:
            # Grup tam tamamlanmadı — eksik kalanları tek tek yeniden dene.
            for p in eksikler:
                _soffice_cagir([p], 60)

    for p in gecerli:
        pdf_yolu = cikti_klasor / (p.stem + ".pdf")
        if pdf_yolu.is_file():
            sonuc[p] = pdf_yolu
    return sonuc


def _yil_ekle(t: datetime, yil: int) -> datetime:
    try:
        return t.replace(year=t.year + yil)
    except ValueError:                      # 29 Şubat
        return t.replace(year=t.year + yil, day=28)


def gecerlilik_uyarilari(tarihler: dict[str, str], sefer_tarihi: Optional[datetime]) -> list[str]:
    """Araç belge tarihlerini sefer tarihine göre denetler, uyarı metinleri döner.

    tarihler anahtarları: yangin_tup, tmfb, adr_uygunluk (son geçerlilik) ve
    ara_muayene, periyodik_muayene. Muayene alanına yapılan ya da gelecek
    muayene tarihi yazılabildiğinden yalnızca kesin gecikme bildirilir:
    son muayeneden 3, son periyodik muayeneden 6 yıl geçmişse (ADR 6.8.2.4).
    """
    gun = (sefer_tarihi or datetime.now()).replace(hour=0, minute=0, second=0, microsecond=0)
    etiketler = {"yangin_tup": "Yangın tüpü", "tmfb": "TMFB", "adr_uygunluk": "ADR uygunluk belgesi",
                 "ara_muayene": "Ara muayene", "periyodik_muayene": "Periyodik muayene"}
    uyarilar, okunan = [], {}
    for anahtar, etiket in etiketler.items():
        ham = (tarihler.get(anahtar) or "").strip()
        if not ham:
            continue
        try:
            okunan[anahtar] = datetime.strptime(ham, "%d.%m.%Y")
        except ValueError:
            uyarilar.append(f"{etiket} tarihi okunamadı: {ham} (GG.AA.YYYY olmalı)")
    for anahtar in ("yangin_tup", "tmfb", "adr_uygunluk"):
        if anahtar in okunan and okunan[anahtar] < gun:
            uyarilar.append(f"{etiketler[anahtar]} süresi dolmuş: {okunan[anahtar]:%d.%m.%Y} "
                            f"(sefer {gun:%d.%m.%Y})")
    periyodik = okunan.get("periyodik_muayene")
    muayeneler = [okunan[k] for k in ("ara_muayene", "periyodik_muayene") if k in okunan]
    if periyodik and _yil_ekle(periyodik, 6) < gun:
        uyarilar.append(f"Periyodik muayenenin üzerinden 6 yıl geçmiş: {periyodik:%d.%m.%Y}")
    elif muayeneler and _yil_ekle(max(muayeneler), 3) < gun:
        uyarilar.append(f"Son tank muayenesinin üzerinden 3 yıl geçmiş: {max(muayeneler):%d.%m.%Y}")
    return uyarilar


GECICI_ONEK = "sefer_aktarim_"


def eski_klasorleri_temizle(kok: Path, saat: float = 12) -> int:
    """Belirtilen süredir kullanılmayan oturum klasörlerini siler, sayısını döner."""
    sinir, silinen = time.time() - saat * 3600, 0
    for k in Path(kok).glob(GECICI_ONEK + "*"):
        try:
            if k.is_dir() and not k.is_symlink() and k.stat().st_mtime < sinir:
                shutil.rmtree(k)
                silinen += 1
        except OSError as exc:
            log.warning("Geçici klasör silinemedi (%s): %s", k.name, exc)
    return silinen


def process_pdfs(excel_path: Path, pdf_paths: list[Path], output_path: Path, log_cb=None, 
                                   muayene_tarihleri: dict[str, str] = None,
                                   tasima_turu: str = "ADR-AMBALAJLI",
                                   ek_tarihler: dict[str, dict] = None,
                                   docx_uret: bool = False,
                                   docx_cikti_klasor: Path = None,
                                   bosaltan_adi: str = "",
                                   sofor_adi: str = "",
                                   docx_pdf_donustur: bool = False,
                                   logo_bytes: Optional[bytes] = None,
                                   sefer_gruplari: Optional[list] = None,
                                   kontroller_onayli: bool = True) -> dict:
    """
    ek_tarihler: plaka -> {
        "yangin_tup": "GG.AA.YYYY", "tmfb": "...", "adr_uygunluk": "...",
        "periyodik_muayene": "..."   (ara_muayene zaten muayene_tarihleri içinde geliyor)
    }
    docx_uret: True ise her sefer için Boşaltma Kontrol Dökümanı (.docx) de üretilir.
    docx_cikti_klasor: docx dosyalarının kaydedileceği klasör (None ise excel ile aynı klasör).
    docx_pdf_donustur: True ise üretilen .docx ayrıca .pdf'e çevrilir (LibreOffice gerektirir,
        web/Streamlit ortamı için). Sonuçta hem docx hem pdf yolu döner.
    kontroller_onayli: False ise kontrol dökümanındaki onay kutuları boş bırakılır.
    sefer_gruplari: verilirse pdf_paths'e EK OLARAK bu hazır gruplar da işlenir.
        Liste elemanları: (sefer_no: str, yukler: list[Yuk], plaka_sabit: str).
        Bu, PDF dışı kaynaklardan (örn. tesise GELEN atık export XLS'i) aynı Excel/Kontrol
        Dökümanı üretim mantığını yeniden kullanmayı sağlar.
    """
    def emit(msg):
        log.info(msg)
        if log_cb: log_cb(msg)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    style = _template_style(ws)
    mevcut, sefer_nolar = _read_existing(ws)

    yeni, atlanan, eklenen = [], 0, 0
    docx_uretilen = 0
    uyarilar = []
    uretilen_dosyalar = []  # [{"sefer_no": ..., "docx": Path, "pdf": Path|None}, ...]

    kaynak = []
    for pdf in pdf_paths:
        emit(f"📄 İşleniyor: {pdf.name}")
        yukler, plaka_sabit = extract_pdf_data(pdf, tasima_turu_secimi=tasima_turu)
        if not yukler:
            emit(f"  ⚠ Yük bulunamadı, atlandı.")
            continue
        kaynak.append((yukler[0].sefer_no, yukler, plaka_sabit))
    kaynak.extend(sefer_gruplari or [])

    for sn, yukler, plaka_sabit in kaynak:
        if not yukler:
            continue
        nolar = [n.strip() for n in sn.split(",") if n.strip()]
        cakisan = [n for n in nolar if n in sefer_nolar]
        if nolar and len(cakisan) == len(nolar):
            emit(f"  ⚠ Sefer {sn} zaten mevcut, atlandı.")
            atlanan += 1; continue
        if cakisan:
            # Gelen atık grubunun bir kısmı listede: yalnızca yeni taşımalar eklenir.
            # Muafiyet metni aracın tamamına göre hesaplandığı için değişmez.
            yukler = [y for y in yukler if y.tasima_no not in sefer_nolar]
            sn = ", ".join(n for n in nolar if n not in sefer_nolar)
            for y in yukler:
                y.sefer_no = sn
            emit(f"  ⚠ {', '.join(cakisan)} zaten mevcut, grubun kalanı ekleniyor.")
            for m in mevcut:
                if ({n.strip() for n in m.sefer_no.split(",")} & set(cakisan)
                        and m.muafiyet != yukler[0].muafiyet):
                    uyarilar.append(
                        f"{m.sefer_no}: listede muafiyet '{m.muafiyet}', ancak aynı araca {sn} "
                        f"eklenince sonuç '{yukler[0].muafiyet}'. Eski satırı kontrol edin.")

        # Muayene tarihi ekle (varsa)
        muayene_tarihi = None
        if muayene_tarihleri and plaka_sabit in muayene_tarihleri:
            mt_str = muayene_tarihleri[plaka_sabit]
            try:
                muayene_tarihi = datetime.strptime(mt_str, "%d.%m.%Y")
            except ValueError:
                muayene_tarihi = None
            for y in yukler:
                y.muayene_tarihi = muayene_tarihi

        yeni.extend(yukler); sefer_nolar.update(n.strip() for n in sn.split(",") if n.strip()); eklenen += 1
        uyarilar += [f"{plaka_sabit or yukler[0].plaka} / {sn}: {u}" for u in gecerlilik_uyarilari(
            {**(ek_tarihler or {}).get(plaka_sabit, {}),
             "ara_muayene": (muayene_tarihleri or {}).get(plaka_sabit, "")}, yukler[0].tarih)]
        emit(f"  ✓ Sefer {sn} — {len(yukler)} satır eklenecek.")

        # ---- Boşaltma Kontrol Dökümanı (.docx / .pdf) üretimi ----
        if docx_uret and _DOCX_DESTEGI:
            try:
                ek = (ek_tarihler or {}).get(plaka_sabit, {})
                un_listesi = ", ".join(sorted({f"UN {y.un_no}" for y in yukler if y.un_no})) or "-"
                hedef_klasor = docx_cikti_klasor or output_path.parent
                hedef_klasor.mkdir(parents=True, exist_ok=True)
                sn_dosya = re.sub(r'[^\w\-]+', '_', sn)[:80]
                docx_yolu = hedef_klasor / f"Kontrol_{sn_dosya}.docx"
                ilk = yukler[0]
                kontrol_dokumani_olustur(
                    sablon_path=_resource_path("Bosaltma_Kontrol_Sablonu.docx"),
                    cikti_path=docx_yolu,
                    tarih=ilk.tarih.strftime("%d.%m.%Y") if ilk.tarih else "",
                    gonderici_unvan=", ".join(dict.fromkeys(y.gonderen for y in yukler if y.gonderen)),
                    tasiyici_unvan=ilk.tasiyici_unvan,
                    plaka=plaka_sabit or ilk.plaka,
                    sefer_un_listesi=f"Sefer No: {sn} — {un_listesi}",
                    yangin_tup_tarihi=ek.get("yangin_tup", ""),
                    tmfb_tarihi=ek.get("tmfb", ""),
                    adr_uygunluk_tarihi=ek.get("adr_uygunluk", ""),
                    ara_muayene_tarihi=muayene_tarihleri.get(plaka_sabit, "") if muayene_tarihleri else "",
                    periyodik_muayene_tarihi=ek.get("periyodik_muayene", ""),
                    bosaltan_adi=bosaltan_adi,
                    sofor_adi=sofor_adi,
                    logo_bytes=logo_bytes,
                    tasima_turu=ilk.tasima_turu,
                    kontroller_onayli=kontroller_onayli,
                )
                docx_uretilen += 1
                emit(f"  📋 Kontrol dökümanı oluşturuldu → {docx_yolu.name}")

                # PDF dönüşümü artık tek tek değil, döngü bittikten sonra
                # TOPLU olarak yapılıyor (bkz. aşağıdaki toplu dönüşüm bloğu).
                # Şimdilik hyperlink docx'e işaret eder, PDF hazır olunca
                # güncellenir.
                hedef_dosya = docx_yolu
                try:
                    goreceli_yol = os.path.relpath(hedef_dosya, start=output_path.parent)
                except ValueError:
                    goreceli_yol = str(hedef_dosya)  # farklı sürücüde ise (Windows) mutlak yola düş
                for y in yukler:
                    y.kontrol_dokumani_yolu = goreceli_yol

                uretilen_dosyalar.append({"sefer_no": sn, "docx": docx_yolu, "pdf": None, "_yukler": yukler})
            except Exception as exc:
                emit(f"  ⚠ Kontrol dökümanı oluşturulamadı ({sn}): {exc}")
        elif docx_uret and not _DOCX_DESTEGI:
            emit("  ⚠ docx_doldur modülü/python-docx kurulu değil, kontrol dökümanı atlandı.")

    # ---- Toplu PDF dönüşümü (tüm boşaltma kontrol dökümanları için TEK soffice çağrısı) ----
    if docx_pdf_donustur and uretilen_dosyalar:
        hedef_klasor = docx_cikti_klasor or output_path.parent
        emit(f"  🔄 {len(uretilen_dosyalar)} kontrol dökümanı PDF'e çevriliyor (toplu)...")
        donusum = docx_to_pdf_batch([u["docx"] for u in uretilen_dosyalar], hedef_klasor)
        basarili = 0
        for u in uretilen_dosyalar:
            pdf_yolu = donusum.get(u["docx"])
            u["pdf"] = pdf_yolu
            if pdf_yolu:
                basarili += 1
                hedef_dosya = pdf_yolu
                try:
                    goreceli_yol = os.path.relpath(hedef_dosya, start=output_path.parent)
                except ValueError:
                    goreceli_yol = str(hedef_dosya)
                for y in u["_yukler"]:
                    y.kontrol_dokumani_yolu = goreceli_yol
            u.pop("_yukler", None)
        emit(f"  📑 {basarili}/{len(uretilen_dosyalar)} döküman PDF'e çevrildi.")
        if basarili < len(uretilen_dosyalar):
            emit("  ⚠ Bazı dökümanlar PDF'e çevrilemedi (LibreOffice hatası), .docx kullanılabilir.")
    else:
        for u in uretilen_dosyalar:
            u.pop("_yukler", None)

    if not yeni:
        emit("Eklenecek yeni sefer bulunamadı.")
        return {"eklenen": 0, "atlanan": atlanan, "toplam": len(mevcut),
                "docx_uretilen": docx_uretilen, "uretilen_dosyalar": uretilen_dosyalar,
                "uyarilar": list(dict.fromkeys(uyarilar))}

    tum = sorted(mevcut + yeni, key=lambda y: y.sort_key())
    _rewrite(ws, tum, style)

    try:
        _excel_logo_ekle(ws, logo_bytes)
    except Exception as exc:
        emit(f"  ⚠ Excel logo alanı güncellenemedi: {exc}")

    # ---- İmza Bölümü (Hazırlayan, Kontrol Eden, Onaylayan) ----
    signature_row = 7 + len(tum) + 2  # Veri sonrasından 2 satır boşluk
    
    sig_labels = {
        3: 'HAZIRLAYAN\n_______________\nAdı Soyadı / İmza',
        10: 'KONTROL EDEN\nYakup ATAŞ\nTehlikeli Madde Güvenlik Danışmanı Koordinatörü',
        16: 'ONAYLAYAN\nSorumlu Kişi\nAdı Soyadı / İmza',
    }
    
    for col_num, label_text in sig_labels.items():
        cell = ws.cell(row=signature_row, column=col_num, value=label_text)
        cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
        if col_num == 10:  # KONTROL EDEN
            cell.font = Font(bold=True, size=10)
    
    ws.row_dimensions[signature_row].height = 60

    wb.save(output_path)
    emit(f"✅ Kaydedildi → {output_path.name}  ({eklenen} yeni sefer, {len(tum)} toplam satır)")
    return {"eklenen": eklenen, "atlanan": atlanan, "toplam": len(tum),
            "docx_uretilen": docx_uretilen, "uretilen_dosyalar": uretilen_dosyalar,
                "uyarilar": list(dict.fromkeys(uyarilar))}


# ---------------------------------------------------------------------------
# Tkinter Arayüzü
# ---------------------------------------------------------------------------

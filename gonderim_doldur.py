#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Gönderim Kontrol Dökümanı (.docx) otomatik doldurma modülü.

Boşaltma modülündeki docx_doldur.py ile aynı yaklaşımı kullanır:
- Şablon DOCX açılır, boş hücreler/checkbox'lar doldurulur, PDF'e çevrilir.
- Tüm checkbox'lar ✓ ile doldurulur.
- Tarih, Gönderici Firma, Taşıyıcı, Plaka, Taşıma Evrağı No export verilerinden gelir.
- Araç Türü: her zaman Kamyon (ambalajlı atık taşıması).
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Optional

import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

TIK = '✓'

# Üst tablo checkbox seçimleri — atık gönderimleri her zaman ADR-AMBALAJLI
# Soru 1 (Ambalajlı plaka): Evet   |   Soru 2 (Tank/Dökme plaka): İlgili Değil
# Soru 3 (Konteynır): İlgili Değil
UST_SECIMLER = {0: 'Evet', 1: 'İlgili Değil', 2: 'İlgili Değil'}

ID = 'İ.D.'

# Gönderen-Paketleyen: 5,8,9. maddeler (satır indeksleri 6,9,10) → İ.D.
GONDEREN_ID_SATIRLAR = {6, 9, 10}
# Geri kalanlar ✓
GONDEREN_TIK_SATIRLAR = {2, 3, 4, 5, 7, 8}

# Yükleyen kontrolleri: tüm satırlar ✓
YUKLEYEN_TIK_SATIRLAR = {2, 3, 4, 5, 6, 7, 8, 9, 10}

# Araç Türü Kamyon checkbox metni (şablondaki tam text'e göre)
ARAC_TURU_KAMYON = '[ ] Kamyon'


def _dup_element(el):
    """Bir OXML elementinin (ör. rPr alt elemanı) derin kopyasını döner."""
    import copy
    return copy.deepcopy(el)


def _write_cell(cell, text: str) -> None:
    """Hücrenin ilk paragrafını formatı koruyarak yazar."""
    p = cell.paragraphs[0] if cell.paragraphs else None
    if p is None:
        return
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ''
    else:
        p.add_run(text)


def _fill_checkbox(cell, secim: str) -> None:
    """
    Hücre içindeki [ ] Evet / [ ] Hayır / [ ] İlgili Değil satırlarından
    secim ile eşleşeni [X] olarak işaretler.
    """
    for p in cell.paragraphs:
        full = ''.join(r.text for r in p.runs) if p.runs else p.text
        if '[ ]' not in full:
            continue
        if secim in full:
            yeni = full.replace(f'[ ] {secim}', f'[X] {secim}', 1)
            if p.runs:
                p.runs[0].text = yeni
                for r in p.runs[1:]:
                    r.text = ''
            else:
                p.clear()
                p.add_run(yeni)


import base64

# 1x1 tamamen saydam PNG — logo yüklenmediğinde şablonda gömülü olan (varsa)
# eski/örnek logonun yerine konur; alan boş görünür, sayfa düzeni bozulmaz.
_SAYDAM_PIKSEL = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4XmP4//8/AwAI/AL+GwXmLwAAAABJRU5ErkJggg=="
)


def _logo_degistir(d: docx.Document, logo_bytes: Optional[bytes]) -> None:
    """Firma logosunu SOL ÜST BAŞLIK alanına (header tablosunun ilk hücresi)
    yerleştirir.

    ÖNEMLİ: Body'deki kamyon / tanker / konteyner çizimlerine ASLA dokunulmaz.
    Sadece header hedeflenir:
      1) Header'da zaten logo resmi varsa (şablonda gömülü örnek/başka firma
         logosu dahil) -> logo_bytes verilmişse onunla, verilmemişse saydam
         bir pikselle değiştirilir (görünmez olur, alan boş görünür).
      2) Header'da resim yoksa ve logo_bytes verilmemişse hiçbir şey yapılmaz.
    """
    import io as _io
    from docx.shared import Cm

    IMAGE_REL_TYPE = ('http://schemas.openxmlformats.org/officeDocument/'
                      '2006/relationships/image')

    icerik = logo_bytes if logo_bytes else _SAYDAM_PIKSEL

    for section in d.sections:
        header = section.header

        # 1) Header'da mevcut logo resmi varsa (boş bile olsa) değiştir/gizle
        try:
            mevcut = [r for r in header.part.rels.values()
                      if r.reltype == IMAGE_REL_TYPE]
        except AttributeError:
            mevcut = []
        if mevcut:
            for rel in mevcut:
                rel.target_part._blob = icerik
            return

        # 2) Header'da hiç resim yok — sadece gerçek bir logo verildiyse ekle
        if not logo_bytes:
            return

        if header.tables:
            hedef = header.tables[0].rows[0].cells[0]
            for p in hedef.paragraphs:
                for r in p.runs:
                    r.text = ''
            hedef.paragraphs[0].add_run().add_picture(
                _io.BytesIO(logo_bytes), width=Cm(3.2))
            return

        # 3) Tablo yoksa header paragrafına ekle
        p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        p.add_run().add_picture(_io.BytesIO(logo_bytes), width=Cm(3.2))
        return


def gonderim_dokumani_olustur(
    sablon_path: str | Path,
    cikti_path: str | Path,
    tarih: str = '',
    gonderici_firma: str = '',
    tasiyici_firma: str = '',
    plaka: str = '',
    tasima_evragi_no: str = '',
    gonderici_adi: str = '',
    sofor_adi: str = '',
    logo_bytes: Optional[bytes] = None,
    un_miktar_str: str = '',   # ör. "UN 3509 • 2300 kg, UN 3077 • 780 kg"
    kontroller_onayli: bool = True,
) -> Path:
    """
    Gönderim Kontrol Dökümanı şablonunu doldurup .docx olarak kaydeder.

    Args:
        sablon_path: Şablon .docx dosyasının yolu
        cikti_path: Çıktı .docx dosyasının yolu
        tarih: GG.AA.YYYY formatında tarih
        gonderici_firma: Gönderici/üretici firma unvanı (kullanıcı girer)
        tasiyici_firma: Taşıyıcı firma unvanı (export'tan gelir)
        plaka: Araç plaka numarası
        tasima_evragi_no: Taşıma numarası/numaraları (ör. E8433002, E8432994)
        gonderici_adi: Belgenin altındaki Gönderen adı soyadı
        sofor_adi: Taşıyıcı/Şoför adı soyadı
        logo_bytes: Firma logosu ham bytes (None ise değiştirilmez)
        kontroller_onayli: False ise "Evet" ve ✓ işaretleri basılmaz (elle doldurulur)
    """
    d = docx.Document(str(sablon_path))

    if len(d.tables) < 3:
        raise ValueError(f'Beklenmeyen şablon yapısı: {len(d.tables)} tablo var')

    # ---- Paragraf boşluklarını sıfırla (asıl taşma nedeni buydu) ----
    # Şablonun docDefaults'unda her paragraftan sonra 8pt (160 twips) otomatik
    # boşluk tanımlı (Word'ün standart varsayılanı). Belgede ~100 paragraf
    # olduğu için (özellikle 11 satırlı büyük onay tablosunda) bu boşluk
    # birikerek ciddi yer kaplıyor ve şablon zaten tam 1 sayfaya sığacak
    # şekilde tasarlandığından, aşağıda eklenen "Taşıma Evrağı No" satırı gibi
    # en ufak bir ekleme belgeyi 2. sayfaya taşırıyordu (üst/alt marjı
    # daraltmak işe yaramıyor çünkü sayfa başındaki başlık header'da yer
    # alıyor ve header kendi yüksekliğini zaten dayatıyor). Her paragrafın
    # before/after boşluğunu 0'a çekmek gerçek çözüm: belge her koşulda tek
    # sayfada kalır, görsel olarak fark edilmez.
    for p_el in d.element.body.iter(qn('w:p')):
        pPr = p_el.find(qn('w:pPr'))
        if pPr is None:
            pPr = OxmlElement('w:pPr')
            p_el.insert(0, pPr)
        spacing = pPr.find(qn('w:spacing'))
        if spacing is None:
            spacing = OxmlElement('w:spacing')
            pPr.append(spacing)
        spacing.set(qn('w:after'), '0')
        spacing.set(qn('w:before'), '0')

    # ---- Logo ----
    # logo_bytes verilmese bile çağrılır: şablonda gömülü eski/örnek logo
    # varsa saydam piksele çevrilip görünmez kılınır (bkz. _logo_degistir).
    _logo_degistir(d, logo_bytes)

    # ---- Table 0: Üst 3 checkbox (Evet/İlgili Değil/İlgili Değil) ----
    t0 = d.tables[0]
    for row_idx, secim in UST_SECIMLER.items():
        if row_idx < len(t0.rows) and (secim != 'Evet' or kontroller_onayli):
            _fill_checkbox(t0.rows[row_idx].cells[0], secim)

    # ---- Table 1: Tarih/Firma/Plaka bilgileri ----
    t1 = d.tables[1]
    bilgi_map = {
        0: tarih,           # Tarih
        1: gonderici_firma, # Gönderici Firma Unvanı
        2: tasiyici_firma,  # Taşıyıcı Firma Unvanı
    }
    for row_idx, deger in bilgi_map.items():
        if deger and row_idx < len(t1.rows):
            _write_cell(t1.rows[row_idx].cells[1], deger)

    # Satır 3: Araç Plaka No — yanına UN No + Miktar ekle
    if len(t1.rows) > 3:
        plaka_deger = plaka
        if un_miktar_str:
            plaka_deger = f"{plaka}   |   {un_miktar_str}"
        if plaka_deger:
            _write_cell(t1.rows[3].cells[1], plaka_deger)

    # Satır 4: Araç Türü — Kamyon seçili
    if len(t1.rows) > 4:
        arac_cell = t1.rows[4].cells[1]
        mevcut = ''.join(r.text for p in arac_cell.paragraphs for r in p.runs)
        if '[ ] Kamyon' in mevcut:
            yeni = mevcut.replace('[ ] Kamyon', '[X] Kamyon', 1)
            for p in arac_cell.paragraphs:
                for r in p.runs:
                    r.text = ''
            arac_cell.paragraphs[0].add_run(yeni)

    # ---- Table 2: Gönderen-Paketleyen / Yükleyen onay kutucukları ----
    t2 = d.tables[2]
    for row_idx in GONDEREN_TIK_SATIRLAR if kontroller_onayli else ():
        if row_idx < len(t2.rows):
            _write_cell(t2.rows[row_idx].cells[2], TIK)
    for row_idx in GONDEREN_ID_SATIRLAR:
        if row_idx < len(t2.rows):
            _write_cell(t2.rows[row_idx].cells[2], ID)
    for row_idx in YUKLEYEN_TIK_SATIRLAR if kontroller_onayli else ():
        if row_idx < len(t2.rows):
            _write_cell(t2.rows[row_idx].cells[5], TIK)

    # ---- Table 4: İmza tablosu (Gönderen/Şoför Kaşe İmza alanları) ----
    # Tablolarda "Gönderen" veya "Şoför" yazısı içeren hücreler ara
    # (ri == 0 && ci == 0 şartı çok spesifik olabilir, esnek arama yap)
    for ti in range(len(d.tables) - 1, -1, -1):
        t = d.tables[ti]
        for ri, row in enumerate(t.rows):
            for ci, cell in enumerate(row.cells):
                txt = cell.text.strip()
                
                # "Gönderen Kaşe İmza" veya benzeri yazı varsa
                if 'Gönderen' in txt and gonderici_adi:
                    # Hücredeki tüm paragrafları kontrol et
                    bulundu = False
                    for p in cell.paragraphs:
                        full = ''.join(r.text for r in p.runs)
                        if 'Gönderen' in full:
                            # İsim ekle
                            if p.runs:
                                # Son run'a ekle
                                last_run = p.runs[-1]
                                if ':' in last_run.text:
                                    # "Gönderen:" formatı varsa boşluk + ad
                                    last_run.text = last_run.text.rstrip() + f' {gonderici_adi}'
                                else:
                                    # Yoksa yeni run oluştur
                                    p.add_run(f' {gonderici_adi}')
                            else:
                                # Run yoksa paragraph'a ekle
                                p.add_run(f': {gonderici_adi}')
                            bulundu = True
                            break
                    
                    # Yan sütunda Şoför adı varsa onu da doldur
                    if sofor_adi and ci + 1 < len(row.cells):
                        sof_cell = row.cells[ci + 1]
                        sof_txt = sof_cell.text.strip()
                        if 'Şoför' in sof_txt or 'şoför' in sof_txt.lower():
                            for p in sof_cell.paragraphs:
                                full = ''.join(r.text for r in p.runs)
                                if 'Şoför' in full or 'şoför' in full.lower():
                                    if p.runs:
                                        last_run = p.runs[-1]
                                        if ':' in last_run.text:
                                            last_run.text = last_run.text.rstrip() + f' {sofor_adi}'
                                        else:
                                            p.add_run(f' {sofor_adi}')
                                    break
                    
                    if bulundu:
                        break

    # Taşıma Evrağı No'yu talimat tablosunun üstüne ekle (paragraf olarak)
    # veya Table 1'e ekstra satır olarak — burada Table 1'deki 5. satırı kullan
    # Şablonda Table 1 sadece 5 satır (0-4), Araç Türü 4. satır
    # Taşıma No'yu Araç Türü altında yeni satır olarak değil,
    # header/title alanına yazıyoruz (belge başlığı altında zaten var)
    # Bunun yerine: Table 1 satır 4 (Araç Türü) sonrasına programatik eklemek
    # karmaşık, bu yüzden talimat metnine (Table 3) ilk satır olarak ekliyoruz.
    # Daha temiz çözüm: Taşıma No'yu "Taşıma Evrağı Numarası" olarak
    # zaten var olan Table 1 Satır 4'e (değer hücresine) yazıyoruz
    # Ama Araç Türü checkbox'larını bozmamak için ayrı paragraf ekle
    if tasima_evragi_no and len(t1.rows) > 4:
        # Taşıma Evrağı No'yu talimat tabloya ekle.
        # ÖNEMLİ: Ayrı bir <w:p> (yeni paragraf) EKLEMİYORUZ; çünkü şablon
        # zaten tam 1 sayfaya sığacak şekilde tasarlanmış ve yeni bir paragraf
        # kendi varsayılan paragraf boşluğuyla (space before/after) belgeyi
        # 2. sayfaya taşırıyordu. Bunun yerine mevcut ilk paragrafın başına,
        # aynı paragraf içinde, mevcut metinle aynı font/boyutta bir satır
        # olarak (w:br ile) ekliyoruz — tek satırlık yükseklik dışında ekstra
        # boşluk oluşturmaz.
        if len(d.tables) >= 4:
            t3 = d.tables[3]
            if t3.rows:
                ilk_cell = t3.rows[0].cells[0]
                ilk_p = ilk_cell.paragraphs[0]
                # Mevcut ilk run'ın font özelliklerini (varsa) referans al
                ornek_run = ilk_p.runs[0] if ilk_p.runs else None

                r_no = OxmlElement('w:r')
                if ornek_run is not None and ornek_run._element.find(qn('w:rPr')) is not None:
                    rPr = OxmlElement('w:rPr')
                    for child in ornek_run._element.find(qn('w:rPr')):
                        rPr.append(_dup_element(child))
                    r_no.append(rPr)
                t_no = OxmlElement('w:t')
                t_no.set(qn('xml:space'), 'preserve')
                t_no.text = f'Taşıma Evrağı No: {tasima_evragi_no}'
                r_no.append(t_no)
                r_no.append(OxmlElement('w:br'))
                # w:pPr her zaman paragrafın ilk çocuğu olmalı (OOXML şeması);
                # bu yüzden index 0'a değil, mevcut ilk run'ın hemen önüne ekliyoruz.
                if ilk_p.runs:
                    ilk_p.runs[0]._element.addprevious(r_no)
                else:
                    ilk_p._p.append(r_no)

    cikti_path = Path(cikti_path)
    cikti_path.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(cikti_path))
    return cikti_path

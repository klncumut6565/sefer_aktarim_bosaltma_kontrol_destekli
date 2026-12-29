#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Atık gönderimlerini 1_Tasimacilik_Bilgi_Listesi formatında Excel'e yazar.

Sütun haritası (başlık satırı = 6, veri = 7+):
 1: Sıra No
 2: Taşıma Tarihi
 3: Taşımacı İşletme Unvanı
 4: Vergi Numarası           → boş (export'ta yok)
 5: Araç Plakası
 6: Taşıma Türü             → her zaman ADR-AMBALAJLI
 7: TMFB Geçerlilik Tarihi  → boş
 8: TMFB Numarası           → boş
 9: Tank/Ambalaj/Konteyner  → boş
10: Sertifika Geçerlilik    → boş
11: Yük Taşıma Birimi Muayene → boş
12: Basınçlı Kap Uygunluk   → İLGİLİ DEĞİL
13: Basınçlı Kap Muayene    → İLGİLİ DEĞİL
14: Taşıma Evrağı/İrsaliye  → Taşıma No(ları)
15: Muafiyet Kapsamında     → hesaplanır
16: SRC5 Belgeli Şoför      → boş
17: Atık Kodu               → atık kodları (virgülle ayrık)
18: UN No                   → UN numaraları (virgülle ayrık)
19: Yük Miktarı (KG)        → toplam kg
20: Kontrol Formunu Dolduran → kullanıcı adı (gonderici_adi)
"""
from __future__ import annotations

from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
import io

from export_islem import AtikGonderim, tarih_coz

# Sütun numaraları (1-based)
COL = {
    'sira_no': 1,
    'tarih': 2,
    'tasiyici': 3,
    'vergi_no': 4,
    'plaka': 5,
    'tasima_turu': 6,
    'tmfb_tarih': 7,
    'tmfb_no': 8,
    'sertifika_no': 9,
    'sertifika_tarih': 10,
    'muayene_tarih': 11,
    'basinc_uygun': 12,
    'basinc_muayene': 13,
    'evraki': 14,
    'muafiyet': 15,
    'src5': 16,
    'atik_kodu': 17,
    'un_no': 18,
    'miktar': 19,
    'dolduran': 20,
}

DATA_START_ROW = 6
ZEBRA_RENKLER = ['D9E1F2', 'FFFFFF']  # Mavi/Beyaz zebra


def _zebra_fill(renk_hex: str) -> PatternFill:
    return PatternFill(fill_type='solid', fgColor=renk_hex)


def _template_style(ws) -> dict:
    """Veri başlangıç satırının üzerindeki stil referansını alır."""
    stil = {}
    ref_row = DATA_START_ROW
    # Şablonda ilk veri satırının stilini oku
    for c in range(1, 21):
        cell = ws.cell(row=ref_row, column=c)
        stil[c] = {
            'font': copy(cell.font),
            'border': copy(cell.border),
            'alignment': copy(cell.alignment),
            'number_format': cell.number_format,
        }
    return stil


def _read_existing(ws) -> tuple[list[AtikGonderim], set[str], int]:
    """Mevcut veri satırlarını tüm hücreleriyle okur.

    Returns: (gonderimler, taşıma no kümesi, tanınmayan dolu satır sayısı)
    Satır, Taşıma Evrağı No dolu ya da Sıra No sayı ise veri satırıdır. Önceki
    çıktının imza bloğu yeniden üretildiği için atlanır.
    """
    gonderimler, tasima_nolar, taninmayan = [], set(), 0
    for row in range(DATA_START_ROW, ws.max_row + 1):
        hucreler = {c: (ws.cell(row=row, column=c).value, ws.cell(row=row, column=c).number_format)
                    for c in range(1, max(ws.max_column, len(COL)) + 1)}
        dolu = [v for v, _ in hucreler.values() if v not in (None, '')]
        if not dolu:
            continue
        evraki = str(hucreler[COL['evraki']][0] or '').strip()
        if not evraki and not isinstance(hucreler[COL['sira_no']][0], (int, float)):
            if not any(str(v).startswith(('HAZIRLAYAN', 'KONTROL EDEN', 'ONAYLAYAN')) for v in dolu):
                taninmayan += 1
            continue
        nolar = [n.strip() for n in evraki.split(',') if n.strip()]
        tasima_nolar.update(nolar)
        gonderimler.append(AtikGonderim(
            tarih=tarih_coz(hucreler[COL['tarih']][0]),
            tasiyici=str(hucreler[COL['tasiyici']][0] or ''),
            plaka=str(hucreler[COL['plaka']][0] or ''),
            alici='',
            tasima_nolari=nolar,
            mevcut_hucreler=hucreler,
        ))
    return gonderimler, tasima_nolar, taninmayan


def _rewrite(ws, gonderimler: list[AtikGonderim], stil: dict,
             gonderici_adi: str = '', logo_bytes: Optional[bytes] = None) -> None:
    """Tüm veri satırlarını siler ve gonderimler listesinden yeniden yazar."""
    # Veri alanını (eski imza bloğu dahil) tamamen temizle
    for alan in list(ws.merged_cells.ranges):
        if alan.min_row >= DATA_START_ROW:
            ws.unmerge_cells(str(alan))
    if ws.max_row >= DATA_START_ROW:
        ws.delete_rows(DATA_START_ROW, ws.max_row - DATA_START_ROW + 1)

    # Logo: şablonda önceden gömülü bir logo olabilir (örn. demo/örnek şablon).
    # Kullanıcı logo yüklemediyse bu eski logo kalmaya devam ederdi — bu yüzden
    # önce HER ZAMAN temizleniyor, sadece logo_bytes varsa yenisi ekleniyor.
    if hasattr(ws, '_images'):
        ws._images = []
    if logo_bytes:
        img = XLImage(io.BytesIO(logo_bytes))
        img.width = 140
        img.height = 70
        ws.add_image(img, 'A1')

    zebra_map = {}
    zebra_idx = 0
    for g in gonderimler:
        grup_key = g.tasima_nolari_str
        if grup_key not in zebra_map:
            zebra_map[grup_key] = ZEBRA_RENKLER[zebra_idx % len(ZEBRA_RENKLER)]
            zebra_idx += 1

    for sira, g in enumerate(gonderimler, start=1):
        row = DATA_START_ROW + sira - 1
        fill = _zebra_fill(zebra_map[g.tasima_nolari_str])

        degerler = {
            COL['sira_no']: sira,
            COL['tarih']: g.tarih,
            COL['tasiyici']: g.tasiyici,
            COL['vergi_no']: None,
            COL['plaka']: g.plaka,
            COL['tasima_turu']: 'ADR-AMBALAJLI',
            COL['tmfb_tarih']: None,
            COL['tmfb_no']: None,
            COL['sertifika_no']: None,
            COL['sertifika_tarih']: None,
            COL['muayene_tarih']: None,
            COL['basinc_uygun']: 'İLGİLİ DEĞİL',
            COL['basinc_muayene']: 'İLGİLİ DEĞİL',
            COL['evraki']: g.tasima_nolari_str,
            COL['muafiyet']: g.muafiyet,
            COL['src5']: None,
            COL['atik_kodu']: g.atik_kodlari_str,
            COL['un_no']: g.un_nolar_str,
            COL['miktar']: g.miktar_kg,
            COL['dolduran']: gonderici_adi,
        }
        if g.mevcut_hucreler:
            # Listede zaten olan satır: elle girilenler dahil aynen korunur
            degerler = {c: v for c, (v, _) in g.mevcut_hucreler.items()}
            degerler[COL['sira_no']] = sira

        for col, deger in degerler.items():
            cell = ws.cell(row=row, column=col, value=deger)
            if col in stil:
                s = stil[col]
                if s['font']:
                    cell.font = copy(s['font'])
                if s['border']:
                    cell.border = copy(s['border'])
                if s['alignment']:
                    # Alignment'ı kopyala ve text wrap ekle
                    alignment_copy = copy(s['alignment'])
                    alignment_copy.wrap_text = True
                    cell.alignment = alignment_copy
                else:
                    # Stil yoksa yeni alignment oluştur
                    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                if s['number_format']:
                    cell.number_format = s['number_format']
            else:
                # Stil yoksa wrap_text'i ayarla
                cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            
            # Tarih sütunu: Format belirt (dd.mm.yyyy — sadece tarih, saat yok)
            if col == COL['tarih'] and isinstance(deger, datetime):
                cell.number_format = 'dd.mm.yyyy'
            # Taşıma No: Text format (scientific notation'a dönüşmesin)
            elif col == COL['evraki']:
                cell.number_format = "@"
            
            if g.mevcut_hucreler and col != COL['sira_no']:
                cell.number_format = g.mevcut_hucreler[col][1]

            cell.fill = fill

        ws.row_dimensions[row].height = 45


def process_export(
    sablon_excel_path: str | Path,
    gonderimler: list[AtikGonderim],
    cikti_path: str | Path,
    gonderici_adi: str = '',
    logo_bytes: Optional[bytes] = None,
    log_cb=None,
    yeni_liste: bool = False,
) -> dict:
    """
    Gönderim verilerini Excel şablonuna yazar.

    yeni_liste: True ise (kullanıcı "Yeni Liste Oluştur" modunu seçtiyse) şablonda
    zaten var olabilecek satırlar (ör. boş şablona yanlışlıkla kalmış örnek/eski
    veri) hiç okunmaz — çıktı SADECE bu çağrıda verilen `gonderimler` verisini içerir.
    False ise (mevcut listeyi güncelleme) şablondaki satırlar okunup korunur.

    Returns:
        {'eklenen': int, 'atlanan': int, 'toplam': int,
         'yeni_gruplar': list[AtikGonderim], 'uyarilar': list[str]}
    """
    def emit(msg):
        if log_cb:
            log_cb(msg)

    wb = openpyxl.load_workbook(str(sablon_excel_path))
    ws = wb.active
    stil = _template_style(ws)
    mevcut_gonderimler, mevcut_tasima_nolar = [], set()
    if not yeni_liste:
        mevcut_gonderimler, mevcut_tasima_nolar, taninmayan = _read_existing(ws)
        if taninmayan:
            emit(f'  ⚠ Mevcut listede sıra no ve taşıma no içermeyen {taninmayan} satır aktarılmadı.')

    yeni, uyarilar = [], []
    atlanan = 0
    for g in gonderimler:
        cakisan = [no for no in g.tasima_nolari if no in mevcut_tasima_nolar]
        if len(cakisan) == len(g.tasima_nolari):
            emit(f'  ⚠ {g.tasima_nolari_str} zaten mevcut, atlandı.')
            atlanan += 1
            continue
        if cakisan:
            # Yalnızca listede olmayan taşımalar eklenir
            mevcut_nolar = ', '.join(cakisan)
            g = g.kalan(mevcut_tasima_nolar)
            emit(f'  ⚠ {mevcut_nolar} zaten mevcut, grubun kalanı ekleniyor.')
            for m in mevcut_gonderimler:
                eski = str(m.mevcut_hucreler[COL['muafiyet']][0] or '')
                if set(m.tasima_nolari) & set(cakisan) and eski != g.muafiyet:
                    uyarilar.append(
                        f"{m.tasima_nolari_str}: listede muafiyet '{eski}', ancak aynı araca "
                        f"{g.tasima_nolari_str} eklenince sonuç '{g.muafiyet}'. Eski satırı kontrol edin.")
        yeni.append(g)
        emit(f'  ✓ {g.tasima_nolari_str} — {g.tarih_str} / {g.plaka} ({g.miktar_kg:.0f} kg)')

    tum = sorted(mevcut_gonderimler + yeni, key=lambda g: g.tarih or datetime.min)
    _rewrite(ws, tum, stil, gonderici_adi=gonderici_adi, logo_bytes=logo_bytes)

    # ---- İmza Bölümü (Hazırlayan, Kontrol Eden, Onaylayan) ----
    # Veri sonrasından 2 satır boşluk bırakarak imza satırlarını ekle
    signature_row = DATA_START_ROW + len(tum) + 2
    
    # C, J, P sütunlarına (3, 10, 16) imza bilgileri ekle
    # Row 0: Başlıklar (HAZIRLAYAN, KONTROL EDEN, ONAYLAYAN)
    sig_labels = {
        3: f'HAZIRLAYAN\n{gonderici_adi or "_______________"}\nAdı Soyadı / İmza',
        10: 'KONTROL EDEN\nYakup ATAŞ\nTehlikeli Madde Güvenlik Danışmanı Koordinatörü',
        16: 'ONAYLAYAN\nSorumlu Kişi\nAdı Soyadı / İmza',
    }
    
    for col_num, label_text in sig_labels.items():
        cell = ws.cell(row=signature_row, column=col_num, value=label_text)
        cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
        if col_num == 10:  # KONTROL EDEN — kalın yazı
            cell.font = Font(bold=True, size=10)
    
    ws.row_dimensions[signature_row].height = 60

    cikti_path = Path(cikti_path)
    cikti_path.parent.mkdir(parents=True, exist_ok=True)
    
    try:
        wb.save(str(cikti_path))
        emit(f'✅ Excel kaydedildi → {cikti_path.name} ({len(yeni)} yeni, {len(tum)} toplam)')
    except Exception as e:
        emit(f'❌ HATA: Excel kaydedilemedi: {e}')
        raise
    
    return {'eklenen': len(yeni), 'atlanan': atlanan, 'toplam': len(tum),
            'yeni_gruplar': yeni, 'uyarilar': uyarilar}

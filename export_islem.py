#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Export XLS (atık gönderimleri) işleme modülü.

Yükleme Noktası bazlı UETS export dosyasını okur, satırları işler ve
Taşımacılık Bilgi Listesi Excel çıktısı + Gönderim Kontrol Formu (PDF) için
hazır veri yapısına dönüştürür.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd

# ---------------------------------------------------------------------------
# Atık kodu → ADR bilgileri tablosu
# ---------------------------------------------------------------------------
# Kaynak: TMGD Yönetim Sistemi canlı veritabanı (2026-12-29)
#   UN no      → atik_kodlari_katalogu
#   Diğerleri  → adr_un_numbers (ADR Tablo A)
# Katalogda PG seçilmemiş ve Tablo A'da birden çok PG varsa en son kullanılan
# katı kategori korunur. tasimaKategorisi None: Tablo A'da kategori yok, muafiyet
# "KONTROL ET" çıkar. Tutarlılık testi: tests/tablo_a.json
# Bilinmeyen kodlar için _atik_adr_bul() None döndürür.
ATIK_ADR: dict[str, dict] = {
    "10 01 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 01 09*": {"un_no": "2796", "sinif": "8", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "AKÜ SUYU, ASİTLİ"},
    "10 01 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 01 14*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 01 16*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 01 18*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 01 20*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 01 22*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 02 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 02 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 02 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 15*": {"un_no": "3543", "sinif": "4.3", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, SU İLE TEMAS ETTİĞİNDE ALEVLENEBİLİR GAZLAR AÇIĞA ÇIKARAN MADDE İÇEREN, B.B.B."},
    "10 03 17*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "10 03 19*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 21*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 23*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 25*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 27*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 03 29*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 04 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 04 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 04 03*": {"un_no": "1573", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "KALSİYUM ARSENAT"},
    "10 04 04*": {"un_no": "1562", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ARSENİK TOZU"},
    "10 04 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 04 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 04 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 04 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 05 03*": {"un_no": "1562", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ARSENİK TOZU"},
    "10 05 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 05 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 05 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 05 10*": {"un_no": "2813", "sinif": "4.3", "pg": "III", "tasimaKategorisi": 0, "sevkiyat_adi": "SU İLE TEPKİMEYE GİREN, KATI, B.B.B."},
    "10 06 03*": {"un_no": "1562", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ARSENİK TOZU"},
    "10 06 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 06 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 06 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 07 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 08 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 08 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 08 12*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 08 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 08 17*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 08 19*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 09 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 09 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 09 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 09 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 09 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 09 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 10 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 10 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 10 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 10 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 10 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 10 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 11 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 11 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 11 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 11 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 11 17*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 11 19*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 12 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 12 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 13 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 13 12*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "10 14 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 01 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 01 06*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "11 01 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "11 01 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 01 09*": {"un_no": "3264", "sinif": "8", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "AŞINDIRICI SIVI, ASİDİK, İNORGANİK, B.B.B."},
    "11 01 11*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "11 01 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 01 15*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "11 01 16*": {"un_no": "1286", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ÇAM SAKIZI YAĞI"},
    "11 01 98*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 02 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 02 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 02 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 03 01*": {"un_no": "3243", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ZEHİRLİ SIVI İÇEREN KATILAR, B.B.B."},
    "11 03 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 05 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "11 05 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "12 01 06*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 01 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 01 08*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 01 09*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 01 10*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 01 12*": {"un_no": "1223", "sinif": "3", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "KEROSEN"},
    "12 01 14*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "12 01 16*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "12 01 18*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "12 01 19*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 01 20*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "12 03 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "12 03 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "13 01 01*": {"un_no": "2315", "sinif": "9", "pg": "II", "tasimaKategorisi": 0, "sevkiyat_adi": "POLİKLORİNLENMİŞ BİFENİLLER, SIVI"},
    "13 01 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 01 05*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 01 09*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 01 10*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 01 11*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 01 12*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 01 13*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 02 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 02 05*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 02 06*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 02 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 02 08*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 03 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 03 06*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 03 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 03 08*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 03 09*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 03 10*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 04 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 04 02*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 04 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 05 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "13 05 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "13 05 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "13 05 06*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 05 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 05 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "13 07 01*": {"un_no": "1202", "sinif": "3", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "DİZEL YAKIT"},
    "13 07 02*": {"un_no": "1203", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "BENZİN"},
    "13 07 03*": {"un_no": "1993", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR SIVI, B.B.B."},
    "13 08 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "13 08 02*": {"un_no": "1202", "sinif": "3", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "DİZEL YAKIT"},
    "13 08 99*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "14 06 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "14 06 02*": {"un_no": "1993", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR SIVI, B.B.B."},
    "14 06 03*": {"un_no": "1993", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR SIVI, B.B.B."},
    "14 06 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "14 06 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "15 01 10*": {"un_no": "3509", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "AMBALAJLAR, ISKARTA, BOŞ, TEMİZLENMEMİŞ"},
    "15 01 11*": {"un_no": "1950", "sinif": "2", "pg": "-", "tasimaKategorisi": 1, "sevkiyat_adi": "AEROSOLLER"},
    "15 02 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 01 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 01 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 01 08*": {"un_no": "3506", "sinif": "8", "pg": "-", "tasimaKategorisi": 3, "sevkiyat_adi": "CİVA, ÜRETİLMİŞ NESNELER İÇİNDE"},
    "16 01 09*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "16 01 10*": {"un_no": "3268", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "EMNİYET CİHAZLARI, elektrikle çalışan"},
    "16 01 11*": {"un_no": "3363", "sinif": "9", "pg": "-", "tasimaKategorisi": None, "sevkiyat_adi": "NESNELER İÇİNDE TEHLİKELİ MALLAR"},
    "16 01 13*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "16 01 14*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "16 01 21*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "16 02 09*": {"un_no": "3432", "sinif": "9", "pg": "II", "tasimaKategorisi": 0, "sevkiyat_adi": "POLİKLORLU BİFENİLLER, KATI"},
    "16 02 10*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "16 02 11*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "16 02 12*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "16 02 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 02 15*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "16 03 03*": {"un_no": "3178", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR KATI, İNORGANİK, B.B.B."},
    "16 03 05*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "16 03 07*": {"un_no": "2809", "sinif": "8", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "CIVA"},
    "16 04 01*": {"un_no": "0353", "sinif": "1", "pg": "-", "tasimaKategorisi": 2, "sevkiyat_adi": "NESNELER, PATLAYICI, B.B.B."},
    "16 04 02*": {"un_no": "0353", "sinif": "1", "pg": "-", "tasimaKategorisi": 2, "sevkiyat_adi": "NESNELER, PATLAYICI, B.B.B."},
    "16 04 03*": {"un_no": "0353", "sinif": "1", "pg": "-", "tasimaKategorisi": 2, "sevkiyat_adi": "NESNELER, PATLAYICI, B.B.B."},
    "16 05 04*": {"un_no": "3538", "sinif": "2", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, ALEVLENEBİLİR OLMAYAN, ZEHİRLİ OLMAYAN GAZ İÇEREN, B.B.B."},
    "16 05 06*": {"un_no": "2811", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ZEHİRLİ KATI, ORGANİK, B.B.B."},
    "16 05 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 05 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 06 01*": {"un_no": "2794", "sinif": "8", "pg": "-", "tasimaKategorisi": 3, "sevkiyat_adi": "AKÜLER, SULU, ASİT DOLDURULMUŞ"},
    "16 06 02*": {"un_no": "2795", "sinif": "8", "pg": "-", "tasimaKategorisi": 3, "sevkiyat_adi": "AKÜLER, SULU, ALKALİ DOLDURULMUŞ"},
    "16 06 03*": {"un_no": "3506", "sinif": "8", "pg": "-", "tasimaKategorisi": 3, "sevkiyat_adi": "CİVA, ÜRETİLMİŞ NESNELER İÇİNDE"},
    "16 06 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 07 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 07 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 08 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 08 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 08 06*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "16 08 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 09 01*": {"un_no": "1482", "sinif": "5.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "PERMANGANATLAR, İNORGANİK, B.B.B."},
    "16 09 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 09 03*": {"un_no": "2984", "sinif": "5.1", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "HİDROJEN PEROKSİT, SULU ÇÖZELTİ"},
    "16 09 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 10 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "16 10 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "16 11 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 11 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "16 11 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 01 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 02 04*": {"un_no": "3175", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "KATILAR, ALEVLENEBİLİR SIVI, B.B.B. İÇEREN"},
    "17 03 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "17 03 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "17 04 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 04 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 05 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 05 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 05 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 06 01*": {"un_no": "2590", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ASBEST, KRİZOTİL"},
    "17 06 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 06 05*": {"un_no": "2590", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ASBEST, KRİZOTİL"},
    "17 08 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 09 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "17 09 02*": {"un_no": "3432", "sinif": "9", "pg": "II", "tasimaKategorisi": 0, "sevkiyat_adi": "POLİKLORLU BİFENİLLER, KATI"},
    "17 09 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "18 01 03*": {"un_no": "3291", "sinif": "6.2", "pg": "-", "tasimaKategorisi": 2, "sevkiyat_adi": "KLİNİK ATIK, TANIMLANMAMIŞ, B.B.B."},
    "18 01 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "18 01 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "18 01 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "18 02 02*": {"un_no": "3291", "sinif": "6.2", "pg": "-", "tasimaKategorisi": 2, "sevkiyat_adi": "KLİNİK ATIK, TANIMLANMAMIŞ, B.B.B."},
    "18 02 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "18 02 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 01 17*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 02 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 02 05*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "19 02 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "19 02 08*": {"un_no": "1993", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR SIVI, B.B.B."},
    "19 02 09*": {"un_no": "1325", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR KATI, ORGANİK, B.B.B."},
    "19 02 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 03 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 03 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 03 08*": {"un_no": "2025", "sinif": "6.1", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "CIVA BİLEŞİĞİ, KATI, B.B.B."},
    "19 04 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 04 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 07 02*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "19 08 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 08 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "19 08 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 08 10*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "19 08 11*": {"un_no": "1325", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR KATI, ORGANİK, B.B.B."},
    "19 08 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 10 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 10 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 11 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 11 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 11 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "19 11 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 11 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 11 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 12 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 12 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 13 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 13 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 13 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "19 13 07*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "20 01 13*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "20 01 14*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "20 01 15*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "20 01 17*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "20 01 19*": {"un_no": "2588", "sinif": "6.1", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "PESTİSİT, KATI, ZEHİRLİ, B.B.B."},
    "20 01 21*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "20 01 23*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "20 01 26*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "20 01 27*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "20 01 29*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "20 01 31*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "20 01 33*": {"un_no": "3480", "sinif": "9", "pg": "-", "tasimaKategorisi": 2, "sevkiyat_adi": "LİTYUM İYON BATARYALAR"},
    "20 01 35*": {"un_no": "3548", "sinif": "9", "pg": "-", "tasimaKategorisi": 4, "sevkiyat_adi": "NESNELER, MUHTELİF TEHLİKELİ MALLAR İÇEREN, B.B.B."},
    "20 01 37*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 03 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 03 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 03 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 03 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 04 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 05 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "01 05 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "02 01 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "03 01 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "03 02 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "03 02 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "03 02 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "03 02 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "03 02 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "04 01 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "04 02 14*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "04 02 16*": {"un_no": "1263", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "BOYA"},
    "04 02 19*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 12*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 01 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 06 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 06 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "05 07 01*": {"un_no": "2025", "sinif": "6.1", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "CIVA BİLEŞİĞİ, KATI, B.B.B."},
    "06 01 01*": {"un_no": "1830", "sinif": "8", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "SÜLFÜRİK ASİT"},
    "06 01 02*": {"un_no": "1789", "sinif": "8", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "HİDROKLORİK ASİT"},
    "06 01 03*": {"un_no": "1790", "sinif": "8", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "HİDROFLORİK ASİT"},
    "06 01 04*": {"un_no": "1805", "sinif": "8", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "FOSFORİK ASİT, ÇÖZELTİ"},
    "06 01 05*": {"un_no": "2031", "sinif": "8", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "NİTRİK ASİT"},
    "06 01 06*": {"un_no": "3264", "sinif": "8", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "AŞINDIRICI SIVI, ASİDİK, İNORGANİK, B.B.B."},
    "06 02 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 02 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 02 04*": {"un_no": "1813", "sinif": "8", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "POTASYUM HİDROKSİT, KATI"},
    "06 02 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 03 11*": {"un_no": "1588", "sinif": "6.1", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "SİYANÜRLER, İNORGANİK, KATI, B.B.B."},
    "06 03 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 03 15*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 04 03*": {"un_no": "1557", "sinif": "6.1", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "ARSENİK BİLEŞİĞİ, KATI, B.B.B., inorganik"},
    "06 04 04*": {"un_no": "2025", "sinif": "6.1", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "CIVA BİLEŞİĞİ, KATI, B.B.B."},
    "06 04 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 05 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 06 02*": {"un_no": "1350", "sinif": "4.1", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "KÜKÜRT"},
    "06 07 01*": {"un_no": "2212", "sinif": "9", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ASBEST, AMFİBOL"},
    "06 07 02*": {"un_no": "1362", "sinif": "4.2", "pg": "III", "tasimaKategorisi": 4, "sevkiyat_adi": "KARBON, AKTİF"},
    "06 07 03*": {"un_no": "1564", "sinif": "6.1", "pg": "III", "tasimaKategorisi": 2, "sevkiyat_adi": "BARYUM BİLEŞİĞİ, B.B.B."},
    "06 07 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "06 08 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 09 03*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 10 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 13 01*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 13 02*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 13 04*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "06 13 05*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 01 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 01 03*": {"un_no": "1993", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR SIVI, B.B.B."},
    "07 01 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 01 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 01 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 01 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 01 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 01 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 02 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 02 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 02 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 14*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 02 16*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 03 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 03 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 03 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 03 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 03 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 03 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 03 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 03 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 04 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 04 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 04 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 04 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 04 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 04 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 04 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 04 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 04 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 05 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 05 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 05 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 05 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 05 08*": {"un_no": "3249", "sinif": "6.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "İLAÇ, KATI, ZEHİRLİ, B.B.B."},
    "07 05 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 05 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 05 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 05 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 06 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 06 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 06 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 06 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 06 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 06 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 06 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 06 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 07 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 07 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 07 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "07 07 07*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 07 08*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 07 09*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 07 10*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "07 07 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "08 01 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "08 01 13*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "08 01 15*": {"un_no": "3175", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "KATILAR, ALEVLENEBİLİR SIVI, B.B.B. İÇEREN"},
    "08 01 17*": {"un_no": "3175", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "KATILAR, ALEVLENEBİLİR SIVI, B.B.B. İÇEREN"},
    "08 01 19*": {"un_no": "1263", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "BOYA"},
    "08 01 21*": {"un_no": "1263", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "BOYA"},
    "08 03 12*": {"un_no": "1210", "sinif": "3", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "MATBAA MÜREKKEBİ, alevlenebilir"},
    "08 03 14*": {"un_no": "1210", "sinif": "3", "pg": "I", "tasimaKategorisi": 1, "sevkiyat_adi": "MATBAA MÜREKKEBİ, alevlenebilir"},
    "08 03 16*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "08 03 17*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "08 03 19*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "08 04 09*": {"un_no": "3175", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "KATILAR, ALEVLENEBİLİR SIVI, B.B.B. İÇEREN"},
    "08 04 11*": {"un_no": "1133", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "YAPIŞTIRICILAR, alevlenebilir sıvı içeren"},
    "08 04 13*": {"un_no": "3175", "sinif": "4.1", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "KATILAR, ALEVLENEBİLİR SIVI, B.B.B. İÇEREN"},
    "08 04 15*": {"un_no": "1993", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ALEVLENEBİLİR SIVI, B.B.B."},
    "08 04 17*": {"un_no": "1286", "sinif": "3", "pg": "II", "tasimaKategorisi": 2, "sevkiyat_adi": "ÇAM SAKIZI YAĞI"},
    "08 05 01*": {"un_no": "2206", "sinif": "6.1", "pg": "III", "tasimaKategorisi": 2, "sevkiyat_adi": "İZOSİYANATLAR, ZEHİRLİ, B.B.B."},
    "09 01 01*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "09 01 02*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "09 01 03*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "09 01 04*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "09 01 05*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
    "09 01 06*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "09 01 11*": {"un_no": "3077", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, KATI, B.B.B."},
    "09 01 13*": {"un_no": "3082", "sinif": "9", "pg": "III", "tasimaKategorisi": 3, "sevkiyat_adi": "ÇEVREYE ZARARLI MADDE, SIVI, B.B.B."},
}
# Farklı yazımları tek biçime getir (ör. "080111", "08.01.11*" → "08 01 11*")
def _normalize_atik_kodu(kod: str) -> str:
    """'080111', '080111*', '08.01.11*', '80111' → '08 01 11*' formatına çevirir.

    Yıldız (tehlikeli atık) yalnızca dosyada varsa ya da kod ATIK_ADR
    tablosundaysa yazılır; tehlikesiz '15 01 01' yıldızsız kalır.
    """
    kod = str(kod).strip()
    if re.fullmatch(r'[\d\s.\-]+\*?', kod):
        rakam = re.sub(r'\D', '', kod)
        if len(rakam) == 5:          # Excel baştaki sıfırı düşürmüş
            rakam = '0' + rakam
        if len(rakam) == 6:
            sade = f"{rakam[:2]} {rakam[2:4]} {rakam[4:]}"
            return sade + '*' if kod.endswith('*') or sade + '*' in ATIK_ADR else sade
    return kod


def _atik_adr_bul(atik_kodu: str) -> Optional[dict]:
    """Atık kodundan ADR bilgilerini döndürür. Bulunamazsa None."""
    norm = _normalize_atik_kodu(atik_kodu)
    return ATIK_ADR.get(norm)


# ---------------------------------------------------------------------------
# Firma adı temizleme
# ---------------------------------------------------------------------------
def _temizle_firma(ham: str) -> str:
    """
    'ATA-34-243 - EKOLOJİK ENERJİ ANONİM ŞİRKETİ' → 'EKOLOJİK ENERJİ ANONİM ŞİRKETİ'
    '111838 - EKOLOJİK ENERJİ A.Ş. ÇORLU ŞUBESİ (ÇKN: 227661262)' → 'EKOLOJİK ENERJİ A.Ş. ÇORLU ŞUBESİ'
    """
    if not ham or str(ham).strip() == 'nan':
        return ''
    ham = str(ham).strip()
    # Baştaki kod kısmını at: "ATA-XX-XXX - " veya "XXXXXX - ".
    # Kod en az bir rakam içermeli; "E-KİM KİMYA" gibi tireli unvanlar korunur.
    ham = re.sub(r'^(?:(?=[A-Z\-]*\d)[A-Z0-9\-]+\s+-\s*|\d{4,}\s*-\s*)', '', ham)
    # Sondaki ÇKN parantezi at: "(ÇKN: ...)"
    ham = re.sub(r'\s*\(ÇKN\s*:.*?\)\s*$', '', ham, flags=re.IGNORECASE)
    return ham.strip()


# ---------------------------------------------------------------------------
# Miktar ve tarih ayrıştırma
# ---------------------------------------------------------------------------
def sayi_coz(metin: str) -> float:
    """Türkçe/İngilizce yazılmış sayıyı çözer; çözülemezse ValueError.

    '6.620' → 6620 | '1.040,5' → 1040.5 | '12.500.000' → 12500000
    '1250.50' → 1250.5 | '12,5' → 12.5
    """
    s = re.sub(r'\s', '', str(metin))
    if '.' in s and ',' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif re.fullmatch(r'\d{1,3}(\.\d{3})+', s):
        s = s.replace('.', '')          # Türkçe binlik ayracı
    else:
        s = s.replace(',', '.')
    if not re.fullmatch(r'\d+(\.\d+)?', s):
        raise ValueError(f"Sayı okunamadı: {metin!r}")
    return float(s)


def _parse_miktar(deger) -> float:
    """Miktarı kg olarak döner. Boş hücre 0 döner, okunamayan değer ValueError verir."""
    if deger is None or str(deger).strip() in ('', 'nan'):
        return 0.0
    return sayi_coz(deger)


def tarih_coz(ham) -> Optional[datetime]:
    """Hücre değerini tarihe çevirir. Metin tarihler GÜN.AY.YIL kabul edilir.

    datetime, ISO metin, 'GG.AA.YYYY [SS:DD]' ve Excel seri numarasını tanır.
    Çözülemezse None döner (NaT asla dönmez).
    """
    if ham is None or str(ham).strip() in ('', 'nan', 'NaT', 'None'):
        return None
    if isinstance(ham, datetime):
        return ham
    s = str(ham).strip()
    try:
        if re.fullmatch(r'\d+(\.\d+)?', s):
            seri = float(s)
            if not 1 <= seri < 100000:
                return None
            sonuc = pd.Timestamp('1899-12-30') + pd.to_timedelta(seri, unit='D')
        elif re.match(r'\d{4}-', s):
            sonuc = pd.to_datetime(s)
        else:
            sonuc = pd.to_datetime(s, dayfirst=True)
    except (ValueError, OverflowError):
        return None
    return None if pd.isna(sonuc) else sonuc.round('s').to_pydatetime()


# ---------------------------------------------------------------------------
# ADR 1.1.3.6 Muafiyet Hesaplama (Puan Sistemi)
# ---------------------------------------------------------------------------
TC_PUANLARI = {1: 50, 2: 3, 3: 1, 4: 0}
MAX_PUAN = 1000
KONTROL_ET = 'KONTROL ET'     # Veri eksik, muafiyet kararı verilemiyor


def _1136_puan_hesapla(satirlar: list[dict]) -> tuple[float, bool]:
    """
    ADR 1.1.3.6 miktar muafiyeti — puan sistemi.
    Her kalem kendi miktarı ve taşıma kategorisiyle ayrı ayrı değerlendirilir.
    TC 0 → muafiyet yok, TC 4 → 0 puan (sınırsız), TC 1/2/3 → miktar × çarpan.
    Toplam ≤ 1000 ve TC 0 kalem yoksa muafiyet EVET.
    Kategorisi bilinmeyen kalemler puana katılmaz (bkz. _muafiyet_metni).
    """
    toplam = sum(s['miktar'] * TC_PUANLARI.get(s.get('tasima_kategorisi'), 0)
                 for s in satirlar)
    kategori_0 = any(s.get('tasima_kategorisi') == 0 for s in satirlar)
    return toplam, toplam <= MAX_PUAN and not kategori_0


def _muafiyet_metni(satirlar: list[dict]) -> str:
    """Grubun muafiyet metni: EVET / HAYIR, veri eksikse KONTROL ET."""
    _, muaf = _1136_puan_hesapla(satirlar)
    if not muaf:
        return 'HAYIR'
    if any(s.get('tasima_kategorisi') is None or s['miktar'] <= 0 for s in satirlar):
        return KONTROL_ET
    return 'EVET'


# ---------------------------------------------------------------------------
# Veri modeli
# ---------------------------------------------------------------------------
@dataclass
class AtikGonderim:
    """Tek bir grubun (Tarih+Plaka+Taşıyıcı) işlenmiş verisi."""
    tarih: datetime
    tasiyici: str                    # Temizlenmiş taşıyıcı firma adı
    plaka: str
    alici: str                       # Temizlenmiş alıcı firma adı (GİDEN için; GELEN'de boş kalıp UI'dan doldurulur)
    gonderen: str = ''               # Temizlenmiş gönderen/üretici firma adı (GELEN için)
    # Aşağıdakiler birden fazla atık kodu olabilir (virgülle birleştirilir)
    atik_kodlari: list[str] = field(default_factory=list)   # ['08 01 11*', '15 01 10*']
    tasima_nolari: list[str] = field(default_factory=list)  # ['E8433002', 'E8432994']
    un_nolar: list[str] = field(default_factory=list)
    miktar_kg: float = 0.0
    tasima_kategorisi: Optional[int] = 3   # En kısıtlı kategori (bilinmiyorsa None)

    # Hesaplanan alanlar
    @property
    def tarih_str(self) -> str:
        return self.tarih.strftime('%d.%m.%Y') if self.tarih else ''

    @property
    def atik_kodlari_str(self) -> str:
        return ', '.join(self.atik_kodlari)

    @property
    def tasima_nolari_str(self) -> str:
        return ', '.join(self.tasima_nolari)

    @property
    def un_nolar_str(self) -> str:
        unique = list(dict.fromkeys(self.un_nolar))  # sıra koruyarak deduplicate
        return ', '.join(f'UN {u}' for u in unique)

    @property
    def urun_adlari_str(self) -> str:
        """ADR sevkiyat adlarının (Ürün Adı) tekrarsız, virgülle ayrık listesi."""
        seen, adlar = set(), []
        for s in self._satirlar:
            ad = s.get('urun_adi', '')
            if ad and ad not in seen:
                seen.add(ad)
                adlar.append(ad)
        return ', '.join(adlar)

    # Ham satirlar (puan hesabı için saklanır)
    _satirlar: list = field(default_factory=list)
    # Güncellenen Excel'den okunan satırın hücreleri: sütun → (değer, sayı biçimi).
    # Doluysa satır yeniden hesaplanmaz, olduğu gibi geri yazılır.
    mevcut_hucreler: Optional[dict] = None
    # Grubun bir kısmı listede zaten varsa, aracın TAMAMI için hesaplanmış metin
    arac_muafiyeti: str = ''

    @property
    def muafiyet(self) -> str:
        if self.arac_muafiyeti:
            return self.arac_muafiyeti
        return _muafiyet_metni(self._satirlar or [{
            'miktar': self.miktar_kg, 'tasima_kategorisi': self.tasima_kategorisi}])

    @property
    def un_miktar_str(self) -> str:
        """Kontrol formunun Plaka satırına yazılacak 'UN 3509 • 2300 kg' formatı."""
        if not self._satirlar:
            return f"UN {', '.join(self.un_nolar)} • {self.miktar_kg:.0f} kg" if self.un_nolar else ''
        parcalar = []
        for s in self._satirlar:
            un = s.get('un_no', '')
            mik = s.get('miktar', 0)
            if un:
                parcalar.append(f"UN {un} • {mik:.0f} kg")
        return ', '.join(parcalar)

    @property
    def dosya_adi_parcasi(self) -> str:
        """Gönderim Kontrol Formu dosya adı için güvenli parça."""
        tarih = self.tarih.strftime('%Y%m%d') if self.tarih else 'bilinmeyen'
        plaka = re.sub(r'[^\w]', '', self.plaka)
        no = re.sub(r'[^\w]', '', self.tasima_nolari[0]) if self.tasima_nolari else ''
        return f'{tarih}_{plaka}_{no}'      # no: aynı gün/plakadaki gruplar çakışmasın

    def kalan(self, mevcut_nolar: set[str]) -> 'AtikGonderim':
        """Listede zaten olan taşıma no'ları çıkarılmış grubu döner.

        Muafiyet ADR 1.1.3.6'ya göre aracın toplamına bağlı olduğundan,
        çıkarılan satırlar dahil tüm grubun sonucu korunur.
        """
        yeni = _grup_olustur([s for s in self._satirlar if s['tasima_no'] not in mevcut_nolar])
        yeni.arac_muafiyeti = self.muafiyet
        return yeni


# ---------------------------------------------------------------------------
# Ana işleme fonksiyonu
# ---------------------------------------------------------------------------
def _grup_olustur(satirlar: list[dict]) -> AtikGonderim:
    """Aynı tarih+plaka+taşıyıcıya ait ham satırları tek gruba dönüştürür."""
    ilk = satirlar[0]
    # Toplam miktar, en kısıtlı kategori (en küçük sayı = en kısıtlı)
    toplam_miktar = sum(s['miktar'] for s in satirlar)
    min_kategori = min((s['tasima_kategorisi'] for s in satirlar
                        if s['tasima_kategorisi'] is not None), default=None)
    # Sıra koruyarak tekrarsız listeler
    seen_atik, seen_no, seen_un = set(), set(), []
    atik_listesi, no_listesi, un_listesi = [], [], []
    for s in satirlar:
        if s['atik_norm'] not in seen_atik:
            seen_atik.add(s['atik_norm'])
            atik_listesi.append(s['atik_norm'])
        if s['tasima_no'] not in seen_no:
            seen_no.add(s['tasima_no'])
            no_listesi.append(s['tasima_no'])
        if s['un_no'] and s['un_no'] not in seen_un:
            seen_un.append(s['un_no'])
            un_listesi.append(s['un_no'])

    return AtikGonderim(
        tarih=ilk['tarih'],
        tasiyici=ilk['tasiyici'],
        plaka=ilk['plaka'],
        alici=ilk.get('alici', ''),
        gonderen=', '.join(dict.fromkeys(s['gonderen'] for s in satirlar if s.get('gonderen'))),
        atik_kodlari=atik_listesi,
        tasima_nolari=no_listesi,
        un_nolar=un_listesi,
        miktar_kg=toplam_miktar,
        tasima_kategorisi=min_kategori,
        _satirlar=satirlar,
    )


def _export_dosyasi_oku(
    dosya_path: str | Path, dosya_adi: str, karsi_taraf: str,
    karsi_baslik: str, tarih_basliklari: tuple[str, ...],
) -> tuple[list[AtikGonderim], list[str]]:
    """export_oku() ve gelen_oku() için ortak okuma/gruplama.

    karsi_taraf: 'alici' (giden) veya 'gonderen' (gelen); karsi_baslik ise
    bu firmanın dosyadaki sütun başlığıdır.
    """
    dosya_path = Path(dosya_path)
    engine = 'xlrd' if dosya_path.suffix.lower() == '.xls' else 'openpyxl'

    try:
        df = pd.read_excel(dosya_path, engine=engine, header=None, dtype=str)
    except Exception as e:
        raise ValueError(f"Dosya okunamadı: {e}")

    # Başlık satırını bul (Taşıma Numarası kolonunu ara)
    header_row = None
    for i, row in df.iterrows():
        vals = [str(v).strip() for v in row if str(v).strip() != 'nan']
        if 'Taşıma Numarası' in vals or 'Taşıma No' in vals:
            header_row = i
            break

    if header_row is None:
        raise ValueError(f"{dosya_adi} dosyasında başlık satırı bulunamadı.")

    df.columns = df.iloc[header_row]
    df = df.iloc[header_row + 1:].reset_index(drop=True)
    df = df.dropna(how='all')

    # Sütun adlarını normalize et
    col_map = {}
    for col in df.columns:
        col_str = str(col).strip()
        if 'Taşıma Numarası' in col_str or 'Taşıma No' in col_str:
            col_map['tasima_no'] = col
        elif 'Atık' in col_str and 'kodu' not in col_str.lower():
            col_map['atik_kodu'] = col
        elif 'Miktar' in col_str:
            col_map['miktar'] = col
        elif 'Taşıyıcı' in col_str:
            col_map['tasiyici'] = col
        elif 'Plaka' in col_str:
            col_map['plaka'] = col
        elif karsi_baslik in col_str:
            col_map[karsi_taraf] = col
        elif any(b in col_str for b in tarih_basliklari):
            col_map['tarih'] = col

    gerekli = ['tasima_no', 'atik_kodu', 'miktar', 'tasiyici', 'plaka', karsi_taraf, 'tarih']
    eksik = [k for k in gerekli if k not in col_map]
    if eksik:
        raise ValueError(f"{dosya_adi} dosyasında sütunlar bulunamadı: {eksik}")

    uyarilar = []
    # Gruplama: (tarih_gun, plaka, tasiyici) → satırlar
    gruplar: dict[tuple, list[dict]] = {}

    for _, row in df.iterrows():
        tasima_no = str(row[col_map['tasima_no']]).strip()
        if not tasima_no or tasima_no == 'nan':
            continue

        atik_ham = str(row[col_map['atik_kodu']]).strip()
        atik_norm = _normalize_atik_kodu(atik_ham)
        try:
            miktar = _parse_miktar(row[col_map['miktar']])
        except ValueError:
            miktar = 0.0
        if miktar <= 0:
            uyarilar.append(f"Miktar okunamadı: {row[col_map['miktar']]} (Taşıma No: {tasima_no})")
        tasiyici = _temizle_firma(row[col_map['tasiyici']])
        plaka = str(row[col_map['plaka']]).strip()
        karsi_firma = _temizle_firma(row[col_map[karsi_taraf]])

        tarih = tarih_coz(row[col_map['tarih']])
        if tarih is None:
            uyarilar.append(f"Tarih okunamadı: {row[col_map['tarih']]} (Taşıma No: {tasima_no})")

        adr = _atik_adr_bul(atik_ham)
        if adr is None:
            aciklama = "" if atik_norm.endswith('*') else " — yıldızsız, tehlikesiz atık olabilir"
            uyarilar.append(f"Bilinmeyen atık kodu: {atik_ham} (Taşıma No: {tasima_no}){aciklama}")

        tarih_gun = tarih.date() if tarih else None
        grup_key = (tarih_gun, plaka.upper(), tasiyici)

        if grup_key not in gruplar:
            gruplar[grup_key] = []

        gruplar[grup_key].append({
            'tasima_no': tasima_no,
            'atik_norm': atik_norm,
            'un_no': adr['un_no'] if adr else '',
            'urun_adi': adr['sevkiyat_adi'] if adr else '',
            'tasima_kategorisi': adr['tasimaKategorisi'] if adr else None,
            'miktar': miktar,
            'tarih': tarih,
            'tasiyici': tasiyici,
            'plaka': plaka,
            karsi_taraf: karsi_firma,
        })

    gonderimler = [_grup_olustur(satirlar) for satirlar in gruplar.values()]

    # Tarihe göre sırala
    gonderimler.sort(key=lambda g: g.tarih or datetime.min)
    return gonderimler, uyarilar


def export_oku(dosya_path: str | Path) -> tuple[list[AtikGonderim], list[str]]:
    """
    Giden atık export XLS/XLSX dosyasını okur, gruplar ve işler.

    Returns:
        (gonderimler, uyarilar)
        gonderimler: her Tarih+Plaka+Taşıyıcı grubu için bir AtikGonderim nesnesi
        uyarilar: bilinmeyen atık kodu, okunamayan miktar/tarih uyarıları
    """
    return _export_dosyasi_oku(dosya_path, 'Export', 'alici', 'Alıcı',
                               ('Boşaltma Zamanı', 'Tarih'))


def gelen_oku(dosya_path: str | Path) -> tuple[list[AtikGonderim], list[str]]:
    """
    Tesise GELEN atık export dosyasını okur. 'Üretici' sütunu gönderendir.
    Dosyada alıcı yoktur (tesisin kendisidir); alici boş kalır, arayüzden gelir.
    Bir grupta birden fazla üretici varsa gonderen virgülle birleştirilir,
    satır bazındaki üretici _satirlar içinde saklanır.
    """
    return _export_dosyasi_oku(dosya_path, 'Gelen', 'gonderen', 'Üretici',
                               ('Yükleme Zamanı', 'Boşaltma Zamanı', 'Tarih'))

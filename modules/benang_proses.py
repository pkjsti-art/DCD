import pandas as pd
import re
import io
import zipfile
from datetime import datetime, timezone, timedelta
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

from modules.benang_pembersih import (
    bersihkan_teks,
    kunci_pencocokan,
    rapikan_nama_gudang
)

# Warna & Garis Tabel (Biru Tua + Garis Sekat Hitam Tegas)
WARNA_BIRU_TUA = PatternFill(start_color='FF1F4E78', end_color='FF1F4E78', fill_type='solid')
FONT_PUTIH_TEBAL = Font(color='FFFFFFFF', bold=True)
WARNA_SESUAI = PatternFill(start_color='FFE2EFDA', end_color='FFE2EFDA', fill_type='solid')
WARNA_TIDAK_SESUAI = PatternFill(start_color='FFFCE4D6', end_color='FFFCE4D6', fill_type='solid')

GARIS_TIPIS = Side(border_style='thin', color='FF000000')
GARIS_TEBAL = Side(border_style='medium', color='FF000000')
BORDER_ISI = Border(left=GARIS_TIPIS, right=GARIS_TIPIS, top=GARIS_TIPIS, bottom=GARIS_TIPIS)
BORDER_HEADER_TOTAL = Border(left=GARIS_TIPIS, right=GARIS_TIPIS, top=GARIS_TEBAL, bottom=GARIS_TEBAL)


def tanggal_hari_ini_wib():
    wib = timezone(timedelta(hours=7))
    return datetime.now(wib).date()


def baca_tanggal_aman(val):
    if pd.isna(val) or val is None:
        return pd.NaT
    if isinstance(val, (pd.Timestamp, datetime)):
        return val
    if hasattr(val, 'year') and hasattr(val, 'month') and hasattr(val, 'day'):
        return pd.Timestamp(val)
    teks = str(val).strip()
    if not teks or teks.lower() in ['nan', 'none', 'nat']:
        return pd.NaT
    if re.match(r'^\d{4}[-/]\d{1,2}[-/]\d{1,2}', teks):
        return pd.to_datetime(teks, dayfirst=False, errors='coerce')
    return pd.to_datetime(teks, dayfirst=True, errors='coerce')


def tambah_lama_menunggu(df, nama_kolom_tgl):
    """Menambahkan kolom 'Lama Menunggu (Hari)' dan 'Kelompok Waktu' untuk dokumen pending."""
    df_hasil = df.copy()
    if df_hasil.empty:
        df_hasil['Lama Menunggu (Hari)'] = pd.Series(dtype='Int64')
        df_hasil['Kelompok Waktu'] = ''
        return df_hasil

    hari_ini = tanggal_hari_ini_wib()
    if nama_kolom_tgl in df_hasil.columns:
        tgl_seri = df_hasil[nama_kolom_tgl].apply(baca_tanggal_aman)
        lama_list, kelompok_list = [], []
        for dt in tgl_seri:
            if pd.isna(dt):
                lama_list.append(pd.NA)
                kelompok_list.append('')
            else:
                selisih = int((hari_ini - dt.date()).days)
                lama_list.append(selisih)
                if selisih <= 3:
                    kelompok_list.append('0 - 3 Hari')
                elif selisih <= 7:
                    kelompok_list.append('4 - 7 Hari')
                else:
                    kelompok_list.append('> 7 Hari')
        df_hasil['Lama Menunggu (Hari)'] = pd.Series(lama_list, index=df_hasil.index, dtype='Int64')
        df_hasil['Kelompok Waktu'] = kelompok_list
        df_hasil = df_hasil.sort_values(by='Lama Menunggu (Hari)', ascending=False, na_position='last').reset_index(drop=True)
    else:
        df_hasil['Lama Menunggu (Hari)'] = pd.Series([pd.NA] * len(df_hasil), dtype='Int64')
        df_hasil['Kelompok Waktu'] = ''
    return df_hasil


def _gabung_teks_unik(seri):
    daftar = [bersihkan_teks(x) for x in seri if bersihkan_teks(x)]
    return ', '.join(dict.fromkeys(daftar))


def _hitung_selisih_aman(angka_kanan, angka_kiri):
    selisih = round(float(angka_kanan) - float(angka_kiri), 4)
    if abs(selisih) <= 0.009:
        return 0.0
    return round(selisih, 3)


def _pasangkan_item_dua_sisi(daftar_kiri, daftar_kanan, key_variant_kiri, key_variant_kanan):
    """
    Memasangkan baris item dari sisi kiri & kanan dalam 1 dokumen/PIOB yang sama:
    1. Cocokkan dulu yang Kode Variant-nya sama persis.
    2. Jika masih ada sisa di kiri & kanan, pasangkan berdampingan supaya perbedaan Kode Variant langsung terlihat.
    """
    pasangan = []
    sisa_kiri = []
    kanan_terpakai = set()

    indeks_kanan_per_var = {}
    for idx_r, item_r in enumerate(daftar_kanan):
        kv = kunci_pencocokan(item_r.get(key_variant_kanan, ''))
        indeks_kanan_per_var.setdefault(kv, []).append(idx_r)

    for item_l in daftar_kiri:
        kv_l = kunci_pencocokan(item_l.get(key_variant_kiri, ''))
        kandidat = [i for i in indeks_kanan_per_var.get(kv_l, []) if i not in kanan_terpakai]
        if kv_l and kandidat:
            idx_ambil = kandidat[0]
            kanan_terpakai.add(idx_ambil)
            pasangan.append((item_l, daftar_kanan[idx_ambil]))
        else:
            sisa_kiri.append(item_l)

    sisa_kanan = [item_r for idx_r, item_r in enumerate(daftar_kanan) if idx_r not in kanan_terpakai]

    jml_sisa = max(len(sisa_kiri), len(sisa_kanan))
    for i in range(jml_sisa):
        kiri_i = sisa_kiri[i] if i < len(sisa_kiri) else None
        kanan_i = sisa_kanan[i] if i < len(sisa_kanan) else None
        pasangan.append((kiri_i, kanan_i))

    return pasangan


# ==============================================================================
# POS 1 & POS 3: PENGECEKAN PBP vs RPBP (LINTAS GUDANG + KHUSUS DYEING-SOFTCONE)
# ==============================================================================
def proses_pos1_dan_pos3(df_pbp, df_erp, pisahkan_dyeing_softcone=True):
    """
    - Pos 1 (Cek Jumlah Qty & Kode Variant): Semua rute PBP vs RPBP (misal Softcone <- BB STI, dll.).
    - Pos 3 (Cek Kelengkapan & Jumlah Item): Rute PBP Dyeing STI <-> RPBP Produksi Softcone.
    """
    kolom_pos1 = [
        'Kode PBP', 'Tanggal PBP', 'Gudang PBP', 'Kode Variant PBP', 'Nama Variant PBP',
        'Kode RPBP', 'Tanggal RPBP', 'Gudang RPBP', 'Kode Variant RPBP', 'Nama Variant RPBP',
        'Qty PBP', 'Satuan PBP', 'Qty RPBP', 'Satuan RPBP',
        'Selisih', 'Status', 'Catatan'
    ]
    kolom_pos3 = [
        'Kode PBP', 'Tanggal PBP', 'Gudang PBP', 'Kode Variant PBP', 'Nama Variant PBP',
        'Kode RPBP', 'Tanggal RPBP', 'Gudang RPBP', 'Kode Variant RPBP', 'Nama Variant RPBP',
        'Qty PBP', 'Satuan PBP', 'Qty RPBP', 'Satuan RPBP',
        'Selisih Jumlah Item', 'Status', 'Catatan'
    ]

    if df_erp is not None and not df_erp.empty:
        df_rpbp_all = df_erp[
            (df_erp['Jenis Transaksi'] == 'RPBP') &
            (df_erp['Qty Keluar'] > 0)
        ].copy().reset_index(drop=True)
    else:
        df_rpbp_all = pd.DataFrame()

    if df_pbp is None or df_pbp.empty:
        kosong_pbp = pd.DataFrame()
        return {
            'pos1_rekap': pd.DataFrame(columns=kolom_pos1),
            'pos1_belum': kosong_pbp,
            'pos1_rpbp_bersih': df_rpbp_all,
            'pos1_pbp_bersih': kosong_pbp,
            'pos3_rekap': pd.DataFrame(columns=kolom_pos3),
            'pos3_belum': kosong_pbp,
            'pos3_rpbp_bersih': pd.DataFrame(),
            'pos3_pbp_bersih': kosong_pbp,
        }

    # Petakan RPBP berdasarkan kunci Transaksi Terkait (Kode PBP)
    rpbp_per_pbp = {}
    if not df_rpbp_all.empty:
        for _, r in df_rpbp_all.iterrows():
            k_terkait = kunci_pencocokan(r.get('Transaksi Terkait', ''))
            if not k_terkait:
                continue
            rpbp_per_pbp.setdefault(k_terkait, []).append(r)

    # Kumpulkan PBP per Kode PBP
    pbp_per_kode = {}
    for _, r in df_pbp.iterrows():
        k_pbp = kunci_pencocokan(r.get('Kode PBP', ''))
        if not k_pbp:
            continue
        pbp_per_kode.setdefault(k_pbp, []).append(r)

    baris_pos1, baris_pos3 = [], []
    belum_pos1_rows, belum_pos3_rows = [], []
    pbp_pos1_idx, pbp_pos3_idx = [], []

    for k_pbp, list_baris_pbp in pbp_per_kode.items():
        gudang_pbp_utama = str(list_baris_pbp[0].get('Gudang PBP', '')).lower()
        list_baris_rpbp = rpbp_per_pbp.get(k_pbp, [])
        gudang_rpbp_utama = str(list_baris_rpbp[0].get('Gudang', '')).lower() if list_baris_rpbp else ''

        # Tentukan apakah masuk Pos 3 (PBP Dyeing <-> RPBP Softcone) atau Pos 1 (Cek Qty & Variant)
        adalah_rute_pos3 = False
        if pisahkan_dyeing_softcone:
            if ('dyeing' in gudang_pbp_utama and 'softcone' in gudang_rpbp_utama) or (
                'dyeing' in gudang_pbp_utama and not list_baris_rpbp
            ):
                adalah_rute_pos3 = True

        if adalah_rute_pos3:
            pbp_pos3_idx.extend(list_baris_pbp)
        else:
            pbp_pos1_idx.extend(list_baris_pbp)

        # Jika belum ada RPBP sama sekali -> masuk sheet PBP Belum Direalisasi
        if not list_baris_rpbp:
            if adalah_rute_pos3:
                belum_pos3_rows.extend(list_baris_pbp)
            else:
                belum_pos1_rows.extend(list_baris_pbp)
            continue

        # Ringkas item di sisi PBP (gabung jika kode variant sama muncul >1 baris di 1 PBP)
        df_sub_pbp = pd.DataFrame(list_baris_pbp)
        df_sub_pbp['_kv'] = df_sub_pbp['Kode Variant PBP'].apply(kunci_pencocokan)
        item_pbp_list = []
        for _, grp in df_sub_pbp.groupby('_kv', sort=False):
            item_pbp_list.append({
                'Kode PBP': grp['Kode PBP'].iloc[0],
                'Tanggal PBP': grp['Tanggal PBP'].iloc[0],
                'Gudang PBP': grp['Gudang PBP'].iloc[0],
                'Kode Variant PBP': grp['Kode Variant PBP'].iloc[0],
                'Nama Variant PBP': _gabung_teks_unik(grp['Nama Variant PBP']),
                'Qty PBP': round(float(grp['Qty PBP'].sum()), 3),
                'Satuan PBP': grp['Satuan PBP'].iloc[0]
            })

        # Ringkas item di sisi RPBP (kolom KELUAR)
        df_sub_rpbp = pd.DataFrame(list_baris_rpbp)
        df_sub_rpbp['_kv'] = df_sub_rpbp['Kode Variant'].apply(kunci_pencocokan)
        item_rpbp_list = []
        for _, grp in df_sub_rpbp.groupby('_kv', sort=False):
            item_rpbp_list.append({
                'Kode RPBP': _gabung_teks_unik(grp['No Transaksi']),
                'Tanggal RPBP': grp['Tanggal'].iloc[0],
                'Gudang RPBP': grp['Gudang'].iloc[0],
                'Kode Variant RPBP': grp['Kode Variant'].iloc[0],
                'Nama Variant RPBP': _gabung_teks_unik(grp['Nama Variant']),
                'Qty RPBP': round(float(grp['Qty Keluar'].sum()), 3),
                'Satuan RPBP': grp['Satuan'].iloc[0]
            })

        pasangan = _pasangkan_item_dua_sisi(
            item_pbp_list, item_rpbp_list, 'Kode Variant PBP', 'Kode Variant RPBP'
        )

        # Info header cadangan jika salah satu sisi kosong di baris pasangan
        kode_pbp_ref = item_pbp_list[0]['Kode PBP']
        tgl_pbp_ref = item_pbp_list[0]['Tanggal PBP']
        gdg_pbp_ref = item_pbp_list[0]['Gudang PBP']
        kode_rpbp_ref = item_rpbp_list[0]['Kode RPBP']
        tgl_rpbp_ref = item_rpbp_list[0]['Tanggal RPBP']
        gdg_rpbp_ref = item_rpbp_list[0]['Gudang RPBP']

        if not adalah_rute_pos3:
            # --- POS 1: Bandingkan Qty & Kode Variant ---
            for kiri, kanan in pasangan:
                q_pbp = kiri['Qty PBP'] if kiri else 0.0
                q_rpbp = kanan['Qty RPBP'] if kanan else 0.0
                selisih = _hitung_selisih_aman(q_rpbp, q_pbp)

                if kiri and kanan:
                    var_sama = kunci_pencocokan(kiri['Kode Variant PBP']) == kunci_pencocokan(kanan['Kode Variant RPBP'])
                    qty_sama = (selisih == 0.0)
                    if var_sama and qty_sama:
                        status_txt = 'SESUAI'
                    elif var_sama and not qty_sama:
                        status_txt = 'TIDAK SESUAI - Selisih Jumlah'
                    elif not var_sama and qty_sama:
                        status_txt = 'TIDAK SESUAI - Kode Variant Berbeda'
                    else:
                        status_txt = 'TIDAK SESUAI - Jumlah & Kode Variant Berbeda'
                elif kiri and not kanan:
                    status_txt = 'TIDAK SESUAI - Item Kurang di Realisasi'
                else:
                    status_txt = 'TIDAK SESUAI - Item Berlebih di Realisasi'

                baris_pos1.append({
                    'Kode PBP': kiri['Kode PBP'] if kiri else kode_pbp_ref,
                    'Tanggal PBP': kiri['Tanggal PBP'] if kiri else tgl_pbp_ref,
                    'Gudang PBP': kiri['Gudang PBP'] if kiri else gdg_pbp_ref,
                    'Kode Variant PBP': kiri['Kode Variant PBP'] if kiri else '',
                    'Nama Variant PBP': kiri['Nama Variant PBP'] if kiri else '',
                    'Kode RPBP': kanan['Kode RPBP'] if kanan else kode_rpbp_ref,
                    'Tanggal RPBP': kanan['Tanggal RPBP'] if kanan else tgl_rpbp_ref,
                    'Gudang RPBP': kanan['Gudang RPBP'] if kanan else gdg_rpbp_ref,
                    'Kode Variant RPBP': kanan['Kode Variant RPBP'] if kanan else '',
                    'Nama Variant RPBP': kanan['Nama Variant RPBP'] if kanan else '',
                    'Qty PBP': q_pbp,
                    'Satuan PBP': kiri['Satuan PBP'] if kiri else '',
                    'Qty RPBP': q_rpbp,
                    'Satuan RPBP': kanan['Satuan RPBP'] if kanan else '',
                    'Selisih': selisih,
                    'Status': status_txt,
                    'Catatan': ''
                })
        else:
            # --- POS 3: Bandingkan Kelengkapan Kode Variant & Jumlah Item (Qty wajar berbeda) ---
            jml_item_pbp = len(item_pbp_list)
            jml_item_rpbp = len(item_rpbp_list)
            selisih_jml_item = jml_item_rpbp - jml_item_pbp

            for idx_p, (kiri, kanan) in enumerate(pasangan):
                if kiri and kanan:
                    var_sama = kunci_pencocokan(kiri['Kode Variant PBP']) == kunci_pencocokan(kanan['Kode Variant RPBP'])
                    status_txt = 'SESUAI' if var_sama else 'TIDAK SESUAI - Kode Variant Berbeda'
                elif kiri and not kanan:
                    status_txt = 'TIDAK SESUAI - Item Kurang di Realisasi'
                else:
                    status_txt = 'TIDAK SESUAI - Item Berlebih di Realisasi'

                baris_pos3.append({
                    'Kode PBP': kiri['Kode PBP'] if kiri else kode_pbp_ref,
                    'Tanggal PBP': kiri['Tanggal PBP'] if kiri else tgl_pbp_ref,
                    'Gudang PBP': kiri['Gudang PBP'] if kiri else gdg_pbp_ref,
                    'Kode Variant PBP': kiri['Kode Variant PBP'] if kiri else '',
                    'Nama Variant PBP': kiri['Nama Variant PBP'] if kiri else '',
                    'Kode RPBP': kanan['Kode RPBP'] if kanan else kode_rpbp_ref,
                    'Tanggal RPBP': kanan['Tanggal RPBP'] if kanan else tgl_rpbp_ref,
                    'Gudang RPBP': kanan['Gudang RPBP'] if kanan else gdg_rpbp_ref,
                    'Kode Variant RPBP': kanan['Kode Variant RPBP'] if kanan else '',
                    'Nama Variant RPBP': kanan['Nama Variant RPBP'] if kanan else '',
                    'Qty PBP': kiri['Qty PBP'] if kiri else 0.0,
                    'Satuan PBP': kiri['Satuan PBP'] if kiri else '',
                    'Qty RPBP': kanan['Qty RPBP'] if kanan else 0.0,
                    'Satuan RPBP': kanan['Satuan RPBP'] if kanan else '',
                    # Tampilkan selisih jumlah item di baris pertama tiap Kode PBP agar baris total dinamis akurat
                    'Selisih Jumlah Item': selisih_jml_item if idx_p == 0 else None,
                    'Status': status_txt,
                    'Catatan': ''
                })

    df_pos1_rekap = pd.DataFrame(baris_pos1, columns=kolom_pos1)
    df_pos3_rekap = pd.DataFrame(baris_pos3, columns=kolom_pos3)

    df_pos1_belum = tambah_lama_menunggu(pd.DataFrame(belum_pos1_rows), 'Tanggal PBP')
    df_pos3_belum = tambah_lama_menunggu(pd.DataFrame(belum_pos3_rows), 'Tanggal PBP')

    df_pos1_pbp_bersih = pd.DataFrame(pbp_pos1_idx).reset_index(drop=True) if pbp_pos1_idx else pd.DataFrame()
    df_pos3_pbp_bersih = pd.DataFrame(pbp_pos3_idx).reset_index(drop=True) if pbp_pos3_idx else pd.DataFrame()

    if not df_rpbp_all.empty:
        mask_sc = df_rpbp_all['Gudang'].str.lower().str.contains('softcone', na=False)
        df_pos3_rpbp_bersih = df_rpbp_all[mask_sc].reset_index(drop=True)
        df_pos1_rpbp_bersih = df_rpbp_all[~mask_sc].reset_index(drop=True) if pisahkan_dyeing_softcone else df_rpbp_all
    else:
        df_pos1_rpbp_bersih = pd.DataFrame()
        df_pos3_rpbp_bersih = pd.DataFrame()

    return {
        'pos1_rekap': df_pos1_rekap,
        'pos1_belum': df_pos1_belum,
        'pos1_rpbp_bersih': df_pos1_rpbp_bersih,
        'pos1_pbp_bersih': df_pos1_pbp_bersih,
        'pos3_rekap': df_pos3_rekap,
        'pos3_belum': df_pos3_belum,
        'pos3_rpbp_bersih': df_pos3_rpbp_bersih,
        'pos3_pbp_bersih': df_pos3_pbp_bersih,
    }


# ==============================================================================
# POS 2: PENGECEKAN MEMPHIS SOFTCONE (TIMBANGAN) vs RPBP SOFTCONE
# ==============================================================================
def proses_pos2_memphis_vs_rpbp(df_memphis_sc, df_erp):
    kolom_rekap = [
        'No SPB', 'Kode PIOB', 'Tanggal Memphis SC', 'Nama Variant Memphis SC',
        'Qty Memphis SC', 'Satuan Memphis SC',
        'Kode RPBP', 'Tanggal RPBP', 'Gudang RPBP',
        'Kode Variant RPBP', 'Nama Variant RPBP',
        'Qty RPBP', 'Satuan RPBP',
        'Selisih', 'Status', 'Catatan'
    ]

    if df_erp is not None and not df_erp.empty:
        df_rpbp_sc = df_erp[
            (df_erp['Jenis Transaksi'] == 'RPBP') &
            (df_erp['Gudang'].str.lower().str.contains('softcone', na=False)) &
            (df_erp['Qty Keluar'] > 0)
        ].copy().reset_index(drop=True)
    else:
        df_rpbp_sc = pd.DataFrame()

    if df_memphis_sc is None or df_memphis_sc.empty:
        return {
            'pos2_rekap': pd.DataFrame(columns=kolom_rekap),
            'pos2_belum': pd.DataFrame(),
            'pos2_rpbp_bersih': df_rpbp_sc,
            'pos2_memphis_bersih': pd.DataFrame()
        }

    # Ringkas RPBP Softcone per Kode PIOB (kolom KELUAR)
    rpbp_per_piob = {}
    if not df_rpbp_sc.empty:
        df_tmp_r = df_rpbp_sc.copy()
        df_tmp_r['_k_piob'] = df_tmp_r['Kode PIOB'].apply(kunci_pencocokan)
        for k_piob, grp in df_tmp_r[df_tmp_r['_k_piob'] != ''].groupby('_k_piob', sort=False):
            rpbp_per_piob[k_piob] = {
                'Kode RPBP': _gabung_teks_unik(grp['No Transaksi']),
                'Tanggal RPBP': grp['Tanggal'].iloc[0],
                'Gudang RPBP': grp['Gudang'].iloc[0],
                'Kode Variant RPBP': _gabung_teks_unik(grp['Kode Variant']),
                'Nama Variant RPBP': _gabung_teks_unik(grp['Nama Variant']),
                'Qty RPBP': round(float(grp['Qty Keluar'].sum()), 3),
                'Satuan RPBP': grp['Satuan'].iloc[0]
            }

    # Ringkas Memphis SC per Kode PIOB (otomatis menjumlahkan baris dengan PIOB & No. SPB yang sama)
    df_tmp_m = df_memphis_sc.copy()
    df_tmp_m['_k_piob'] = df_tmp_m['Kode PIOB'].apply(kunci_pencocokan)

    baris_rekap = []
    piob_belum_keys = set()

    for k_piob, grp in df_tmp_m[df_tmp_m['_k_piob'] != ''].groupby('_k_piob', sort=False):
        data_rpbp = rpbp_per_piob.get(k_piob)
        if not data_rpbp:
            piob_belum_keys.add(k_piob)
            continue

        qty_mem = round(float(grp['Qty Memphis SC'].sum()), 3)
        qty_rpbp = data_rpbp['Qty RPBP']
        selisih = _hitung_selisih_aman(qty_rpbp, qty_mem)
        status_txt = 'SESUAI' if selisih == 0.0 else 'TIDAK SESUAI - Selisih Jumlah'

        baris_rekap.append({
            'No SPB': _gabung_teks_unik(grp['No SPB']),
            'Kode PIOB': grp['Kode PIOB'].iloc[0],
            'Tanggal Memphis SC': grp['Tanggal Memphis SC'].iloc[0],
            'Nama Variant Memphis SC': _gabung_teks_unik(grp['Nama Variant Memphis SC']),
            'Qty Memphis SC': qty_mem,
            'Satuan Memphis SC': grp['Satuan Memphis SC'].iloc[0],
            'Kode RPBP': data_rpbp['Kode RPBP'],
            'Tanggal RPBP': data_rpbp['Tanggal RPBP'],
            'Gudang RPBP': data_rpbp['Gudang RPBP'],
            'Kode Variant RPBP': data_rpbp['Kode Variant RPBP'],
            'Nama Variant RPBP': data_rpbp['Nama Variant RPBP'],
            'Qty RPBP': qty_rpbp,
            'Satuan RPBP': data_rpbp['Satuan RPBP'],
            'Selisih': selisih,
            'Status': status_txt,
            'Catatan': ''
        })

    df_belum = df_tmp_m[df_tmp_m['_k_piob'].isin(piob_belum_keys)].drop(columns=['_k_piob']).reset_index(drop=True)
    df_belum = tambah_lama_menunggu(df_belum, 'Tanggal Memphis SC')

    return {
        'pos2_rekap': pd.DataFrame(baris_rekap, columns=kolom_rekap),
        'pos2_belum': df_belum,
        'pos2_rpbp_bersih': df_rpbp_sc,
        'pos2_memphis_bersih': df_memphis_sc.reset_index(drop=True)
    }


# ==============================================================================
# POS 4: PENGECEKAN RPBP SOFTCONE (KELUAR) vs PG MESIN DYEING (MASUK)
# ==============================================================================
def proses_pos4_rpbp_vs_pg_dyeing(df_erp):
    kolom_rekap = [
        'Kode PIOB', 'Kode RPBP SC', 'Tanggal RPBP SC', 'Gudang RPBP SC',
        'Kode Variant RPBP SC', 'Nama Variant RPBP SC',
        'Kode PG Mesin Dyeing', 'Tanggal PG Mesin Dyeing', 'Gudang PG Mesin Dyeing',
        'Kode Variant PG Mesin Dyeing', 'Nama Variant PG Mesin Dyeing',
        'Qty RPBP SC', 'Satuan RPBP SC', 'Qty PG Mesin Dyeing', 'Satuan PG Mesin Dyeing',
        'Selisih', 'Status', 'Catatan'
    ]

    if df_erp is None or df_erp.empty:
        kosong = pd.DataFrame()
        return {
            'pos4_rekap': pd.DataFrame(columns=kolom_rekap),
            'pos4_belum': kosong,
            'pos4_rpbp_bersih': kosong,
            'pos4_pg_bersih': kosong
        }

    df_rpbp_sc = df_erp[
        (df_erp['Jenis Transaksi'] == 'RPBP') &
        (df_erp['Gudang'].str.lower().str.contains('softcone', na=False)) &
        (df_erp['Qty Keluar'] > 0)
    ].copy().reset_index(drop=True)

    df_pg_dyeing = df_erp[
        (df_erp['Jenis Transaksi'] == 'PG') &
        (df_erp['Gudang'].str.lower().str.contains('mesin dyeing', na=False)) &
        (df_erp['Qty Masuk'] > 0)
    ].copy().reset_index(drop=True)

    # Kelompokkan PG Mesin Dyeing per Kode PIOB
    pg_per_piob = {}
    for _, r in df_pg_dyeing.iterrows():
        k_piob = kunci_pencocokan(r.get('Kode PIOB', ''))
        if not k_piob:
            continue
        pg_per_piob.setdefault(k_piob, []).append(r)

    # Kelompokkan RPBP Softcone per Kode PIOB
    rpbp_per_piob = {}
    for _, r in df_rpbp_sc.iterrows():
        k_piob = kunci_pencocokan(r.get('Kode PIOB', ''))
        if not k_piob:
            continue
        rpbp_per_piob.setdefault(k_piob, []).append(r)

    baris_rekap = []
    belum_pg_rows = []

    for k_piob, list_rpbp in rpbp_per_piob.items():
        list_pg = pg_per_piob.get(k_piob, [])
        if not list_pg:
            belum_pg_rows.extend(list_rpbp)
            continue

        # Ringkas per Kode Variant di sisi RPBP Softcone (KELUAR)
        df_sub_r = pd.DataFrame(list_rpbp)
        df_sub_r['_kv'] = df_sub_r['Kode Variant'].apply(kunci_pencocokan)
        item_rpbp_list = []
        for _, grp in df_sub_r.groupby('_kv', sort=False):
            item_rpbp_list.append({
                'Kode PIOB': grp['Kode PIOB'].iloc[0],
                'Kode RPBP SC': _gabung_teks_unik(grp['No Transaksi']),
                'Tanggal RPBP SC': grp['Tanggal'].iloc[0],
                'Gudang RPBP SC': grp['Gudang'].iloc[0],
                'Kode Variant RPBP SC': grp['Kode Variant'].iloc[0],
                'Nama Variant RPBP SC': _gabung_teks_unik(grp['Nama Variant']),
                'Qty RPBP SC': round(float(grp['Qty Keluar'].sum()), 3),
                'Satuan RPBP SC': grp['Satuan'].iloc[0]
            })

        # Ringkas per Kode Variant di sisi PG Mesin Dyeing (MASUK)
        df_sub_p = pd.DataFrame(list_pg)
        df_sub_p['_kv'] = df_sub_p['Kode Variant'].apply(kunci_pencocokan)
        item_pg_list = []
        for _, grp in df_sub_p.groupby('_kv', sort=False):
            item_pg_list.append({
                'Kode PG Mesin Dyeing': _gabung_teks_unik(grp['No Transaksi']),
                'Tanggal PG Mesin Dyeing': grp['Tanggal'].iloc[0],
                'Gudang PG Mesin Dyeing': grp['Gudang'].iloc[0],
                'Kode Variant PG Mesin Dyeing': grp['Kode Variant'].iloc[0],
                'Nama Variant PG Mesin Dyeing': _gabung_teks_unik(grp['Nama Variant']),
                'Qty PG Mesin Dyeing': round(float(grp['Qty Masuk'].sum()), 3),
                'Satuan PG Mesin Dyeing': grp['Satuan'].iloc[0]
            })

        pasangan = _pasangkan_item_dua_sisi(
            item_rpbp_list, item_pg_list, 'Kode Variant RPBP SC', 'Kode Variant PG Mesin Dyeing'
        )

        piob_ref = item_rpbp_list[0]['Kode PIOB']
        rpbp_ref = item_rpbp_list[0]['Kode RPBP SC']
        tgl_r_ref = item_rpbp_list[0]['Tanggal RPBP SC']
        gdg_r_ref = item_rpbp_list[0]['Gudang RPBP SC']
        pg_ref = item_pg_list[0]['Kode PG Mesin Dyeing']
        tgl_p_ref = item_pg_list[0]['Tanggal PG Mesin Dyeing']
        gdg_p_ref = item_pg_list[0]['Gudang PG Mesin Dyeing']

        for kiri, kanan in pasangan:
            q_r = kiri['Qty RPBP SC'] if kiri else 0.0
            q_p = kanan['Qty PG Mesin Dyeing'] if kanan else 0.0
            selisih = _hitung_selisih_aman(q_p, q_r)

            if kiri and kanan:
                var_sama = kunci_pencocokan(kiri['Kode Variant RPBP SC']) == kunci_pencocokan(kanan['Kode Variant PG Mesin Dyeing'])
                qty_sama = (selisih == 0.0)
                if var_sama and qty_sama:
                    status_txt = 'SESUAI'
                elif var_sama and not qty_sama:
                    status_txt = 'TIDAK SESUAI - Selisih Jumlah'
                elif not var_sama and qty_sama:
                    status_txt = 'TIDAK SESUAI - Kode Variant Berbeda'
                else:
                    status_txt = 'TIDAK SESUAI - Jumlah & Kode Variant Berbeda'
            elif kiri and not kanan:
                status_txt = 'TIDAK SESUAI - Item Kurang di PG Mesin Dyeing'
            else:
                status_txt = 'TIDAK SESUAI - Item Berlebih di PG Mesin Dyeing'

            baris_rekap.append({
                'Kode PIOB': kiri['Kode PIOB'] if kiri else piob_ref,
                'Kode RPBP SC': kiri['Kode RPBP SC'] if kiri else rpbp_ref,
                'Tanggal RPBP SC': kiri['Tanggal RPBP SC'] if kiri else tgl_r_ref,
                'Gudang RPBP SC': kiri['Gudang RPBP SC'] if kiri else gdg_r_ref,
                'Kode Variant RPBP SC': kiri['Kode Variant RPBP SC'] if kiri else '',
                'Nama Variant RPBP SC': kiri['Nama Variant RPBP SC'] if kiri else '',
                'Kode PG Mesin Dyeing': kanan['Kode PG Mesin Dyeing'] if kanan else pg_ref,
                'Tanggal PG Mesin Dyeing': kanan['Tanggal PG Mesin Dyeing'] if kanan else tgl_p_ref,
                'Gudang PG Mesin Dyeing': kanan['Gudang PG Mesin Dyeing'] if kanan else gdg_p_ref,
                'Kode Variant PG Mesin Dyeing': kanan['Kode Variant PG Mesin Dyeing'] if kanan else '',
                'Nama Variant PG Mesin Dyeing': kanan['Nama Variant PG Mesin Dyeing'] if kanan else '',
                'Qty RPBP SC': q_r,
                'Satuan RPBP SC': kiri['Satuan RPBP SC'] if kiri else '',
                'Qty PG Mesin Dyeing': q_p,
                'Satuan PG Mesin Dyeing': kanan['Satuan PG Mesin Dyeing'] if kanan else '',
                'Selisih': selisih,
                'Status': status_txt,
                'Catatan': ''
            })

    df_belum_pg = tambah_lama_menunggu(pd.DataFrame(belum_pg_rows), 'Tanggal')
    return {
        'pos4_rekap': pd.DataFrame(baris_rekap, columns=kolom_rekap),
        'pos4_belum': df_belum_pg,
        'pos4_rpbp_bersih': df_rpbp_sc,
        'pos4_pg_bersih': df_pg_dyeing
    }


# ==============================================================================
# RINGKASAN PERJALANAN BENANG MENYELURUH (HULU KE HILIR) & KPI BAHASA AWAM
# ==============================================================================
def buat_ringkasan_alur_dan_kpi(hasil_pos13, hasil_pos2, hasil_pos4):
    # 1. Peta Perjalanan Benang Berbasis Kode PIOB (Pos 2 & Pos 4)
    peta_piob = {}

    df_p2 = hasil_pos2['pos2_rekap']
    if not df_p2.empty:
        for _, r in df_p2.iterrows():
            k = kunci_pencocokan(r['Kode PIOB'])
            peta_piob[k] = {
                'Kode PIOB': r['Kode PIOB'],
                'No SPB': r['No SPB'],
                'Kode RPBP Softcone': r['Kode RPBP'],
                'Kode PG Mesin Dyeing': '',
                'Qty Memphis SC (KG)': r['Qty Memphis SC'],
                'Qty RPBP Softcone (KG)': r['Qty RPBP'],
                'Qty PG Mesin Dyeing (KG)': None,
                'Pos 2: Timbangan vs Softcone': r['Status'],
                'Pos 4: Softcone vs Mesin Dyeing': 'Belum Dicek / Belum Pindah Gudang'
            }

    df_p2_blm = hasil_pos2['pos2_belum']
    if not df_p2_blm.empty and 'Kode PIOB' in df_p2_blm.columns:
        for k, grp in df_p2_blm.groupby(df_p2_blm['Kode PIOB'].apply(kunci_pencocokan), sort=False):
            if k and k not in peta_piob:
                peta_piob[k] = {
                    'Kode PIOB': grp['Kode PIOB'].iloc[0],
                    'No SPB': _gabung_teks_unik(grp['No SPB']),
                    'Kode RPBP Softcone': '',
                    'Kode PG Mesin Dyeing': '',
                    'Qty Memphis SC (KG)': round(float(grp['Qty Memphis SC'].sum()), 3),
                    'Qty RPBP Softcone (KG)': 0.0,
                    'Qty PG Mesin Dyeing (KG)': None,
                    'Pos 2: Timbangan vs Softcone': 'Belum Direalisasi Softcone',
                    'Pos 4: Softcone vs Mesin Dyeing': 'Belum Dipindah Gudang'
                }

    df_p4 = hasil_pos4['pos4_rekap']
    if not df_p4.empty:
        for k, grp in df_p4.groupby(df_p4['Kode PIOB'].apply(kunci_pencocokan), sort=False):
            semua_sesuai = all(str(s) == 'SESUAI' for s in grp['Status'])
            st_p4 = 'SESUAI' if semua_sesuai else _gabung_teks_unik(grp[grp['Status'] != 'SESUAI']['Status'])
            q_r_tot = round(float(grp['Qty RPBP SC'].sum()), 3)
            q_p_tot = round(float(grp['Qty PG Mesin Dyeing'].sum()), 3)
            if k not in peta_piob:
                peta_piob[k] = {
                    'Kode PIOB': grp['Kode PIOB'].iloc[0],
                    'No SPB': '',
                    'Kode RPBP Softcone': _gabung_teks_unik(grp['Kode RPBP SC']),
                    'Kode PG Mesin Dyeing': _gabung_teks_unik(grp['Kode PG Mesin Dyeing']),
                    'Qty Memphis SC (KG)': None,
                    'Qty RPBP Softcone (KG)': q_r_tot,
                    'Qty PG Mesin Dyeing (KG)': q_p_tot,
                    'Pos 2: Timbangan vs Softcone': 'Tidak Ada Data Memphis SC',
                    'Pos 4: Softcone vs Mesin Dyeing': st_p4
                }
            else:
                peta_piob[k]['Kode PG Mesin Dyeing'] = _gabung_teks_unik(grp['Kode PG Mesin Dyeing'])
                peta_piob[k]['Qty PG Mesin Dyeing (KG)'] = q_p_tot
                peta_piob[k]['Pos 4: Softcone vs Mesin Dyeing'] = st_p4

    df_p4_blm = hasil_pos4['pos4_belum']
    if not df_p4_blm.empty and 'Kode PIOB' in df_p4_blm.columns:
        for k, grp in df_p4_blm.groupby(df_p4_blm['Kode PIOB'].apply(kunci_pencocokan), sort=False):
            if not k:
                continue
            if k not in peta_piob:
                peta_piob[k] = {
                    'Kode PIOB': grp['Kode PIOB'].iloc[0],
                    'No SPB': '',
                    'Kode RPBP Softcone': _gabung_teks_unik(grp['No Transaksi']),
                    'Kode PG Mesin Dyeing': '',
                    'Qty Memphis SC (KG)': None,
                    'Qty RPBP Softcone (KG)': round(float(grp['Qty Keluar'].sum()), 3),
                    'Qty PG Mesin Dyeing (KG)': 0.0,
                    'Pos 2: Timbangan vs Softcone': 'Tidak Ada Data Memphis SC',
                    'Pos 4: Softcone vs Mesin Dyeing': 'Belum Dipindah Gudang ke Mesin Dyeing'
                }
            else:
                peta_piob[k]['Qty PG Mesin Dyeing (KG)'] = 0.0
                peta_piob[k]['Pos 4: Softcone vs Mesin Dyeing'] = 'Belum Dipindah Gudang ke Mesin Dyeing'

    baris_perjalanan = []
    for data_p in peta_piob.values():
        s2 = data_p['Pos 2: Timbangan vs Softcone']
        s4 = data_p['Pos 4: Softcone vs Mesin Dyeing']
        if s2 == 'SESUAI' and s4 == 'SESUAI':
            status_akhir = 'LENGKAP & SESUAI'
        elif 'Belum' in s2 or 'Belum' in s4:
            status_akhir = 'MASIH MENUNGGU PROSES LANJUTAN'
        else:
            status_akhir = 'PERLU DICEK (ADA SELISIH / DATA KURANG)'
        data_p['Status Akhir'] = status_akhir
        baris_perjalanan.append(data_p)

    kolom_perjalanan = [
        'Kode PIOB', 'No SPB', 'Kode RPBP Softcone', 'Kode PG Mesin Dyeing',
        'Qty Memphis SC (KG)', 'Qty RPBP Softcone (KG)', 'Qty PG Mesin Dyeing (KG)',
        'Pos 2: Timbangan vs Softcone', 'Pos 4: Softcone vs Mesin Dyeing', 'Status Akhir'
    ]
    df_perjalanan = pd.DataFrame(baris_perjalanan, columns=kolom_perjalanan)

    # 2. Ringkasan Statistik per Pos Pengecekan (Bahasa Mudah Dipahami)
    def _hitung_ringkasan_pos(nama_pos, df_rekap, df_belum):
        tot = len(df_rekap)
        sesuai = int((df_rekap['Status'] == 'SESUAI').sum()) if (not df_rekap.empty and 'Status' in df_rekap.columns) else 0
        tidak_sesuai = tot - sesuai
        persen = round((sesuai / tot * 100.0), 2) if tot > 0 else 0.0
        jml_belum = len(df_belum) if df_belum is not None else 0
        lebih_7 = int((df_belum['Lama Menunggu (Hari)'].fillna(-1) > 7).sum()) if (
            df_belum is not None and not df_belum.empty and 'Lama Menunggu (Hari)' in df_belum.columns
        ) else 0
        return {
            'Pos Pengecekan': nama_pos,
            'Total Baris Dicek': tot,
            'Sesuai': sesuai,
            'Tidak Sesuai': tidak_sesuai,
            'Persentase Sesuai (%)': persen,
            'Belum Diproses (Baris)': jml_belum,
            'Menunggu > 7 Hari': lebih_7
        }

    df_kpi_pos = pd.DataFrame([
        _hitung_ringkasan_pos('Pos 1: Permintaan (PBP) vs Realisasi (RPBP) Lintas Gudang', hasil_pos13['pos1_rekap'], hasil_pos13['pos1_belum']),
        _hitung_ringkasan_pos('Pos 2: Timbangan Memphis SC vs Realisasi Softcone', hasil_pos2['pos2_rekap'], hasil_pos2['pos2_belum']),
        _hitung_ringkasan_pos('Pos 3: Permintaan Dyeing STI vs Realisasi Softcone (Cek Item)', hasil_pos13['pos3_rekap'], hasil_pos13['pos3_belum']),
        _hitung_ringkasan_pos('Pos 4: Realisasi Softcone vs Pindah Gudang Mesin Dyeing', hasil_pos4['pos4_rekap'], hasil_pos4['pos4_belum']),
    ])

    return df_perjalanan, df_kpi_pos


def proses_semua_pengecekan_benang(df_pbp, df_erp, df_memphis_sc, pisahkan_dyeing_softcone=True):
    hasil_13 = proses_pos1_dan_pos3(df_pbp, df_erp, pisahkan_dyeing_softcone)
    hasil_2 = proses_pos2_memphis_vs_rpbp(df_memphis_sc, df_erp)
    hasil_4 = proses_pos4_rpbp_vs_pg_dyeing(df_erp)
    df_perjalanan, df_kpi_pos = buat_ringkasan_alur_dan_kpi(hasil_13, hasil_2, hasil_4)

    gabungan = {}
    gabungan.update(hasil_13)
    gabungan.update(hasil_2)
    gabungan.update(hasil_4)
    gabungan['ringkasan_perjalanan'] = df_perjalanan
    gabungan['ringkasan_pos'] = df_kpi_pos
    return gabungan


# ==============================================================================
# PENULISAN & PEMFORMATAN EXCEL (BIRU TUA, GARIS TEGAS, BARIS TOTAL DINAMIS)
# ==============================================================================
def _adalah_kolom_bilangan_bulat(nama_kol):
    c = str(nama_kol).lower()
    return any(k in c for k in [
        'selisih jumlah item', 'lama menunggu', 'total baris',
        'belum diproses', 'menunggu > 7', 'sesuai'
    ]) and '%' not in c and 'status' not in c


def _adalah_kolom_persen(nama_kol):
    return '%' in str(nama_kol) or 'persentase' in str(nama_kol).lower()


def _adalah_kolom_angka_desimal(nama_kol):
    c = str(nama_kol).lower()
    if _adalah_kolom_bilangan_bulat(nama_kol) or _adalah_kolom_persen(nama_kol):
        return False
    if any(k in c for k in ['satuan', 'status', 'catatan', 'keterangan', 'kode', 'nama', 'gudang', 'tanggal', 'pos ']):
        return False
    return any(k in c for k in ['qty', 'selisih', 'masuk', 'keluar', 'jumlah', 'berat'])


def _boleh_dijumlahkan_total(nama_kol):
    c = str(nama_kol).lower()
    if _adalah_kolom_persen(nama_kol) or 'lama menunggu' in c or 'status' in c:
        return False
    return _adalah_kolom_angka_desimal(nama_kol) or _adalah_kolom_bilangan_bulat(nama_kol)


def format_sheet_benang(ws, df, tambah_baris_total=True):
    """
    Memformat sheet Excel sesuai standar laporan benang:
    - Header & baris total biru tua dengan tulisan putih tebal.
    - Semua angka bertipe numerik dengan pemisah ribuan & desimal.
    - Garis sekat hitam di semua sel.
    - Baris total dinamis (=SUBTOTAL(9, ...)) yang tetap muncul dan menyesuaikan saat tabel difilter.
    """
    if df is None or df.empty:
        return

    jml_baris_data = len(df)
    baris_akhir_data = jml_baris_data + 1
    jml_kolom = len(df.columns)

    # 1. Format Header (Baris 1)
    for col_idx, col_name in enumerate(df.columns, start=1):
        sel = ws.cell(row=1, column=col_idx)
        sel.fill = WARNA_BIRU_TUA
        sel.font = FONT_PUTIH_TEBAL
        sel.border = BORDER_HEADER_TOTAL
        sel.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # 2. Format Isi Data (Baris 2 s/d baris_akhir_data)
    for r_idx in range(2, baris_akhir_data + 1):
        for c_idx, col_name in enumerate(df.columns, start=1):
            sel = ws.cell(row=r_idx, column=c_idx)
            sel.border = BORDER_ISI
            sel.alignment = Alignment(vertical='top', wrap_text=True)

            val = sel.value
            if val is not None and str(val).strip().lower() in ['nan', 'none', 'nat', '<na>']:
                sel.value = None
                continue

            if val is not None and str(val).strip() != '':
                if _adalah_kolom_persen(col_name):
                    try:
                        sel.value = float(val)
                        sel.number_format = '0.00"%"'
                        sel.alignment = Alignment(horizontal='right', vertical='top')
                    except Exception:
                        pass
                elif _adalah_kolom_bilangan_bulat(col_name):
                    try:
                        sel.value = int(round(float(val)))
                        sel.number_format = '#,##0'
                        sel.alignment = Alignment(horizontal='right', vertical='top')
                    except Exception:
                        pass
                elif _adalah_kolom_angka_desimal(col_name):
                    try:
                        sel.value = float(val)
                        sel.number_format = '#,##0.00'
                        sel.alignment = Alignment(horizontal='right', vertical='top')
                    except Exception:
                        pass
                elif str(col_name).lower() in ['status', 'status akhir']:
                    teks_st = str(val).upper()
                    if teks_st in ['SESUAI', 'LENGKAP & SESUAI']:
                        sel.fill = WARNA_SESUAI
                    elif 'TIDAK SESUAI' in teks_st or 'PERLU DICEK' in teks_st:
                        sel.fill = WARNA_TIDAK_SESUAI

    # 3. Tambahkan Baris Total Dinamis (=SUBTOTAL(9, ...)) di bawah data
    if tambah_baris_total and jml_baris_data >= 1:
        baris_total = baris_akhir_data + 1
        for c_idx, col_name in enumerate(df.columns, start=1):
            sel_tot = ws.cell(row=baris_total, column=c_idx)
            huruf_kol = sel_tot.column_letter
            sel_tot.fill = WARNA_BIRU_TUA
            sel_tot.font = FONT_PUTIH_TEBAL
            sel_tot.border = BORDER_HEADER_TOTAL

            if c_idx == 1:
                sel_tot.value = 'TOTAL'
                sel_tot.alignment = Alignment(horizontal='center', vertical='center')
            elif _boleh_dijumlahkan_total(col_name):
                sel_tot.value = f"=SUBTOTAL(9,{huruf_kol}2:{huruf_kol}{baris_akhir_data})"
                sel_tot.number_format = '#,##0' if _adalah_kolom_bilangan_bulat(col_name) else '#,##0.00'
                sel_tot.alignment = Alignment(horizontal='right', vertical='center')
            else:
                sel_tot.value = ''

    # 4. Atur Lebar Kolom Otomatis
    for c_idx, col_name in enumerate(df.columns, start=1):
        huruf_kol = ws.cell(row=1, column=c_idx).column_letter
        maks_panjang = len(str(col_name)) + 4
        for r_idx in range(2, baris_akhir_data + 1):
            val = ws.cell(row=r_idx, column=c_idx).value
            if val is None:
                continue
            teks_v = f"{val:,.2f}" if isinstance(val, float) else (f"{val:,}" if isinstance(val, int) else str(val))
            baris_terpanjang = max((len(b) for b in teks_v.split('\n')), default=0)
            if baris_terpanjang > maks_panjang:
                maks_panjang = baris_terpanjang
        ws.column_dimensions[huruf_kol].width = min(max(maks_panjang + 4, 12), 48)

    # 5. Freeze Header & AutoFilter HANYA pada baris data agar Baris Total tetap tampil saat difilter
    ws.freeze_panes = 'A2'
    huruf_akhir = ws.cell(row=1, column=jml_kolom).column_letter
    ws.auto_filter.ref = f"A1:{huruf_akhir}{baris_akhir_data}"


def _tulis_satu_sheet(writer, df, nama_sheet, pesan_kosong, pakai_total=True):
    if df is not None and not df.empty:
        df.to_excel(writer, index=False, sheet_name=nama_sheet)
        format_sheet_benang(writer.sheets[nama_sheet], df, tambah_baris_total=pakai_total)
    else:
        df_info = pd.DataFrame({'Informasi': [pesan_kosong]})
        df_info.to_excel(writer, index=False, sheet_name=nama_sheet)
        format_sheet_benang(writer.sheets[nama_sheet], df_info, tambah_baris_total=False)


def buat_excel_pbp_vs_rpbp(hasil):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        _tulis_satu_sheet(writer, hasil['pos1_rekap'], 'Rekap Pengecekan', 'Belum ada pasangan data PBP & RPBP untuk rute ini')
        _tulis_satu_sheet(writer, hasil['pos1_belum'], 'PBP Belum Direalisasi', 'Semua data PBP sudah direalisasikan')
        _tulis_satu_sheet(writer, hasil['pos1_rpbp_bersih'], 'Data RPBP (Bersih)', 'Data RPBP kosong')
        _tulis_satu_sheet(writer, hasil['pos1_pbp_bersih'], 'Data PBP (Bersih)', 'Data PBP kosong')
    return output.getvalue()


def buat_excel_memphis_vs_rpbp(hasil):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        _tulis_satu_sheet(writer, hasil['pos2_rekap'], 'Rekap Pengecekan', 'Belum ada pasangan data Memphis SC & RPBP Softcone')
        _tulis_satu_sheet(writer, hasil['pos2_belum'], 'PIOB Belum Direalisasi', 'Semua PIOB Memphis Softcone sudah direalisasikan')
        _tulis_satu_sheet(writer, hasil['pos2_rpbp_bersih'], 'Data RPBP Softcone (Bersih)', 'Data RPBP Softcone kosong')
        _tulis_satu_sheet(writer, hasil['pos2_memphis_bersih'], 'Data Memphis SC (Bersih)', 'Data Memphis Softcone belum diupload / kosong')
    return output.getvalue()


def buat_excel_pbp_dyeing_vs_rpbp(hasil):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        _tulis_satu_sheet(writer, hasil['pos3_rekap'], 'Rekap Pengecekan Item', 'Belum ada pasangan data PBP Dyeing STI & RPBP Softcone')
        _tulis_satu_sheet(writer, hasil['pos3_belum'], 'PBP Belum Direalisasi', 'Semua PBP Dyeing STI sudah direalisasikan')
        _tulis_satu_sheet(writer, hasil['pos3_rpbp_bersih'], 'Data RPBP Softcone (Bersih)', 'Data RPBP Softcone kosong')
        _tulis_satu_sheet(writer, hasil['pos3_pbp_bersih'], 'Data PBP Dyeing (Bersih)', 'Data PBP Dyeing STI kosong')
    return output.getvalue()


def buat_excel_rpbp_vs_pg_dyeing(hasil):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        _tulis_satu_sheet(writer, hasil['pos4_rekap'], 'Rekap Pengecekan', 'Belum ada pasangan data RPBP Softcone & PG Mesin Dyeing')
        _tulis_satu_sheet(writer, hasil['pos4_belum'], 'RPBP Belum Pindah Gudang', 'Semua RPBP Softcone sudah dipindah gudangkan ke Mesin Dyeing')
        _tulis_satu_sheet(writer, hasil['pos4_rpbp_bersih'], 'Data RPBP Softcone (Bersih)', 'Data RPBP Softcone kosong')
        _tulis_satu_sheet(writer, hasil['pos4_pg_bersih'], 'Data PG Mesin Dyeing (Bersih)', 'Data PG Mesin Dyeing kosong')
    return output.getvalue()


def buat_excel_ringkasan_alur_benang(hasil, df_catatan_ganda):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        _tulis_satu_sheet(writer, hasil['ringkasan_pos'], 'Ringkasan Per Pos', 'Belum ada data untuk diringkas', pakai_total=True)
        _tulis_satu_sheet(writer, hasil['ringkasan_perjalanan'], 'Ringkasan Perjalanan Benang', 'Belum ada data perjalanan PIOB', pakai_total=True)
        _tulis_satu_sheet(writer, df_catatan_ganda, 'Catatan Data Ganda', 'Tidak ada data ganda yang ditemukan lintas file', pakai_total=False)
    return output.getvalue()


def buat_zip_laporan_benang(dict_file):
    output = io.BytesIO()
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as zf:
        for nama_file, isi_bytes in dict_file.items():
            zf.writestr(nama_file, isi_bytes)
    return output.getvalue()

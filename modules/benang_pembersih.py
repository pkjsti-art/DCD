import pandas as pd
import re

KOLOM_CATATAN_GANDA = [
    'Sumber Data', 'Kode Transaksi', 'Tanggal', 'Gudang',
    'File Dihapus', 'File Dipakai', 'Keterangan'
]

# Pola kode PIOB: diawali kata PIOB diikuti kode/angka di tengah teks Keterangan Det.
POLA_KODE_PIOB = r'(?i)\bPIOB(?:\s+[0-9][A-Za-z0-9\-\./#]*|[\-\./]?[A-Za-z0-9]+(?:[\-\./#][A-Za-z0-9]+)*)'


def rapikan_nama_gudang(nama_gudang):
    teks = str(nama_gudang).strip()
    if teks.lower() in ['', 'nan', 'none', 'nat']:
        return ''
    low = teks.lower()
    if 'bb sti' in low:
        return 'Gudang BB STI'
    if 'produksi softcone' in low or 'softcone' in low:
        return 'Produksi Softcone'
    if 'mesin dyeing' in low:
        return 'Gudang Mesin Dyeing'
    if 'dyeing sti' in low:
        return 'Gudang Dyeing STI'
    if 'lab' in low or 'rnd' in low:
        return 'Gudang Lab & RnD'
    return re.sub(r'\s+', ' ', teks).strip()


def bersihkan_teks(val):
    if pd.isna(val) or val is None:
        return ''
    teks = str(val).strip()
    if teks.lower() in ['nan', 'none', 'nat', '<na>']:
        return ''
    return teks


def ubah_ke_angka(val):
    if pd.isna(val) or val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    teks = str(val).strip()
    if teks.lower() in ['', 'nan', 'none', 'nat']:
        return 0.0
    # Tangani format angka Indonesia (titik ribuan, koma desimal) atau internasional
    if ',' in teks and '.' in teks:
        if teks.rfind(',') > teks.rfind('.'):
            teks = teks.replace('.', '').replace(',', '.')
        else:
            teks = teks.replace(',', '')
    elif ',' in teks:
        teks = teks.replace(',', '.')
    try:
        return round(float(teks), 4)
    except Exception:
        return 0.0


def konversi_gram_ke_kg(qty, satuan):
    """
    Jika satuan GR/GRAM -> ubah qty ke KG (dibagi 1000) dan satuan menjadi KG.
    Jika satuan selain GR (misal KG, CONE, PCS, ROLL) -> biarkan nilai dan satuan aslinya.
    """
    angka = ubah_ke_angka(qty)
    sat = bersihkan_teks(satuan).upper()
    if sat in ['GR', 'GRAM', 'G']:
        return round(angka / 1000.0, 4), 'KG'
    return round(angka, 4), (sat if sat else 'KG')


def cari_kolom(df, daftar_nama):
    """Mencari kolom secara akurat (cocok persis dulu, baru cocok sebagian)."""
    for target in daftar_nama:
        t_bersih = re.sub(r'[^A-Z0-9]', '', target.upper())
        for col in df.columns:
            c_bersih = re.sub(r'[^A-Z0-9]', '', str(col).upper())
            if t_bersih == c_bersih:
                return col
    for target in daftar_nama:
        t_bersih = re.sub(r'[^A-Z0-9]', '', target.upper())
        for col in df.columns:
            c_bersih = re.sub(r'[^A-Z0-9]', '', str(col).upper())
            if t_bersih in c_bersih:
                return col
    return None


def ambil_kode_piob(teks):
    """Mengambil kode PIOB pertama yang ditemukan dari kolom Keterangan Det. atau No. OP."""
    isi = bersihkan_teks(teks)
    if not isi:
        return ''
    hasil = re.findall(POLA_KODE_PIOB, isi)
    if not hasil:
        return ''
    kode = hasil[0].strip().rstrip('.,;-/')
    return kode.upper()


def kunci_pencocokan(teks):
    """Menyamakan format kode agar tidak gagal cocok hanya karena spasi/strip."""
    isi = bersihkan_teks(teks).upper()
    return re.sub(r'[^A-Z0-9]', '', isi)


def _baca_excel_cari_header(file_excel, kata_kunci_header, default_header=0):
    file_excel.seek(0)
    df_awal = pd.read_excel(file_excel, header=None, nrows=15)
    baris_header = default_header
    for idx, row in df_awal.iterrows():
        daftar_sel = [re.sub(r'[^A-Z0-9]', '', str(v).upper()) for v in row.values]
        if any(k in daftar_sel for k in kata_kunci_header):
            baris_header = idx
            break
    file_excel.seek(0)
    df = pd.read_excel(file_excel, header=baris_header)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.replace(r'^\s*$', pd.NA, regex=True).dropna(how='all').reset_index(drop=True)
    return df


def bersihkan_data_pbp(daftar_file_pbp):
    """
    Membersihkan dan menggabungkan file Master PBP (Permintaan Barang Produksi).
    Otomatis membersihkan duplikat lintas file per (Gudang PBP, Kode PBP) dengan mengambil versi file terakhir.
    """
    kolom_hasil = [
        'Kode PBP', 'Tanggal PBP', 'Gudang PBP',
        'Kode Variant PBP', 'Nama Variant PBP',
        'Qty PBP', 'Satuan PBP', 'Qty PBP Asli', 'Satuan PBP Asli'
    ]
    if not daftar_file_pbp:
        return pd.DataFrame(columns=kolom_hasil), pd.DataFrame(columns=KOLOM_CATATAN_GANDA)
    if not isinstance(daftar_file_pbp, list):
        daftar_file_pbp = [daftar_file_pbp]

    kumpulan_per_file = []
    for idx_f, file_up in enumerate(daftar_file_pbp):
        nama_file = getattr(file_up, 'name', f'File_PBP_{idx_f + 1}')
        try:
            df = _baca_excel_cari_header(
                file_up,
                ['KODEPBP', 'WAREHOUSETUJUAN', 'KODEVARIANT'],
                default_header=0
            )
        except Exception:
            continue
        if df.empty:
            continue

        col_kode = cari_kolom(df, ['KODEPBP', 'NOPBP', 'NOTRANSAKSI', 'KODE'])
        col_tgl = cari_kolom(df, ['TANGGAL', 'TGL', 'DATE'])
        col_gudang = cari_kolom(df, ['WAREHOUSETUJUAN', 'GUDANGTUJUAN', 'GUDANG'])
        col_kode_var = cari_kolom(df, ['KODEVARIANT', 'KODEITEM', 'KODEBARANG'])
        col_nama_var = cari_kolom(df, ['NAMAVARIANT', 'NAMAITEM', 'NAMABARANG'])
        col_qty = cari_kolom(df, ['QUANTITY', 'QTY', 'JUMLAH'])
        col_unit = cari_kolom(df, ['UNIT', 'SATUAN'])

        if not col_kode:
            continue

        df_rapi = pd.DataFrame()
        df_rapi['Kode PBP'] = df[col_kode].apply(bersihkan_teks)
        df_rapi['Tanggal PBP'] = df[col_tgl] if col_tgl else ''
        df_rapi['Gudang PBP'] = df[col_gudang].apply(rapikan_nama_gudang) if col_gudang else ''
        df_rapi['Kode Variant PBP'] = df[col_kode_var].apply(bersihkan_teks) if col_kode_var else ''
        df_rapi['Nama Variant PBP'] = df[col_nama_var].apply(bersihkan_teks) if col_nama_var else ''

        qty_asli_list = df[col_qty].apply(ubah_ke_angka) if col_qty else pd.Series([0.0] * len(df))
        sat_asli_list = df[col_unit].apply(bersihkan_teks) if col_unit else pd.Series(['KG'] * len(df))

        qty_konv, sat_konv = [], []
        for q_a, s_a in zip(qty_asli_list, sat_asli_list):
            q_k, s_k = konversi_gram_ke_kg(q_a, s_a)
            qty_konv.append(q_k)
            sat_konv.append(s_k)

        df_rapi['Qty PBP'] = qty_konv
        df_rapi['Satuan PBP'] = sat_konv
        df_rapi['Qty PBP Asli'] = qty_asli_list
        df_rapi['Satuan PBP Asli'] = sat_asli_list

        # Buang baris kosong atau baris total di akhir jika ada
        df_rapi = df_rapi[
            (df_rapi['Kode PBP'] != '') &
            (~df_rapi['Kode PBP'].str.upper().str.startswith('TOTAL'))
        ].reset_index(drop=True)

        if not df_rapi.empty:
            kumpulan_per_file.append((nama_file, df_rapi[kolom_hasil]))

    # Hapus duplikat lintas file per (Gudang PBP, Kode PBP) -> simpan versi file terakhir
    posisi_terakhir = {}
    for idx_f, (nama_file, df_f) in enumerate(kumpulan_per_file):
        for _, r in df_f[['Gudang PBP', 'Kode PBP']].drop_duplicates().iterrows():
            kunci = (r['Gudang PBP'].upper(), r['Kode PBP'].upper())
            posisi_terakhir[kunci] = (idx_f, nama_file)

    catatan_ganda = []
    hasil_bersih = []
    for idx_f, (nama_file, df_f) in enumerate(kumpulan_per_file):
        kunci_baris = list(zip(df_f['Gudang PBP'].str.upper(), df_f['Kode PBP'].str.upper()))
        mask_buang = [posisi_terakhir.get(k, (idx_f, nama_file))[0] != idx_f for k in kunci_baris]

        if any(mask_buang):
            df_dibuang = df_f[mask_buang]
            sudah_catat = set()
            for _, r in df_dibuang.iterrows():
                k = (r['Gudang PBP'].upper(), r['Kode PBP'].upper())
                if k in sudah_catat:
                    continue
                sudah_catat.add(k)
                _, file_dipakai = posisi_terakhir[k]
                catatan_ganda.append({
                    'Sumber Data': 'Data PBP',
                    'Kode Transaksi': r['Kode PBP'],
                    'Tanggal': r['Tanggal PBP'],
                    'Gudang': r['Gudang PBP'],
                    'File Dihapus': nama_file,
                    'File Dipakai': file_dipakai,
                    'Keterangan': 'Kode PBP ganda di gudang sama (otomatis pakai versi file terakhir)'
                })
            hasil_bersih.append(df_f[[not m for m in mask_buang]].reset_index(drop=True))
        else:
            hasil_bersih.append(df_f)

    df_final = pd.concat(hasil_bersih, ignore_index=True) if hasil_bersih else pd.DataFrame(columns=kolom_hasil)
    df_log = pd.DataFrame(catatan_ganda, columns=KOLOM_CATATAN_GANDA)
    return df_final, df_log


def bersihkan_data_mutasi_erp(daftar_file_erp):
    """
    Membersihkan gabungan file ekspor Mutasi ERP (berisi transaksi RPBP dan PG/MOV).
    - Otomatis menghapus 3 baris judul teratas (atau mencari baris header jika posisinya bergeser).
    - Menyaring hanya transaksi berstatus 'active' atau 'approved'.
    - Otomatis mengekstrak Kode PIOB dari kolom KETERANGAN DET.
    - Menghapus duplikat lintas file per (Gudang, No. Transaksi) dengan mengambil versi file terakhir.
    """
    kolom_hasil = [
        'No Transaksi', 'Jenis Transaksi', 'Tanggal', 'Gudang',
        'Transaksi Terkait', 'Kode PIOB', 'Keterangan', 'Keterangan Det',
        'Kode Variant', 'Nama Variant',
        'Qty Masuk', 'Qty Keluar', 'Satuan',
        'Qty Masuk Asli', 'Qty Keluar Asli', 'Satuan Asli', 'Status Dokumen'
    ]
    if not daftar_file_erp:
        return pd.DataFrame(columns=kolom_hasil), pd.DataFrame(columns=KOLOM_CATATAN_GANDA)
    if not isinstance(daftar_file_erp, list):
        daftar_file_erp = [daftar_file_erp]

    kumpulan_per_file = []
    for idx_f, file_up in enumerate(daftar_file_erp):
        nama_file = getattr(file_up, 'name', f'File_Mutasi_ERP_{idx_f + 1}')
        try:
            file_up.seek(0)
            df = pd.read_excel(file_up, header=3)
            df.columns = [str(c).strip() for c in df.columns]
            if not cari_kolom(df, ['NOTRANSAKSI', 'KODETRANSAKSI']):
                df = _baca_excel_cari_header(
                    file_up,
                    ['NOTRANSAKSI', 'KODETRANSAKSI', 'KODEVARIANT'],
                    default_header=3
                )
            else:
                df = df.replace(r'^\s*$', pd.NA, regex=True).dropna(how='all').reset_index(drop=True)
        except Exception:
            continue
        if df.empty:
            continue

        col_no_trans = cari_kolom(df, ['NOTRANSAKSI', 'KODETRANSAKSI'])
        col_tgl = cari_kolom(df, ['TANGGAL', 'TGL', 'DATE'])
        col_gudang = cari_kolom(df, ['GUDANG'])
        col_terkait = cari_kolom(df, ['TRANSAKSITERKAIT', 'NOTRANSAKSITERKAIT', 'KODEPBP'])
        col_ket_det = cari_kolom(df, ['KETERANGANDET'])
        col_kode_var = cari_kolom(df, ['KODEVARIANT', 'KODEITEM'])
        col_nama_var = cari_kolom(df, ['NAMAVARIANT', 'NAMAITEM'])
        col_masuk = cari_kolom(df, ['MASUK'])
        col_keluar = cari_kolom(df, ['KELUAR'])
        col_unit = cari_kolom(df, ['UNIT', 'SATUAN'])
        col_status = cari_kolom(df, ['STATUS'])

        # Cari kolom Keterangan utama (bukan Keterangan Det)
        col_ket = None
        for col in df.columns:
            if col == col_ket_det:
                continue
            c_clean = re.sub(r'[^A-Z0-9]', '', str(col).upper())
            if c_clean == 'KETERANGAN' or ('KETERANGAN' in c_clean and 'DET' not in c_clean):
                col_ket = col
                break

        if not col_no_trans:
            continue

        df_rapi = pd.DataFrame()
        df_rapi['No Transaksi'] = df[col_no_trans].apply(bersihkan_teks)
        df_rapi['Tanggal'] = df[col_tgl] if col_tgl else ''
        df_rapi['Gudang'] = df[col_gudang].apply(rapikan_nama_gudang) if col_gudang else ''
        df_rapi['Transaksi Terkait'] = df[col_terkait].apply(bersihkan_teks) if col_terkait else ''
        df_rapi['Keterangan'] = df[col_ket].apply(bersihkan_teks) if col_ket else ''
        df_rapi['Keterangan Det'] = df[col_ket_det].apply(bersihkan_teks) if col_ket_det else ''
        df_rapi['Kode PIOB'] = df_rapi['Keterangan Det'].apply(ambil_kode_piob)
        df_rapi['Kode Variant'] = df[col_kode_var].apply(bersihkan_teks) if col_kode_var else ''
        df_rapi['Nama Variant'] = df[col_nama_var].apply(bersihkan_teks) if col_nama_var else ''
        df_rapi['Status Dokumen'] = df[col_status].apply(bersihkan_teks) if col_status else 'active'

        # Deteksi jenis transaksi dari No. Transaksi (RPBP atau MOV/PG)
        def _deteksi_jenis(no_t):
            up = str(no_t).upper()
            if 'RPBP' in up:
                return 'RPBP'
            if 'MOV' in up:
                return 'PG'
            return 'LAINNYA'

        df_rapi['Jenis Transaksi'] = df_rapi['No Transaksi'].apply(_deteksi_jenis)

        masuk_asli = df[col_masuk].apply(ubah_ke_angka) if col_masuk else pd.Series([0.0] * len(df))
        keluar_asli = df[col_keluar].apply(ubah_ke_angka) if col_keluar else pd.Series([0.0] * len(df))
        sat_asli = df[col_unit].apply(bersihkan_teks) if col_unit else pd.Series(['KG'] * len(df))

        masuk_konv, keluar_konv, sat_konv = [], [], []
        for m_a, k_a, s_a in zip(masuk_asli, keluar_asli, sat_asli):
            m_k, s_k = konversi_gram_ke_kg(m_a, s_a)
            k_k, _ = konversi_gram_ke_kg(k_a, s_a)
            masuk_konv.append(m_k)
            keluar_konv.append(k_k)
            sat_konv.append(s_k)

        df_rapi['Qty Masuk'] = masuk_konv
        df_rapi['Qty Keluar'] = keluar_konv
        df_rapi['Satuan'] = sat_konv
        df_rapi['Qty Masuk Asli'] = masuk_asli
        df_rapi['Qty Keluar Asli'] = keluar_asli
        df_rapi['Satuan Asli'] = sat_asli

        # Saring baris valid: No Transaksi tidak kosong & status active/approved
        df_rapi = df_rapi[
            (df_rapi['No Transaksi'] != '') &
            (df_rapi['Status Dokumen'].str.lower().isin(['active', 'approved', '']))
        ].reset_index(drop=True)

        if not df_rapi.empty:
            kumpulan_per_file.append((nama_file, df_rapi[kolom_hasil]))

    # Hapus duplikat lintas file per (Gudang, No Transaksi) -> simpan versi file terakhir
    posisi_terakhir = {}
    for idx_f, (nama_file, df_f) in enumerate(kumpulan_per_file):
        for _, r in df_f[['Gudang', 'No Transaksi']].drop_duplicates().iterrows():
            kunci = (r['Gudang'].upper(), r['No Transaksi'].upper())
            posisi_terakhir[kunci] = (idx_f, nama_file)

    catatan_ganda = []
    hasil_bersih = []
    for idx_f, (nama_file, df_f) in enumerate(kumpulan_per_file):
        kunci_baris = list(zip(df_f['Gudang'].str.upper(), df_f['No Transaksi'].str.upper()))
        mask_buang = [posisi_terakhir.get(k, (idx_f, nama_file))[0] != idx_f for k in kunci_baris]

        if any(mask_buang):
            df_dibuang = df_f[mask_buang]
            sudah_catat = set()
            for _, r in df_dibuang.iterrows():
                k = (r['Gudang'].upper(), r['No Transaksi'].upper())
                if k in sudah_catat:
                    continue
                sudah_catat.add(k)
                _, file_dipakai = posisi_terakhir[k]
                catatan_ganda.append({
                    'Sumber Data': f"Data Mutasi ERP ({r['Jenis Transaksi']})",
                    'Kode Transaksi': r['No Transaksi'],
                    'Tanggal': r['Tanggal'],
                    'Gudang': r['Gudang'],
                    'File Dihapus': nama_file,
                    'File Dipakai': file_dipakai,
                    'Keterangan': 'No. Transaksi ganda di gudang sama (otomatis pakai versi file terakhir)'
                })
            hasil_bersih.append(df_f[[not m for m in mask_buang]].reset_index(drop=True))
        else:
            hasil_bersih.append(df_f)

    df_final = pd.concat(hasil_bersih, ignore_index=True) if hasil_bersih else pd.DataFrame(columns=kolom_hasil)
    df_log = pd.DataFrame(catatan_ganda, columns=KOLOM_CATATAN_GANDA)
    return df_final, df_log


def bersihkan_data_memphis_sc(daftar_file_memphis):
    """
    Membersihkan dan menggabungkan file Master Memphis Softcone.
    - Otomatis membuang 1 baris total terakhir di setiap file.
    - Menghapus duplikat lintas file per (No. SPB, Kode PIOB) dengan mengambil versi file terakhir.
    """
    kolom_hasil = [
        'No SPB', 'Kode PIOB', 'Tanggal Memphis SC',
        'Nama Variant Memphis SC', 'Qty Memphis SC', 'Satuan Memphis SC'
    ]
    if not daftar_file_memphis:
        return pd.DataFrame(columns=kolom_hasil), pd.DataFrame(columns=KOLOM_CATATAN_GANDA)
    if not isinstance(daftar_file_memphis, list):
        daftar_file_memphis = [daftar_file_memphis]

    kumpulan_per_file = []
    for idx_f, file_up in enumerate(daftar_file_memphis):
        nama_file = getattr(file_up, 'name', f'File_Memphis_SC_{idx_f + 1}')
        try:
            df = _baca_excel_cari_header(
                file_up,
                ['NOSPB', 'NOOP', 'QTYKG', 'BENANG'],
                default_header=0
            )
        except Exception:
            continue
        if df.empty:
            continue

        # Hapus 1 baris terakhir (baris total berwarna abu-abu)
        if len(df) > 1:
            df = df.iloc[:-1].reset_index(drop=True)

        col_spb = cari_kolom(df, ['NOSPB', 'SPB'])
        col_op = cari_kolom(df, ['NOOP', 'KODEPIOB', 'PIOB', 'OP'])
        col_tgl = cari_kolom(df, ['TANGGAL', 'TGL', 'DATE'])
        col_benang = cari_kolom(df, ['BENANG', 'NAMAVARIANT', 'NAMAITEM', 'ITEM'])
        col_qty = cari_kolom(df, ['QTYKG', 'QTY', 'BERAT', 'JUMLAH'])
        col_satuan = cari_kolom(df, ['SATUAN', 'UNIT'])

        if not col_op:
            continue

        df_rapi = pd.DataFrame()
        df_rapi['No SPB'] = df[col_spb].apply(bersihkan_teks) if col_spb else ''
        df_rapi['Kode PIOB'] = df[col_op].apply(
            lambda x: ambil_kode_piob(x) or bersihkan_teks(x).upper()
        )
        df_rapi['Tanggal Memphis SC'] = df[col_tgl] if col_tgl else ''
        df_rapi['Nama Variant Memphis SC'] = df[col_benang].apply(bersihkan_teks) if col_benang else ''

        qty_asli = df[col_qty].apply(ubah_ke_angka) if col_qty else pd.Series([0.0] * len(df))
        sat_asli = df[col_satuan].apply(bersihkan_teks) if col_satuan else pd.Series(['KG'] * len(df))

        qty_konv, sat_konv = [], []
        for q_a, s_a in zip(qty_asli, sat_asli):
            q_k, s_k = konversi_gram_ke_kg(q_a, s_a)
            qty_konv.append(q_k)
            sat_konv.append(s_k)

        df_rapi['Qty Memphis SC'] = qty_konv
        df_rapi['Satuan Memphis SC'] = sat_konv

        df_rapi = df_rapi[
            (df_rapi['Kode PIOB'] != '') &
            (~df_rapi['Kode PIOB'].str.upper().str.startswith('TOTAL'))
        ].reset_index(drop=True)

        if not df_rapi.empty:
            kumpulan_per_file.append((nama_file, df_rapi[kolom_hasil]))

    # Hapus duplikat lintas file per (No SPB, Kode PIOB) -> simpan versi file terakhir
    posisi_terakhir = {}
    for idx_f, (nama_file, df_f) in enumerate(kumpulan_per_file):
        for _, r in df_f[['No SPB', 'Kode PIOB']].drop_duplicates().iterrows():
            kunci = (r['No SPB'].upper(), kunci_pencocokan(r['Kode PIOB']))
            posisi_terakhir[kunci] = (idx_f, nama_file)

    catatan_ganda = []
    hasil_bersih = []
    for idx_f, (nama_file, df_f) in enumerate(kumpulan_per_file):
        kunci_baris = [
            (spb.upper(), kunci_pencocokan(piob))
            for spb, piob in zip(df_f['No SPB'], df_f['Kode PIOB'])
        ]
        mask_buang = [posisi_terakhir.get(k, (idx_f, nama_file))[0] != idx_f for k in kunci_baris]

        if any(mask_buang):
            df_dibuang = df_f[mask_buang]
            sudah_catat = set()
            for _, r in df_dibuang.iterrows():
                k = (r['No SPB'].upper(), kunci_pencocokan(r['Kode PIOB']))
                if k in sudah_catat:
                    continue
                sudah_catat.add(k)
                _, file_dipakai = posisi_terakhir[k]
                catatan_ganda.append({
                    'Sumber Data': 'Data Memphis Softcone',
                    'Kode Transaksi': f"{r['No SPB']} | {r['Kode PIOB']}",
                    'Tanggal': r['Tanggal Memphis SC'],
                    'Gudang': 'Produksi Softcone',
                    'File Dihapus': nama_file,
                    'File Dipakai': file_dipakai,
                    'Keterangan': 'No. SPB & Kode PIOB ganda lintas file (otomatis pakai versi file terakhir)'
                })
            hasil_bersih.append(df_f[[not m for m in mask_buang]].reset_index(drop=True))
        else:
            hasil_bersih.append(df_f)

    df_final = pd.concat(hasil_bersih, ignore_index=True) if hasil_bersih else pd.DataFrame(columns=kolom_hasil)
    df_log = pd.DataFrame(catatan_ganda, columns=KOLOM_CATATAN_GANDA)
    return df_final, df_log


def gabung_catatan_ganda(daftar_log):
    valid = [d for d in daftar_log if d is not None and not d.empty]
    if not valid:
        return pd.DataFrame(columns=KOLOM_CATATAN_GANDA)
    return pd.concat(valid, ignore_index=True)

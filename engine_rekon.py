import pandas as pd
from itertools import combinations


def _rekon_transaksi_normal(df_b, df_o, col_b, col_o, tipe_str, toleransi_hari=10, toleransi_nominal=1.0):
    b_sub = df_b[df_b[col_b] > 0].copy().reset_index(drop=True)
    o_sub = df_o[df_o[col_o] > 0].copy().reset_index(drop=True)

    kolom_bank_eksklusif = {'Keterangan', 'Debet', 'Kredit', 'Saldo', 'Halaman', 'Sumber_File', 'No. Referensi'}
    o_sub = o_sub.drop(columns=[c for c in o_sub.columns if c in kolom_bank_eksklusif], errors='ignore')

    b_sub['id_b'], o_sub['id_o'] = b_sub.index, o_sub.index
    b_sub['dt_b'], o_sub['dt_o'] = pd.to_datetime(b_sub['Tanggal_Clean']), pd.to_datetime(o_sub['Tanggal_Clean'])

    # Tahap 1: Exact Match
    b_sub['seq'] = b_sub.groupby(['Tanggal_Clean', col_b]).cumcount()
    o_sub['seq'] = o_sub.groupby(['Tanggal_Clean', col_o]).cumcount()
    exact = pd.merge(
        b_sub, o_sub,
        left_on=['Tanggal_Clean', col_b, 'seq'],
        right_on=['Tanggal_Clean', col_o, 'seq'],
        how='inner'
    )
    exact['Status_Rekonsiliasi'] = 'MATCH (Cocok Sempurna)'
    used_b, used_o = set(exact['id_b']), set(exact['id_o'])

    # Tahap 2: Fuzzy Amount (Pembulatan & Kurs Valas)
    fuzzy_amt_rows = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        kandidat = o_sub[(o_sub['Tanggal_Clean'] == rb['Tanggal_Clean']) & (~o_sub['id_o'].isin(used_o))]
        for _, ro in kandidat.iterrows():
            selisih = abs(rb[col_b] - ro[col_o])
            is_valas = ('$' in str(ro.get('Label', ''))) or ('€' in str(ro.get('Label', '')))
            if selisih <= (500 if is_valas else toleransi_nominal):
                used_b.add(rb['id_b'])
                used_o.add(ro['id_o'])
                ket = f"Selisih Kurs Valas Rp{selisih:,.0f}" if is_valas else f"Selisih Pembulatan Rp{selisih:,.2f}"
                fuzzy_amt_rows.append({**rb.to_dict(), **ro.to_dict(), 'Status_Rekonsiliasi': f'MATCH (Cocok - {ket})'})
                break

    # Tahap 3: Fuzzy Date
    fuzzy_date_rows = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        kandidat = o_sub[(~o_sub['id_o'].isin(used_o)) & ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= toleransi_hari)]
        cocok = kandidat[(kandidat[col_o] - rb[col_b]).abs() <= toleransi_nominal]
        if not cocok.empty:
            ro = cocok.assign(jarak=(cocok['dt_o'] - rb['dt_b']).abs()).sort_values('jarak').iloc[0]
            used_b.add(rb['id_b'])
            used_o.add(ro['id_o'])
            beda_hari = int((rb['dt_b'] - ro['dt_o']).days)
            gabung = {**rb.to_dict(), **ro.to_dict(), 'Tanggal_Clean': rb['Tanggal_Clean']}
            gabung['Status_Rekonsiliasi'] = f'MATCH (Cocok - Beda Tanggal {beda_hari:+d} Hari | Tgl Odoo: {ro["Tanggal_Clean"]})'
            fuzzy_date_rows.append(gabung)
    # Tahap 4A: Split Match (Banyak Bank -> 1 GL, dibatasi maks 15 kandidat agar anti-freeze)
    split_bank_to_gl = []
    for _, ro in o_sub[~o_sub['id_o'].isin(used_o)].iterrows():
        kandidat_b = b_sub[
            (~b_sub['id_b'].isin(used_b))
            & ((b_sub['dt_b'] - ro['dt_o']).abs().dt.days <= toleransi_hari)
            & (b_sub[col_b] < ro[col_o] + toleransi_nominal)
        ]
        if 2 <= len(kandidat_b) <= 15:
            rows_list = [r for _, r in kandidat_b.iterrows()]
            ketemu = False
            for k in range(2, min(len(rows_list), 6) + 1):
                for comb in combinations(rows_list, k):
                    if abs(sum(item[col_b] for item in comb) - ro[col_o]) <= toleransi_nominal:
                        status_gab = f'MATCH (Gabungan {k} Trx Bank -> 1 Trx Odoo | Tgl Odoo: {ro["Tanggal_Clean"]})'
                        for idx_g, rb_item in enumerate(comb):
                            used_b.add(rb_item['id_b'])
                            rd = rb_item.to_dict()
                            if idx_g == 0:
                                rd.update({key: val for key, val in ro.to_dict().items() if key not in ['Tanggal_Clean', col_b, 'Saldo']})
                            rd['Status_Rekonsiliasi'] = status_gab
                            split_bank_to_gl.append(rd)
                        used_o.add(ro['id_o'])
                        ketemu = True
                        break
                if ketemu:
                    break

    # Tahap 4B: Split Match (1 Bank -> Banyak GL)
    split_gl_to_bank = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        kandidat_o = o_sub[
            (~o_sub['id_o'].isin(used_o))
            & ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= toleransi_hari)
            & (o_sub[col_o] < rb[col_b] + toleransi_nominal)
        ]
        if 2 <= len(kandidat_o) <= 15:
            rows_list = [r for _, r in kandidat_o.iterrows()]
            ketemu = False
            for k in range(2, min(len(rows_list), 6) + 1):
                for comb in combinations(rows_list, k):
                    if abs(sum(item[col_o] for item in comb) - rb[col_b]) <= toleransi_nominal:
                        status_gab = f'MATCH (1 Trx Bank -> Gabungan {k} Trx Odoo | Tgl Bank: {rb["Tanggal_Clean"]})'
                        for idx_g, ro_item in enumerate(comb):
                            used_o.add(ro_item['id_o'])
                            rd = ro_item.to_dict()
                            gabung = (
                                {**rb.to_dict(), **rd, 'Tanggal_Clean': rb['Tanggal_Clean']}
                                if idx_g == 0
                                else {**rd, 'Tanggal_Clean': ro_item['Tanggal_Clean'], 'Debet': 0.0, 'Kredit': 0.0}
                            )
                            gabung['Status_Rekonsiliasi'] = status_gab
                            split_gl_to_bank.append(gabung)
                        used_b.add(rb['id_b'])
                        ketemu = True
                        break
                if ketemu:
                    break

    unmatched_b = b_sub[~b_sub['id_b'].isin(used_b)].copy()
    unmatched_b['Status_Rekonsiliasi'] = 'HANYA DI BANK (Unrecorded Expense)' if tipe_str == 'Keluar' else 'HANYA DI BANK (Unrecorded Deposit)'
    unmatched_o = o_sub[~o_sub['id_o'].isin(used_o)].copy()
    unmatched_o['Status_Rekonsiliasi'] = 'HANYA DI ODOO (Outstanding Payment)' if tipe_str == 'Keluar' else 'HANYA DI ODOO (Deposit in Transit)'

    res = pd.concat(
        [exact, pd.DataFrame(fuzzy_amt_rows), pd.DataFrame(fuzzy_date_rows), pd.DataFrame(split_bank_to_gl), pd.DataFrame(split_gl_to_bank), unmatched_b, unmatched_o],
        ignore_index=True
    )
    if not res.empty:
        res['Tipe'] = tipe_str
    return res
def jalankan_mesin_rekonsiliasi(df_bank_raw, df_odoo_raw, bank_pilihan="BNI Direct"):
    df_odoo_raw['Tanggal_Clean'] = pd.to_datetime(df_odoo_raw['Date'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_odoo_raw['Debit'] = pd.to_numeric(df_odoo_raw['Debit'], errors='coerce').fillna(0)
    df_odoo_raw['Credit'] = pd.to_numeric(df_odoo_raw['Credit'], errors='coerce').fillna(0)

    baris_header_odoo = df_odoo_raw[df_odoo_raw['Tanggal_Clean'].isna()]
    df_odoo = df_odoo_raw[df_odoo_raw['Tanggal_Clean'].notna()].copy()

    mask_valid_gl = ~df_odoo['Label'].astype(str).str.strip().str.upper().isin(['TOTAL', 'GRAND TOTAL', 'JUMLAH', 'SALDO AWAL'])
    df_odoo = df_odoo[mask_valid_gl].copy()

    total_debit_bawaan = baris_header_odoo['Debit'].sum() if not baris_header_odoo.empty else df_odoo['Debit'].sum()
    total_credit_bawaan = baris_header_odoo['Credit'].sum() if not baris_header_odoo.empty else df_odoo['Credit'].sum()

    df_bank_raw['Tanggal_Clean'] = pd.to_datetime(df_bank_raw['Tanggal'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_bank = df_bank_raw[df_bank_raw['Tanggal_Clean'].notna()].copy()
    df_bank['Debet'] = pd.to_numeric(df_bank['Debet'], errors='coerce').fillna(0)
    df_bank['Kredit'] = pd.to_numeric(df_bank['Kredit'], errors='coerce').fillna(0)

    df_bank['Keterangan_Upper'] = df_bank['Keterangan'].astype(str).str.strip().str.upper()
    df_odoo['Label_Upper'] = df_odoo['Label'].astype(str).str.strip().str.upper()

    if bank_pilihan == "BNI Direct":
        filter_bank_fee = (
            (
                df_bank['Keterangan_Upper'].str.contains('BIAYA TRANSFER BNI|BY TRX BIFAST|BY TRX ATM PRIMA|TRANSACTION FEE|BIAYA ADM|BY ADM|BY ADMINISTRASI|TRANSFER FEE|INHOUSETRF KE GNC')
                & ~df_bank['Keterangan_Upper'].str.contains('TRANSFER KE|PEMINDAHAN')
                & (df_bank['Debet'] > 0) & (df_bank['Debet'] <= 50000)
            )
            | (df_bank['Debet'].isin([600, 2500, 6500]))

            | (df_bank['Keterangan_Upper'].str.contains('RTGS KE|PEMBBN. 1 BH RTGS|BIAYA 1 RTGS|BIAYA RTGS') & (df_bank['Debet'] == 30000))
            | (df_bank['Keterangan_Upper'].str.contains('BY CEK|BUKU CEK') & (df_bank['Debet'] > 0) & (df_bank['Debet'] <= 250000))
        )
        toleransi_hari = 10
    else:
        filter_bank_fee = (
            (df_bank['Debet'] > 0) & (df_bank['Debet'] <= 25000) & (
                df_bank['Keterangan_Upper'].str.startswith('BIAYA ADM')
                | df_bank['Keterangan_Upper'].str.startswith('CLEARING FEE')

                | df_bank['Keterangan_Upper'].str.contains('TRANSACTION FEE|INHOUSETRF KE GNC')
                | (df_bank['Keterangan_Upper'].str.startswith('UBP') & (df_bank['Debet'] <= 10000))
            )
        )
        toleransi_hari = 15

    filter_odoo_fee = (
        df_odoo['Label_Upper'].str.contains('BY TRANSFER|BIAYA ADM|BY ADMINISTRASI|BIAYA RTGS|BY CEK|BUKU CEK|ADM MAN|ADM BNI')
        & ~df_odoo['Label_Upper'].str.contains('NET JAGIR|VENDOR PAYMENT')
        & (df_odoo['Credit'] > 0)
    )

    df_bank_fee_sub = df_bank[filter_bank_fee].copy()
    df_odoo_fee_sub = df_odoo[filter_odoo_fee].copy()
    df_bank_fee_sub['Bulan_Fee'] = df_bank_fee_sub['Tanggal_Clean'].str[:7]
    df_odoo_fee_sub['Bulan_Fee'] = df_odoo_fee_sub['Tanggal_Clean'].str[:7]

    semua_bulan_fee = sorted(set(df_bank_fee_sub['Bulan_Fee'].dropna()) | set(df_odoo_fee_sub['Bulan_Fee'].dropna()))
    rekon_fee_rows = []
    for bln in semua_bulan_fee:
        b_sub_bln = df_bank_fee_sub[df_bank_fee_sub['Bulan_Fee'] == bln]
        o_sub_bln = df_odoo_fee_sub[df_odoo_fee_sub['Bulan_Fee'] == bln]
        total_fee_bank = b_sub_bln['Debet'].sum()
        total_fee_odoo = o_sub_bln['Credit'].sum()
        tgl_fee = b_sub_bln['Tanggal_Clean'].max() if not b_sub_bln.empty else o_sub_bln['Tanggal_Clean'].max()
        status_fee = 'MATCH (Total Biaya Admin Cocok)' if round(total_fee_bank, 2) == round(total_fee_odoo, 2) else 'SELISIH BIAYA ADMIN'
        rekon_fee_rows.append({
            'Tanggal_Clean': tgl_fee, 'Status_Rekonsiliasi': status_fee, 'Tipe': 'Keluar (Total Fee)',
            'Keterangan': f"Akumulasi Biaya Transfer, Admin Bank, dan Buku Cek Koran [{bln}] (Total: Rp{total_fee_bank:,.2f})",
            'Debet': total_fee_bank, 'Kredit': 0.0,
            'Label': f"Total Catatan Admin di Odoo [{bln}] (Total: Rp{total_fee_odoo:,.2f})",
            'Credit': total_fee_odoo, 'Debit': 0.0
        })
    df_rekon_fee = pd.DataFrame(rekon_fee_rows)

    is_bunga_murni = (
        df_bank['Keterangan_Upper'].str.contains(r'JASA GIRO|\bBUNGA\b', regex=True)
        & ~df_bank['Keterangan_Upper'].str.contains('TABUNGAN|TRANSFER DARI|PAPAN|ANGGREK')
        & (df_bank['Kredit'] > 0)
    )
    is_pajak_murni = (df_bank['Keterangan_Upper'].isin(['PAJAK', 'PPH'])) & (df_bank['Debet'] > 0)
    filter_bunga_pajak_bank = is_bunga_murni | is_pajak_murni
    filter_odoo_jagir = df_odoo['Label_Upper'].str.contains('NET JAGIR')

    jagir_rows = []
    for _, rb in df_bank[filter_bunga_pajak_bank].iterrows():
        r_dict = rb.to_dict()
        r_dict['Status_Rekonsiliasi'] = 'NETTING JAGIR (Komponen Bunga/Pajak vs GL)'
        r_dict['Tipe'] = 'Masuk (Bunga)' if rb['Kredit'] > 0 else 'Keluar (Pajak Bunga)'
        jagir_rows.append(r_dict)

    for _, ro in df_odoo[filter_odoo_jagir].iterrows():
        r_dict = ro.to_dict()
        r_dict['Status_Rekonsiliasi'] = 'NETTING JAGIR (Komponen Bunga/Pajak vs GL)'
        r_dict['Tipe'] = 'Masuk (Netto GL)'
        jagir_rows.append(r_dict)
    df_rekon_jagir = pd.DataFrame(jagir_rows)

    df_bank_normal = df_bank[~filter_bank_fee & ~filter_bunga_pajak_bank].copy().reset_index(drop=True)
    df_odoo_normal = df_odoo[~filter_odoo_fee & ~filter_odoo_jagir].copy().reset_index(drop=True)

    rekon_keluar = _rekon_transaksi_normal(df_bank_normal, df_odoo_normal, 'Debet', 'Credit', 'Keluar', toleransi_hari=toleransi_hari)
    rekon_masuk = _rekon_transaksi_normal(df_bank_normal, df_odoo_normal, 'Kredit', 'Debit', 'Masuk', toleransi_hari=toleransi_hari)
    df_total_normal = pd.concat([rekon_keluar, rekon_masuk], ignore_index=True).reset_index(drop=True)

    if not df_total_normal.empty:
        idx_bank_out = df_total_normal[df_total_normal['Status_Rekonsiliasi'] == 'HANYA DI BANK (Unrecorded Expense)'].index
        idx_bank_in = df_total_normal[df_total_normal['Status_Rekonsiliasi'] == 'HANYA DI BANK (Unrecorded Deposit)'].index
        used_in = set()
        for i_out in idx_bank_out:
            r_out = df_total_normal.loc[i_out]
            for i_in in idx_bank_in:
                if i_in in used_in:
                    continue
                r_in = df_total_normal.loc[i_in]
                if abs((pd.to_datetime(r_in['Tanggal_Clean']) - pd.to_datetime(r_out['Tanggal_Clean'])).days) <= 3 and abs(r_in['Kredit'] - r_out['Debet']) <= 1:
                    used_in.add(i_in)
                    df_total_normal.at[i_out, 'Status_Rekonsiliasi'] = f"KONTRA BANK (Reversal / Lawan Tgl {r_in['Tanggal_Clean']})"
                    df_total_normal.at[i_in, 'Status_Rekonsiliasi'] = f"KONTRA BANK (Reversal / Lawan Tgl {r_out['Tanggal_Clean']})"
                    break

    df_laporan_akhir = pd.concat([df_total_normal, df_rekon_jagir, df_rekon_fee], ignore_index=True)
    kolom_laporan = [c for c in ['Tanggal_Clean', 'Status_Rekonsiliasi', 'Tipe', 'Keterangan', 'Debet', 'Kredit', 'Saldo', 'Number', 'Partner', 'Label', 'Debit', 'Credit'] if c in df_laporan_akhir.columns]
    df_laporan_final = df_laporan_akhir[kolom_laporan].drop_duplicates(subset=['Tanggal_Clean', 'Keterangan', 'Debet', 'Number', 'Credit'], keep='first').sort_values(by='Tanggal_Clean').reset_index(drop=True)

    pdf_deb_asli = df_bank_raw.attrs.get('total_debet_pdf')
    pdf_crd_asli = df_bank_raw.attrs.get('total_kredit_pdf')
    total_debet_bank_asli = pdf_deb_asli if pdf_deb_asli is not None else df_bank['Debet'].sum()
    total_kredit_bank_asli = pdf_crd_asli if pdf_crd_asli is not None else df_bank['Kredit'].sum()

    total_debit_rekon, total_credit_rekon = df_laporan_final['Debit'].fillna(0).sum(), df_laporan_final['Credit'].fillna(0).sum()
    selisih_debit_odoo, selisih_credit_odoo = round(total_debit_rekon - total_debit_bawaan, 2), round(total_credit_rekon - total_credit_bawaan, 2)
    total_debet_bank_rekon = round(df_laporan_final['Debet'].fillna(0).sum(), 2)
    total_kredit_bank_rekon = round(df_laporan_final['Kredit'].fillna(0).sum(), 2)
    selisih_debet_bank, selisih_kredit_bank = round(total_debet_bank_rekon - total_debet_bank_asli, 2), round(total_kredit_bank_rekon - total_kredit_bank_asli, 2)

    pesan_audit = (
        "OKE 100% - Total Bank & Total Odoo Hasil Rekon SAMA PERSIS dengan Data Asli!"
        if (selisih_debit_odoo == 0 and selisih_credit_odoo == 0 and selisih_debet_bank == 0 and selisih_kredit_bank == 0)
        else f"CEK SELISIH! (Bank: {selisih_debet_bank:,.2f}/{selisih_kredit_bank:,.2f} | Odoo: {selisih_debit_odoo:,.2f}/{selisih_credit_odoo:,.2f})"
    )

    baris_audit = pd.DataFrame([
        {'Tanggal_Clean': 'TOTAL REKON', 'Status_Rekonsiliasi': 'SUM Hasil Rekon (Termasuk Netting Pajak)', 'Debet': total_debet_bank_rekon, 'Kredit': total_kredit_bank_rekon, 'Debit': total_debit_rekon, 'Credit': total_credit_rekon},
        {'Tanggal_Clean': 'TOTAL ASLI', 'Status_Rekonsiliasi': 'Total Asli Rekening Koran & Odoo', 'Debet': total_debet_bank_asli, 'Kredit': total_kredit_bank_asli, 'Debit': total_debit_bawaan, 'Credit': total_credit_bawaan},
        {'Tanggal_Clean': 'STATUS AUDIT', 'Status_Rekonsiliasi': pesan_audit, 'Debet': selisih_debet_bank, 'Kredit': selisih_kredit_bank, 'Debit': selisih_debit_odoo, 'Credit': selisih_credit_odoo}
    ])

    df_export = pd.concat([df_laporan_final, baris_audit], ignore_index=True)
    return df_export, df_laporan_final, pesan_audit


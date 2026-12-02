import pdfplumber
import pandas as pd
import re
from datetime import datetime
from itertools import combinations


def clean_num_bni(val_str):
    if not val_str:
        return 0.0
    s = re.sub(r"[^\d\.\-]", "", str(val_str).replace(",", ""))
    try:
        return float(s)
    except ValueError:
        return 0.0


def ekstrak_pdf_bni(pdf_file):
    transactions = []
    full_text = ""

    with pdfplumber.open(pdf_file) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            full_text += "\n" + text
            words = page.extract_words()

            # Cari posisi header tabel agar tidak membaca kop surat atas
            header_tops = [
                w["top"] for w in words
                if w["text"].lower() in ("posting", "description", "balance", "keterangan", "saldo")
                and w["top"] < 300
            ]
            header_y = max(header_tops) if header_tops else 110

            # Temukan semua tanggal berformat DD/MM/YYYY di kolom kiri (x0 < 120)
            raw_anchors = []
            for w in words:
                if w["top"] > header_y + 2 and w["x0"] < 120:
                    if re.fullmatch(r"\d{2}/\d{2}/\d{4}", w["text"]):
                        raw_anchors.append((w["top"], w["text"]))

            raw_anchors.sort(key=lambda x: x[0])

            # Gabungkan tanggal yang berada pada baris yang sama (Posting Date & Value Date)
            anchors = []
            for top_v, dt_s in raw_anchors:
                if not anchors or abs(top_v - anchors[-1][0]) > 8:
                    anchors.append((top_v, dt_s))

            for i, (anchor_y, date_str) in enumerate(anchors):
                y_start = anchor_y - 4
                if i + 1 < len(anchors):
                    y_end = anchors[i + 1][0] - 4
                else:
                    footer_tops = [
                        w["top"] for w in words
                        if w["top"] > anchor_y and w["text"].lower() in ("ending", "total", "saldo")
                        and w["x0"] < 300
                    ]
                    y_end = min(footer_tops) - 3 if footer_tops else page.height - 35

                parsed_date = datetime.strptime(date_str, "%d/%m/%Y")

                # Ambil semua kata dalam blok transaksi ini
                blk = [w for w in words if y_start <= w["top"] < y_end]
                blk.sort(key=lambda w: (round(w["top"] / 2.5), w["x0"]))

                # Cari semua angka nominal berformat 1,234.56 atau 0.00 di dalam blok
                amt_candidates = [
                    w for w in blk
                    if w["x0"] >= 300 and re.fullmatch(r"\d{1,3}(?:,\d{3})*\.\d{2}", w["text"])
                ]
                amt_candidates.sort(key=lambda w: (round(w["top"] / 2.5), w["x0"]))

                debet_val, kredit_val, saldo_val = 0.0, 0.0, 0.0
                if len(amt_candidates) >= 2:
                    mutasi_w = amt_candidates[0]
                    saldo_w = amt_candidates[-1]
                    mutasi_val = clean_num_bni(mutasi_w["text"])
                    saldo_val = clean_num_bni(saldo_w["text"])

                    # Cek apakah ada huruf D atau K di dekat angka mutasi
                    dk_near = [
                        w["text"].upper() for w in blk
                        if abs(w["top"] - mutasi_w["top"]) < 8
                        and w["x0"] > mutasi_w["x0"]
                        and w["text"].upper() in ("D", "K", "DB", "CR")
                    ]
                    if dk_near:
                        if dk_near[0] in ("K", "CR"):
                            kredit_val = mutasi_val
                        else:
                            debet_val = mutasi_val
                    else:
                        # Fallback berdasarkan posisi koordinat x0 kolom Debet vs Kredit
                        if mutasi_w["x0"] < 420:
                            debet_val = mutasi_val
                        else:
                            kredit_val = mutasi_val

                # Susun keterangan bersih (buang tanggal, jam, journal, dan angka nominal kanan)
                desc_parts = []
                for w in blk:
                    if w["x0"] < 140 or w["x0"] >= 350:
                        continue
                    txt = w["text"]
                    if re.fullmatch(r"\d{2}/\d{2}/\d{4}", txt) or re.fullmatch(r"\d{2}:\d{2}:\d{2}", txt):
                        continue
                    if re.fullmatch(r"\d{1,3}(?:,\d{3})*\.\d{2}", txt):
                        continue
                    desc_parts.append(txt)

                ket_clean = re.sub(r"\s+", " ", " ".join(desc_parts)).strip()

                transactions.append({
                    "Tanggal": parsed_date,
                    "Keterangan": ket_clean,
                    "Debet": debet_val,
                    "Kredit": kredit_val,
                    "Saldo": saldo_val,
                    "Halaman": page_number
                })
    df = pd.DataFrame(transactions)
    if df.empty:
        raise ValueError("Tidak ditemukan transaksi pada PDF BNI Direct.")

    df = df[(df["Debet"] != 0) | (df["Kredit"] != 0) | (df["Saldo"] != 0)].reset_index(drop=True)

    # Validasi saldo berjalan
    errors = []
    opening_balance = 0.0
    closing_balance = df["Saldo"].iloc[-1] if not df.empty else 0.0

    if not df.empty:
        first_row = df.iloc[0]
        opening_balance = round(first_row["Saldo"] - first_row["Kredit"] + first_row["Debet"], 2)
        calc_bal = opening_balance
        for idx, r in df.iterrows():
            calc_bal = round(calc_bal + r["Kredit"] - r["Debet"], 2)
            diff = round(calc_bal - r["Saldo"], 2)
            if abs(diff) > 0.01:
                errors.append({
                    "Baris": idx + 1,
                    "Tanggal": str(r["Tanggal"]),
                    "Halaman": r["Halaman"],
                    "Keterangan": r["Keterangan"],
                    "Saldo Hitungan": calc_bal,
                    "Saldo PDF": r["Saldo"],
                    "Selisih": diff
                })

    return df, opening_balance, closing_balance, errors


def rekon_lengkap_bni(df_bank_norm, df_odoo_norm, col_b, col_o, tipe_str, toleransi_hari=15, toleransi_nominal=1.0):
    b_sub = df_bank_norm[df_bank_norm[col_b] > 0].copy().reset_index(drop=True)
    o_sub = df_odoo_norm[df_odoo_norm[col_o] > 0].copy().reset_index(drop=True)
    b_sub['id_b'] = b_sub.index
    o_sub['id_o'] = o_sub.index
    b_sub['dt_b'] = pd.to_datetime(b_sub['Tanggal_Clean'])
    o_sub['dt_o'] = pd.to_datetime(o_sub['Tanggal_Clean'])

    used_b, used_o = set(), set()
    matched_rows = []

    # TAHAP 1: Exact Match (Tanggal Sama & Nominal Cocok dalam Toleransi Rp 1)
    for _, rb in b_sub.iterrows():
        kandidat = o_sub[
            (~o_sub['id_o'].isin(used_o)) &
            (o_sub['Tanggal_Clean'] == rb['Tanggal_Clean']) &
            ((o_sub[col_o] - rb[col_b]).abs() <= toleransi_nominal)
        ]
        if not kandidat.empty:
            ro = kandidat.iloc[0]
            used_b.add(rb['id_b'])
            used_o.add(ro['id_o'])
            selisih = round(rb[col_b] - ro[col_o], 2)
            gabung = {**rb.to_dict(), **ro.to_dict(), 'Tanggal_Clean': rb['Tanggal_Clean']}
            if selisih == 0:
                gabung['Status_Rekonsiliasi'] = 'MATCH (Cocok Sempurna)'
            else:
                gabung['Status_Rekonsiliasi'] = f'MATCH (Cocok - Selisih Pembulatan Rp {selisih:+.2f})'
            matched_rows.append(gabung)

    # TAHAP 2: Fuzzy Date Match (Beda Tanggal hingga ±15 Hari & Nominal Cocok dalam Toleransi Rp 1)
    fuzzy_date_rows = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        kandidat = o_sub[
            (~o_sub['id_o'].isin(used_o)) &
            ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= toleransi_hari)
        ]
        cocok = kandidat[(kandidat[col_o] - rb[col_b]).abs() <= toleransi_nominal]
        if not cocok.empty:
            ro = cocok.assign(jarak=(cocok['dt_o'] - rb['dt_b']).abs()).sort_values('jarak').iloc[0]
            used_b.add(rb['id_b'])
            used_o.add(ro['id_o'])
            beda_hari = int((rb['dt_b'] - ro['dt_o']).days)
            gabung = {**rb.to_dict(), **ro.to_dict(), 'Tanggal_Clean': rb['Tanggal_Clean']}
            gabung['Status_Rekonsiliasi'] = f'MATCH (Cocok - Beda Tanggal {beda_hari:+d} Hari | Tgl GL: {ro["Tanggal_Clean"]})'
            fuzzy_date_rows.append(gabung)
    # TAHAP 3A: Split Match (Gabungan Beberapa Transaksi Bank -> 1 Transaksi GL)
    split_bank_to_gl_rows = []
    for _, ro in o_sub[~o_sub['id_o'].isin(used_o)].iterrows():
        grup_b = b_sub[
            (~b_sub['id_b'].isin(used_b)) &
            ((b_sub['dt_b'] - ro['dt_o']).abs().dt.days <= toleransi_hari) &
            (b_sub[col_b] < ro[col_o] + toleransi_nominal)
        ]
        if 2 <= len(grup_b) <= 12:
            rows_list = [r for _, r in grup_b.iterrows()]
            found = False
            for k in range(2, min(len(rows_list) + 1, 7)):
                for comb in combinations(rows_list, k):
                    if abs(sum(item[col_b] for item in comb) - ro[col_o]) <= toleransi_nominal:
                        for idx_g, rb_item in enumerate(comb):
                            used_b.add(rb_item['id_b'])
                            rd = rb_item.to_dict()
                            if idx_g == 0:
                                gabung = {**rd, **ro.to_dict(), 'Tanggal_Clean': rb_item['Tanggal_Clean']}
                            else:
                                gabung = {**rd, 'Tanggal_Clean': rb_item['Tanggal_Clean'], 'Debit': 0.0, 'Credit': 0.0}
                            gabung['Status_Rekonsiliasi'] = f'MATCH (Gabungan {len(comb)} Transaksi Bank -> 1 GL)'
                            split_bank_to_gl_rows.append(gabung)
                        used_o.add(ro['id_o'])
                        found = True
                        break
                if found:
                    break

    # TAHAP 3B: Split Match (1 Transaksi Bank -> Gabungan Beberapa Transaksi GL)
    split_gl_to_bank_rows = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        grup_o = o_sub[
            (~o_sub['id_o'].isin(used_o)) &
            ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= toleransi_hari) &
            (o_sub[col_o] < rb[col_b] + toleransi_nominal)
        ]
        if 2 <= len(grup_o) <= 12:
            rows_list = [r for _, r in grup_o.iterrows()]
            found = False
            for k in range(2, min(len(rows_list) + 1, 7)):
                for comb in combinations(rows_list, k):
                    if abs(sum(item[col_o] for item in comb) - rb[col_b]) <= toleransi_nominal:
                        for idx_g, ro_item in enumerate(comb):
                            used_o.add(ro_item['id_o'])
                            rd = ro_item.to_dict()
                            if idx_g == 0:
                                gabung = {**rb.to_dict(), **rd, 'Tanggal_Clean': rb['Tanggal_Clean']}
                            else:
                                gabung = {**rd, 'Tanggal_Clean': ro_item['Tanggal_Clean'], 'Debet': 0.0, 'Kredit': 0.0}
                            gabung['Status_Rekonsiliasi'] = f'MATCH (1 Bank -> Gabungan {len(comb)} Transaksi GL)'
                            split_gl_to_bank_rows.append(gabung)
                        used_b.add(rb['id_b'])
                        found = True
                        break
                if found:
                    break

    # TAHAP 4: Sisa Unmatched (Hanya di Bank / Hanya di General Ledger)
    sisa_b = b_sub[~b_sub['id_b'].isin(used_b)].copy()
    sisa_b['Status_Rekonsiliasi'] = 'HANYA DI BANK (Unrecorded Expense)' if tipe_str == 'Keluar' else 'HANYA DI BANK (Unrecorded Deposit)'

    sisa_o = o_sub[~o_sub['id_o'].isin(used_o)].copy()
    sisa_o['Status_Rekonsiliasi'] = 'HANYA DI GENERAL LEDGER (Outstanding Payment)' if tipe_str == 'Keluar' else 'HANYA DI GENERAL LEDGER (Deposit in Transit)'

    hasil = pd.concat([
        pd.DataFrame(matched_rows),
        pd.DataFrame(fuzzy_date_rows),
        pd.DataFrame(split_bank_to_gl_rows),
        pd.DataFrame(split_gl_to_bank_rows),
        sisa_b,
        sisa_o
    ], ignore_index=True)

    if not hasil.empty:
        hasil['Tipe'] = tipe_str
    return hasil
def proses_rekonsiliasi_bni(df_bank_raw, df_odoo_raw):
    df_odoo_raw['Tanggal_Clean'] = pd.to_datetime(df_odoo_raw['Date'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_odoo_raw['Debit'] = pd.to_numeric(df_odoo_raw['Debit'], errors='coerce').fillna(0)
    df_odoo_raw['Credit'] = pd.to_numeric(df_odoo_raw['Credit'], errors='coerce').fillna(0)

    baris_header_odoo = df_odoo_raw[df_odoo_raw['Tanggal_Clean'].isna()]
    total_debit_bawaan = baris_header_odoo['Debit'].sum() if not baris_header_odoo.empty else df_odoo_raw['Debit'].sum()
    total_credit_bawaan = baris_header_odoo['Credit'].sum() if not baris_header_odoo.empty else df_odoo_raw['Credit'].sum()

    df_bank_raw['Tanggal_Clean'] = pd.to_datetime(df_bank_raw['Tanggal'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_bank = df_bank_raw[df_bank_raw['Tanggal_Clean'].notna()].copy()
    df_odoo = df_odoo_raw[df_odoo_raw['Tanggal_Clean'].notna()].copy()

    df_bank['Debet'] = pd.to_numeric(df_bank['Debet'], errors='coerce').fillna(0)
    df_bank['Kredit'] = pd.to_numeric(df_bank['Kredit'], errors='coerce').fillna(0)
    df_bank['Keterangan_Upper'] = df_bank['Keterangan'].astype(str).str.strip().str.upper()
    df_odoo['Label_Upper'] = df_odoo['Label'].astype(str).str.strip().str.upper()

    # 1. Akumulasi Biaya Admin & Transfer BNI (Ketat: hanya biaya resmi bank <= Rp 50.000, bukan transfer vendor)
    filter_bank_fee = (
        (df_bank['Debet'] > 0) &
        (df_bank['Debet'] <= 50000) &
        df_bank['Keterangan_Upper'].str.contains(
            r'^(?:BIAYA\s+ADM|BY\s+ADM|BY\s+ADMINISTRASI|BIAYA\s+TRANSFER|BY\s+TRANSFER|BIAYA\s+RTGS|BY\s+RTGS|BIAYA\s+SKN|BY\s+SKN|BIAYA\s+MATERAI|BY\s+MATERAI|BIAYA\s+KLIRING|BY\s+KLIRING)'
        ) &
        ~df_bank['Keterangan_Upper'].str.contains('TRANSFER KE|PEMINDAHAN')
    )

    filter_odoo_fee = (
        df_odoo['Label_Upper'].str.contains('BY TRANSFER|BIAYA ADM|BY ADMINISTRASI|BIAYA RTGS|ADM BNI|ADM MAN')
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
            'Tanggal_Clean': tgl_fee,
            'Status_Rekonsiliasi': status_fee, 'Tipe': 'Keluar (Total Fee)',
            'Keterangan': f"Akumulasi Biaya Transfer & Admin Bank Koran [{bln}] (Total: Rp{total_fee_bank:,.2f})",
            'Debet': total_fee_bank, 'Kredit': 0.0,
            'Label': f"Total Catatan Admin di GL [{bln}] (Total: Rp{total_fee_odoo:,.2f})",
            'Credit': total_fee_odoo, 'Debit': 0.0
        })
    df_rekon_fee = pd.DataFrame(rekon_fee_rows)

    # 2. Net Jagir Akhir Bulan (Jasa Giro / Bunga vs PPH)
    filter_bunga_pajak_bank = df_bank['Keterangan_Upper'].str.contains('JASA GIRO|BUNGA|PPH|PAJAK')
    filter_odoo_jagir = df_odoo['Label_Upper'].str.contains('NET JAGIR|JASA GIRO')

    jagir_rows = []
    val_pajak_total_jagir = 0.0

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

    # 3. Transaksi Normal (Exact + Fuzzy Date ±15 Hari + Split Match + Toleransi Rp 1)
    filter_bank_normal = ~filter_bank_fee & ~filter_bunga_pajak_bank
    df_bank_normal = df_bank[filter_bank_normal].copy()

    filter_odoo_normal = ~filter_odoo_fee & ~filter_odoo_jagir
    df_odoo_normal = df_odoo[filter_odoo_normal].copy()

    rekon_keluar = rekon_lengkap_bni(df_bank_normal, df_odoo_normal, 'Debet', 'Credit', 'Keluar', toleransi_hari=15, toleransi_nominal=1.0)
    rekon_masuk = rekon_lengkap_bni(df_bank_normal, df_odoo_normal, 'Kredit', 'Debit', 'Masuk', toleransi_hari=15, toleransi_nominal=1.0)

    df_total_normal = pd.concat([rekon_keluar, rekon_masuk], ignore_index=True)

    # 4. Gabungkan Laporan & Audit Cross-Check Total Bank + Total GL
    df_laporan_akhir = pd.concat([df_total_normal, df_rekon_jagir, df_rekon_fee], ignore_index=True)
    kolom_laporan = ['Tanggal_Clean', 'Status_Rekonsiliasi', 'Tipe', 'Keterangan', 'Debet', 'Kredit', 'Saldo', 'Number', 'Partner', 'Label', 'Debit', 'Credit']
    kolom_laporan = [c for c in kolom_laporan if c in df_laporan_akhir.columns]

    df_laporan_final = df_laporan_akhir[kolom_laporan].sort_values(by='Tanggal_Clean').reset_index(drop=True)

    # Audit General Ledger
    total_debit_rekon = df_laporan_final['Debit'].fillna(0).sum()
    total_credit_rekon = df_laporan_final['Credit'].fillna(0).sum()
    selisih_debit_odoo = round(total_debit_rekon - total_debit_bawaan, 2)
    selisih_credit_odoo = round(total_credit_rekon - total_credit_bawaan, 2)

    # Audit Bank BNI
    total_debet_bank_asli = df_bank['Debet'].sum()
    total_kredit_bank_asli = df_bank['Kredit'].sum()
    total_debet_bank_rekon = round(df_laporan_final['Debet'].fillna(0).sum() + val_pajak_total_jagir, 2)
    total_kredit_bank_rekon = round(df_laporan_final['Kredit'].fillna(0).sum() + val_pajak_total_jagir, 2)
    selisih_debet_bank = round(total_debet_bank_rekon - total_debet_bank_asli, 2)
    selisih_kredit_bank = round(total_kredit_bank_rekon - total_kredit_bank_asli, 2)

    if selisih_debit_odoo == 0 and selisih_credit_odoo == 0 and selisih_debet_bank == 0 and selisih_kredit_bank == 0:
        pesan_audit = "OKE 100% - Total Bank & Total GL Hasil Rekon SAMA PERSIS dengan Data Asli!"
    else:
        pesan_audit = f"CEK SELISIH! (Bank: {selisih_debet_bank:,.2f}/{selisih_kredit_bank:,.2f} | GL: {selisih_debit_odoo:,.2f}/{selisih_credit_odoo:,.2f})"

    baris_audit = pd.DataFrame([
        {'Tanggal_Clean': 'TOTAL REKON', 'Status_Rekonsiliasi': 'SUM Hasil Rekon (Termasuk Netting Pajak)', 'Debet': total_debet_bank_rekon, 'Kredit': total_kredit_bank_rekon, 'Debit': total_debit_rekon, 'Credit': total_credit_rekon},
        {'Tanggal_Clean': 'TOTAL ASLI', 'Status_Rekonsiliasi': 'Total Asli Rekening Koran & GL', 'Debet': total_debet_bank_asli, 'Kredit': total_kredit_bank_asli, 'Debit': total_debit_bawaan, 'Credit': total_credit_bawaan},
        {'Tanggal_Clean': 'STATUS AUDIT', 'Status_Rekonsiliasi': pesan_audit, 'Debet': selisih_debet_bank, 'Kredit': selisih_kredit_bank, 'Debit': selisih_debit_odoo, 'Credit': selisih_credit_odoo}
    ])

    df_export = pd.concat([df_laporan_final, baris_audit], ignore_index=True)
    return df_export, df_laporan_final, pesan_audit

"""
================================================================================
MODUL REKONSILIASI BANK MANDIRI (KOPRA)
ATURAN PEMELIHARAAN FILE (WAJIB DIPATUHI SAJAT REVISI):
1. File ini dibagi menjadi 4 wilayah kerja:
   - # region [1] HELPER_KOORDINAT_MANDIRI
   - # region [2] EKSTRAKTOR_PDF_MANDIRI
   - # region [3] MESIN_PENCOCOKAN_TRANSAKSI_MANDIRI
   - # region [4] FILTER_BIAYA_ADMIN_JAGIR_DAN_AUDIT_MANDIRI
2. DILARANG mengubah # region [1] & [2] (Parser PDF Mandiri) kecuali diminta khusus.
3. Saat memberikan revisi, tuliskan HANYA region yang diubah secara UTUH dari
   baris '# region [X]' sampai '# endregion [X]' (maksimal 110 baris per blok).
================================================================================
"""

# region [1] HELPER_KOORDINAT_MANDIRI
import pdfplumber
import pandas as pd
import re
from datetime import datetime
from itertools import combinations


def get_column_lines(words, xmin, xmax, ymin, ymax):
    selected = [
        w for w in words
        if ymin <= w["top"] < ymax
        and xmin <= w["x0"] < xmax
    ]
    selected.sort(key=lambda w: (w["top"], w["x0"]))

    lines = []
    for word in selected:
        if not lines or abs(word["top"] - lines[-1][0]) > 2.5:
            lines.append([word["top"], [word]])
        else:
            lines[-1][1].append(word)

    result = []
    for line in lines:
        text = " ".join(
            w["text"] for w in sorted(line[1], key=lambda x: x["x0"])
        )
        result.append(text)
    return result


def get_amount_mandiri(lines):
    values = []
    for line in lines:
        found = re.findall(r"-?[\d,]+\.\d{2}", line)
        values.extend(found)
    if values:
        return float(values[-1].replace(",", ""))
    return 0.0
# endregion [1]
# region [2] EKSTRAKTOR_PDF_MANDIRI
def ekstrak_pdf_mandiri(pdf_file):
    transactions = []
    full_text = ""

    with pdfplumber.open(pdf_file) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            full_text += "\n" + (page.extract_text() or "")
            words = page.extract_words()

            posting_positions = [w["top"] for w in words if w["text"].lower() == "posting"]
            header_y = min(posting_positions) if posting_positions else 0

            date_anchors = []
            for word in words:
                if word["top"] <= header_y + 5 or word["x0"] >= 100 or not re.fullmatch(r"\d{1,2}", word["text"]):
                    continue
                same_line = [
                    w for w in words
                    if abs(w["top"] - word["top"]) < 2 and word["x1"] <= w["x0"] < 115
                ]
                date_text = word["text"] + " " + " ".join(w["text"] for w in sorted(same_line, key=lambda x: x["x0"]))
                match = re.match(r"(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+(\d{4}),?", date_text, re.IGNORECASE)
                if match:
                    date_anchors.append((word["top"], match.group(0).replace(",", "")))

            date_anchors.sort(key=lambda x: x[0])

            for i, (anchor, date_text) in enumerate(date_anchors):
                y_start = max(header_y + 5, anchor - 20)
                y_end = date_anchors[i + 1][0] - 20 if i + 1 < len(date_anchors) else page.height - 65
                transaction_date = datetime.strptime(date_text, "%d %b %Y")

                time_lines = get_column_lines(words, 0, 110, anchor, anchor + 20)
                transaction_time = None
                for line in time_lines:
                    time_match = re.search(r"\d{2}:\d{2}:\d{2}", line)
                    if time_match:
                        transaction_time = time_match.group(0)
                        break

                if transaction_time:
                    transaction_date = datetime.strptime(transaction_date.strftime("%d %b %Y") + " " + transaction_time, "%d %b %Y %H:%M:%S")

                remark = get_column_lines(words, 110, 235, y_start, y_end)
                reference = get_column_lines(words, 235, 320, y_start, y_end)
                debit = get_column_lines(words, 320, 410, y_start, y_end)
                credit = get_column_lines(words, 410, 500, y_start, y_end)
                balance = get_column_lines(words, 500, 590, y_start, y_end)

                transactions.append({
                    "Tanggal": transaction_date, "Keterangan": " ".join(remark).strip(),
                    "No. Referensi": " ".join(reference).strip(), "Debet": get_amount_mandiri(debit),
                    "Kredit": get_amount_mandiri(credit), "Saldo": get_amount_mandiri(balance),
                    "Halaman": page_number
                })

    df = pd.DataFrame(transactions)
    if df.empty:
        raise ValueError("Tidak ditemukan transaksi. Periksa format PDF Mandiri.")

    df = df.sort_values("Tanggal").reset_index(drop=True)
    df = df[(df["Debet"] != 0) | (df["Kredit"] != 0) | (df["Saldo"] != 0)].copy()

    opening_match = re.search(r"Opening Balance\s+No\.\s*of Debit\s+Total Amount Debited\s+([\d,]+\.\d{2})\s+(\d+)\s+([\d,]+\.\d{2})", full_text, re.IGNORECASE)
    closing_match = re.search(r"Closing Balance\s+No\.\s*of Credit\s+Total Amount Credited\s+([\d,]+\.\d{2})\s+(\d+)\s+([\d,]+\.\d{2})", full_text, re.IGNORECASE)
    if not opening_match or not closing_match:
        raise ValueError("Ringkasan saldo tidak ditemukan. Periksa format PDF Mandiri.")

    opening_balance = float(opening_match.group(1).replace(",", ""))
    summary_debit = float(opening_match.group(3).replace(",", ""))
    closing_balance = float(closing_match.group(1).replace(",", ""))
    summary_credit = float(closing_match.group(3).replace(",", ""))

    df.attrs["total_debet_pdf"] = summary_debit
    df.attrs["total_kredit_pdf"] = summary_credit

    calculated_balance = opening_balance
    errors = []
    for index, row in df.iterrows():
        calculated_balance = round(calculated_balance + row["Kredit"] - row["Debet"], 2)
        difference = round(calculated_balance - row["Saldo"], 2)
        if abs(difference) > 0.01:
            errors.append({
                "Baris": index + 1, "Tanggal": str(row["Tanggal"]), "Halaman": row["Halaman"],
                "Keterangan": row["Keterangan"], "Saldo Hitungan": calculated_balance,
                "Saldo PDF": row["Saldo"], "Selisih": difference
            })

    balance_difference = round(calculated_balance - closing_balance, 2)
    if round(df["Debet"].sum() - summary_debit, 2) != 0 or round(df["Kredit"].sum() - summary_credit, 2) != 0 or balance_difference != 0:
        errors.append({
            "Baris": "SUMMARY", "Tanggal": "-", "Halaman": "-",
            "Keterangan": "Selisih Ringkasan PDF Mandiri",
            "Saldo Hitungan": calculated_balance, "Saldo PDF": closing_balance,
            "Selisih": balance_difference
        })

    return df, opening_balance, closing_balance, errors
# endregion [2]

# region [3] MESIN_PENCOCOKAN_TRANSAKSI_MANDIRI
def rekon_lengkap_mandiri(df_bank_norm, df_odoo_norm, col_b, col_o, tipe_str, toleransi_hari=15, toleransi_nominal=1.0):
    b_sub = df_bank_norm[df_bank_norm[col_b] > 0].copy().reset_index(drop=True)
    o_sub = df_odoo_norm[df_odoo_norm[col_o] > 0].copy().reset_index(drop=True)
    kolom_bank_eksklusif = {'Keterangan', 'Debet', 'Kredit', 'Saldo', 'Halaman', 'Sumber_File', 'No. Referensi'}
    o_sub = o_sub.drop(columns=[c for c in o_sub.columns if c in kolom_bank_eksklusif], errors='ignore')

    b_sub['id_b'], o_sub['id_o'] = b_sub.index, o_sub.index
    b_sub['dt_b'], o_sub['dt_o'] = pd.to_datetime(b_sub['Tanggal_Clean']), pd.to_datetime(o_sub['Tanggal_Clean'])

    used_b, used_o = set(), set()
    matched_rows = []

    # TAHAP 1: Exact Match
    for _, rb in b_sub.iterrows():
        kandidat = o_sub[(~o_sub['id_o'].isin(used_o)) & (o_sub['Tanggal_Clean'] == rb['Tanggal_Clean']) & ((o_sub[col_o] - rb[col_b]).abs() <= toleransi_nominal)]
        if not kandidat.empty:
            ro = kandidat.iloc[0]
            used_b.add(rb['id_b']); used_o.add(ro['id_o'])
            selisih = round(rb[col_b] - ro[col_o], 2)
            gabung = {**rb.to_dict(), **ro.to_dict(), 'Tanggal_Clean': rb['Tanggal_Clean']}
            gabung['Status_Rekonsiliasi'] = 'MATCH (Cocok Sempurna)' if selisih == 0 else f'MATCH (Cocok - Selisih Pembulatan Rp {selisih:+.2f})'
            matched_rows.append(gabung)

    # TAHAP 2: Fuzzy Date Match (±15 Hari)
    fuzzy_date_rows = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        kandidat = o_sub[(~o_sub['id_o'].isin(used_o)) & ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= toleransi_hari)]
        cocok = kandidat[(kandidat[col_o] - rb[col_b]).abs() <= toleransi_nominal]
        if not cocok.empty:
            ro = cocok.assign(jarak=(cocok['dt_o'] - rb['dt_b']).abs()).sort_values('jarak').iloc[0]
            used_b.add(rb['id_b']); used_o.add(ro['id_o'])
            beda_hari = int((rb['dt_b'] - ro['dt_o']).days)
            gabung = {**rb.to_dict(), **ro.to_dict(), 'Tanggal_Clean': rb['Tanggal_Clean']}
            gabung['Status_Rekonsiliasi'] = f'MATCH (Cocok - Beda Tanggal {beda_hari:+d} Hari | Tgl GL: {ro["Tanggal_Clean"]})'
            fuzzy_date_rows.append(gabung)

    # TAHAP 3A: Split Match (Banyak Bank -> 1 GL)
    split_bank_to_gl_rows = []
    for _, ro in o_sub[~o_sub['id_o'].isin(used_o)].iterrows():
        grup_b = b_sub[(~b_sub['id_b'].isin(used_b)) & ((b_sub['dt_b'] - ro['dt_o']).abs().dt.days <= toleransi_hari) & (b_sub[col_b] < ro[col_o] + toleransi_nominal)]
        if 2 <= len(grup_b) <= 12:
            rows_list = [r for _, r in grup_b.iterrows()]
            found = False
            for k in range(2, min(len(rows_list) + 1, 7)):
                for comb in combinations(rows_list, k):
                    if abs(sum(item[col_b] for item in comb) - ro[col_o]) <= toleransi_nominal:
                        for idx_g, rb_item in enumerate(comb):
                            used_b.add(rb_item['id_b'])
                            rd = rb_item.to_dict()
                            gabung = {**rd, **ro.to_dict(), 'Tanggal_Clean': rb_item['Tanggal_Clean']} if idx_g == 0 else {**rd, 'Tanggal_Clean': rb_item['Tanggal_Clean'], 'Debit': 0.0, 'Credit': 0.0}
                            gabung['Status_Rekonsiliasi'] = f'MATCH (Gabungan {len(comb)} Transaksi Bank -> 1 GL)'
                            split_bank_to_gl_rows.append(gabung)
                        used_o.add(ro['id_o']); found = True; break
                if found: break

    # TAHAP 3B: Split Match (1 Bank -> Banyak GL)
    split_gl_to_bank_rows = []
    for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
        grup_o = o_sub[(~o_sub['id_o'].isin(used_o)) & ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= toleransi_hari) & (o_sub[col_o] < rb[col_b] + toleransi_nominal)]
        if 2 <= len(grup_o) <= 12:
            rows_list = [r for _, r in grup_o.iterrows()]
            found = False
            for k in range(2, min(len(rows_list) + 1, 7)):
                for comb in combinations(rows_list, k):
                    if abs(sum(item[col_o] for item in comb) - rb[col_b]) <= toleransi_nominal:
                        for idx_g, ro_item in enumerate(comb):
                            used_o.add(ro_item['id_o'])
                            rd = ro_item.to_dict()
                            gabung = {**rb.to_dict(), **rd, 'Tanggal_Clean': rb['Tanggal_Clean']} if idx_g == 0 else {**rd, 'Tanggal_Clean': ro_item['Tanggal_Clean'], 'Debet': 0.0, 'Kredit': 0.0}
                            gabung['Status_Rekonsiliasi'] = f'MATCH (1 Bank -> Gabungan {len(comb)} Transaksi GL)'
                            split_gl_to_bank_rows.append(gabung)
                        used_b.add(rb['id_b']); found = True; break
                if found: break

    sisa_b = b_sub[~b_sub['id_b'].isin(used_b)].copy()
    sisa_b['Status_Rekonsiliasi'] = 'HANYA DI BANK (Unrecorded Expense)' if tipe_str == 'Keluar' else 'HANYA DI BANK (Unrecorded Deposit)'
    sisa_o = o_sub[~o_sub['id_o'].isin(used_o)].copy()
    sisa_o['Status_Rekonsiliasi'] = 'HANYA DI GENERAL LEDGER (Outstanding Payment)' if tipe_str == 'Keluar' else 'HANYA DI GENERAL LEDGER (Deposit in Transit)'

    hasil = pd.concat([pd.DataFrame(matched_rows), pd.DataFrame(fuzzy_date_rows), pd.DataFrame(split_bank_to_gl_rows), pd.DataFrame(split_gl_to_bank_rows), sisa_b, sisa_o], ignore_index=True)
    if not hasil.empty:
        hasil['Tipe'] = tipe_str
    return hasil
# endregion [3]

# region [4] FILTER_BIAYA_ADMIN_JAGIR_DAN_AUDIT_MANDIRI
def proses_rekonsiliasi_mandiri(df_bank_raw, df_odoo_raw):
    df_odoo_raw['Tanggal_Clean'] = pd.to_datetime(df_odoo_raw['Date'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_odoo_raw['Debit'] = pd.to_numeric(df_odoo_raw['Debit'], errors='coerce').fillna(0)
    df_odoo_raw['Credit'] = pd.to_numeric(df_odoo_raw['Credit'], errors='coerce').fillna(0)

    baris_header_odoo = df_odoo_raw[df_odoo_raw['Tanggal_Clean'].isna()]
    total_debit_bawaan = baris_header_odoo['Debit'].sum() if not baris_header_odoo.empty else df_odoo_raw['Debit'].sum()
    total_credit_bawaan = baris_header_odoo['Credit'].sum() if not baris_header_odoo.empty else df_odoo_raw['Credit'].sum()

    df_bank_raw['Tanggal_Clean'] = pd.to_datetime(df_bank_raw['Tanggal'], errors='coerce').dt.strftime('%Y-%m-%d')
    df_bank = df_bank_raw[df_bank_raw['Tanggal_Clean'].notna()].copy()
    df_odoo = df_odoo_raw[df_odoo_raw['Tanggal_Clean'].notna()].copy()

    if baris_header_odoo.empty:
        total_debit_bawaan = df_odoo['Debit'].sum()
        total_credit_bawaan = df_odoo['Credit'].sum()

    df_bank['Debet'] = pd.to_numeric(df_bank['Debet'], errors='coerce').fillna(0)
    df_bank['Kredit'] = pd.to_numeric(df_bank['Kredit'], errors='coerce').fillna(0)
    df_bank['Keterangan_Upper'] = df_bank['Keterangan'].astype(str).str.upper()
    df_odoo['Label_Upper'] = df_odoo['Label'].astype(str).str.upper()

    # 1. Akumulasi Biaya Admin Asli Mandiri
    filter_bank_fee = (
        df_bank['Debet'] > 0
    ) & (
        df_bank['Keterangan_Upper'].str.startswith('BIAYA ADM') |
        df_bank['Keterangan_Upper'].str.startswith('CLEARING FEE') |
        df_bank['Keterangan_Upper'].str.contains('TRANSACTION FEE|INHOUSETRF KE GNC') |
        (df_bank['Keterangan_Upper'].str.startswith('UBP') & (df_bank['Debet'] <= 10000))
    ) & (df_bank['Debet'] <= 25000)

    filter_odoo_fee = (
        df_odoo['Label_Upper'].str.contains('BY TRANSFER|BIAYA ADM|ADM MAN|ADM BNI')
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
            'Keterangan': f"Akumulasi Biaya Admin & Clearing Bank [{bln}] (Total: Rp{total_fee_bank:,.2f})",
            'Debet': total_fee_bank, 'Kredit': 0.0,
            'Label': f"Total Catatan Admin di GL [{bln}] (Total: Rp{total_fee_odoo:,.2f})",
            'Credit': total_fee_odoo, 'Debit': 0.0
        })
    df_rekon_fee = pd.DataFrame(rekon_fee_rows)

    # 2. Net Jagir Akhir Bulan
    filter_bunga_pajak_bank = df_bank['Keterangan_Upper'].str.contains('BUNGA|PAJAK')
    filter_odoo_jagir = df_odoo['Label_Upper'].str.contains('NET JAGIR')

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

    # 3. Transaksi Normal & Laporan Akhir
    df_bank_normal = df_bank[~filter_bank_fee & ~df_bank['Keterangan_Upper'].str.contains('BUNGA|PAJAK')].copy()
    df_odoo_normal = df_odoo[~filter_odoo_fee & ~filter_odoo_jagir].copy()

    rekon_keluar = rekon_lengkap_mandiri(df_bank_normal, df_odoo_normal, 'Debet', 'Credit', 'Keluar', toleransi_hari=15, toleransi_nominal=1.0)
    rekon_masuk = rekon_lengkap_mandiri(df_bank_normal, df_odoo_normal, 'Kredit', 'Debit', 'Masuk', toleransi_hari=15, toleransi_nominal=1.0)
    df_laporan_akhir = pd.concat([rekon_keluar, rekon_masuk, df_rekon_jagir, df_rekon_fee], ignore_index=True)

    kolom_laporan = [c for c in ['Tanggal_Clean', 'Status_Rekonsiliasi', 'Tipe', 'Keterangan', 'Debet', 'Kredit', 'Saldo', 'Number', 'Partner', 'Label', 'Debit', 'Credit'] if c in df_laporan_akhir.columns]
    df_laporan_final = df_laporan_akhir[kolom_laporan].sort_values(by='Tanggal_Clean').reset_index(drop=True)

    # 4. Audit Cross-Check
    pdf_deb_asli = df_bank_raw.attrs.get('total_debet_pdf')
    pdf_crd_asli = df_bank_raw.attrs.get('total_kredit_pdf')
    total_debet_bank_asli = pdf_deb_asli if pdf_deb_asli is not None else df_bank['Debet'].sum()
    total_kredit_bank_asli = pdf_crd_asli if pdf_crd_asli is not None else df_bank['Kredit'].sum()

    total_debit_rekon, total_credit_rekon = df_laporan_final['Debit'].fillna(0).sum(), df_laporan_final['Credit'].fillna(0).sum()
    selisih_debit_odoo, selisih_credit_odoo = round(total_debit_rekon - total_debit_bawaan, 2), round(total_credit_rekon - total_credit_bawaan, 2)
    total_debet_bank_rekon = round(df_laporan_final['Debet'].fillna(0).sum() + val_pajak_total_jagir, 2)
    total_kredit_bank_rekon = round(df_laporan_final['Kredit'].fillna(0).sum() + val_pajak_total_jagir, 2)
    selisih_debet_bank, selisih_kredit_bank = round(total_debet_bank_rekon - total_debet_bank_asli, 2), round(total_kredit_bank_rekon - total_kredit_bank_asli, 2)

    pesan_audit = "OKE 100% - Total Bank & Total GL Hasil Rekon SAMA PERSIS dengan Data Asli!" if (selisih_debit_odoo == 0 and selisih_credit_odoo == 0 and selisih_debet_bank == 0 and selisih_kredit_bank == 0) else f"CEK SELISIH! (Bank: {selisih_debet_bank:,.2f}/{selisih_kredit_bank:,.2f} | GL: {selisih_debit_odoo:,.2f}/{selisih_credit_odoo:,.2f})"

    baris_audit = pd.DataFrame([
        {'Tanggal_Clean': 'TOTAL REKON', 'Status_Rekonsiliasi': 'SUM Hasil Rekon (Termasuk Netting Pajak)', 'Debet': total_debet_bank_rekon, 'Kredit': total_kredit_bank_rekon, 'Debit': total_debit_rekon, 'Credit': total_credit_rekon},
        {'Tanggal_Clean': 'TOTAL ASLI', 'Status_Rekonsiliasi': 'Total Asli Rekening Koran & GL', 'Debet': total_debet_bank_asli, 'Kredit': total_kredit_bank_asli, 'Debit': total_debit_bawaan, 'Credit': total_credit_bawaan},
        {'Tanggal_Clean': 'STATUS AUDIT', 'Status_Rekonsiliasi': pesan_audit, 'Debet': selisih_debet_bank, 'Kredit': selisih_kredit_bank, 'Debit': selisih_debit_odoo, 'Credit': selisih_credit_odoo}
    ])

    df_export = pd.concat([df_laporan_final, baris_audit], ignore_index=True)
    return df_export, df_laporan_final, pesan_audit
# endregion [4]



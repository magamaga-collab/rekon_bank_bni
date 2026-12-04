"""
================================================================================
MODUL REKONSILIASI BANK BNI DIRECT
ATURAN PEMELIHARAAN FILE (WAJIB DIPATUHI SAAT REVISI):
1. File ini dibagi menjadi 4 wilayah kerja:
   - # region [1] HELPER_DAN_SALDO_AWAL_BNI
   - # region [2] EKSTRAKTOR_PDF_BNI
   - # region [3] FILTER_BIAYA_ADMIN_DAN_JAGIR_BNI
   - # region [4] MESIN_REKONSILIASI_DAN_AUDIT_BNI
2. DILARANG mengubah # region [1] & [2] (Parser PDF BNI 217/331) kecuali diminta khusus.
3. Saat memberikan revisi, tuliskan HANYA region yang diubah secara UTUH dari
   baris '# region [X]' sampai '# endregion [X]' (maksimal 110 baris per blok).
================================================================================
"""
# region [1] HELPER_DAN_SALDO_AWAL_BNI
import pdfplumber
import pandas as pd
import re
from datetime import datetime
from collections import Counter
from itertools import combinations


def clean_double_printed(text):
    s = str(text).strip().replace(" ", "")
    if len(s) % 2 == 0 and len(s) > 0:
        pairs = [s[i:i+2] for i in range(0, len(s), 2)]
        if all(len(p) == 2 and p[0] == p[1] for p in pairs):
            return "".join(p[0] for p in pairs)
    s = re.sub(r'\.\.+', '.', s)
    if '.' in s:
        bagian_kiri, bagian_kanan = s.split('.', 1)
        if len(bagian_kanan) == 4 and bagian_kanan[0] == bagian_kanan[1] and bagian_kanan[2] == bagian_kanan[3]:
            bagian_kanan = bagian_kanan[0] + bagian_kanan[2]
        if ',' in bagian_kiri:
            grup_koma = bagian_kiri.split(',')
            grup_bersih = []
            for idx_g, g in enumerate(grup_koma):
                if idx_g > 0 and len(g) == 6 and all(g[j] == g[j+1] for j in range(0, 6, 2)):
                    grup_bersih.append(g[::2])
                elif idx_g == 0 and len(g) >= 2 and g[0] == g[1] and len(grup_koma) > 1 and len(g) > 3:
                    grup_bersih.append(g[1:])
                else:
                    grup_bersih.append(g)
            bagian_kiri = ",".join(grup_bersih)
        s = f"{bagian_kiri}.{bagian_kanan}"
    return s


def parse_money(text):
    if text is None:
        return None
    s = clean_double_printed(text)
    s = re.sub(r"[^0-9.\-]", "", s)
    if not re.fullmatch(r"-?[0-9]+\.[0-9]{2}", s):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def get_opening_balance(pdf):
    text = pdf.pages[0].extract_text() or ""
    match = re.search(r"Ledger\s+Balance\s*:\s*([\d,]+\.\d{2})", text, re.IGNORECASE)
    if not match:
        raise ValueError("Ledger Balance awal tidak ditemukan di halaman 1.")
    balance = parse_money(match.group(1))
    if balance is None:
        raise ValueError("Nominal Ledger Balance tidak valid.")
    return balance


def get_pdf_footer_totals(pdf):
    for page in reversed(pdf.pages):
        text = page.extract_text() or ""
        m_deb = re.search(r"Total\s+Debet\s*:\s*(?:\d+\s+)?([\d,]+\.\d{2})", text, re.IGNORECASE)
        m_crd = re.search(r"Total\s+Credit\s*:\s*(?:\d+\s+)?([\d,]+\.\d{2})", text, re.IGNORECASE)
        if m_deb and m_crd:
            return parse_money(m_deb.group(1)), parse_money(m_crd.group(1))
    return None, None


def extract_page_words(page):
    return page.extract_words(x_tolerance=1, y_tolerance=2, keep_blank_chars=False, use_text_flow=False)


def find_transaction_dates(words):
    dates = [w for w in words if w["x0"] < 100 and re.fullmatch(r"\d{2}/\d{2}/\d{4}", w["text"])]
    return sorted(dates, key=lambda x: x["top"])


def _merge_column_money(words, x_min, x_max, y_ref, y_tol=18):
    col_words = [
        w for w in words
        if x_min <= w["x0"] < x_max and abs(w["top"] - y_ref) <= y_tol
        and re.search(r"\d", w["text"])
    ]
    if not col_words:
        return None
    col_words.sort(key=lambda w: (round(w["top"], 1), w["x0"]))
    merged_text = "".join(w["text"].strip() for w in col_words)
    val = parse_money(merged_text)
    if val is not None:
        return val
    for w in sorted(col_words, key=lambda c: abs(c["top"] - y_ref)):
        v = parse_money(w["text"])
        if v is not None:
            return v
    return None


def get_amount(words, date_y, dbcr):
    return _merge_column_money(words, 415, 575, date_y, y_tol=20)


def get_balance(words, date_y):
    return _merge_column_money(words, 605, 800, date_y, y_tol=15)


def get_dbcr(words, date_y):
    for w in words:
        if 575 <= w["x0"] < 615 and abs(w["top"] - date_y) <= 10:
            if w["text"].strip() in ("D", "K"):
                return w["text"].strip()
    return None
# endregion [1]

# region [2] EKSTRAKTOR_PDF_BNI
def ekstrak_pdf_bni(pdf_file):
    transactions = []
    page_transaction_counts = Counter()

    with pdfplumber.open(pdf_file) as pdf:
        opening_balance = get_opening_balance(pdf)
        footer_debet, footer_kredit = get_pdf_footer_totals(pdf)

        for page_number, page in enumerate(pdf.pages, start=1):
            words = extract_page_words(page)
            date_words = find_transaction_dates(words)
            if not date_words:
                continue

            centers = [w["top"] for w in date_words]
            for i, date_word in enumerate(date_words):
                date_y = date_word["top"]
                top_limit = 200 if i == 0 else (centers[i-1] + date_y) / 2
                bottom_limit = 850 if i == len(date_words) - 1 else (date_y + centers[i+1]) / 2

                row_words = [w for w in words if top_limit <= w["top"] < bottom_limit]
                tanggal = datetime.strptime(date_word["text"], "%d/%m/%Y").strftime("%Y-%m-%d")
                dbcr = get_dbcr(row_words, date_y)
                if dbcr not in ("D", "K"):
                    raise ValueError(f"DB/CR tidak ditemukan: Halaman {page_number}, tanggal {tanggal}")

                nominal = get_amount(row_words, date_y, dbcr)
                saldo = get_balance(row_words, date_y)
                prev_bal = transactions[-1]["Saldo"] if transactions else opening_balance

                if saldo is None:
                    if nominal is not None:
                        saldo = round(prev_bal - (nominal if dbcr == "D" else 0.0) + (nominal if dbcr == "K" else 0.0), 2)
                    else:
                        raise ValueError(f"Nominal dan Saldo tidak ditemukan: Halaman {page_number}, tanggal {tanggal}")

                if nominal is None:
                    nominal = round(abs(saldo - prev_bal), 2)

                expected_bal_check = round(prev_bal - (nominal if dbcr == "D" else 0.0) + (nominal if dbcr == "K" else 0.0), 2)
                if abs(expected_bal_check - saldo) > 0.05:
                    nominal = round(abs(saldo - prev_bal), 2)

                description_words = [w for w in row_words if 310 <= w["x0"] < 440]
                description_words.sort(key=lambda w: (round(w["top"], 1), w["x0"]))
                keterangan = re.sub(r"\s+", " ", " ".join(w["text"] for w in description_words)).strip()

                if "760360420803001" in keterangan and nominal <= 10000:
                    keterangan = "BIAYA TRANSFER BNI | " + keterangan

                debet = nominal if dbcr == "D" else 0.0
                kredit = nominal if dbcr == "K" else 0.0

                transactions.append({
                    "Tanggal": tanggal,
                    "Keterangan": keterangan,
                    "Debet": debet,
                    "Kredit": kredit,
                    "Saldo": saldo,
                    "Halaman": page_number
                })
                page_transaction_counts[page_number] += 1

    columns = ["Tanggal", "Keterangan", "Debet", "Kredit", "Saldo", "Halaman"]
    df = pd.DataFrame(transactions, columns=columns)
    for col in ["Debet", "Kredit", "Saldo"]:
        df[col] = pd.to_numeric(df[col], errors="raise")
    df["Halaman"] = df["Halaman"].astype(int)

    df.attrs["total_debet_pdf"] = footer_debet
    df.attrs["total_kredit_pdf"] = footer_kredit

    running_balance = opening_balance
    errors = []
    for index, row in df.iterrows():
        expected_balance = running_balance - row["Debet"] + row["Kredit"]
        pdf_balance = row["Saldo"]
        difference = round(expected_balance - pdf_balance, 2)
        if abs(difference) > 0.01:
            errors.append({
                "Baris": index + 1, "Tanggal": row["Tanggal"], "Halaman": row["Halaman"],
                "Keterangan": row["Keterangan"], "Saldo Hitungan": expected_balance,
                "Saldo PDF": pdf_balance, "Selisih": difference
            })
        running_balance = pdf_balance

    return df, opening_balance, running_balance, errors
# endregion [2]

# region [3] FILTER_BIAYA_ADMIN_DAN_JAGIR_BNI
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

    total_debet_bank_asli = df_bank['Debet'].sum()
    total_kredit_bank_asli = df_bank['Kredit'].sum()

    df_bank['Keterangan_Upper'] = df_bank['Keterangan'].astype(str).str.strip().str.upper()
    df_odoo['Label_Upper'] = df_odoo['Label'].astype(str).str.strip().str.upper()

    # 1. Akumulasi Biaya Admin, Transfer, RTGS, dan Buku Cek BNI
    filter_bank_fee = (
        (
            df_bank['Keterangan_Upper'].str.contains('BIAYA TRANSFER BNI|BY TRX BIFAST|BY TRX ATM PRIMA|TRANSACTION FEE|BIAYA ADM|BY ADM|BY ADMINISTRASI|TRANSFER FEE|INHOUSETRF KE GNC')
            & ~df_bank['Keterangan_Upper'].str.contains('TRANSFER KE|PEMINDAHAN')
            & (df_bank['Debet'] > 0) & (df_bank['Debet'] <= 50000)
        )
        | (df_bank['Debet'] == 600)
        | (df_bank['Debet'] == 2500)
        | (df_bank['Debet'] == 6500)

        | (df_bank['Keterangan_Upper'].str.contains('RTGS KE|PEMBBN. 1 BH RTGS|BIAYA 1 RTGS|BIAYA RTGS') & (df_bank['Debet'] == 30000))
        | (df_bank['Keterangan_Upper'].str.contains('BY CEK|BUKU CEK') & (df_bank['Debet'] > 0) & (df_bank['Debet'] <= 250000))
    )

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
            'Tanggal_Clean': tgl_fee,
            'Status_Rekonsiliasi': status_fee, 'Tipe': 'Keluar (Total Fee)',
            'Keterangan': f"Akumulasi Biaya Transfer, Admin Bank, dan Buku Cek Koran [{bln}] (Total: Rp{total_fee_bank:,.2f})",
            'Debet': total_fee_bank, 'Kredit': 0.0,
            'Label': f"Total Catatan Admin di Odoo [{bln}] (Total: Rp{total_fee_odoo:,.2f})",
            'Credit': total_fee_odoo, 'Debit': 0.0
        })
    df_rekon_fee = pd.DataFrame(rekon_fee_rows)

    # 2. Net Jagir / Jasa Giro
    is_bunga_murni = (
        df_bank['Keterangan_Upper'].str.contains(r'JASA GIRO|\bBUNGA\b', regex=True)
        & ~df_bank['Keterangan_Upper'].str.contains('TABUNGAN|TRANSFER DARI|PAPAN|ANGGREK')
        & (df_bank['Kredit'] > 0)
    )
    is_pajak_murni = ((df_bank['Keterangan_Upper'].str.strip() == 'PAJAK') | (df_bank['Keterangan_Upper'].str.strip() == 'PPH')) & (df_bank['Debet'] > 0)
    filter_bunga_pajak_bank = is_bunga_murni | is_pajak_murni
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
# endregion [3]
# region [4] MESIN_REKONSILIASI_DAN_AUDIT_BNI
    # 3. Transaksi Normal
    filter_bank_normal = ~filter_bank_fee & ~filter_bunga_pajak_bank
    df_bank_normal = df_bank[filter_bank_normal].copy().reset_index(drop=True)
    filter_odoo_normal = ~filter_odoo_fee & ~filter_odoo_jagir
    df_odoo_normal = df_odoo[filter_odoo_normal].copy().reset_index(drop=True)

    # Jika header GL tidak terbaca sebagai NaT, ambil hanya dari baris transaksi valid
    if baris_header_odoo.empty:
        total_debit_bawaan = df_odoo['Debit'].sum()
        total_credit_bawaan = df_odoo['Credit'].sum()

    def rekon_lengkap_bni(df_b, df_o, col_b, col_o, tipe_str):
        b_sub = df_b[df_b[col_b] > 0].copy().reset_index(drop=True)
        o_sub = df_o[df_o[col_o] > 0].copy().reset_index(drop=True)
        # Bersihkan kolom milik Bank yang tidak boleh tertimpa kolom kosong dari GL
        kolom_bank_eksklusif = {'Keterangan', 'Debet', 'Kredit', 'Saldo', 'Halaman', 'Sumber_File'}
        o_sub = o_sub.drop(columns=[c for c in o_sub.columns if c in kolom_bank_eksklusif], errors='ignore')

        b_sub['id_b'], o_sub['id_o'] = b_sub.index, o_sub.index
        b_sub['dt_b'], o_sub['dt_o'] = pd.to_datetime(b_sub['Tanggal_Clean']), pd.to_datetime(o_sub['Tanggal_Clean'])

        b_sub['seq'] = b_sub.groupby(['Tanggal_Clean', col_b]).cumcount()
        o_sub['seq'] = o_sub.groupby(['Tanggal_Clean', col_o]).cumcount()
        exact = pd.merge(b_sub, o_sub, left_on=['Tanggal_Clean', col_b, 'seq'], right_on=['Tanggal_Clean', col_o, 'seq'], how='inner')
        exact['Status_Rekonsiliasi'] = 'MATCH (Cocok Sempurna)'
        used_b, used_o = set(exact['id_b']), set(exact['id_o'])

        fuzzy_amt_rows = []
        for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
            kandidat = o_sub[(o_sub['Tanggal_Clean'] == rb['Tanggal_Clean']) & (~o_sub['id_o'].isin(used_o))]
            for _, ro in kandidat.iterrows():
                selisih = abs(rb[col_b] - ro[col_o])
                is_valas = ('$' in str(ro.get('Label', ''))) or ('€' in str(ro.get('Label', '')))
                if selisih <= (500 if is_valas else 1):
                    used_b.add(rb['id_b']); used_o.add(ro['id_o'])
                    ket = f"Selisih Kurs Valas Rp{selisih:,.0f}" if is_valas else f"Selisih Pembulatan Rp{selisih:,.2f}"
                    gabung = {**rb.to_dict(), **ro.to_dict(), 'Status_Rekonsiliasi': f'MATCH (Cocok - {ket})'}
                    fuzzy_amt_rows.append(gabung); break

        fuzzy_date_rows = []
        for _, rb in b_sub[~b_sub['id_b'].isin(used_b)].iterrows():
            kandidat = o_sub[(~o_sub['id_o'].isin(used_o)) & ((o_sub['dt_o'] - rb['dt_b']).abs().dt.days <= 10)]
            cocok = kandidat[(kandidat[col_o] - rb[col_b]).abs() <= 1]
            if not cocok.empty:
                ro = cocok.assign(jarak=(cocok['dt_o'] - rb['dt_b']).abs()).sort_values('jarak').iloc[0]
                used_b.add(rb['id_b']); used_o.add(ro['id_o'])
                beda_hari = int((rb['dt_b'] - ro['dt_o']).days)
                gabung = {**rb.to_dict(), **ro.to_dict(), 'Tanggal_Clean': rb['Tanggal_Clean']}
                gabung['Status_Rekonsiliasi'] = f'MATCH (Cocok - Beda Tanggal {beda_hari:+d} Hari | Tgl Odoo: {ro["Tanggal_Clean"]})'
                fuzzy_date_rows.append(gabung)

        split_match_rows = []
        for _, ro in o_sub[~o_sub['id_o'].isin(used_o)].iterrows():
            kandidat_b = b_sub[(~b_sub['id_b'].isin(used_b)) & ((b_sub['dt_b'] - ro['dt_o']).abs().dt.days <= 5)]
            ketemu = False
            for tgl_b, grup_b in kandidat_b.groupby('Tanggal_Clean'):
                if len(grup_b) < 2: continue
                rows_list = [r for _, r in grup_b.iterrows()]
                for k in range(2, min(len(rows_list), 6) + 1):
                    for comb in combinations(rows_list, k):
                        if abs(sum(item[col_b] for item in comb) - ro[col_o]) <= 1:
                            status_gabungan = f'MATCH (Gabungan {k} Trx Bank -> 1 Trx Odoo | Tgl Odoo: {ro["Tanggal_Clean"]})'
                            for idx_g, rb_item in enumerate(comb):
                                used_b.add(rb_item['id_b'])
                                rd = rb_item.to_dict()
                                if idx_g == 0:
                                    rd.update({key: val for key, val in ro.to_dict().items() if key not in ['Tanggal_Clean', col_b, 'Saldo']})
                                rd['Status_Rekonsiliasi'] = status_gabungan
                                split_match_rows.append(rd)
                            used_o.add(ro['id_o']); ketemu = True; break
                    if ketemu: break
                if ketemu: break

        unmatched_b = b_sub[~b_sub['id_b'].isin(used_b)].copy()
        unmatched_b['Status_Rekonsiliasi'] = 'HANYA DI BANK (Unrecorded Expense)' if tipe_str == 'Keluar' else 'HANYA DI BANK (Unrecorded Deposit)'
        unmatched_o = o_sub[~o_sub['id_o'].isin(used_o)].copy()
        unmatched_o['Status_Rekonsiliasi'] = 'HANYA DI ODOO (Outstanding Payment)' if tipe_str == 'Keluar' else 'HANYA DI ODOO (Deposit in Transit)'
        res = pd.concat([exact, pd.DataFrame(fuzzy_amt_rows), pd.DataFrame(fuzzy_date_rows), pd.DataFrame(split_match_rows), unmatched_b, unmatched_o], ignore_index=True)
        res['Tipe'] = tipe_str
        return res

    rekon_keluar = rekon_lengkap_bni(df_bank_normal, df_odoo_normal, 'Debet', 'Credit', 'Keluar')
    rekon_masuk = rekon_lengkap_bni(df_bank_normal, df_odoo_normal, 'Kredit', 'Debit', 'Masuk')
    df_total_normal = pd.concat([rekon_keluar, rekon_masuk], ignore_index=True).reset_index(drop=True)

    # Kontra Bank
    idx_bank_out = df_total_normal[df_total_normal['Status_Rekonsiliasi'] == 'HANYA DI BANK (Unrecorded Expense)'].index
    idx_bank_in = df_total_normal[df_total_normal['Status_Rekonsiliasi'] == 'HANYA DI BANK (Unrecorded Deposit)'].index
    used_in = set()
    for i_out in idx_bank_out:
        r_out = df_total_normal.loc[i_out]
        for i_in in idx_bank_in:
            if i_in in used_in: continue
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
    total_debet_bank_asli = pdf_deb_asli if pdf_deb_asli is not None else total_debet_bank_asli
    total_kredit_bank_asli = pdf_crd_asli if pdf_crd_asli is not None else total_kredit_bank_asli

    total_debit_rekon, total_credit_rekon = df_laporan_final['Debit'].fillna(0).sum(), df_laporan_final['Credit'].fillna(0).sum()
    selisih_debit_odoo, selisih_credit_odoo = round(total_debit_rekon - total_debit_bawaan, 2), round(total_credit_rekon - total_credit_bawaan, 2)
    total_debet_bank_rekon = round(df_laporan_final['Debet'].fillna(0).sum() + val_pajak_total_jagir, 2)
    total_kredit_bank_rekon = round(df_laporan_final['Kredit'].fillna(0).sum() + val_pajak_total_jagir, 2)
    selisih_debet_bank, selisih_kredit_bank = round(total_debet_bank_rekon - total_debet_bank_asli, 2), round(total_kredit_bank_rekon - total_kredit_bank_asli, 2)

    pesan_audit = "OKE 100% - Total Bank & Total Odoo Hasil Rekon SAMA PERSIS dengan Data Asli!" if (selisih_debit_odoo == 0 and selisih_credit_odoo == 0 and selisih_debet_bank == 0 and selisih_kredit_bank == 0) else f"CEK SELISIH! (Bank: {selisih_debet_bank:,.2f}/{selisih_kredit_bank:,.2f} | Odoo: {selisih_debit_odoo:,.2f}/{selisih_credit_odoo:,.2f})"

    baris_audit = pd.DataFrame([
        {'Tanggal_Clean': 'TOTAL REKON', 'Status_Rekonsiliasi': 'SUM Hasil Rekon (Termasuk Netting Pajak)', 'Debet': total_debet_bank_rekon, 'Kredit': total_kredit_bank_rekon, 'Debit': total_debit_rekon, 'Credit': total_credit_rekon},
        {'Tanggal_Clean': 'TOTAL ASLI', 'Status_Rekonsiliasi': 'Total Asli Rekening Koran & Odoo', 'Debet': total_debet_bank_asli, 'Kredit': total_kredit_bank_asli, 'Debit': total_debit_bawaan, 'Credit': total_credit_bawaan},
        {'Tanggal_Clean': 'STATUS AUDIT', 'Status_Rekonsiliasi': pesan_audit, 'Debet': selisih_debet_bank, 'Kredit': selisih_kredit_bank, 'Debit': selisih_debit_odoo, 'Credit': selisih_credit_odoo}
    ])

    df_export = pd.concat([df_laporan_final, baris_audit], ignore_index=True)
    return df_export, df_laporan_final, pesan_audit
# endregion [4]



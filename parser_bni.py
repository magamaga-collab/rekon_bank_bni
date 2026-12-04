import pdfplumber
import pandas as pd
import re
from datetime import datetime
from collections import Counter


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


def get_amount(words, date_y):
    return _merge_column_money(words, 415, 575, date_y, y_tol=20)


def get_balance(words, date_y):
    return _merge_column_money(words, 605, 800, date_y, y_tol=15)


def get_dbcr(words, date_y):
    for w in words:
        if 575 <= w["x0"] < 615 and abs(w["top"] - date_y) <= 10:
            if w["text"].strip() in ("D", "K"):
                return w["text"].strip()
    return None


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
                header_words = [w["bottom"] for w in words if w["text"].lower() == "description" and w["top"] < date_y]
                batas_atas = (max(header_words) + 4) if header_words else 265
                top_limit = batas_atas if i == 0 else (centers[i-1] + date_y) / 2
                bottom_limit = 850 if i == len(date_words) - 1 else (date_y + centers[i+1]) / 2

                row_words = [w for w in words if top_limit <= w["top"] < bottom_limit]
                tanggal = datetime.strptime(date_word["text"], "%d/%m/%Y").strftime("%Y-%m-%d")
                dbcr = get_dbcr(row_words, date_y)
                if dbcr not in ("D", "K"):
                    raise ValueError(f"DB/CR tidak ditemukan: Halaman {page_number}, tanggal {tanggal}")

                nominal = get_amount(row_words, date_y)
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


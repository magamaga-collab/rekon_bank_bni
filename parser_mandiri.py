import pdfplumber
import pandas as pd
import re
from datetime import datetime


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


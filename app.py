import io
import re
from datetime import datetime

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# KONFIGURASI HALAMAN
# ==============================================================================
st.set_page_config(
    page_title="Sistem Otomatisasi Rekap PO & RPBP",
    page_icon="📊",
    layout="wide",
)

# Regex khusus menangkap OA/SMMR7 beserta variasi typo prefix SMMR7
# Contoh yang tertangkap: OA/SMMR7/..., OA/SMMMR7/..., OA/SMR7/..., OA/SMMR/...
# Prefix lain seperti OA/SJMP/ atau OA/STI7/ otomatis diabaikan.
OA_SMMR7_REGEX = re.compile(r"OA\s*/\s*(S[MR]{2,5}7?)\s*(?:/\s*\d+)+", re.IGNORECASE)
OA_ANY_REGEX = re.compile(r"OA\s*/\s*[A-Z0-9]+(?:\s*/\s*\d+)+", re.IGNORECASE)


# ==============================================================================
# FUNGSI AUTO-CLEANING & STANDARISASI
# ==============================================================================
def detect_header_row(file_bytes: bytes, required_keywords: list[str], max_scan: int = 20) -> int:
    """Mendeteksi indeks baris header tabel (0-based) secara otomatis."""
    raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None, nrows=max_scan)
    for idx, row in raw.iterrows():
        row_text = " | ".join(str(v).strip().upper() for v in row.values if pd.notna(v))
        if all(kw.upper() in row_text for kw in required_keywords):
            return int(idx)
    return 0


def detect_gray_footer_rows(file_bytes: bytes, scan_bottom: int = 6) -> set[int]:
    """Mendeteksi baris total berwarna abu-abu di bagian akhir tabel (nomor baris Excel 1-based)."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.worksheets[0]
    gray_rows = set()
    start_row = max(1, ws.max_row - scan_bottom)
    for r in range(start_row, ws.max_row + 1):
        gray_cells = 0
        for c in range(1, ws.max_column + 1):
            fill = ws.cell(r, c).fill
            if fill and fill.fill_type == "solid" and fill.fgColor and fill.fgColor.rgb:
                rgb = str(fill.fgColor.rgb).upper()
                if len(rgb) == 8:
                    hex6 = rgb[2:]
                    if hex6 not in ("FFFFFF", "000000"):
                        rr = int(hex6[0:2], 16)
                        gg = int(hex6[2:4], 16)
                        bb = int(hex6[4:6], 16)
                        if abs(rr - gg) <= 15 and abs(gg - bb) <= 15 and 80 <= rr <= 235:
                            gray_cells += 1
        if gray_cells >= 2:
            gray_rows.add(r)
    return gray_rows


def is_gram_unit(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.upper().isin(["GR", "GRAM", "G", "GRS", "GR."])


def clean_po_file(file_bytes: bytes) -> tuple[pd.DataFrame, dict]:
    hdr = detect_header_row(file_bytes, ["NO. ORDER PRODUKSI", "NO. SO ERP"])
    gray_rows = detect_gray_footer_rows(file_bytes)
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=hdr)
    raw_rows = len(df)

    excel_row_nums = pd.Series(range(hdr + 2, hdr + 2 + len(df)), index=df.index)
    df = df[~excel_row_nums.isin(gray_rows)].copy()
    df.columns = [str(c).strip() for c in df.columns]

    if "No. Order Produksi" not in df.columns or "No. SO ERP" not in df.columns:
        raise ValueError("File PO wajib memiliki kolom 'No. Order Produksi' dan 'No. SO ERP'.")

    df = df[df["No. Order Produksi"].notna()].copy()
    df["No. Order Produksi"] = df["No. Order Produksi"].astype(str).str.strip()
    df = df[~df["No. Order Produksi"].str.upper().isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])].copy()

    info = {
        "header_row": hdr + 1,
        "raw_rows": raw_rows,
        "clean_rows": len(df),
        "gray_removed": len(gray_rows),
    }
    return df, info


def clean_rpbp_file(file_bytes: bytes) -> tuple[pd.DataFrame, dict]:
    hdr = detect_header_row(file_bytes, ["NO. TRANSAKSI", "KETERANGAN DET"])
    gray_rows = detect_gray_footer_rows(file_bytes)
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=hdr)
    raw_rows = len(df)

    excel_row_nums = pd.Series(range(hdr + 2, hdr + 2 + len(df)), index=df.index)
    df = df[~excel_row_nums.isin(gray_rows)].copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Pastikan kolom kunci tersedia
    det_col = next((c for c in df.columns if c.upper().startswith("KETERANGAN DET")), None)
    if not det_col or "NO. TRANSAKSI" not in df.columns or "KELUAR" not in df.columns:
        raise ValueError(
            "File RPBP wajib memiliki kolom 'NO. TRANSAKSI', 'KELUAR', dan 'KETERANGAN DET.'."
        )
    if det_col != "KETERANGAN DET.":
        df = df.rename(columns={det_col: "KETERANGAN DET."})

    df = df[df["NO. TRANSAKSI"].notna()].copy()
    df["NO. TRANSAKSI"] = df["NO. TRANSAKSI"].astype(str).str.strip()
    df = df[~df["NO. TRANSAKSI"].str.upper().isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])].copy()

    # Fokus hanya baris yang NO. TRANSAKSI mengandung keyword RPBP
    before_rpbp_filter = len(df)
    df = df[df["NO. TRANSAKSI"].str.upper().str.contains("RPBP", na=False)].copy()
    non_rpbp_removed = before_rpbp_filter - len(df)

    # Qty diambil dari kolom KELUAR & konversi GR -> KG
    df["KELUAR"] = pd.to_numeric(df["KELUAR"], errors="coerce").fillna(0.0)
    zero_removed = int((df["KELUAR"] <= 0).sum())
    df = df[df["KELUAR"] > 0].copy()

    df["KELUAR_KG"] = df["KELUAR"]
    df["KONVERSI_UNIT_RPBP"] = ""
    gr_converted = 0
    if "UNIT" in df.columns:
        mask_gr = is_gram_unit(df["UNIT"])
        gr_converted = int(mask_gr.sum())
        df.loc[mask_gr, "KELUAR_KG"] = df.loc[mask_gr, "KELUAR"] / 1000.0
        df.loc[mask_gr, "KONVERSI_UNIT_RPBP"] = "Konversi UNIT RPBP: GR → KG"

    info = {
        "header_row": hdr + 1,
        "raw_rows": raw_rows,
        "clean_rows": len(df),
        "gray_removed": len(gray_rows),
        "non_rpbp_removed": non_rpbp_removed,
        "zero_keluar_removed": zero_removed,
        "gr_converted": gr_converted,
    }
    return df, info


def clean_sisa_po_file(file_bytes: bytes) -> tuple[pd.DataFrame, dict]:
    hdr = detect_header_row(file_bytes, ["NO. ORDER PRODUKSI", "QTY CONES", "KETERANGAN"])
    gray_rows = detect_gray_footer_rows(file_bytes)
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=hdr)
    raw_rows = len(df)

    excel_row_nums = pd.Series(range(hdr + 2, hdr + 2 + len(df)), index=df.index)
    df = df[~excel_row_nums.isin(gray_rows)].copy()
    cols = [str(c).strip() for c in df.columns]

    ket_idx = next((i for i, c in enumerate(cols) if c.upper() == "KETERANGAN"), None)
    if ket_idx is None:
        raise ValueError("File SISA PO MASTER wajib memiliki kolom 'Keterangan'.")

    # Standarisasi nama kolom duplikat (Order Produksi vs BSC SPB/BRB/WIP)
    renamed = list(cols)
    for i in range(ket_idx):
        cu = cols[i].upper()
        if "QTY CONES" in cu or cu == "CONES":
            renamed[i] = "PO_Qty_Cones"
        elif "JUMLAH" in cu:
            renamed[i] = "PO_Jumlah"

    # Tepat di kanan kolom Keterangan: Qty Cones (BSC SPB), lalu Jumlah (BSC SPB)
    bsc_labels = [
        "BSC_SPB_Qty_Cones",
        "BSC_SPB_Jumlah",
        "BSC_BRB_Qty_Cones",
        "BSC_BRB_Jumlah",
        "BSC_WIP_Cones",
        "BSC_WIP_Jumlah",
    ]
    for offset, label in enumerate(bsc_labels, start=1):
        if ket_idx + offset < len(renamed):
            renamed[ket_idx + offset] = label

    df.columns = renamed

    if "No. Order Produksi" not in df.columns:
        raise ValueError("File SISA PO MASTER wajib memiliki kolom 'No. Order Produksi'.")

    df = df[df["No. Order Produksi"].notna()].copy()
    df["No. Order Produksi"] = df["No. Order Produksi"].astype(str).str.strip()
    df = df[~df["No. Order Produksi"].str.upper().isin(["", "NAN", "NONE", "TOTAL", "GRAND TOTAL"])].copy()

    # Format tanggal bersih
    if "Tanggal" in df.columns:
        dt = pd.to_datetime(df["Tanggal"], errors="coerce")
        df["Tanggal"] = dt.dt.strftime("%Y-%m-%d").fillna(df["Tanggal"].astype(str))

    for col in ["PO_Qty_Cones", "PO_Jumlah", "BSC_SPB_Qty_Cones", "BSC_SPB_Jumlah"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
        else:
            df[col] = 0.0

    # Konversi satuan GR -> KG untuk Jumlah PO & Jumlah Supply BSC
    df["PO_Jumlah_KG"] = df["PO_Jumlah"]
    df["BSC_SPB_Jumlah_KG"] = df["BSC_SPB_Jumlah"]
    df["KONVERSI_UNIT_SISA"] = ""
    gr_converted = 0
    if "Satuan" in df.columns:
        mask_gr = is_gram_unit(df["Satuan"])
        gr_converted = int(mask_gr.sum())
        df.loc[mask_gr, "PO_Jumlah_KG"] = df.loc[mask_gr, "PO_Jumlah"] / 1000.0
        df.loc[mask_gr, "BSC_SPB_Jumlah_KG"] = df.loc[mask_gr, "BSC_SPB_Jumlah"] / 1000.0
        df.loc[mask_gr, "KONVERSI_UNIT_SISA"] = "Konversi Satuan SISA PO: GR → KG"

    info = {
        "header_row": hdr + 1,
        "raw_rows": raw_rows,
        "clean_rows": len(df),
        "gray_removed": len(gray_rows),
        "gr_converted": gr_converted,
    }
    return df, info


# ==============================================================================
# EKSTRAKSI KODE OA SMMR7 & DETEKSI/PERBAIKAN TYPO
# ==============================================================================
def extract_smmr7_codes(text, enable_autofix: bool = True) -> list[dict]:
    """Mengekstrak seluruh kode OA SMMR7 dalam 1 sel dan memperbaiki typo deterministik."""
    if pd.isna(text):
        return []
    s = str(text)
    results = []
    for m in OA_SMMR7_REGEX.finditer(s):
        raw = m.group(0).strip()
        cleaned = re.sub(r"\s+", "", raw.upper())
        parts = cleaned.split("/")
        notes = []

        if enable_autofix:
            # 1. Typo prefix (misal: SMMMR7, SMR7, SMMR -> SMMR7)
            if parts[1] != "SMMR7":
                notes.append(f"Prefix typo '{parts[1]}' → 'SMMR7'")
                parts[1] = "SMMR7"

            # 2. Typo tahun 3 digit (misal: 226 -> 2026)
            if len(parts) >= 3 and re.fullmatch(r"2\d{2}", parts[2]):
                fixed_yr = "20" + parts[2][1:]
                notes.append(f"Tahun typo '{parts[2]}' → '{fixed_yr}'")
                parts[2] = fixed_yr

            # 3. Typo urutan 5 digit kelebihan angka nol di depan (misal: 00002 -> 0002)
            if len(parts) == 6 and len(parts[5]) == 5 and parts[5].startswith("00"):
                fixed_seq = parts[5][1:]
                notes.append(f"Urutan typo '{parts[5]}' → '{fixed_seq}'")
                parts[5] = fixed_seq

        normalized = "/".join(parts)
        is_valid = bool(re.fullmatch(r"OA/SMMR7/\d{4}/\d{2}/\d{2}/\d{4}", normalized))
        if not is_valid:
            notes.append(f"Format OA tidak lengkap/tidak standar ({normalized})")

        results.append(
            {
                "raw": raw,
                "normalized": normalized,
                "typo_note": "; ".join(notes),
                "is_valid": is_valid,
            }
        )
    return results


def join_unique(values) -> str:
    cleaned = [str(v).strip() for v in values if pd.notna(v) and str(v).strip() not in ("", "nan", "None")]
    return ", ".join(dict.fromkeys(cleaned))


def suggest_po_candidates(oa_norm: str, po_oa_set: set[str]) -> str:
    parts = oa_norm.split("/")
    seq = parts[-1] if len(parts) >= 2 else ""
    cands = []
    if len(parts) >= 4 and seq:
        ym = f"/{parts[2]}/{parts[3]}/"
        cands = [o for o in po_oa_set if ym in o and o.endswith("/" + seq)]
    if not cands and seq:
        cands = [o for o in po_oa_set if o.endswith("/" + seq)]
    return ", ".join(sorted(cands)[:5]) if cands else "-"


# ==============================================================================
# PROSES UTAMA PENGOLAHAN DATA
# ==============================================================================
def process_all_data(
    po_bytes: bytes,
    rpbp_bytes: bytes,
    sisa_bytes: bytes,
    enable_autofix: bool = True,
    include_catatan_col: bool = True,
) -> dict:
    # 1. Cleaning 3 file master
    df_po, info_po = clean_po_file(po_bytes)
    df_rpbp, info_rpbp = clean_rpbp_file(rpbp_bytes)
    df_sisa, info_sisa = clean_sisa_po_file(sisa_bytes)

    # 2. Ekstrak OA SMMR7 dari file PO (No. SO ERP)
    po_records = []
    for _, row in df_po.iterrows():
        for item in extract_smmr7_codes(row.get("No. SO ERP", ""), enable_autofix=enable_autofix):
            po_records.append(
                {
                    "No. Order Produksi": row["No. Order Produksi"],
                    "PO_OA_RAW": item["raw"],
                    "OA_NORM": item["normalized"],
                    "PO_TYPO_NOTE": item["typo_note"],
                    "PO_VALID": item["is_valid"],
                }
            )

    df_po_oa = (
        pd.DataFrame(po_records).drop_duplicates(subset=["No. Order Produksi", "OA_NORM"])
        if po_records
        else pd.DataFrame(columns=["No. Order Produksi", "PO_OA_RAW", "OA_NORM", "PO_TYPO_NOTE", "PO_VALID"])
    )

    po_map = {}
    if not df_po_oa.empty:
        po_map = (
            df_po_oa.groupby("OA_NORM")
            .agg(
                {
                    "No. Order Produksi": lambda x: list(dict.fromkeys(x)),
                    "PO_TYPO_NOTE": lambda x: "; ".join(dict.fromkeys(v for v in x if v)),
                    "PO_OA_RAW": lambda x: ", ".join(dict.fromkeys(x)),
                }
            )
            .to_dict("index")
        )
    po_oa_set = set(po_map.keys())
    sisa_op_set = set(df_sisa["No. Order Produksi"])

    # 3. Ekstrak OA SMMR7 dari file RPBP (KETERANGAN DET.) — proses satu per satu jika > 1 OA
    rpbp_oa_records = []
    audit_records = []

    for _, row in df_rpbp.iterrows():
        det_str = str(row.get("KETERANGAN DET.", ""))
        ket_str = str(row.get("KETERANGAN", ""))
        extracted = extract_smmr7_codes(det_str, enable_autofix=enable_autofix)

        if not extracted:
            other_oa = OA_ANY_REGEX.findall(det_str.upper())
            ket_smmr7 = extract_smmr7_codes(ket_str, enable_autofix=enable_autofix)
            if other_oa:
                diag = f"Kode OA bukan SMMR7 ({', '.join(other_oa)}) — diabaikan sesuai aturan."
            elif ket_smmr7:
                diag = (
                    f"Tidak ada OA SMMR7 di KETERANGAN DET. "
                    f"(Info: ditemukan {ket_smmr7[0]['normalized']} di kolom KETERANGAN)."
                )
            else:
                diag = "Tidak ditemukan kode OA SMMR7 di KETERANGAN DET. — diabaikan."

            audit_records.append(
                {
                    "KATEGORI AUDIT": "Diabaikan (Non-SMMR7 / Tanpa OA)",
                    "NO. TRANSAKSI": row["NO. TRANSAKSI"],
                    "TANGGAL RPBP": str(row.get("TANGGAL", "")),
                    "KODE VARIANT": str(row.get("KODE VARIANT", "")),
                    "NAMA VARIANT": str(row.get("NAMA VARIANT", "")),
                    "KELUAR (KG)": round(float(row["KELUAR_KG"]), 4),
                    "KODE OA TERDETEKSI": "-",
                    "KETERANGAN DET.": det_str,
                    "DIAGNOSA": diag,
                    "SARAN KANDIDAT DI PO": "-",
                }
            )
            continue

        for item in extracted:
            rpbp_oa_records.append(
                {
                    "NO. TRANSAKSI": row["NO. TRANSAKSI"],
                    "TANGGAL_RPBP": str(row.get("TANGGAL", "")),
                    "KODE VARIANT": str(row.get("KODE VARIANT", "")),
                    "NAMA VARIANT": str(row.get("NAMA VARIANT", "")),
                    "KELUAR_KG": float(row["KELUAR_KG"]),
                    "KETERANGAN DET.": det_str,
                    "RPBP_OA_RAW": item["raw"],
                    "OA_NORM": item["normalized"],
                    "RPBP_TYPO_NOTE": item["typo_note"],
                    "RPBP_VALID": item["is_valid"],
                    "KONVERSI_UNIT_RPBP": row.get("KONVERSI_UNIT_RPBP", ""),
                }
            )

    df_rpbp_oa = pd.DataFrame(rpbp_oa_records)

    # 4. Matching RPBP OA <-> PO OA -> Tarik No. Order Produksi -> Suntik Kode OA ke SISA PO
    matched_op_to_oa: dict[str, list[str]] = {}
    op_notes: dict[str, list[str]] = {}

    if not df_rpbp_oa.empty:
        for oa_norm, grp in df_rpbp_oa.groupby("OA_NORM", sort=False):
            rpbp_txs = join_unique(grp["NO. TRANSAKSI"])
            rpbp_raws = join_unique(grp["RPBP_OA_RAW"])
            rpbp_typo = "; ".join(dict.fromkeys(v for v in grp["RPBP_TYPO_NOTE"] if v))
            rpbp_unit_note = join_unique(grp["KONVERSI_UNIT_RPBP"])
            qty_sum = round(float(grp["KELUAR_KG"].sum()), 4)
            kvar = join_unique(grp["KODE VARIANT"])
            nvar = join_unique(grp["NAMA VARIANT"])

            if oa_norm not in po_map:
                sugg = suggest_po_candidates(oa_norm, po_oa_set)
                if not grp["RPBP_VALID"].all():
                    cat = "Unmatched — Typo Format OA di RPBP"
                    diag = f"Format kode OA di RPBP tidak standar/typo ({rpbp_raws}: {rpbp_typo})."
                else:
                    cat = "Unmatched — Belum Ada di File PO"
                    diag = f"Kode OA {oa_norm} berformat valid, namun tidak ditemukan di kolom No. SO ERP file PO."

                audit_records.append(
                    {
                        "KATEGORI AUDIT": cat,
                        "NO. TRANSAKSI": rpbp_txs,
                        "TANGGAL RPBP": str(grp["TANGGAL_RPBP"].iloc[0]),
                        "KODE VARIANT": kvar,
                        "NAMA VARIANT": nvar,
                        "KELUAR (KG)": qty_sum,
                        "KODE OA TERDETEKSI": rpbp_raws,
                        "KETERANGAN DET.": str(grp["KETERANGAN DET."].iloc[0]),
                        "DIAGNOSA": diag,
                        "SARAN KANDIDAT DI PO": sugg,
                    }
                )
            else:
                ops = po_map[oa_norm]["No. Order Produksi"]
                po_typo = po_map[oa_norm]["PO_TYPO_NOTE"]
                po_raw = po_map[oa_norm]["PO_OA_RAW"]

                found_in_sisa = [op for op in ops if op in sisa_op_set]
                missing_in_sisa = [op for op in ops if op not in sisa_op_set]

                for op in found_in_sisa:
                    matched_op_to_oa.setdefault(op, []).append(oa_norm)
                    notes = []
                    if po_typo:
                        notes.append(f"Auto-fix typo di PO ({po_raw} → {oa_norm}): {po_typo}")
                    if rpbp_typo:
                        notes.append(f"Auto-fix typo di RPBP ({rpbp_raws} → {oa_norm}): {rpbp_typo}")
                    if rpbp_unit_note:
                        notes.append(rpbp_unit_note)
                    if notes:
                        op_notes.setdefault(op, []).extend(notes)

                if po_typo or rpbp_typo:
                    audit_records.append(
                        {
                            "KATEGORI AUDIT": "Matched (Auto-Fix Typo)",
                            "NO. TRANSAKSI": rpbp_txs,
                            "TANGGAL RPBP": str(grp["TANGGAL_RPBP"].iloc[0]),
                            "KODE VARIANT": kvar,
                            "NAMA VARIANT": nvar,
                            "KELUAR (KG)": qty_sum,
                            "KODE OA TERDETEKSI": oa_norm,
                            "KETERANGAN DET.": str(grp["KETERANGAN DET."].iloc[0]),
                            "DIAGNOSA": (
                                f"Berhasil di-match setelah perbaikan typo otomatis "
                                f"(PO: {po_raw} | RPBP: {rpbp_raws} → {oa_norm}). OP: {', '.join(ops)}"
                            ),
                            "SARAN KANDIDAT DI PO": oa_norm,
                        }
                    )

                if missing_in_sisa:
                    audit_records.append(
                        {
                            "KATEGORI AUDIT": "Tidak Ada di SISA PO (Kemungkinan Closed)",
                            "NO. TRANSAKSI": rpbp_txs,
                            "TANGGAL RPBP": str(grp["TANGGAL_RPBP"].iloc[0]),
                            "KODE VARIANT": kvar,
                            "NAMA VARIANT": nvar,
                            "KELUAR (KG)": qty_sum,
                            "KODE OA TERDETEKSI": oa_norm,
                            "KETERANGAN DET.": str(grp["KETERANGAN DET."].iloc[0]),
                            "DIAGNOSA": (
                                f"Kode OA {oa_norm} ditemukan di PO, tetapi {len(missing_in_sisa)} "
                                f"No. Order Produksi tidak ada di SISA PO MASTER: {', '.join(missing_in_sisa)}"
                            ),
                            "SARAN KANDIDAT DI PO": "-",
                        }
                    )

    # Tambahkan kolom baru "Kode OA" di SISA PO MASTER
    df_sisa_with_oa = df_sisa.copy()
    df_sisa_with_oa["Kode OA"] = df_sisa_with_oa["No. Order Produksi"].map(
        lambda op: ", ".join(dict.fromkeys(matched_op_to_oa[op])) if op in matched_op_to_oa else ""
    )

    # 5. Agregasi RPBP per Kode OA (Opsi A: 1 OA dengan banyak transaksi RPBP digabung & dijumlahkan)
    rpbp_agg_dict = {}
    if not df_rpbp_oa.empty:
        rpbp_agg = df_rpbp_oa.groupby("OA_NORM", as_index=False).agg(
            {
                "NO. TRANSAKSI": join_unique,
                "KODE VARIANT": join_unique,
                "NAMA VARIANT": join_unique,
                "KELUAR_KG": "sum",
            }
        )
        rpbp_agg_dict = rpbp_agg.set_index("OA_NORM").to_dict("index")

    # 6. Bentuk Tabel Rekap per KODE PIOB unik (gabung koma jika 1 PIOB punya >1 warna/baris)
    sisa_matched = df_sisa_with_oa[df_sisa_with_oa["Kode OA"] != ""].copy()
    rekap_rows = []

    if not sisa_matched.empty:
        sisa_grouped = sisa_matched.groupby("No. Order Produksi", sort=False, as_index=False).agg(
            {
                "Tanggal": "first",
                "Kode OA": "first",
                "Benang": join_unique,
                "Warna": join_unique,
                "Keterangan": join_unique,
                "PO_Qty_Cones": "sum",
                "PO_Jumlah_KG": "sum",
                "BSC_SPB_Qty_Cones": "sum",
                "BSC_SPB_Jumlah_KG": "sum",
                "KONVERSI_UNIT_SISA": join_unique,
            }
        )

        for _, r in sisa_grouped.iterrows():
            op = r["No. Order Produksi"]
            oa_list = list(dict.fromkeys(matched_op_to_oa.get(op, [])))

            # Opsi B: Qty RPBP per OA ditampilkan di setiap baris PIOB milik OA tersebut
            txs, kvars, nvars = [], [], []
            qty_rpbp = 0.0
            for oa in oa_list:
                info = rpbp_agg_dict.get(oa)
                if info:
                    txs.extend(t.strip() for t in info["NO. TRANSAKSI"].split(",") if t.strip())
                    kvars.extend(t.strip() for t in info["KODE VARIANT"].split(",") if t.strip())
                    nvars.extend(t.strip() for t in info["NAMA VARIANT"].split(",") if t.strip())
                    qty_rpbp += float(info["KELUAR_KG"])

            notes = list(dict.fromkeys(op_notes.get(op, [])))
            if r["KONVERSI_UNIT_SISA"]:
                notes.append(r["KONVERSI_UNIT_SISA"])

            row_dict = {
                "Tanggal": r["Tanggal"],
                "KODE PIOB": op,
                "KODE OA": ", ".join(oa_list),
                "KODE RPBP": ", ".join(dict.fromkeys(txs)),
                "Benang SISA PO": r["Benang"],
                "Kode Variant RPBP": ", ".join(dict.fromkeys(kvars)),
                "Nama Variant RPBP": ", ".join(dict.fromkeys(nvars)),
                "Warna": r["Warna"],
                "Keterangan": r["Keterangan"],
                "Qty PO (Cones)": int(round(r["PO_Qty_Cones"])) if float(r["PO_Qty_Cones"]).is_integer() else round(float(r["PO_Qty_Cones"]), 2),
                "Qty PO (KG)": round(float(r["PO_Jumlah_KG"]), 4),
                "Qty RPBP (KG)": round(float(qty_rpbp), 4),
                "Qty Supply BSC (Cones)": int(round(r["BSC_SPB_Qty_Cones"])) if float(r["BSC_SPB_Qty_Cones"]).is_integer() else round(float(r["BSC_SPB_Qty_Cones"]), 2),
                "Qty Supply BSC (KG)": round(float(r["BSC_SPB_Jumlah_KG"]), 4),
            }
            if include_catatan_col:
                row_dict["Catatan Sistem"] = "; ".join(notes)
            rekap_rows.append(row_dict)

    base_cols = [
        "Tanggal",
        "KODE PIOB",
        "KODE OA",
        "KODE RPBP",
        "Benang SISA PO",
        "Kode Variant RPBP",
        "Nama Variant RPBP",
        "Warna",
        "Keterangan",
        "Qty PO (Cones)",
        "Qty PO (KG)",
        "Qty RPBP (KG)",
        "Qty Supply BSC (Cones)",
        "Qty Supply BSC (KG)",
    ]
    if include_catatan_col:
        base_cols.append("Catatan Sistem")

    df_rekap = pd.DataFrame(rekap_rows, columns=base_cols)
    df_audit = pd.DataFrame(audit_records)

    # Susun ulang kolom SISA PO WITH OA agar rapi saat diekspor
    sisa_export_cols = [
        c
        for c in df_sisa_with_oa.columns
        if c not in ("PO_Jumlah_KG", "BSC_SPB_Jumlah_KG", "KONVERSI_UNIT_SISA", "Kode OA")
    ]
    insert_pos = sisa_export_cols.index("No. Order Produksi") + 1
    sisa_export_cols.insert(insert_pos, "Kode OA")
    df_sisa_export = df_sisa_with_oa[sisa_export_cols].copy()

    # Hitung total RPBP unik (tidak double-count antar PIOB dalam OA yang sama) untuk KPI
    unique_rpbp_kg = 0.0
    if not df_rpbp_oa.empty and matched_op_to_oa:
        matched_oas_in_rekap = set(oa for oas in matched_op_to_oa.values() for oa in oas)
        matched_tx = df_rpbp_oa[df_rpbp_oa["OA_NORM"].isin(matched_oas_in_rekap)].drop_duplicates(
            subset=["NO. TRANSAKSI", "KODE VARIANT", "KELUAR_KG"]
        )
        unique_rpbp_kg = round(float(matched_tx["KELUAR_KG"].sum()), 2)

    return {
        "df_rekap": df_rekap,
        "df_sisa_export": df_sisa_export,
        "df_audit": df_audit,
        "info": {"po": info_po, "rpbp": info_rpbp, "sisa": info_sisa},
        "unique_rpbp_kg": unique_rpbp_kg,
    }


# ==============================================================================
# EKSPOR EXCEL MULTI-SHEET TERFORMAT RAPI
# ==============================================================================
def build_excel_download(df_rekap: pd.DataFrame, df_sisa_export: pd.DataFrame, df_audit: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_rekap.to_excel(writer, sheet_name="REKAP_DATA", index=False)
        df_sisa_export.to_excel(writer, sheet_name="SISA_PO_WITH_OA", index=False)
        df_audit.to_excel(writer, sheet_name="AUDIT_DIAGNOSA", index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=10)
        zebra_fill = PatternFill(start_color="F2F5FB", end_color="F2F5FB", fill_type="solid")
        typo_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        thin_border = Border(
            left=Side(style="thin", color="D9D9D9"),
            right=Side(style="thin", color="D9D9D9"),
            top=Side(style="thin", color="D9D9D9"),
            bottom=Side(style="thin", color="D9D9D9"),
        )

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            catatan_col_idx = None
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(1, col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = thin_border
                if str(cell.value).strip() == "Catatan Sistem":
                    catatan_col_idx = col_idx

            for row_idx in range(2, ws.max_row + 1):
                has_note = (
                    sheet_name == "REKAP_DATA"
                    and catatan_col_idx is not None
                    and bool(str(ws.cell(row_idx, catatan_col_idx).value or "").strip())
                )
                for col_idx in range(1, ws.max_column + 1):
                    c = ws.cell(row_idx, col_idx)
                    c.border = thin_border
                    c.alignment = Alignment(vertical="center")
                    if has_note:
                        c.fill = typo_fill
                    elif row_idx % 2 == 1:
                        c.fill = zebra_fill
                    if isinstance(c.value, float):
                        c.number_format = "#,##0.00"
                    elif isinstance(c.value, int):
                        c.number_format = "#,##0"

            for col_idx in range(1, ws.max_column + 1):
                col_letter = get_column_letter(col_idx)
                max_len = 0
                for row_idx in range(1, min(ws.max_row + 1, 250)):
                    val = ws.cell(row_idx, col_idx).value
                    if val is not None:
                        max_len = max(max_len, len(str(val)))
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)

    output.seek(0)
    return output.getvalue()


# ==============================================================================
# ANTARMUKA WEB STREAMLIT
# ==============================================================================
st.title("📊 Sistem Otomatisasi Pengolahan Data PO, RPBP & SISA PO")
st.caption(
    "Fokus transaksi **RPBP** & kode **OA/SMMR7** • Auto-cleaning header & baris total • "
    "Konversi otomatis **GR → KG** • Deteksi & perbaikan typo otomatis"
)

# Sidebar Pengaturan
with st.sidebar:
    st.header("⚙️ Pengaturan Proses")
    enable_autofix = st.toggle(
        "Auto-Fix Typo OA SMMR7",
        value=True,
        help="Otomatis memperbaiki typo jelas seperti SMMMR7 → SMMR7, tahun 226 → 2026, urutan 00002 → 0002, dan mencatatnya.",
    )
    include_catatan_col = st.toggle(
        "Tampilkan Kolom 'Catatan Sistem'",
        value=True,
        help="Menambahkan kolom catatan di sebelah kanan tabel rekap jika ada perbaikan typo atau konversi satuan.",
    )
    st.divider()
    st.markdown(
        """
        **Aturan Aktif:**
        - Filter RPBP: hanya `NO. TRANSAKSI` mengandung `RPBP`
        - Kolom Qty RPBP: `KELUAR` (abaikan `STATUS`)
        - Kode OA diproses: khusus `OA/SMMR7`
        - Multi-OA dalam 1 sel: diproses satu per satu
        - Multi-RPBP per OA: digabung koma & qty dijumlah
        - Multi-PIOB per OA: 1 baris per PIOB unik, Qty RPBP ditampilkan per baris
        - Multi-warna per PIOB: digabung koma
        """
    )

# Area Upload 3 File Master
st.subheader("1. Upload 3 File Master Excel")
col_u1, col_u2, col_u3 = st.columns(3)
with col_u1:
    file_po = st.file_uploader("File Master PO (.xlsx)", type=["xlsx", "xls"], key="po_up")
with col_u2:
    file_rpbp = st.file_uploader("File Master RPBP (.xlsx)", type=["xlsx", "xls"], key="rpbp_up")
with col_u3:
    file_sisa = st.file_uploader("File Master SISA PO (.xlsx)", type=["xlsx", "xls"], key="sisa_up")

ready = all([file_po, file_rpbp, file_sisa])
btn_process = st.button(
    "🚀 Proses Data Sekarang",
    type="primary",
    use_container_width=True,
    disabled=not ready,
)

if btn_process and ready:
    with st.spinner("Membersihkan file, mencocokkan kode OA SMMR7, dan menyusun rekap..."):
        try:
            result = process_all_data(
                po_bytes=file_po.getvalue(),
                rpbp_bytes=file_rpbp.getvalue(),
                sisa_bytes=file_sisa.getvalue(),
                enable_autofix=enable_autofix,
                include_catatan_col=include_catatan_col,
            )
            st.session_state["result"] = result
            st.success("Pengolahan data selesai!")
        except Exception as e:
            st.error(f"Terjadi kesalahan saat memproses file: {e}")

# Tampilkan Hasil Jika Sudah Diproses
if "result" in st.session_state:
    res = st.session_state["result"]
    df_rekap = res["df_rekap"]
    df_sisa_export = res["df_sisa_export"]
    df_audit = res["df_audit"]
    info = res["info"]

    st.divider()
    st.subheader("2. Ringkasan Hasil & Unduh File")

    # KPI Cards
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Total Baris Rekap (PIOB)", f"{len(df_rekap):,}")
    m2.metric("Total Qty PO (KG)", f"{df_rekap['Qty PO (KG)'].sum():,.2f}")
    m3.metric(
        "Total RPBP Unik (KG)",
        f"{res['unique_rpbp_kg']:,.2f}",
        help="Dihitung unik per transaksi RPBP yang match agar tidak double-count antar PIOB dalam OA yang sama.",
    )
    m4.metric("Total Supply BSC (KG)", f"{df_rekap['Qty Supply BSC (KG)'].sum():,.2f}")

    unmatched_cnt = (
        int(df_audit["KATEGORI AUDIT"].str.startswith("Unmatched").sum())
        if not df_audit.empty
        else 0
    )
    typo_fixed_cnt = (
        int((df_audit["KATEGORI AUDIT"] == "Matched (Auto-Fix Typo)").sum())
        if not df_audit.empty
        else 0
    )
    m5.metric("Auto-Fix Typo / Unmatched", f"{typo_fixed_cnt} / {unmatched_cnt}")

    # Info Auto-Cleaning
    with st.expander("🧹 Detail Proses Auto-Cleaning 3 File Master", expanded=False):
        c1, c2, c3 = st.columns(3)
        c1.info(
            f"**PO:** Header baris {info['po']['header_row']} | "
            f"{info['po']['clean_rows']:,} baris bersih | "
            f"{info['po']['gray_removed']} baris total abu-abu dibuang"
        )
        c2.info(
            f"**RPBP:** Header baris {info['rpbp']['header_row']} | "
            f"{info['rpbp']['clean_rows']:,} baris RPBP aktif | "
            f"{info['rpbp']['non_rpbp_removed']} non-RPBP dibuang | "
            f"{info['rpbp']['gr_converted']} konversi GR→KG"
        )
        c3.info(
            f"**SISA PO:** Header baris {info['sisa']['header_row']} | "
            f"{info['sisa']['clean_rows']:,} baris bersih | "
            f"{info['sisa']['gr_converted']} konversi GR→KG"
        )

    # Tombol Unduh Excel Multi-Sheet
    excel_bytes = build_excel_download(df_rekap, df_sisa_export, df_audit)
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button(
        label="📥 Download Hasil Excel Lengkap (3 Sheet: Rekap + SISA PO + Audit)",
        data=excel_bytes,
        file_name=f"REKAP_PO_RPBP_{ts}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    # Tabs Tampilan Data
    tab1, tab2, tab3 = st.tabs(
        [
            f"📋 Rekap Data ({len(df_rekap)})",
            f"🗂️ SISA PO + Kode OA ({len(df_sisa_export)})",
            f"🔍 Audit Typo & Unmatched ({len(df_audit)})",
        ]
    )

    with tab1:
        f1, f2, f3 = st.columns([2, 2, 1])
        search_q = f1.text_input("Cari Kode PIOB / OA / RPBP / Benang / Warna", "")
        benang_opts = sorted(df_rekap["Benang SISA PO"].dropna().unique().tolist())
        sel_benang = f2.multiselect("Filter Benang SISA PO", benang_opts)
        only_typo = f3.checkbox("Hanya baris ada Catatan", value=False)

        df_view = df_rekap.copy()
        if search_q:
            mask = df_view.astype(str).apply(lambda col: col.str.contains(search_q, case=False, na=False)).any(axis=1)
            df_view = df_view[mask]
        if sel_benang:
            df_view = df_view[df_view["Benang SISA PO"].isin(sel_benang)]
        if only_typo and "Catatan Sistem" in df_view.columns:
            df_view = df_view[df_view["Catatan Sistem"].astype(str).str.strip() != ""]

        st.dataframe(df_view, use_container_width=True, height=500)

    with tab2:
        only_with_oa = st.checkbox("Tampilkan hanya baris SISA PO yang mendapat Kode OA", value=True)
        df_sisa_view = df_sisa_export[df_sisa_export["Kode OA"] != ""] if only_with_oa else df_sisa_export
        st.dataframe(df_sisa_view, use_container_width=True, height=500)

    with tab3:
        if df_audit.empty:
            st.success("Tidak ada catatan audit atau transaksi unmatched.")
        else:
            cats = sorted(df_audit["KATEGORI AUDIT"].unique().tolist())
            sel_cats = st.multiselect("Filter Kategori Audit", cats, default=cats)
            st.dataframe(
                df_audit[df_audit["KATEGORI AUDIT"].isin(sel_cats)],
                use_container_width=True,
                height=500,
            )

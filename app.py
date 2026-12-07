import streamlit as st
import pandas as pd
import re
import io
import csv
import statistics
import hashlib
import sys
from functools import lru_cache
from datetime import datetime, timedelta
from collections import defaultdict, deque
from zoneinfo import ZoneInfo


# ============================================================
# CONFIG
# ============================================================

st.set_page_config(
    page_title="Rekonsiliasi Bank Fastpay",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Rekonsiliasi Bank Fastpay")
st.write(
    "Dashboard rekonsiliasi otomatis antara data deposit FMSS "
    "dengan mutasi bank."
)

st.divider()


# ============================================================
# SESSION STATE
# ============================================================

DEFAULT_STATE = {
    "sudah_diproses": False,
    "df_matched": pd.DataFrame(),
    "df_selisih_int": pd.DataFrame(),
    "df_selisih_bnk": pd.DataFrame(),
    "df_invalid_int": pd.DataFrame(),
    "df_invalid_bnk": pd.DataFrame(),
    "recon_dates": [],
    "summary": {},
    "pilihan_bank_terakhir": "",
    "recon_mode": "",
    "recon_now_label": "",
    "df_bniva_h1_cutoff": pd.DataFrame(),
    "df_bniva_h1_retry": pd.DataFrame(),
    "df_bniva_time_anomaly": pd.DataFrame(),
    "df_bniva_fmss_delay": pd.DataFrame(),
    "df_bniva_delay_time_anomaly": pd.DataFrame(),
    "df_bniva_coverage_gap": pd.DataFrame(),
    "df_bniva_pending_fmss": pd.DataFrame(),
    "bniva_delay_meta": {},
    "bniva_coverage_meta": {},
    "df_mandiriva_pending_bank_update": pd.DataFrame(),
    "df_mandiriva_bank_unverified": pd.DataFrame(),
    "df_mandiriva_false_prefix": pd.DataFrame(),
    "mandiriva_freshness_meta": {},
    "df_permata_pending_fmss": pd.DataFrame(),
    "df_permata_pending_bank": pd.DataFrame(),
    "df_permata_non_faspay": pd.DataFrame(),
    "permata_coverage_meta": {},
    "df_britiket_results": pd.DataFrame(),
    "df_britiket_bank_review": pd.DataFrame(),
    "df_britiket_ambiguous": pd.DataFrame(),
    "britiket_meta": {},
    "indomaret_result": {}
}

for key, value in DEFAULT_STATE.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ============================================================
# HELPER FUNCTIONS
# ============================================================

def find_column(df, candidates, required=True):
    """
    Mencari nama kolom berdasarkan exact match / case-insensitive.
    """

    if df is None or df.empty:
        if required:
            raise ValueError(
                f"Data kosong. Tidak dapat mencari kolom: {candidates}"
            )
        return None

    # Exact match
    for candidate in candidates:
        if candidate in df.columns:
            return candidate

    # Case insensitive
    mapping = {
        str(col).strip().lower(): col
        for col in df.columns
    }

    for candidate in candidates:
        key = str(candidate).strip().lower()

        if key in mapping:
            return mapping[key]

    if required:
        raise ValueError(
            f"Kolom tidak ditemukan. Dicari salah satu dari: {candidates}. "
            f"Kolom tersedia: {list(df.columns)}"
        )

    return None


def read_uploaded_file(uploaded_file):
    """
    Membaca CSV / XLSX secara aman.
    """

    uploaded_file.seek(0)

    filename = uploaded_file.name.lower()

    if filename.endswith(".csv"):

        # Tetap menggunakan logic pembacaan CSV
        # yang sama dengan script sebelumnya.
        return pd.read_csv(
            uploaded_file,
            sep=None,
            engine="python"
        )

    elif filename.endswith(".xlsx"):

        return pd.read_excel(uploaded_file)

    else:

        raise ValueError(
            f"Format file tidak didukung: {uploaded_file.name}"
        )


def clean_numeric(series):
    """
    Normalisasi nominal menjadi numeric.
    Menangani format angka umum.
    """

    if pd.api.types.is_numeric_dtype(series):

        return pd.to_numeric(
            series,
            errors="coerce"
        ).fillna(0)

    cleaned = (
        series.astype(str)
        .str.replace("Rp", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace(",", "", regex=False)
    )

    return pd.to_numeric(
        cleaned,
        errors="coerce"
    ).fillna(0)


def parse_datetime(series):
    """
    Parsing tanggal/waktu secara aman.
    """

    return pd.to_datetime(
        series,
        errors="coerce"
    )


# ============================================================
# H0 / INTRADAY AWARENESS
# ============================================================
# Layer ini hanya menentukan konteks tanggal rekonsiliasi dan tidak
# mengubah matching dasar BRIVA / BNIVA / BCAVA / MANDIRIVA.

JAKARTA_TIMEZONE = ZoneInfo("Asia/Jakarta")
H0_FUTURE_TIME_TOLERANCE_MINUTES = 5


def get_jakarta_now():
    """
    Waktu lokal operasional Fastpay (Asia/Jakarta).
    """

    return datetime.now(JAKARTA_TIMEZONE)


def get_jakarta_now_naive():
    """
    Versi naive untuk dibandingkan dengan datetime dari file bank/FMSS.
    """

    return get_jakarta_now().replace(tzinfo=None)


def get_recon_mode(recon_dates, now_value=None):
    """
    Auto-detect mode rekonsiliasi.

    H0:
        hanya ada satu target date dan tanggal tersebut sama dengan hari ini.

    HISTORICAL:
        target date sudah lewat / multi-date.
    """

    if now_value is None:
        now_value = get_jakarta_now()

    normalized_dates = []

    for value in recon_dates or []:
        try:
            normalized_dates.append(pd.to_datetime(value).date())
        except Exception:
            pass

    normalized_dates = sorted(set(normalized_dates))

    if (
        len(normalized_dates) == 1
        and normalized_dates[0] == now_value.date()
    ):
        return "H0"

    return "HISTORICAL"


def format_recon_now_label(now_value=None):
    if now_value is None:
        now_value = get_jakarta_now()

    return now_value.strftime("%d %B %Y %H:%M:%S WIB")


# ============================================================
# FMSS INPUT COMPATIBILITY LAYER
# ============================================================
# Tujuan:
# - menerima export FMSS langsung (status = "Sukses"),
# - menerima hasil query (status = 1 / TRUE / SUCCESS),
# - tetap tahan jika tanggal dari Excel terbaca sebagai serial number,
# - TIDAK mengubah logic matching BRIVA / BNIVA / BCAVA / MANDIRIVA.

FMSS_SUCCESS_TEXT_VALUES = {
    "SUKSES",
    "SUCCESS",
    "BERHASIL",
    "TRUE",
    "YES",
    "Y"
}


def normalize_fmss_status_series(series):
    """
    Normalisasi status transaksi FMSS ke bentuk canonical.

    Format yang dianggap SUKSES:
        - Sukses / SUKSES
        - Success / SUCCESS
        - Berhasil
        - 1 / 1.0
        - True / TRUE
        - Yes / Y

    Nilai lain tetap dipertahankan sebagai teks uppercase sehingga
    transaksi non-sukses tidak ikut masuk ke engine rekonsiliasi.
    """

    text = (
        series.astype("string")
        .str.strip()
        .str.upper()
    )

    numeric = pd.to_numeric(
        series,
        errors="coerce"
    )

    success_mask = (
        text.isin(FMSS_SUCCESS_TEXT_VALUES)
        | numeric.eq(1)
    )

    normalized = text.astype("object")
    normalized.loc[success_mask.fillna(False)] = "SUKSES"

    return normalized


def normalize_fmss_datetime_source(series):
    """
    Menyiapkan sumber tanggal FMSS agar kompatibel dengan export langsung
    maupun hasil query Excel.

    Beberapa hasil query dapat menyimpan tanggal sebagai Excel serial number,
    contoh 46284.7125. Nilai seperti ini harus dibaca menggunakan origin
    Excel 1899-12-30, bukan sebagai Unix/nanosecond timestamp.

    Nilai string/datetime biasa tidak diubah dan tetap diproses oleh parser
    khusus masing-masing bank yang sudah ada.
    """

    source = pd.Series(
        series,
        index=getattr(series, "index", None)
    ).copy()

    if pd.api.types.is_datetime64_any_dtype(source):
        return source

    numeric = pd.to_numeric(
        source,
        errors="coerce"
    )

    # Range konservatif Excel serial untuk tanggal operasional modern.
    # Sekitar tahun 1954 s/d 2119.
    excel_serial_mask = numeric.between(
        20000,
        80000,
        inclusive="both"
    )

    if not excel_serial_mask.any():
        return source

    result = source.astype("object")

    converted = pd.to_datetime(
        numeric.loc[excel_serial_mask],
        unit="D",
        origin="1899-12-30",
        errors="coerce"
    )

    result.loc[excel_serial_mask] = converted

    return result



def extract_va(text):
    """
    Mengambil VA Fastpay / Rajabiller.

    57888 = BRIVA Fastpay
    57708 = BRIVA Rajabiller
    """

    if pd.isna(text):
        return None

    text = str(text)

    match = re.search(
        r"(57(?:888|708)\d{5,15})",
        text
    )

    if match:
        return match.group(1)

    return None


def classify_va(va):

    if (
        pd.isna(va)
        or va is None
        or str(va).strip() == ""
    ):
        return "INVALID VA"

    va = str(va)

    if va.startswith("57888"):
        return "BRIVA FASTPAY"

    if va.startswith("57708"):
        return "BRIVA RAJABILLER"

    return "UNKNOWN"


def classify_bank_transaction(description):
    """
    Klasifikasi sederhana transaksi bank.
    Tidak digunakan sebagai syarat matching.
    """

    text = str(description).upper()

    if "ATM" in text:
        return "ATM / MANUAL"

    if "TRF BERSAMA" in text:
        return "TRANSFER / MANUAL"

    if "BRIVA" in text:
        return "BRIVA"

    if "BFVA" in text:
        return "BFVA"

    if "VA" in text:
        return "VA"

    return "OTHER"


def safe_date_string(dates):

    if not dates:
        return "-"

    sorted_dates = sorted(dates)

    if len(sorted_dates) == 1:

        return sorted_dates[0].strftime(
            "%d %B %Y"
        )

    return (
        f"{sorted_dates[0].strftime('%d %B %Y')} "
        f"s/d {sorted_dates[-1].strftime('%d %B %Y')}"
    )


def format_rupiah(value):

    try:
        value = float(value)
    except:
        value = 0

    return "Rp {:,.0f}".format(
        value
    ).replace(",", ".")



# ============================================================
# ALL VA - POSTING PERFORMANCE
# ============================================================
# Monitoring performa waktu antar pasangan Bank vs FMSS.
# Fitur ini hanya membaca hasil MATCHED dan TIDAK mengubah core matching,
# Issue FMSS, Issue Bank, fee, cutoff, H0 guard, maupun engine VA lain.
#
# Arah timestamp mengikuti urutan posting masing-masing engine:
#   BRIVA / BNIVA / BCAVA / PERMATAVA : FMSS - Bank
#   MANDIRIVA                         : Bank - FMSS
# Hanya pasangan same-day dengan gap non-negatif yang masuk statistik.
# Cross-day/cutoff dan time anomaly tidak dicampur ke performa harian.

POSTING_PERFORMANCE_SUPPORTED_VA = {
    "BRIVA",
    "BNIVA",
    "BCAVA",
    "MANDIRIVA",
    "PERMATAVA",
    "INDOMARET",
}

# Arah latency dibuat eksplisit per engine supaya perubahan pada satu VA tidak
# tanpa sengaja memengaruhi VA lain. Nilai positif selalu berarti waktu posting
# downstream setelah event upstream yang menjadi basis monitoring.
POSTING_PERFORMANCE_DIRECTION = {
    "BRIVA": "FMSS_MINUS_BANK",
    "BNIVA": "FMSS_MINUS_BANK",
    "BCAVA": "FMSS_MINUS_BANK",
    "MANDIRIVA": "BANK_MINUS_FMSS",
    "PERMATAVA": "FMSS_MINUS_BANK",
    "INDOMARET": "FMSS_MINUS_SOURCE",
}


def format_duration_compact(seconds):
    """Format detik menjadi label ringkas: 12s, 2m 03s, 1h 02m 03s."""

    if seconds is None or pd.isna(seconds):
        return "-"

    try:
        total_seconds = max(0, int(round(float(seconds))))
    except Exception:
        return "-"

    hours, remainder = divmod(total_seconds, 3600)
    minutes, secs = divmod(remainder, 60)

    if hours > 0:
        return f"{hours}h {minutes:02d}m {secs:02d}s"

    if minutes > 0:
        return f"{minutes}m {secs:02d}s"

    return f"{secs}s"


def calculate_posting_performance(df_matched, bank_name):
    """
    Hitung Posting Performance lintas VA dari transaksi MATCHED saja.

    Guard kualitas:
      - hanya VA engine yang didukung,
      - hanya timestamp FMSS + bank yang valid,
      - hanya same-day supaya cutoff/cross-day tidak mengacaukan statistik,
      - gap harus non-negatif sesuai arah timestamp masing-masing engine,
      - BNIVA hanya strong Journal + VA + nominal,
      - BRIVA mengeluarkan duplicate key VA+nominal dari statistik karena
        core BRIVA memakai FIFO untuk duplicate dan pairing waktunya tidak
        cukup kuat untuk dijadikan basis latency.

    Fitur ini bersifat observability/presentation only; hasil matching tidak
    diubah sama sekali.
    """

    empty = {
        "available": False,
        "sample_count": 0,
        "average_seconds": None,
        "median_seconds": None,
        "p95_seconds": None,
        "fastest_seconds": None,
        "slowest_seconds": None,
        "excluded_cross_day": 0,
        "excluded_time_anomaly": 0,
        "excluded_duplicate_pairing": 0,
        "matched_input_count": 0,
        "valid_timestamp_count": 0,
        "same_day_count": 0,
        "direction": POSTING_PERFORMANCE_DIRECTION.get(bank_name),
        "bank_datetime_column": None,
    }

    if bank_name not in POSTING_PERFORMANCE_SUPPORTED_VA:
        return empty

    if df_matched is None or df_matched.empty:
        return empty

    work = df_matched.copy()

    if "STATUS_MATCH" in work.columns:
        work = work[
            work["STATUS_MATCH"].astype(str).str.upper().eq("MATCHED")
        ].copy()

    if work.empty or "_TANGGAL_DT" not in work.columns:
        return empty

    empty["matched_input_count"] = int(len(work))

    bank_datetime_candidates = {
        "BRIVA": ["MATCH_BANK_DATETIME", "BANK_MATCH_DATETIME", "MATCH_BANK_DATE"],
        "BNIVA": ["MATCH_BANK_DATE", "MATCH_BANK_DATETIME", "BANK_MATCH_DATETIME"],
        "BCAVA": ["BANK_MATCH_DATETIME", "MATCH_BANK_DATETIME", "MATCH_BANK_DATE"],
        "MANDIRIVA": ["BANK_MATCH_DATETIME", "MATCH_BANK_DATETIME", "MATCH_BANK_DATE"],
        "PERMATAVA": ["MATCH_BANK_DATETIME", "BANK_MATCH_DATETIME", "MATCH_BANK_DATE"],
        "INDOMARET": ["MATCH_FMSS_DATETIME"],
    }

    bank_dt_col = next(
        (
            col
            for col in bank_datetime_candidates.get(bank_name, [])
            if col in work.columns
        ),
        None,
    )

    if bank_dt_col is None:
        return empty

    empty["bank_datetime_column"] = bank_dt_col

    # BNIVA: latency hanya menggunakan strong exact Journal + VA + nominal.
    if bank_name == "BNIVA":
        if "MATCH_METHOD" in work.columns:
            work = work[
                work["MATCH_METHOD"].astype(str).eq("JOURNAL_VA_NOMINAL")
            ].copy()
        if "MATCH_CONFIDENCE" in work.columns:
            work = work[
                work["MATCH_CONFIDENCE"].astype(str).eq("STRONG")
            ].copy()

    if work.empty:
        return empty

    # BRIVA: duplicate VA+nominal masih valid untuk rekonsiliasi, tetapi FIFO
    # tidak cukup presisi untuk mengukur latency per occurrence. Exclude hanya
    # dari Posting Performance; transaksi tetap MATCHED di engine utama.
    excluded_duplicate_pairing = 0
    if (
        bank_name == "BRIVA"
        and "KODE_VA" in work.columns
        and "EXPECTED_BANK" in work.columns
    ):
        duplicate_mask = work.duplicated(
            subset=["KODE_VA", "EXPECTED_BANK"],
            keep=False,
        )
        excluded_duplicate_pairing = int(duplicate_mask.sum())
        work = work.loc[~duplicate_mask].copy()

    if work.empty:
        result = dict(empty)
        result["excluded_duplicate_pairing"] = excluded_duplicate_pairing
        return result

    fmss_dt = pd.to_datetime(work["_TANGGAL_DT"], errors="coerce")
    bank_dt = pd.to_datetime(work[bank_dt_col], errors="coerce")

    valid_dt = fmss_dt.notna() & bank_dt.notna()
    empty["valid_timestamp_count"] = int(valid_dt.sum())
    work = work.loc[valid_dt].copy()
    fmss_dt = fmss_dt.loc[valid_dt]
    bank_dt = bank_dt.loc[valid_dt]

    if work.empty:
        result = dict(empty)
        result["excluded_duplicate_pairing"] = excluded_duplicate_pairing
        return result

    same_day = (
        fmss_dt.dt.date == bank_dt.dt.date
    )

    excluded_cross_day = int((~same_day).sum())
    empty["same_day_count"] = int(same_day.sum())

    work = work.loc[same_day].copy()
    fmss_dt = fmss_dt.loc[same_day]
    bank_dt = bank_dt.loc[same_day]

    if work.empty:
        result = dict(empty)
        result["excluded_cross_day"] = excluded_cross_day
        result["excluded_duplicate_pairing"] = excluded_duplicate_pairing
        return result

    direction = POSTING_PERFORMANCE_DIRECTION.get(bank_name)

    if direction == "FMSS_MINUS_BANK":
        # BRIVA / BNIVA / BCAVA / PERMATAVA:
        # event bank menjadi evidence uang masuk dan latency yang dipantau adalah
        # waktu sampai transaksi tercatat/posting di FMSS.
        gap_seconds = (fmss_dt - bank_dt).dt.total_seconds()
    elif direction == "BANK_MINUS_FMSS":
        # MANDIRIVA: timestamp FMSS adalah upstream reference dan timestamp bank
        # adalah downstream posting evidence sesuai engine existing.
        gap_seconds = (bank_dt - fmss_dt).dt.total_seconds()
    elif direction == "FMSS_MINUS_SOURCE":
        # INDOMARET: _TANGGAL_DT adalah waktu sukses source INDOMARET,
        # MATCH_FMSS_DATETIME adalah waktu deposit tercatat di FMSS.
        gap_seconds = (bank_dt - fmss_dt).dt.total_seconds()
    else:
        return empty

    valid_gap = gap_seconds.notna() & gap_seconds.ge(0)
    excluded_time_anomaly = int((~valid_gap).sum())
    gap_seconds = gap_seconds.loc[valid_gap].astype(float)

    if gap_seconds.empty:
        result = dict(empty)
        result["excluded_cross_day"] = excluded_cross_day
        result["excluded_time_anomaly"] = excluded_time_anomaly
        result["excluded_duplicate_pairing"] = excluded_duplicate_pairing
        return result

    return {
        "available": True,
        "sample_count": int(len(gap_seconds)),
        "average_seconds": float(gap_seconds.mean()),
        "median_seconds": float(gap_seconds.median()),
        "p95_seconds": float(gap_seconds.quantile(0.95)),
        "fastest_seconds": float(gap_seconds.min()),
        "slowest_seconds": float(gap_seconds.max()),
        "excluded_cross_day": excluded_cross_day,
        "excluded_time_anomaly": excluded_time_anomaly,
        "excluded_duplicate_pairing": excluded_duplicate_pairing,
        "matched_input_count": int(empty.get("matched_input_count", 0)),
        "valid_timestamp_count": int(empty.get("valid_timestamp_count", 0)),
        "same_day_count": int(empty.get("same_day_count", 0)),
        "direction": direction,
        "bank_datetime_column": bank_dt_col,
    }


# ============================================================
# DYNAMIC POSTING REGIME ANALYZER - ALL VA
# ============================================================
# Layer observability setelah matching selesai.
# Tidak mengubah MATCHED / Issue FMSS / Issue Bank / fee / cutoff / H0 guard.
# Tidak ada hardcode jam cutoff bank. Settlement/cutoff diinfer dari pola latency
# dan konsentrasi waktu release pada data matched yang tersedia.

POSTING_REGIME_MIN_TOTAL_SAMPLES = 20
POSTING_REGIME_MIN_SETTLEMENT_SAMPLES = 5
POSTING_REGIME_MIN_OUTLIER_SHARE_FOR_CLUSTER = 0.60
POSTING_REGIME_MIN_RELEASE_COMPRESSION = 0.35
POSTING_REGIME_HIGH_CONFIDENCE_SCORE = 0.80
POSTING_REGIME_MEDIUM_CONFIDENCE_SCORE = 0.60


def _posting_stats(values):
    values = pd.Series(values, dtype="float64").dropna()
    if values.empty:
        return {
            "count": 0,
            "average_seconds": None,
            "median_seconds": None,
            "p95_seconds": None,
            "fastest_seconds": None,
            "slowest_seconds": None,
        }
    return {
        "count": int(len(values)),
        "average_seconds": float(values.mean()),
        "median_seconds": float(values.median()),
        "p95_seconds": float(values.quantile(0.95)),
        "fastest_seconds": float(values.min()),
        "slowest_seconds": float(values.max()),
    }


def _prepare_posting_latency_frame(df_matched, bank_name):
    """Bangun frame canonical untuk analisis performa tanpa mengubah df_matched."""
    empty = pd.DataFrame()

    if bank_name not in POSTING_PERFORMANCE_SUPPORTED_VA:
        return empty
    if df_matched is None or df_matched.empty:
        return empty

    work = df_matched.copy()
    if "STATUS_MATCH" in work.columns:
        work = work[
            work["STATUS_MATCH"].astype(str).str.upper().eq("MATCHED")
        ].copy()
    if work.empty or "_TANGGAL_DT" not in work.columns:
        return empty

    bank_datetime_candidates = {
        "BRIVA": ["MATCH_BANK_DATETIME", "BANK_MATCH_DATETIME", "MATCH_BANK_DATE"],
        "BNIVA": ["MATCH_BANK_DATE", "MATCH_BANK_DATETIME", "BANK_MATCH_DATETIME"],
        "BCAVA": ["BANK_MATCH_DATETIME", "MATCH_BANK_DATETIME", "MATCH_BANK_DATE"],
        "MANDIRIVA": ["BANK_MATCH_DATETIME", "MATCH_BANK_DATETIME", "MATCH_BANK_DATE"],
        "PERMATAVA": ["MATCH_BANK_DATETIME", "BANK_MATCH_DATETIME", "MATCH_BANK_DATE"],
        "INDOMARET": ["MATCH_FMSS_DATETIME"],
    }
    bank_dt_col = next(
        (c for c in bank_datetime_candidates.get(bank_name, []) if c in work.columns),
        None,
    )
    if bank_dt_col is None:
        return empty

    # Kualitas pairing mengikuti Posting Performance existing.
    if bank_name == "BNIVA":
        if "MATCH_METHOD" in work.columns:
            work = work[work["MATCH_METHOD"].astype(str).eq("JOURNAL_VA_NOMINAL")].copy()
        if "MATCH_CONFIDENCE" in work.columns:
            work = work[work["MATCH_CONFIDENCE"].astype(str).eq("STRONG")].copy()

    if (
        bank_name == "BRIVA"
        and "KODE_VA" in work.columns
        and "EXPECTED_BANK" in work.columns
    ):
        duplicate_mask = work.duplicated(
            subset=["KODE_VA", "EXPECTED_BANK"], keep=False
        )
        work = work.loc[~duplicate_mask].copy()

    if work.empty:
        return empty

    fmss_dt = pd.to_datetime(work["_TANGGAL_DT"], errors="coerce")
    bank_dt = pd.to_datetime(work[bank_dt_col], errors="coerce")
    valid = fmss_dt.notna() & bank_dt.notna()
    work = work.loc[valid].copy()
    fmss_dt = fmss_dt.loc[valid]
    bank_dt = bank_dt.loc[valid]
    if work.empty:
        return empty

    same_day = fmss_dt.dt.date.eq(bank_dt.dt.date)
    work = work.loc[same_day].copy()
    fmss_dt = fmss_dt.loc[same_day]
    bank_dt = bank_dt.loc[same_day]
    if work.empty:
        return empty

    direction = POSTING_PERFORMANCE_DIRECTION.get(bank_name)
    if direction == "FMSS_MINUS_BANK":
        latency = (fmss_dt - bank_dt).dt.total_seconds()
        source_dt = bank_dt
        release_dt = fmss_dt
        source_label = "BANK"
        release_label = "FMSS"
    elif direction == "BANK_MINUS_FMSS":
        latency = (bank_dt - fmss_dt).dt.total_seconds()
        source_dt = fmss_dt
        release_dt = bank_dt
        source_label = "FMSS"
        release_label = "BANK"
    elif direction == "FMSS_MINUS_SOURCE":
        latency = (bank_dt - fmss_dt).dt.total_seconds()
        source_dt = fmss_dt
        release_dt = bank_dt
        source_label = "INDOMARET"
        release_label = "FMSS"
    else:
        return empty

    valid_latency = latency.notna() & latency.ge(0)
    work = work.loc[valid_latency].copy()
    latency = latency.loc[valid_latency].astype(float)
    source_dt = source_dt.loc[valid_latency]
    release_dt = release_dt.loc[valid_latency]
    if work.empty:
        return empty

    work["POSTING_LATENCY_SECONDS"] = latency.values
    work["POSTING_SOURCE_DATETIME"] = source_dt.values
    work["POSTING_RELEASE_DATETIME"] = release_dt.values
    work["POSTING_SOURCE_SIDE"] = source_label
    work["POSTING_RELEASE_SIDE"] = release_label
    work["PERFORMANCE_CLASS"] = "NORMAL"
    work["SETTLEMENT_CLUSTER_ID"] = pd.NA
    work["SETTLEMENT_CONFIDENCE_SCORE"] = 0.0
    work["SETTLEMENT_CONFIDENCE"] = "NONE"
    return work.reset_index(drop=True)


def _dynamic_slow_threshold(latency_values):
    """
    Batas slow sepenuhnya berasal dari distribusi hari itu.
    Tidak memakai jam cutoff maupun threshold delay bank yang di-hardcode.
    """
    s = pd.Series(latency_values, dtype="float64").dropna()
    if len(s) < 5:
        return None, {}

    median = float(s.median())
    q25 = float(s.quantile(0.25))
    q75 = float(s.quantile(0.75))
    q95 = float(s.quantile(0.95))
    iqr = max(0.0, q75 - q25)
    mad = float((s - median).abs().median())
    robust_sigma = 1.4826 * mad

    # Dua pagar robust: dispersion-based dan ratio-based.
    # Ratio guard mencegah distribusi sangat rapat menganggap noise kecil sebagai slow.
    dispersion_guard = q95 + max(3.0 * iqr, 3.0 * robust_sigma)
    ratio_guard = median * 2.0
    threshold = max(dispersion_guard, ratio_guard)

    return float(threshold), {
        "median": median,
        "q25": q25,
        "q75": q75,
        "q95": q95,
        "iqr": iqr,
        "mad": mad,
        "robust_sigma": robust_sigma,
    }


def _cluster_slow_candidates(slow_df):
    """Kelompokkan kandidat slow berdasarkan proximity waktu source secara dinamis."""
    if slow_df is None or slow_df.empty:
        return []

    ordered = slow_df.sort_values("POSTING_SOURCE_DATETIME").copy()
    if len(ordered) == 1:
        return [list(ordered.index)]

    gaps = (
        ordered["POSTING_SOURCE_DATETIME"]
        .diff()
        .dt.total_seconds()
        .dropna()
        .clip(lower=0)
    )

    if gaps.empty:
        return [list(ordered.index)]

    # Gap pemisah dipelajari dari kandidat slow sendiri. q90 menjaga cluster
    # settlement yang source-time-nya tersebar, median*3 menghindari split berlebih.
    median_gap = float(gaps.median())
    q90_gap = float(gaps.quantile(0.90))
    split_gap = max(q90_gap, median_gap * 3.0)

    clusters = []
    current = []
    prev_time = None

    for idx, row in ordered.iterrows():
        current_time = row["POSTING_SOURCE_DATETIME"]
        if prev_time is None:
            current = [idx]
        else:
            gap = (current_time - prev_time).total_seconds()
            if gap > split_gap and current:
                clusters.append(current)
                current = [idx]
            else:
                current.append(idx)
        prev_time = current_time

    if current:
        clusters.append(current)
    return clusters


def analyze_dynamic_posting_regimes(df_matched, bank_name, recon_mode=""):
    """
    Klasifikasi performa matched menjadi NORMAL / INFERRED_SETTLEMENT / OUTLIER.

    Settlement hanya dipromosikan bila terdapat kombinasi:
      1) latency jauh dari baseline robust,
      2) slow transaction membentuk cluster source-time,
      3) release-time lebih terkonsentrasi daripada source-time,
      4) jumlah bukti cukup,
      5) cluster menjelaskan porsi signifikan dari slow candidates.

    Tidak ada hardcode jam cutoff bank.
    """
    frame = _prepare_posting_latency_frame(df_matched, bank_name)
    empty = {
        "available": False,
        "frame": frame,
        "normal": _posting_stats([]),
        "settlement": _posting_stats([]),
        "outlier": _posting_stats([]),
        "slow_threshold_seconds": None,
        "settlement_detected": False,
        "settlement_count": 0,
        "outlier_count": 0,
        "normal_count": 0,
        "confidence_score": 0.0,
        "confidence": "NONE",
        "source_window_start": pd.NaT,
        "source_window_end": pd.NaT,
        "release_window_start": pd.NaT,
        "release_window_end": pd.NaT,
        "source_side": None,
        "release_side": None,
        "provisional": str(recon_mode).upper() == "H0",
        "reason": "",
    }

    if frame.empty:
        empty["reason"] = "Tidak ada matched same-day dengan timestamp valid."
        return empty

    latency = frame["POSTING_LATENCY_SECONDS"].astype(float)
    threshold, baseline_meta = _dynamic_slow_threshold(latency)
    if threshold is None:
        empty.update({
            "available": True,
            "frame": frame,
            "normal": _posting_stats(latency),
            "normal_count": int(len(frame)),
            "reason": "Sampel terlalu sedikit untuk mendeteksi settlement secara dinamis.",
        })
        return empty

    slow_mask = latency.gt(threshold)
    slow_df = frame.loc[slow_mask].copy()
    frame.loc[slow_mask, "PERFORMANCE_CLASS"] = "OUTLIER"

    # Jika sampel total/slow belum cukup, jangan paksakan settlement.
    if (
        len(frame) < POSTING_REGIME_MIN_TOTAL_SAMPLES
        or len(slow_df) < POSTING_REGIME_MIN_SETTLEMENT_SAMPLES
    ):
        empty.update({
            "available": True,
            "frame": frame,
            "normal": _posting_stats(frame.loc[~slow_mask, "POSTING_LATENCY_SECONDS"]),
            "outlier": _posting_stats(slow_df["POSTING_LATENCY_SECONDS"]),
            "slow_threshold_seconds": threshold,
            "normal_count": int((~slow_mask).sum()),
            "outlier_count": int(slow_mask.sum()),
            "source_side": frame["POSTING_SOURCE_SIDE"].iloc[0],
            "release_side": frame["POSTING_RELEASE_SIDE"].iloc[0],
            "reason": "Slow candidate ada, tetapi bukti cluster belum cukup untuk disebut settlement.",
        })
        return empty

    source_clusters = _cluster_slow_candidates(slow_df)

    # Evaluasi seluruh slow candidates sebagai satu candidate lebih dulu.
    # Ini penting untuk pola settlement batch: source-time dapat tersebar cukup lama
    # tetapi release-time justru berkumpul sangat rapat. Jika seluruh slow set tidak
    # menunjukkan release compression, barulah sub-cluster source-time yang diuji.
    clusters = [list(slow_df.index)]
    seen_cluster_keys = {tuple(sorted(slow_df.index))}
    for cluster_indexes in source_clusters:
        key = tuple(sorted(cluster_indexes))
        if key not in seen_cluster_keys:
            clusters.append(cluster_indexes)
            seen_cluster_keys.add(key)

    candidates = []
    slow_count = len(slow_df)

    for cluster_no, indexes in enumerate(clusters, start=1):
        cluster = frame.loc[indexes].copy()
        n = len(cluster)
        if n < POSTING_REGIME_MIN_SETTLEMENT_SAMPLES:
            continue

        source_start = cluster["POSTING_SOURCE_DATETIME"].min()
        source_end = cluster["POSTING_SOURCE_DATETIME"].max()
        release_start = cluster["POSTING_RELEASE_DATETIME"].min()
        release_end = cluster["POSTING_RELEASE_DATETIME"].max()

        source_span = max(0.0, (source_end - source_start).total_seconds())
        release_span = max(0.0, (release_end - release_start).total_seconds())
        compression = (
            1.0 - min(1.0, release_span / source_span)
            if source_span > 0
            else 0.0
        )
        cluster_share = n / slow_count if slow_count else 0.0

        cluster_latency = cluster["POSTING_LATENCY_SECONDS"].astype(float)
        cluster_median = float(cluster_latency.median())
        normal_median = float(baseline_meta.get("median") or 0.0)
        separation_ratio = (
            cluster_median / normal_median
            if normal_median > 0
            else 0.0
        )

        # Evidence score 0..1. Tidak bergantung pada jam tertentu.
        size_score = min(1.0, n / max(POSTING_REGIME_MIN_SETTLEMENT_SAMPLES, 10))
        share_score = min(1.0, cluster_share / POSTING_REGIME_MIN_OUTLIER_SHARE_FOR_CLUSTER)
        compression_score = min(1.0, compression / POSTING_REGIME_MIN_RELEASE_COMPRESSION)
        separation_score = min(1.0, max(0.0, (separation_ratio - 2.0) / 4.0))

        score = (
            0.20 * size_score
            + 0.25 * share_score
            + 0.30 * compression_score
            + 0.25 * separation_score
        )

        # Promotion gate: evidence harus multi-dimensi, bukan cuma latency tinggi.
        qualifies = (
            cluster_share >= POSTING_REGIME_MIN_OUTLIER_SHARE_FOR_CLUSTER
            and compression >= POSTING_REGIME_MIN_RELEASE_COMPRESSION
            and separation_ratio >= 2.0
            and score >= POSTING_REGIME_MEDIUM_CONFIDENCE_SCORE
        )

        if qualifies:
            candidates.append({
                "cluster_no": cluster_no,
                "indexes": indexes,
                "count": n,
                "score": float(score),
                "cluster_share": float(cluster_share),
                "compression": float(compression),
                "separation_ratio": float(separation_ratio),
                "source_start": source_start,
                "source_end": source_end,
                "release_start": release_start,
                "release_end": release_end,
            })

    if candidates:
        # Pilih cluster dengan score tertinggi; cluster lain tetap OUTLIER agar
        # label settlement tidak terlalu agresif pada satu hari.
        best = max(candidates, key=lambda x: (x["score"], x["count"]))
        idxs = best["indexes"]
        score = best["score"]
        confidence = "HIGH" if score >= POSTING_REGIME_HIGH_CONFIDENCE_SCORE else "MEDIUM"

        frame.loc[idxs, "PERFORMANCE_CLASS"] = "INFERRED_SETTLEMENT"
        frame.loc[idxs, "SETTLEMENT_CLUSTER_ID"] = int(best["cluster_no"])
        frame.loc[idxs, "SETTLEMENT_CONFIDENCE_SCORE"] = float(score)
        frame.loc[idxs, "SETTLEMENT_CONFIDENCE"] = confidence

        settlement_mask = frame["PERFORMANCE_CLASS"].eq("INFERRED_SETTLEMENT")
        outlier_mask = frame["PERFORMANCE_CLASS"].eq("OUTLIER")
        normal_mask = frame["PERFORMANCE_CLASS"].eq("NORMAL")

        return {
            "available": True,
            "frame": frame,
            "normal": _posting_stats(frame.loc[normal_mask, "POSTING_LATENCY_SECONDS"]),
            "settlement": _posting_stats(frame.loc[settlement_mask, "POSTING_LATENCY_SECONDS"]),
            "outlier": _posting_stats(frame.loc[outlier_mask, "POSTING_LATENCY_SECONDS"]),
            "slow_threshold_seconds": threshold,
            "settlement_detected": True,
            "settlement_count": int(settlement_mask.sum()),
            "outlier_count": int(outlier_mask.sum()),
            "normal_count": int(normal_mask.sum()),
            "confidence_score": float(score),
            "confidence": confidence,
            "source_window_start": best["source_start"],
            "source_window_end": best["source_end"],
            "release_window_start": best["release_start"],
            "release_window_end": best["release_end"],
            "source_side": frame["POSTING_SOURCE_SIDE"].iloc[0],
            "release_side": frame["POSTING_RELEASE_SIDE"].iloc[0],
            "provisional": str(recon_mode).upper() == "H0",
            "cluster_share": best["cluster_share"],
            "release_compression": best["compression"],
            "separation_ratio": best["separation_ratio"],
            "reason": "Settlement diinfer dari latency abnormal + cluster waktu + release concentration.",
        }

    normal_mask = frame["PERFORMANCE_CLASS"].eq("NORMAL")
    outlier_mask = frame["PERFORMANCE_CLASS"].eq("OUTLIER")
    empty.update({
        "available": True,
        "frame": frame,
        "normal": _posting_stats(frame.loc[normal_mask, "POSTING_LATENCY_SECONDS"]),
        "outlier": _posting_stats(frame.loc[outlier_mask, "POSTING_LATENCY_SECONDS"]),
        "slow_threshold_seconds": threshold,
        "normal_count": int(normal_mask.sum()),
        "outlier_count": int(outlier_mask.sum()),
        "source_side": frame["POSTING_SOURCE_SIDE"].iloc[0],
        "release_side": frame["POSTING_RELEASE_SIDE"].iloc[0],
        "reason": "Slow candidate tidak membentuk evidence settlement yang cukup kuat.",
    })
    return empty


def _format_time_window(start_value, end_value):
    if pd.isna(start_value) or pd.isna(end_value):
        return "-"
    start_ts = pd.Timestamp(start_value)
    end_ts = pd.Timestamp(end_value)
    if start_ts.date() == end_ts.date():
        return f"{start_ts.strftime('%H:%M:%S')}–{end_ts.strftime('%H:%M:%S')}"
    return f"{start_ts.strftime('%d/%m %H:%M:%S')}–{end_ts.strftime('%d/%m %H:%M:%S')}"

def classify_issue_bank(description):

    category = classify_bank_transaction(
        description
    )

    if category in [
        "ATM / MANUAL",
        "TRANSFER / MANUAL"
    ]:
        return "BANK_ONLY - MANUAL/ATM"

    if category == "BRIVA":
        return "BANK_ONLY - BRIVA"

    if category == "BFVA":
        return "BANK_ONLY - BFVA"

    return "BANK_ONLY - OTHER"


# ============================================================
# FAST VA EXTRACTION
# ============================================================

VA_REGEX = r"(57(?:888|708)\d{5,15})"


def extract_va_series(series):
    """
    Versi vectorized dari extract_va().
    Hasil dibuat konsisten dengan logic sebelumnya.
    """

    result = (
        series.astype("string")
        .str.extract(
            VA_REGEX,
            expand=False
        )
    )

    return result.where(
        result.notna(),
        None
    )


def classify_va_series(series):

    result = pd.Series(
        "INVALID VA",
        index=series.index,
        dtype="object"
    )

    mask_57888 = (
        series.astype("string")
        .str.startswith("57888", na=False)
    )

    mask_57708 = (
        series.astype("string")
        .str.startswith("57708", na=False)
    )

    result.loc[mask_57888] = "BRIVA FASTPAY"
    result.loc[mask_57708] = "BRIVA RAJABILLER"

    return result


# ============================================================
# BRIVA ENGINE - COMPREHENSIVE DATE / CUTOFF HANDLING
# ============================================================
# Catatan:
# - fast_match() BRIVA legacy di bawah TIDAK diubah.
# - Jalur BRIVA baru ini hanya memperbaiki temuan rekonsiliasi:
#   1) timestamp FMSS campuran (dengan / tanpa microsecond),
#   2) mutasi D+1 boleh menjadi search pool untuk cutoff,
#   3) unmatched D+1 tidak dihitung sebagai Issue Bank D,
#   4) matching tetap VA + EXPECTED_BANK, 1-to-1.
#   5) credit leg reversal/net-zero BRI dikeluarkan sebelum matching.
# - BNIVA, MANDIRIVA, dan engine tampilan dashboard tidak berubah.


def parse_briva_datetime(series):
    """
    Parser khusus BRIVA yang tahan timestamp campuran.

    Contoh yang harus sama-sama valid:
        2026-08-19 23:58:49.339228
        2026-08-19 23:00:04

    pd.to_datetime(series) pada beberapa versi pandas dapat mengunci
    satu format dari baris awal sehingga baris tanpa microsecond menjadi NaT.
    Karena itu parsing gagal akan dicoba ulang per nilai.
    """

    # Pandas modern: format='mixed' adalah pilihan paling tepat.
    try:
        parsed = pd.to_datetime(
            series,
            errors="coerce",
            format="mixed"
        )
    except (TypeError, ValueError):
        parsed = pd.to_datetime(
            series,
            errors="coerce"
        )

    # Fallback untuk versi pandas yang belum mendukung format='mixed'
    # atau apabila masih ada nilai valid yang gagal diparse secara vectorized.
    source = pd.Series(
        series,
        index=getattr(series, "index", None)
    )

    missing_mask = (
        parsed.isna()
        & source.notna()
        & source.astype(str).str.strip().ne("")
    )

    if missing_mask.any():
        reparsed = source.loc[missing_mask].apply(
            lambda value: pd.to_datetime(
                value,
                errors="coerce"
            )
        )

        parsed.loc[missing_mask] = reparsed

    return parsed


def build_briva_search_dates(recon_dates):
    """
    Search pool BRIVA untuk FMSS tanggal D:
        D   = transaksi normal / retry yang sukses pada hari D
        D+1 = antisipasi cutoff bank

    D+1 hanya search pool. Sisa mutasi D+1 tidak boleh menjadi Issue Bank D.
    """

    result = set()

    for value in recon_dates:
        base_date = pd.Timestamp(value).date()
        result.add(base_date)
        result.add(
            base_date + timedelta(days=1)
        )

    return sorted(result)


BRIVA_REVERSAL_WINDOW_SECONDS = 120


def _briva_amount_key(value):
    """
    Key nominal BRIVA untuk kebutuhan deteksi reversal.
    Pembulatan ke rupiah penuh konsisten dengan data mutasi BRI.
    """

    try:
        return int(round(float(value)))
    except (TypeError, ValueError):
        return 0


def detect_briva_reversal_credit_mask(df):
    """
    Mendeteksi credit leg BRIVA yang sudah direversal / dibalik bank.

    Prinsip konservatif:
    1) VA harus sama.
    2) Description harus sama persis.
    3) Jika SEQ tersedia, SEQ harus sama.
    4) Total credit dan debit dalam satu event harus sama (net zero).
    5) Seluruh event terjadi dalam <= 120 detik.

    Pada file BRI 20 Agustus yang diuji, pola reversal contohnya:
        Credit nominal utama
        Debit fee / adjustment
        Credit fee / adjustment
        Debit nominal utama

    Total credit == total debit, sehingga uang bersih yang bertahan di
    rekening adalah nol. Semua baris CREDIT dari event tersebut tidak boleh
    dipakai untuk matching FMSS maupun dihitung sebagai Issue Bank.

    Jika kolom debit tidak tersedia, fungsi tidak mengubah perilaku lama.
    """

    result = pd.Series(
        False,
        index=df.index,
        dtype=bool
    )

    required_cols = {
        "_TANGGAL_DT",
        "_CREDIT_NUM",
        "_DEBIT_NUM",
        "KODE_VA",
        "_DESC_VALUE"
    }

    if not required_cols.issubset(df.columns):
        return result

    work = df[
        df["KODE_VA"].notna()
        & (
            (df["_CREDIT_NUM"] > 0)
            | (df["_DEBIT_NUM"] > 0)
        )
        & df["_TANGGAL_DT"].notna()
    ].copy()

    if work.empty:
        return result

    # Normalisasi key agar grouping tidak terganggu tipe data campuran.
    work["_REVERSAL_VA_KEY"] = (
        work["KODE_VA"]
        .astype(str)
        .str.strip()
    )

    work["_REVERSAL_DESC_KEY"] = (
        work["_DESC_VALUE"]
        .astype(str)
        .str.strip()
    )

    work["_REVERSAL_DATE_KEY"] = (
        work["_TANGGAL_DT"]
        .dt.date
    )

    # SEQ bersifat optional. Jika file BRI menyediakan SEQ, kita pakai
    # sebagai penguat event ID agar deteksi reversal makin konservatif.
    has_seq = (
        "_BRIVA_SEQ_KEY" in work.columns
        and work["_BRIVA_SEQ_KEY"].notna().any()
    )

    if has_seq:
        group_cols = [
            "_REVERSAL_VA_KEY",
            "_REVERSAL_DESC_KEY",
            "_BRIVA_SEQ_KEY",
            "_REVERSAL_DATE_KEY"
        ]

        for _, group in work.groupby(
            group_cols,
            dropna=False,
            sort=False
        ):
            total_credit = float(
                group["_CREDIT_NUM"].sum()
            )

            total_debit = float(
                group["_DEBIT_NUM"].sum()
            )

            if total_credit <= 0 or total_debit <= 0:
                continue

            # Net zero sampai toleransi < Rp1.
            if abs(total_credit - total_debit) >= 0.5:
                continue

            time_span = (
                group["_TANGGAL_DT"].max()
                - group["_TANGGAL_DT"].min()
            ).total_seconds()

            if time_span > BRIVA_REVERSAL_WINDOW_SECONDS:
                continue

            credit_indexes = group.index[
                group["_CREDIT_NUM"] > 0
            ]

            result.loc[credit_indexes] = True

        return result

    # --------------------------------------------------------
    # FALLBACK JIKA SEQ TIDAK TERSEDIA
    # --------------------------------------------------------
    # Pair credit-debit one-to-one berdasarkan VA + description + nominal,
    # dalam window waktu yang sama. Ini sengaja lebih ketat daripada hanya
    # VA + nominal agar transaksi reguler tidak salah dianggap reversal.

    debit_pool = defaultdict(list)

    for idx, row in work[
        work["_DEBIT_NUM"] > 0
    ].iterrows():
        key = (
            row["_REVERSAL_VA_KEY"],
            row["_REVERSAL_DESC_KEY"],
            row["_REVERSAL_DATE_KEY"],
            _briva_amount_key(
                row["_DEBIT_NUM"]
            )
        )

        debit_pool[key].append(
            (idx, row["_TANGGAL_DT"])
        )

    used_debits = set()

    for credit_idx, row in work[
        work["_CREDIT_NUM"] > 0
    ].sort_values(
        "_TANGGAL_DT",
        kind="stable"
    ).iterrows():
        key = (
            row["_REVERSAL_VA_KEY"],
            row["_REVERSAL_DESC_KEY"],
            row["_REVERSAL_DATE_KEY"],
            _briva_amount_key(
                row["_CREDIT_NUM"]
            )
        )

        candidates = [
            item
            for item in debit_pool.get(key, [])
            if item[0] not in used_debits
        ]

        if not candidates:
            continue

        nearest_idx, nearest_dt = min(
            candidates,
            key=lambda item: abs(
                (
                    item[1]
                    - row["_TANGGAL_DT"]
                ).total_seconds()
            )
        )

        delta_seconds = abs(
            (
                nearest_dt
                - row["_TANGGAL_DT"]
            ).total_seconds()
        )

        if delta_seconds <= BRIVA_REVERSAL_WINDOW_SECONDS:
            result.loc[credit_idx] = True
            used_debits.add(
                nearest_idx
            )

    return result


def prepare_briva_bank_dataframe(
    uploaded_file,
    recon_dates,
    source_bank
):
    """
    Load dan normalisasi file bank khusus BRIVA.

    Logic field/VA/nominal tetap mengikuti prepare_bank_dataframe() legacy.
    Enhancement terbatas:
        - parser tanggal BRIVA lebih robust,
        - bank D+1 ikut dibaca sebagai search pool cutoff,
        - credit leg reversal / net-zero dikeluarkan sebelum matching.

    Reversal hanya dideteksi jika file menyediakan kolom MUTASI_DEBET/DEBET.
    Jika kolom debit tidak tersedia, perilaku tetap sama seperti versi lama.
    """

    df = read_uploaded_file(
        uploaded_file
    )

    col_credit = find_column(
        df,
        [
            "MUTASI_KREDIT",
            "mutasi_kredit",
            "KREDIT",
            "kredit"
        ]
    )

    # Debit bersifat optional agar kompatibel dengan file BRIVA ringkas
    # yang sebelumnya hanya diwajibkan TGL_TRAN, DESK_TRAN, MUTASI_KREDIT.
    col_debit = find_column(
        df,
        [
            "MUTASI_DEBET",
            "mutasi_debet",
            "DEBET",
            "debet",
            "DEBIT",
            "debit"
        ],
        required=False
    )

    col_desc = find_column(
        df,
        [
            "DESK_TRAN",
            "desk_tran",
            "KETERANGAN",
            "keterangan",
            "DESCRIPTION",
            "description"
        ]
    )

    col_date = find_column(
        df,
        [
            "TGL_TRAN",
            "tgl_tran",
            "TANGGAL_TRAN",
            "tanggal_tran",
            "TANGGAL",
            "tanggal"
        ]
    )

    col_seq = find_column(
        df,
        [
            "SEQ",
            "seq",
            "SEQUENCE",
            "sequence"
        ],
        required=False
    )

    df = df.copy()

    # --------------------------------------------------------
    # DATE - parser khusus BRIVA
    # --------------------------------------------------------

    df["_TANGGAL_DT"] = parse_briva_datetime(
        df[col_date]
    )

    # --------------------------------------------------------
    # CREDIT / DEBIT
    # --------------------------------------------------------

    df["_CREDIT_NUM"] = clean_numeric(
        df[col_credit]
    )

    if col_debit is not None:
        df["_DEBIT_NUM"] = clean_numeric(
            df[col_debit]
        )
    else:
        df["_DEBIT_NUM"] = 0.0

    # --------------------------------------------------------
    # FILTER TANGGAL D + D+1
    # --------------------------------------------------------

    search_dates = build_briva_search_dates(
        recon_dates
    )

    search_datetime = pd.to_datetime(
        search_dates
    )

    df["_TANGGAL_ONLY"] = (
        df["_TANGGAL_DT"]
        .dt.normalize()
    )

    df = df[
        df["_TANGGAL_ONLY"].isin(
            search_datetime
        )
    ].copy()

    # --------------------------------------------------------
    # BANK TYPE - logic legacy
    # --------------------------------------------------------

    df["_BANK_TYPE"] = (
        df[col_desc]
        .apply(classify_bank_transaction)
    )

    # --------------------------------------------------------
    # VA - logic legacy
    # --------------------------------------------------------

    df["KODE_VA"] = extract_va_series(
        df[col_desc]
    )

    df["JENIS_VA"] = classify_va_series(
        df["KODE_VA"]
    )

    # --------------------------------------------------------
    # SOURCE / AUDIT FIELDS
    # --------------------------------------------------------

    df["SOURCE_BANK"] = source_bank

    df["_DESC_VALUE"] = (
        df[col_desc]
        .astype(str)
    )

    if col_seq is not None:
        df["_BRIVA_SEQ_KEY"] = (
            df[col_seq]
            .astype("string")
            .str.strip()
        )
    else:
        df["_BRIVA_SEQ_KEY"] = pd.NA

    # --------------------------------------------------------
    # REVERSAL / NET-ZERO DETECTION
    # --------------------------------------------------------
    # Dilakukan sebelum filter CREDIT > 0 agar sisi debit dari event reversal
    # masih tersedia untuk membuktikan bahwa credit tersebut sudah dibalik.

    df["_IS_REVERSAL_CREDIT"] = (
        detect_briva_reversal_credit_mask(
            df
        )
    )

    df["_REVERSAL_STATUS"] = ""
    df.loc[
        df["_IS_REVERSAL_CREDIT"],
        "_REVERSAL_STATUS"
    ] = "REVERSAL_NET_ZERO_EXCLUDED"

    # --------------------------------------------------------
    # HANYA UANG MASUK YANG MASIH VALID
    # --------------------------------------------------------

    df = df[
        (df["_CREDIT_NUM"] > 0)
        & (~df["_IS_REVERSAL_CREDIT"])
    ].copy()

    return df


def fast_match_briva(
    df_int_valid,
    df_bank_valid,
    recon_dates
):
    """
    Matching BRIVA komprehensif dengan rule bisnis lama:
        KODE_VA exact
        EXPECTED_BANK exact
        1-to-1

    Enhancement terbatas:
        - Bank tanggal D diprioritaskan sebelum D+1.
        - D+1 dapat menyelesaikan FMSS cutoff.
        - Sisa Bank D+1 tidak dihitung sebagai Issue Bank tanggal D.

    Tidak ada perubahan pada rumus fee maupun klasifikasi BRIVA.
    """

    target_dates = {
        pd.Timestamp(value).date()
        for value in recon_dates
    }

    # Copy agar dataframe asli tidak berubah.
    bank_work = df_bank_valid.copy()

    if not bank_work.empty:
        bank_work["_BRIVA_ORIGINAL_ORDER"] = range(
            len(bank_work)
        )

        bank_date = (
            bank_work["_TANGGAL_DT"]
            .dt.date
        )

        # Tanggal target D selalu dicoba lebih dulu daripada D+1.
        bank_work["_BRIVA_DATE_PRIORITY"] = (
            ~bank_date.isin(target_dates)
        ).astype(int)

        bank_work = bank_work.sort_values(
            by=[
                "_BRIVA_DATE_PRIORITY",
                "_TANGGAL_DT",
                "_BRIVA_ORIGINAL_ORDER"
            ],
            kind="stable",
            na_position="last"
        ).reset_index(drop=True)

    bank_records = (
        bank_work
        .to_dict("records")
    )

    bank_index = defaultdict(
        deque
    )

    for idx, bank_row in enumerate(
        bank_records
    ):
        key = (
            str(bank_row["KODE_VA"]),
            float(bank_row["_CREDIT_NUM"])
        )

        bank_index[key].append(
            idx
        )

    matched_bank_indexes = set()
    matched = []
    unmatched_internal = []

    int_records = (
        df_int_valid
        .to_dict("records")
    )

    for int_row in int_records:
        key = (
            str(int_row["KODE_VA"]),
            float(int_row["EXPECTED_BANK"])
        )

        queue = bank_index.get(
            key
        )

        if queue:
            bank_idx = queue.popleft()
            bank_row = bank_records[bank_idx]

            matched_bank_indexes.add(
                bank_idx
            )

            record = int_row.copy()

            record["MATCH_MUTASI_KREDIT"] = (
                bank_row["_CREDIT_NUM"]
            )

            record["MATCH_DESK_TRAN"] = (
                bank_row.get(
                    "_DESC_VALUE",
                    ""
                )
            )

            record["SOURCE_BANK"] = (
                bank_row.get(
                    "SOURCE_BANK",
                    ""
                )
            )

            record["BANK_TYPE"] = (
                bank_row.get(
                    "_BANK_TYPE",
                    ""
                )
            )

            record["STATUS_MATCH"] = (
                "MATCHED"
            )

            # Metadata audit tambahan; tidak mengubah dashboard.
            bank_dt = bank_row.get(
                "_TANGGAL_DT"
            )

            fmss_dt = int_row.get(
                "_TANGGAL_DT"
            )

            record["MATCH_BANK_DATETIME"] = bank_dt

            if (
                pd.notna(bank_dt)
                and pd.notna(fmss_dt)
            ):
                bank_date_value = pd.Timestamp(
                    bank_dt
                ).date()
                fmss_date_value = pd.Timestamp(
                    fmss_dt
                ).date()

                if bank_date_value == fmss_date_value:
                    record["DATE_RELATION"] = "SAME_DAY"
                elif bank_date_value == (
                    fmss_date_value + timedelta(days=1)
                ):
                    record["DATE_RELATION"] = "H+1_CUTOFF"
                else:
                    record["DATE_RELATION"] = "OTHER"

            matched.append(
                record
            )

        else:
            record = int_row.copy()
            record["STATUS_MATCH"] = (
                "FMSS_ONLY"
            )

            unmatched_internal.append(
                record
            )

    # --------------------------------------------------------
    # ISSUE BANK
    # --------------------------------------------------------
    # Hanya sisa mutasi bank tanggal TARGET D yang masuk Issue Bank.
    # D+1 adalah search pool cutoff dan tidak boleh memperbesar issue D.

    unmatched_bank = []

    for idx, bank_row in enumerate(
        bank_records
    ):
        if idx in matched_bank_indexes:
            continue

        bank_dt = bank_row.get(
            "_TANGGAL_DT"
        )

        if pd.isna(bank_dt):
            continue

        bank_date_value = pd.Timestamp(
            bank_dt
        ).date()

        if bank_date_value not in target_dates:
            continue

        record = bank_row.copy()

        record["STATUS_MATCH"] = (
            classify_issue_bank(
                bank_row.get(
                    "_BANK_TYPE",
                    ""
                )
            )
        )

        record["MATCH_METHOD"] = (
            "NO_FMSS_MATCH_TARGET_DATE"
        )

        record["MATCH_CONFIDENCE"] = (
            "BANK_ONLY_CANDIDATE"
        )

        unmatched_bank.append(
            record
        )

    return (
        pd.DataFrame(matched),
        pd.DataFrame(unmatched_internal),
        pd.DataFrame(unmatched_bank)
    )


# ============================================================
# BNIVA ENGINE
# ============================================================
#
# PENTING:
# - Seluruh fungsi BRIVA di atas dan fast_match() lama di bawah
#   tetap dipertahankan.
# - BNIVA menggunakan engine terpisah agar tidak mengubah logic BRIVA.
# - Rule utama BNIVA:
#       FMSS reff_number 6 digit terakhir == Journal No. Bank
#       KODE_VA sama
#       NOMINAL FMSS == CREDIT Bank
# - Window pencarian bank: D-1 / D / D+1.
# - Fallback hanya VA + nominal yang UNIQUE setelah strong match selesai.
# ============================================================

BNIVA_VA_REGEX = r"(?<!\d)(98876\d{11})(?!\d)"
BNIVA_REFF_REGEX = r"(?i)reff[_\s-]*number\s*=\s*(\d+)"

# Delay monitor BNIVA hanya berlaku untuk strong same-day match.
# Sesuai kebutuhan operasional CS, delay <= 3 menit dianggap masih normal.
BNIVA_FMSS_DELAY_THRESHOLD_SECONDS = 180
BNIVA_COVERAGE_MIN_BUFFER_SECONDS = 180
BNIVA_COVERAGE_MAX_BUFFER_SECONDS = 900
BNIVA_COVERAGE_DYNAMIC_MIN_MATCHES = 30
BNIVA_BANK_FILE_TRUNCATION_ROW_HINT = 500


def extract_bniva_va_series(series):
    """
    Ekstrak VA BNIVA.

    Rule yang sudah tervalidasi pada sampel:
        - prefix 98876
        - panjang 16 digit
    """

    result = (
        series.astype("string")
        .str.extract(
            BNIVA_VA_REGEX,
            expand=False
        )
    )

    return result.where(
        result.notna(),
        None
    )


def classify_bniva_va_series(series):

    result = pd.Series(
        "INVALID VA",
        index=series.index,
        dtype="object"
    )

    mask_bniva = (
        series.astype("string")
        .str.fullmatch(
            r"98876\d{11}",
            na=False
        )
    )

    result.loc[mask_bniva] = "BNIVA"

    return result


def extract_bniva_fmss_journal_series(series):
    """
    Mengambil reff_number dari keterangan FMSS,
    lalu menggunakan 6 digit terakhir sebagai FMSS_JOURNAL.

    Contoh:
        reff_number = 202608182359956872
        FMSS_JOURNAL = 956872
    """

    raw_reff = (
        series.astype("string")
        .str.extract(
            BNIVA_REFF_REGEX,
            expand=False
        )
    )

    journal = (
        raw_reff.astype("string")
        .str[-6:]
    )

    valid_mask = (
        raw_reff.notna()
        & raw_reff.astype("string").str.len().ge(6)
    )

    return journal.where(
        valid_mask,
        None
    )


def normalize_bniva_journal_value(value):
    """
    Normalisasi Journal No. bank menjadi string 6 digit.

    Contoh:
        956872   -> "956872"
        12345    -> "012345"
        956872.0 -> "956872"
    """

    if pd.isna(value):
        return None

    text = str(value).strip()

    if text == "":
        return None

    # Jika dibaca sebagai float, hilangkan .0 di belakang.
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]

    digits = re.sub(
        r"\D",
        "",
        text
    )

    if digits == "":
        return None

    if len(digits) < 6:
        digits = digits.zfill(6)

    elif len(digits) > 6:
        digits = digits[-6:]

    return digits


def normalize_bniva_journal_series(series):

    return series.apply(
        normalize_bniva_journal_value
    )


def parse_bniva_datetime(series):
    """
    Parser khusus format tanggal BNIVA.

    Format sampel:
        17/08/26 23.15.48
    """

    if pd.api.types.is_datetime64_any_dtype(series):

        return pd.to_datetime(
            series,
            errors="coerce"
        )

    text = (
        series.astype("string")
        .str.strip()
    )

    parsed = pd.to_datetime(
        text,
        format="%d/%m/%y %H.%M.%S",
        errors="coerce"
    )

    # Fallback jika export BNI di kemudian hari berubah
    # menjadi format tanggal yang lebih standar.
    mask_fallback = parsed.isna()

    if mask_fallback.any():

        parsed_fallback = pd.to_datetime(
            text[mask_fallback],
            errors="coerce",
            dayfirst=True
        )

        parsed.loc[mask_fallback] = (
            parsed_fallback
        )

    return parsed


def parse_bniva_fmss_datetime(series):
    """
    Parser khusus tanggal FMSS untuk BNIVA.

    Alasan fungsi ini terpisah dari parser bank dan parser umum:
    export FMSS dapat berisi timestamp campuran dalam satu file, misalnya:
        2026-08-19 23:53:00.774091
        2026-08-19 19:46:05

    Pandas dapat menginfer satu format dari baris mayoritas sehingga baris
    tanpa microsecond berubah menjadi NaT. BNIVA pernah mengalami kondisi
    ini pada transaksi retry yang valid.

    Fungsi ini mencoba format dengan microsecond dan tanpa microsecond
    secara eksplisit, lalu memakai fallback hanya untuk nilai yang belum
    berhasil diparse.
    """

    if pd.api.types.is_datetime64_any_dtype(series):

        return pd.to_datetime(
            series,
            errors="coerce"
        )

    text = (
        series.astype("string")
        .str.strip()
    )

    parsed = pd.Series(
        pd.NaT,
        index=series.index,
        dtype="datetime64[ns]"
    )

    # Format standar FMSS dengan microsecond.
    parsed_micro = pd.to_datetime(
        text,
        format="%Y-%m-%d %H:%M:%S.%f",
        errors="coerce"
    )

    parsed = parsed.fillna(
        parsed_micro
    )

    # Format transaksi retry FMSS yang tidak memiliki microsecond.
    parsed_seconds = pd.to_datetime(
        text,
        format="%Y-%m-%d %H:%M:%S",
        errors="coerce"
    )

    parsed = parsed.fillna(
        parsed_seconds
    )

    # Fallback untuk antisipasi export FMSS di kemudian hari berubah.
    mask_fallback = (
        parsed.isna()
        & text.notna()
    )

    if mask_fallback.any():

        try:
            parsed_fallback = pd.to_datetime(
                text[mask_fallback],
                format="mixed",
                errors="coerce"
            )

        except (TypeError, ValueError):
            parsed_fallback = pd.to_datetime(
                text[mask_fallback],
                errors="coerce"
            )

        parsed.loc[mask_fallback] = (
            parsed_fallback
        )

    return parsed


# ============================================================
# BNIVA H0 / CROSS-DAY HELPERS
# ============================================================

BNIVA_SOURCE_DATETIME_REGEX = re.compile(
    r"(?<!\d)(\d{1,2}/\d{1,2}/\d{2,4})\s+"
    r"(\d{1,2}[\.:]\d{2}[\.:]\d{2})(?!\d)"
)


def extract_bniva_source_datetime_value(value):
    """
    Membaca datetime sumber transaksi dari keterangan FMSS retry BNIVA.

    Contoh yang tervalidasi:
        24/09/26 09.46.13
        TRANSFER DARI ...

    Parser sengaja konservatif: hanya keterangan yang mengandung
    'TRANSFER DARI' yang dipertimbangkan sebagai sumber transaksi bank.
    """

    if value is None or pd.isna(value):
        return pd.NaT

    text_value = str(value).strip()

    if "TRANSFER DARI" not in text_value.upper():
        return pd.NaT

    match = BNIVA_SOURCE_DATETIME_REGEX.search(text_value)

    if not match:
        return pd.NaT

    date_part = match.group(1)
    time_part = match.group(2).replace(".", ":")
    candidate = f"{date_part} {time_part}"

    parsed = pd.to_datetime(
        candidate,
        errors="coerce",
        dayfirst=True
    )

    return parsed


def extract_bniva_source_datetime_series(series):
    return series.apply(
        extract_bniva_source_datetime_value
    )


def build_bniva_h1_retry_mask(df, recon_dates):
    """
    Identifikasi posting FMSS pada target date D yang isi keterangannya
    secara eksplisit menunjuk transaksi bank pada D-1.

    Record ini tidak boleh dianggap current-day Issue FMSS.
    """

    if df is None or df.empty:
        return pd.Series(False, index=getattr(df, "index", []), dtype=bool)

    target_dates = {
        pd.to_datetime(d).date()
        for d in (recon_dates or [])
    }

    if len(target_dates) != 1:
        return pd.Series(False, index=df.index, dtype=bool)

    target_date = next(iter(target_dates))
    h1_date = target_date - timedelta(days=1)

    if "FMSS_SOURCE_DATETIME" not in df.columns:
        return pd.Series(False, index=df.index, dtype=bool)

    source_dt = pd.to_datetime(
        df["FMSS_SOURCE_DATETIME"],
        errors="coerce"
    )

    post_dt = pd.to_datetime(
        df["_TANGGAL_DT"],
        errors="coerce"
    )

    return (
        source_dt.notna()
        & post_dt.notna()
        & source_dt.dt.date.eq(h1_date)
        & post_dt.dt.date.eq(target_date)
    )


def extract_snapshot_datetime_from_filename(filename):
    """
    Ambil timestamp export dari nama file jika tersedia.

    Contoh BNI:
        Transaction_Inquiry_Download_Single_20260925145640208.csv
        -> 2026-09-25 14:56:40.208

    Jika tidak ditemukan, return NaT.
    """

    if filename is None:
        return pd.NaT

    text_value = str(filename)

    matches = list(
        re.finditer(
            r"(20\d{6})(\d{6})(\d{3})?",
            text_value
        )
    )

    if not matches:
        return pd.NaT

    match = matches[-1]
    date_part = match.group(1)
    time_part = match.group(2)
    milli_part = match.group(3) or "000"

    try:
        base = datetime.strptime(
            date_part + time_part,
            "%Y%m%d%H%M%S"
        )

        return pd.Timestamp(
            base + timedelta(
                milliseconds=int(milli_part)
            )
        )

    except Exception:
        return pd.NaT


def mark_bniva_h0_bank_anomalies(
    df,
    recon_dates,
    now_value=None,
    snapshot_datetime=None
):
    """
    Menandai timestamp bank BNIVA yang belum mungkin terjadi pada saat
    file diekspor / pada waktu H0 saat ini.

    Prioritas pembanding:
        1) timestamp export yang terbaca dari nama file BNI,
        2) waktu Jakarta saat proses dijalankan (fallback H0).

    Jika Journal No. valid, record diberi label kandidat cutoff H-1.
    Jika Journal tidak tersedia, record tetap dikarantina sebagai anomali
    waktu agar tidak menjadi false Issue Bank / false MATCH current-day.
    """

    result = df.copy()

    result["_BNIVA_H0_MODE"] = False
    result["_BNIVA_FUTURE_TIME"] = False
    result["_BNIVA_POTENTIAL_H1_CUTOFF"] = False
    result["_BNIVA_TIME_ANOMALY"] = False

    if result.empty:
        return result

    if now_value is None:
        now_value = get_jakarta_now_naive()

    mode = get_recon_mode(
        recon_dates,
        now_value.replace(tzinfo=JAKARTA_TIMEZONE)
        if now_value.tzinfo is None
        else now_value
    )

    parsed_snapshot = pd.to_datetime(
        snapshot_datetime,
        errors="coerce"
    )

    target_dates = {
        pd.to_datetime(d).date()
        for d in (recon_dates or [])
    }

    single_target_date = (
        next(iter(target_dates))
        if len(target_dates) == 1
        else None
    )

    snapshot_same_target = (
        pd.notna(parsed_snapshot)
        and single_target_date is not None
        and parsed_snapshot.date() == single_target_date
    )

    # Guard utama untuk H0. Jika file H0 yang sama baru dibuka kembali
    # pada hari berikutnya, timestamp export yang tanggalnya sama dengan
    # target date tetap dapat dipakai untuk mempertahankan klasifikasi.
    # Neighbor D+1 pada rekonsiliasi historical TIDAK dikarantina karena
    # record tersebut memang merupakan search pool cutoff yang sah.
    if mode != "H0" and not snapshot_same_target:
        return result

    if pd.notna(parsed_snapshot):
        reference_datetime = parsed_snapshot.to_pydatetime()

    elif mode == "H0":
        reference_datetime = now_value.replace(tzinfo=None)

    else:
        return result

    threshold = (
        reference_datetime
        + timedelta(minutes=H0_FUTURE_TIME_TOLERANCE_MINUTES)
    )

    bank_dt = pd.to_datetime(
        result["_TANGGAL_DT"],
        errors="coerce"
    )

    future_mask = (
        bank_dt.notna()
        & (bank_dt > threshold)
    )

    journal_valid = (
        result["BANK_JOURNAL"]
        .astype("string")
        .fillna("")
        .str.strip()
        .ne("")
    )

    result.loc[:, "_BNIVA_H0_MODE"] = (mode == "H0")
    result.loc[future_mask, "_BNIVA_FUTURE_TIME"] = True
    result.loc[
        future_mask & journal_valid,
        "_BNIVA_POTENTIAL_H1_CUTOFF"
    ] = True
    result.loc[
        future_mask & ~journal_valid,
        "_BNIVA_TIME_ANOMALY"
    ] = True

    return result




def build_bniva_search_dates(recon_dates):
    """
    Membentuk search window D-1 / D / D+1
    untuk setiap tanggal FMSS yang direkonsiliasi.
    """

    search_dates = set()

    for recon_date in recon_dates:

        date_value = pd.to_datetime(
            recon_date
        ).date()

        search_dates.add(
            date_value - timedelta(days=1)
        )

        search_dates.add(
            date_value
        )

        search_dates.add(
            date_value + timedelta(days=1)
        )

    return search_dates


def prepare_bniva_bank_dataframe(
    uploaded_file,
    recon_dates,
    source_bank="BNIVA"
):
    """
    Load dan normalisasi mutasi BNIVA.

    Search pool:
        tanggal FMSS D-1 / D / D+1

    Hanya credit > 0 yang diproses.

    Transaksi valid neighbor date tetap dipakai sebagai search pool.
    Transaksi tanpa VA pada neighbor date tidak ikut menambah Invalid VA
    rekonsiliasi tanggal target.
    """

    bniva_source_filename = getattr(
        uploaded_file,
        "name",
        ""
    )

    bniva_snapshot_datetime = (
        extract_snapshot_datetime_from_filename(
            bniva_source_filename
        )
    )

    df = read_uploaded_file(
        uploaded_file
    )

    # Metadata raw file digunakan hanya untuk BNIVA H0 coverage guard.
    # BNI Transaction Inquiry pada kondisi tertentu memotong hasil ketika
    # jumlah baris mencapai limit export. Data tetap tidak diubah di sini.
    bniva_raw_row_count = len(df)

    col_credit = find_column(
        df,
        [
            "Credit",
            "CREDIT",
            "credit",
            "KREDIT",
            "kredit",
            "MUTASI_KREDIT",
            "mutasi_kredit"
        ]
    )

    col_desc = find_column(
        df,
        [
            "Description",
            "DESCRIPTION",
            "description",
            "KETERANGAN",
            "keterangan",
            "DESK_TRAN",
            "desk_tran"
        ]
    )

    col_date = find_column(
        df,
        [
            "Post Date",
            "POST DATE",
            "post date",
            "POST_DATE",
            "post_date",
            "TANGGAL",
            "tanggal",
            "TGL_TRAN",
            "tgl_tran"
        ]
    )

    col_journal = find_column(
        df,
        [
            "Journal No.",
            "JOURNAL NO.",
            "Journal No",
            "JOURNAL NO",
            "JOURNAL_NO",
            "journal_no",
            "JOURNAL",
            "journal"
        ]
    )

    df = df.copy()

    # --------------------------------------------------------
    # DATE
    # --------------------------------------------------------

    df["_TANGGAL_DT"] = (
        parse_bniva_datetime(
            df[col_date]
        )
    )

    df["_TANGGAL_ONLY_DATE"] = (
        df["_TANGGAL_DT"]
        .dt.date
    )

    # --------------------------------------------------------
    # CREDIT
    # --------------------------------------------------------

    df["_CREDIT_NUM"] = (
        clean_numeric(
            df[col_credit]
        )
    )

    # --------------------------------------------------------
    # SEARCH WINDOW D-1 / D / D+1
    # --------------------------------------------------------

    search_dates = (
        build_bniva_search_dates(
            recon_dates
        )
    )

    target_dates = {
        pd.to_datetime(d).date()
        for d in recon_dates
    }

    df = df[
        df["_TANGGAL_ONLY_DATE"]
        .isin(search_dates)
    ].copy()

    # --------------------------------------------------------
    # HANYA UANG MASUK
    # --------------------------------------------------------

    df = df[
        df["_CREDIT_NUM"] > 0
    ].copy()

    # --------------------------------------------------------
    # VA
    # --------------------------------------------------------

    df["KODE_VA"] = (
        extract_bniva_va_series(
            df[col_desc]
        )
    )

    df["JENIS_VA"] = (
        classify_bniva_va_series(
            df["KODE_VA"]
        )
    )

    # Neighbor date hanya diperlukan sebagai search pool jika VA valid.
    # Invalid VA tetap disimpan jika terjadi pada tanggal target D.
    mask_valid_va = (
        df["KODE_VA"].notna()
    )

    mask_target_date = (
        df["_TANGGAL_ONLY_DATE"]
        .isin(target_dates)
    )

    df = df[
        mask_valid_va
        | mask_target_date
    ].copy()

    # --------------------------------------------------------
    # JOURNAL
    # --------------------------------------------------------

    df["BANK_JOURNAL"] = (
        normalize_bniva_journal_series(
            df[col_journal]
        )
    )

    # --------------------------------------------------------
    # H0 FUTURE-TIME / POTENTIAL H-1 CUTOFF
    # --------------------------------------------------------
    # Record future-time tidak dihapus di sini. Record tetap disimpan
    # untuk audit, lalu dipisahkan dari pool matching current-day di main.

    df = mark_bniva_h0_bank_anomalies(
        df,
        recon_dates,
        snapshot_datetime=bniva_snapshot_datetime
    )

    # --------------------------------------------------------
    # BANK TYPE / SOURCE / DESCRIPTION
    # --------------------------------------------------------

    df["_BANK_TYPE"] = "BNIVA"
    df["SOURCE_BANK"] = source_bank

    df["_DESC_VALUE"] = (
        df[col_desc]
        .astype(str)
    )

    valid_bank_dt = pd.to_datetime(
        df.get("_TANGGAL_DT", pd.Series(dtype="datetime64[ns]")),
        errors="coerce"
    ).dropna()

    df.attrs["bniva_meta"] = {
        "source_filename": bniva_source_filename,
        "snapshot_datetime": bniva_snapshot_datetime,
        "raw_row_count": int(bniva_raw_row_count),
        "bank_coverage_start": (
            valid_bank_dt.min()
            if not valid_bank_dt.empty
            else pd.NaT
        ),
        "bank_coverage_end": (
            valid_bank_dt.max()
            if not valid_bank_dt.empty
            else pd.NaT
        ),
    }

    return df


def get_bniva_date_relation(
    int_row,
    bank_row
):
    """
    Label relasi tanggal pasangan BNIVA.
    """

    try:

        fmss_date = pd.to_datetime(
            int_row.get("_TANGGAL_DT")
        ).date()

        bank_date = pd.to_datetime(
            bank_row.get("_TANGGAL_DT")
        ).date()

        delta_days = (
            bank_date - fmss_date
        ).days

    except Exception:

        return "UNKNOWN"

    if delta_days == -1:
        return "H-1 RETRY"

    if delta_days == 0:
        return "SAME DAY"

    if delta_days == 1:
        return "H+1 CUTOFF"

    return f"{delta_days:+d} DAY"


def analyze_bniva_fmss_delay(df_matched):
    """
    Monitor latency posting BNIVA dari Bank -> FMSS.

    HANYA pasangan yang benar-benar kuat yang dipakai sebagai basis latency:
        - MATCH_METHOD == JOURNAL_VA_NOMINAL
        - MATCH_CONFIDENCE == STRONG
        - DATE_RELATION == SAME DAY

    Delay > 3 menit masuk card FMSS Delay. Delay negatif dipisahkan sebagai
    time anomaly dan tidak ikut statistik delay positif / coverage buffer.
    """

    empty_meta = {
        "evaluated_strong_same_day": 0,
        "positive_delay_count": 0,
        "delay_count": 0,
        "delay_nominal": 0,
        "delay_3_5_count": 0,
        "delay_5_10_count": 0,
        "delay_gt_10_count": 0,
        "delay_median_seconds": None,
        "delay_p95_seconds": None,
        "delay_p99_seconds": None,
        "delay_max_seconds": None,
        "coverage_buffer_seconds": BNIVA_COVERAGE_MIN_BUFFER_SECONDS,
    }

    if df_matched is None or df_matched.empty:
        return pd.DataFrame(), pd.DataFrame(), empty_meta

    required_cols = {
        "_TANGGAL_DT",
        "MATCH_BANK_DATE",
        "MATCH_METHOD",
        "MATCH_CONFIDENCE",
        "DATE_RELATION",
    }

    if not required_cols.issubset(df_matched.columns):
        return pd.DataFrame(), pd.DataFrame(), empty_meta

    work = df_matched.copy()

    strong_mask = (
        work["MATCH_METHOD"].astype(str).eq("JOURNAL_VA_NOMINAL")
        & work["MATCH_CONFIDENCE"].astype(str).eq("STRONG")
        & work["DATE_RELATION"].astype(str).eq("SAME DAY")
    )

    work = work.loc[strong_mask].copy()

    if work.empty:
        return pd.DataFrame(), pd.DataFrame(), empty_meta

    fmss_dt = pd.to_datetime(work["_TANGGAL_DT"], errors="coerce")
    bank_dt = pd.to_datetime(work["MATCH_BANK_DATE"], errors="coerce")

    valid_time = fmss_dt.notna() & bank_dt.notna()
    work = work.loc[valid_time].copy()
    fmss_dt = fmss_dt.loc[valid_time]
    bank_dt = bank_dt.loc[valid_time]

    if work.empty:
        return pd.DataFrame(), pd.DataFrame(), empty_meta

    work["FMSS_DELAY_SECONDS"] = (
        fmss_dt - bank_dt
    ).dt.total_seconds()
    work["FMSS_DELAY_MINUTES"] = (
        work["FMSS_DELAY_SECONDS"] / 60.0
    )
    work["FMSS_BANK_TIME"] = bank_dt
    work["FMSS_POST_TIME"] = fmss_dt

    # Negative latency secara urutan waktu tidak dianggap FMSS delay.
    anomaly_mask = work["FMSS_DELAY_SECONDS"] < 0
    df_time_anomaly = work.loc[anomaly_mask].copy()
    if not df_time_anomaly.empty:
        df_time_anomaly["STATUS_MATCH"] = (
            "MATCHED TIME ANOMALY - BNIVA"
        )
        df_time_anomaly["FMSS_DELAY_SEVERITY"] = "NEGATIVE_TIME"

    positive = work.loc[~anomaly_mask].copy()
    positive_delay = positive["FMSS_DELAY_SECONDS"].dropna()

    # Threshold diminta operasional: hanya LEBIH DARI 3 menit.
    delay_mask = (
        positive["FMSS_DELAY_SECONDS"]
        > BNIVA_FMSS_DELAY_THRESHOLD_SECONDS
    )
    df_delay = positive.loc[delay_mask].copy()

    def classify_delay(seconds):
        if pd.isna(seconds):
            return "UNKNOWN"
        if seconds <= 300:
            return "WARNING_3_5_MIN"
        if seconds <= 600:
            return "MAJOR_5_10_MIN"
        return "CRITICAL_GT_10_MIN"

    if not df_delay.empty:
        df_delay["FMSS_DELAY_SEVERITY"] = (
            df_delay["FMSS_DELAY_SECONDS"].apply(classify_delay)
        )
        df_delay["STATUS_MATCH"] = "FMSS_DELAY - BNIVA"

    p95 = None
    p99 = None
    median = None
    maximum = None

    if not positive_delay.empty:
        median = float(positive_delay.median())
        p95 = float(positive_delay.quantile(0.95))
        p99 = float(positive_delay.quantile(0.99))
        maximum = float(positive_delay.max())

    # Dynamic coverage buffer digunakan hanya untuk menghindari false issue
    # pada batas awal/akhir file H0. P99 dipakai bila sampel strong cukup.
    coverage_buffer = BNIVA_COVERAGE_MIN_BUFFER_SECONDS

    if len(positive_delay) >= BNIVA_COVERAGE_DYNAMIC_MIN_MATCHES and p99 is not None:
        coverage_buffer = p99
    elif len(positive_delay) >= 10 and p95 is not None:
        coverage_buffer = p95

    coverage_buffer = int(round(max(
        BNIVA_COVERAGE_MIN_BUFFER_SECONDS,
        min(BNIVA_COVERAGE_MAX_BUFFER_SECONDS, coverage_buffer)
    )))

    nominal_col = (
        "NOMINAL_ASLI"
        if "NOMINAL_ASLI" in df_delay.columns
        else None
    )

    meta = {
        "evaluated_strong_same_day": int(len(work)),
        "positive_delay_count": int(len(positive)),
        "delay_count": int(len(df_delay)),
        "delay_nominal": float(
            df_delay[nominal_col].sum()
            if nominal_col and not df_delay.empty
            else 0
        ),
        "delay_3_5_count": int((
            (df_delay["FMSS_DELAY_SECONDS"] > 180)
            & (df_delay["FMSS_DELAY_SECONDS"] <= 300)
        ).sum()) if not df_delay.empty else 0,
        "delay_5_10_count": int((
            (df_delay["FMSS_DELAY_SECONDS"] > 300)
            & (df_delay["FMSS_DELAY_SECONDS"] <= 600)
        ).sum()) if not df_delay.empty else 0,
        "delay_gt_10_count": int((
            df_delay["FMSS_DELAY_SECONDS"] > 600
        ).sum()) if not df_delay.empty else 0,
        "delay_median_seconds": median,
        "delay_p95_seconds": p95,
        "delay_p99_seconds": p99,
        "delay_max_seconds": maximum,
        "coverage_buffer_seconds": coverage_buffer,
        "negative_time_anomaly_count": int(len(df_time_anomaly)),
    }

    return df_delay, df_time_anomaly, meta


def apply_bniva_h0_coverage_guard(
    df_selisih_int,
    df_selisih_bnk,
    df_int_valid,
    df_bank_valid,
    recon_dates,
    recon_mode,
    bniva_delay_meta=None,
    bniva_source_meta=None,
):
    """
    Guard coverage khusus BNIVA H0.

    Tujuan:
      1. File BNI H0 dapat terpotong karena batas jumlah row. FMSS_ONLY yang
         berada sebelum coverage bank yang dapat dipercaya dipindahkan menjadi
         BANK FILE COVERAGE GAP, bukan confirmed Issue FMSS.
      2. Bank unmatched di ujung kanan yang masih berada dalam posting-window
         normal/dinamis dipindahkan menjadi PENDING FMSS UPDATE.

    Tidak mengubah hasil MATCHED. Guard ini STRICT H0 ONLY:
    hanya aktif bila recon_mode == "H0" (target date = tanggal proses).
    Pada H+1 / HISTORICAL, Coverage Gap dan Pending FMSS Update wajib OFF
    walaupun filename/snapshot bank berasal dari target date.
    """

    out_int = (
        df_selisih_int.copy()
        if df_selisih_int is not None
        else pd.DataFrame()
    )
    out_bank = (
        df_selisih_bnk.copy()
        if df_selisih_bnk is not None
        else pd.DataFrame()
    )

    empty_gap = pd.DataFrame()
    empty_pending = pd.DataFrame()

    meta = {
        "guard_active": False,
        "bank_file_likely_truncated": False,
        "bank_raw_row_count": None,
        "bank_coverage_start": pd.NaT,
        "bank_coverage_end": pd.NaT,
        "fmss_coverage_end": pd.NaT,
        "trusted_bank_coverage_start": pd.NaT,
        "coverage_buffer_seconds": BNIVA_COVERAGE_MIN_BUFFER_SECONDS,
        "coverage_gap_count": 0,
        "pending_fmss_count": 0,
    }

    target_dates = {
        pd.to_datetime(d).date()
        for d in (recon_dates or [])
    }

    if len(target_dates) != 1:
        return out_int, out_bank, empty_gap, empty_pending, meta

    target_date = next(iter(target_dates))
    source_meta = dict(bniva_source_meta or {})
    delay_meta = dict(bniva_delay_meta or {})

    # PRODUCTION HARDENING BNIVA:
    # Coverage Gap dan Pending FMSS Update adalah konsep snapshot H0 saja.
    # Jangan aktifkan kembali guard hanya karena filename/snapshot bank
    # memiliki tanggal yang sama dengan target reconciliation. Saat target
    # date sudah historical (mis. data 19 diproses tanggal 20), seluruh
    # unmatched harus kembali dinilai sebagai Issue FMSS / Issue Bank normal.
    h0_like = (
        str(recon_mode).strip().upper() == "H0"
    )

    if not h0_like:
        return out_int, out_bank, empty_gap, empty_pending, meta

    if df_bank_valid is None or df_bank_valid.empty:
        return out_int, out_bank, empty_gap, empty_pending, meta

    bank_dt_all = pd.to_datetime(
        df_bank_valid.get("_TANGGAL_DT"),
        errors="coerce"
    )
    target_bank_mask = (
        bank_dt_all.notna()
        & bank_dt_all.dt.date.eq(target_date)
    )
    target_bank_dt = bank_dt_all.loc[target_bank_mask]

    if target_bank_dt.empty:
        return out_int, out_bank, empty_gap, empty_pending, meta

    bank_start = target_bank_dt.min()
    bank_end = target_bank_dt.max()

    fmss_dt_all = pd.to_datetime(
        df_int_valid.get("_TANGGAL_DT"),
        errors="coerce"
    ) if df_int_valid is not None and not df_int_valid.empty else pd.Series(dtype="datetime64[ns]")

    target_fmss_dt = fmss_dt_all.loc[
        fmss_dt_all.notna()
        & fmss_dt_all.dt.date.eq(target_date)
    ] if not fmss_dt_all.empty else pd.Series(dtype="datetime64[ns]")

    fmss_end = (
        target_fmss_dt.max()
        if not target_fmss_dt.empty
        else pd.NaT
    )

    buffer_seconds = int(
        delay_meta.get(
            "coverage_buffer_seconds",
            BNIVA_COVERAGE_MIN_BUFFER_SECONDS
        )
        or BNIVA_COVERAGE_MIN_BUFFER_SECONDS
    )
    buffer_seconds = max(
        BNIVA_COVERAGE_MIN_BUFFER_SECONDS,
        min(BNIVA_COVERAGE_MAX_BUFFER_SECONDS, buffer_seconds)
    )
    buffer_delta = pd.Timedelta(seconds=buffer_seconds)

    raw_row_count = source_meta.get("raw_row_count")
    try:
        raw_row_count_int = int(raw_row_count)
    except Exception:
        raw_row_count_int = 0

    # Evidence tambahan: ada banyak FMSS_ONLY target-date sebelum bank mulai.
    pre_bank_fmss_only_count = 0
    if not out_int.empty and "_TANGGAL_DT" in out_int.columns:
        int_dt = pd.to_datetime(out_int["_TANGGAL_DT"], errors="coerce")
        int_status = out_int.get(
            "STATUS_MATCH",
            pd.Series("", index=out_int.index)
        ).astype(str)
        pre_bank_fmss_only_count = int((
            int_dt.notna()
            & int_dt.dt.date.eq(target_date)
            & (int_dt < bank_start)
            & int_status.eq("FMSS_ONLY")
        ).sum())

    bank_file_likely_truncated = (
        raw_row_count_int >= BNIVA_BANK_FILE_TRUNCATION_ROW_HINT
        or pre_bank_fmss_only_count >= 5
    )

    trusted_bank_start = bank_start + buffer_delta

    df_coverage_gap = pd.DataFrame()

    if bank_file_likely_truncated and not out_int.empty:
        int_dt = pd.to_datetime(out_int["_TANGGAL_DT"], errors="coerce")
        int_status = out_int.get(
            "STATUS_MATCH",
            pd.Series("", index=out_int.index)
        ).astype(str)

        gap_mask = (
            int_dt.notna()
            & int_dt.dt.date.eq(target_date)
            & (int_dt <= trusted_bank_start)
            & int_status.eq("FMSS_ONLY")
        )

        if gap_mask.any():
            df_coverage_gap = out_int.loc[gap_mask].copy()
            df_coverage_gap["STATUS_MATCH"] = (
                "BANK FILE COVERAGE GAP - BNIVA"
            )
            df_coverage_gap["COVERAGE_REASON"] = (
                "FMSS berada sebelum trusted start file BNI H0; "
                "file bank terindikasi terpotong / tidak mencakup awal hari."
            )
            df_coverage_gap["BNI_BANK_COVERAGE_START"] = bank_start
            df_coverage_gap["BNI_TRUSTED_BANK_START"] = trusted_bank_start
            df_coverage_gap["BNI_COVERAGE_BUFFER_SECONDS"] = buffer_seconds
            out_int = out_int.loc[~gap_mask].copy()

    # Bank unmatched di ujung coverage FMSS: jangan langsung Issue Bank.
    df_pending_fmss = pd.DataFrame()

    if not out_bank.empty and pd.notna(fmss_end):
        bank_unmatched_dt = pd.to_datetime(
            out_bank.get("_TANGGAL_DT"),
            errors="coerce"
        )

        pending_start = fmss_end - buffer_delta
        pending_mask = (
            bank_unmatched_dt.notna()
            & bank_unmatched_dt.dt.date.eq(target_date)
            & (bank_unmatched_dt >= pending_start)
        )

        if pending_mask.any():
            df_pending_fmss = out_bank.loc[pending_mask].copy()
            df_pending_fmss["STATUS_MATCH"] = (
                "PENDING_FMSS_UPDATE - BNIVA"
            )
            df_pending_fmss["PENDING_REASON"] = (
                "Bank sudah masuk tetapi masih berada dalam dynamic FMSS "
                "posting window pada ujung snapshot H0."
            )
            df_pending_fmss["BNI_FMSS_COVERAGE_END"] = fmss_end
            df_pending_fmss["BNI_COVERAGE_BUFFER_SECONDS"] = buffer_seconds
            out_bank = out_bank.loc[~pending_mask].copy()

    meta.update({
        "guard_active": True,
        "bank_file_likely_truncated": bool(bank_file_likely_truncated),
        "bank_raw_row_count": raw_row_count_int,
        "bank_coverage_start": bank_start,
        "bank_coverage_end": bank_end,
        "fmss_coverage_end": fmss_end,
        "trusted_bank_coverage_start": trusted_bank_start,
        "coverage_buffer_seconds": buffer_seconds,
        "pre_bank_fmss_only_count": pre_bank_fmss_only_count,
        "coverage_gap_count": int(len(df_coverage_gap)),
        "pending_fmss_count": int(len(df_pending_fmss)),
    })

    return (
        out_int,
        out_bank,
        df_coverage_gap,
        df_pending_fmss,
        meta,
    )


def fast_match_bniva(
    df_int_valid,
    df_bank_valid,
    recon_dates
):
    """
    Matching khusus BNIVA.

    PRIORITAS 1 - STRONG MATCH
        FMSS_JOURNAL == BANK_JOURNAL
        KODE_VA sama
        EXPECTED_BANK == CREDIT bank

    PRIORITAS 2 - FALLBACK
        KODE_VA sama
        EXPECTED_BANK == CREDIT bank
        dan pasangan harus UNIQUE pada remaining rows.

    Matching selalu 1-to-1.

    Bank D-1 dan D+1 digunakan sebagai search pool untuk FMSS D,
    tetapi unmatched neighbor date tidak dihitung sebagai Issue Bank D.
    """

    int_records = (
        df_int_valid
        .to_dict("records")
    )

    bank_records = (
        df_bank_valid
        .to_dict("records")
    )

    matched = []
    unmatched_internal = []
    unmatched_bank = []

    matched_int_indexes = set()
    matched_bank_indexes = set()

    # Jika strong key atau fallback key tidak unik,
    # record diblok dari auto matching agar tidak salah pairing.
    blocked_int_indexes = set()
    blocked_bank_indexes = set()

    # --------------------------------------------------------
    # HELPER ADD MATCH
    # --------------------------------------------------------

    def add_match(
        int_idx,
        bank_idx,
        match_method,
        match_confidence
    ):

        int_row = int_records[int_idx]
        bank_row = bank_records[bank_idx]

        record = int_row.copy()

        record["MATCH_MUTASI_KREDIT"] = (
            bank_row.get(
                "_CREDIT_NUM",
                0
            )
        )

        record["MATCH_DESK_TRAN"] = (
            bank_row.get(
                "_DESC_VALUE",
                ""
            )
        )

        record["SOURCE_BANK"] = (
            bank_row.get(
                "SOURCE_BANK",
                "BNIVA"
            )
        )

        record["BANK_TYPE"] = (
            bank_row.get(
                "_BANK_TYPE",
                "BNIVA"
            )
        )

        record["BANK_JOURNAL"] = (
            bank_row.get(
                "BANK_JOURNAL"
            )
        )

        record["MATCH_BANK_DATE"] = (
            bank_row.get(
                "_TANGGAL_DT"
            )
        )

        record["MATCH_METHOD"] = (
            match_method
        )

        record["MATCH_CONFIDENCE"] = (
            match_confidence
        )

        record["DATE_RELATION"] = (
            get_bniva_date_relation(
                int_row,
                bank_row
            )
        )

        # Tetap menggunakan status MATCHED agar
        # engine dashboard umum tidak perlu berubah.
        record["STATUS_MATCH"] = (
            "MATCHED"
        )

        matched.append(
            record
        )

        matched_int_indexes.add(
            int_idx
        )

        matched_bank_indexes.add(
            bank_idx
        )

    # ========================================================
    # LEVEL A - STRONG MATCH
    # Journal + VA + Nominal
    # ========================================================

    int_strong_index = defaultdict(list)
    bank_strong_index = defaultdict(list)

    for int_idx, int_row in enumerate(
        int_records
    ):

        journal = int_row.get(
            "FMSS_JOURNAL"
        )

        if (
            journal is None
            or str(journal).strip() == ""
        ):
            continue

        key = (
            str(journal),
            str(int_row.get("KODE_VA")),
            float(
                int_row.get(
                    "EXPECTED_BANK",
                    0
                )
            )
        )

        int_strong_index[key].append(
            int_idx
        )

    for bank_idx, bank_row in enumerate(
        bank_records
    ):

        journal = bank_row.get(
            "BANK_JOURNAL"
        )

        if (
            journal is None
            or str(journal).strip() == ""
        ):
            continue

        key = (
            str(journal),
            str(bank_row.get("KODE_VA")),
            float(
                bank_row.get(
                    "_CREDIT_NUM",
                    0
                )
            )
        )

        bank_strong_index[key].append(
            bank_idx
        )

    for key, int_indexes in (
        int_strong_index.items()
    ):

        bank_indexes = (
            bank_strong_index.get(
                key,
                []
            )
        )

        # Auto match hanya jika kedua sisi unique.
        if (
            len(int_indexes) == 1
            and len(bank_indexes) == 1
        ):

            add_match(
                int_indexes[0],
                bank_indexes[0],
                "JOURNAL_VA_NOMINAL",
                "STRONG"
            )

        # Exact strong key tetapi duplicate/ambigu.
        elif len(bank_indexes) > 0:

            blocked_int_indexes.update(
                int_indexes
            )

            blocked_bank_indexes.update(
                bank_indexes
            )

    # ========================================================
    # LEVEL B - FALLBACK MATCH
    # VA + Nominal harus UNIQUE pada remaining rows
    # ========================================================

    int_fallback_index = defaultdict(list)
    bank_fallback_index = defaultdict(list)

    for int_idx, int_row in enumerate(
        int_records
    ):

        if int_idx in matched_int_indexes:
            continue

        if int_idx in blocked_int_indexes:
            continue

        key = (
            str(int_row.get("KODE_VA")),
            float(
                int_row.get(
                    "EXPECTED_BANK",
                    0
                )
            )
        )

        int_fallback_index[key].append(
            int_idx
        )

    for bank_idx, bank_row in enumerate(
        bank_records
    ):

        if bank_idx in matched_bank_indexes:
            continue

        if bank_idx in blocked_bank_indexes:
            continue

        key = (
            str(bank_row.get("KODE_VA")),
            float(
                bank_row.get(
                    "_CREDIT_NUM",
                    0
                )
            )
        )

        bank_fallback_index[key].append(
            bank_idx
        )

    for key, int_indexes in (
        int_fallback_index.items()
    ):

        bank_indexes = (
            bank_fallback_index.get(
                key,
                []
            )
        )

        if (
            len(int_indexes) == 1
            and len(bank_indexes) == 1
        ):

            add_match(
                int_indexes[0],
                bank_indexes[0],
                "VA_NOMINAL_UNIQUE",
                "FALLBACK"
            )

        elif len(bank_indexes) > 0:

            blocked_int_indexes.update(
                int_indexes
            )

            blocked_bank_indexes.update(
                bank_indexes
            )

    # ========================================================
    # FMSS YANG BELUM MATCH
    # ========================================================

    for int_idx, int_row in enumerate(
        int_records
    ):

        if int_idx in matched_int_indexes:
            continue

        record = int_row.copy()

        record["MATCH_METHOD"] = ""
        record["MATCH_CONFIDENCE"] = ""
        record["DATE_RELATION"] = ""

        # ----------------------------------------------------
        # AMBIGUOUS
        # ----------------------------------------------------

        if int_idx in blocked_int_indexes:

            record["STATUS_MATCH"] = (
                "AMBIGUOUS_MATCH"
            )

            unmatched_internal.append(
                record
            )

            continue

        # ----------------------------------------------------
        # DIAGNOSTIK JOURNAL
        # ----------------------------------------------------

        fmss_journal = int_row.get(
            "FMSS_JOURNAL"
        )

        same_journal_bank = []

        if (
            fmss_journal is not None
            and str(fmss_journal).strip() != ""
        ):

            for bank_idx, bank_row in enumerate(
                bank_records
            ):

                if bank_idx in matched_bank_indexes:
                    continue

                if (
                    str(
                        bank_row.get(
                            "BANK_JOURNAL"
                        )
                    )
                    == str(fmss_journal)
                ):

                    same_journal_bank.append(
                        bank_row
                    )

        if same_journal_bank:

            same_journal_va = [
                bank_row
                for bank_row
                in same_journal_bank
                if str(
                    bank_row.get(
                        "KODE_VA"
                    )
                ) == str(
                    int_row.get(
                        "KODE_VA"
                    )
                )
            ]

            same_journal_nominal = [
                bank_row
                for bank_row
                in same_journal_bank
                if float(
                    bank_row.get(
                        "_CREDIT_NUM",
                        0
                    )
                ) == float(
                    int_row.get(
                        "EXPECTED_BANK",
                        0
                    )
                )
            ]

            if same_journal_va:

                record["STATUS_MATCH"] = (
                    "NOMINAL_MISMATCH"
                )

            elif same_journal_nominal:

                record["STATUS_MATCH"] = (
                    "VA_MISMATCH"
                )

            else:

                record["STATUS_MATCH"] = (
                    "JOURNAL_CONFLICT"
                )

        else:

            record["STATUS_MATCH"] = (
                "FMSS_ONLY"
            )

        unmatched_internal.append(
            record
        )

    # ========================================================
    # BANK YANG BELUM MATCH
    # ========================================================
    #
    # Neighbor date D-1 / D+1 hanya berfungsi sebagai search pool.
    # Unmatched neighbor date TIDAK dihitung sebagai Issue Bank D.
    # ========================================================

    target_dates = {
        pd.to_datetime(d).date()
        for d in recon_dates
    }

    fmss_available_dates = set(
        pd.to_datetime(
            df_int_valid["_TANGGAL_DT"],
            errors="coerce"
        )
        .dropna()
        .dt.date
    )

    for bank_idx, bank_row in enumerate(
        bank_records
    ):

        if bank_idx in matched_bank_indexes:
            continue

        bank_datetime = pd.to_datetime(
            bank_row.get(
                "_TANGGAL_DT"
            ),
            errors="coerce"
        )

        if pd.isna(bank_datetime):
            continue

        bank_date = (
            bank_datetime.date()
        )

        # Jangan hitung unmatched D-1 / D+1 sebagai issue tanggal D.
        if bank_date not in target_dates:
            continue

        record = bank_row.copy()

        if bank_idx in blocked_bank_indexes:

            record["STATUS_MATCH"] = (
                "AMBIGUOUS_MATCH - BNIVA"
            )

        else:

            required_fmss_dates = {
                bank_date - timedelta(days=1),
                bank_date,
                bank_date + timedelta(days=1)
            }

            # BANK_ONLY hanya boleh disebut pasti jika FMSS neighbor
            # untuk D-1 / D / D+1 memang tersedia di file FMSS.
            if required_fmss_dates.issubset(
                fmss_available_dates
            ):

                record["STATUS_MATCH"] = (
                    "BANK_ONLY - BNIVA"
                )

            else:

                record["STATUS_MATCH"] = (
                    "BANK_UNVERIFIED - BNIVA"
                )

        unmatched_bank.append(
            record
        )

    # ========================================================
    # DATAFRAME
    # ========================================================

    df_matched = pd.DataFrame(
        matched
    )

    df_selisih_int = pd.DataFrame(
        unmatched_internal
    )

    df_selisih_bnk = pd.DataFrame(
        unmatched_bank
    )

    return (
        df_matched,
        df_selisih_int,
        df_selisih_bnk
    )



# ============================================================
# MANDIRIVA ENGINE - OPTION C / TIERED CONFIDENCE
# ============================================================
#
# PENTING:
# - Engine BRIVA dan BNIVA tidak diubah.
# - MANDIRIVA menggunakan engine terpisah.
# - Prefix yang direkonsiliasi: 888984
# - Fee MANDIRIVA: Rp1.000
# - Search window bank: D-1 / D / D+1
# - Matching Option C:
#       Tahap 1 : VA + nominal UNIQUE -> HIGH CONFIDENCE
#       Tahap 2 : duplicate -> chronological / time resolution 1-to-1
#       Jika waktu benar-benar tidak bisa membedakan -> AMBIGUOUS
# - Unmatched bank D-1 / D+1 tidak dihitung sebagai Issue Bank D.
# - Unmatched bank D hanya boleh menjadi BANK_ONLY jika FMSS D-1/D/D+1
#   tersedia sehingga benar-benar dapat diverifikasi.
# ============================================================

MANDIRIVA_PREFIX = "888984"
MANDIRIVA_FEE = 1000

# VA MANDIRIVA yang sudah tervalidasi pada dataset operasional memiliki
# panjang total 15-19 digit: prefix 888984 + 9-13 digit berikutnya.
# Boundary digit kiri/kanan mencegah substring seperti "8889844" yang
# sebenarnya hanya potongan dari nomor produk/reference lain ikut terbaca VA.
MANDIRIVA_VA_REGEX = r"(?<!\d)(888984\d{9,13})(?!\d)"

# Prefix 888984 yang menempel di tengah rangkaian digit lain adalah collision,
# bukan transaksi MANDIRIVA. Collision seperti ini dikeluarkan dari scope bank
# sebelum matching dan tidak dihitung sebagai Invalid VA / Issue Bank.
MANDIRIVA_NUMERIC_PREFIX_COLLISION_REGEX = r"(?:(?<=\d)888984|888984(?=\d))"


def extract_mandiriva_false_prefix_full_number(value):
    """
    Ambil token angka UTUH pada raw Remarks yang mengandung substring 888984
    tetapi gagal menjadi VA MANDIRIVA valid.

    Contoh:
        UBP...888981008889844... -> 888981008889844

    Tujuannya murni audit/display. Nilai ini TIDAK pernah dipakai sebagai VA
    dan tidak ikut matching MANDIRIVA. Bila ada lebih dari satu token kandidat,
    seluruh kandidat unik ditampilkan dipisahkan ` | ` agar tidak ada informasi
    raw yang hilang.
    """
    if value is None or pd.isna(value):
        return None

    tokens = re.findall(r"\d+", str(value))
    candidates = []

    for token in tokens:
        if MANDIRIVA_PREFIX in token and token not in candidates:
            candidates.append(token)

    if not candidates:
        return None

    return " | ".join(candidates)


def extract_mandiriva_va_series(series):
    """
    Ekstrak full VA MANDIRIVA yang valid.

    Rule:
        - prefix 888984,
        - total panjang 15-19 digit,
        - bukan substring dari rangkaian digit yang lebih panjang.

    Nominal transaksi tidak memengaruhi validitas VA.
    """

    result = (
        series.astype("string")
        .str.extract(
            MANDIRIVA_VA_REGEX,
            expand=False
        )
    )

    return result.where(
        result.notna(),
        None
    )


def classify_mandiriva_va_series(series):

    result = pd.Series(
        "INVALID VA",
        index=series.index,
        dtype="object"
    )

    mask_mandiriva = (
        series.astype("string")
        .str.fullmatch(
            r"888984\d{9,13}",
            na=False
        )
    )

    result.loc[mask_mandiriva] = "MANDIRIVA"

    return result


def parse_mandiriva_datetime(series):
    """
    Parser tanggal mutasi Mandiri.

    Format sampel:
        18 August 2026 01:29:26
    """

    if pd.api.types.is_datetime64_any_dtype(series):

        return pd.to_datetime(
            series,
            errors="coerce"
        )

    text = (
        series.astype("string")
        .str.strip()
    )

    parsed = pd.to_datetime(
        text,
        format="%d %B %Y %H:%M:%S",
        errors="coerce"
    )

    # Fallback apabila format export berubah.
    mask_fallback = parsed.isna()

    if mask_fallback.any():

        parsed_fallback = pd.to_datetime(
            text[mask_fallback],
            errors="coerce",
            dayfirst=True
        )

        parsed.loc[mask_fallback] = (
            parsed_fallback
        )

    return parsed


def build_mandiriva_search_dates(recon_dates):
    """
    Window pencarian MANDIRIVA: D-1 / D / D+1.
    Weekend/libur tidak mengubah window.
    """

    search_dates = set()

    for recon_date in recon_dates:

        date_value = pd.to_datetime(
            recon_date
        ).date()

        search_dates.add(
            date_value - timedelta(days=1)
        )

        search_dates.add(
            date_value
        )

        search_dates.add(
            date_value + timedelta(days=1)
        )

    return search_dates


def prepare_mandiriva_bank_dataframe(
    uploaded_file,
    recon_dates,
    source_bank="MANDIRIVA"
):
    """
    Load dan normalisasi mutasi MANDIRIVA.

    Hanya transaksi yang:
        - berada pada window D-1 / D / D+1
        - Credit Amount > 0
        - berada dalam scope prefix 888984

    Mutasi produk Mandiri lain di rekening yang sama tidak dianggap
    Invalid VA karena memang bukan scope MANDIRIVA 888984.
    """

    df = read_uploaded_file(
        uploaded_file
    )

    col_credit = find_column(
        df,
        [
            "Credit Amount",
            "CREDIT AMOUNT",
            "credit amount",
            "CreditAmount",
            "CREDIT_AMOUNT",
            "credit_amount",
            "CREDIT",
            "Credit",
            "credit",
            "KREDIT",
            "kredit"
        ]
    )

    col_desc = find_column(
        df,
        [
            "Remarks",
            "REMARKS",
            "remarks",
            "AdditionalDesc",
            "ADDITIONALDESC",
            "additionaldesc",
            "DESCRIPTION",
            "Description",
            "description",
            "KETERANGAN",
            "keterangan"
        ]
    )

    col_date = find_column(
        df,
        [
            "PostDate",
            "POSTDATE",
            "postdate",
            "Post Date",
            "POST DATE",
            "post date",
            "POST_DATE",
            "post_date",
            "TANGGAL",
            "tanggal"
        ]
    )

    df = df.copy()

    # --------------------------------------------------------
    # DATE
    # --------------------------------------------------------

    df["_TANGGAL_DT"] = (
        parse_mandiriva_datetime(
            df[col_date]
        )
    )

    df["_TANGGAL_ONLY_DATE"] = (
        df["_TANGGAL_DT"]
        .dt.date
    )

    # --------------------------------------------------------
    # CREDIT
    # --------------------------------------------------------

    df["_CREDIT_NUM"] = (
        clean_numeric(
            df[col_credit]
        )
    )

    # --------------------------------------------------------
    # SEARCH WINDOW
    # --------------------------------------------------------

    search_dates = (
        build_mandiriva_search_dates(
            recon_dates
        )
    )

    df = df[
        df["_TANGGAL_ONLY_DATE"]
        .isin(search_dates)
    ].copy()

    # --------------------------------------------------------
    # HANYA UANG MASUK
    # --------------------------------------------------------

    df = df[
        df["_CREDIT_NUM"] > 0
    ].copy()

    # --------------------------------------------------------
    # SCOPE MANDIRIVA + GUARD FALSE PREFIX COLLISION
    # --------------------------------------------------------
    # Jangan cukup memakai `contains("888984")`, karena pada mutasi Mandiri
    # prefix tersebut dapat muncul sebagai substring dari nomor/reference lain.
    # Contoh temuan operasional: rangkaian digit yang berakhir `...8889844`
    # sebelumnya salah dibaca sebagai VA `8889844`.
    #
    # Rule scope:
    # - full VA 15-19 digit -> transaksi MANDIRIVA valid,
    # - prefix 888984 yang menempel pada digit lain tanpa full VA -> collision
    #   dan dikeluarkan dari scope,
    # - prefix standalone yang bukan collision tetap dipertahankan agar format
    #   malformed yang benar-benar berada di scope masih dapat terlihat Invalid VA.

    desc_text = (
        df[col_desc]
        .astype("string")
        .fillna("")
    )

    extracted_va = extract_mandiriva_va_series(
        desc_text
    )

    contains_prefix_mask = (
        desc_text.str.contains(
            MANDIRIVA_PREFIX,
            regex=False,
            na=False
        )
    )

    numeric_collision_mask = (
        extracted_va.isna()
        & desc_text.str.contains(
            MANDIRIVA_NUMERIC_PREFIX_COLLISION_REGEX,
            regex=True,
            na=False
        )
    )

    scope_mask = (
        contains_prefix_mask
        & ~numeric_collision_mask
    )

    # --------------------------------------------------------
    # FALSE PREFIX / OUT-OF-SCOPE AUDIT BUCKET
    # --------------------------------------------------------
    # Collision tetap dikeluarkan dari pool matching MANDIRIVA supaya tidak
    # menghasilkan false Issue Bank / Invalid VA. Namun row TIDAK dibuang:
    # disimpan di attrs dan ditampilkan pada card/expander audit terpisah.
    # Nomor yang ditampilkan adalah full numeric token dari raw Remarks, bukan
    # potongan pendek seperti `8889844`.

    df_false_prefix = df.loc[numeric_collision_mask].copy()

    if not df_false_prefix.empty:
        df_false_prefix["FALSE_PREFIX_FULL_NUMBER"] = (
            df_false_prefix[col_desc].apply(
                extract_mandiriva_false_prefix_full_number
            )
        )
        df_false_prefix["RAW_REMARKS"] = (
            df_false_prefix[col_desc].astype(str)
        )
        df_false_prefix["STATUS_MATCH"] = (
            "FALSE_PREFIX_COLLISION - MANDIRIVA"
        )
        df_false_prefix["FALSE_PREFIX_REASON"] = (
            "Mengandung substring 888984 tetapi tidak membentuk full VA "
            "MANDIRIVA valid 15-19 digit. Dikeluarkan dari matching dan "
            "tetap ditampilkan untuk audit."
        )
        df_false_prefix["SOURCE_BANK"] = source_bank
        df_false_prefix["_BANK_TYPE"] = "MANDIRIVA_FALSE_PREFIX"

    df = df.loc[scope_mask].copy()

    # --------------------------------------------------------
    # VA
    # --------------------------------------------------------

    # Re-extract setelah filter agar index/series tetap konsisten.
    df["KODE_VA"] = (
        extract_mandiriva_va_series(
            df[col_desc]
        )
    )

    df["JENIS_VA"] = (
        classify_mandiriva_va_series(
            df["KODE_VA"]
        )
    )

    # --------------------------------------------------------
    # BANK TYPE / SOURCE / DESCRIPTION
    # --------------------------------------------------------

    df["_BANK_TYPE"] = "MANDIRIVA"
    df["SOURCE_BANK"] = source_bank

    df["_DESC_VALUE"] = (
        df[col_desc]
        .astype(str)
    )

    # Data quality bucket sengaja disimpan di attrs agar signature fungsi dan
    # seluruh core matching existing tidak berubah. Main flow mengambilnya
    # sebelum concat dataframe bank.
    df.attrs["mandiriva_false_prefix"] = df_false_prefix.reset_index(drop=True)

    return df


def get_mandiriva_date_relation(
    int_row,
    bank_row
):
    """
    Label relasi tanggal pasangan MANDIRIVA.
    """

    try:

        fmss_date = pd.to_datetime(
            int_row.get("_TANGGAL_DT")
        ).date()

        bank_date = pd.to_datetime(
            bank_row.get("_TANGGAL_DT")
        ).date()

        delta_days = (
            bank_date - fmss_date
        ).days

    except Exception:

        return "UNKNOWN"

    if delta_days == -1:
        return "H-1 RETRY"

    if delta_days == 0:
        return "SAME DAY"

    if delta_days == 1:
        return "H+1 CUTOFF"

    return "OUTSIDE WINDOW"


def mandiriva_time_difference_seconds(
    int_row,
    bank_row
):

    fmss_dt = pd.to_datetime(
        int_row.get("_TANGGAL_DT"),
        errors="coerce"
    )

    bank_dt = pd.to_datetime(
        bank_row.get("_TANGGAL_DT"),
        errors="coerce"
    )

    if pd.isna(fmss_dt) or pd.isna(bank_dt):
        return None

    return (
        bank_dt - fmss_dt
    ).total_seconds()


def _mandiriva_alignment(
    fmss_items,
    bank_items
):
    """
    Chronological sequence alignment untuk duplicate key.

    Objective:
        1. Maksimalkan jumlah pasangan.
        2. Dari jumlah pasangan maksimum, minimalkan total selisih waktu absolut.
        3. Urutan waktu dipertahankan agar transaksi tidak saling silang.

    Tidak membutuhkan scipy / dependency tambahan.
    """

    m = len(fmss_items)
    n = len(bank_items)

    if m == 0 or n == 0:
        return []

    # dp[i][j] = (jumlah_match, total_cost_seconds, path)
    # path berisi tuple posisi (fmss_pos, bank_pos).
    dp = [
        [None for _ in range(n + 1)]
        for _ in range(m + 1)
    ]

    dp[0][0] = (0, 0.0, [])

    for i in range(m + 1):

        for j in range(n + 1):

            current = dp[i][j]

            if current is None:
                continue

            current_matches, current_cost, current_path = current

            # ------------------------------------------------
            # SKIP FMSS
            # ------------------------------------------------

            if i < m:

                candidate = (
                    current_matches,
                    current_cost,
                    current_path
                )

                existing = dp[i + 1][j]

                if (
                    existing is None
                    or candidate[0] > existing[0]
                    or (
                        candidate[0] == existing[0]
                        and candidate[1] < existing[1]
                    )
                ):

                    dp[i + 1][j] = candidate

            # ------------------------------------------------
            # SKIP BANK
            # ------------------------------------------------

            if j < n:

                candidate = (
                    current_matches,
                    current_cost,
                    current_path
                )

                existing = dp[i][j + 1]

                if (
                    existing is None
                    or candidate[0] > existing[0]
                    or (
                        candidate[0] == existing[0]
                        and candidate[1] < existing[1]
                    )
                ):

                    dp[i][j + 1] = candidate

            # ------------------------------------------------
            # MATCH
            # ------------------------------------------------

            if i < m and j < n:

                fmss_dt = fmss_items[i][1]
                bank_dt = bank_items[j][1]

                if (
                    pd.isna(fmss_dt)
                    or pd.isna(bank_dt)
                ):

                    pair_cost = 10 ** 12

                else:

                    pair_cost = abs(
                        (
                            bank_dt
                            - fmss_dt
                        ).total_seconds()
                    )

                candidate = (
                    current_matches + 1,
                    current_cost + pair_cost,
                    current_path + [
                        (i, j)
                    ]
                )

                existing = dp[i + 1][j + 1]

                if (
                    existing is None
                    or candidate[0] > existing[0]
                    or (
                        candidate[0] == existing[0]
                        and candidate[1] < existing[1]
                    )
                ):

                    dp[i + 1][j + 1] = candidate

    result = dp[m][n]

    if result is None:
        return []

    return result[2]


def _mandiriva_group_is_ambiguous(
    fmss_items,
    bank_items,
    alignment
):
    """
    Ambiguous hanya jika timestamp benar-benar tidak memberi pembeda.

    Guardrail dibuat konservatif tanpa threshold waktu bisnis yang di-hardcode:
        - timestamp duplicate identik pada key yang sama; atau
        - satu FMSS mempunyai dua kandidat bank dengan jarak waktu identik.

    Jika tidak terjadi kondisi tersebut, chronological alignment digunakan.
    """

    if not alignment:
        return False

    fmss_times = [
        item[1]
        for item in fmss_items
    ]

    bank_times = [
        item[1]
        for item in bank_items
    ]

    valid_fmss_times = [
        value
        for value in fmss_times
        if not pd.isna(value)
    ]

    valid_bank_times = [
        value
        for value in bank_times
        if not pd.isna(value)
    ]

    if len(valid_fmss_times) != len(set(valid_fmss_times)):
        return True

    if len(valid_bank_times) != len(set(valid_bank_times)):
        return True

    for fmss_pos, bank_pos in alignment:

        fmss_dt = fmss_items[fmss_pos][1]
        selected_bank_dt = bank_items[bank_pos][1]

        if pd.isna(fmss_dt) or pd.isna(selected_bank_dt):
            continue

        selected_distance = abs(
            (
                selected_bank_dt
                - fmss_dt
            ).total_seconds()
        )

        equal_distance_count = 0

        for _, candidate_bank_dt, _ in bank_items:

            if pd.isna(candidate_bank_dt):
                continue

            candidate_distance = abs(
                (
                    candidate_bank_dt
                    - fmss_dt
                ).total_seconds()
            )

            if abs(
                candidate_distance
                - selected_distance
            ) < 0.000001:

                equal_distance_count += 1

        if equal_distance_count > 1:
            return True

    return False


def fast_match_mandiriva(
    df_int_valid,
    df_bank_valid,
    recon_dates
):
    """
    MANDIRIVA Option C - Tiered Confidence Matching.

    Tahap 1:
        VA + EXPECTED_BANK yang hanya muncul 1x di FMSS dan 1x di Bank
        -> MATCHED HIGH CONFIDENCE.

    Tahap 2:
        Duplicate VA + nominal
        -> chronological sequence alignment berdasarkan timestamp.

    Matching selalu 1-to-1.

    EXPECTED_BANK untuk MANDIRIVA sudah dihitung sebagai:
        NOMINAL_ASLI + Rp1.000
    sebelum fungsi ini dipanggil.
    """

    bank_records = (
        df_bank_valid
        .to_dict("records")
    )

    int_records = (
        df_int_valid
        .to_dict("records")
    )

    matched_bank_indexes = set()
    matched_int_indexes = set()

    blocked_bank_indexes = set()
    blocked_int_indexes = set()

    matched = []
    unmatched_internal = []

    # ========================================================
    # BUILD KEY INDEX
    # ========================================================

    fmss_index = defaultdict(list)
    bank_index = defaultdict(list)

    for int_idx, int_row in enumerate(
        int_records
    ):

        key = (
            str(int_row.get("KODE_VA")),
            float(int_row.get("EXPECTED_BANK", 0))
        )

        fmss_index[key].append(
            int_idx
        )

    for bank_idx, bank_row in enumerate(
        bank_records
    ):

        key = (
            str(bank_row.get("KODE_VA")),
            float(bank_row.get("_CREDIT_NUM", 0))
        )

        bank_index[key].append(
            bank_idx
        )

    # ========================================================
    # HELPER: SAVE MATCH
    # ========================================================

    def save_match(
        int_idx,
        bank_idx,
        match_method,
        match_confidence
    ):

        int_row = int_records[
            int_idx
        ]

        bank_row = bank_records[
            bank_idx
        ]

        record = int_row.copy()

        record["MATCH_MUTASI_KREDIT"] = (
            bank_row.get(
                "_CREDIT_NUM",
                0
            )
        )

        record["MATCH_DESK_TRAN"] = (
            bank_row.get(
                "_DESC_VALUE",
                ""
            )
        )

        record["SOURCE_BANK"] = (
            bank_row.get(
                "SOURCE_BANK",
                "MANDIRIVA"
            )
        )

        record["BANK_TYPE"] = (
            bank_row.get(
                "_BANK_TYPE",
                "MANDIRIVA"
            )
        )

        record["MATCH_METHOD"] = (
            match_method
        )

        record["MATCH_CONFIDENCE"] = (
            match_confidence
        )

        record["DATE_RELATION"] = (
            get_mandiriva_date_relation(
                int_row,
                bank_row
            )
        )

        time_difference_seconds = (
            mandiriva_time_difference_seconds(
                int_row,
                bank_row
            )
        )

        record["TIME_DIFFERENCE_SECONDS"] = (
            time_difference_seconds
        )

        if time_difference_seconds is None:

            record["TIME_DIFFERENCE_MINUTES"] = None

        else:

            record["TIME_DIFFERENCE_MINUTES"] = (
                time_difference_seconds / 60
            )

        record["BANK_MATCH_DATETIME"] = (
            bank_row.get(
                "_TANGGAL_DT"
            )
        )

        record["STATUS_MATCH"] = "MATCHED"

        matched.append(
            record
        )

        matched_int_indexes.add(
            int_idx
        )

        matched_bank_indexes.add(
            bank_idx
        )

    # ========================================================
    # TAHAP 1 - UNIQUE EXACT
    # ========================================================

    all_keys = set(
        fmss_index.keys()
    )

    for key in all_keys:

        fmss_candidates = (
            fmss_index.get(
                key,
                []
            )
        )

        bank_candidates = (
            bank_index.get(
                key,
                []
            )
        )

        if (
            len(fmss_candidates) == 1
            and len(bank_candidates) == 1
        ):

            save_match(
                fmss_candidates[0],
                bank_candidates[0],
                "VA_NOMINAL_UNIQUE",
                "HIGH"
            )

    # ========================================================
    # TAHAP 2 - DUPLICATE / TIME RESOLUTION
    # ========================================================

    remaining_keys = set()

    for int_idx, int_row in enumerate(
        int_records
    ):

        if int_idx in matched_int_indexes:
            continue

        key = (
            str(int_row.get("KODE_VA")),
            float(int_row.get("EXPECTED_BANK", 0))
        )

        remaining_keys.add(
            key
        )

    for key in remaining_keys:

        fmss_candidates = [
            idx
            for idx in fmss_index.get(
                key,
                []
            )
            if idx not in matched_int_indexes
        ]

        bank_candidates = [
            idx
            for idx in bank_index.get(
                key,
                []
            )
            if idx not in matched_bank_indexes
        ]

        if not fmss_candidates:
            continue

        if not bank_candidates:
            continue

        fmss_items = []

        for int_idx in fmss_candidates:

            int_dt = pd.to_datetime(
                int_records[int_idx].get(
                    "_TANGGAL_DT"
                ),
                errors="coerce"
            )

            fmss_items.append(
                (
                    int_idx,
                    int_dt,
                    int_records[int_idx]
                )
            )

        bank_items = []

        for bank_idx in bank_candidates:

            bank_dt = pd.to_datetime(
                bank_records[bank_idx].get(
                    "_TANGGAL_DT"
                ),
                errors="coerce"
            )

            bank_items.append(
                (
                    bank_idx,
                    bank_dt,
                    bank_records[bank_idx]
                )
            )

        fmss_items.sort(
            key=lambda item: (
                pd.Timestamp.max
                if pd.isna(item[1])
                else item[1],
                item[0]
            )
        )

        bank_items.sort(
            key=lambda item: (
                pd.Timestamp.max
                if pd.isna(item[1])
                else item[1],
                item[0]
            )
        )

        alignment = (
            _mandiriva_alignment(
                fmss_items,
                bank_items
            )
        )

        if not alignment:
            continue

        is_ambiguous = (
            _mandiriva_group_is_ambiguous(
                fmss_items,
                bank_items,
                alignment
            )
        )

        if is_ambiguous:

            for fmss_pos, bank_pos in alignment:

                int_idx = fmss_items[
                    fmss_pos
                ][0]

                bank_idx = bank_items[
                    bank_pos
                ][0]

                blocked_int_indexes.add(
                    int_idx
                )

                blocked_bank_indexes.add(
                    bank_idx
                )

            continue

        for fmss_pos, bank_pos in alignment:

            int_idx = fmss_items[
                fmss_pos
            ][0]

            bank_idx = bank_items[
                bank_pos
            ][0]

            save_match(
                int_idx,
                bank_idx,
                "TIME_RESOLVED",
                "HIGH"
            )

    # ========================================================
    # FMSS YANG BELUM MATCH
    # ========================================================

    for int_idx, int_row in enumerate(
        int_records
    ):

        if int_idx in matched_int_indexes:
            continue

        record = int_row.copy()

        if int_idx in blocked_int_indexes:

            record["STATUS_MATCH"] = (
                "AMBIGUOUS_MATCH - MANDIRIVA"
            )

            record["MATCH_METHOD"] = (
                "TIME_AMBIGUOUS"
            )

            record["MATCH_CONFIDENCE"] = (
                "LOW"
            )

        else:

            record["STATUS_MATCH"] = (
                "FMSS_ONLY"
            )

            record["MATCH_METHOD"] = (
                "NO_MATCH"
            )

            record["MATCH_CONFIDENCE"] = (
                "NONE"
            )

        unmatched_internal.append(
            record
        )

    # ========================================================
    # ISSUE BANK / H-1 CARRYOVER REVIEW - MANDIRIVA
    # ========================================================
    #
    # IMPORTANT - conservative evidence rule:
    # - Bank D-1 / D+1 tetap hanya search pool dan tidak menjadi issue D.
    # - Untuk unmatched Bank pada tanggal target D, FMSS D saja TIDAK cukup
    #   untuk membuktikan bahwa row tersebut adalah current-day Issue Bank.
    # - Data historis membuktikan carry-over H-1 Mandiri dapat muncul tidak
    #   hanya dini hari, bahkan dapat muncul jauh setelah pukul 03:00.
    # - Karena uploader FMSS existing hanya memberikan bukti target D, seluruh
    #   unmatched Bank D dikarantina sebagai POTENTIAL H-1 / NEED VERIFICATION.
    # - Row tetap ditampilkan kepada PIC dan diekspor untuk audit, tetapi tidak
    #   dihitung sebagai confirmed Issue Bank sampai ada bukti tambahan.
    #
    # Core matching VA + nominal + chronological duplicate resolution di atas
    # TIDAK berubah. Perubahan hanya pada klasifikasi unmatched bank.
    # ========================================================

    unmatched_bank = []

    target_dates = {
        pd.to_datetime(d).date()
        for d in recon_dates
    }

    for bank_idx, bank_row in enumerate(
        bank_records
    ):

        if bank_idx in matched_bank_indexes:
            continue

        if bank_idx in blocked_bank_indexes:
            continue

        bank_datetime = pd.to_datetime(
            bank_row.get(
                "_TANGGAL_DT"
            ),
            errors="coerce"
        )

        if pd.isna(bank_datetime):
            continue

        bank_date = (
            bank_datetime.date()
        )

        # D-1 / D+1 hanya search pool untuk FMSS tanggal target.
        if bank_date not in target_dates:
            continue

        record = bank_row.copy()

        record["STATUS_MATCH"] = (
            "POTENTIAL H-1 CARRYOVER - MANDIRIVA"
        )

        record["MATCH_METHOD"] = (
            "BANK_UNMATCHED_TARGET_DATE_FMSS_D_MINUS_1_NOT_AVAILABLE"
        )

        record["MATCH_CONFIDENCE"] = (
            "UNVERIFIED"
        )

        bank_credit = float(
            record.get(
                "_CREDIT_NUM",
                0
            )
            or 0
        )

        # Estimasi nominal FMSS hanya untuk kebutuhan audit/export.
        if bank_credit > MANDIRIVA_FEE:
            record["EXPECTED_FMSS_NOMINAL"] = (
                bank_credit - MANDIRIVA_FEE
            )
            record["BANK_ONLY_NOTE"] = (
                "POTENTIAL_H1_CARRYOVER_NEEDS_FMSS_D_MINUS_1"
            )
        else:
            record["EXPECTED_FMSS_NOMINAL"] = None
            record["BANK_ONLY_NOTE"] = (
                "CREDIT_LE_FEE_REVIEW_POTENTIAL_H1"
            )

        record["UNVERIFIED_REASON"] = (
            "Tidak memiliki pasangan pada FMSS tanggal target. "
            "FMSS H-1 tidak tersedia pada proses ini, sehingga transaksi "
            "belum aman dinyatakan sebagai confirmed Issue Bank."
        )

        unmatched_bank.append(
            record
        )

    # ========================================================
    # DATAFRAME
    # ========================================================

    df_matched = pd.DataFrame(
        matched
    )

    df_selisih_int = pd.DataFrame(
        unmatched_internal
    )

    df_selisih_bnk = pd.DataFrame(
        unmatched_bank
    )

    return (
        df_matched,
        df_selisih_int,
        df_selisih_bnk
    )


# ============================================================
# MANDIRIVA H0 FRESHNESS / TRUSTED WINDOW LAYER
# ============================================================
# Layer ini berjalan SETELAH fast_match_mandiriva selesai.
# Core matching MANDIRIVA tidak diubah.
#
# Tujuan:
# - H0 sering memiliki snapshot FMSS dan mutasi Mandiri yang berbeda waktu.
# - FMSS yang lebih fresh dapat menghasilkan false Issue FMSS karena bank
#   belum sempat tercakup dalam file mutasi yang sudah lebih dahulu dibuat.
# - Unmatched FMSS yang berada di luar trusted window diklasifikasikan sebagai
#   PENDING_BANK_UPDATE - MANDIRIVA, bukan confirmed Issue FMSS.
#
# Safety window diturunkan dari lag transaksi yang SUDAH matched pada hari itu.
# Jika sampel matched tidak cukup, fallback konservatif = 120 detik.
# ============================================================

MANDIRIVA_H0_MIN_SAFETY_SECONDS = 120
MANDIRIVA_H0_MAX_SAFETY_SECONDS = 300
MANDIRIVA_H0_MAX_LAG_SAMPLE_SECONDS = 900
MANDIRIVA_H0_LAG_EXTRA_BUFFER_SECONDS = 15


def extract_h0_snapshot_datetime_from_filename(filename):
    """
    Ambil waktu snapshot/export dari nama file.

    Mendukung format compact yang sudah dipakai BNIVA/Mandiri:
        ..._20260925163947.csv

    dan format export FMSS:
        ..._2026-09-25_16-48-35.csv

    Return pd.NaT jika timestamp tidak dapat dibaca.
    """

    compact_value = extract_snapshot_datetime_from_filename(
        filename
    )

    if pd.notna(compact_value):
        return pd.Timestamp(compact_value)

    if filename is None:
        return pd.NaT

    text_value = str(filename)

    matches = list(
        re.finditer(
            r"(20\d{2})[-_](\d{2})[-_](\d{2})[T_ -](\d{2})[-:](\d{2})[-:](\d{2})",
            text_value
        )
    )

    if not matches:
        return pd.NaT

    match = matches[-1]

    try:
        return pd.Timestamp(
            datetime(
                int(match.group(1)),
                int(match.group(2)),
                int(match.group(3)),
                int(match.group(4)),
                int(match.group(5)),
                int(match.group(6))
            )
        )
    except Exception:
        return pd.NaT


def _safe_max_datetime(df, column_name):
    """
    Fallback timestamp dari data ketika nama file tidak memuat waktu export.
    Nilai ini dipakai hanya sebagai estimasi coverage, bukan mengubah data asli.
    """

    if (
        df is None
        or df.empty
        or column_name not in df.columns
    ):
        return pd.NaT

    values = pd.to_datetime(
        df[column_name],
        errors="coerce"
    )

    if values.notna().any():
        return values.max()

    return pd.NaT


def apply_mandiriva_h0_freshness_guard(
    df_matched,
    df_selisih_int,
    df_int_valid,
    df_bank_valid,
    fmss_filename,
    bank_filename,
    recon_dates,
    recon_mode
):
    """
    Pisahkan false Issue FMSS MANDIRIVA akibat perbedaan freshness snapshot H0.

    Rule:
    1. Hanya aktif ketika mode rekonsiliasi = H0.
    2. Core matching harus sudah selesai terlebih dahulu.
    3. Estimasi safety window menggunakan transaksi matched SAME DAY:
           max(120 detik, P95 lag + 15 detik), cap 300 detik.
    4. Trusted FMSS End:
           BANK_SNAPSHOT - SAFETY_WINDOW
    5. Hanya row STATUS_MATCH == FMSS_ONLY dan timestamp FMSS > Trusted End
       yang dipindahkan menjadi PENDING_BANK_UPDATE - MANDIRIVA.
    6. AMBIGUOUS_MATCH atau issue yang terjadi di dalam trusted window TIDAK
       disembunyikan dan tetap berada di Issue FMSS.

    Return:
        df_issue_fmss_final,
        df_pending_bank_update,
        metadata
    """

    empty_pending = pd.DataFrame()

    meta = {
        "active": False,
        "fmss_snapshot": pd.NaT,
        "bank_snapshot": pd.NaT,
        "trusted_fmss_end": pd.NaT,
        "safety_window_seconds": None,
        "observed_lag_median_seconds": None,
        "observed_lag_p95_seconds": None,
        "lag_sample_count": 0,
        "snapshot_gap_seconds": None,
        "fmss_snapshot_source": "",
        "bank_snapshot_source": ""
    }

    if recon_mode != "H0":
        return df_selisih_int, empty_pending, meta

    normalized_dates = []

    for value in recon_dates or []:
        try:
            normalized_dates.append(
                pd.to_datetime(value).date()
            )
        except Exception:
            pass

    normalized_dates = sorted(
        set(normalized_dates)
    )

    if len(normalized_dates) != 1:
        return df_selisih_int, empty_pending, meta

    if df_selisih_int is None or df_selisih_int.empty:
        return df_selisih_int, empty_pending, meta

    # --------------------------------------------------------
    # SNAPSHOT FMSS
    # --------------------------------------------------------

    fmss_snapshot = (
        extract_h0_snapshot_datetime_from_filename(
            fmss_filename
        )
    )

    fmss_snapshot_source = "FILENAME"

    if pd.isna(fmss_snapshot):
        fmss_snapshot = _safe_max_datetime(
            df_int_valid,
            "_TANGGAL_DT"
        )
        fmss_snapshot_source = "DATA_MAX_ESTIMATE"

    # --------------------------------------------------------
    # SNAPSHOT BANK
    # --------------------------------------------------------

    bank_snapshot = (
        extract_h0_snapshot_datetime_from_filename(
            bank_filename
        )
    )

    bank_snapshot_source = "FILENAME"

    if pd.isna(bank_snapshot):
        bank_snapshot = _safe_max_datetime(
            df_bank_valid,
            "_TANGGAL_DT"
        )
        bank_snapshot_source = "DATA_MAX_ESTIMATE"

    if pd.isna(bank_snapshot):
        # Tanpa estimasi coverage bank, jangan mengubah classification.
        return df_selisih_int, empty_pending, meta

    # --------------------------------------------------------
    # OBSERVED MANDIRI POSTING LAG DARI MATCHED ROW
    # --------------------------------------------------------

    lag_values = pd.Series(dtype="float64")

    if (
        df_matched is not None
        and not df_matched.empty
        and "TIME_DIFFERENCE_SECONDS" in df_matched.columns
    ):

        lag_numeric = pd.to_numeric(
            df_matched["TIME_DIFFERENCE_SECONDS"],
            errors="coerce"
        )

        lag_mask = (
            lag_numeric.notna()
            & lag_numeric.ge(0)
            & lag_numeric.le(
                MANDIRIVA_H0_MAX_LAG_SAMPLE_SECONDS
            )
        )

        if "DATE_RELATION" in df_matched.columns:
            lag_mask = (
                lag_mask
                & df_matched["DATE_RELATION"]
                .astype(str)
                .eq("SAME DAY")
            )

        lag_values = (
            lag_numeric.loc[lag_mask]
            .astype(float)
        )

    lag_sample_count = int(
        len(lag_values)
    )

    lag_median = None
    lag_p95 = None

    if lag_sample_count > 0:
        lag_median = float(
            lag_values.median()
        )
        lag_p95 = float(
            lag_values.quantile(0.95)
        )

    # Minimal 120 detik menjaga H0 dari lag normal Mandiri walau sampel sedikit.
    safety_window_seconds = (
        MANDIRIVA_H0_MIN_SAFETY_SECONDS
    )

    if lag_sample_count >= 10 and lag_p95 is not None:
        dynamic_window = int(
            round(
                lag_p95
                + MANDIRIVA_H0_LAG_EXTRA_BUFFER_SECONDS
            )
        )

        safety_window_seconds = max(
            MANDIRIVA_H0_MIN_SAFETY_SECONDS,
            dynamic_window
        )

    safety_window_seconds = min(
        MANDIRIVA_H0_MAX_SAFETY_SECONDS,
        safety_window_seconds
    )

    trusted_fmss_end = (
        pd.Timestamp(bank_snapshot)
        - pd.Timedelta(
            seconds=safety_window_seconds
        )
    )

    # --------------------------------------------------------
    # PENDING CLASSIFICATION
    # --------------------------------------------------------

    fmss_time = pd.to_datetime(
        df_selisih_int.get(
            "_TANGGAL_DT",
            pd.Series(pd.NaT, index=df_selisih_int.index)
        ),
        errors="coerce"
    )

    if "STATUS_MATCH" in df_selisih_int.columns:
        status_text = (
            df_selisih_int["STATUS_MATCH"]
            .astype(str)
        )
    else:
        status_text = pd.Series(
            "FMSS_ONLY",
            index=df_selisih_int.index
        )

    pending_mask = (
        status_text.eq("FMSS_ONLY")
        & fmss_time.notna()
        & fmss_time.gt(trusted_fmss_end)
    )

    df_pending = (
        df_selisih_int.loc[pending_mask]
        .copy()
    )

    df_issue_final = (
        df_selisih_int.loc[~pending_mask]
        .copy()
    )

    if not df_pending.empty:

        df_pending["STATUS_MATCH"] = (
            "PENDING_BANK_UPDATE - MANDIRIVA"
        )

        df_pending["MATCH_METHOD"] = (
            "H0_FRESHNESS_GUARD"
        )

        df_pending["MATCH_CONFIDENCE"] = (
            "PENDING_COVERAGE"
        )

        df_pending["MANDIRIVA_BANK_SNAPSHOT"] = (
            pd.Timestamp(bank_snapshot)
        )

        df_pending["MANDIRIVA_FMSS_SNAPSHOT"] = (
            pd.Timestamp(fmss_snapshot)
            if pd.notna(fmss_snapshot)
            else pd.NaT
        )

        df_pending["MANDIRIVA_TRUSTED_FMSS_END"] = (
            trusted_fmss_end
        )

        df_pending["MANDIRIVA_SAFETY_WINDOW_SECONDS"] = (
            safety_window_seconds
        )

        df_pending["PENDING_REASON"] = (
            "FMSS berada di luar trusted window H0; "
            "snapshot bank belum cukup fresh untuk menyatakan FMSS_ONLY."
        )

    snapshot_gap_seconds = None

    if pd.notna(fmss_snapshot):
        snapshot_gap_seconds = float(
            (
                pd.Timestamp(fmss_snapshot)
                - pd.Timestamp(bank_snapshot)
            ).total_seconds()
        )

    meta = {
        "active": True,
        "fmss_snapshot": (
            pd.Timestamp(fmss_snapshot)
            if pd.notna(fmss_snapshot)
            else pd.NaT
        ),
        "bank_snapshot": pd.Timestamp(bank_snapshot),
        "trusted_fmss_end": trusted_fmss_end,
        "safety_window_seconds": int(safety_window_seconds),
        "observed_lag_median_seconds": lag_median,
        "observed_lag_p95_seconds": lag_p95,
        "lag_sample_count": lag_sample_count,
        "snapshot_gap_seconds": snapshot_gap_seconds,
        "fmss_snapshot_source": fmss_snapshot_source,
        "bank_snapshot_source": bank_snapshot_source
    }

    return (
        df_issue_final,
        df_pending,
        meta
    )


# ============================================================
# MANDIRIVA BANK-UNMATCHED REGIME CLASSIFIER
# ============================================================
# Post-classification layer only. Core fast_match_mandiriva() remains unchanged.
#
# Goal:
# - avoid putting every unmatched Bank D into Potential H-1,
# - elevate a bank-only transaction to confirmed/high-confidence Issue Bank
#   when surrounding matched transactions prove that Mandiri is in a normal
#   live-posting regime and FMSS coverage already extends well beyond it,
# - retain genuine settlement/backlog windows as Potential H-1,
# - keep uncertain cases visible as Need Verification.
# ============================================================

MANDIRIVA_REGIME_LOCAL_WINDOW_MINUTES = 5
MANDIRIVA_REGIME_MIN_LOCAL_MATCHES = 5
MANDIRIVA_REGIME_MIN_GLOBAL_LIVE_SAMPLES = 20
MANDIRIVA_REGIME_MAX_LIVE_SAMPLE_SECONDS = 900
MANDIRIVA_REGIME_LIVE_ABSOLUTE_MAX_SECONDS = 300
MANDIRIVA_REGIME_CARRYOVER_MIN_SECONDS = 600
MANDIRIVA_REGIME_LIVE_MULTIPLIER = 2.0
MANDIRIVA_REGIME_CARRYOVER_MULTIPLIER = 5.0
MANDIRIVA_REGIME_MIN_COVERAGE_SECONDS = 120
MANDIRIVA_REGIME_COVERAGE_EXTRA_SECONDS = 30


def classify_mandiriva_unmatched_bank_regime(
    df_matched,
    df_unmatched_bank,
    df_int_valid
):
    """
    Klasifikasi unmatched Bank MANDIRIVA menggunakan settlement regime yang
    dipelajari dari transaksi MATCHED pada file yang sama.

    HIGH CONFIDENCE ISSUE BANK:
        - minimum local matched sample tersedia,
        - local lag masih berada pada live regime,
        - global live regime mempunyai sample yang cukup,
        - coverage FMSS sudah melewati bank time + normal posting lag.

    POTENTIAL H-1 CARRYOVER:
        - local matched sample tersedia,
        - local median lag menunjukkan backlog/settlement yang jauh lebih lambat
          daripada live regime normal.

    NEED VERIFICATION:
        - bukti lokal tidak cukup kuat untuk kedua klasifikasi di atas.

    Fungsi ini TIDAK mengubah matching VA/nominal/timestamp; hanya mengubah
    klasifikasi row Bank yang sudah dinyatakan unmatched oleh fast_match_mandiriva().
    """

    if df_unmatched_bank is None or df_unmatched_bank.empty:
        empty = pd.DataFrame(
            columns=list(df_unmatched_bank.columns)
            if isinstance(df_unmatched_bank, pd.DataFrame)
            else []
        )
        return empty.copy(), empty.copy()

    unmatched = df_unmatched_bank.copy()

    if df_matched is None:
        df_matched = pd.DataFrame()

    matched = df_matched.copy()

    # --------------------------------------------------------
    # GLOBAL LIVE REGIME FROM ALREADY MATCHED TRANSACTIONS
    # --------------------------------------------------------

    matched_bank_dt = pd.to_datetime(
        matched.get(
            "BANK_MATCH_DATETIME",
            pd.Series(pd.NaT, index=matched.index)
        ),
        errors="coerce"
    )

    matched_lag = pd.to_numeric(
        matched.get(
            "TIME_DIFFERENCE_SECONDS",
            pd.Series(float("nan"), index=matched.index)
        ),
        errors="coerce"
    )

    same_day_mask = pd.Series(True, index=matched.index, dtype=bool)

    if "DATE_RELATION" in matched.columns:
        same_day_mask = (
            matched["DATE_RELATION"]
            .astype(str)
            .eq("SAME DAY")
        )

    global_live_mask = (
        same_day_mask
        & matched_bank_dt.notna()
        & matched_lag.notna()
        & matched_lag.ge(0)
        & matched_lag.le(MANDIRIVA_REGIME_MAX_LIVE_SAMPLE_SECONDS)
    )

    global_live_lags = matched_lag.loc[global_live_mask].astype(float)
    global_live_count = int(len(global_live_lags))

    global_live_median = (
        float(global_live_lags.median())
        if global_live_count > 0
        else None
    )

    global_live_p95 = (
        float(global_live_lags.quantile(0.95))
        if global_live_count > 0
        else None
    )

    # FMSS end-of-coverage. This is not treated as a bank snapshot; it is only
    # used to prove that FMSS had enough time to receive a current-day posting.
    fmss_end = pd.NaT

    if (
        df_int_valid is not None
        and not df_int_valid.empty
        and "_TANGGAL_DT" in df_int_valid.columns
    ):
        fmss_times = pd.to_datetime(
            df_int_valid["_TANGGAL_DT"],
            errors="coerce"
        ).dropna()

        if not fmss_times.empty:
            fmss_end = fmss_times.max()

    confirmed_records = []
    unverified_records = []

    local_window = pd.Timedelta(
        minutes=MANDIRIVA_REGIME_LOCAL_WINDOW_MINUTES
    )

    for _, source_row in unmatched.iterrows():

        record = source_row.copy()

        bank_dt = pd.to_datetime(
            record.get("_TANGGAL_DT"),
            errors="coerce"
        )

        local_lags = pd.Series(dtype="float64")

        if pd.notna(bank_dt) and not matched.empty:
            local_mask = (
                same_day_mask
                & matched_bank_dt.notna()
                & matched_bank_dt.ge(bank_dt - local_window)
                & matched_bank_dt.le(bank_dt + local_window)
                & matched_lag.notna()
                & matched_lag.ge(0)
            )

            local_lags = matched_lag.loc[local_mask].astype(float)

        local_count = int(len(local_lags))
        local_median = (
            float(local_lags.median())
            if local_count > 0
            else None
        )
        local_p95 = (
            float(local_lags.quantile(0.95))
            if local_count > 0
            else None
        )

        # Dynamic live ceiling follows the actual day, but is capped at five
        # minutes so a backlog window can never be promoted as "live".
        if global_live_p95 is not None:
            live_limit_seconds = min(
                MANDIRIVA_REGIME_LIVE_ABSOLUTE_MAX_SECONDS,
                max(
                    MANDIRIVA_REGIME_MIN_COVERAGE_SECONDS,
                    global_live_p95 * MANDIRIVA_REGIME_LIVE_MULTIPLIER
                )
            )
        else:
            live_limit_seconds = MANDIRIVA_REGIME_LIVE_ABSOLUTE_MAX_SECONDS

        if global_live_median is not None:
            carryover_limit_seconds = max(
                MANDIRIVA_REGIME_CARRYOVER_MIN_SECONDS,
                global_live_median * MANDIRIVA_REGIME_CARRYOVER_MULTIPLIER
            )
        else:
            carryover_limit_seconds = MANDIRIVA_REGIME_CARRYOVER_MIN_SECONDS

        coverage_wait_seconds = MANDIRIVA_REGIME_MIN_COVERAGE_SECONDS

        if global_live_p95 is not None:
            coverage_wait_seconds = max(
                MANDIRIVA_REGIME_MIN_COVERAGE_SECONDS,
                global_live_p95 + MANDIRIVA_REGIME_COVERAGE_EXTRA_SECONDS
            )

        coverage_ok = False

        if pd.notna(bank_dt) and pd.notna(fmss_end):
            coverage_ok = (
                pd.Timestamp(fmss_end)
                >= pd.Timestamp(bank_dt)
                + pd.Timedelta(seconds=coverage_wait_seconds)
            )

        local_live = (
            local_count >= MANDIRIVA_REGIME_MIN_LOCAL_MATCHES
            and local_median is not None
            and local_p95 is not None
            and local_median <= live_limit_seconds
            and local_p95 <= MANDIRIVA_REGIME_LIVE_ABSOLUTE_MAX_SECONDS
        )

        local_backlog = (
            local_count >= MANDIRIVA_REGIME_MIN_LOCAL_MATCHES
            and local_median is not None
            and local_median >= carryover_limit_seconds
        )

        # Audit metadata attached to every unmatched bank row.
        record["MANDIRI_LOCAL_MATCH_COUNT"] = local_count
        record["MANDIRI_LOCAL_LAG_MEDIAN_SECONDS"] = local_median
        record["MANDIRI_LOCAL_LAG_P95_SECONDS"] = local_p95
        record["MANDIRI_GLOBAL_LIVE_SAMPLE_COUNT"] = global_live_count
        record["MANDIRI_GLOBAL_LIVE_LAG_MEDIAN_SECONDS"] = global_live_median
        record["MANDIRI_GLOBAL_LIVE_LAG_P95_SECONDS"] = global_live_p95
        record["MANDIRI_FMSS_COVERAGE_END"] = fmss_end
        record["MANDIRI_REQUIRED_COVERAGE_SECONDS"] = coverage_wait_seconds

        if local_backlog:
            record["STATUS_MATCH"] = (
                "POTENTIAL H-1 CARRYOVER - MANDIRIVA"
            )
            record["MATCH_METHOD"] = (
                "LOCAL_SETTLEMENT_REGIME_BACKLOG"
            )
            record["MATCH_CONFIDENCE"] = "HIGH_H1_INDICATION"
            record["UNVERIFIED_REASON"] = (
                "Unmatched bank terjadi pada window settlement/backlog: "
                f"{local_count} matched transaksi di sekitar waktu bank memiliki "
                f"median lag {local_median:.1f} detik, jauh di atas live regime normal."
            )
            unverified_records.append(record)
            continue

        if (
            local_live
            and coverage_ok
            and global_live_count >= MANDIRIVA_REGIME_MIN_GLOBAL_LIVE_SAMPLES
        ):
            record["STATUS_MATCH"] = (
                "BANK_ONLY_HIGH_CONFIDENCE - MANDIRIVA"
            )
            record["MATCH_METHOD"] = (
                "LOCAL_LIVE_REGIME_NO_FMSS_PAIR"
            )
            record["MATCH_CONFIDENCE"] = "HIGH"
            record["UNVERIFIED_REASON"] = ""
            record["BANK_ONLY_NOTE"] = (
                "CURRENT_DAY_LIVE_REGIME_CONFIRMED"
            )
            confirmed_records.append(record)
            continue

        record["STATUS_MATCH"] = (
            "BANK_UNMATCHED_NEED_VERIFICATION - MANDIRIVA"
        )
        record["MATCH_METHOD"] = (
            "LOCAL_REGIME_INCONCLUSIVE"
        )
        record["MATCH_CONFIDENCE"] = "UNVERIFIED"
        record["UNVERIFIED_REASON"] = (
            "Bukti local settlement regime belum cukup untuk menyimpulkan "
            "current-day Issue Bank maupun H-1 carryover."
        )
        unverified_records.append(record)

    return (
        pd.DataFrame(confirmed_records),
        pd.DataFrame(unverified_records)
    )



# ============================================================
# BCAVA ENGINE - MULTI FORMAT / MULTI REPORT CUTOFF
# ============================================================
#
# PENTING:
# - Engine BRIVA, BNIVA, dan MANDIRIVA tidak diubah.
# - BCAVA menggunakan parser dan matching engine terpisah.
# - Prefix BCAVA: 15501
# - Fee BCAVA: Rp3.000
# - Report BCA boleh berbeda format antar hari.
# - Uploader bank BCAVA dapat menerima lebih dari satu file.
# - Scope transaksi ditentukan dari TANGGAL TRANSAKSI di setiap row,
#   bukan dari nama file.
# - Report D dan D+1 digabung untuk menangkap cutoff.
# - Jika report D+1 belum tersedia (H0 / upload belum lengkap), FMSS setelah
#   coverage bank terakhir TETAP dimunculkan pada area Issue FMSS existing agar
#   PIC sadar coverage belum lengkap. Secara internal row diberi status
#   PENDING_CUTOFF - BCAVA, sehingga saat report D+1 ditambahkan row dapat
#   otomatis berubah menjadi MATCHED atau FMSS_ONLY final.
# ============================================================

BCAVA_PREFIX = "15501"
BCAVA_FEE = 3000
BCAVA_VA_REGEX = r"(?<!\d)(15501[-\s]?\d{11})(?!\d)"


def parse_bcava_fmss_datetime(series):
    """
    Parser tanggal FMSS BCAVA yang tahan timestamp campuran.
    """

    return parse_briva_datetime(series)


def normalize_bcava_va_value(value):
    """
    Normalisasi VA BCA menjadi 16 digit:
        15501 + 11 digit customer number.

    Mendukung:
        1550100295727045
        15501-00295727045
        00295727045
    """

    if pd.isna(value):
        return None

    digits = re.sub(
        r"\D",
        "",
        str(value)
    )

    if (
        len(digits) == 16
        and digits.startswith(BCAVA_PREFIX)
    ):
        return digits

    if len(digits) == 11:
        return BCAVA_PREFIX + digits

    return None


def extract_bcava_va_series(series):
    """
    Ekstrak VA BCAVA dari keterangan FMSS.
    """

    extracted = (
        series.astype("string")
        .str.extract(
            BCAVA_VA_REGEX,
            expand=False
        )
    )

    return extracted.apply(
        normalize_bcava_va_value
    )


def classify_bcava_va_series(series):

    result = pd.Series(
        "INVALID VA",
        index=series.index,
        dtype="object"
    )

    mask = (
        series.astype("string")
        .str.fullmatch(
            r"15501\d{11}",
            na=False
        )
    )

    result.loc[mask] = "BCAVA"

    return result


def extract_bcava_outlet_value(value):
    """
    Ekstrak kode outlet dari nama/keterangan BCA.
    Contoh: TOPUP FA1431511 -> FA1431511.
    """

    if pd.isna(value):
        return None

    text = str(value).upper()

    match = re.search(
        r"\b(?:FA|FT|TK)\d+\b",
        text
    )

    if match:
        return match.group(0)

    return None


def _bcava_decode_bytes(raw_bytes):
    """
    Decode file text BCA dengan beberapa encoding umum.
    """

    for encoding in [
        "utf-8-sig",
        "utf-8",
        "cp1252",
        "latin1"
    ]:
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue

    return raw_bytes.decode(
        "latin1",
        errors="replace"
    )


def _bcava_read_bytes(uploaded_file):

    uploaded_file.seek(0)
    raw = uploaded_file.read()
    uploaded_file.seek(0)

    if isinstance(raw, str):
        raw = raw.encode(
            "utf-8",
            errors="replace"
        )

    return raw


def _bcava_parse_amount_text(value):

    if value is None:
        return 0.0

    text = (
        str(value)
        .replace("Rp", "")
        .replace("IDR", "")
        .replace(" ", "")
        .replace(",", "")
    )

    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def _parse_bcava_r5401_text(
    text,
    source_name,
    source_id
):
    """
    Parser format:
        LAPORAN TRANSAKSI VIA E-BANKING & COUNTER
        NO.PELANGGAN/NO.TXN ... NILAI TRANSAKSI ... TGL. TXN WAKTU
    """

    report_date = None

    report_match = re.search(
        r"\bTANGGAL\s*:\s*(\d{2}/\d{2}/\d{2})",
        text,
        flags=re.IGNORECASE
    )

    if report_match:
        report_date = pd.to_datetime(
            report_match.group(1),
            format="%d/%m/%y",
            errors="coerce"
        )

        if pd.notna(report_date):
            report_date = report_date.date()
        else:
            report_date = None

    pattern = re.compile(
        r"^\s*(\d+)\s+"
        r"(\d{1,20})\s+"
        r"(.+?)\s+IDR\s+"
        r"([\d,]+\.\d{2})\s+"
        r"(\d{2}/\d{2}/\d{2})\s+"
        r"(\d{2}:\d{2}:\d{2})\s+"
        r"(\S+)\s+"
        r"(\S+)\s+"
        r"(.*?)\s*$",
        flags=re.MULTILINE
    )

    records = []

    for match in pattern.finditer(text):

        (
            row_no,
            customer_no,
            customer_name,
            amount_text,
            date_text,
            time_text,
            location,
            reference,
            description_2
        ) = match.groups()

        bank_dt = pd.to_datetime(
            f"{date_text} {time_text}",
            format="%d/%m/%y %H:%M:%S",
            errors="coerce"
        )

        records.append({
            "_TANGGAL_DT": bank_dt,
            "_CREDIT_NUM": _bcava_parse_amount_text(
                amount_text
            ),
            "KODE_VA": normalize_bcava_va_value(
                customer_no
            ),
            "JENIS_VA": "BCAVA",
            "BANK_OUTLET": extract_bcava_outlet_value(
                customer_name
            ),
            "BANK_REFERENCE": str(reference).strip(),
            "_BANK_TYPE": "BCAVA",
            "SOURCE_BANK": "BCAVA",
            "SOURCE_FORMAT": "BCA_R5401",
            "SOURCE_FILE": source_name,
            "SOURCE_ROW": int(row_no),
            "_BCAVA_SOURCE_ID": source_id,
            "_BCAVA_REPORT_DATE": report_date,
            "_DESC_VALUE": str(customer_name).strip(),
            "BCA_LOCATION": str(location).strip(),
            "BCA_DESCRIPTION_2": str(description_2).strip(),
            "BCA_CUSTOMER_NO_RAW": str(customer_no).strip()
        })

    return pd.DataFrame(records)


def _parse_bcava_va_report_text(
    text,
    source_name,
    source_id
):
    """
    Parser format:
        Laporan BCA Virtual Account
        No. Virtual Account ... Total Transfer ... Tanggal Transaksi
    """

    pattern = re.compile(
        r"^\s*(\d+)\s+"
        r"(\S+)\s+"
        r"(\S+)\s+"
        r"(.+?)\s+IDR\s+"
        r"([\d,]+\.\d{2})\s+"
        r"([\d,]+\.\d{2})\s+"
        r"(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2})\s+"
        r"(.*?)\s*$",
        flags=re.MULTILINE
    )

    records = []

    for match in pattern.finditer(text):

        (
            row_no,
            va_raw,
            sub_company,
            customer_name,
            total_bill,
            total_transfer,
            datetime_text,
            news
        ) = match.groups()

        bank_dt = pd.to_datetime(
            datetime_text,
            format="%d/%m/%Y %H:%M:%S",
            errors="coerce"
        )

        records.append({
            "_TANGGAL_DT": bank_dt,
            "_CREDIT_NUM": _bcava_parse_amount_text(
                total_transfer
            ),
            "KODE_VA": normalize_bcava_va_value(
                va_raw
            ),
            "JENIS_VA": "BCAVA",
            "BANK_OUTLET": extract_bcava_outlet_value(
                customer_name
            ),
            "BANK_REFERENCE": str(news).strip(),
            "_BANK_TYPE": "BCAVA",
            "SOURCE_BANK": "BCAVA",
            "SOURCE_FORMAT": "BCA_VA_REPORT",
            "SOURCE_FILE": source_name,
            "SOURCE_ROW": int(row_no),
            "_BCAVA_SOURCE_ID": source_id,
            "_BCAVA_REPORT_DATE": None,
            "_DESC_VALUE": str(customer_name).strip(),
            "BCA_SUB_COMPANY": str(sub_company).strip(),
            "BCA_TOTAL_BILL": _bcava_parse_amount_text(
                total_bill
            ),
            "BCA_VA_RAW": str(va_raw).strip()
        })

    df = pd.DataFrame(records)

    if not df.empty:
        valid_dates = (
            pd.to_datetime(
                df["_TANGGAL_DT"],
                errors="coerce"
            )
            .dropna()
            .dt.date
        )

        if not valid_dates.empty:
            # Pada format ini tidak ada report date eksplisit.
            # Tanggal report diinfer dari tanggal transaksi maksimum.
            df["_BCAVA_REPORT_DATE"] = max(
                valid_dates
            )

    return df


def _parse_bcava_structured_dataframe(
    df,
    source_name,
    source_id
):
    """
    Generic/flexible parser untuk antisipasi export BCA baru berbentuk
    CSV/XLSX dengan nama kolom yang masih dapat dikenali.

    Jika field penting tidak dapat dipetakan secara aman, fungsi akan gagal
    daripada menebak dan menghasilkan rekonsiliasi yang salah.
    """

    if df is None or df.empty:
        raise ValueError(
            f"File BCAVA kosong: {source_name}"
        )

    va_col = find_column(
        df,
        [
            "No. Virtual Account",
            "No Virtual Account",
            "Virtual Account",
            "VIRTUAL ACCOUNT",
            "VA",
            "No. VA",
            "NO.PELANGGAN/NO.TXN",
            "NO PELANGGAN",
            "Customer No",
            "CUSTOMER NO"
        ],
        required=False
    )

    amount_col = find_column(
        df,
        [
            "Total Transfer",
            "TOTAL TRANSFER",
            "NILAI TRANSAKSI",
            "Nilai Transaksi",
            "Transaction Amount",
            "TRANSACTION AMOUNT",
            "Amount",
            "AMOUNT",
            "Nilai Transfer",
            "NILAI TRANSFER",
            "Credit",
            "CREDIT"
        ],
        required=False
    )

    datetime_col = find_column(
        df,
        [
            "Tanggal Transaksi",
            "TANGGAL TRANSAKSI",
            "Transaction Date",
            "TRANSACTION DATE",
            "Datetime",
            "DATETIME",
            "TGL_TRAN",
            "tgl_tran"
        ],
        required=False
    )

    date_col = find_column(
        df,
        [
            "TGL. TXN",
            "TGL TXN",
            "Tanggal",
            "TANGGAL",
            "Date",
            "DATE"
        ],
        required=False
    )

    time_col = find_column(
        df,
        [
            "WAKTU",
            "Waktu",
            "Time",
            "TIME"
        ],
        required=False
    )

    name_col = find_column(
        df,
        [
            "Nama",
            "NAMA",
            "NAMA PELANGGAN",
            "Nama Pelanggan",
            "Description",
            "DESCRIPTION",
            "Keterangan",
            "KETERANGAN"
        ],
        required=False
    )

    reference_col = find_column(
        df,
        [
            "Berita",
            "BERITA",
            "KETERANGAN1",
            "Keterangan1",
            "Reference",
            "REFERENCE",
            "Reference No",
            "REFERENCE NO"
        ],
        required=False
    )

    if va_col is None or amount_col is None:
        raise ValueError(
            "Format report BCAVA belum dikenali secara aman. "
            f"File: {source_name}. Kolom tersedia: {list(df.columns)}"
        )

    if datetime_col is None and date_col is None:
        raise ValueError(
            "Kolom tanggal transaksi BCAVA tidak ditemukan secara aman. "
            f"File: {source_name}."
        )

    work = df.copy()

    if datetime_col is not None:
        bank_dt = parse_briva_datetime(
            work[datetime_col]
        )
    else:
        combined = work[date_col].astype("string")

        if time_col is not None:
            combined = (
                combined.str.strip()
                + " "
                + work[time_col].astype("string").str.strip()
            )

        bank_dt = parse_briva_datetime(
            combined
        )

    result = pd.DataFrame(
        index=work.index
    )

    result["_TANGGAL_DT"] = bank_dt
    result["_CREDIT_NUM"] = clean_numeric(
        work[amount_col]
    )
    result["KODE_VA"] = work[va_col].apply(
        normalize_bcava_va_value
    )
    result["JENIS_VA"] = classify_bcava_va_series(
        result["KODE_VA"]
    )

    if name_col is not None:
        result["BANK_OUTLET"] = work[name_col].apply(
            extract_bcava_outlet_value
        )
        result["_DESC_VALUE"] = work[name_col].astype(str)
    else:
        result["BANK_OUTLET"] = None
        result["_DESC_VALUE"] = "BCAVA"

    if reference_col is not None:
        result["BANK_REFERENCE"] = work[reference_col].astype(str)
    else:
        result["BANK_REFERENCE"] = ""

    result["_BANK_TYPE"] = "BCAVA"
    result["SOURCE_BANK"] = "BCAVA"
    result["SOURCE_FORMAT"] = "BCA_GENERIC_STRUCTURED"
    result["SOURCE_FILE"] = source_name
    result["SOURCE_ROW"] = range(1, len(result) + 1)
    result["_BCAVA_SOURCE_ID"] = source_id

    valid_dates = (
        pd.to_datetime(
            result["_TANGGAL_DT"],
            errors="coerce"
        )
        .dropna()
        .dt.date
    )

    inferred_report_date = (
        max(valid_dates)
        if not valid_dates.empty
        else None
    )

    result["_BCAVA_REPORT_DATE"] = inferred_report_date

    # Validation gate: generic parser harus punya kualitas parse tinggi.
    total_rows = len(result)

    valid_date_ratio = (
        result["_TANGGAL_DT"].notna().sum()
        / total_rows
        if total_rows > 0
        else 0
    )

    valid_amount_ratio = (
        (result["_CREDIT_NUM"] > 0).sum()
        / total_rows
        if total_rows > 0
        else 0
    )

    valid_va_ratio = (
        result["KODE_VA"].notna().sum()
        / total_rows
        if total_rows > 0
        else 0
    )

    if (
        valid_date_ratio < 0.90
        or valid_amount_ratio < 0.90
        or valid_va_ratio < 0.90
    ):
        raise ValueError(
            "Format BCAVA terdeteksi sebagian tetapi kualitas parsing "
            "tidak cukup aman untuk rekonsiliasi. "
            f"File: {source_name}."
        )

    return result.reset_index(drop=True)


def _parse_single_bcava_file(
    uploaded_file,
    source_id
):
    """
    Auto-detect format berdasarkan isi file, bukan nama file.
    """

    source_name = getattr(
        uploaded_file,
        "name",
        f"BCAVA_FILE_{source_id}"
    )

    filename_lower = str(source_name).lower()

    if filename_lower.endswith((".csv", ".xlsx")):
        structured = read_uploaded_file(
            uploaded_file
        )

        return _parse_bcava_structured_dataframe(
            structured,
            source_name,
            source_id
        )

    raw_bytes = _bcava_read_bytes(
        uploaded_file
    )

    text = _bcava_decode_bytes(
        raw_bytes
    )

    upper_text = text.upper()

    if (
        "LAPORAN TRANSAKSI VIA E-BANKING & COUNTER"
        in upper_text
        and "NO.PELANGGAN/NO.TXN" in upper_text
    ):
        result = _parse_bcava_r5401_text(
            text,
            source_name,
            source_id
        )

    elif (
        "LAPORAN BCA VIRTUAL ACCOUNT" in upper_text
        and "NO. VIRTUAL ACCOUNT" in upper_text
        and "TOTAL TRANSFER" in upper_text
    ):
        result = _parse_bcava_va_report_text(
            text,
            source_name,
            source_id
        )

    else:
        raise ValueError(
            "Format report BCAVA belum dikenali. "
            f"File: {source_name}. "
            "Rekonsiliasi dihentikan agar tidak menghasilkan angka yang salah."
        )

    if result.empty:
        raise ValueError(
            "Format BCAVA dikenali tetapi tidak ada baris transaksi "
            f"yang berhasil dibaca dari file: {source_name}."
        )

    return result


def build_bcava_search_dates(recon_dates):
    """
    Hanya untuk mempertahankan row neighbor yang dibutuhkan untuk
    validasi coverage report. Matching tetap menggunakan transaction date D.
    """

    search_dates = set()

    for recon_date in recon_dates:
        value = pd.Timestamp(recon_date).date()

        search_dates.add(
            value - timedelta(days=1)
        )
        search_dates.add(value)
        search_dates.add(
            value + timedelta(days=1)
        )

    return search_dates


def prepare_bcava_bank_dataframe(
    uploaded_files,
    recon_dates,
    source_bank="BCAVA"
):
    """
    Membaca satu atau beberapa report BCAVA.

    Setiap file dideteksi formatnya secara independen lalu dinormalisasi
    ke canonical dataframe yang sama.
    """

    if uploaded_files is None:
        raise ValueError(
            "Report BCAVA belum di-upload."
        )

    if not isinstance(
        uploaded_files,
        (list, tuple)
    ):
        uploaded_files = [uploaded_files]

    uploaded_files = [
        item
        for item in uploaded_files
        if item is not None
    ]

    if not uploaded_files:
        raise ValueError(
            "Report BCAVA belum di-upload."
        )

    frames = []
    seen_file_signatures = set()

    for position, uploaded_file in enumerate(
        uploaded_files,
        start=1
    ):
        # Signature ringan untuk menghindari file yang sama diproses dua kali.
        raw_bytes = _bcava_read_bytes(
            uploaded_file
        )

        signature = (
            len(raw_bytes),
            raw_bytes[:512],
            raw_bytes[-512:]
            if len(raw_bytes) >= 512
            else raw_bytes
        )

        if signature in seen_file_signatures:
            continue

        seen_file_signatures.add(
            signature
        )

        frame = _parse_single_bcava_file(
            uploaded_file,
            source_id=position
        )

        frames.append(frame)

    if not frames:
        raise ValueError(
            "Tidak ada report BCAVA unik yang dapat diproses."
        )

    df = pd.concat(
        frames,
        ignore_index=True,
        sort=False
    )

    df["_TANGGAL_DT"] = pd.to_datetime(
        df["_TANGGAL_DT"],
        errors="coerce"
    )

    df["_TANGGAL_ONLY_DATE"] = (
        df["_TANGGAL_DT"]
        .dt.date
    )

    df["_CREDIT_NUM"] = pd.to_numeric(
        df["_CREDIT_NUM"],
        errors="coerce"
    ).fillna(0)

    df["JENIS_VA"] = classify_bcava_va_series(
        df["KODE_VA"]
    )

    df["SOURCE_BANK"] = source_bank
    df["_BANK_TYPE"] = "BCAVA"

    search_dates = build_bcava_search_dates(
        recon_dates
    )

    df = df[
        df["_TANGGAL_ONLY_DATE"].isin(
            search_dates
        )
        & (df["_CREDIT_NUM"] > 0)
        & df["_TANGGAL_DT"].notna()
    ].copy()

    if df.empty:
        raise ValueError(
            "Tidak ada transaksi BCAVA pada window tanggal rekonsiliasi."
        )

    return df.reset_index(drop=True)


def _bcava_get_coverage(
    df_bank,
    target_date
):
    """
    Coverage report berdasarkan report date/source:
        report D     -> left/start coverage tanggal D
        report D+1   -> right/end coverage tanggal D
    """

    target_date = pd.Timestamp(
        target_date
    ).date()

    left_complete = False
    right_complete = False

    target_rows = df_bank[
        df_bank["_TANGGAL_ONLY_DATE"]
        == target_date
    ].copy()

    for _, source_group in df_bank.groupby(
        "_BCAVA_SOURCE_ID",
        sort=False
    ):
        report_dates = [
            value
            for value in source_group[
                "_BCAVA_REPORT_DATE"
            ].dropna().tolist()
        ]

        if report_dates:
            report_date = pd.Timestamp(
                report_dates[0]
            ).date()
        else:
            source_dates = (
                source_group[
                    "_TANGGAL_DT"
                ]
                .dropna()
                .dt.date
            )

            report_date = (
                max(source_dates)
                if not source_dates.empty
                else None
            )

        contains_target = (
            source_group[
                "_TANGGAL_ONLY_DATE"
            ]
            .eq(target_date)
            .any()
        )

        if not contains_target or report_date is None:
            continue

        if report_date == target_date:
            left_complete = True

        if report_date > target_date:
            right_complete = True

    first_bank_dt = (
        target_rows["_TANGGAL_DT"].min()
        if not target_rows.empty
        else pd.NaT
    )

    last_bank_dt = (
        target_rows["_TANGGAL_DT"].max()
        if not target_rows.empty
        else pd.NaT
    )

    return {
        "left_complete": left_complete,
        "right_complete": right_complete,
        "first_bank_dt": first_bank_dt,
        "last_bank_dt": last_bank_dt
    }


def _bcava_alignment(
    fmss_items,
    bank_items
):
    """
    Chronological one-to-one alignment untuk duplicate VA+nominal.
    Timestamp dipakai sebagai resolver, bukan hard threshold.
    """

    m = len(fmss_items)
    n = len(bank_items)

    if m == 0 or n == 0:
        return []

    dp = [
        [None for _ in range(n + 1)]
        for _ in range(m + 1)
    ]

    dp[0][0] = (0, 0.0, [])

    for i in range(m + 1):
        for j in range(n + 1):
            current = dp[i][j]

            if current is None:
                continue

            current_matches, current_cost, current_path = current

            if i < m:
                candidate = (
                    current_matches,
                    current_cost,
                    current_path
                )

                existing = dp[i + 1][j]

                if (
                    existing is None
                    or candidate[0] > existing[0]
                    or (
                        candidate[0] == existing[0]
                        and candidate[1] < existing[1]
                    )
                ):
                    dp[i + 1][j] = candidate

            if j < n:
                candidate = (
                    current_matches,
                    current_cost,
                    current_path
                )

                existing = dp[i][j + 1]

                if (
                    existing is None
                    or candidate[0] > existing[0]
                    or (
                        candidate[0] == existing[0]
                        and candidate[1] < existing[1]
                    )
                ):
                    dp[i][j + 1] = candidate

            if i < m and j < n:
                fmss_dt = fmss_items[i][1]
                bank_dt = bank_items[j][1]

                if pd.isna(fmss_dt) or pd.isna(bank_dt):
                    pair_cost = 10 ** 12
                else:
                    pair_cost = abs(
                        (
                            bank_dt
                            - fmss_dt
                        ).total_seconds()
                    )

                # Outlet mismatch diberi penalti besar, tetapi tidak menjadi
                # hard threshold bila salah satu sisi tidak mempunyai outlet.
                fmss_outlet = fmss_items[i][2]
                bank_outlet = bank_items[j][2]

                if (
                    fmss_outlet
                    and bank_outlet
                    and str(fmss_outlet).upper()
                    != str(bank_outlet).upper()
                ):
                    pair_cost += 10 ** 9

                candidate = (
                    current_matches + 1,
                    current_cost + pair_cost,
                    current_path + [(i, j)]
                )

                existing = dp[i + 1][j + 1]

                if (
                    existing is None
                    or candidate[0] > existing[0]
                    or (
                        candidate[0] == existing[0]
                        and candidate[1] < existing[1]
                    )
                ):
                    dp[i + 1][j + 1] = candidate

    result = dp[m][n]

    if result is None:
        return []

    return result[2]


def _bcava_group_is_ambiguous(
    fmss_items,
    bank_items,
    alignment
):
    """
    Guardrail duplicate BCAVA. Jika timestamp benar-benar tidak memberi
    pembeda, jangan memaksa pairing.
    """

    if not alignment:
        return False

    valid_fmss_times = [
        item[1]
        for item in fmss_items
        if not pd.isna(item[1])
    ]

    valid_bank_times = [
        item[1]
        for item in bank_items
        if not pd.isna(item[1])
    ]

    if len(valid_fmss_times) != len(set(valid_fmss_times)):
        return True

    if len(valid_bank_times) != len(set(valid_bank_times)):
        return True

    for fmss_pos, bank_pos in alignment:
        fmss_dt = fmss_items[fmss_pos][1]
        selected_bank_dt = bank_items[bank_pos][1]

        if pd.isna(fmss_dt) or pd.isna(selected_bank_dt):
            continue

        selected_distance = abs(
            (
                selected_bank_dt
                - fmss_dt
            ).total_seconds()
        )

        equal_distance_count = 0

        for _, candidate_bank_dt, _ in bank_items:
            if pd.isna(candidate_bank_dt):
                continue

            candidate_distance = abs(
                (
                    candidate_bank_dt
                    - fmss_dt
                ).total_seconds()
            )

            if abs(
                candidate_distance
                - selected_distance
            ) < 0.000001:
                equal_distance_count += 1

        if equal_distance_count > 1:
            return True

    return False


def fast_match_bcava(
    df_int_valid,
    df_bank_all,
    recon_dates
):
    """
    Matching BCAVA:
        - transaction date bank harus sama dengan tanggal FMSS,
        - VA exact,
        - EXPECTED_BANK exact (NOMINAL FMSS + Rp3.000),
        - one-to-one,
        - duplicate diselesaikan secara chronological.

    H0 / upload belum lengkap:
        jika report D+1 belum tersedia, FMSS setelah last bank coverage
        tetap dimunculkan pada dataframe Issue FMSS existing agar PIC tidak
        mengira rekonsiliasi sudah lengkap. Status internalnya tetap
        PENDING_CUTOFF - BCAVA (belum merupakan confirmed FMSS_ONLY).
    """

    target_dates = {
        pd.Timestamp(value).date()
        for value in recon_dates
    }

    coverage_by_date = {
        target_date: _bcava_get_coverage(
            df_bank_all,
            target_date
        )
        for target_date in target_dates
    }

    missing_left = [
        target_date
        for target_date, coverage
        in coverage_by_date.items()
        if not coverage["left_complete"]
    ]

    if missing_left:
        formatted = ", ".join(
            pd.Timestamp(value).strftime("%d/%m/%Y")
            for value in sorted(missing_left)
        )

        raise ValueError(
            "Report BCAVA awal untuk tanggal target belum lengkap. "
            "Upload report BCA pada tanggal target (report D). "
            f"Tanggal yang belum memiliki left coverage: {formatted}."
        )

    bank_target = df_bank_all[
        df_bank_all[
            "_TANGGAL_ONLY_DATE"
        ].isin(target_dates)
    ].copy()

    bank_records = bank_target.to_dict(
        "records"
    )

    int_records = df_int_valid.to_dict(
        "records"
    )

    matched = []
    matched_int_indexes = set()
    matched_bank_indexes = set()
    blocked_int_indexes = set()
    blocked_bank_indexes = set()

    fmss_index = defaultdict(list)
    bank_index = defaultdict(list)

    for int_idx, row in enumerate(int_records):
        fmss_dt = pd.to_datetime(
            row.get("_TANGGAL_DT"),
            errors="coerce"
        )

        if pd.isna(fmss_dt):
            continue

        key = (
            fmss_dt.date(),
            str(row.get("KODE_VA")),
            float(row.get("EXPECTED_BANK", 0))
        )

        fmss_index[key].append(int_idx)

    for bank_idx, row in enumerate(bank_records):
        bank_dt = pd.to_datetime(
            row.get("_TANGGAL_DT"),
            errors="coerce"
        )

        if pd.isna(bank_dt):
            continue

        key = (
            bank_dt.date(),
            str(row.get("KODE_VA")),
            float(row.get("_CREDIT_NUM", 0))
        )

        bank_index[key].append(bank_idx)

    def outlet_compatible(int_row, bank_row):
        fmss_outlet = int_row.get("FMSS_OUTLET")
        bank_outlet = bank_row.get("BANK_OUTLET")

        if (
            fmss_outlet is None
            or pd.isna(fmss_outlet)
            or str(fmss_outlet).strip() == ""
            or bank_outlet is None
            or pd.isna(bank_outlet)
            or str(bank_outlet).strip() == ""
        ):
            return True

        return (
            str(fmss_outlet).strip().upper()
            == str(bank_outlet).strip().upper()
        )

    def save_match(
        int_idx,
        bank_idx,
        method,
        confidence
    ):
        int_row = int_records[int_idx]
        bank_row = bank_records[bank_idx]

        record = int_row.copy()

        record["MATCH_MUTASI_KREDIT"] = bank_row.get(
            "_CREDIT_NUM",
            0
        )
        record["MATCH_DESK_TRAN"] = bank_row.get(
            "_DESC_VALUE",
            ""
        )
        record["SOURCE_BANK"] = bank_row.get(
            "SOURCE_BANK",
            "BCAVA"
        )
        record["BANK_TYPE"] = "BCAVA"
        record["MATCH_METHOD"] = method
        record["MATCH_CONFIDENCE"] = confidence
        record["STATUS_MATCH"] = "MATCHED"
        record["DATE_RELATION"] = "SAME_DAY"
        record["BANK_MATCH_DATETIME"] = bank_row.get(
            "_TANGGAL_DT"
        )
        record["BANK_OUTLET"] = bank_row.get(
            "BANK_OUTLET"
        )
        record["BANK_REFERENCE"] = bank_row.get(
            "BANK_REFERENCE"
        )
        record["SOURCE_FORMAT"] = bank_row.get(
            "SOURCE_FORMAT"
        )
        record["SOURCE_FILE"] = bank_row.get(
            "SOURCE_FILE"
        )
        record["SOURCE_ROW"] = bank_row.get(
            "SOURCE_ROW"
        )

        fmss_dt = pd.to_datetime(
            int_row.get("_TANGGAL_DT"),
            errors="coerce"
        )
        bank_dt = pd.to_datetime(
            bank_row.get("_TANGGAL_DT"),
            errors="coerce"
        )

        if pd.notna(fmss_dt) and pd.notna(bank_dt):
            # BCAVA: transaksi bank terjadi lebih dulu, kemudian posting FMSS.
            # Simpan latency positif sebagai FMSS - Bank agar konsisten dengan
            # Posting Performance dan mudah diaudit.
            record["TIME_DIFFERENCE_SECONDS"] = (
                fmss_dt - bank_dt
            ).total_seconds()
        else:
            record["TIME_DIFFERENCE_SECONDS"] = None

        matched.append(record)
        matched_int_indexes.add(int_idx)
        matched_bank_indexes.add(bank_idx)

    # --------------------------------------------------------
    # TAHAP 1 - UNIQUE EXACT
    # --------------------------------------------------------

    for key, int_candidates in fmss_index.items():
        bank_candidates = bank_index.get(
            key,
            []
        )

        if (
            len(int_candidates) == 1
            and len(bank_candidates) == 1
        ):
            int_idx = int_candidates[0]
            bank_idx = bank_candidates[0]

            if outlet_compatible(
                int_records[int_idx],
                bank_records[bank_idx]
            ):
                save_match(
                    int_idx,
                    bank_idx,
                    "VA_NOMINAL_UNIQUE",
                    "HIGH"
                )

    # --------------------------------------------------------
    # TAHAP 2 - DUPLICATE / CHRONOLOGICAL RESOLUTION
    # --------------------------------------------------------

    for key, int_candidates_all in fmss_index.items():
        int_candidates = [
            idx
            for idx in int_candidates_all
            if idx not in matched_int_indexes
        ]

        bank_candidates = [
            idx
            for idx in bank_index.get(key, [])
            if idx not in matched_bank_indexes
        ]

        if not int_candidates or not bank_candidates:
            continue

        fmss_items = []

        for int_idx in int_candidates:
            row = int_records[int_idx]
            fmss_items.append((
                int_idx,
                pd.to_datetime(
                    row.get("_TANGGAL_DT"),
                    errors="coerce"
                ),
                row.get("FMSS_OUTLET")
            ))

        bank_items = []

        for bank_idx in bank_candidates:
            row = bank_records[bank_idx]
            bank_items.append((
                bank_idx,
                pd.to_datetime(
                    row.get("_TANGGAL_DT"),
                    errors="coerce"
                ),
                row.get("BANK_OUTLET")
            ))

        fmss_items.sort(
            key=lambda item: (
                pd.Timestamp.max
                if pd.isna(item[1])
                else item[1],
                item[0]
            )
        )

        bank_items.sort(
            key=lambda item: (
                pd.Timestamp.max
                if pd.isna(item[1])
                else item[1],
                item[0]
            )
        )

        alignment = _bcava_alignment(
            fmss_items,
            bank_items
        )

        if not alignment:
            continue

        if _bcava_group_is_ambiguous(
            fmss_items,
            bank_items,
            alignment
        ):
            for fmss_pos, bank_pos in alignment:
                blocked_int_indexes.add(
                    fmss_items[fmss_pos][0]
                )
                blocked_bank_indexes.add(
                    bank_items[bank_pos][0]
                )
            continue

        for fmss_pos, bank_pos in alignment:
            int_idx = fmss_items[fmss_pos][0]
            bank_idx = bank_items[bank_pos][0]

            if not outlet_compatible(
                int_records[int_idx],
                bank_records[bank_idx]
            ):
                blocked_int_indexes.add(int_idx)
                blocked_bank_indexes.add(bank_idx)
                continue

            save_match(
                int_idx,
                bank_idx,
                "TIME_RESOLVED",
                "HIGH"
            )

    # --------------------------------------------------------
    # FMSS ONLY / H0 PENDING CUTOFF
    # --------------------------------------------------------

    unmatched_internal = []
    pending_cutoff_count = 0
    pending_cutoff_nominal = 0.0

    for int_idx, int_row in enumerate(int_records):
        if int_idx in matched_int_indexes:
            continue

        fmss_dt = pd.to_datetime(
            int_row.get("_TANGGAL_DT"),
            errors="coerce"
        )

        if pd.isna(fmss_dt):
            continue

        target_date = fmss_dt.date()
        coverage = coverage_by_date[target_date]

        # Saat H0 / report D+1 belum di-upload, transaksi FMSS setelah
        # coverage bank terakhir belum boleh dianggap confirmed FMSS_ONLY.
        # Namun row TETAP dimasukkan ke dataframe selisih internal supaya
        # UI existing (tanpa perubahan layout/UX) menampilkan jumlahnya pada
        # card/tabel Issue FMSS. Dengan begitu PIC langsung sadar ada coverage
        # BCA yang belum lengkap dan terdorong meng-upload report berikutnya.
        #
        # Status internal dibedakan menjadi PENDING_CUTOFF - BCAVA agar pada
        # file export/audit tetap jelas bahwa ini belum confirmed issue.
        if (
            not coverage["right_complete"]
            and pd.notna(coverage["last_bank_dt"])
            and fmss_dt > coverage["last_bank_dt"]
        ):
            pending_cutoff_count += 1
            pending_cutoff_nominal += float(
                int_row.get("NOMINAL_ASLI", 0)
                or 0
            )

            record = int_row.copy()
            record["STATUS_MATCH"] = (
                "PENDING_CUTOFF - BCAVA"
            )
            record["MATCH_METHOD"] = (
                "AWAITING_NEXT_BCA_REPORT"
            )
            record["MATCH_CONFIDENCE"] = (
                "PENDING"
            )
            record["BCAVA_COVERAGE_STATUS"] = (
                "RIGHT_COVERAGE_INCOMPLETE"
            )
            record["BCAVA_LAST_BANK_DATETIME"] = (
                coverage["last_bank_dt"]
            )

            unmatched_internal.append(record)
            continue

        record = int_row.copy()

        if int_idx in blocked_int_indexes:
            record["STATUS_MATCH"] = (
                "AMBIGUOUS_MATCH - BCAVA"
            )
            record["MATCH_METHOD"] = "TIME_AMBIGUOUS"
            record["MATCH_CONFIDENCE"] = "LOW"
        else:
            record["STATUS_MATCH"] = "FMSS_ONLY"
            record["MATCH_METHOD"] = "NO_MATCH"
            record["MATCH_CONFIDENCE"] = "NONE"

        unmatched_internal.append(record)

    # --------------------------------------------------------
    # BANK ONLY
    # --------------------------------------------------------

    unmatched_bank = []

    fmss_max_by_date = {}

    for target_date in target_dates:
        values = [
            pd.to_datetime(
                row.get("_TANGGAL_DT"),
                errors="coerce"
            )
            for row in int_records
        ]

        values = [
            value
            for value in values
            if pd.notna(value)
            and value.date() == target_date
        ]

        fmss_max_by_date[target_date] = (
            max(values)
            if values
            else pd.NaT
        )

    for bank_idx, bank_row in enumerate(bank_records):
        if bank_idx in matched_bank_indexes:
            continue

        bank_dt = pd.to_datetime(
            bank_row.get("_TANGGAL_DT"),
            errors="coerce"
        )

        if pd.isna(bank_dt):
            continue

        target_date = bank_dt.date()
        coverage = coverage_by_date[target_date]

        # Jika snapshot FMSS lebih tua dari transaksi bank paling akhir,
        # tahan row yang lebih baru agar H0 tidak menghasilkan false issue.
        fmss_max_dt = fmss_max_by_date.get(
            target_date,
            pd.NaT
        )

        if (
            not coverage["right_complete"]
            and pd.notna(fmss_max_dt)
            and bank_dt > fmss_max_dt
        ):
            continue

        record = bank_row.copy()

        if bank_idx in blocked_bank_indexes:
            record["STATUS_MATCH"] = (
                "AMBIGUOUS_MATCH - BCAVA"
            )
            record["MATCH_METHOD"] = "TIME_AMBIGUOUS"
            record["MATCH_CONFIDENCE"] = "LOW"
        else:
            record["STATUS_MATCH"] = (
                "BANK_ONLY_CANDIDATE - BCAVA"
            )
            record["MATCH_METHOD"] = (
                "NO_FMSS_MATCH_TARGET_DATE"
            )
            record["MATCH_CONFIDENCE"] = "MEDIUM"

        bank_credit = float(
            record.get("_CREDIT_NUM", 0)
            or 0
        )

        record["EXPECTED_FMSS_NOMINAL"] = (
            bank_credit - BCAVA_FEE
            if bank_credit >= BCAVA_FEE
            else None
        )

        unmatched_bank.append(record)

    df_matched = pd.DataFrame(matched)
    df_selisih_int = pd.DataFrame(unmatched_internal)
    df_selisih_bnk = pd.DataFrame(unmatched_bank)

    # Metadata H0 disimpan di attrs tanpa menambah/merombak UI dashboard.
    df_selisih_int.attrs[
        "BCAVA_PENDING_CUTOFF_COUNT"
    ] = pending_cutoff_count
    df_selisih_int.attrs[
        "BCAVA_PENDING_CUTOFF_NOMINAL"
    ] = pending_cutoff_nominal

    return (
        df_matched,
        df_selisih_int,
        df_selisih_bnk
    )


# ============================================================
# PERMATAVA ENGINE (FASPAY 72100 + 72101) — OWNED, SELF-CONTAINED
# ============================================================
# Regression baseline:
# 02 Oct 2026: 24/24 matched (Rp24,122,000 FMSS)
# 03 Oct 2026: 22/22 matched (Rp12,345,000 FMSS)
# 04 Oct 2026 H0: 13/13 matched (Rp7,372,000 FMSS)
# 12 Oct 2026: live pattern tambahan 72101xxxxxxxxx tervalidasi exact
#              pada FMSS + bank dengan fee Rp1.000 dan timestamp berdekatan.
# Bank credit = FMSS nominal + 1,000, exact VA, one-to-one.
# None of the functions for engines lain are changed.
#
# Family VA PermataVA yang sudah tervalidasi:
# - 72100 + 8 digit = 13 digit (baseline FA / family existing)
# - 72101 + 9 digit = 14 digit (live sample TK, 12 Oct 2026)
#
# PERMATAVA_PREFIX tetap 72100 karena dipakai khusus secondary outlet check
# untuk pola outlet FA existing. Family 72101 tidak dipaksa melalui formula FA.

PERMATAVA_PREFIX = "72100"
PERMATAVA_FEE = 1000
PERMATAVA_VA_REGEX = re.compile(r"(?<!\d)(72100\d{8}|72101\d{9})(?!\d)")
PERMATAVA_TIME_REGEX = re.compile(r"(?<!\d)([01]\d|2[0-3]):[0-5]\d:[0-5]\d(?!\d)")


def parse_permatava_fmss_datetime(series):
    """
    Parser timestamp FMSS PERMATAVA yang tahan format campuran.

    Contoh yang sama-sama valid dalam satu file:
        2026-10-20 12:00:00.123456
        2026-10-20 12:00:01.123
        2026-10-20 12:00:02

    Hanya layer parsing FMSS yang diperluas. Rule VA, fee, matching,
    duplicate resolver, H0 coverage, dan parser mutasi Permata tidak berubah.
    """
    return parse_briva_datetime(series)


def permatava_unique_va(value):
    """Allow repeated copies of SAME VA in Permata ME descriptions."""
    found = set(PERMATAVA_VA_REGEX.findall(str(value or "")))
    if len(found) == 1:
        return next(iter(found))
    return None


def extract_permatava_va_series(series):
    return series.apply(permatava_unique_va).astype("object")


def classify_permatava_va_series(series):
    return series.apply(
        lambda value: "PERMATAVA"
        if isinstance(value, str) and PERMATAVA_VA_REGEX.fullmatch(value)
        else "INVALID"
    )


def _permatava_number(value):
    """Bank statement uses decimal dot and thousands comma: 2,350,000.00."""
    from decimal import Decimal, InvalidOperation
    cleaned = str(value or "").strip().replace(",", "").replace("+", "")
    if not cleaned or cleaned == "-":
        return 0
    try:
        amount = Decimal(cleaned)
    except InvalidOperation as exc:
        raise ValueError(f"Permata: nominal tidak dapat dibaca: {value!r}") from exc
    if amount != amount.to_integral_value():
        raise ValueError(f"Permata: nominal memiliki pecahan rupiah: {value!r}")
    return int(amount)


def _permatava_outlet_check(row):
    outlet = str(row.get("id_outlet", "") or "").strip().upper()
    va = row.get("KODE_VA")
    match = re.fullmatch(r"FA(\d{1,7})", outlet)
    if not match or not va:
        return "NOT_CHECKED"
    expected_va = PERMATAVA_PREFIX + ("5" + match.group(1)).zfill(8)
    return "CONSISTENT" if va == expected_va else "REVIEW_OUTLET_MISMATCH"


def _permatava_decode_file(uploaded_file):
    uploaded_file.seek(0)
    raw = uploaded_file.read()
    if isinstance(raw, str):
        return raw
    for encoding in ("utf-8-sig", "cp1252", "latin1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError("Permata: encoding CSV tidak dikenali.")


def prepare_permatava_bank_dataframe(uploaded_file, recon_dates, source_bank="PERMATAVA"):
    """
    Read official Permata two-line-header CSV, not pandas' ordinary CSV parser.
    Credit-only FASPAY rows. Footer/opening/closing never become transactions.
    Other credit rows are quarantined in attrs, not silently discarded.
    """
    text = _permatava_decode_file(uploaded_file)
    rows = list(csv.reader(io.StringIO(text, newline="")))
    header_idx = next((i for i, r in enumerate(rows)
        if len(r) >= 9 and r[0].strip().casefold() == "transaction date"
        and r[8].strip().casefold() == "description"), None)
    if header_idx is None or header_idx + 1 >= len(rows):
        raise ValueError("Format mutasi Permata tidak dikenali: header Transaction Date/Description tidak ada.")
    labels = [str(x).strip().casefold() for x in rows[header_idx + 1]]
    if len(labels) < 6 or labels[4] != "debit" or labels[5] != "credit":
        raise ValueError("Format mutasi Permata tidak dikenali: kolom Debit/Credit dua tingkat berubah.")

    targets = set(recon_dates)
    active = []
    non_faspay = []
    meta = {"bank_snapshot_verified": False, "bank_snapshot_reason":
            "Nama file/isi mutasi Permata tidak memuat jam ekspor yang terverifikasi.",
            "all_credit_count": 0, "all_credit_nominal": 0, "all_debit_nominal": 0,
            "excluded_other_credit_count": 0, "excluded_other_credit_nominal": 0,
            "opening_balance": None, "closing_balance": None,
            "declared_credit_total": None, "balance_check": "NOT_AVAILABLE"}

    def optional_amount(x):
        try: return _permatava_number(x)
        except ValueError: return None

    for rowno, original in enumerate(rows[header_idx + 2:], start=header_idx + 3):
        row = list(original) + [""] * max(0, 11 - len(original))
        first = row[0].strip()
        lower = first.lower()
        if lower.startswith("opening balance"):
            meta["opening_balance"] = optional_amount(row[5])
            continue
        if lower.startswith("closing balance"):
            meta["closing_balance"] = optional_amount(row[5])
            continue
        if lower.startswith("grand total") or lower.startswith("total per"):
            meta["declared_credit_total"] = optional_amount(row[5])
            continue
        if not re.fullmatch(r"\d{2}/\d{2}/\d{2}", first):
            # Empty/formatting rows are safe to ignore, unexpected substantive rows fail.
            if any(str(x).strip() for x in row):
                raise ValueError(f"Permata baris {rowno} tidak dikenali: {row[:3]}")
            continue
        try:
            bank_date = datetime.strptime(first, "%d/%m/%y").date()
        except ValueError as exc:
            raise ValueError(f"Tanggal bank Permata invalid baris {rowno}: {first!r}") from exc
        credit = _permatava_number(row[5])
        debit = _permatava_number(row[4])
        meta["all_credit_nominal"] += credit
        meta["all_debit_nominal"] += debit
        if credit > 0:
            meta["all_credit_count"] += 1
        if bank_date not in targets or credit <= 0:
            continue
        if row[3].strip().upper() != "C" or debit != 0:
            raise ValueError(f"Permata baris {rowno}: credit positif tetapi Type/Debit tidak konsisten.")
        description = str(row[8] or "").strip()
        if not re.search(r"\bPAY\s+FASPAY\b", description, flags=re.I):
            non_faspay.append({"SOURCE_ROW": rowno, "BANK_DATE": str(bank_date),
                                "CREDIT": credit, "DESCRIPTION": description})
            meta["excluded_other_credit_count"] += 1
            meta["excluded_other_credit_nominal"] += credit
            continue
        vas = set(PERMATAVA_VA_REGEX.findall(description))
        va = next(iter(vas)) if len(vas) == 1 else None
        va_status = ("VALID" if len(vas) == 1 else
                     "MULTIPLE_DIFFERENT_VA" if len(vas) > 1 else "VA_NOT_FOUND")
        tm = PERMATAVA_TIME_REGEX.search(description)
        bank_dt = (datetime.combine(bank_date, datetime.strptime(tm.group(), "%H:%M:%S").time())
                   if tm else pd.NaT)
        active.append({
            "_TANGGAL_DT": bank_dt,
            "_TANGGAL_ONLY": pd.Timestamp(bank_date),
            "_PERMATA_TXN_DATE": bank_date,
            "_CREDIT_NUM": credit,
            "KODE_VA": va,
            "JENIS_VA": "PERMATAVA" if va is not None else "INVALID",
            "SOURCE_BANK": source_bank,
            "_BANK_TYPE": "PERMATAVA",
            "_DESC_VALUE": description,
            "_PERMATA_VA_PARSE_STATUS": va_status,
            "_PERMATA_SOURCE_ROW": rowno,
            "_PERMATA_REFERENCE_NUMBER": str(row[7] or "").strip(),
            "_PERMATA_CUSTOMER_REFERENCE": str(row[9] or "").strip(),
            "_PERMATA_PAYMENT_CHANNEL": (
                "PERMATA ME" if "PERMATA ME" in description.upper() else
                "ATM BERSAMA" if "ATM BERSAMA" in description.upper() else
                "ATM PRIMA" if "ATM PRIMA" in description.upper() else
                "PERMATA GATEWAY" if "PERMATA GATEWAY" in description.upper() else "OTHER FASPAY"),
            "_PERMATA_TIME_PRESENT": tm is not None,
        })
    if (meta["opening_balance"] is not None and
        meta["closing_balance"] is not None):
        expected_closing = (meta["opening_balance"] + meta["all_credit_nominal"]
                            - meta["all_debit_nominal"])
        meta["balance_check"] = ("PASS" if expected_closing == meta["closing_balance"]
                                 else "REVIEW_BALANCE_MISMATCH")
    if (meta["declared_credit_total"] is not None and
        meta["declared_credit_total"] != meta["all_credit_nominal"]):
        meta["balance_check"] = "REVIEW_DECLARED_TOTAL_MISMATCH"
    meta["non_faspay"] = pd.DataFrame(non_faspay)
    columns = ["_TANGGAL_DT", "_TANGGAL_ONLY", "_PERMATA_TXN_DATE", "_CREDIT_NUM",
               "KODE_VA", "JENIS_VA", "SOURCE_BANK", "_BANK_TYPE", "_DESC_VALUE",
               "_PERMATA_VA_PARSE_STATUS", "_PERMATA_SOURCE_ROW", "_PERMATA_REFERENCE_NUMBER",
               "_PERMATA_CUSTOMER_REFERENCE", "_PERMATA_PAYMENT_CHANNEL", "_PERMATA_TIME_PRESENT"]
    out = pd.DataFrame(active, columns=columns)
    if not out.empty:
        out["_TANGGAL_DT"] = pd.to_datetime(out["_TANGGAL_DT"], errors="coerce")
    meta["faspay_credit_count"] = len(out)
    out.attrs["permata_meta"] = meta
    return out


def _permatava_monotonic_pairing(fs, bs):
    """Maximize paired rows, then minimize absolute time difference, with no hard time cutoff."""
    n, m = len(fs), len(bs)
    if n == m:
        return [(i, i) for i in range(n)], False
    if n * m > 10000:
        return [], True  # avoid speculative matching with excessive duplicates

    @lru_cache(maxsize=None)
    def solve(i, j):
        if i == n or j == m:
            return (0, 0.0, (), 1)
        choices = []
        a = solve(i+1, j)
        choices.append((a[0], a[1], a[2], a[3]))
        b = solve(i, j+1)
        choices.append((b[0], b[1], b[2], b[3]))
        c = solve(i+1, j+1)
        diff = abs((fs[i]["_TANGGAL_DT"] - bs[j]["_TANGGAL_DT"]).total_seconds())
        choices.append((c[0]+1, c[1]+diff, ((i,j),)+c[2], c[3]))
        top_count = max(x[0] for x in choices)
        best_cost = min(x[1] for x in choices if x[0] == top_count)
        optimal = [x for x in choices if x[0]==top_count and abs(x[1]-best_cost) < 1e-7]
        multiplicity = min(2, sum(x[3] for x in optimal))
        return optimal[0][0], optimal[0][1], optimal[0][2], multiplicity

    result = solve(0,0)
    return list(result[2]), result[3] > 1


def fast_match_permatava(df_int_valid, df_bank_valid, recon_dates):
    """Strict target-date, VA + expected bank exact, one-to-one and chronological duplicates."""
    fmss = df_int_valid.to_dict("records")
    bank = df_bank_valid.to_dict("records")
    fmap, bmap = defaultdict(list), defaultdict(list)
    for i, row in enumerate(fmss):
        dt = pd.to_datetime(row.get("_TANGGAL_DT"), errors="coerce")
        if pd.isna(dt):
            continue
        key=(dt.date(), str(row["KODE_VA"]), int(row["EXPECTED_BANK"]))
        fmap[key].append(i)
    for i, row in enumerate(bank):
        key=(row["_PERMATA_TXN_DATE"], str(row["KODE_VA"]), int(row["_CREDIT_NUM"]))
        bmap[key].append(i)
    matched, issue_fmss, issue_bank = [], [], []
    consumed_f, consumed_b = set(), set()
    for key in set(fmap) | set(bmap):
        fi = fmap.get(key, [])
        bi = bmap.get(key, [])
        if not fi or not bi:
            continue
        if len(fi) == len(bi) == 1:
            pairs=[(fi[0], bi[0])]
            method="VA_NOMINAL_DATE_UNIQUE"
        else:
            sf = sorted(fi, key=lambda i: (pd.isna(fmss[i].get("_TANGGAL_DT")), fmss[i].get("_TANGGAL_DT")))
            sb = sorted(bi, key=lambda i: (pd.isna(bank[i].get("_TANGGAL_DT")), bank[i].get("_TANGGAL_DT")))
            tsf = [fmss[i]["_TANGGAL_DT"] for i in sf]
            tsb = [bank[i]["_TANGGAL_DT"] for i in sb]
            if (any(pd.isna(t) for t in tsf+tsb) or len(set(tsf)) != len(tsf)
                or len(set(tsb)) != len(tsb)):
                # leave all in audit, do not force a pairing without unique chronology
                for i in fi:
                    x=fmss[i].copy();x["STATUS_MATCH"]="AMBIGUOUS_MATCH - PERMATAVA";issue_fmss.append(x);consumed_f.add(i)
                for i in bi:
                    x=bank[i].copy();x["STATUS_MATCH"]="AMBIGUOUS_MATCH - PERMATAVA";issue_bank.append(x);consumed_b.add(i)
                continue
            sfrows=[fmss[i] for i in sf]; sbrows=[bank[i] for i in sb]
            resolved, is_tied=_permatava_monotonic_pairing(sfrows, sbrows)
            if is_tied:
                for i in fi:
                    x=fmss[i].copy();x["STATUS_MATCH"]="AMBIGUOUS_MATCH - PERMATAVA";issue_fmss.append(x);consumed_f.add(i)
                for i in bi:
                    x=bank[i].copy();x["STATUS_MATCH"]="AMBIGUOUS_MATCH - PERMATAVA";issue_bank.append(x);consumed_b.add(i)
                continue
            pairs=[(sf[i],sb[j]) for i,j in resolved]
            method="TIME_RESOLVED"
        for i,j in pairs:
            if i in consumed_f or j in consumed_b:
                raise AssertionError("Permata: bank/FMSS row reused in one-to-one matching")
            f=fmss[i].copy();b=bank[j]
            f.update({"MATCH_MUTASI_KREDIT": b["_CREDIT_NUM"],
                      "MATCH_DESK_TRAN": b["_DESC_VALUE"],
                      "MATCH_BANK_DATETIME": b.get("_TANGGAL_DT"),
                      "MATCH_BANK_SOURCE_ROW": b.get("_PERMATA_SOURCE_ROW"),
                      "SOURCE_BANK": "PERMATAVA", "BANK_TYPE": "PERMATAVA",
                      "STATUS_MATCH": "MATCHED", "MATCH_METHOD": method,
                      "MATCH_CONFIDENCE": "HIGH"})
            matched.append(f); consumed_f.add(i); consumed_b.add(j)
    for i,f in enumerate(fmss):
        if i not in consumed_f:
            x=f.copy();x["STATUS_MATCH"]="FMSS_ONLY";issue_fmss.append(x)
    for j,b in enumerate(bank):
        if j not in consumed_b:
            x=b.copy();x["STATUS_MATCH"]="BANK_ONLY_CANDIDATE - PERMATAVA";issue_bank.append(x)
    return pd.DataFrame(matched), pd.DataFrame(issue_fmss), pd.DataFrame(issue_bank)


def apply_permatava_h0_coverage_guard(df_matched, df_selisih_int, df_selisih_bnk,
                                      df_int_valid, df_bank_valid, fmss_filename,
                                      recon_mode):
    """
    H0 only. Because Permata statement lacks export time, do NOT claim confirmed
    bank freshness from last transaction alone. Quarantine only unmatched rows
    in the observed trailing edge, visibly labelled COVERAGE UNVERIFIED.
    Exact matching never changed and historical runs are unaffected.
    """
    meta={"mode":recon_mode, "bank_snapshot_verified":False,
          "coverage_status":"BANK_SNAPSHOT_TIME_UNVERIFIED",
          "fmss_snapshot":extract_h0_snapshot_datetime_from_filename(fmss_filename),
          "bank_snapshot":None, "last_bank_transaction":None,
          "last_fmss_transaction":None, "safety_window_seconds":None,
          "observed_lag_median_seconds":None, "observed_lag_p95_seconds":None,
          "pending_bank_count":0,"pending_fmss_count":0}
    empty_int = pd.DataFrame(columns=list(df_selisih_int.columns) if not df_selisih_int.empty else list(df_int_valid.columns))
    empty_bank = pd.DataFrame(columns=list(df_selisih_bnk.columns) if not df_selisih_bnk.empty else list(df_bank_valid.columns))
    if recon_mode != "H0":
        meta["coverage_status"]="HISTORICAL_NO_H0_GUARD"
        return df_selisih_int,df_selisih_bnk,empty_int,empty_bank,meta
    latest_bank = pd.to_datetime(df_bank_valid.get("_TANGGAL_DT", pd.Series(dtype="datetime64[ns]")),errors="coerce").dropna()
    latest_fmss = pd.to_datetime(df_int_valid.get("_TANGGAL_DT", pd.Series(dtype="datetime64[ns]")),errors="coerce").dropna()
    if not latest_bank.empty: meta["last_bank_transaction"]=latest_bank.max()
    if not latest_fmss.empty: meta["last_fmss_transaction"]=latest_fmss.max()
    lags=[]
    if not df_matched.empty and "MATCH_BANK_DATETIME" in df_matched.columns:
        left=pd.to_datetime(df_matched["_TANGGAL_DT"],errors="coerce")
        right=pd.to_datetime(df_matched["MATCH_BANK_DATETIME"],errors="coerce")
        lag=(left-right).dt.total_seconds().dropna()
        lags=[float(t) for t in lag if -60 <= t <= 600]
    # Observed lag determines only an edge-safety window, NEVER a matching cutoff.
    if lags:
        p95=float(pd.Series(lags).quantile(.95))
        meta["observed_lag_median_seconds"]=round(float(statistics.median(lags)),3)
        meta["observed_lag_p95_seconds"]=round(p95,3)
        safety=max(60, int(max(0,p95)+20 + .999))
    else:
        safety=60
    meta["safety_window_seconds"]=safety
    if latest_bank.empty or latest_fmss.empty:
        meta["coverage_status"]="INSUFFICIENT_OBSERVED_TRANSACTIONS"
        return df_selisih_int,df_selisih_bnk,empty_int,empty_bank,meta
    # Last event is only an observed boundary, NOT a verified export timestamp.
    fmss_edge=latest_bank.max()-timedelta(seconds=safety)
    bank_edge=latest_fmss.max()-timedelta(seconds=safety)
    meta["fmss_observed_review_edge"]=fmss_edge
    meta["bank_observed_review_edge"]=bank_edge
    if not df_selisih_int.empty and "STATUS_MATCH" in df_selisih_int.columns:
        times=pd.to_datetime(df_selisih_int.get("_TANGGAL_DT"),errors="coerce")
        mask=(df_selisih_int["STATUS_MATCH"].astype(str).eq("FMSS_ONLY")
              & times.notna() & (times > fmss_edge))
        pending_int=df_selisih_int.loc[mask].copy()
        df_selisih_int=df_selisih_int.loc[~mask].copy()
    else: pending_int=empty_int.copy()
    if not df_selisih_bnk.empty and "STATUS_MATCH" in df_selisih_bnk.columns:
        times=pd.to_datetime(df_selisih_bnk.get("_TANGGAL_DT"),errors="coerce")
        # FMSS export filename, when present, is actual snapshot proof. Using its
        # end instead of last FMSS event avoids falsely deferring old bank issues.
        fmss_snapshot=meta["fmss_snapshot"]
        threshold=(max(bank_edge, pd.Timestamp(fmss_snapshot)-timedelta(seconds=safety))
                   if pd.notna(fmss_snapshot) else bank_edge)
        mask=(df_selisih_bnk["STATUS_MATCH"].astype(str).eq("BANK_ONLY_CANDIDATE - PERMATAVA")
              & times.notna() & (times > threshold))
        pending_bank=df_selisih_bnk.loc[mask].copy()
        df_selisih_bnk=df_selisih_bnk.loc[~mask].copy()
    else: pending_bank=empty_bank.copy()
    if not pending_int.empty:
        pending_int["STATUS_MATCH"]="PENDING_BANK_COVERAGE_REVIEW - PERMATAVA"
        pending_int["PENDING_REASON"]="H0: belum ada bukti jam ekspor mutasi Permata; unmatched berada di tepi transaksi bank teramati."
    if not pending_bank.empty:
        pending_bank["STATUS_MATCH"]="PENDING_FMSS_UPDATE - PERMATAVA"
        pending_bank["PENDING_REASON"]="H0: transaksi bank terlalu dekat dengan coverage/snapshot FMSS."
    meta["pending_bank_count"]=len(pending_int)
    meta["pending_fmss_count"]=len(pending_bank)
    return df_selisih_int,df_selisih_bnk,pending_int,pending_bank,meta


# ============================================================
# FAST BANK FILE PROCESSOR
# ============================================================

def prepare_bank_dataframe(
    uploaded_file,
    recon_dates,
    source_bank
):
    """
    Load dan normalisasi file bank.
    Logic matching tidak diubah.
    """

    df = read_uploaded_file(
        uploaded_file
    )

    col_credit = find_column(
        df,
        [
            "MUTASI_KREDIT",
            "mutasi_kredit",
            "KREDIT",
            "kredit"
        ]
    )

    col_desc = find_column(
        df,
        [
            "DESK_TRAN",
            "desk_tran",
            "KETERANGAN",
            "keterangan",
            "DESCRIPTION",
            "description"
        ]
    )

    col_date = find_column(
        df,
        [
            "TGL_TRAN",
            "tgl_tran",
            "TANGGAL_TRAN",
            "tanggal_tran",
            "TANGGAL",
            "tanggal"
        ]
    )

    df = df.copy()

    # --------------------------------------------------------
    # DATE
    # --------------------------------------------------------

    df["_TANGGAL_DT"] = parse_datetime(
        df[col_date]
    )

    # --------------------------------------------------------
    # CREDIT
    # --------------------------------------------------------

    df["_CREDIT_NUM"] = clean_numeric(
        df[col_credit]
    )

    # --------------------------------------------------------
    # FILTER TANGGAL
    # --------------------------------------------------------

    # Menggunakan normalized datetime agar lebih cepat
    recon_datetime = pd.to_datetime(
        recon_dates
    )

    df["_TANGGAL_ONLY"] = (
        df["_TANGGAL_DT"]
        .dt.normalize()
    )

    df = df[
        df["_TANGGAL_ONLY"].isin(
            recon_datetime
        )
    ].copy()

    # --------------------------------------------------------
    # HANYA UANG MASUK
    # --------------------------------------------------------

    df = df[
        df["_CREDIT_NUM"] > 0
    ].copy()

    # --------------------------------------------------------
    # BANK TYPE
    # --------------------------------------------------------

    df["_BANK_TYPE"] = (
        df[col_desc]
        .astype("string")
        .fillna("")
        .str.upper()
    )

    # Tetap menggunakan klasifikasi yang sama
    df["_BANK_TYPE"] = (
        df[col_desc]
        .apply(classify_bank_transaction)
    )

    # --------------------------------------------------------
    # VA
    # --------------------------------------------------------

    df["KODE_VA"] = extract_va_series(
        df[col_desc]
    )

    df["JENIS_VA"] = classify_va_series(
        df["KODE_VA"]
    )

    # --------------------------------------------------------
    # SOURCE
    # --------------------------------------------------------

    df["SOURCE_BANK"] = source_bank

    # --------------------------------------------------------
    # SIMPAN DESCRIPTION
    # agar tidak perlu mencari nama kolom lagi
    # ketika matching
    # --------------------------------------------------------

    df["_DESC_VALUE"] = (
        df[col_desc]
        .astype(str)
    )

    return df


# ============================================================
# FAST MATCHING ENGINE
# ============================================================

def fast_match(
    df_int_valid,
    df_bank_valid
):
    """
    Matching 1-to-1 berbasis dictionary.

    LOGIC SAMA:
        KODE_VA harus sama
        EXPECTED_BANK harus sama dengan CREDIT BANK

    Perbedaan:
        Tidak lagi melakukan nested loop.
    """

    # --------------------------------------------------------
    # BANK RECORDS
    # --------------------------------------------------------

    bank_records = (
        df_bank_valid
        .to_dict("records")
    )

    # --------------------------------------------------------
    # INDEX BANK
    #
    # key:
    #   (KODE_VA, CREDIT)
    #
    # value:
    #   queue index bank
    #
    # deque dipakai agar duplicate transaction
    # tetap diproses 1-to-1 sesuai urutan.
    # --------------------------------------------------------

    bank_index = defaultdict(
        deque
    )

    for idx, bank_row in enumerate(
        bank_records
    ):

        key = (
            str(bank_row["KODE_VA"]),
            float(bank_row["_CREDIT_NUM"])
        )

        bank_index[key].append(
            idx
        )

    # --------------------------------------------------------
    # TRACK BANK YANG SUDAH MATCH
    # --------------------------------------------------------

    matched_bank_indexes = set()

    matched = []
    unmatched_internal = []

    # --------------------------------------------------------
    # FMSS RECORDS
    # --------------------------------------------------------

    int_records = (
        df_int_valid
        .to_dict("records")
    )

    # --------------------------------------------------------
    # MATCH
    # --------------------------------------------------------

    for int_row in int_records:

        key = (
            str(int_row["KODE_VA"]),
            float(int_row["EXPECTED_BANK"])
        )

        queue = bank_index.get(
            key
        )

        # ----------------------------------------------------
        # MATCH FOUND
        # ----------------------------------------------------

        if queue:

            bank_idx = queue.popleft()

            bank_row = (
                bank_records[
                    bank_idx
                ]
            )

            matched_bank_indexes.add(
                bank_idx
            )

            record = int_row.copy()

            record["MATCH_MUTASI_KREDIT"] = (
                bank_row["_CREDIT_NUM"]
            )

            record["MATCH_DESK_TRAN"] = (
                bank_row.get(
                    "_DESC_VALUE",
                    ""
                )
            )

            record["SOURCE_BANK"] = (
                bank_row.get(
                    "SOURCE_BANK",
                    ""
                )
            )

            record["BANK_TYPE"] = (
                bank_row.get(
                    "_BANK_TYPE",
                    ""
                )
            )

            record["STATUS_MATCH"] = (
                "MATCHED"
            )

            matched.append(
                record
            )

        # ----------------------------------------------------
        # FMSS ONLY
        # ----------------------------------------------------

        else:

            record = int_row.copy()

            record["STATUS_MATCH"] = (
                "FMSS_ONLY"
            )

            unmatched_internal.append(
                record
            )

    # --------------------------------------------------------
    # BANK ONLY
    #
    # Tetap berdasarkan urutan asli file bank.
    # --------------------------------------------------------

    unmatched_bank = []

    for idx, bank_row in enumerate(
        bank_records
    ):

        if idx in matched_bank_indexes:
            continue

        record = bank_row.copy()

        record["STATUS_MATCH"] = (
            classify_issue_bank(
                bank_row.get(
                    "_BANK_TYPE",
                    ""
                )
            )
        )

        unmatched_bank.append(
            record
        )

    # --------------------------------------------------------
    # DATAFRAME
    # --------------------------------------------------------

    df_matched = pd.DataFrame(
        matched
    )

    df_selisih_int = pd.DataFrame(
        unmatched_internal
    )

    df_selisih_bnk = pd.DataFrame(
        unmatched_bank
    )

    return (
        df_matched,
        df_selisih_int,
        df_selisih_bnk
    )



# ============================================================
# INDOMARET ENGINE — DEDICATED NON-VA RECONCILIATION
# ============================================================
# Matching utama (STRONG):
#   source.bill_info1 == FMSS ref-1
#   source.id_transaksi == FMSS ref-2
#   source.nominal == FMSS.nominal
#
# Engine ini sengaja TERPISAH dari KODE_VA dan tidak mengubah engine bank/VA.
# H0 memakai dynamic posting window dari latency matched hari itu; tidak ada
# hardcode jam cutoff/scheduler INDOMARET.

INDOMARET_PRODUCT_ID = "SCPIINDMRT"
INDOMARET_FMSS_REGEX = re.compile(
    r"(?i)PAYMENT\s*CODE\s*=\s*INDOMARET\s*-\s*(\d+)(?:\s+(\d+))?"
)
INDOMARET_PENDING_MIN_SECONDS = 60
INDOMARET_PENDING_MAX_SECONDS = 900
INDOMARET_PENDING_FALLBACK_SECONDS = 300


def _indomaret_id_text(value):
    if value is None or pd.isna(value):
        return None
    text_value = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text_value):
        text_value = text_value.split(".", 1)[0]
    digits = re.sub(r"\D", "", text_value)
    return digits or None


def _read_indomaret_uploaded_file(uploaded_file):
    """CSV tolerant terhadap trailing delimiter/extra empty columns; XLSX tetap pandas."""
    name = str(getattr(uploaded_file, "name", "")).lower()
    uploaded_file.seek(0)
    if name.endswith(".xlsx"):
        return pd.read_excel(uploaded_file)

    raw = uploaded_file.read()
    uploaded_file.seek(0)
    if isinstance(raw, bytes):
        text_value = _bcava_decode_bytes(raw)
    else:
        text_value = str(raw)

    # Pilih delimiter dari header agar isi keterangan tidak menipu Sniffer.
    header = text_value.splitlines()[0] if text_value else ""
    candidates = [",", ";", "\t", "|"]
    delimiter = max(candidates, key=lambda d: header.count(d)) if header else ","
    if header.count(delimiter) == 0:
        delimiter = ","

    reader = csv.DictReader(io.StringIO(text_value, newline=""), delimiter=delimiter)
    rows = []
    for row in reader:
        clean = {}
        for key, value in (row or {}).items():
            if key is None:
                continue
            clean[str(key).strip()] = value
        rows.append(clean)
    return pd.DataFrame(rows)


def _extract_indomaret_fmss_refs(value):
    if value is None or pd.isna(value):
        return (None, None)
    match = INDOMARET_FMSS_REGEX.search(str(value))
    if not match:
        return (None, None)
    return (_indomaret_id_text(match.group(1)), _indomaret_id_text(match.group(2)))


def prepare_indomaret_source_dataframe(uploaded_file):
    df = _read_indomaret_uploaded_file(uploaded_file).copy()
    if df.empty:
        raise ValueError("File source INDOMARET kosong.")

    col_id = find_column(df, ["id_transaksi", "ID_TRANSAKSI"])
    col_ref = find_column(df, ["bill_info1", "BILL_INFO1"])
    col_nom = find_column(df, ["nominal", "NOMINAL"])
    col_time = find_column(df, ["time_response", "TIME_RESPONSE"])
    col_status = find_column(df, ["status", "STATUS"])
    col_product = find_column(df, ["id_produk", "ID_PRODUK"])
    col_type = find_column(df, ["jenis_transaksi", "JENIS_TRANSAKSI"])
    col_resp = find_column(df, ["response_code", "RESPONSE_CODE"], required=False)
    col_bill17 = find_column(df, ["bill_info17", "BILL_INFO17"], required=False)

    status = normalize_fmss_status_series(df[col_status])
    product = df[col_product].astype("string").str.strip().str.upper()
    trx_type = df[col_type].astype("string").str.strip().str.upper()
    scope = status.eq("SUKSES") & product.eq(INDOMARET_PRODUCT_ID) & trx_type.eq("PAYMENT")

    if col_resp is not None:
        resp = df[col_resp].astype("string").str.strip().str.upper()
        resp_num = pd.to_numeric(df[col_resp], errors="coerce")
        scope &= (resp.isin(["00", "0", "0.0"]) | resp_num.eq(0))

    df = df.loc[scope].copy()
    if df.empty:
        raise ValueError("Tidak ada transaksi source INDOMARET sukses dalam file.")

    df["SOURCE_TRANSACTION_ID"] = df[col_id].apply(_indomaret_id_text)
    df["SOURCE_PAYMENT_REF"] = df[col_ref].apply(_indomaret_id_text)
    df["NOMINAL_ASLI"] = clean_numeric(df[col_nom])
    df["_TANGGAL_DT"] = parse_briva_datetime(df[col_time])
    df["SOURCE_STATUS"] = "SUKSES"
    df["SOURCE_PRODUCT"] = INDOMARET_PRODUCT_ID
    df["SOURCE_ROW"] = range(1, len(df) + 1)

    if col_bill17 is not None:
        df["SOURCE_BILL_INFO17"] = df[col_bill17].apply(_indomaret_id_text)
    else:
        df["SOURCE_BILL_INFO17"] = None

    valid = (
        df["SOURCE_TRANSACTION_ID"].notna()
        & df["SOURCE_PAYMENT_REF"].notna()
        & df["_TANGGAL_DT"].notna()
        & df["NOMINAL_ASLI"].gt(0)
    )
    df_valid = df.loc[valid].copy()
    df_invalid = df.loc[~valid].copy()
    if not df_invalid.empty:
        df_invalid["STATUS_MATCH"] = "INVALID_SOURCE - INDOMARET"

    return df_valid.reset_index(drop=True), df_invalid.reset_index(drop=True)


def prepare_indomaret_fmss_dataframe(uploaded_file, recon_dates):
    df = _read_indomaret_uploaded_file(uploaded_file).copy()
    if df.empty:
        raise ValueError("File FMSS kosong.")

    col_status = find_column(df, ["status", "STATUS"])
    col_desc = find_column(df, ["keterangan", "KETERANGAN", "description", "DESKRIPSI"])
    col_nom = find_column(df, ["nominal", "NOMINAL", "amount", "AMOUNT"])
    col_dt = find_column(df, ["tanggal_transfer", "TANGGAL_TRANSFER", "tanggal_transaksi", "TANGGAL_TRANSAKSI"])
    col_dep = find_column(df, ["id_deposit", "ID_DEPOSIT"], required=False)
    col_outlet = find_column(df, ["id_outlet", "ID_OUTLET"], required=False)
    col_owner = find_column(df, ["nama_pemilik", "NAMA_PEMILIK"], required=False)

    status = normalize_fmss_status_series(df[col_status])
    desc = df[col_desc].fillna("").astype(str)
    scope = status.eq("SUKSES") & desc.str.contains("INDOMARET", case=False, regex=False)
    df = df.loc[scope].copy()

    refs = df[col_desc].apply(_extract_indomaret_fmss_refs)
    df["FMSS_PAYMENT_REF"] = refs.apply(lambda x: x[0])
    df["FMSS_TRANSACTION_ID"] = refs.apply(lambda x: x[1])
    df["FMSS_NOMINAL"] = clean_numeric(df[col_nom])
    df["FMSS_DATETIME"] = parse_briva_datetime(normalize_fmss_datetime_source(df[col_dt]))
    df["FMSS_DESCRIPTION"] = df[col_desc].astype(str)
    df["FMSS_ID_DEPOSIT"] = df[col_dep].astype("string").str.strip() if col_dep else ""
    df["FMSS_ID_OUTLET"] = df[col_outlet].astype("string").str.strip() if col_outlet else ""
    df["FMSS_NAMA_PEMILIK"] = df[col_owner].astype("string").str.strip() if col_owner else ""
    df["FMSS_ROW"] = range(1, len(df) + 1)

    target_dates = {pd.Timestamp(d).date() for d in (recon_dates or [])}
    search_dates = set(target_dates)
    for d in target_dates:
        search_dates.add(d + timedelta(days=1))

    dt_date = pd.to_datetime(df["FMSS_DATETIME"], errors="coerce").dt.date
    df = df.loc[dt_date.isin(search_dates) | dt_date.isna()].copy()

    valid = (
        df["FMSS_PAYMENT_REF"].notna()
        & df["FMSS_DATETIME"].notna()
        & df["FMSS_NOMINAL"].gt(0)
    )
    # ref-2 boleh kosong agar fallback HIGH masih mungkin dijalankan.
    df_valid = df.loc[valid].copy()
    df_invalid = df.loc[~valid].copy()
    if not df_invalid.empty:
        df_invalid["STATUS_MATCH"] = "INVALID_FMSS_FORMAT - INDOMARET"

    return df_valid.reset_index(drop=True), df_invalid.reset_index(drop=True)


def _indomaret_dynamic_pending_window(df_matched):
    fallback = INDOMARET_PENDING_FALLBACK_SECONDS
    meta = {"sample_count": 0, "p95": None, "p99": None, "median": None, "source": "FALLBACK"}
    if df_matched is None or df_matched.empty:
        return fallback, meta

    source_dt = pd.to_datetime(df_matched.get("_TANGGAL_DT"), errors="coerce")
    fmss_dt = pd.to_datetime(df_matched.get("MATCH_FMSS_DATETIME"), errors="coerce")
    lag = (fmss_dt - source_dt).dt.total_seconds()
    lag = lag[lag.notna() & lag.ge(0) & lag.le(86400)].astype(float)
    if lag.empty:
        return fallback, meta

    meta["sample_count"] = int(len(lag))
    meta["median"] = float(lag.median())
    meta["p95"] = float(lag.quantile(0.95))
    meta["p99"] = float(lag.quantile(0.99))

    if len(lag) >= 30:
        seconds = meta["p99"] + 15
        meta["source"] = "P99+BUFFER"
    elif len(lag) >= 10:
        seconds = meta["p95"] + 30
        meta["source"] = "P95+BUFFER"
    elif len(lag) >= 5:
        mad = float((lag - lag.median()).abs().median())
        seconds = max(meta["p95"], meta["median"] + 3 * 1.4826 * mad) + 30
        meta["source"] = "ROBUST_SMALL_SAMPLE"
    else:
        seconds = fallback

    seconds = int(round(max(INDOMARET_PENDING_MIN_SECONDS, min(INDOMARET_PENDING_MAX_SECONDS, seconds))))
    return seconds, meta


INDOMARET_ENGINE_VERSION = "2.0.0"


def _indomaret_concat(frames):
    nonempty = [f for f in frames if isinstance(f, pd.DataFrame) and not f.empty]
    return pd.concat(nonempty, ignore_index=True, sort=False) if nonempty else pd.DataFrame()


def _indomaret_read_fmss_files(files, dates):
    """Gabungkan laporan D dan D+1; hapus overlap identik antarfile saja.
    Duplikasi dalam satu file dan ID deposit sama dengan data berbeda tetap untuk audit.
    """
    from collections import Counter
    files = list(files) if isinstance(files, (list, tuple)) else [files]
    if not files:
        raise ValueError("Upload minimal satu file FMSS.")
    seen_files, max_occurrences = set(), Counter()
    frames, invalids, report_meta = [], [], []
    for f in files:
        f.seek(0); raw = f.read(); f.seek(0)
        signature = hashlib.sha256(raw if isinstance(raw, bytes) else raw.encode()).hexdigest()
        if signature in seen_files:
            continue
        seen_files.add(signature)
        valid, invalid = prepare_indomaret_fmss_dataframe(f, dates)
        name = getattr(f, "name", "FMSS")
        snapshot = extract_h0_snapshot_datetime_from_filename(name)
        # Exact canonical transaction, including deposit ID. Missing IDs are never deduplicated.
        seen_here = Counter(); keep = []
        for _, row in valid.iterrows():
            dep = str(row.get("FMSS_ID_DEPOSIT", "")).strip().strip('"')
            key = (dep, row.get("FMSS_PAYMENT_REF"), row.get("FMSS_TRANSACTION_ID"),
                   row.get("FMSS_NOMINAL"), row.get("FMSS_DATETIME"),
                   row.get("FMSS_ID_OUTLET"), row.get("FMSS_DESCRIPTION"))
            # pd.NA in a hash key is unsafe for equality. Canonicalize to strings.
            key = tuple("" if pd.isna(x) else str(x) for x in key)
            seen_here[key] += 1
            keep.append(not dep or dep in {"<NA>", "nan", "None"} or seen_here[key] > max_occurrences[key])
        for k,v in seen_here.items():
            max_occurrences[k] = max(max_occurrences[k], v)
        report_meta.append({"FILE": name, "EXPORT_TIME": snapshot, "VALID_IN_SCOPE": len(valid),
                            "INVALID_IN_SCOPE": len(invalid), "OVERLAP_REMOVED": len(valid)-sum(keep),
                            "OBSERVED_START": valid["FMSS_DATETIME"].min(), "OBSERVED_END": valid["FMSS_DATETIME"].max()})
        valid = valid.loc[keep].copy(); valid["FMSS_SOURCE_FILE"] = name
        invalid = invalid.copy(); invalid["FMSS_SOURCE_FILE"] = name
        frames.append(valid); invalids.append(invalid)
    return (pd.concat(frames, ignore_index=True, sort=False),
            _indomaret_concat(invalids), pd.DataFrame(report_meta))


def _indomaret_performance_v2(matched):
    """Satu klasifikasi per matched, termasuk cross-day. Baseline per tanggal source.
    Batch adalah pola waktu, bukan diagnosis penyebab atau SLA resmi.
    """
    work = matched.copy().reset_index(drop=True)
    if work.empty:
        return work, pd.DataFrame(), pd.DataFrame()
    src = pd.to_datetime(work["_TANGGAL_DT"], errors="coerce")
    dst = pd.to_datetime(work["MATCH_FMSS_DATETIME"], errors="coerce")
    lag = (dst-src).dt.total_seconds()
    work["POSTING_LATENCY_SECONDS"] = lag
    work["PERFORMANCE_CLASS"] = "TIME_ANOMALY"
    work["BATCH_ID"] = ""
    work["SLOW_THRESHOLD_SECONDS"] = float("nan")
    valid = src.notna() & dst.notna() & lag.ge(0)
    strong = work["MATCH_CONFIDENCE"].eq("STRONG")
    work.loc[valid & ~strong, "PERFORMANCE_CLASS"] = "PAIRING_REVIEW"
    eligible = valid & strong
    same_day = src.dt.date.eq(dst.dt.date)
    work.loc[eligible & same_day, "PERFORMANCE_CLASS"] = "BASELINE_INSUFFICIENT"
    work.loc[eligible & ~same_day, "PERFORMANCE_CLASS"] = "CROSS_DAY_REVIEW"
    batches, daily = [], []
    for day in sorted(src.dropna().dt.date.unique()):
        day_mask = eligible & src.dt.date.eq(day)
        base = lag.loc[day_mask & same_day]
        # Robust baseline: upper quartile / MAD, not P95 of a contaminated population.
        if len(base) >= 10:
            median = float(base.median()); q25, q75 = base.quantile([.25,.75])
            mad = float((base-median).abs().median())
            threshold = max(2*median, float(q75+3*(q75-q25)), median+6*1.4826*mad, 1.0)
            work.loc[day_mask, "SLOW_THRESHOLD_SECONDS"] = threshold
            work.loc[day_mask & same_day & lag.le(threshold), "PERFORMANCE_CLASS"] = "NORMAL"
            work.loc[day_mask & lag.gt(threshold), "PERFORMANCE_CLASS"] = "ISOLATED_OUTLIER"
            slow = work.loc[day_mask & lag.gt(threshold)].sort_values("MATCH_FMSS_DATETIME")
            # Adaptive proximity in release time; this is a duration guard, never a clock-hour rule.
            split_seconds = max(1.0, min(600.0, median*2))
            if not slow.empty:
                groups = slow["MATCH_FMSS_DATETIME"].diff().dt.total_seconds().gt(split_seconds).cumsum()
                for _, cluster in slow.groupby(groups, sort=False):
                    if len(cluster) < 5:
                        continue
                    ss, se = cluster["_TANGGAL_DT"].min(), cluster["_TANGGAL_DT"].max()
                    rs, re_ = cluster["MATCH_FMSS_DATETIME"].min(), cluster["MATCH_FMSS_DATETIME"].max()
                    source_span, release_span = (se-ss).total_seconds(), (re_-rs).total_seconds()
                    # Require material latency separation + substantial release compression.
                    if source_span <= 0 or release_span > .35*source_span or cluster["POSTING_LATENCY_SECONDS"].median() < 3*max(median, 1):
                        continue
                    batch_id = f"{day}-B{len(batches)+1}"
                    work.loc[cluster.index, "PERFORMANCE_CLASS"] = "INFERRED_BATCH_DELAY"
                    work.loc[cluster.index, "BATCH_ID"] = batch_id
                    batches.append({"BATCH_ID": batch_id, "SOURCE_DATE": day, "SOURCE_START": ss, "SOURCE_END": se,
                                    "RELEASE_START": rs, "RELEASE_END": re_, "NOMINAL": cluster["NOMINAL_ASLI"].sum(),
                                    "CROSS_DAY_COUNT": int((~same_day.loc[cluster.index]).sum()),
                                    **_posting_stats(cluster["POSTING_LATENCY_SECONDS"])})
        daily.append({"DATE": day, "BASELINE_SAMPLES": len(base),
                      "SLOW_THRESHOLD_SECONDS": float(work.loc[day_mask,"SLOW_THRESHOLD_SECONDS"].iloc[0]) if day_mask.any() else None})
    return work, pd.DataFrame(batches), pd.DataFrame(daily)


def reconcile_indomaret(source_file, fmss_file, fmss_coverage_verified=False, source_coverage_verified=False, now_value=None):
    source, invalid_source = prepare_indomaret_source_dataframe(source_file)
    recon_dates = sorted(source["_TANGGAL_DT"].dt.date.dropna().unique())
    if not recon_dates:
        raise ValueError("Tanggal transaksi INDOMARET tidak ditemukan.")

    fmss, invalid_fmss, fmss_files_meta = _indomaret_read_fmss_files(fmss_file, recon_dates)
    recon_now = now_value or get_jakarta_now()
    today = recon_now.date()
    recon_mode = "MIXED" if today in recon_dates and len(recon_dates)>1 else get_recon_mode(recon_dates, recon_now)
    if any(d > today for d in recon_dates):
        raise ValueError("Tanggal transaksi source berada di masa depan; verifikasi file.")

    s_records = source.to_dict("records")
    f_records = fmss.to_dict("records")
    used_s, used_f = set(), set()
    matched, mismatches, conflicts, ambiguous = [], [], [], []

    s_pair = defaultdict(list)
    f_pair = defaultdict(list)
    for i, r in enumerate(s_records):
        s_pair[(r.get("SOURCE_PAYMENT_REF"), r.get("SOURCE_TRANSACTION_ID"))].append(i)
    for i, r in enumerate(f_records):
        if r.get("FMSS_PAYMENT_REF") and r.get("FMSS_TRANSACTION_ID"):
            f_pair[(r.get("FMSS_PAYMENT_REF"), r.get("FMSS_TRANSACTION_ID"))].append(i)

    def add_match(si, fi, method, confidence):
        srow, frow = s_records[si], f_records[fi]
        rec = dict(srow)
        rec.update({
            "FMSS_PAYMENT_REF": frow.get("FMSS_PAYMENT_REF"),
            "FMSS_TRANSACTION_ID": frow.get("FMSS_TRANSACTION_ID"),
            "MATCH_FMSS_DATETIME": frow.get("FMSS_DATETIME"),
            "MATCH_FMSS_NOMINAL": frow.get("FMSS_NOMINAL"),
            "FMSS_ID_DEPOSIT": frow.get("FMSS_ID_DEPOSIT"),
            "FMSS_ID_OUTLET": frow.get("FMSS_ID_OUTLET"),
            "FMSS_NAMA_PEMILIK": frow.get("FMSS_NAMA_PEMILIK"),
            "FMSS_DESCRIPTION": frow.get("FMSS_DESCRIPTION"),
            "MATCH_METHOD": method,
            "MATCH_CONFIDENCE": confidence,
            "STATUS_MATCH": "MATCHED",
        })
        src_dt = pd.to_datetime(rec.get("_TANGGAL_DT"), errors="coerce")
        dst_dt = pd.to_datetime(rec.get("MATCH_FMSS_DATETIME"), errors="coerce")
        rec["POSTING_LATENCY_SECONDS"] = (
            (dst_dt - src_dt).total_seconds()
            if pd.notna(src_dt) and pd.notna(dst_dt) else None
        )
        rec["DATE_RELATION"] = (
            "SAME_DAY" if pd.notna(src_dt) and pd.notna(dst_dt) and src_dt.date() == dst_dt.date()
            else "CROSS_DAY"
        )
        matched.append(rec)
        used_s.add(si); used_f.add(fi)

    # Level A: dual-reference exact. Duplicate exact pair tidak auto-match.
    for key in set(s_pair).intersection(f_pair):
        sis, fis = s_pair[key], f_pair[key]
        if len(sis) != 1 or len(fis) != 1:
            for fi in fis:
                rec = dict(f_records[fi]); rec["STATUS_MATCH"] = "AMBIGUOUS_REFERENCE - INDOMARET"; ambiguous.append(rec); used_f.add(fi)
            continue
        si, fi = sis[0], fis[0]
        if float(s_records[si].get("NOMINAL_ASLI", 0)) == float(f_records[fi].get("FMSS_NOMINAL", 0)):
            add_match(si, fi, "DUAL_REFERENCE_NOMINAL", "STRONG")
        else:
            rec = dict(s_records[si])
            rec.update({
                "FMSS_PAYMENT_REF": f_records[fi].get("FMSS_PAYMENT_REF"),
                "FMSS_TRANSACTION_ID": f_records[fi].get("FMSS_TRANSACTION_ID"),
                "FMSS_NOMINAL": f_records[fi].get("FMSS_NOMINAL"),
                "FMSS_DATETIME": f_records[fi].get("FMSS_DATETIME"),
                "STATUS_MATCH": "NOMINAL_MISMATCH - INDOMARET",
            })
            mismatches.append(rec); used_s.add(si); used_f.add(fi)

    # Remaining lookup maps for conflict/fallback checks.
    def remaining_source_map(field):
        result = defaultdict(list)
        for i, r in enumerate(s_records):
            if i not in used_s and r.get(field):
                result[r.get(field)].append(i)
        return result

    # Level B/C: fallback hanya bila salah satu FMSS reference benar-benar kosong.
    for fi, frow in enumerate(f_records):
        if fi in used_f:
            continue
        ref1, ref2 = frow.get("FMSS_PAYMENT_REF"), frow.get("FMSS_TRANSACTION_ID")
        ref1_map = remaining_source_map("SOURCE_PAYMENT_REF")
        ref2_map = remaining_source_map("SOURCE_TRANSACTION_ID")

        if ref1 and ref2:
            a = ref1_map.get(ref1, [])
            b = ref2_map.get(ref2, [])
            if a or b:
                rec = dict(frow)
                rec["STATUS_MATCH"] = "REFERENCE_CONFLICT - INDOMARET"
                rec["CONFLICT_REF1_SOURCE_COUNT"] = len(a)
                rec["CONFLICT_REF2_SOURCE_COUNT"] = len(b)
                conflicts.append(rec); used_f.add(fi)
            continue

        candidates = []
        method = None
        if ref2 and not ref1:
            candidates = ref2_map.get(ref2, [])
            method = "TRANSACTION_ID_NOMINAL_UNIQUE"
        elif ref1 and not ref2:
            candidates = ref1_map.get(ref1, [])
            method = "PAYMENT_REF_NOMINAL_UNIQUE"

        nominal_candidates = [
            si for si in candidates
            if float(s_records[si].get("NOMINAL_ASLI", 0)) == float(frow.get("FMSS_NOMINAL", 0))
        ]
        if len(nominal_candidates) == 1:
            add_match(nominal_candidates[0], fi, method, "HIGH")
        elif len(nominal_candidates) > 1:
            rec = dict(frow); rec["STATUS_MATCH"] = "AMBIGUOUS_FALLBACK - INDOMARET"; ambiguous.append(rec); used_f.add(fi)

    source_only = []
    for si, srow in enumerate(s_records):
        if si not in used_s:
            rec = dict(srow); rec["STATUS_MATCH"] = "INDOMARET_ONLY"; source_only.append(rec)

    fmss_only = []
    for fi, frow in enumerate(f_records):
        if fi not in used_f:
            rec = dict(frow); rec["STATUS_MATCH"] = "FMSS_ONLY - INDOMARET"; fmss_only.append(rec)

    df_matched = pd.DataFrame(matched)
    df_source_only = pd.DataFrame(source_only)
    df_fmss_only = pd.DataFrame(fmss_only)
    df_mismatch = pd.DataFrame(mismatches)
    df_conflict = pd.DataFrame(conflicts)
    df_ambiguous = pd.DataFrame(ambiguous)

    # V2 post-match analysis only; all genuine unmatched stay visible.
    df_matched, batches, perf_daily = _indomaret_performance_v2(df_matched)
    normal = df_matched.loc[df_matched["PERFORMANCE_CLASS"].eq("NORMAL")] if not df_matched.empty else pd.DataFrame()
    pending_window_seconds, pending_meta = _indomaret_dynamic_pending_window(normal)
    source_snapshot = extract_h0_snapshot_datetime_from_filename(getattr(source_file, "name", ""))
    # An export timestamp is not proof of the date range requested. For H0 only use
    # filename timestamp from a file with observed records on that date.
    fmss_snapshot = fmss_files_meta["EXPORT_TIME"].max() if not fmss_files_meta.empty else pd.NaT
    fmss_dates = set(fmss["FMSS_DATETIME"].dt.date.dropna())
    target_dates = set(recon_dates)
    now_naive = pd.Timestamp(recon_now).tz_localize(None)
    issue_source, issue_fmss, pending_fmss, pending_source, outside = [], [], [], [], []
    daily, clusters = [], []
    for day in recon_dates:
        d1 = day + timedelta(days=1)
        day_normal = normal.loc[normal["_TANGGAL_DT"].dt.date.eq(day)] if not normal.empty else normal
        window, meta = _indomaret_dynamic_pending_window(day_normal)
        # If today's sample is small, use conservative existing fallback, not long delayed batches.
        mode = "H0" if day == today else "HISTORICAL"
        sday = source.loc[source["_TANGGAL_DT"].dt.date.eq(day)]
        mday = df_matched.loc[df_matched["_TANGGAL_DT"].dt.date.eq(day)] if not df_matched.empty else df_matched
        uday = df_source_only.loc[df_source_only["_TANGGAL_DT"].dt.date.eq(day)] if not df_source_only.empty else df_source_only
        fday = df_fmss_only.loc[df_fmss_only["FMSS_DATETIME"].dt.date.eq(day)] if not df_fmss_only.empty else df_fmss_only
        for row in uday.to_dict("records"):
            row["RECON_DATE"] = day
            row["AGE_SECONDS"] = (now_naive-row["_TANGGAL_DT"]).total_seconds()
            row["NORMAL_WINDOW_SECONDS"] = window
            row["ACTION_REQUIRED"] = row["AGE_SECONDS"] > window
            if mode == "H0":
                # Snapshot max from each file may be unrelated to D. Require observed D.
                exports = fmss_files_meta.loc[(fmss_files_meta["OBSERVED_END"].dt.date.eq(day)),"EXPORT_TIME"]
                cutoff = exports.dropna().max() if not exports.empty else pd.NaT
                if pd.isna(cutoff) and day in fmss_dates:
                    cutoff = fmss.loc[fmss["FMSS_DATETIME"].dt.date.eq(day),"FMSS_DATETIME"].max()
                age = (cutoff-row["_TANGGAL_DT"]).total_seconds() if pd.notna(cutoff) else None
                if age is None or age <= window:
                    row["STATUS_MATCH"] = "PENDING_FMSS_POSTING - INDOMARET"
                    row["PENDING_REASON"] = "Snapshot FMSS belum cukup untuk menilai posting."
                    pending_fmss.append(row); continue
                row["STATUS_MATCH"] = "INDOMARET_ONLY - H0 REVIEW"
                row["PENDING_REASON"] = "Melewati window normal pada data H0; investigasi, belum final."
                pending_fmss.append(row); continue
            # Day elapsed is NOT evidence that the export includes the full following day.
            if not fmss_coverage_verified or d1 >= today:
                row["STATUS_MATCH"] = "PENDING_D_PLUS_1_VERIFICATION" if d1 not in fmss_dates else "PENDING_FMSS_COVERAGE_VERIFICATION"
                row["PENDING_REASON"] = "Verifikasi FMSS D dan D+1; bukti cakupan hari penuh belum ada."
                pending_fmss.append(row); continue
            row["STATUS_MATCH"] = "INDOMARET_ONLY"
            row["PENDING_REASON"] = "Tidak ditemukan dalam cakupan D dan D+1 yang dikonfirmasi PIC."
            issue_source.append(row)
        for row in fday.to_dict("records"):
            row["RECON_DATE"] = day
            row["AGE_SECONDS"] = (now_naive-row["FMSS_DATETIME"]).total_seconds()
            row["NORMAL_WINDOW_SECONDS"] = window
            row["ACTION_REQUIRED"] = row["AGE_SECONDS"] > window
            if mode == "H0" or not source_coverage_verified:
                row["STATUS_MATCH"] = "PENDING_SOURCE_COVERAGE - INDOMARET"
                row["PENDING_REASON"] = "Verifikasi source D dan D-1 (kemungkinan carryover), serta cakupan snapshot."
                pending_source.append(row)
            else:
                row["STATUS_MATCH"] = "FMSS_ONLY - INDOMARET"
                issue_fmss.append(row)
        # Detect concentrated missing run independently of any incident report.
        if len(uday) >= 5 and not mday.empty:
            timeline = pd.concat([mday[["_TANGGAL_DT"]].assign(MISSING=False), uday[["_TANGGAL_DT"]].assign(MISSING=True)]).sort_values("_TANGGAL_DT",kind="stable")
            run = timeline["MISSING"].ne(timeline["MISSING"].shift()).cumsum()
            for _, block in timeline.groupby(run):
                if not bool(block["MISSING"].iloc[0]) or len(block)<5:
                    continue
                clusters.append({"DATE": day,"COUNT":len(block),"SOURCE_START":block["_TANGGAL_DT"].min(),"SOURCE_END":block["_TANGGAL_DT"].max(),"AT_END":block.index.equals(timeline.tail(len(block)).index)})
        daily.append({"DATE": day, "MODE": mode, "SOURCE_VALID": len(sday), "MATCHED":len(mday),
                      "UNMATCHED_SOURCE":len(uday), "UNMATCHED_FMSS_TARGET":len(fday),
                      "FMSS_D_OBSERVED":day in fmss_dates, "FMSS_D_PLUS_1_OBSERVED":d1 in fmss_dates,
                      "NORMAL_WINDOW_SECONDS":window, "BASELINE_SAMPLES":meta["sample_count"], "WINDOW_METHOD":meta["source"],
                      "NORMAL_COUNT": int(mday["PERFORMANCE_CLASS"].eq("NORMAL").sum()) if not mday.empty else 0,
                      "BATCH_COUNT": int(mday["PERFORMANCE_CLASS"].eq("INFERRED_BATCH_DELAY").sum()) if not mday.empty else 0,
                      "CROSS_DAY_COUNT": int(mday["DATE_RELATION"].eq("CROSS_DAY").sum()) if not mday.empty else 0})
    if not df_fmss_only.empty:
        for row in df_fmss_only.loc[~df_fmss_only["FMSS_DATETIME"].dt.date.isin(target_dates)].to_dict("records"):
            row["STATUS_MATCH"] = "FMSS_D_PLUS_1_OUTSIDE_TARGET"
            row["PENDING_REASON"] = "Search pool saja; tidak menjadi issue tanggal target."
            outside.append(row)
    issue_source, issue_fmss = pd.DataFrame(issue_source), pd.DataFrame(issue_fmss)
    pending_fmss, pending_source, outside = pd.DataFrame(pending_fmss), pd.DataFrame(pending_source), pd.DataFrame(outside)
    def nominal(frame, col):
        return float(frame[col].sum()) if not frame.empty and col in frame else 0.0
    def count_class(label):
        return int(df_matched["PERFORMANCE_CLASS"].eq(label).sum()) if not df_matched.empty else 0
    # Each matched row accounted for exactly once; positive valid cross-day included in overall.
    all_valid = df_matched.loc[~df_matched["PERFORMANCE_CLASS"].isin(["TIME_ANOMALY","PAIRING_REVIEW"])] if not df_matched.empty else df_matched
    stats = lambda frame: _posting_stats(frame["POSTING_LATENCY_SECONDS"] if not frame.empty else [])
    summary = {"matched_count":len(df_matched), "matched_nominal":nominal(df_matched,"NOMINAL_ASLI"),
               "issue_fmss_count":len(issue_fmss),"issue_fmss_nominal":nominal(issue_fmss,"FMSS_NOMINAL"),
               "issue_source_count":len(issue_source),"issue_source_nominal":nominal(issue_source,"NOMINAL_ASLI"),
               "pending_fmss_count":len(pending_fmss),"pending_fmss_nominal":nominal(pending_fmss,"NOMINAL_ASLI"),
               "pending_source_count":len(pending_source),"pending_source_nominal":nominal(pending_source,"FMSS_NOMINAL"),
               "outside_count":len(outside),"outside_nominal":nominal(outside,"FMSS_NOMINAL"),
               "nominal_mismatch_count":len(df_mismatch),"reference_conflict_count":len(df_conflict),"ambiguous_count":len(df_ambiguous),
               "invalid_count":len(invalid_source)+len(invalid_fmss),"normal_count":count_class("NORMAL"),
               "batch_count":count_class("INFERRED_BATCH_DELAY"), "outlier_count":count_class("ISOLATED_OUTLIER"),
               "cross_day_review_count":count_class("CROSS_DAY_REVIEW"),"time_anomaly_count":count_class("TIME_ANOMALY"),
               "pairing_review_count":count_class("PAIRING_REVIEW"),"baseline_insufficient_count":count_class("BASELINE_INSUFFICIENT"),
               "cross_day_total":int(df_matched["DATE_RELATION"].eq("CROSS_DAY").sum()) if not df_matched.empty else 0}
    return {"engine_version":INDOMARET_ENGINE_VERSION,"summary":summary,"df_matched":df_matched,
            "df_issue_fmss":issue_fmss,"df_issue_source":issue_source,"df_pending_fmss":pending_fmss,"df_pending_source":pending_source,
            "df_outside_target":outside,"df_nominal_mismatch":df_mismatch,"df_reference_conflict":df_conflict,"df_ambiguous":df_ambiguous,
            "df_invalid_source":invalid_source,"df_invalid_fmss":invalid_fmss,"recon_dates":recon_dates,"recon_mode":recon_mode,
            "recon_now_label":format_recon_now_label(recon_now),"source_snapshot":source_snapshot,"fmss_snapshot":fmss_snapshot,
            "fmss_coverage_verified":bool(fmss_coverage_verified),"source_coverage_verified":bool(source_coverage_verified),
            "df_daily":pd.DataFrame(daily),"df_batches":batches,"df_unmatched_clusters":pd.DataFrame(clusters),"df_fmss_files":fmss_files_meta,
            "df_perf_daily":perf_daily,"normal_stats":stats(normal),"overall_stats":stats(all_valid)}


def _indomaret_export_xlsx(result):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame([result.get("summary", {})]).to_excel(writer, sheet_name="SUMMARY", index=False)
        sheets = [("MATCHED","df_matched"),("ISSUE_FMSS","df_issue_fmss"),("ISSUE_INDOMARET","df_issue_source"),
                  ("PENDING_INDOMARET_ONLY","df_pending_fmss"),("PENDING_FMSS_ONLY","df_pending_source"),
                  ("FMSS_OUTSIDE_TARGET","df_outside_target"),("NOMINAL_MISMATCH","df_nominal_mismatch"),
                  ("REFERENCE_CONFLICT","df_reference_conflict"),("AMBIGUOUS","df_ambiguous"),("INVALID_SOURCE","df_invalid_source"),
                  ("INVALID_FMSS","df_invalid_fmss"),("DAILY_COVERAGE","df_daily"),("BATCH_DELAY","df_batches"),
                  ("UNMATCHED_CLUSTER","df_unmatched_clusters"),("FMSS_FILES","df_fmss_files"),("DAILY_BASELINE","df_perf_daily")]
        for name,key in sheets:
            frame = result.get(key, pd.DataFrame())
            frame.to_excel(writer, sheet_name=name[:31], index=False)
        pd.DataFrame([{"GROUP":"NORMAL",**result["normal_stats"]},{"GROUP":"OVERALL_VALID_STRONG",**result["overall_stats"]}]).to_excel(writer,sheet_name="PERFORMANCE",index=False)
        pd.DataFrame([{"MODE":result["recon_mode"],"FMSS_COVERAGE_VERIFIED":result["fmss_coverage_verified"],"SOURCE_COVERAGE_VERIFIED":result["source_coverage_verified"],"RUN_TIME":result["recon_now_label"],"SOURCE_EXPORT_TIME":result["source_snapshot"],"FMSS_LAST_EXPORT_TIME":result["fmss_snapshot"]}]).to_excel(writer,sheet_name="VERIFICATION",index=False)
    output.seek(0)
    return output.getvalue()


def render_indomaret_dashboard():
    result = st.session_state.get("indomaret_result", {})
    if not result:
        return
    summary = result["summary"]
    st.divider(); st.subheader("🎯 Ringkasan Rekonsiliasi INDOMARET")
    st.caption(f"Periode target (tanggal source): **{safe_date_string(result['recon_dates'])}** · {result['recon_mode']} · V2.1")
    if result["recon_mode"] in {"H0","MIXED"}:
        st.info("Tanggal berjalan dinilai per tanggal (H0/provisional). Tanggal sebelumnya tidak otomatis dianggap memiliki coverage lengkap.")
    a,b,c,d = st.columns(4)
    a.metric("✅ Matched Sempurna", f"{summary['matched_count']:,} Trx")
    b.metric("⚠️ Issue FMSS", f"{summary['issue_fmss_count']:,} Trx"); b.caption("FMSS Only")
    c.metric("⚠️ Issue INDOMARET", f"{summary['issue_source_count']:,} Trx"); c.caption("INDOMARET Only")
    critical = sum(summary[k] for k in ["nominal_mismatch_count","reference_conflict_count","ambiguous_count","invalid_count"])
    d.metric("🚨 Critical Review", f"{critical:,} Record")
    pf, ps = summary['pending_fmss_count'], summary['pending_source_count']
    if pf or ps:
        st.warning("Rekonsiliasi belum final. Unmatched tetap perlu ditindaklanjuti; status pending bukan bukti transaksi sudah masuk atau alasan menunda eskalasi.")
        p1,p2=st.columns(2)
        p1.metric("FMSS Only — Pending Verification",f"{ps:,} Trx"); p1.caption(format_rupiah(summary['pending_source_nominal']))
        p2.metric("INDOMARET Only — Pending Verification",f"{pf:,} Trx"); p2.caption(format_rupiah(summary['pending_fmss_nominal']))
        if pf:
            st.info("Historical: tambahkan FMSS D+1 bila bukti belum tersedia. H0: perbarui snapshot FMSS. Jika transaksi tetap belum ditemukan, investigasi dan eskalasi sesuai SOP.")
        if ps:
            st.info("FMSS Only pending: verifikasi sumber INDOMARET dan kemungkinan posting carryover dari D-1.")
    if critical:
        st.warning("Ada critical review yang harus ditelusuri sebelum rekonsiliasi dinyatakan selesai.")
    for row in result['df_unmatched_clusters'].to_dict('records'):
        st.warning(f"Posting anomaly candidate: {row['COUNT']} transaksi source belum matched dalam satu rangkaian {row['SOURCE_START']} — {row['SOURCE_END']}. Periksa coverage atau posting tertunda; penyebab belum diketahui.")
    if summary['outside_count']:
        st.info(f"FMSS D+1 di luar scope target: {summary['outside_count']:,} Trx · {format_rupiah(summary['outside_nominal'])}. Search pool saja, bukan issue tanggal target.")
    def perf_line(stats):
        return " · ".join(f"{label} **{format_duration_compact(stats.get(key))}**" for label,key in [("Avg","average_seconds"),("Median","median_seconds"),("P95","p95_seconds"),("Fastest","fastest_seconds"),("Slowest","slowest_seconds")])
    with st.container(border=True):
        st.markdown("**⚡ Normal Posting Performance — INDOMARET → FMSS**")
        if summary['normal_count']:
            st.markdown(perf_line(result['normal_stats']))
        else:
            st.info("Belum ada baseline normal yang cukup; lihat detail performansi dan overall.")
        st.caption(f"Basis {summary['normal_count']:,} dari {summary['matched_count']:,} matched. Baseline dinilai per tanggal source.")
    for row in result['df_batches'].to_dict('records'):
        with st.container(border=True):
            st.markdown("**⚠️ Detected Batch Delay — INDOMARET → FMSS**")
            st.markdown(f"**{row['count']:,} Trx · {format_rupiah(row['NOMINAL'])}** · Cross-day {row['CROSS_DAY_COUNT']:,} Trx")
            st.markdown(perf_line(row))
            st.caption(f"Source: {row['SOURCE_START']} – {row['SOURCE_END']} | FMSS release: {row['RELEASE_START']} – {row['RELEASE_END']}")
            st.caption("Seluruh transaksi cluster ini matched. Pola release diinfer dari data, bukan diagnosis cutoff/gangguan resmi.")
    with st.container(border=True):
        st.markdown("**Overall Posting Performance — seluruh strong matched dengan latency valid**")
        st.markdown(perf_line(result['overall_stats']))
        st.caption(f"Basis {result['overall_stats']['count']:,} transaksi; cross-day total {summary['cross_day_total']:,} (dapat termasuk batch).")
        st.caption(f"Accounting: Normal {summary['normal_count']} · Batch {summary['batch_count']} · Outlier {summary['outlier_count']} · Cross-day review {summary['cross_day_review_count']} · Baseline insufficient {summary['baseline_insufficient_count']} · Time anomaly {summary['time_anomaly_count']} · Pairing review {summary['pairing_review_count']}.")
        if sum(summary[k] for k in ['outlier_count','cross_day_review_count','time_anomaly_count','pairing_review_count','baseline_insufficient_count']):
            st.warning("Ada transaksi performansi yang memerlukan review; lihat detail matched.")
    st.subheader("💰 Ringkasan Nominal")
    n1,n2,n3=st.columns(3)
    n1.metric("Matched",format_rupiah(summary['matched_nominal'])); n2.metric("Issue FMSS",format_rupiah(summary['issue_fmss_nominal'])); n3.metric("Issue INDOMARET",format_rupiah(summary['issue_source_nominal']))
    def show_frame(frame, cols=None):
        if not frame.empty:
            st.dataframe(frame[[c for c in cols if c in frame.columns]] if cols else frame,use_container_width=True,hide_index=True)
    source_cols=["SOURCE_PAYMENT_REF","SOURCE_TRANSACTION_ID","NOMINAL_ASLI","_TANGGAL_DT","STATUS_MATCH","AGE_SECONDS","NORMAL_WINDOW_SECONDS","ACTION_REQUIRED","PENDING_REASON"]
    fmss_cols=["FMSS_PAYMENT_REF","FMSS_TRANSACTION_ID","FMSS_NOMINAL","FMSS_DATETIME","FMSS_ID_DEPOSIT","STATUS_MATCH","AGE_SECONDS","ACTION_REQUIRED","PENDING_REASON"]
    with st.expander(f"✅ Lihat Matched Detail ({summary['matched_count']:,})"):
        show_frame(result['df_matched'],["SOURCE_PAYMENT_REF","SOURCE_TRANSACTION_ID","NOMINAL_ASLI","_TANGGAL_DT","MATCH_FMSS_DATETIME","POSTING_LATENCY_SECONDS","PERFORMANCE_CLASS","BATCH_ID","FMSS_ID_DEPOSIT","FMSS_ID_OUTLET","MATCH_METHOD","MATCH_CONFIDENCE","DATE_RELATION"])
    # V2.1 UI only: confirmed and pending stay in their own source column.
    col1,col2=st.columns(2)
    with col1:
        with st.container(border=True):
            st.subheader("🚨 Issue FMSS (FMSS Only)")
            st.caption("Ada di FMSS, belum ditemukan di INDOMARET.")
            c1,c2=st.columns(2)
            c1.metric("Confirmed", f"{summary['issue_fmss_count']:,} Trx")
            c2.metric("Pending", f"{ps:,} Trx")
            st.markdown("**Confirmed Issue FMSS**")
            if result['df_issue_fmss'].empty:
                st.caption("Tidak ada Issue FMSS terkonfirmasi dalam scope; cek pending/review.")
            else:
                show_frame(result['df_issue_fmss'],fmss_cols)
            st.divider()
            if not result['df_pending_source'].empty:
                with st.expander(f"Pending FMSS Only — verifikasi INDOMARET ({len(result['df_pending_source']):,})", expanded=True):
                    st.caption(format_rupiah(summary['pending_source_nominal']))
                    show_frame(result['df_pending_source'],fmss_cols)
            else:
                st.caption("Tidak ada Pending FMSS Only.")
    with col2:
        with st.container(border=True):
            st.subheader("🚨 Issue INDOMARET (INDOMARET Only)")
            st.caption("Ada di INDOMARET, belum ditemukan di FMSS.")
            c1,c2=st.columns(2)
            c1.metric("Confirmed", f"{summary['issue_source_count']:,} Trx")
            c2.metric("Pending", f"{pf:,} Trx")
            st.markdown("**Confirmed Issue INDOMARET**")
            if result['df_issue_source'].empty:
                st.caption("Tidak ada Issue INDOMARET terkonfirmasi dalam scope; cek pending/review.")
            else:
                show_frame(result['df_issue_source'],source_cols)
            st.divider()
            if not result['df_pending_fmss'].empty:
                with st.expander(f"Pending INDOMARET Only — verifikasi FMSS ({len(result['df_pending_fmss']):,})", expanded=True):
                    st.caption(format_rupiah(summary['pending_fmss_nominal']))
                    show_frame(result['df_pending_fmss'],source_cols)
            else:
                st.caption("Tidak ada Pending INDOMARET Only.")
    # Other review tables retain their existing full-width layout.
    for label,key,cols in [("FMSS D+1 di luar scope","df_outside_target",fmss_cols),("Nominal Mismatch","df_nominal_mismatch",None),("Reference Conflict","df_reference_conflict",None),("Ambiguous","df_ambiguous",None),("Invalid Source","df_invalid_source",None),("Invalid FMSS","df_invalid_fmss",None)]:
        frame=result[key]
        if not frame.empty:
            with st.expander(f"{label} ({len(frame):,})",expanded=key.startswith('df_pending')): show_frame(frame,cols)
    with st.expander("📅 Coverage, H0 dan dynamic window per tanggal"):
        show_frame(result['df_daily']); show_frame(result['df_fmss_files'])
        st.caption("Tanggal yang teramati dan waktu export bukan bukti cakupan penuh. Konfirmasi coverage adalah tanggung jawab PIC.")
    if not pf and not ps and not critical and not summary['issue_fmss_count'] and not summary['issue_source_count']:
        st.success("Semua transaksi source valid yang di-upload telah matched. Kesimpulan terbatas pada cakupan file yang tersedia.")
    st.download_button("📥 Download Audit INDOMARET (.xlsx)",data=_indomaret_export_xlsx(result),file_name=f"Audit_INDOMARET_V2_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary",use_container_width=True)


# ============================================================
# BRI TIKET ENGINE — OWNED, SELF-CONTAINED
# ============================================================
# Prinsip isolasi:
# - Tidak mengubah BRIVA / BNIVA / BCAVA / MANDIRIVA / PERMATAVA.
# - FMSS BRI Tiket TIDAK boleh melewati filter global "SUKSES + VA",
#   karena incident yang dicari justru dapat berstatus Belum Diproses / Gagal.
# - Matching utama: nominal tiket penuh + chronology + window 2 jam.
# - Reference ESB / deskripsi bank dipakai sebagai strong evidence jika tersedia.
# - Cutoff tidak di-hardcode ke jam tertentu. Early expiry aktual dari FMSS
#   dipakai sebagai indikator cutoff dinamis.
# - Mutasi D+1 boleh di-upload sebagai search pool. Sisa D+1 tidak menjadi
#   BANK_ONLY untuk tanggal D.
# ============================================================

BRITIKET_ENGINE_VERSION = "BRITIKET-PROD-2026-10-07"
SHOW_BRITIKET_DEBUG = False
BRITIKET_VALIDITY_MINUTES = 120

# Fingerprint golden dataset yang dipakai untuk acceptance test 04 Oct 2026.
# Hanya untuk diagnostic; tidak memengaruhi matching/classification.
BRITIKET_ACCEPTANCE_FMSS_SHA256 = (
    "0ef8f749d95186f7441c3f2b869690b2b15cae2569894e7d95a888092d7f3058"
)
BRITIKET_ACCEPTANCE_BANK_SHA256 = (
    "99c5f478525459398b35211a6a6d82abcd665b72e68e7e86d787da1823ef4b59"
)
BRITIKET_ACCEPTANCE_FMSS_ROWS = 3443
BRITIKET_ACCEPTANCE_BANK_ROWS = 4697
BRITIKET_EARLY_CUTOFF_MARGIN_MINUTES = 10
BRITIKET_LATE_REVIEW_HOURS = 24

BRITIKET_REFERENCE_REGEX = re.compile(
    r"ESB:[A-Z0-9]+:[A-Z0-9]+:[A-Z0-9]+",
    flags=re.IGNORECASE
)

BRITIKET_PREVIOUS_TIME_REGEX = re.compile(
    r"tanggal\s+transaksi\s+sebelumnya\s*=\s*"
    r"(20\d{2}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?)",
    flags=re.IGNORECASE
)

BRITIKET_SOURCE_DATE_REGEX = re.compile(
    r"\[BRIFMNCORPORATE\]\s*(20\d{2}-\d{2}-\d{2})",
    flags=re.IGNORECASE
)

# Signature transaksi BRI non-ESB, contoh:
# 6276530132584590#000000370381#MP #TRFHMB
# 6038443206238185#000000004234#ATM#TRFLA
# Whitespace di antara channel/type dinormalisasi agar hasil konsisten lintas
# versi pandas / cara CSV dibaca Streamlit.
BRITIKET_TRANSACTION_SIGNATURE_REGEX = re.compile(
    r"([A-Z0-9]{8,})#([A-Z0-9]{6,})#([A-Z]{2,8})\s*#([A-Z0-9]{4,16})",
    flags=re.IGNORECASE
)


def _britiket_has_value(value):
    """NA-safe presence check; compatible dengan pandas 2.x dan 3.x."""
    if value is None:
        return False
    try:
        if pd.isna(value):
            return False
    except (TypeError, ValueError):
        pass
    text_value = str(value).strip()
    if text_value == "":
        return False
    return text_value.upper() not in {"NAN", "NONE", "<NA>", "NAT"}


def _britiket_text(value):
    if not _britiket_has_value(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip().upper()


def extract_britiket_reference_value(value):
    text_value = _britiket_text(value)
    match = BRITIKET_REFERENCE_REGEX.search(text_value)
    if not match:
        return None
    return re.sub(r"\s+", "", match.group(0).upper())


def extract_britiket_transaction_signature_value(value):
    """
    Signature kuat untuk transaksi BRI yang tidak membawa ESB.
    Dibentuk dari token transaksi pada deskripsi bank/FMSS dan tidak bergantung
    pada jumlah spasi, sehingga lebih stabil lintas environment.
    """
    text_value = _britiket_text(value)
    match = BRITIKET_TRANSACTION_SIGNATURE_REGEX.search(text_value)
    if not match:
        return None

    return "#".join(
        re.sub(r"\s+", "", part.upper())
        for part in match.groups()
    )


def _britiket_core_description_value(value):
    """Pure-Python normalization; hindari perbedaan StringMethods antar pandas."""
    if value is None or pd.isna(value):
        return ""
    text_value = re.sub(
        r"\s*ESB:[A-Z0-9]+:[A-Z0-9]+:[A-Z0-9]+.*$",
        "",
        str(value),
        flags=re.IGNORECASE
    )
    return _britiket_text(text_value)


def britiket_reference_equivalent(left, right):
    if not _britiket_has_value(left) or not _britiket_has_value(right):
        return False
    a = re.sub(r"\s+", "", str(left).upper())
    b = re.sub(r"\s+", "", str(right).upper())
    # BFST pada FMSS historis dapat terpotong beberapa digit di belakang.
    return a == b or a.startswith(b) or b.startswith(a)


def extract_britiket_original_request_value(current_value, description_value):
    """Ambil request time paling awal yang dapat dibuktikan dari FMSS."""
    candidates = []

    current_dt = pd.to_datetime(current_value, errors="coerce")
    if pd.notna(current_dt):
        candidates.append(pd.Timestamp(current_dt))

    if description_value is not None and not pd.isna(description_value):
        for raw_value in BRITIKET_PREVIOUS_TIME_REGEX.findall(
            str(description_value)
        ):
            parsed = pd.to_datetime(raw_value, errors="coerce")
            if pd.notna(parsed):
                candidates.append(pd.Timestamp(parsed))

    if not candidates:
        return pd.NaT

    return min(candidates)


def extract_britiket_source_date_value(description_value):
    if description_value is None or pd.isna(description_value):
        return None

    match = BRITIKET_SOURCE_DATE_REGEX.search(str(description_value))
    if not match:
        return None

    parsed = pd.to_datetime(match.group(1), errors="coerce")
    if pd.isna(parsed):
        return None

    return pd.Timestamp(parsed).date()


def prepare_britiket_fmss_dataframe(uploaded_file):
    """Load SEMUA status FMSS untuk BRI Tiket; tidak memakai filter SUKSES global."""
    df = read_uploaded_file(uploaded_file).copy()
    df["_BRITIKET_FMSS_SOURCE_ROW"] = range(1, len(df) + 1)

    col_status = find_column(df, ["status", "STATUS"])
    col_nominal = find_column(df, ["nominal", "NOMINAL", "amount", "AMOUNT"])
    col_request = find_column(
        df,
        ["tanggal_transaksi", "TANGGAL_TRANSAKSI"]
    )
    col_transfer = find_column(
        df,
        ["tanggal_transfer", "TANGGAL_TRANSFER"],
        required=False
    )
    col_description = find_column(
        df,
        ["keterangan", "KETERANGAN", "description", "DESKRIPSI"],
        required=False
    )
    col_user = find_column(
        df,
        ["id_user", "ID_USER", "user", "USER"],
        required=False
    )

    if col_description is None:
        description = pd.Series("", index=df.index, dtype="object")
    else:
        description = df[col_description].fillna("").astype(str)

    df["_FMSS_STATUS"] = normalize_fmss_status_series(df[col_status])
    df["NOMINAL_ASLI"] = clean_numeric(df[col_nominal])
    df["EXPECTED_BANK"] = df["NOMINAL_ASLI"]
    df["_FMSS_KETERANGAN"] = description

    df["_FMSS_REQUEST_DT"] = [
        extract_britiket_original_request_value(current, desc)
        for current, desc in zip(df[col_request], description)
    ]
    df["_TANGGAL_DT"] = pd.to_datetime(
        df["_FMSS_REQUEST_DT"],
        errors="coerce"
    )

    if col_transfer is not None:
        df["_FMSS_TRANSFER_DT"] = parse_briva_datetime(df[col_transfer])
    else:
        df["_FMSS_TRANSFER_DT"] = pd.NaT

    if col_user is not None:
        df["_FMSS_USER"] = (
            df[col_user]
            .fillna("")
            .astype(str)
            .str.strip()
        )
    else:
        df["_FMSS_USER"] = ""

    df["_BRI_CONFIRMED"] = (
        df["_FMSS_KETERANGAN"]
        .str.contains("BRIFMNCORPORATE", case=False, regex=False)
    )

    df["FMSS_BANK_REFERENCE"] = (
        df["_FMSS_KETERANGAN"]
        .apply(extract_britiket_reference_value)
        .astype("object")
    )
    df.loc[
        ~df["FMSS_BANK_REFERENCE"].map(_britiket_has_value),
        "FMSS_BANK_REFERENCE"
    ] = None

    df["FMSS_BANK_SIGNATURE"] = (
        df["_FMSS_KETERANGAN"]
        .apply(extract_britiket_transaction_signature_value)
        .astype("object")
    )
    df.loc[
        ~df["FMSS_BANK_SIGNATURE"].map(_britiket_has_value),
        "FMSS_BANK_SIGNATURE"
    ] = None

    df["_FMSS_SOURCE_DATE"] = (
        df["_FMSS_KETERANGAN"]
        .apply(extract_britiket_source_date_value)
    )

    nominal_int = (
        pd.to_numeric(df["NOMINAL_ASLI"], errors="coerce")
        .fillna(0)
        .round()
        .astype("int64")
    )

    df["TICKET_3D"] = (
        (nominal_int % 1000)
        .astype(str)
        .str.zfill(3)
    )
    df["KODE_VA"] = "TIKET-" + df["TICKET_3D"]
    df["JENIS_VA"] = "BRI TIKET"

    df["_STANDARD_EXPIRES_AT"] = (
        df["_FMSS_REQUEST_DT"]
        + pd.Timedelta(minutes=BRITIKET_VALIDITY_MINUTES)
    )

    is_expired = (
        df["_FMSS_STATUS"].astype(str).eq("GAGAL")
        & df["_FMSS_KETERANGAN"].str.contains(
            "EXPIRED",
            case=False,
            regex=False
        )
        & pd.to_datetime(
            df["_FMSS_TRANSFER_DT"],
            errors="coerce"
        ).notna()
    )

    early_cutoff = (
        is_expired
        & (df["_FMSS_TRANSFER_DT"] >= df["_FMSS_REQUEST_DT"])
        & (
            df["_FMSS_TRANSFER_DT"]
            < (
                df["_STANDARD_EXPIRES_AT"]
                - pd.Timedelta(
                    minutes=BRITIKET_EARLY_CUTOFF_MARGIN_MINUTES
                )
            )
        )
    )

    df["_EARLY_CUTOFF_DETECTED"] = early_cutoff.fillna(False)
    df["_EFFECTIVE_EXPIRES_AT"] = df["_STANDARD_EXPIRES_AT"]
    df.loc[
        df["_EARLY_CUTOFF_DETECTED"],
        "_EFFECTIVE_EXPIRES_AT"
    ] = df.loc[
        df["_EARLY_CUTOFF_DETECTED"],
        "_FMSS_TRANSFER_DT"
    ]

    # Hanya row dengan nominal dan request time valid yang boleh menjadi
    # kandidat matching. Row lain tetap tidak dibuang dari file asli, tetapi
    # tidak digunakan untuk membuat pairing spekulatif.
    df["_BRITIKET_FMSS_VALID"] = (
        df["_FMSS_REQUEST_DT"].notna()
        & (df["NOMINAL_ASLI"] > 0)
    )

    return df


def _britiket_read_uploaded_bytes(uploaded_file):
    uploaded_file.seek(0)
    raw = uploaded_file.read()
    uploaded_file.seek(0)
    if isinstance(raw, str):
        return raw.encode("utf-8", errors="replace")
    return raw


def _britiket_upload_fingerprint(uploaded_file):
    """Fingerprint byte-level untuk membuktikan file yang benar-benar dibaca runtime."""
    raw = _britiket_read_uploaded_bytes(uploaded_file)
    return {
        "file_name": str(getattr(uploaded_file, "name", "")),
        "size_bytes": int(len(raw)),
        "sha256": hashlib.sha256(raw).hexdigest(),
    }


def prepare_britiket_bank_dataframe(
    uploaded_files,
    recon_dates,
    source_bank="BRI TIKET"
):
    """Mutasi BRI D + optional D+1; duplicate upload di-dedupe secara aman."""
    if not isinstance(uploaded_files, (list, tuple)):
        uploaded_files = [uploaded_files]

    uploaded_files = [item for item in uploaded_files if item is not None]
    if not uploaded_files:
        raise ValueError("Mutasi BRI Tiket belum di-upload.")

    target_dates = {
        pd.Timestamp(value).date()
        for value in recon_dates
    }
    search_dates = set(target_dates)
    search_dates.update(
        value + timedelta(days=1)
        for value in target_dates
    )

    frames = []
    seen_signatures = set()
    snapshot_candidates = []
    source_files = []
    source_diagnostics = []

    for source_id, uploaded_file in enumerate(uploaded_files, start=1):
        raw = _britiket_read_uploaded_bytes(uploaded_file)
        signature = (
            len(raw),
            raw[:512],
            raw[-512:] if len(raw) >= 512 else raw
        )
        if signature in seen_signatures:
            continue
        seen_signatures.add(signature)

        source_name = getattr(
            uploaded_file,
            "name",
            f"BRI_TIKET_{source_id}.csv"
        )
        source_files.append(source_name)

        snapshot_dt = extract_h0_snapshot_datetime_from_filename(source_name)
        if pd.notna(snapshot_dt):
            snapshot_candidates.append(pd.Timestamp(snapshot_dt))

        df = read_uploaded_file(uploaded_file).copy()
        source_diagnostics.append({
            "file_name": source_name,
            "size_bytes": int(len(raw)),
            "sha256": hashlib.sha256(raw).hexdigest(),
            "raw_rows": int(len(df)),
            "raw_columns": int(len(df.columns)),
            "has_TRREMK": bool(any(str(c).strip().upper() == "TRREMK" for c in df.columns)),
            "has_TLBDS1": bool(any(str(c).strip().upper() == "TLBDS1" for c in df.columns)),
            "has_TLBDS2": bool(any(str(c).strip().upper() == "TLBDS2" for c in df.columns)),
        })

        col_date = find_column(
            df,
            ["TGL_TRAN", "tgl_tran", "TANGGAL", "tanggal"]
        )
        col_credit = find_column(
            df,
            ["MUTASI_KREDIT", "mutasi_kredit", "KREDIT", "kredit"]
        )
        col_desc = find_column(
            df,
            ["DESK_TRAN", "desk_tran", "KETERANGAN", "keterangan"],
            required=False
        )
        col_seq = find_column(df, ["SEQ", "seq"], required=False)
        col_tlbds1 = find_column(df, ["TLBDS1", "tlbds1"], required=False)
        col_tlbds2 = find_column(df, ["TLBDS2", "tlbds2"], required=False)
        col_trremk = find_column(df, ["TRREMK", "trremk"], required=False)

        out = pd.DataFrame(index=df.index)
        out["_TANGGAL_DT"] = parse_briva_datetime(df[col_date])
        out["_CREDIT_NUM"] = clean_numeric(df[col_credit])

        if col_desc is not None:
            out["_DESC_VALUE"] = df[col_desc].fillna("").astype(str)
        else:
            out["_DESC_VALUE"] = ""

        reference_source = pd.Series("", index=df.index, dtype="object")
        for optional_col in [col_desc, col_tlbds1, col_tlbds2, col_trremk]:
            if optional_col is not None:
                reference_source = (
                    reference_source
                    + " "
                    + df[optional_col].fillna("").astype(str)
                )

        out["BANK_REFERENCE"] = (
            reference_source
            .apply(extract_britiket_reference_value)
            .astype("object")
        )
        out.loc[
            ~out["BANK_REFERENCE"].map(_britiket_has_value),
            "BANK_REFERENCE"
        ] = None

        # Signature non-ESB dibaca dari gabungan seluruh field deskripsi bank.
        # Ini sengaja tidak bergantung pada satu kolom tertentu (TRREMK/DESK_TRAN).
        out["BANK_TRANSACTION_SIGNATURE"] = (
            reference_source
            .apply(extract_britiket_transaction_signature_value)
            .astype("object")
        )
        out.loc[
            ~out["BANK_TRANSACTION_SIGNATURE"].map(_britiket_has_value),
            "BANK_TRANSACTION_SIGNATURE"
        ] = None

        if col_trremk is not None:
            core_desc = df[col_trremk].fillna("").astype(str)
        else:
            core_desc = out["_DESC_VALUE"].astype(str)

        # Hapus suffix ESB dengan pure-Python normalization agar konsisten pada
        # pandas yang berbeda di local test vs Streamlit Cloud.
        out["_BANK_CORE_DESC"] = (
            core_desc
            .map(_britiket_core_description_value)
        )

        if col_seq is not None:
            out["BANK_SEQ"] = (
                df[col_seq]
                .astype("string")
                .str.strip()
            )
        else:
            out["BANK_SEQ"] = pd.NA

        out["SOURCE_FILE"] = source_name
        out["SOURCE_ROW"] = range(1, len(out) + 1)
        out["SOURCE_BANK"] = source_bank
        out["_BANK_TYPE"] = "BRI TIKET"
        out["JENIS_VA"] = "BRI TIKET"

        nominal_int = (
            pd.to_numeric(out["_CREDIT_NUM"], errors="coerce")
            .fillna(0)
            .round()
            .astype("int64")
        )
        out["TICKET_3D"] = (
            (nominal_int % 1000)
            .astype(str)
            .str.zfill(3)
        )
        out["KODE_VA"] = "TIKET-" + out["TICKET_3D"]

        frames.append(out)

    if not frames:
        raise ValueError("Tidak ada mutasi BRI Tiket unik yang dapat diproses.")

    bank = pd.concat(frames, ignore_index=True, sort=False)
    bank = bank[
        (bank["_CREDIT_NUM"] > 0)
        & bank["_TANGGAL_DT"].notna()
        & bank["_TANGGAL_DT"].dt.date.isin(search_dates)
    ].copy()

    # Dedupe overlap file D/D+1 atau file yang di-export ulang.
    ref_key = bank["BANK_REFERENCE"].fillna("").astype(str)
    fallback_key = (
        bank["_TANGGAL_DT"].astype(str)
        + "|" + bank["_CREDIT_NUM"].astype(str)
        + "|" + bank["BANK_SEQ"].astype(str)
        + "|" + bank["_DESC_VALUE"].astype(str)
    )
    bank["_BRITIKET_DEDUP_KEY"] = ref_key.where(
        ref_key.ne(""),
        fallback_key
    )
    bank = bank.drop_duplicates(
        "_BRITIKET_DEDUP_KEY",
        keep="first"
    ).reset_index(drop=True)

    coverage_dates = sorted(
        set(bank["_TANGGAL_DT"].dropna().dt.date)
    )

    bank.attrs["britiket_bank_meta"] = {
        "source_files": source_files,
        "source_diagnostics": source_diagnostics,
        "coverage_dates": coverage_dates,
        "snapshot_verified": bool(snapshot_candidates),
        "snapshot_datetime": (
            max(snapshot_candidates)
            if snapshot_candidates
            else pd.NaT
        ),
        "observed_last_transaction": (
            bank["_TANGGAL_DT"].max()
            if not bank.empty
            else pd.NaT
        )
    }

    return bank


def _britiket_valid_pairing(fmss_rows, bank_rows):
    """Monotonic one-to-one pairing; match hanya jika bank hit 0..120 menit."""
    n = len(fmss_rows)
    m = len(bank_rows)

    if n == 0 or m == 0:
        return [], False

    if n * m > 10000:
        return [], True

    @lru_cache(maxsize=None)
    def solve(i, j):
        if i == n or j == m:
            return (0, 0.0, (), 1)

        choices = []

        skip_fmss = solve(i + 1, j)
        choices.append(skip_fmss)

        skip_bank = solve(i, j + 1)
        choices.append(skip_bank)

        fmss_dt = pd.to_datetime(
            fmss_rows[i].get("_FMSS_REQUEST_DT"),
            errors="coerce"
        )
        bank_dt = pd.to_datetime(
            bank_rows[j].get("_TANGGAL_DT"),
            errors="coerce"
        )

        if pd.notna(fmss_dt) and pd.notna(bank_dt):
            delta_seconds = (bank_dt - fmss_dt).total_seconds()

            if 0 <= delta_seconds <= BRITIKET_VALIDITY_MINUTES * 60:
                matched_next = solve(i + 1, j + 1)
                choices.append((
                    matched_next[0] + 1,
                    matched_next[1] + delta_seconds,
                    ((i, j),) + matched_next[2],
                    matched_next[3]
                ))

        best_count = max(item[0] for item in choices)
        best_cost = min(
            item[1]
            for item in choices
            if item[0] == best_count
        )
        optimal = [
            item
            for item in choices
            if item[0] == best_count
            and abs(item[1] - best_cost) < 1e-7
        ]
        multiplicity = min(
            2,
            sum(item[3] for item in optimal)
        )

        return (
            optimal[0][0],
            optimal[0][1],
            optimal[0][2],
            multiplicity
        )

    result = solve(0, 0)
    return list(result[2]), result[3] > 1


def _britiket_pair_record(
    fmss_row,
    bank_row,
    match_method,
    match_confidence
):
    record = fmss_row.copy()

    bank_dt = pd.to_datetime(
        bank_row.get("_TANGGAL_DT"),
        errors="coerce"
    )
    request_dt = pd.to_datetime(
        fmss_row.get("_FMSS_REQUEST_DT"),
        errors="coerce"
    )

    delta_seconds = None
    if pd.notna(bank_dt) and pd.notna(request_dt):
        delta_seconds = (bank_dt - request_dt).total_seconds()

    record.update({
        "MATCH_BANK_DATETIME": bank_dt,
        "MATCH_MUTASI_KREDIT": bank_row.get("_CREDIT_NUM", 0),
        "MATCH_DESK_TRAN": bank_row.get("_DESC_VALUE", ""),
        "BANK_REFERENCE": bank_row.get("BANK_REFERENCE"),
        "BANK_SEQ": bank_row.get("BANK_SEQ"),
        "SOURCE_FILE_BANK": bank_row.get("SOURCE_FILE", ""),
        "SOURCE_ROW_BANK": bank_row.get("SOURCE_ROW"),
        "SOURCE_BANK": "BRI TIKET",
        "BANK_TYPE": "BRI TIKET",
        "MATCH_METHOD": match_method,
        "MATCH_CONFIDENCE": match_confidence,
        "TIME_DIFFERENCE_SECONDS": delta_seconds,
        "TIME_DIFFERENCE_MINUTES": (
            delta_seconds / 60
            if delta_seconds is not None
            else None
        )
    })

    status = str(fmss_row.get("_FMSS_STATUS", "")).upper()
    user = str(fmss_row.get("_FMSS_USER", "")).strip().lower()
    ket = str(fmss_row.get("_FMSS_KETERANGAN", "")).upper()

    valid_window = (
        delta_seconds is not None
        and 0 <= delta_seconds <= BRITIKET_VALIDITY_MINUTES * 60
    )

    effective_expiry = pd.to_datetime(
        fmss_row.get("_EFFECTIVE_EXPIRES_AT"),
        errors="coerce"
    )
    early_cutoff = bool(
        fmss_row.get("_EARLY_CUTOFF_DETECTED", False)
    )

    # Reference/description yang kuat membuktikan pasangan bank. Pada transaksi
    # manual lama, timestamp request asli kadang sudah tidak tersimpan; bank dapat
    # terlihat lebih awal daripada tanggal_transaksi yang sebenarnya adalah waktu
    # PIC melakukan recovery. Jangan salah label menjadi incident time anomaly.
    if (
        status == "SUKSES"
        and user != "system api"
        and delta_seconds is not None
        and delta_seconds < 0
        and match_method in {
            "ESB_REFERENCE_NOMINAL",
            "BANK_DESCRIPTION_NOMINAL",
            "MANUAL_BACKWARD_UNIQUE"
        }
    ):
        classification = "MANUAL_RECOVERED_REQUEST_TIME_UNKNOWN"

    elif delta_seconds is not None and delta_seconds < -1:
        classification = "TIME_ANOMALY_REVIEW"

    elif (
        early_cutoff
        and pd.notna(effective_expiry)
        and pd.notna(bank_dt)
        and bank_dt > effective_expiry
    ):
        classification = "POST_CUTOFF_TRANSFER"

    elif status == "SUKSES" and user == "system api" and valid_window:
        classification = "AUTO_SUCCESS"

    elif status == "SUKSES" and user == "system api":
        classification = "AUTO_SUCCESS_OUTSIDE_WINDOW_REVIEW"

    elif status == "SUKSES" and user != "system api" and valid_window:
        classification = "MANUAL_RECOVERED"

    elif status == "SUKSES" and user != "system api":
        classification = "LATE_TRANSFER_MANUAL_RECOVERY"

    elif status == "BELUM DIPROSES" and valid_window:
        classification = "BANK_HIT_FMSS_PENDING"

    elif status == "GAGAL" and "EXPIRED" in ket and valid_window:
        classification = "BANK_HIT_FMSS_EXPIRED"

    elif status == "GAGAL" and valid_window:
        classification = "BANK_HIT_FMSS_FAILED"

    elif (
        delta_seconds is not None
        and delta_seconds > BRITIKET_VALIDITY_MINUTES * 60
    ):
        classification = "LATE_TRANSFER_REVIEW"

    else:
        classification = "MATCH_REVIEW"

    record["STATUS_MATCH"] = classification
    return record


def _britiket_make_audit_record(row, status, method, confidence, note=""):
    record = row.copy()
    record["STATUS_MATCH"] = status
    record["MATCH_METHOD"] = method
    record["MATCH_CONFIDENCE"] = confidence
    record["BRITIKET_NOTE"] = note
    return record


def reconcile_britiket(fmss_file, bank_files):
    """Main BRI Tiket reconciliation. Return all FMSS-oriented results + bank review."""
    fmss_input_diag = _britiket_upload_fingerprint(fmss_file)
    normalized_bank_files = (
        list(bank_files)
        if isinstance(bank_files, (list, tuple))
        else [bank_files]
    )
    normalized_bank_files = [item for item in normalized_bank_files if item is not None]
    bank_input_fingerprints = [
        _britiket_upload_fingerprint(item)
        for item in normalized_bank_files
    ]

    fmss = prepare_britiket_fmss_dataframe(fmss_file)

    valid_request_dates = (
        pd.to_datetime(
            fmss.loc[
                fmss["_BRITIKET_FMSS_VALID"],
                "_FMSS_REQUEST_DT"
            ],
            errors="coerce"
        )
        .dropna()
        .dt.date
    )

    recon_dates = sorted(set(valid_request_dates))
    if not recon_dates:
        raise ValueError(
            "Tidak ada tanggal request FMSS BRI Tiket yang valid."
        )

    bank = prepare_britiket_bank_dataframe(
        bank_files,
        recon_dates,
        "BRI TIKET"
    )
    bank_meta = bank.attrs.get("britiket_bank_meta", {}).copy()

    fmss_records = fmss.to_dict("records")
    bank_records = bank.to_dict("records")

    used_fmss = set()
    used_bank = set()
    blocked_bank = set()

    results = []
    ambiguous = []

    # --------------------------------------------------------
    # A. H-1 MANUAL CARRYOVER YANG TERBUKTI DARI KETERANGAN
    # --------------------------------------------------------
    for fmss_idx, row in enumerate(fmss_records):
        if not row.get("_BRI_CONFIRMED"):
            continue

        source_date = row.get("_FMSS_SOURCE_DATE")
        request_dt = pd.to_datetime(
            row.get("_FMSS_REQUEST_DT"),
            errors="coerce"
        )

        if (
            source_date is not None
            and pd.notna(request_dt)
            and source_date < request_dt.date()
            and str(row.get("_FMSS_USER", "")).strip().lower()
            != "system api"
        ):
            results.append(
                _britiket_make_audit_record(
                    row,
                    "H_MINUS_1_MANUAL_CARRYOVER",
                    "FMSS_SOURCE_DATE_H_MINUS_1",
                    "HIGH",
                    "Keterangan FMSS menunjuk transaksi bank hari sebelumnya; "
                    "tidak dipaksa match ke mutasi tanggal target."
                )
            )
            used_fmss.add(fmss_idx)

    # --------------------------------------------------------
    # B. DUPLICATE FMSS REFERENCE — JANGAN REUSE 1 BANK KE 2 FMSS
    # --------------------------------------------------------
    reference_groups = defaultdict(list)
    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue
        reference = row.get("FMSS_BANK_REFERENCE")
        if _britiket_has_value(reference):
            reference_groups[str(reference)].append(fmss_idx)

    for reference, indexes in reference_groups.items():
        if len(indexes) <= 1:
            continue

        bank_candidates = [
            bank_idx
            for bank_idx, bank_row in enumerate(bank_records)
            if bank_idx not in used_bank
            and britiket_reference_equivalent(
                reference,
                bank_row.get("BANK_REFERENCE")
            )
        ]

        for fmss_idx in indexes:
            results.append(
                _britiket_make_audit_record(
                    fmss_records[fmss_idx],
                    "DUPLICATE_FMSS_REFERENCE_REVIEW",
                    "DUPLICATE_FMSS_BANK_REFERENCE",
                    "REVIEW",
                    f"Reference bank yang sama muncul pada {len(indexes)} row FMSS."
                )
            )
            used_fmss.add(fmss_idx)

        # Bank yang jelas terkait reference duplicate diblok agar tidak muncul
        # lagi sebagai BANK_ONLY. Tidak ada pairing spekulatif ke salah satu FMSS.
        blocked_bank.update(bank_candidates)

    # --------------------------------------------------------
    # C0. NON-ESB SIGNATURE PRE-MATCH — BEFORE ANY ESB CONSUMPTION
    # --------------------------------------------------------
    # Diagnostic V6 membuktikan bahwa pada runtime Streamlit terdapat kasus
    # signature+nominal yang unik tetapi row bank sudah tidak tersedia saat
    # fallback D dijalankan. Untuk menghilangkan ketergantungan pada urutan
    # konsumsi bank, strong evidence non-ESB diproses lebih dahulu.
    #
    # Rule konservatif:
    # - hanya FMSS BRIFMNCORPORATE tanpa ESB,
    # - exact nominal penuh,
    # - exact transaction signature,
    # - key harus 1 FMSS : 1 bank,
    # - duplicate tidak dipaksa match.

    fmss_signature_index = defaultdict(list)
    bank_signature_index = defaultdict(list)

    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue
        if _britiket_has_value(row.get("FMSS_BANK_REFERENCE")):
            # ESB mempunyai jalur strong match sendiri di tahap C.
            continue

        signature = row.get("FMSS_BANK_SIGNATURE")
        if not _britiket_has_value(signature):
            continue

        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        fmss_signature_index[(amount, str(signature))].append(fmss_idx)

    for bank_idx, bank_row in enumerate(bank_records):
        if bank_idx in used_bank or bank_idx in blocked_bank:
            continue

        signature = bank_row.get("BANK_TRANSACTION_SIGNATURE")
        if not _britiket_has_value(signature):
            continue

        amount = int(round(float(bank_row.get("_CREDIT_NUM", 0) or 0)))
        bank_signature_index[(amount, str(signature))].append(bank_idx)

    for key, fmss_indexes in fmss_signature_index.items():
        bank_indexes = bank_signature_index.get(key, [])

        if len(fmss_indexes) == 1 and len(bank_indexes) == 1:
            fmss_idx = fmss_indexes[0]
            bank_idx = bank_indexes[0]

            results.append(
                _britiket_pair_record(
                    fmss_records[fmss_idx],
                    bank_records[bank_idx],
                    "BANK_SIGNATURE_NOMINAL_PREMATCH",
                    "HIGH"
                )
            )
            used_fmss.add(fmss_idx)
            used_bank.add(bank_idx)

        elif len(bank_indexes) > 0:
            # Exact signature tetapi duplicate di salah satu sisi: jangan tebak.
            for fmss_idx in fmss_indexes:
                ambiguous.append(
                    _britiket_make_audit_record(
                        fmss_records[fmss_idx],
                        "AMBIGUOUS_MATCH - BRI TIKET",
                        "DUPLICATE_SIGNATURE_NOMINAL",
                        "LOW",
                        "Signature+nominal non-ESB tidak unique 1-to-1."
                    )
                )
                used_fmss.add(fmss_idx)

            blocked_bank.update(bank_indexes)

    # --------------------------------------------------------
    # C. STRONG MATCH: REFERENCE + NOMINAL
    # --------------------------------------------------------
    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue

        reference = row.get("FMSS_BANK_REFERENCE")
        if not _britiket_has_value(reference):
            continue

        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        candidates = [
            bank_idx
            for bank_idx, bank_row in enumerate(bank_records)
            if bank_idx not in used_bank
            and bank_idx not in blocked_bank
            and int(round(float(bank_row.get("_CREDIT_NUM", 0) or 0)))
            == amount
            and britiket_reference_equivalent(
                reference,
                bank_row.get("BANK_REFERENCE")
            )
        ]

        if len(candidates) == 1:
            bank_idx = candidates[0]
            results.append(
                _britiket_pair_record(
                    row,
                    bank_records[bank_idx],
                    "ESB_REFERENCE_NOMINAL",
                    "HIGH"
                )
            )
            used_fmss.add(fmss_idx)
            used_bank.add(bank_idx)

        elif len(candidates) > 1:
            ambiguous.append(
                _britiket_make_audit_record(
                    row,
                    "AMBIGUOUS_MATCH - BRI TIKET",
                    "MULTIPLE_REFERENCE_MATCH",
                    "LOW",
                    f"Reference+nominal menemukan {len(candidates)} kandidat bank."
                )
            )
            used_fmss.add(fmss_idx)
            blocked_bank.update(candidates)

    # --------------------------------------------------------
    # D. STRONG TEXT FALLBACK UNTUK CHANNEL TANPA ESB DI FMSS
    # --------------------------------------------------------
    # Prioritas D1: signature transaksi terstruktur + nominal.
    # Prioritas D2: containment core description + nominal (legacy V4).
    # Keduanya tetap one-to-one dan hanya berjalan untuk FMSS yang sudah
    # terkonfirmasi BRIFMNCORPORATE.
    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue

        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        fmss_text = _britiket_text(row.get("_FMSS_KETERANGAN", ""))
        fmss_signature = row.get("FMSS_BANK_SIGNATURE")

        candidates = []

        # D1 - deterministic signature, tidak bergantung whitespace/deskripsi panjang.
        if fmss_signature:
            candidates = [
                bank_idx
                for bank_idx, bank_row in enumerate(bank_records)
                if bank_idx not in used_bank
                and bank_idx not in blocked_bank
                and int(round(float(bank_row.get("_CREDIT_NUM", 0) or 0)))
                == amount
                and bank_row.get("BANK_TRANSACTION_SIGNATURE")
                == fmss_signature
            ]

        # D2 - fallback legacy jika signature tidak ditemukan di salah satu sisi.
        if len(candidates) == 0:
            for bank_idx, bank_row in enumerate(bank_records):
                if bank_idx in used_bank or bank_idx in blocked_bank:
                    continue
                if int(round(float(bank_row.get("_CREDIT_NUM", 0) or 0))) != amount:
                    continue

                core_desc = _britiket_text(
                    bank_row.get("_BANK_CORE_DESC", "")
                )
                if len(core_desc) >= 12 and core_desc in fmss_text:
                    candidates.append(bank_idx)

        if len(candidates) == 1:
            bank_idx = candidates[0]
            results.append(
                _britiket_pair_record(
                    row,
                    bank_records[bank_idx],
                    "BANK_DESCRIPTION_NOMINAL",
                    "HIGH"
                )
            )
            used_fmss.add(fmss_idx)
            used_bank.add(bank_idx)

        elif len(candidates) > 1:
            # Strong text/signature tetap tidak boleh memilih salah satu bank jika
            # ternyata duplikat. Karantina agar tidak salah kredit outlet.
            ambiguous.append(
                _britiket_make_audit_record(
                    row,
                    "AMBIGUOUS_MATCH - BRI TIKET",
                    "MULTIPLE_DESCRIPTION_SIGNATURE_MATCH",
                    "LOW",
                    f"Signature/deskripsi+nominal menemukan {len(candidates)} kandidat bank."
                )
            )
            used_fmss.add(fmss_idx)
            blocked_bank.update(candidates)

    # --------------------------------------------------------
    # D2. DUPLICATE TICKET WINDOW COLLISION GUARD
    # --------------------------------------------------------
    # Ticket BRI hanya 000..999 dan berjalan sequential. Karena sequence dapat
    # berputar dalam hari yang sama / lintas hari, nominal penuh yang sama dapat
    # muncul lagi untuk outlet berbeda. Jika dua request nominal sama memiliki
    # lifecycle 2 jam yang overlap, mutasi bank tanpa reference/description kuat
    # TIDAK BOLEH dipilih berdasarkan waktu terdekat karena berisiko salah outlet.
    # Strong evidence pada tahap C/D sudah diproses terlebih dahulu; guard ini
    # hanya berlaku untuk sisa pairing berbasis nominal + waktu.

    remaining_by_amount = defaultdict(list)

    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRITIKET_FMSS_VALID"):
            continue

        request_dt = pd.to_datetime(
            row.get("_FMSS_REQUEST_DT"),
            errors="coerce"
        )
        if pd.isna(request_dt):
            continue

        effective_expiry = pd.to_datetime(
            row.get("_EFFECTIVE_EXPIRES_AT"),
            errors="coerce"
        )
        if pd.isna(effective_expiry) or effective_expiry < request_dt:
            effective_expiry = (
                request_dt
                + pd.Timedelta(minutes=BRITIKET_VALIDITY_MINUTES)
            )

        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        remaining_by_amount[amount].append(
            (fmss_idx, request_dt, effective_expiry)
        )

    for amount, items in remaining_by_amount.items():
        if len(items) <= 1:
            continue

        items = sorted(items, key=lambda item: (item[1], item[0]))

        # Bentuk connected components berdasarkan overlap interval lifecycle.
        components = []
        current = [items[0]]
        current_end = items[0][2]

        for item in items[1:]:
            _, start_dt, end_dt = item

            # Inclusive overlap: bank tepat di boundary 2 jam masih berpotensi
            # eligible untuk request lama dan request baru.
            if start_dt <= current_end:
                current.append(item)
                if end_dt > current_end:
                    current_end = end_dt
            else:
                components.append(current)
                current = [item]
                current_end = end_dt

        components.append(current)

        for component in components:
            if len(component) <= 1:
                continue

            component_fmss_indexes = [item[0] for item in component]

            candidate_bank_indexes = []
            for bank_idx, bank_row in enumerate(bank_records):
                if bank_idx in used_bank or bank_idx in blocked_bank:
                    continue

                bank_amount = int(round(float(
                    bank_row.get("_CREDIT_NUM", 0) or 0
                )))
                if bank_amount != amount:
                    continue

                bank_dt = pd.to_datetime(
                    bank_row.get("_TANGGAL_DT"),
                    errors="coerce"
                )
                if pd.isna(bank_dt):
                    continue

                eligible_count = sum(
                    1
                    for _, start_dt, end_dt in component
                    if start_dt <= bank_dt <= end_dt
                )

                if eligible_count > 0:
                    candidate_bank_indexes.append(bank_idx)

            # Tanpa credit bank yang menyentuh collision window, jangan mengubah
            # status FMSS. Guard hanya mencegah salah atribusi ketika benar-benar
            # ada mutasi yang bisa diklaim oleh lebih dari satu request.
            if not candidate_bank_indexes:
                continue

            outlet_labels = []
            for fmss_idx in component_fmss_indexes:
                row = fmss_records[fmss_idx]
                outlet = str(row.get("id_outlet", "") or "").strip()
                req = pd.to_datetime(
                    row.get("_FMSS_REQUEST_DT"),
                    errors="coerce"
                )
                outlet_labels.append(
                    f"{outlet or 'UNKNOWN'}@{req}"
                )

            note = (
                "Nominal tiket penuh yang sama memiliki lifecycle overlap pada "
                f"{len(component_fmss_indexes)} request FMSS: "
                + "; ".join(outlet_labels)
                + f". Ditemukan {len(candidate_bank_indexes)} credit bank pada "
                "collision window. Tanpa strong reference, engine sengaja tidak "
                "menentukan outlet berdasarkan waktu terdekat."
            )

            for fmss_idx in component_fmss_indexes:
                ambiguous.append(
                    _britiket_make_audit_record(
                        fmss_records[fmss_idx],
                        "AMBIGUOUS_MATCH - BRI TIKET",
                        "DUPLICATE_TICKET_OVERLAP",
                        "LOW",
                        note
                    )
                )
                used_fmss.add(fmss_idx)

            # Semua credit yang bersinggungan dengan collision component diblok
            # agar tidak muncul lagi sebagai BANK_ONLY atau dipakai oleh fallback.
            blocked_bank.update(candidate_bank_indexes)

    # --------------------------------------------------------
    # E. CONFIRMED BRI TANPA REF/TEXT: NOMINAL + REQUEST WINDOW 2 JAM
    # --------------------------------------------------------
    confirmed_groups = defaultdict(list)
    bank_groups = defaultdict(list)

    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue
        if not row.get("_BRITIKET_FMSS_VALID"):
            continue
        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        confirmed_groups[amount].append(fmss_idx)

    for bank_idx, row in enumerate(bank_records):
        if bank_idx in used_bank or bank_idx in blocked_bank:
            continue
        amount = int(round(float(row.get("_CREDIT_NUM", 0) or 0)))
        bank_groups[amount].append(bank_idx)

    for amount, fmss_indexes in confirmed_groups.items():
        bank_indexes = bank_groups.get(amount, [])
        if not bank_indexes:
            continue

        sorted_fmss = sorted(
            fmss_indexes,
            key=lambda idx: (
                pd.to_datetime(
                    fmss_records[idx].get("_FMSS_REQUEST_DT"),
                    errors="coerce"
                ),
                idx
            )
        )
        sorted_bank = sorted(
            bank_indexes,
            key=lambda idx: (
                pd.to_datetime(
                    bank_records[idx].get("_TANGGAL_DT"),
                    errors="coerce"
                ),
                idx
            )
        )

        pair_positions, is_tied = _britiket_valid_pairing(
            [fmss_records[idx] for idx in sorted_fmss],
            [bank_records[idx] for idx in sorted_bank]
        )

        if is_tied and pair_positions:
            for fmss_pos, bank_pos in pair_positions:
                fmss_idx = sorted_fmss[fmss_pos]
                bank_idx = sorted_bank[bank_pos]
                ambiguous.append(
                    _britiket_make_audit_record(
                        fmss_records[fmss_idx],
                        "AMBIGUOUS_MATCH - BRI TIKET",
                        "CONFIRMED_NOMINAL_TIME_TIE",
                        "LOW",
                        "Nominal+window 2 jam memiliki pairing optimal lebih dari satu."
                    )
                )
                used_fmss.add(fmss_idx)
                blocked_bank.add(bank_idx)
            continue

        for fmss_pos, bank_pos in pair_positions:
            fmss_idx = sorted_fmss[fmss_pos]
            bank_idx = sorted_bank[bank_pos]

            if fmss_idx in used_fmss or bank_idx in used_bank:
                continue

            results.append(
                _britiket_pair_record(
                    fmss_records[fmss_idx],
                    bank_records[bank_idx],
                    "CONFIRMED_NOMINAL_TIME_2H",
                    "HIGH"
                )
            )
            used_fmss.add(fmss_idx)
            used_bank.add(bank_idx)

    # --------------------------------------------------------
    # F. MANUAL SAME-DAY — BANK DAPAT TERLIHAT SEBELUM WAKTU PIC
    # --------------------------------------------------------
    # Fallback hanya jika amount exact dan kandidat bank tunggal dalam 6 jam
    # sebelum timestamp FMSS. Dipakai karena pada manual historical timestamp
    # request asli kadang tidak lagi tersedia.
    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue
        if str(row.get("_FMSS_USER", "")).strip().lower() == "system api":
            continue

        request_dt = pd.to_datetime(
            row.get("_FMSS_REQUEST_DT"),
            errors="coerce"
        )
        if pd.isna(request_dt):
            continue

        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        candidates = []

        for bank_idx, bank_row in enumerate(bank_records):
            if bank_idx in used_bank or bank_idx in blocked_bank:
                continue
            if int(round(float(bank_row.get("_CREDIT_NUM", 0) or 0))) != amount:
                continue

            bank_dt = pd.to_datetime(
                bank_row.get("_TANGGAL_DT"),
                errors="coerce"
            )
            if pd.isna(bank_dt):
                continue

            backward_seconds = (request_dt - bank_dt).total_seconds()
            if 0 <= backward_seconds <= 6 * 3600:
                candidates.append(bank_idx)

        if len(candidates) == 1:
            bank_idx = candidates[0]
            results.append(
                _britiket_pair_record(
                    row,
                    bank_records[bank_idx],
                    "MANUAL_BACKWARD_UNIQUE",
                    "MEDIUM"
                )
            )
            used_fmss.add(fmss_idx)
            used_bank.add(bank_idx)

    # --------------------------------------------------------
    # G. INCIDENT DISCOVERY: NON-SUKSES + EXACT NOMINAL + 2 JAM
    # --------------------------------------------------------
    unresolved_groups = defaultdict(list)
    remaining_bank_groups = defaultdict(list)

    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if row.get("_BRI_CONFIRMED"):
            continue
        if str(row.get("_FMSS_STATUS", "")).upper() == "SUKSES":
            continue
        if not row.get("_BRITIKET_FMSS_VALID"):
            continue

        amount = int(round(float(row.get("NOMINAL_ASLI", 0) or 0)))
        unresolved_groups[amount].append(fmss_idx)

    for bank_idx, row in enumerate(bank_records):
        if bank_idx in used_bank or bank_idx in blocked_bank:
            continue
        amount = int(round(float(row.get("_CREDIT_NUM", 0) or 0)))
        remaining_bank_groups[amount].append(bank_idx)

    for amount, fmss_indexes in unresolved_groups.items():
        bank_indexes = remaining_bank_groups.get(amount, [])
        if not bank_indexes:
            continue

        sorted_fmss = sorted(
            fmss_indexes,
            key=lambda idx: (
                pd.to_datetime(
                    fmss_records[idx].get("_FMSS_REQUEST_DT"),
                    errors="coerce"
                ),
                idx
            )
        )
        sorted_bank = sorted(
            bank_indexes,
            key=lambda idx: (
                pd.to_datetime(
                    bank_records[idx].get("_TANGGAL_DT"),
                    errors="coerce"
                ),
                idx
            )
        )

        pair_positions, is_tied = _britiket_valid_pairing(
            [fmss_records[idx] for idx in sorted_fmss],
            [bank_records[idx] for idx in sorted_bank]
        )

        if is_tied and pair_positions:
            for fmss_pos, bank_pos in pair_positions:
                fmss_idx = sorted_fmss[fmss_pos]
                bank_idx = sorted_bank[bank_pos]
                ambiguous.append(
                    _britiket_make_audit_record(
                        fmss_records[fmss_idx],
                        "AMBIGUOUS_MATCH - BRI TIKET",
                        "NOMINAL_TIME_2H_TIE",
                        "LOW",
                        "Exact nominal+window 2 jam tidak cukup membedakan kandidat."
                    )
                )
                used_fmss.add(fmss_idx)
                blocked_bank.add(bank_idx)
            continue

        for fmss_pos, bank_pos in pair_positions:
            fmss_idx = sorted_fmss[fmss_pos]
            bank_idx = sorted_bank[bank_pos]

            if fmss_idx in used_fmss or bank_idx in used_bank:
                continue

            results.append(
                _britiket_pair_record(
                    fmss_records[fmss_idx],
                    bank_records[bank_idx],
                    "NOMINAL_TIME_WINDOW_2H",
                    "HIGH"
                )
            )
            used_fmss.add(fmss_idx)
            used_bank.add(bank_idx)

    # --------------------------------------------------------
    # H. LATE TRANSFER > 2 JAM
    # --------------------------------------------------------
    # Tidak di-auto-pair untuk FMSS non-confirmed. Setelah >2 jam, exact nominal
    # saja tidak cukup aman untuk membuktikan bahwa credit bank berasal dari tiket
    # yang sudah expired. Record bank tetap masuk BANK_ONLY_REVIEW dan dapat
    # ditelusuri manual. Late transfer yang SUDAH mempunyai BRIFMNCORPORATE/ref
    # tetap dapat terklasifikasi dari strong match pada tahap sebelumnya.

    # --------------------------------------------------------
    # I. CONFIRMED BRI FMSS YANG TIDAK ADA DI UPLOAD BANK
    # --------------------------------------------------------
    bank_observed_last = bank_meta.get("observed_last_transaction", pd.NaT)

    for fmss_idx, row in enumerate(fmss_records):
        if fmss_idx in used_fmss:
            continue
        if not row.get("_BRI_CONFIRMED"):
            continue

        transfer_dt = pd.to_datetime(
            row.get("_FMSS_TRANSFER_DT"),
            errors="coerce"
        )

        if (
            pd.notna(bank_observed_last)
            and pd.notna(transfer_dt)
            and transfer_dt > pd.Timestamp(bank_observed_last)
        ):
            status = "NEED_BANK_COVERAGE"
            note = (
                "FMSS sudah membuktikan channel BRIFMNCORPORATE, tetapi waktu "
                "proses FMSS berada setelah transaksi terakhir pada mutasi bank yang di-upload."
            )
        else:
            status = "CONFIRMED_BRI_BANK_NOT_FOUND"
            note = (
                "FMSS sudah BRIFMNCORPORATE tetapi pasangan bank tidak ditemukan "
                "pada file yang di-upload; cek coverage/cutoff/file D+1."
            )

        results.append(
            _britiket_make_audit_record(
                row,
                status,
                "CONFIRMED_BRI_NO_BANK_ROW",
                "REVIEW",
                note
            )
        )
        used_fmss.add(fmss_idx)

    # --------------------------------------------------------
    # J. BANK YANG TERSISA — HANYA TARGET DATE D YANG DIREVIEW
    # --------------------------------------------------------
    target_dates = set(recon_dates)
    fmss_snapshot = extract_h0_snapshot_datetime_from_filename(
        getattr(fmss_file, "name", "")
    )

    bank_review = []

    for bank_idx, row in enumerate(bank_records):
        if bank_idx in used_bank or bank_idx in blocked_bank:
            continue

        bank_dt = pd.to_datetime(
            row.get("_TANGGAL_DT"),
            errors="coerce"
        )
        if pd.isna(bank_dt) or bank_dt.date() not in target_dates:
            # D+1 hanya search pool cutoff, bukan issue D.
            continue

        record = row.copy()

        if pd.notna(fmss_snapshot) and bank_dt > pd.Timestamp(fmss_snapshot):
            record["STATUS_MATCH"] = "PENDING_FMSS_SNAPSHOT"
            record["MATCH_METHOD"] = "BANK_NEWER_THAN_FMSS_SNAPSHOT"
            record["MATCH_CONFIDENCE"] = "PENDING_COVERAGE"
        else:
            record["STATUS_MATCH"] = "BANK_ONLY_REVIEW"
            record["MATCH_METHOD"] = "NO_SAFE_FMSS_MATCH"
            record["MATCH_CONFIDENCE"] = "REVIEW"

        bank_review.append(record)

    result_df = pd.DataFrame(results)
    bank_review_df = pd.DataFrame(bank_review)
    ambiguous_df = pd.DataFrame(ambiguous)

    # --------------------------------------------------------
    # META / REGRESSION AUDIT
    # --------------------------------------------------------
    recon_mode = get_recon_mode(recon_dates, get_jakarta_now())

    status_counts = (
        result_df["STATUS_MATCH"].value_counts().to_dict()
        if not result_df.empty
        and "STATUS_MATCH" in result_df.columns
        else {}
    )

    critical_statuses = {
        "BANK_HIT_FMSS_PENDING",
        "BANK_HIT_FMSS_EXPIRED",
        "BANK_HIT_FMSS_FAILED"
    }
    manual_statuses = {
        "MANUAL_RECOVERED",
        "MANUAL_RECOVERED_REQUEST_TIME_UNKNOWN",
        "LATE_TRANSFER_MANUAL_RECOVERY"
    }
    cutoff_late_statuses = {
        "POST_CUTOFF_TRANSFER",
        "LATE_TRANSFER_REVIEW"
    }

    critical_mask = (
        result_df["STATUS_MATCH"].isin(critical_statuses)
        if not result_df.empty
        else pd.Series(dtype=bool)
    )

    # --------------------------------------------------------
    # V7 DIAGNOSTIC — NON-ESB SYSTEM API CANDIDATES
    # --------------------------------------------------------
    diagnostic_rows = []
    fmss_diag_mask = (
        fmss["_BRI_CONFIRMED"].fillna(False)
        & fmss["_FMSS_STATUS"].astype(str).eq("SUKSES")
        & fmss["_FMSS_USER"].astype(str).str.strip().str.lower().eq("system api")
        & (~fmss["FMSS_BANK_REFERENCE"].map(_britiket_has_value))
    )

    for _, frow in fmss.loc[fmss_diag_mask].iterrows():
        source_row = int(frow.get("_BRITIKET_FMSS_SOURCE_ROW", 0) or 0)
        amount = int(round(float(frow.get("NOMINAL_ASLI", 0) or 0)))
        fmss_signature = frow.get("FMSS_BANK_SIGNATURE")
        fmss_text = _britiket_text(frow.get("_FMSS_KETERANGAN", ""))

        amount_candidates = bank[
            pd.to_numeric(bank["_CREDIT_NUM"], errors="coerce")
            .fillna(0).round().astype("int64").eq(amount)
        ].copy()

        if fmss_signature:
            signature_candidates = amount_candidates[
                amount_candidates["BANK_TRANSACTION_SIGNATURE"]
                .fillna("").astype(str).eq(str(fmss_signature))
            ].copy()
        else:
            signature_candidates = amount_candidates.iloc[0:0].copy()

        description_candidate_indexes = []
        for bidx, brow in amount_candidates.iterrows():
            core_desc = _britiket_text(brow.get("_BANK_CORE_DESC", ""))
            if len(core_desc) >= 12 and core_desc in fmss_text:
                description_candidate_indexes.append(bidx)
        description_candidates = amount_candidates.loc[description_candidate_indexes].copy()

        result_match = result_df[
            pd.to_numeric(
                result_df.get(
                    "_BRITIKET_FMSS_SOURCE_ROW",
                    pd.Series(index=result_df.index, dtype="float64")
                ),
                errors="coerce"
            ).eq(source_row)
        ] if not result_df.empty else pd.DataFrame()

        result_status = (
            str(result_match.iloc[0].get("STATUS_MATCH", ""))
            if not result_match.empty else "NOT_IN_RESULT"
        )
        result_method = (
            str(result_match.iloc[0].get("MATCH_METHOD", ""))
            if not result_match.empty else ""
        )

        best_bank = (
            signature_candidates.iloc[0]
            if len(signature_candidates) == 1
            else description_candidates.iloc[0]
            if len(description_candidates) == 1
            else amount_candidates.iloc[0]
            if len(amount_candidates) == 1
            else None
        )

        diagnostic_rows.append({
            "FMSS_SOURCE_ROW": source_row,
            "ID_DEPOSIT": frow.get("id_deposit", ""),
            "ID_OUTLET": frow.get("id_outlet", ""),
            "NOMINAL": amount,
            "REQUEST_DT": frow.get("_FMSS_REQUEST_DT"),
            "FMSS_SIGNATURE": fmss_signature or "",
            "BANK_AMOUNT_CANDIDATES": int(len(amount_candidates)),
            "BANK_SIGNATURE_MATCHES": int(len(signature_candidates)),
            "BANK_DESCRIPTION_MATCHES": int(len(description_candidates)),
            "BANK_MATCH_DT": (best_bank.get("_TANGGAL_DT") if best_bank is not None else pd.NaT),
            "BANK_SOURCE_ROW": (best_bank.get("SOURCE_ROW") if best_bank is not None else None),
            "BANK_SIGNATURE": (best_bank.get("BANK_TRANSACTION_SIGNATURE", "") if best_bank is not None else ""),
            "RESULT_STATUS": result_status,
            "RESULT_METHOD": result_method,
        })

    non_esb_diagnostic_df = pd.DataFrame(diagnostic_rows)

    fmss_acceptance_match = (
        fmss_input_diag.get("sha256") == BRITIKET_ACCEPTANCE_FMSS_SHA256
        and int(len(fmss)) == BRITIKET_ACCEPTANCE_FMSS_ROWS
    )
    bank_acceptance_match = (
        len(bank_input_fingerprints) == 1
        and bank_input_fingerprints[0].get("sha256") == BRITIKET_ACCEPTANCE_BANK_SHA256
        and bool(bank_meta.get("source_diagnostics"))
        and int(bank_meta["source_diagnostics"][0].get("raw_rows", -1))
            == BRITIKET_ACCEPTANCE_BANK_ROWS
    )

    meta = {
        "recon_dates": recon_dates,
        "recon_mode": recon_mode,
        "fmss_snapshot": fmss_snapshot,
        "bank_snapshot": bank_meta.get("snapshot_datetime", pd.NaT),
        "bank_snapshot_verified": bank_meta.get("snapshot_verified", False),
        "bank_observed_last_transaction": bank_meta.get(
            "observed_last_transaction",
            pd.NaT
        ),
        "bank_coverage_dates": bank_meta.get("coverage_dates", []),
        "bank_source_files": bank_meta.get("source_files", []),
        "fmss_total_rows": len(fmss),
        "bank_credit_rows_in_search_pool": len(bank),
        "auto_success_count": int(status_counts.get("AUTO_SUCCESS", 0)),
        "manual_recovered_count": int(sum(
            status_counts.get(status, 0)
            for status in manual_statuses
        )),
        "critical_count": int(sum(
            status_counts.get(status, 0)
            for status in critical_statuses
        )),
        "critical_nominal": float(
            result_df.loc[critical_mask, "NOMINAL_ASLI"].sum()
            if not result_df.empty
            and "NOMINAL_ASLI" in result_df.columns
            else 0
        ),
        "cutoff_late_count": int(sum(
            status_counts.get(status, 0)
            for status in cutoff_late_statuses
        )),
        "bank_review_count": len(bank_review_df),
        "ambiguous_count": len(ambiguous_df),
        "engine_version": BRITIKET_ENGINE_VERSION,
        "auto_success_esb_count": int(
            ((result_df["STATUS_MATCH"] == "AUTO_SUCCESS")
             & (result_df["MATCH_METHOD"] == "ESB_REFERENCE_NOMINAL")).sum()
        ) if (not result_df.empty and "MATCH_METHOD" in result_df.columns) else 0,
        "auto_success_description_count": int(
            ((result_df["STATUS_MATCH"] == "AUTO_SUCCESS")
             & result_df["MATCH_METHOD"].isin({
                 "BANK_SIGNATURE_NOMINAL_PREMATCH",
                 "BANK_DESCRIPTION_NOMINAL"
             })).sum()
        ) if (not result_df.empty and "MATCH_METHOD" in result_df.columns) else 0,
        "diagnostic_runtime": {
            "python_version": sys.version.split()[0],
            "pandas_version": pd.__version__,
        },
        "diagnostic_fmss_input": fmss_input_diag,
        "diagnostic_bank_inputs": bank_input_fingerprints,
        "diagnostic_bank_sources": bank_meta.get("source_diagnostics", []),
        "diagnostic_non_esb": non_esb_diagnostic_df,
        "diagnostic_acceptance_fmss_match": bool(fmss_acceptance_match),
        "diagnostic_acceptance_bank_match": bool(bank_acceptance_match),
        "diagnostic_acceptance_dataset_match": bool(
            fmss_acceptance_match and bank_acceptance_match
        ),
        "status_counts": status_counts
    }

    return (
        result_df,
        bank_review_df,
        ambiguous_df,
        meta
    )


def render_britiket_dashboard():
    """Production UI BRI Tiket. Matching engine dan engine VA lain tidak disentuh."""
    results = st.session_state.df_britiket_results
    bank_review = st.session_state.df_britiket_bank_review
    ambiguous = st.session_state.df_britiket_ambiguous
    meta = st.session_state.britiket_meta

    # ========================================================
    # PREPARE GROUPS
    # ========================================================
    critical_statuses = {
        "BANK_HIT_FMSS_PENDING",
        "BANK_HIT_FMSS_EXPIRED",
        "BANK_HIT_FMSS_FAILED"
    }
    manual_statuses = {
        "MANUAL_RECOVERED",
        "MANUAL_RECOVERED_REQUEST_TIME_UNKNOWN",
        "LATE_TRANSFER_MANUAL_RECOVERY"
    }
    cutoff_late_statuses = {
        "POST_CUTOFF_TRANSFER",
        "LATE_TRANSFER_REVIEW"
    }
    coverage_review_statuses = {
        "NEED_BANK_COVERAGE",
        "CONFIRMED_BRI_BANK_NOT_FOUND",
        "DUPLICATE_FMSS_REFERENCE_REVIEW",
        "AUTO_SUCCESS_OUTSIDE_WINDOW_REVIEW",
        "TIME_ANOMALY_REVIEW",
        "MATCH_REVIEW",
        "H_MINUS_1_MANUAL_CARRYOVER"
    }

    if not results.empty:
        critical = results[
            results["STATUS_MATCH"].isin(critical_statuses)
        ].copy()
        manual = results[
            results["STATUS_MATCH"].isin(manual_statuses)
        ].copy()
        cutoff_late = results[
            results["STATUS_MATCH"].isin(cutoff_late_statuses)
        ].copy()
        coverage_review = results[
            results["STATUS_MATCH"].isin(coverage_review_statuses)
        ].copy()
        auto_success = results[
            results["STATUS_MATCH"].eq("AUTO_SUCCESS")
        ].copy()
    else:
        critical = pd.DataFrame()
        manual = pd.DataFrame()
        cutoff_late = pd.DataFrame()
        coverage_review = pd.DataFrame()
        auto_success = pd.DataFrame()

    # ========================================================
    # HEADER PRODUKSI
    # ========================================================
    st.divider()
    st.subheader("🎫 Rekonsiliasi BRI Tiket")

    st.caption(
        "Periode request FMSS: "
        f"**{safe_date_string(meta.get('recon_dates', []))}** | "
        "Masa berlaku tiket: **2 jam**"
    )

    coverage_dates = meta.get("bank_coverage_dates", [])
    if coverage_dates:
        st.caption(
            "Coverage mutasi BRI: **"
            + ", ".join(
                pd.Timestamp(value).strftime("%d/%m/%Y")
                for value in coverage_dates
            )
            + "**"
        )

    if meta.get("recon_mode") == "H0":
        st.info(
            "🟦 **Mode H0 / Intraday.** Hasil mengikuti snapshot FMSS dan mutasi "
            "BRI yang di-upload. Data yang belum tercakup snapshot bank tidak langsung "
            "dianggap sebagai issue."
        )

    # ========================================================
    # STATUS REKONSILIASI
    # ========================================================
    critical_count = int(meta.get("critical_count", 0))
    critical_nominal = float(meta.get("critical_nominal", 0) or 0)
    ambiguous_count = int(len(ambiguous))
    review_count = int(
        len(cutoff_late)
        + len(coverage_review)
        + len(bank_review)
    )

    if critical_count > 0:
        st.error(
            "🚨 **Perlu tindakan CS.** Ditemukan transaksi yang sudah masuk BRI "
            "tetapi FMSS belum normal. Prioritaskan tabel Bank Hit / FMSS Issue di bawah."
        )
    elif ambiguous_count > 0:
        st.warning(
            "⚠️ **Tidak ada critical bank-hit yang terkonfirmasi, tetapi ada transaksi ambiguous.** "
            "Jangan lakukan atribusi outlet sebelum review manual selesai."
        )
    elif review_count > 0:
        st.warning(
            "🟡 **Tidak ada critical Bank Hit / FMSS Issue.** Namun masih ada transaksi "
            "review yang perlu diperiksa sebelum rekonsiliasi dinyatakan clean."
        )
    else:
        st.success(
            "✅ **Rekonsiliasi clean.** Tidak ditemukan critical issue, ambiguous, "
            "cutoff/late, coverage review, maupun bank review."
        )

    # ========================================================
    # 1. PERLU TINDAKAN CS
    # ========================================================
    st.markdown("### 🚨 Perlu Tindakan CS")
    a1, a2, a3 = st.columns(3)
    a1.metric(
        "Bank Hit / FMSS Issue",
        f"{critical_count:,} Trx"
    )
    a2.metric(
        "Nominal Terdampak",
        format_rupiah(critical_nominal)
    )
    a3.metric(
        "Ambiguous",
        f"{ambiguous_count:,} Trx"
    )

    # ========================================================
    # 2. PERLU REVIEW
    # ========================================================
    st.markdown("### ⚠️ Perlu Review")
    r1, r2, r3 = st.columns(3)
    r1.metric(
        "Cutoff / Late",
        f"{len(cutoff_late):,} Trx"
    )
    r2.metric(
        "Coverage / Data Review",
        f"{len(coverage_review):,} Trx"
    )
    r3.metric(
        "Bank Review",
        f"{len(bank_review):,} Trx"
    )

    # ========================================================
    # 3. SUDAH SELESAI
    # ========================================================
    st.markdown("### ✅ Sudah Selesai")
    s1, s2 = st.columns(2)
    s1.metric(
        "Auto Success",
        f"{meta.get('auto_success_count', 0):,} Trx"
    )
    s2.metric(
        "Sudah Direcovery Manual",
        f"{meta.get('manual_recovered_count', 0):,} Trx"
    )

    # ========================================================
    # TABLE HELPERS
    # ========================================================
    def show_fmss_table(frame):
        cols = [
            col
            for col in [
                "id_deposit",
                "id_outlet",
                "nama_pemilik",
                "TICKET_3D",
                "NOMINAL_ASLI",
                "_FMSS_REQUEST_DT",
                "MATCH_BANK_DATETIME",
                "TIME_DIFFERENCE_MINUTES",
                "_FMSS_STATUS",
                "_FMSS_USER",
                "STATUS_MATCH",
                "MATCH_METHOD",
                "MATCH_CONFIDENCE",
                "BANK_REFERENCE",
                "FMSS_BANK_REFERENCE",
                "BRITIKET_NOTE"
            ]
            if col in frame.columns
        ]
        st.dataframe(
            frame[cols],
            use_container_width=True,
            hide_index=True
        )

    # ========================================================
    # ACTION TABLES — URUT BERDASARKAN PRIORITAS OPERASIONAL
    # ========================================================
    st.divider()
    st.subheader("📋 Detail Tindak Lanjut")

    if not critical.empty:
        st.error(
            f"**Prioritas utama: {len(critical):,} transaksi.** Uang sudah masuk BRI "
            "dalam lifecycle tiket, tetapi FMSS masih Pending/Gagal/Expired."
        )
        show_fmss_table(critical)
    else:
        st.success("Tidak ada transaksi Bank Hit / FMSS Issue yang terkonfirmasi.")

    if not ambiguous.empty:
        with st.expander(
            f"⚠️ Ambiguous — wajib review manual ({len(ambiguous):,})",
            expanded=True
        ):
            st.caption(
                "Engine sengaja tidak memilih outlet ketika kandidat tidak dapat "
                "dibuktikan secara aman. Jangan melakukan auto-attribution pada transaksi ini."
            )
            show_fmss_table(ambiguous)

    if not cutoff_late.empty:
        with st.expander(
            f"🟠 Cutoff / Late Transfer ({len(cutoff_late):,})",
            expanded=False
        ):
            st.caption(
                "POST_CUTOFF_TRANSFER = uang masuk setelah effective close tiket. "
                "LATE_TRANSFER_REVIEW = transfer ditemukan setelah masa berlaku 2 jam."
            )
            show_fmss_table(cutoff_late)

    if not coverage_review.empty:
        with st.expander(
            f"🔎 Coverage / Data Review ({len(coverage_review):,})",
            expanded=False
        ):
            st.caption(
                "Periksa kelengkapan coverage mutasi, carryover, duplicate reference, "
                "atau anomali waktu sebelum menutup rekonsiliasi."
            )
            show_fmss_table(coverage_review)

    if not bank_review.empty:
        with st.expander(
            f"🏦 Bank Review ({len(bank_review):,})",
            expanded=False
        ):
            st.caption(
                "Ada kredit BRI yang belum menemukan pasangan FMSS yang aman. "
                "Review apakah transaksi non-ticket, carryover, atau perlu investigasi lebih lanjut."
            )
            bank_cols = [
                col
                for col in [
                    "_TANGGAL_DT",
                    "TICKET_3D",
                    "_CREDIT_NUM",
                    "BANK_REFERENCE",
                    "BANK_SEQ",
                    "_DESC_VALUE",
                    "STATUS_MATCH",
                    "MATCH_METHOD",
                    "MATCH_CONFIDENCE",
                    "SOURCE_FILE",
                    "SOURCE_ROW"
                ]
                if col in bank_review.columns
            ]
            st.dataframe(
                bank_review[bank_cols],
                use_container_width=True,
                hide_index=True
            )

    # ========================================================
    # AUDIT / RESOLVED TABLES — BUKAN PRIORITAS HARIAN
    # ========================================================
    st.divider()
    st.subheader("✅ Transaksi Selesai / Audit")

    if not manual.empty:
        with st.expander(
            f"✅ Sudah Direcovery Manual ({len(manual):,})",
            expanded=False
        ):
            st.caption(
                "Transaksi sudah selesai, tetapi bukan melalui auto-process normal. "
                "Bagian ini untuk audit proses, bukan antrean tindakan utama CS."
            )
            show_fmss_table(manual)

    if not auto_success.empty:
        with st.expander(
            f"✅ Auto Success Normal ({len(auto_success):,})",
            expanded=False
        ):
            show_fmss_table(auto_success)

    # ========================================================
    # INFO TEKNIS — DEFAULT OFF DI PRODUCTION
    # ========================================================
    if SHOW_BRITIKET_DEBUG:
        with st.expander("🧪 Info Teknis BRI Tiket", expanded=False):
            runtime_diag = meta.get("diagnostic_runtime", {})
            st.caption(
                f"Engine internal: **{meta.get('engine_version', '-')}** | "
                f"Python **{runtime_diag.get('python_version', '-')}** | "
                f"pandas **{runtime_diag.get('pandas_version', '-')}**"
            )

            fmss_diag = meta.get("diagnostic_fmss_input", {})
            bank_diag = meta.get("diagnostic_bank_sources", [])
            input_rows = [{
                "TYPE": "FMSS",
                "FILE": fmss_diag.get("file_name", ""),
                "SIZE_BYTES": fmss_diag.get("size_bytes", 0),
                "SHA256": fmss_diag.get("sha256", ""),
                "RAW_ROWS": meta.get("fmss_total_rows", 0),
            }]
            for item in bank_diag:
                input_rows.append({
                    "TYPE": "BRI",
                    "FILE": item.get("file_name", ""),
                    "SIZE_BYTES": item.get("size_bytes", 0),
                    "SHA256": item.get("sha256", ""),
                    "RAW_ROWS": item.get("raw_rows", 0),
                })

            st.dataframe(
                pd.DataFrame(input_rows),
                use_container_width=True,
                hide_index=True
            )

            non_esb_diag = meta.get("diagnostic_non_esb", pd.DataFrame())
            if isinstance(non_esb_diag, pd.DataFrame) and not non_esb_diag.empty:
                st.dataframe(
                    non_esb_diag,
                    use_container_width=True,
                    hide_index=True
                )

    # ========================================================
    # EXPORT KHUSUS BRI TIKET
    # ========================================================
    st.divider()
    st.subheader("📥 Export Laporan BRI Tiket")

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        status_counts = meta.get("status_counts", {})
        summary_rows = [
            ("Mode Rekonsiliasi", meta.get("recon_mode", "")),
            ("Engine Internal", meta.get("engine_version", "")),
            ("Auto Success", meta.get("auto_success_count", 0)),
            ("Auto Success - ESB/Reference", meta.get("auto_success_esb_count", 0)),
            ("Auto Success - Description/Signature", meta.get("auto_success_description_count", 0)),
            ("Manual Recovered", meta.get("manual_recovered_count", 0)),
            ("Critical Bank Hit / FMSS Issue", meta.get("critical_count", 0)),
            ("Critical Nominal", meta.get("critical_nominal", 0)),
            ("Cutoff / Late", meta.get("cutoff_late_count", 0)),
            ("Coverage / Data Review", len(coverage_review)),
            ("Bank Review", meta.get("bank_review_count", 0)),
            ("Ambiguous", meta.get("ambiguous_count", 0)),
            ("FMSS Snapshot", str(meta.get("fmss_snapshot", ""))),
            ("Bank Snapshot", str(meta.get("bank_snapshot", ""))),
            ("Bank Last Transaction", str(meta.get("bank_observed_last_transaction", ""))),
            ("Bank Coverage Dates", ", ".join(str(x) for x in meta.get("bank_coverage_dates", [])))
        ]
        for status_name, count in sorted(status_counts.items()):
            summary_rows.append((f"STATUS::{status_name}", count))

        pd.DataFrame(
            summary_rows,
            columns=["METRIC", "VALUE"]
        ).to_excel(writer, sheet_name="SUMMARY", index=False)

        def export_sheet(frame, sheet_name, empty_text):
            if frame is not None and not frame.empty:
                frame.to_excel(writer, sheet_name=sheet_name, index=False)
            else:
                pd.DataFrame({"INFO": [empty_text]}).to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False
                )

        export_sheet(auto_success, "AUTO_SUCCESS", "Tidak ada AUTO_SUCCESS.")
        export_sheet(critical, "INCIDENT_FMSS", "Tidak ada Bank Hit / FMSS Issue.")
        export_sheet(manual, "MANUAL_RECOVERED", "Tidak ada manual recovery.")
        export_sheet(cutoff_late, "CUTOFF_LATE", "Tidak ada cutoff/late transfer.")
        export_sheet(coverage_review, "COVERAGE_REVIEW", "Tidak ada coverage/data review.")
        export_sheet(bank_review, "BANK_REVIEW", "Tidak ada bank review.")
        export_sheet(ambiguous, "AMBIGUOUS", "Tidak ada ambiguous match.")
        export_sheet(results, "ALL_FMSS_RESULTS", "Tidak ada hasil FMSS BRI Tiket.")

    output.seek(0)
    st.download_button(
        label="📥 Download Laporan BRI Tiket (.xlsx)",
        data=output.getvalue(),
        file_name=(
            "Laporan_Rekonsiliasi_BRI_TIKET_"
            f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        ),
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        type="primary",
        use_container_width=True
    )


# ============================================================
# MUAMALATVA V1 — independent reconciliation (no VA pipeline changes)
# ============================================================
from decimal import Decimal, InvalidOperation

MUAMALAT_ENGINE_VERSION = "1.0.0"
MUAMALAT_FEE = Decimal('2000')
_MUA_BANK_COLS = ['Nomor Referensi','Tgl Transaksi','Tgl Efektif','Debit','Kredit','Saldo','Keterangan']
_MUA_FMSS_COLS = ['id_deposit','id_outlet','tanggal_transfer','keterangan','nominal','status']


def _mua_amount(value, blank_zero=False):
    s = str(value).strip()
    if not s and blank_zero:
        return Decimal(0)
    # Export sample uses ungrouped decimals with dot decimal separator.
    if not re.fullmatch(r'[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{1,2})?', s):
        raise ValueError(f'Nominal tidak valid: {s!r}')
    n = Decimal(s.replace(',', ''))
    if not n.is_finite():
        raise ValueError('Nominal tidak finite')
    return n


def _mua_number(n):
    return int(n) if n == n.to_integral_value() else float(n)


def _mua_sum(records, field):
    return _mua_number(sum((Decimal(str(r.get(field,0))) for r in records),Decimal(0)))


def _mua_date(s):
    for fmt in ('%d-%b-%Y','%d-%m-%Y','%Y-%m-%d','%d/%m/%Y'):
        try:
            return datetime.strptime(str(s).strip(), fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f'Tanggal tidak valid: {s!r}')


def _mua_read_csv(file):
    name = str(getattr(file,'name','CSV'))
    file.seek(0)
    raw = file.read()
    file.seek(0)
    if isinstance(raw, bytes):
        try:
            text = raw.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = raw.decode('cp1252')
    else:
        text = str(raw)
    # Both supplied formats use commas, CR/LF or CR and optional trailing empty fields.
    rows = list(csv.reader(io.StringIO(text, newline=''), strict=True, skipinitialspace=True))
    return name, [(i+1,[v.strip() for v in r]) for i,r in enumerate(rows) if any(v.strip() for v in r)]


def _mua_table(rows, required, name):
    for pos,(_,r) in enumerate(rows):
        hdr = [v.lower() for v in r]
        if set(x.lower() for x in required).issubset(hdr):
            if len(set(x for x in hdr if x)) != len([x for x in hdr if x]):
                raise ValueError(f'{name}: header duplikat')
            records=[]
            for line,values in rows[pos+1:]:
                if len(values)>len(hdr) and any(values[len(hdr):]):
                    raise ValueError(f'{name}: kolom ekstra pada baris {line}')
                if len(values)<len(hdr) and any(hdr[len(values):]):
                    raise ValueError(f'{name}: kolom kurang pada baris {line}')
                records.append((line,{k:v for k,v in zip(hdr,values) if k}))
            return rows[:pos],records
    raise ValueError(f'{name}: header tidak dikenali; gunakan format ekspor yang benar, bukan file kosong/rusak.')


def _mua_bank_file(file):
    name, rows = _mua_read_csv(file)
    meta_rows, data = _mua_table(rows,_MUA_BANK_COLS,name)
    meta = {r[0].lower():r[1] for _,r in meta_rows if len(r)>=2}
    if not any(r[0].upper()=='ACCOUNT STATEMENT' for _,r in meta_rows):
        raise ValueError(f'{name}: bukan ACCOUNT STATEMENT Muamalat yang didukung.')
    if meta.get('currency','').upper()!='IDR' or not meta.get('account no'):
        raise ValueError(f'{name}: rekening atau mata uang IDR tidak valid.')
    period = meta.get('period','')
    period_dates = [_mua_date(x) for x in re.findall(r'\d{2}-[A-Za-z]{3}-\d{4}',period)]
    if not period_dates:
        raise ValueError(f'{name}: metadata Period tidak dapat dibaca.')
    if len(period_dates)>2 or period_dates!=sorted(period_dates):
        raise ValueError(f'{name}: periode tidak valid.')
    all_rows=[]; review=[]; bank=[]; breaks=[]; prev=None; opening=None
    for line,r in data:
        try:
            debit=_mua_amount(r['debit'],True); credit=_mua_amount(r['kredit'],True); balance=_mua_amount(r['saldo'])
            posting=_mua_date(r['tgl transaksi']); effective=_mua_date(r['tgl efektif'])
            if min(debit,credit)<0 or (debit>0 and credit>0):
                raise ValueError('debit/kredit tidak valid')
        except (ValueError,InvalidOperation,KeyError) as e:
            raise ValueError(f'{name}: baris {line}, {e}') from e
        if opening is None:
            opening=balance-credit+debit
        if prev is not None and prev+credit-debit!=balance:
            breaks.append(line)
        prev=balance
        desc=r['keterangan']; ref=r['nomor referensi'].strip()
        rec={'BANK_REFERENCE':ref,'BANK_TRANSACTION_DATE':posting,'EFFECTIVE_DATE':effective,
             'BANK_CREDIT':_mua_number(credit),'BANK_DEBIT':_mua_number(debit),'BANK_BALANCE':_mua_number(balance),
             'BANK_DESCRIPTION':desc,'BANK_FILE':name,'BANK_ROW':line,'ACCOUNT_NO':meta['account no']}
        all_rows.append(rec)
        if not re.search(r'FASTPAY',desc,re.I):
            continue
        va=re.search(r'\bVA\s*:\s*(\d+)\b',desc,re.I)
        outlet=re.search(r'\bTOPUP\s+(FA\d+)\b',desc,re.I)
        rec=dict(rec,KODE_VA=va.group(1) if va else '',ID_OUTLET=outlet.group(1).upper() if outlet else '')
        if not ref or not va or not outlet or debit!=0 or credit<=MUAMALAT_FEE or effective>posting:
            review.append(dict(rec,SIDE='BANK',STATUS_MATCH='BANK_FORMAT_OR_DEBIT_REVIEW'))
        else:
            bank.append(dict(rec,EXPECTED_FMSS=_mua_number(credit-MUAMALAT_FEE)))
    outside=[r['BANK_ROW'] for r in all_rows if not period_dates[0]<=r['BANK_TRANSACTION_DATE']<=period_dates[-1]]
    refs=[r['BANK_REFERENCE'] for r in all_rows]
    duplicate_all=len(refs)-len(set(refs))
    integrity={'FILE':name,'ACCOUNT_NO':meta['account no'],'ACCOUNT_NAME':meta.get('account name',''),
        'PERIOD':period,'PERIOD_START':period_dates[0],'PERIOD_END':period_dates[-1],
        'ROWS':len(all_rows),'FASTPAY_ROWS':len(bank)+len(review),'BALANCE_CHECKS':max(0,len(all_rows)-1),
        'BALANCE_BREAKS':len(breaks),'BALANCE_BREAK_ROWS':', '.join(map(str,breaks)),
        'DUPLICATE_REFERENCE_ROWS':duplicate_all,'MISSING_REFERENCE_ROWS':sum(not x for x in refs),
        'OUTSIDE_REPORT_PERIOD':len(outside),'OPENING_BALANCE':_mua_number(opening) if opening is not None else None,
        'CLOSING_BALANCE':_mua_number(prev) if prev is not None else None,
        'INTEGRITY_OK':not (breaks or duplicate_all or outside or any(not x for x in refs)),
        'EFFECTIVE_DATES_ALL':', '.join(sorted({r['EFFECTIVE_DATE'] for r in all_rows})),
        'EFFECTIVE_DATES_FASTPAY':', '.join(sorted({r['EFFECTIVE_DATE'] for r in bank+review}))}
    return bank,review,integrity,all_rows


def _mua_fmss_file(file):
    name=str(getattr(file,'name','FMSS'))
    if name.lower().endswith('.xlsx'):
        # VA is extracted from text description, never from Excel numeric VA cells.
        file.seek(0); df=pd.read_excel(file,dtype=str,keep_default_na=False); file.seek(0)
        rows=[(1,[str(c).strip() for c in df.columns])]+[(i+2,[str(v).strip() for v in r]) for i,r in enumerate(df.itertuples(index=False,name=None))]
    else:
        name,rows=_mua_read_csv(file)
    _,data=_mua_table(rows,_MUA_FMSS_COLS,name)
    out=[]; review=[]; observed=set(); scope=0
    for line,r in data:
        desc=r['keterangan']; status=r['status'].upper()
        if not re.search(r'\bVA\s+MUAMALAT\b',desc,re.I):
            continue
        if status!='SUKSES':
            if status not in ('GAGAL','FAILED','FAIL','CANCELLED','CANCELED'):
                review.append({'SIDE':'FMSS','STATUS_MATCH':'FMSS_STATUS_REVIEW','FMSS_FILE':name,'FMSS_ROW':line,'FMSS_DESCRIPTION':desc,'FMSS_STATUS':status,'ID_DEPOSIT':r['id_deposit']})
            continue
        scope+=1
        rec={'ID_DEPOSIT':r['id_deposit'],'ID_OUTLET':r['id_outlet'].upper(),'FMSS_DESCRIPTION':desc,'FMSS_FILE':name,'FMSS_ROW':line}
        try:
            dt=pd.Timestamp(r['tanggal_transfer'])
            if pd.isna(dt): raise ValueError('tanggal_transfer kosong')
            if dt.tzinfo is not None: dt=dt.tz_convert('Asia/Jakarta').tz_localize(None)
            date=dt.date().isoformat(); observed.add(date)
            va=re.search(r'\bVA\s+MUAMALAT\s*=\s*(\d+)\b',desc,re.I)
            outlet=re.search(r'\breff_number\s*=\s*(FA\d+)\b',desc,re.I)
            tid=re.search(r'\btransaction_id\s*=\s*(\d+)\b',desc,re.I)
            n=_mua_amount(r['nominal'])
            rec.update(FMSS_DATE=date,FMSS_DATETIME=dt,FMSS_NOMINAL=_mua_number(n),EXPECTED_BANK=_mua_number(n+MUAMALAT_FEE),KODE_VA=va.group(1) if va else '',FMSS_TRANSACTION_ID=tid.group(1) if tid else '')
            if not va or not outlet or not rec['ID_DEPOSIT'] or not tid or outlet.group(1).upper()!=rec['ID_OUTLET'] or n<=0:
                raise ValueError('VA/outlet/reference/nominal tidak valid atau konflik')
            out.append(rec)
        except (ValueError,TypeError,InvalidOperation,OverflowError) as e:
            review.append(dict(rec,SIDE='FMSS',STATUS_MATCH='FMSS_FORMAT_REVIEW',REASON=str(e)))
    return out,review,{'FILE':name,'ROWS':len(data),'SUCCESS_MUAMALAT_ROWS':scope,'OBSERVED_DATES':', '.join(sorted(observed))},observed


def _mua_dedupe(records, idfield, fields, filefield, side):
    groups=defaultdict(list)
    for r in records: groups[r[idfield]].append(r)
    valid=[]; review=[]; overlaps=[]
    for ident,group in groups.items():
        sigs={tuple(str(r.get(k,'')) for k in fields) for r in group}
        # Repeated identity in same uploaded filename is suspicious, even if identical.
        if len(sigs)>1 or len({r[filefield] for r in group})!=len(group):
            review.extend(dict(r,SIDE=side,STATUS_MATCH='DUPLICATE_ID_CONFLICT') for r in group)
        else:
            valid.append(group[0]); overlaps.extend(dict(r,SIDE=side,STATUS_MATCH='OVERLAP_DEDUPED') for r in group[1:])
    return valid,review,overlaps


def prepare_muamalat_inputs(bank_files, fmss_files):
    bank=[]; fmss=[]; review=[]; integrity=[]; bank_raw=[]; fmss_meta=[]; observed=set()
    # Identical uploaded bytes are deduplicated before parsing (even different filenames).
    def unique_files(files):
        seen=set()
        for f in files or []:
            f.seek(0); raw=f.read(); f.seek(0)
            digest=hashlib.sha256(raw if isinstance(raw,bytes) else raw.encode()).hexdigest()
            if digest not in seen:
                seen.add(digest); yield f
    for f in unique_files(bank_files):
        b,r,m,a=_mua_bank_file(f); bank.extend(b); review.extend(r); integrity.append(m); bank_raw.extend(a)
    if len({m['ACCOUNT_NO'] for m in integrity})>1:
        raise ValueError('File mutasi berasal dari rekening berbeda; jangan digabung.')
    for f in unique_files(fmss_files):
        a,r,m,d=_mua_fmss_file(f); fmss.extend(a); review.extend(r); fmss_meta.append(m); observed.update(d)
    # Quarantine identity conflicts even when one occurrence is not a valid FASTPAY row.
    raw_refs=defaultdict(list)
    for r in bank_raw:
        if r['BANK_REFERENCE']: raw_refs[r['BANK_REFERENCE']].append(r)
    bad_refs=set()
    for ref,rs in raw_refs.items():
        sigs={tuple(str(r[k]) for k in ('BANK_TRANSACTION_DATE','EFFECTIVE_DATE','BANK_CREDIT','BANK_DEBIT','BANK_BALANCE','BANK_DESCRIPTION','ACCOUNT_NO')) for r in rs}
        if len(sigs)>1 or len({r['BANK_FILE'] for r in rs})!=len(rs): bad_refs.add(ref)
    review.extend(dict(r,SIDE='BANK',STATUS_MATCH='BANK_REFERENCE_CONFLICT') for r in bank if r['BANK_REFERENCE'] in bad_refs)
    bank=[r for r in bank if r['BANK_REFERENCE'] not in bad_refs]
    bad_deposits={str(r.get('ID_DEPOSIT','')) for r in review if r.get('SIDE')=='FMSS' and r.get('ID_DEPOSIT')}
    review.extend(dict(r,SIDE='FMSS',STATUS_MATCH='FMSS_REFERENCE_CONFLICT_WITH_INVALID') for r in fmss if r['ID_DEPOSIT'] in bad_deposits)
    fmss=[r for r in fmss if r['ID_DEPOSIT'] not in bad_deposits]
    bank,r,ob=_mua_dedupe(bank,'BANK_REFERENCE',['KODE_VA','ID_OUTLET','BANK_TRANSACTION_DATE','EFFECTIVE_DATE','BANK_CREDIT','BANK_DEBIT','BANK_BALANCE','BANK_DESCRIPTION','ACCOUNT_NO'],'BANK_FILE','BANK'); review.extend(r)
    fmss,r,of=_mua_dedupe(fmss,'ID_DEPOSIT',['KODE_VA','ID_OUTLET','FMSS_DATE','FMSS_DATETIME','FMSS_NOMINAL','FMSS_TRANSACTION_ID','FMSS_DESCRIPTION'],'FMSS_FILE','FMSS'); review.extend(r)
    # A transaction ID appearing under multiple deposit IDs is not safe to auto-match.
    tids=defaultdict(list)
    for r in fmss: tids[r['FMSS_TRANSACTION_ID']].append(r)
    bad={k for k,v in tids.items() if len(v)>1}
    review.extend(dict(r,SIDE='FMSS',STATUS_MATCH='DUPLICATE_TRANSACTION_ID') for r in fmss if r['FMSS_TRANSACTION_ID'] in bad)
    fmss=[r for r in fmss if r['FMSS_TRANSACTION_ID'] not in bad]
    continuity=[]
    ordered=sorted(integrity,key=lambda m:m['PERIOD_START'])
    for a,b in zip(ordered,ordered[1:]):
        if (datetime.fromisoformat(b['PERIOD_START'])-datetime.fromisoformat(a['PERIOD_END'])).days==1 and a['CLOSING_BALANCE'] is not None and b['OPENING_BALANCE'] is not None:
            ok=Decimal(str(a['CLOSING_BALANCE']))==Decimal(str(b['OPENING_BALANCE']))
            continuity.append({'PREVIOUS_FILE':a['FILE'],'NEXT_FILE':b['FILE'],'PREVIOUS_CLOSING':a['CLOSING_BALANCE'],'NEXT_OPENING':b['OPENING_BALANCE'],'CONTINUITY_OK':ok})
    return {'bank':bank,'fmss':fmss,'review':review,'integrity':integrity,'bank_raw':bank_raw,'fmss_meta':fmss_meta,'observed':observed,'overlap':ob+of,'continuity':continuity}


def reconcile_muamalatva(prepared, target_dates=None, bank_verified=(), fmss_verified=(), today=None):
    today=today or datetime.now(ZoneInfo('Asia/Jakarta')).date().isoformat()
    bank=prepared['bank']; fmss=prepared['fmss']; observed=prepared['observed']
    targets=set(target_dates if target_dates is not None else (observed or {r['EFFECTIVE_DATE'] for r in bank}))
    if not targets: raise ValueError('Pilih tanggal target; tidak ditemukan tanggal efektif/FMSS.')
    if any(_mua_date(d)>today for d in targets): raise ValueError('Tanggal target tidak boleh di masa depan.')
    integrity_ok=bool(prepared['integrity']) and all(m['INTEGRITY_OK'] for m in prepared['integrity']) and all(m['CONTINUITY_OK'] for m in prepared['continuity'])
    clean=not prepared['review']
    bg=defaultdict(list); fg=defaultdict(list)
    for r in bank:
        if r['EFFECTIVE_DATE'] in targets: bg[(r['EFFECTIVE_DATE'],r['KODE_VA'],r['ID_OUTLET'],Decimal(str(r['EXPECTED_FMSS'])))].append(r)
    for r in fmss:
        if r['FMSS_DATE'] in targets: fg[(r['FMSS_DATE'],r['KODE_VA'],r['ID_OUTLET'],Decimal(str(r['FMSS_NOMINAL'])))].append(r)
    matched=[]; groups=[]; group_details=[]; review=list(prepared['review']); unmatched_b=[]; unmatched_f=[]
    for i,key in enumerate(sorted(set(bg)|set(fg)),1):
        bs=bg[key]; fs=fg[key]; gid=f'MUA-{i:05d}'
        if len(bs)==len(fs)==1:
            b,f=bs[0],fs[0]
            matched.append(dict(b,**{k:v for k,v in f.items() if k not in ('KODE_VA','ID_OUTLET')},MATCH_GROUP=gid,MATCH_METHOD='UNIQUE_EXACT',STATUS_MATCH='MATCHED',DATE_RELATION='SAME_DAY' if b['BANK_TRANSACTION_DATE']==f['FMSS_DATE'] else 'CROSS_DAY',RECORDING_DAYS=(datetime.fromisoformat(b['BANK_TRANSACTION_DATE'])-datetime.fromisoformat(f['FMSS_DATE'])).days))
        elif len(bs)>0 and len(bs)==len(fs):
            groups.append({'MATCH_GROUP':gid,'EFFECTIVE_DATE':key[0],'KODE_VA':key[1],'ID_OUTLET':key[2],'COUNT':len(bs),'BANK_TOTAL':_mua_sum(bs,'BANK_CREDIT'),'FMSS_TOTAL':_mua_sum(fs,'FMSS_NOMINAL'),'FEE_TOTAL':len(bs)*2000,'CROSS_DAY_COUNT':sum(r['BANK_TRANSACTION_DATE']!=key[0] for r in bs),'STATUS_MATCH':'MATCHED_GROUP_BALANCED'})
            group_details.extend(dict(r,MATCH_GROUP=gid,SIDE=side,STATUS_MATCH='MATCHED_GROUP_BALANCED') for side,rs in [('BANK',bs),('FMSS',fs)] for r in rs)
        elif bs and fs:
            groups.append({'MATCH_GROUP':gid,'EFFECTIVE_DATE':key[0],'KODE_VA':key[1],'ID_OUTLET':key[2],'COUNT':0,'BANK_COUNT':len(bs),'FMSS_COUNT':len(fs),'COUNT_DIFFERENCE_BANK_MINUS_FMSS':len(bs)-len(fs),'BANK_TOTAL':_mua_sum(bs,'BANK_CREDIT'),'FMSS_TOTAL':_mua_sum(fs,'FMSS_NOMINAL'),'STATUS_MATCH':'GROUP_DISCREPANCY_REVIEW'})
            review.extend(dict(r,MATCH_GROUP=gid,SIDE=side,STATUS_MATCH='GROUP_DISCREPANCY_REVIEW') for side,rs in [('BANK',bs),('FMSS',fs)] for r in rs)
        else:
            unmatched_b.extend(bs); unmatched_f.extend(fs)
    # Same identity/date, different amount: keep both rows visible in critical review, no guessing.
    bidx=defaultdict(list); fidx=defaultdict(list)
    for r in unmatched_b:bidx[(r['EFFECTIVE_DATE'],r['KODE_VA'],r['ID_OUTLET'])].append(r)
    for r in unmatched_f:fidx[(r['FMSS_DATE'],r['KODE_VA'],r['ID_OUTLET'])].append(r)
    conflict=set(bidx)&set(fidx)
    for key in sorted(conflict):
        review.extend(dict(r,SIDE=side,STATUS_MATCH='NOMINAL_MISMATCH_REVIEW') for side,rs in [('BANK',bidx[key]),('FMSS',fidx[key])] for r in rs)
    unmatched_b=[r for k,rs in bidx.items() if k not in conflict for r in rs]
    unmatched_f=[r for k,rs in fidx.items() if k not in conflict for r in rs]
    # Exact VA/amount with a different date or outlet is evidence for review, not an auto-match.
    # This remains limited to remaining in-target records; outside-target rows stay separately auditable.
    residual_b=defaultdict(list); residual_f=defaultdict(list)
    for r in unmatched_b: residual_b[(r['KODE_VA'],Decimal(str(r['EXPECTED_FMSS'])))].append(r)
    for r in unmatched_f: residual_f[(r['KODE_VA'],Decimal(str(r['FMSS_NOMINAL'])))].append(r)
    date_conflicts=set(residual_b)&set(residual_f)
    for key in sorted(date_conflicts):
        review.extend(dict(r,SIDE=side,STATUS_MATCH='DATE_OR_OUTLET_CONFLICT_REVIEW',REASON='VA dan nominal sesuai, tetapi tanggal efektif atau outlet berbeda; jangan auto-match.') for side,rs in [('BANK',residual_b[key]),('FMSS',residual_f[key])] for r in rs)
    unmatched_b=[r for k,rs in residual_b.items() if k not in date_conflicts for r in rs]
    unmatched_f=[r for k,rs in residual_f.items() if k not in date_conflicts for r in rs]
    issue_b=[]; issue_f=[]; pending_b=[]; pending_f=[]; outside_b=[]; outside_f=[]
    for r in unmatched_b:
        d=r['EFFECTIVE_DATE']; confirmed=d<today and d in fmss_verified and bool(prepared['fmss_meta']) and clean and integrity_ok
        rec=dict(r,STATUS_MATCH='BANK_ONLY' if confirmed else 'PENDING_FMSS_COVERAGE',REASON='FMSS coverage diverifikasi PIC' if confirmed else f'Verifikasi FMSS tanggal efektif {d}; H0/coverage belum final')
        (issue_b if confirmed else pending_b).append(rec)
    for r in unmatched_f:
        d=r['FMSS_DATE']; confirmed=d<today and d in bank_verified and clean and integrity_ok and any(m['ROWS']>0 for m in prepared['integrity'])
        rec=dict(r,STATUS_MATCH='FMSS_ONLY' if confirmed else 'PENDING_BANK_COVERAGE',REASON='Bank coverage dan carryover diverifikasi PIC' if confirmed else f'Verifikasi mutasi Bank tanggal {d} dan tanggal pencatatan berikutnya; tidak ada hardcode jumlah hari')
        (issue_f if confirmed else pending_f).append(rec)
    for r in bank:
        d=r['EFFECTIVE_DATE']
        if d in targets: continue
        # Earlier effective dates on the uploaded statement are visible, not counted in target issue.
        if d<max(targets) and d not in observed:
            outside_b.append(dict(r,STATUS_MATCH='OUTSIDE_TARGET_PENDING_CROSS_DAY',REASON=f'Tambahkan FMSS {d} dan pilih tanggal efektif {d} untuk verifikasi.'))
        else: outside_b.append(dict(r,STATUS_MATCH='BANK_OUTSIDE_TARGET',REASON='Tanggal efektif bukan target; tidak dihitung sebagai issue target.'))
    outside_f=[dict(r,STATUS_MATCH='FMSS_OUTSIDE_TARGET') for r in fmss if r['FMSS_DATE'] not in targets]
    balanced=[g for g in groups if g['STATUS_MATCH']=='MATCHED_GROUP_BALANCED']
    mc=len(matched)+sum(g['COUNT'] for g in balanced); cross=sum(r['DATE_RELATION']=='CROSS_DAY' for r in matched)+sum(g['CROSS_DAY_COUNT'] for g in balanced)
    bt=_mua_number(Decimal(str(_mua_sum(matched,'BANK_CREDIT')))+Decimal(str(_mua_sum(balanced,'BANK_TOTAL'))))
    ft=_mua_number(Decimal(str(_mua_sum(matched,'FMSS_NOMINAL')))+Decimal(str(_mua_sum(balanced,'FMSS_TOTAL'))))
    daily=[]
    for d in sorted(targets):
        bcount=sum(len(v) for k,v in bg.items() if k[0]==d); fcount=sum(len(v) for k,v in fg.items() if k[0]==d)
        mcount=sum(r['EFFECTIVE_DATE']==d for r in matched)+sum(g['COUNT'] for g in balanced if g['EFFECTIVE_DATE']==d)
        daily.append({'EFFECTIVE_DATE':d,'MODE':'H0' if d==today else 'HISTORICAL','BANK_VALID':bcount,'FMSS_VALID':fcount,'MATCHED':mcount,'ISSUE_BANK':sum(r['EFFECTIVE_DATE']==d for r in issue_b),'ISSUE_FMSS':sum(r['FMSS_DATE']==d for r in issue_f),'PENDING_BANK_ONLY':sum(r['EFFECTIVE_DATE']==d for r in pending_b),'PENDING_FMSS_ONLY':sum(r['FMSS_DATE']==d for r in pending_f),'REVIEW_BANK_VALID':bcount-mcount-sum(r['EFFECTIVE_DATE']==d for r in issue_b+pending_b),'REVIEW_FMSS_VALID':fcount-mcount-sum(r['FMSS_DATE']==d for r in issue_f+pending_f),'BANK_COVERAGE_VERIFIED':d in bank_verified,'FMSS_COVERAGE_VERIFIED':d in fmss_verified})
    summary={'MATCHED':mc,'UNIQUE_MATCHED':len(matched),'BALANCED_GROUP_MATCHED':mc-len(matched),'SAME_DAY':mc-cross,'CROSS_DAY':cross,'BANK_MATCHED':bt,'FMSS_MATCHED':ft,'FEE_MATCHED':mc*2000,'MATCHED_DIFFERENCE':float(Decimal(str(bt))-Decimal(str(ft))-Decimal(mc*2000)), 'ISSUE_FMSS':len(issue_f),'ISSUE_BANK':len(issue_b),'PENDING_FMSS_ONLY':len(pending_f),'PENDING_BANK_ONLY':len(pending_b),'OUTSIDE_BANK':len(outside_b),'OUTSIDE_FMSS':len(outside_f),'OUTSIDE_CARRYOVER':sum(r['STATUS_MATCH']=='OUTSIDE_TARGET_PENDING_CROSS_DAY' for r in outside_b),'REVIEW_RECORDS':len(review),'BANK_TARGET_VALID':sum(len(v) for v in bg.values()),'FMSS_TARGET_VALID':sum(len(v) for v in fg.values()),'BANK_INTEGRITY_OK':integrity_ok,'MODE':'MIXED' if today in targets and len(targets)>1 else ('H0' if today in targets else 'HISTORICAL'),'TARGET_DATES':', '.join(sorted(targets))}
    summary.update(ISSUE_FMSS_NOMINAL=_mua_sum(issue_f,'FMSS_NOMINAL'),ISSUE_BANK_NOMINAL=_mua_sum(issue_b,'BANK_CREDIT'),PENDING_FMSS_NOMINAL=_mua_sum(pending_f,'FMSS_NOMINAL'),PENDING_BANK_NOMINAL=_mua_sum(pending_b,'BANK_CREDIT'),OUTSIDE_CARRYOVER_NOMINAL=_mua_sum([r for r in outside_b if r['STATUS_MATCH']=='OUTSIDE_TARGET_PENDING_CROSS_DAY'],'BANK_CREDIT'))
    return {'summary':summary,'matched':matched,'groups':groups,'group_details':group_details,'issue_fmss':issue_f,'issue_bank':issue_b,'pending_fmss':pending_f,'pending_bank':pending_b,'outside_bank':outside_b,'outside_fmss':outside_f,'review':review,'daily':daily,'integrity':prepared['integrity'],'continuity':prepared['continuity'],'fmss_files':prepared['fmss_meta'],'overlap':prepared['overlap']}


def _mua_export(result):
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine='openpyxl') as writer:
        for key,value in result.items():
            df=pd.DataFrame([value] if key=='summary' else value)
            df.to_excel(writer,sheet_name=key.upper()[:31],index=False)
            ws=writer.sheets[key.upper()[:31]]; ws.freeze_panes='A2'
            if len(df.columns): ws.auto_filter.ref=ws.dimensions
            for row in ws.iter_rows():
                for cell in row:
                    # Prevent interpreting descriptions/identifiers as spreadsheet formulas.
                    if cell.data_type=='f': cell.data_type='s'
                    if isinstance(cell.value,str) and cell.value.startswith(('=','+','-','@')): cell.data_type='s'
    return output.getvalue()


def render_muamalatva_dashboard(result):
    """MUAMALATVA V1.1: presentation only; reconciliation and audit data unchanged."""
    s = result['summary']
    pending = s['PENDING_FMSS_ONLY'] + s['PENDING_BANK_ONLY']
    issues = s['ISSUE_FMSS'] + s['ISSUE_BANK']
    review = s['REVIEW_RECORDS']
    outside_bank, outside_fmss = result['outside_bank'], result['outside_fmss']
    carryover = [r for r in outside_bank if r['STATUS_MATCH'] == 'OUTSIDE_TARGET_PENDING_CROSS_DAY']
    other_bank = [r for r in outside_bank if r['STATUS_MATCH'] != 'OUTSIDE_TARGET_PENDING_CROSS_DAY']
    provisional = s['MODE'] in ('H0', 'MIXED')
    historical = [r for r in result['daily'] if r['MODE'] == 'HISTORICAL']
    coverage_unverified = any(not r['BANK_COVERAGE_VERIFIED'] or not r['FMSS_COVERAGE_VERIFIED'] for r in historical)

    st.divider()
    st.subheader('🎯 Rekonsiliasi MUAMALATVA')
    st.caption(f"Periode efektif: {s['TARGET_DATES']} · {s['MODE']} · V1.1 (UI)")
    a, b, c, d = st.columns(4)
    a.metric('✅ Matched', f"{s['MATCHED']:,} Trx")
    b.metric('Issue FMSS', f"{s['ISSUE_FMSS']:,} Trx")
    c.metric('Issue Bank', f"{s['ISSUE_BANK']:,} Trx")
    d.metric('Pending', f'{pending:,} Trx')

    # One primary status; keep critical findings visible even when the four KPIs are zero.
    if issues or pending or review or not s['BANK_INTEGRITY_OK']:
        reasons = []
        if issues: reasons.append(f'{issues:,} issue terkonfirmasi')
        if pending: reasons.append(f'{pending:,} transaksi pending')
        if review: reasons.append(f'{review:,} record Critical Review')
        if not s['BANK_INTEGRITY_OK']: reasons.append('integritas/coverage Bank belum dapat dipastikan')
        message = 'Perlu tindak lanjut: ' + '; '.join(reasons) + '. Tindak lanjuti sesuai SLA Ops.'
        if review or issues: st.error(message)
        else: st.warning(message)
    elif s['MATCHED'] and s['MATCHED'] == s['BANK_TARGET_VALID'] == s['FMSS_TARGET_VALID']:
        st.success('Seluruh transaksi valid yang tersedia dalam target berhasil matched.')
    else:
        st.info('Tidak ada transaksi valid dalam target; hasil ini bukan bukti bahwa kedua sumber lengkap.')
    notes = []
    if provisional: notes.append('H0 masih provisional')
    if coverage_unverified: notes.append('coverage historical belum dikonfirmasi')
    if notes: st.caption(' · '.join(notes) + '. Match rate bukan bukti kelengkapan data.')

    st.markdown('**💰 Ringkasan Nominal Matched**')
    a, b, c, d = st.columns(4)
    a.metric('FMSS', format_rupiah(s['FMSS_MATCHED']))
    b.metric('Bank', format_rupiah(s['BANK_MATCHED']))
    c.metric('Admin', format_rupiah(s['FEE_MATCHED']))
    d.metric('Selisih', format_rupiah(s['MATCHED_DIFFERENCE']))
    st.markdown(f"**📅 Date Alignment:** Same-day **{s['SAME_DAY']:,} Trx** · Cross-day **{s['CROSS_DAY']:,} Trx**")
    st.caption('Tanggal pencatatan Bank, bukan kecepatan posting.')

    def show_rows(title, rows, amount_field=None, expanded=True):
        if not rows: return
        with st.expander(f'{title} ({len(rows):,})', expanded=expanded):
            if amount_field: st.caption(format_rupiah(_mua_sum(rows, amount_field)))
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    if issues or pending:
        st.divider()
        a, b = st.columns(2)
        with a:
            st.markdown('**🚨 Issue FMSS (FMSS Only)**')
            show_rows('Confirmed Issue FMSS', result['issue_fmss'], 'FMSS_NOMINAL')
            show_rows('Pending FMSS Only — verifikasi Bank', result['pending_fmss'], 'FMSS_NOMINAL')
            if not (result['issue_fmss'] or result['pending_fmss']): st.caption('Tidak ada issue atau pending.')
        with b:
            st.markdown('**🚨 Issue Bank (Bank Only)**')
            show_rows('Confirmed Issue Bank', result['issue_bank'], 'BANK_CREDIT')
            show_rows('Pending Bank Only — verifikasi FMSS', result['pending_bank'], 'BANK_CREDIT')
            if not (result['issue_bank'] or result['pending_bank']): st.caption('Tidak ada issue atau pending.')
    show_rows('Critical Review', result['review'])

    if s['MATCHED']:
        with st.expander(f"Lihat Matched Detail ({s['MATCHED']:,} Trx)", expanded=False):
            st.caption(f"{s['UNIQUE_MATCHED']:,} unique · {s['BALANCED_GROUP_MATCHED']:,} group balanced")
            if result['matched']:
                st.dataframe(pd.DataFrame(result['matched']), use_container_width=True, hide_index=True)
            balanced = [g for g in result['groups'] if g['STATUS_MATCH'] == 'MATCHED_GROUP_BALANCED']
            if balanced:
                st.markdown('**Balanced Group Match**')
                st.caption('Jumlah dan nominal kelompok cocok; pasangan individual tidak ditetapkan.')
                st.dataframe(pd.DataFrame(balanced), use_container_width=True, hide_index=True)
                st.dataframe(pd.DataFrame(result['group_details']), use_container_width=True, hide_index=True)

    # Prior-date candidates still require action, even though outside the target KPI.
    if carryover:
        dates = ', '.join(sorted({r['EFFECTIVE_DATE'] for r in carryover}))
        st.warning(f"Di luar target: {len(carryover):,} kandidat carryover Bank ({format_rupiah(_mua_sum(carryover, 'BANK_CREDIT'))}). Tambahkan FMSS tanggal {dates} dan pilih tanggal efektif tersebut untuk verifikasi sesuai SLA Ops.")
    if outside_bank or outside_fmss:
        outside_labels = []
        if outside_bank: outside_labels.append(f"Bank {len(outside_bank):,} Trx - {format_rupiah(_mua_sum(outside_bank, 'BANK_CREDIT'))}")
        if outside_fmss: outside_labels.append(f"FMSS {len(outside_fmss):,} Trx - {format_rupiah(_mua_sum(outside_fmss, 'FMSS_NOMINAL'))}")
        with st.expander('Di luar periode target: ' + ' | '.join(outside_labels), expanded=False):
            st.caption('Tidak dihitung sebagai issue atau pending dalam target. Kandidat carryover tetap perlu diverifikasi.')
            for label, rows, field, date_field in [
                ('Bank — di luar target', other_bank, 'BANK_CREDIT', 'EFFECTIVE_DATE'),
                ('Bank — kandidat carryover belum terverifikasi', carryover, 'BANK_CREDIT', 'EFFECTIVE_DATE'),
                ('FMSS — di luar target', outside_fmss, 'FMSS_NOMINAL', 'FMSS_DATE'),
            ]:
                if not rows: continue
                st.markdown(f'**{label}: {len(rows):,} Trx · {format_rupiah(_mua_sum(rows, field))}**')
                by_date = defaultdict(list)
                for r in rows: by_date[r[date_field]].append(r)
                st.dataframe(pd.DataFrame([{'Tanggal efektif / FMSS': date, 'Jumlah': len(rs), 'Nominal': _mua_sum(rs, field)} for date, rs in sorted(by_date.items())]), use_container_width=True, hide_index=True)
                st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    with st.expander('Informasi Teknis & File Integrity', expanded=False):
        a, b = st.columns(2)
        for col, label, denom in [(a, 'Match Rate FMSS (valid dalam target)', s['FMSS_TARGET_VALID']), (b, 'Match Rate Bank (valid dalam target)', s['BANK_TARGET_VALID'])]:
            col.metric(label, f"{s['MATCHED']/denom*100:.2f}%" if denom else 'N/A')
        st.caption(f"Critical Review: {review:,} record · Unique: {s['UNIQUE_MATCHED']:,} · Balanced group: {s['BALANCED_GROUP_MATCHED']:,}")
        st.caption('Jam mutasi Bank tidak tersedia; Posting Performance tidak dihitung.')
        st.markdown('**Coverage per tanggal efektif**')
        st.dataframe(pd.DataFrame(result['daily']), use_container_width=True, hide_index=True)
        st.markdown('**Bank File Integrity**')
        if result['integrity']:
            st.dataframe(pd.DataFrame(result['integrity']), use_container_width=True, hide_index=True)
        else: st.caption('File Bank belum tersedia.')
        if result['continuity']:
            st.dataframe(pd.DataFrame(result['continuity']), use_container_width=True, hide_index=True)
        st.caption('Saldo internal konsisten tidak membuktikan seluruh periode tersedia.')
        if result['fmss_files']:
            st.markdown('**Metadata file FMSS**')
            st.dataframe(pd.DataFrame(result['fmss_files']), use_container_width=True, hide_index=True)
        if result['overlap']:
            st.markdown('**Overlap yang telah dideduplikasi**')
            st.dataframe(pd.DataFrame(result['overlap']), use_container_width=True, hide_index=True)
        discrepancies = [g for g in result['groups'] if g['STATUS_MATCH'] != 'MATCHED_GROUP_BALANCED']
        if discrepancies:
            st.markdown('**Group Discrepancy**')
            st.dataframe(pd.DataFrame(discrepancies), use_container_width=True, hide_index=True)

    st.download_button('📥 Download Audit MUAMALATVA (.xlsx)', data=_mua_export(result), file_name=f"Audit_MUAMALATVA_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx", mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True)


def run_muamalatva_ui():
    st.subheader('2. Unggah File')
    def reset():
        st.session_state.pop('muamalat_result',None)
        for k in ('mua_targets','mua_bank_verified','mua_fmss_verified'): st.session_state.pop(k,None)
    a,b=st.columns(2)
    with a:
        st.markdown('### 📄 FMSS'); fmss=st.file_uploader('Upload FMSS (satu file gabungan atau beberapa file)',type=['csv','xlsx'],accept_multiple_files=True,key='mua_fmss_v1',on_change=reset)
    with b:
        st.markdown('### 🏦 Mutasi Muamalat'); bank=st.file_uploader('Upload ACCOUNT STATEMENT Muamalat',type=['csv'],accept_multiple_files=True,key='mua_bank_v1',on_change=reset)
        st.caption('Jika mutasi belum tersedia, boleh kosong; FMSS tetap ditampilkan sebagai pending coverage.')
    if not fmss and not bank:
        st.info('Upload minimal satu sumber untuk memeriksa coverage.'); return
    try:
        prepared=prepare_muamalat_inputs(bank,fmss)
    except Exception as e:
        st.session_state.pop('muamalat_result',None); st.error(f'File tidak dapat diproses: {e}'); return
    today=datetime.now(ZoneInfo('Asia/Jakarta')).date().isoformat()
    observed=prepared['observed']; effective={r['EFFECTIVE_DATE'] for r in prepared['bank']}
    periods={m['PERIOD_START'] for m in prepared['integrity']}|{m['PERIOD_END'] for m in prepared['integrity']}
    options=sorted(d for d in observed|effective|periods if d<=today)
    default=sorted(d for d in (observed or effective or periods) if d<=today)
    if not options:
        st.warning('Tanggal target tidak dapat disimpulkan dari file. Pilih tanggal manual.')
        targets=[st.date_input('Tanggal target',value=datetime.fromisoformat(today).date(),max_value=datetime.fromisoformat(today).date(),key='mua_manual_date').isoformat()]
    else:
        targets=st.multiselect('Tanggal target rekonsiliasi (efektif)',options,default=default,key='mua_targets')
    st.caption('Default mengikuti tanggal FMSS yang ditemukan. Tambahkan tanggal efektif yang ingin direkonsiliasi. Data di luar target tetap dapat dilihat di audit, tidak dihitung sebagai issue target.')
    hist=[d for d in targets if d<today]
    for key in ('mua_bank_verified','mua_fmss_verified'):
        if key in st.session_state:
            kept=[d for d in st.session_state[key] if d in hist]
            if kept!=st.session_state[key]: st.session_state[key]=kept
    with st.expander('Konfirmasi coverage historical (opsional; hanya setelah verifikasi aktual)'):
        st.caption('Jangan centang berdasarkan nama file, saldo konsisten, atau hari kerja saja. Verifikasi juga pencatatan lintas hari, termasuk periode tambahan apabila dibutuhkan.')
        bank_verified=st.multiselect('Tanggal efektif dengan coverage Bank lengkap, termasuk carryover yang telah diperiksa',hist,key='mua_bank_verified',disabled=not bool(bank))
        fmss_verified=st.multiselect('Tanggal efektif dengan coverage FMSS lengkap dan late posting telah diperiksa',hist,key='mua_fmss_verified',disabled=not bool(fmss))
    if not bank: bank_verified=[]
    if not fmss: fmss_verified=[]
    # Result fingerprint includes current inputs and choices; stale results never displayed.
    sig=(MUAMALAT_ENGINE_VERSION,today,tuple(sorted(targets)),tuple(sorted(bank_verified)),tuple(sorted(fmss_verified)),tuple(hashlib.sha256(f.getvalue()).hexdigest() for f in list(bank)+list(fmss)))
    if st.button('🚀 Mulai Croscek Data MUAMALATVA',type='primary',use_container_width=True,disabled=not targets):
        try:
            st.session_state['muamalat_result']=(sig,reconcile_muamalatva(prepared,targets,bank_verified,fmss_verified,today))
        except Exception as e:
            st.session_state.pop('muamalat_result',None); st.error(f'Rekonsiliasi gagal: {e}')
    saved=st.session_state.get('muamalat_result')
    if saved and saved[0]==sig: render_muamalatva_dashboard(saved[1])


# ============================================================
# UI - PILIH BANK
# ============================================================

st.subheader("1. Pengaturan Data")

opsi_bank = [
    "",
    "BRIVA",
    "BNIVA",
    "BCAVA",
    "MANDIRIVA",
    "PERMATAVA",
    "INDOMARET",
    "BRI TIKET",
    "BSIVA",
    "MUAMALATVA"
]

pilihan_bank = st.selectbox(
    "Pilih Sumber Rekonsiliasi:",
    opsi_bank
)


# ============================================================
# RESET RESULT JIKA BANK BERUBAH
# ============================================================

if (
    pilihan_bank
    != st.session_state.pilihan_bank_terakhir
):

    st.session_state.sudah_diproses = False

    st.session_state.df_matched = (
        pd.DataFrame()
    )

    st.session_state.df_selisih_int = (
        pd.DataFrame()
    )

    st.session_state.df_selisih_bnk = (
        pd.DataFrame()
    )

    st.session_state.df_invalid_int = (
        pd.DataFrame()
    )

    st.session_state.df_invalid_bnk = (
        pd.DataFrame()
    )

    st.session_state.recon_dates = []

    st.session_state.summary = {}

    st.session_state.recon_mode = ""
    st.session_state.recon_now_label = ""
    st.session_state.df_bniva_h1_cutoff = pd.DataFrame()
    st.session_state.df_bniva_h1_retry = pd.DataFrame()
    st.session_state.df_bniva_time_anomaly = pd.DataFrame()
    st.session_state.df_bniva_fmss_delay = pd.DataFrame()
    st.session_state.df_bniva_delay_time_anomaly = pd.DataFrame()
    st.session_state.df_bniva_coverage_gap = pd.DataFrame()
    st.session_state.df_bniva_pending_fmss = pd.DataFrame()
    st.session_state.bniva_delay_meta = {}
    st.session_state.bniva_coverage_meta = {}
    st.session_state.df_mandiriva_pending_bank_update = pd.DataFrame()
    st.session_state.df_mandiriva_bank_unverified = pd.DataFrame()
    st.session_state.df_mandiriva_false_prefix = pd.DataFrame()
    st.session_state.mandiriva_freshness_meta = {}
    st.session_state.df_permata_pending_fmss = pd.DataFrame()
    st.session_state.df_permata_pending_bank = pd.DataFrame()
    st.session_state.df_permata_non_faspay = pd.DataFrame()
    st.session_state.permata_coverage_meta = {}
    st.session_state.df_britiket_results = pd.DataFrame()
    st.session_state.df_britiket_bank_review = pd.DataFrame()
    st.session_state.df_britiket_ambiguous = pd.DataFrame()
    st.session_state.britiket_meta = {}
    st.session_state.indomaret_result = {}

    st.session_state.pilihan_bank_terakhir = (
        pilihan_bank
    )


# ============================================================
# BRI TIKET - SESSION VERSION GUARD
# ============================================================
# Streamlit dapat mempertahankan st.session_state ketika source code di-deploy
# ulang. Tanpa guard ini, hasil engine versi lama dapat tetap tampil dengan UI
# versi baru. Untuk rekonsiliasi finansial hal tersebut tidak boleh terjadi.
#
# Guard hanya menyentuh state BRI TIKET. State / engine VA lain tidak diubah.

if pilihan_bank == "BRI TIKET":

    stored_britiket_meta = st.session_state.get(
        "britiket_meta",
        {}
    )

    if not isinstance(stored_britiket_meta, dict):
        stored_britiket_meta = {}

    stored_engine_version = stored_britiket_meta.get(
        "engine_version"
    )

    has_britiket_result_state = (
        bool(stored_britiket_meta)
        or not st.session_state.get(
            "df_britiket_results",
            pd.DataFrame()
        ).empty
        or not st.session_state.get(
            "df_britiket_bank_review",
            pd.DataFrame()
        ).empty
        or not st.session_state.get(
            "df_britiket_ambiguous",
            pd.DataFrame()
        ).empty
    )

    if (
        has_britiket_result_state
        and stored_engine_version != BRITIKET_ENGINE_VERSION
    ):
        st.session_state.sudah_diproses = False
        st.session_state.df_britiket_results = pd.DataFrame()
        st.session_state.df_britiket_bank_review = pd.DataFrame()
        st.session_state.df_britiket_ambiguous = pd.DataFrame()
        st.session_state.britiket_meta = {}

        st.warning(
            "♻️ **Hasil BRI Tiket sebelumnya sudah di-reset otomatis setelah pembaruan sistem.** "
            "File upload boleh tetap digunakan; klik **Proses Rekonsiliasi** kembali "
            "agar seluruh angka dihitung ulang."
        )


# ============================================================
# GUARD - ENGINE BANK BELUM TERSEDIA
# ============================================================
# BSIVA sengaja tetap ditampilkan pada selector
# agar PIC mengetahui bank tersebut termasuk scope pengembangan.
# Namun rekonsiliasi DILARANG berjalan sampai engine khususnya
# sudah dibuat dan divalidasi. Ini mencegah kedua bank tersebut
# jatuh ke generic fallback dan menghasilkan hasil rekonsiliasi
# yang terlihat valid padahal rule bank-nya belum tersedia.

if pilihan_bank == "MUAMALATVA":
    run_muamalatva_ui()
    st.stop()

BANK_ENGINE_BELUM_TERSEDIA = {
    "BSIVA"
}

if pilihan_bank in BANK_ENGINE_BELUM_TERSEDIA:

    st.warning(
        f"⚠️ Engine rekonsiliasi {pilihan_bank} belum tersedia. "
        "Proses croscek dinonaktifkan sementara agar tidak "
        "menghasilkan hasil rekonsiliasi yang keliru."
    )

    st.info(
        "Silakan gunakan bank yang engine-nya sudah aktif: "
        "BRIVA, BNIVA, BCAVA, MANDIRIVA, PERMATAVA, INDOMARET, atau BRI TIKET."
    )

    st.stop()


# ============================================================
# UI - UPLOAD
# ============================================================

st.subheader("2. Unggah File")

if pilihan_bank == "BRIVA":

    col1, col2, col3 = st.columns(3)

    with col1:

        st.markdown("### 📄 FMSS")

        file_int = st.file_uploader(
            "Upload data FMSS",
            type=["csv", "xlsx"],
            key="fmss_briva"
        )

    with col2:

        st.markdown(
            "### 🏦 BRIVA Fastpay — 57888"
        )

        file_bnk_57888 = st.file_uploader(
            "Upload mutasi BRIVA 57888",
            type=["csv", "xlsx"],
            key="briva_57888"
        )

    with col3:

        st.markdown(
            "### 🏦 BRIVA Rajabiller — 57708"
        )

        file_bnk_57708 = st.file_uploader(
            "Upload mutasi BRIVA 57708",
            type=["csv", "xlsx"],
            key="briva_57708"
        )

elif pilihan_bank == "INDOMARET":

    def _reset_indomaret_v2_result():
        st.session_state.sudah_diproses = False
        st.session_state.indomaret_result = {}

    def _reset_indomaret_v2_upload():
        _reset_indomaret_v2_result()
        st.session_state["indo_v2_fmss_verified"] = False
        st.session_state["indo_v2_source_verified"] = False

    if st.session_state.get("indomaret_result") and st.session_state.indomaret_result.get("engine_version") != INDOMARET_ENGINE_VERSION:
        _reset_indomaret_v2_upload()
        st.info("Engine INDOMARET V2 diperbarui. Jalankan croscek ulang.")

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("### 📄 FMSS")
        file_int = st.file_uploader(
            "Upload data deposit FMSS (D; tambahkan D+1 bila diperlukan)",
            type=["csv", "xlsx"], accept_multiple_files=True,
            key="fmss_indomaret_v2", on_change=_reset_indomaret_v2_upload
        )
        st.caption("Satu file gabungan atau beberapa file. D+1 hanya search pool kecuali tanggal tersebut ada di source target.")
    with col2:
        st.markdown("### 🏪 INDOMARET")
        file_bnk_general = st.file_uploader(
            "Upload file transaksi INDOMARET (tanggal target)",
            type=["csv", "xlsx"], key="source_indomaret_v2", on_change=_reset_indomaret_v2_upload
        )
        st.caption("Tanggal transaksi sukses source menentukan periode rekonsiliasi, bukan tanggal export.")
    with st.expander("Konfirmasi coverage (opsional, hanya bila sudah diverifikasi)"):
        indomaret_fmss_verified = st.checkbox("PIC telah memastikan FMSS mencakup seluruh tanggal target historical DAN D+1 (hari penuh, termasuk hari tanpa transaksi).",key="indo_v2_fmss_verified",on_change=_reset_indomaret_v2_result)
        indomaret_source_verified = st.checkbox("PIC telah memastikan source mencakup tanggal target historical DAN D-1 (termasuk verifikasi carryover).",key="indo_v2_source_verified",on_change=_reset_indomaret_v2_result)
        st.caption("Jangan centang berdasarkan tanggal export saja. H0 tetap provisional. Tanpa verifikasi, unmatched tetap muncul sebagai pending/review.")
    file_bnk_57888 = None
    file_bnk_57708 = None

elif pilihan_bank == "BRI TIKET":

    col1, col2 = st.columns(2)

    with col1:
        st.markdown("### 📄 FMSS")
        file_int = st.file_uploader(
            "Upload data FMSS BRI Tiket",
            type=["csv", "xlsx"],
            key="fmss_britiket"
        )

    with col2:
        st.markdown("### 🏦 Mutasi BRI Tiket")
        file_bnk_general = st.file_uploader(
            "Upload mutasi BRI Tiket (boleh 1 file rentang D s.d. D+1, atau beberapa file)",
            type=["csv", "xlsx"],
            accept_multiple_files=True,
            key="bank_britiket"
        )
        st.caption(
            "Satu file boleh berisi rentang beberapa tanggal, misalnya 5–6 Oktober. "
            "Alternatifnya, beberapa file juga boleh di-upload sekaligus. Engine membaca "
            "tanggal per transaksi; file/row overlap otomatis di-dedupe."
        )

    file_bnk_57888 = None
    file_bnk_57708 = None

else:

    col1, col2 = st.columns(2)

    with col1:

        st.markdown("### 📄 FMSS")

        file_int = st.file_uploader(
            "Upload data FMSS",
            type=["csv", "xlsx"],
            key="fmss_general"
        )

    with col2:

        st.markdown(
            f"### 🏦 Mutasi {pilihan_bank}"
        )

        if pilihan_bank == "BCAVA":

            file_bnk_general = st.file_uploader(
                f"Upload mutasi {pilihan_bank}",
                type=["txt", "csv", "xlsx"],
                accept_multiple_files=True,
                key="bank_general"
            )

        else:

            file_bnk_general = st.file_uploader(
                f"Upload mutasi {pilihan_bank}",
                type=["csv", "xlsx"],
                key="bank_general"
            )

    file_bnk_57888 = None
    file_bnk_57708 = None


# ============================================================
# KONFIGURASI FEE BRIVA
# ============================================================

if pilihan_bank == "BRIVA":

    st.subheader("3. Konfigurasi Fee")

    col_fee1, col_fee2 = st.columns(2)

    with col_fee1:

        fee_57888 = st.number_input(
            "Fee Fastpay (57888)",
            min_value=0,
            value=1000,
            step=100,
            format="%d"
        )

    with col_fee2:

        fee_57708 = st.number_input(
            "Fee Rajabiller (57708)",
            min_value=0,
            value=1000,
            step=100,
            format="%d"
        )

    st.caption(
        "Rumus pencocokan: Nominal FMSS + Fee = Nominal mutasi bank."
    )

else:

    fee_57888 = 1000
    fee_57708 = 1000


# ============================================================
# BUTTON PROCESS
# ============================================================

can_process = False

if pilihan_bank == "BRIVA":

    if (
        file_int
        and file_bnk_57888
        and file_bnk_57708
    ):
        can_process = True

else:

    if (
        file_int
        and file_bnk_general
    ):
        can_process = True


if can_process:

    st.divider()

    if st.button(
        f"🚀 Mulai Croscek Data {pilihan_bank}",
        type="primary",
        use_container_width=True
    ):

        st.session_state.sudah_diproses = False

        # =====================================================
        # INDOMARET — DEDICATED NON-VA PIPELINE
        # =====================================================
        if pilihan_bank == "INDOMARET":
            try:
                with st.spinner("Sedang memproses rekonsiliasi INDOMARET..."):
                    result = reconcile_indomaret(
                        source_file=file_bnk_general,
                        fmss_file=file_int,
                        fmss_coverage_verified=indomaret_fmss_verified,
                        source_coverage_verified=indomaret_source_verified
                    )
                    st.session_state.indomaret_result = result
                    st.session_state.recon_dates = result.get("recon_dates", [])
                    st.session_state.recon_mode = result.get("recon_mode", "")
                    st.session_state.recon_now_label = result.get("recon_now_label", "")
                    st.session_state.df_matched = pd.DataFrame()
                    st.session_state.df_selisih_int = pd.DataFrame()
                    st.session_state.df_selisih_bnk = pd.DataFrame()
                    st.session_state.df_invalid_int = pd.DataFrame()
                    st.session_state.df_invalid_bnk = pd.DataFrame()
                    st.session_state.summary = {}
                    st.session_state.sudah_diproses = True
                st.rerun()
            except Exception as e:
                st.session_state.sudah_diproses = False
                st.error("❌ Terjadi kesalahan saat memproses INDOMARET.")
                st.exception(e)
                st.stop()

        # =====================================================
        # BRI TIKET — DEDICATED PIPELINE
        # =====================================================
        # Bypass pipeline VA existing agar status Pending/Gagal tetap terbaca.
        # Setelah selesai, rerun dan dedicated renderer akan mengambil alih.
        if pilihan_bank == "BRI TIKET":
            try:
                with st.spinner("Sedang memproses rekonsiliasi BRI Tiket..."):
                    (
                        df_britiket_results,
                        df_britiket_bank_review,
                        df_britiket_ambiguous,
                        britiket_meta
                    ) = reconcile_britiket(
                        file_int,
                        file_bnk_general
                    )

                    st.session_state.df_britiket_results = (
                        df_britiket_results
                    )
                    st.session_state.df_britiket_bank_review = (
                        df_britiket_bank_review
                    )
                    st.session_state.df_britiket_ambiguous = (
                        df_britiket_ambiguous
                    )
                    st.session_state.britiket_meta = britiket_meta
                    st.session_state.recon_dates = britiket_meta.get(
                        "recon_dates",
                        []
                    )
                    st.session_state.recon_mode = britiket_meta.get(
                        "recon_mode",
                        ""
                    )
                    st.session_state.recon_now_label = (
                        format_recon_now_label(get_jakarta_now())
                    )

                    # Generic state sengaja dikosongkan agar tidak membawa
                    # hasil bank sebelumnya bila user berganti engine.
                    st.session_state.df_matched = pd.DataFrame()
                    st.session_state.df_selisih_int = pd.DataFrame()
                    st.session_state.df_selisih_bnk = pd.DataFrame()
                    st.session_state.df_invalid_int = pd.DataFrame()
                    st.session_state.df_invalid_bnk = pd.DataFrame()
                    st.session_state.summary = {}
                    st.session_state.sudah_diproses = True

                st.rerun()

            except Exception as e:
                st.session_state.sudah_diproses = False
                st.error("❌ Terjadi kesalahan saat memproses BRI Tiket.")
                st.exception(e)
                st.stop()

        try:

            with st.spinner(
                "Sedang memproses rekonsiliasi..."
            ):

                # =================================================
                # H0 / CROSS-DAY WORKING DATA
                # =================================================

                df_bniva_h1_cutoff = pd.DataFrame()
                df_bniva_h1_retry = pd.DataFrame()
                df_bniva_time_anomaly = pd.DataFrame()
                df_bniva_fmss_delay = pd.DataFrame()
                df_bniva_delay_time_anomaly = pd.DataFrame()
                df_bniva_coverage_gap = pd.DataFrame()
                df_bniva_pending_fmss = pd.DataFrame()
                bniva_delay_meta = {}
                bniva_coverage_meta = {}
                df_mandiriva_pending_bank_update = pd.DataFrame()
                df_mandiriva_bank_unverified = pd.DataFrame()
                df_mandiriva_false_prefix = pd.DataFrame()
                mandiriva_freshness_meta = {}
                df_permata_pending_fmss = pd.DataFrame()
                df_permata_pending_bank = pd.DataFrame()
                df_permata_non_faspay = pd.DataFrame()
                permata_coverage_meta = {}

                # =================================================
                # LOAD FMSS
                # =================================================

                df_int = read_uploaded_file(
                    file_int
                )

                col_status = find_column(
                    df_int,
                    ["status", "STATUS"]
                )

                col_keterangan_int = find_column(
                    df_int,
                    [
                        "keterangan",
                        "KETERANGAN",
                        "description",
                        "DESKRIPSI"
                    ]
                )

                col_nominal_int = find_column(
                    df_int,
                    [
                        "nominal",
                        "NOMINAL",
                        "amount",
                        "AMOUNT"
                    ]
                )

                col_tanggal_int = find_column(
                    df_int,
                    [
                        "tanggal_transfer",
                        "TANGGAL_TRANSFER",
                        "tanggal",
                        "TANGGAL",
                        "tgl_transfer",
                        "TGL_TRANSFER"
                    ]
                )

                # =================================================
                # FILTER FMSS SUKSES
                # =================================================
                # Compatibility layer:
                # - export FMSS langsung  : status = "Sukses"
                # - export hasil query    : status = 1 / TRUE / SUCCESS
                # Urutan kolom tidak berpengaruh karena kolom dicari by name.

                df_int = df_int.copy()

                df_int["_STATUS_CLEAN"] = (
                    normalize_fmss_status_series(
                        df_int[col_status]
                    )
                )

                df_int_sukses = df_int[
                    df_int["_STATUS_CLEAN"]
                    == "SUKSES"
                ].copy()

                # =================================================
                # TANGGAL REKONSILIASI
                # =================================================
                # Query Excel kadang menghasilkan Excel serial number.
                # Normalisasi dilakukan sebelum masuk parser khusus bank.

                fmss_datetime_source = (
                    normalize_fmss_datetime_source(
                        df_int_sukses[
                            col_tanggal_int
                        ]
                    )
                )

                if pilihan_bank == "BRIVA":

                    df_int_sukses["_TANGGAL_DT"] = (
                        parse_briva_datetime(
                            fmss_datetime_source
                        )
                    )

                elif pilihan_bank == "BNIVA":

                    df_int_sukses["_TANGGAL_DT"] = (
                        parse_bniva_fmss_datetime(
                            fmss_datetime_source
                        )
                    )

                elif pilihan_bank == "BCAVA":

                    df_int_sukses["_TANGGAL_DT"] = (
                        parse_bcava_fmss_datetime(
                            fmss_datetime_source
                        )
                    )

                elif pilihan_bank == "PERMATAVA":

                    # PERMATAVA juga dapat menerima timestamp FMSS campuran
                    # dengan microsecond / millisecond / tanpa fractional second.
                    # Hanya parsing waktu FMSS yang diperluas; rule engine
                    # PERMATAVA lainnya tetap identik.
                    df_int_sukses["_TANGGAL_DT"] = (
                        parse_permatava_fmss_datetime(
                            fmss_datetime_source
                        )
                    )

                elif pilihan_bank == "MANDIRIVA":

                    # MANDIRIVA dapat memiliki timestamp FMSS campuran dalam
                    # satu file, khususnya saat PIC melakukan proses sukses
                    # manual. Contoh yang sama-sama valid:
                    #   2026-10-20 23:59:24.035778
                    #   2026-10-20 20:05:04
                    # Parser robust yang sudah tervalidasi pada BRIVA dipakai
                    # hanya untuk parsing timestamp FMSS MANDIRIVA; rule VA,
                    # fee, matching, duplicate resolver, dan classifier bank
                    # MANDIRIVA tidak diubah.
                    df_int_sukses["_TANGGAL_DT"] = (
                        parse_briva_datetime(
                            fmss_datetime_source
                        )
                    )

                else:

                    df_int_sukses["_TANGGAL_DT"] = (
                        parse_datetime(
                            fmss_datetime_source
                        )
                    )

                df_int_sukses = (
                    df_int_sukses[
                        df_int_sukses[
                            "_TANGGAL_DT"
                        ].notna()
                    ].copy()
                )

                if df_int_sukses.empty:

                    raise ValueError(
                        "Tidak ada transaksi FMSS SUKSES "
                        "dengan tanggal yang valid."
                    )

                recon_dates = sorted(
                    df_int_sukses[
                        "_TANGGAL_DT"
                    ]
                    .dt.date
                    .dropna()
                    .unique()
                )

                st.session_state.recon_dates = (
                    recon_dates
                )

                recon_now = get_jakarta_now()

                st.session_state.recon_mode = (
                    get_recon_mode(
                        recon_dates,
                        recon_now
                    )
                )

                st.session_state.recon_now_label = (
                    format_recon_now_label(
                        recon_now
                    )
                )

                # =================================================
                # EXTRACT VA FMSS - VECTORIZED
                # =================================================

                if pilihan_bank == "BNIVA":

                    df_int_sukses["KODE_VA"] = (
                        extract_bniva_va_series(
                            df_int_sukses[
                                col_keterangan_int
                            ]
                        )
                    )

                    df_int_sukses["JENIS_VA"] = (
                        classify_bniva_va_series(
                            df_int_sukses[
                                "KODE_VA"
                            ]
                        )
                    )

                    df_int_sukses["FMSS_JOURNAL"] = (
                        extract_bniva_fmss_journal_series(
                            df_int_sukses[
                                col_keterangan_int
                            ]
                        )
                    )

                    df_int_sukses["FMSS_SOURCE_DATETIME"] = (
                        extract_bniva_source_datetime_series(
                            df_int_sukses[
                                col_keterangan_int
                            ]
                        )
                    )

                elif pilihan_bank == "BCAVA":

                    df_int_sukses["KODE_VA"] = (
                        extract_bcava_va_series(
                            df_int_sukses[
                                col_keterangan_int
                            ]
                        )
                    )

                    df_int_sukses["JENIS_VA"] = (
                        classify_bcava_va_series(
                            df_int_sukses[
                                "KODE_VA"
                            ]
                        )
                    )

                    col_outlet_int = find_column(
                        df_int_sukses,
                        [
                            "id_outlet",
                            "ID_OUTLET",
                            "outlet",
                            "OUTLET"
                        ],
                        required=False
                    )

                    if col_outlet_int is not None:
                        df_int_sukses["FMSS_OUTLET"] = (
                            df_int_sukses[
                                col_outlet_int
                            ]
                            .astype("string")
                            .str.strip()
                            .str.upper()
                        )
                    else:
                        df_int_sukses["FMSS_OUTLET"] = None

                elif pilihan_bank == "PERMATAVA":

                    df_int_sukses["KODE_VA"] = (
                        extract_permatava_va_series(
                            df_int_sukses[col_keterangan_int]
                        )
                    )
                    df_int_sukses["JENIS_VA"] = (
                        classify_permatava_va_series(
                            df_int_sukses["KODE_VA"]
                        )
                    )
                    df_int_sukses["PERMATA_OUTLET_CHECK"] = (
                        df_int_sukses.apply(_permatava_outlet_check, axis=1)
                    )

                elif pilihan_bank == "MANDIRIVA":

                    df_int_sukses["KODE_VA"] = (
                        extract_mandiriva_va_series(
                            df_int_sukses[
                                col_keterangan_int
                            ]
                        )
                    )

                    df_int_sukses["JENIS_VA"] = (
                        classify_mandiriva_va_series(
                            df_int_sukses[
                                "KODE_VA"
                            ]
                        )
                    )

                else:

                    df_int_sukses["KODE_VA"] = (
                        extract_va_series(
                            df_int_sukses[
                                col_keterangan_int
                            ]
                        )
                    )

                    df_int_sukses["JENIS_VA"] = (
                        classify_va_series(
                            df_int_sukses[
                                "KODE_VA"
                            ]
                        )
                    )

                # =================================================
                # INVALID VA FMSS
                # =================================================

                df_invalid_int = (
                    df_int_sukses[
                        df_int_sukses[
                            "KODE_VA"
                        ].isna()
                    ].copy()
                )

                # =================================================
                # FMSS VALID
                # =================================================

                df_int_valid = (
                    df_int_sukses[
                        df_int_sukses[
                            "KODE_VA"
                        ].notna()
                    ].copy()
                )

                # =================================================
                # NOMINAL FMSS
                # =================================================

                df_int_valid[
                    "NOMINAL_ASLI"
                ] = clean_numeric(
                    df_int_valid[
                        col_nominal_int
                    ]
                )

                # =================================================
                # EXPECTED BANK
                # =================================================

                df_int_valid[
                    "EXPECTED_BANK"
                ] = (
                    df_int_valid[
                        "NOMINAL_ASLI"
                    ]
                )

                mask_57888 = (
                    df_int_valid[
                        "JENIS_VA"
                    ]
                    == "BRIVA FASTPAY"
                )

                mask_57708 = (
                    df_int_valid[
                        "JENIS_VA"
                    ]
                    == "BRIVA RAJABILLER"
                )

                df_int_valid.loc[
                    mask_57888,
                    "EXPECTED_BANK"
                ] = (
                    df_int_valid.loc[
                        mask_57888,
                        "NOMINAL_ASLI"
                    ]
                    + fee_57888
                )

                df_int_valid.loc[
                    mask_57708,
                    "EXPECTED_BANK"
                ] = (
                    df_int_valid.loc[
                        mask_57708,
                        "NOMINAL_ASLI"
                    ]
                    + fee_57708
                )

                if pilihan_bank == "MANDIRIVA":

                    df_int_valid[
                        "EXPECTED_BANK"
                    ] = (
                        df_int_valid[
                            "NOMINAL_ASLI"
                        ]
                        + MANDIRIVA_FEE
                    )

                if pilihan_bank == "PERMATAVA":

                    df_int_valid["EXPECTED_BANK"] = (
                        df_int_valid["NOMINAL_ASLI"] + PERMATAVA_FEE
                    )

                if pilihan_bank == "BCAVA":

                    df_int_valid[
                        "EXPECTED_BANK"
                    ] = (
                        df_int_valid[
                            "NOMINAL_ASLI"
                        ]
                        + BCAVA_FEE
                    )

                # =================================================
                # BNIVA - H-1 RETRY / CARRYOVER FMSS
                # =================================================
                # Hanya record yang keterangannya secara eksplisit menunjuk
                # source transaction D-1. Record dipisahkan dari current-day
                # matching agar tidak menjadi false Issue FMSS / false MATCH.

                if pilihan_bank == "BNIVA":

                    bniva_h1_retry_mask = (
                        build_bniva_h1_retry_mask(
                            df_int_valid,
                            recon_dates
                        )
                    )

                    if bniva_h1_retry_mask.any():

                        df_bniva_h1_retry = (
                            df_int_valid.loc[
                                bniva_h1_retry_mask
                            ].copy()
                        )

                        df_bniva_h1_retry["STATUS_MATCH"] = (
                            "H-1 RETRY / CARRYOVER - BNIVA"
                        )

                        df_bniva_h1_retry["MATCH_METHOD"] = (
                            "FMSS_SOURCE_DATE_D-1"
                        )

                        df_bniva_h1_retry["MATCH_CONFIDENCE"] = (
                            "CROSS-DAY INDICATOR"
                        )

                        df_int_valid = (
                            df_int_valid.loc[
                                ~bniva_h1_retry_mask
                            ].copy()
                        )

                # =================================================
                # BANK PROCESSING
                # =================================================

                bank_sources = []

                if pilihan_bank == "BRIVA":

                    # ---------------------------------------------
                    # BRIVA 57888
                    # ---------------------------------------------

                    df_57888 = prepare_briva_bank_dataframe(
                        file_bnk_57888,
                        recon_dates,
                        "BRIVA FASTPAY 57888"
                    )

                    bank_sources.append(
                        df_57888
                    )

                    # ---------------------------------------------
                    # BRIVA 57708
                    # ---------------------------------------------

                    df_57708 = prepare_briva_bank_dataframe(
                        file_bnk_57708,
                        recon_dates,
                        "BRIVA RAJABILLER 57708"
                    )

                    bank_sources.append(
                        df_57708
                    )

                elif pilihan_bank == "BNIVA":

                    # ---------------------------------------------
                    # BNIVA
                    # Engine khusus, terpisah dari BRIVA.
                    # ---------------------------------------------

                    df_bniva = prepare_bniva_bank_dataframe(
                        file_bnk_general,
                        recon_dates,
                        "BNIVA"
                    )

                    # Ambil metadata sebelum concat karena DataFrame.attrs dapat
                    # hilang saat penggabungan dengan source bank lain.
                    bniva_coverage_meta = dict(
                        df_bniva.attrs.get(
                            "bniva_meta",
                            {}
                        )
                    )

                    bank_sources.append(
                        df_bniva
                    )

                elif pilihan_bank == "BCAVA":

                    # ---------------------------------------------
                    # BCAVA
                    # Multi-file / multi-format report BCA.
                    # Layout uploader tetap sama; hanya uploader bank
                    # BCAVA yang dapat menerima lebih dari satu file.
                    # ---------------------------------------------

                    df_bcava = (
                        prepare_bcava_bank_dataframe(
                            file_bnk_general,
                            recon_dates,
                            "BCAVA"
                        )
                    )

                    bank_sources.append(
                        df_bcava
                    )

                elif pilihan_bank == "PERMATAVA":

                    df_permata = prepare_permatava_bank_dataframe(
                        file_bnk_general, recon_dates, "PERMATAVA"
                    )
                    permata_coverage_meta = df_permata.attrs.get("permata_meta", {})
                    df_permata_non_faspay = permata_coverage_meta.pop(
                        "non_faspay", pd.DataFrame()
                    )
                    bank_sources.append(df_permata)

                elif pilihan_bank == "MANDIRIVA":

                    # ---------------------------------------------
                    # MANDIRIVA
                    # Engine khusus Option C, terpisah dari
                    # BRIVA dan BNIVA.
                    # ---------------------------------------------

                    df_mandiriva = (
                        prepare_mandiriva_bank_dataframe(
                            file_bnk_general,
                            recon_dates,
                            "MANDIRIVA"
                        )
                    )

                    # Ambil bucket false-prefix SEBELUM concat agar metadata attrs
                    # tidak hilang. Bucket ini tidak masuk pool matching.
                    df_mandiriva_false_prefix = (
                        df_mandiriva.attrs.get(
                            "mandiriva_false_prefix",
                            pd.DataFrame()
                        ).copy()
                    )

                    bank_sources.append(
                        df_mandiriva
                    )

                else:

                    # ---------------------------------------------
                    # BANK LAIN
                    # ---------------------------------------------

                    df_general = prepare_bank_dataframe(
                        file_bnk_general,
                        recon_dates,
                        pilihan_bank
                    )

                    bank_sources.append(
                        df_general
                    )

                # =================================================
                # COMBINE BANK
                # =================================================

                if bank_sources:

                    df_bank = pd.concat(
                        bank_sources,
                        ignore_index=True
                    )

                else:

                    df_bank = pd.DataFrame()

                # =================================================
                # BANK INVALID VA
                # =================================================

                df_invalid_bnk = (
                    df_bank[
                        df_bank[
                            "KODE_VA"
                        ].isna()
                    ].copy()
                )

                # =================================================
                # BANK VALID
                # =================================================

                df_bank_valid = (
                    df_bank[
                        df_bank[
                            "KODE_VA"
                        ].notna()
                    ].copy()
                )

                # =================================================
                # BNIVA - H0 FUTURE-TIME / CROSS-DAY QUARANTINE
                # =================================================
                # Saat H0, row bank dengan timestamp yang belum mungkin terjadi
                # pada waktu sekarang dikeluarkan dari matching current-day.
                # Journal valid -> POTENTIAL H-1 CUTOFF.

                if pilihan_bank == "BNIVA" and not df_bank_valid.empty:

                    cutoff_mask = (
                        df_bank_valid
                        .get(
                            "_BNIVA_POTENTIAL_H1_CUTOFF",
                            pd.Series(False, index=df_bank_valid.index)
                        )
                        .fillna(False)
                        .astype(bool)
                    )

                    time_anomaly_mask = (
                        df_bank_valid
                        .get(
                            "_BNIVA_TIME_ANOMALY",
                            pd.Series(False, index=df_bank_valid.index)
                        )
                        .fillna(False)
                        .astype(bool)
                    )

                    if cutoff_mask.any():

                        df_bniva_h1_cutoff = (
                            df_bank_valid.loc[
                                cutoff_mask
                            ].copy()
                        )

                        df_bniva_h1_cutoff["STATUS_MATCH"] = (
                            "POTENTIAL H-1 CUTOFF - BNIVA"
                        )

                    if time_anomaly_mask.any():

                        df_bniva_time_anomaly = (
                            df_bank_valid.loc[
                                time_anomaly_mask
                            ].copy()
                        )

                        df_bniva_time_anomaly["STATUS_MATCH"] = (
                            "BANK TIME ANOMALY - BNIVA"
                        )

                    quarantine_mask = (
                        cutoff_mask
                        | time_anomaly_mask
                    )

                    df_bank_valid = (
                        df_bank_valid.loc[
                            ~quarantine_mask
                        ].copy()
                    )

                # =================================================
                # FAST MATCHING ENGINE
                # =================================================

                if pilihan_bank == "BNIVA":

                    (
                        df_matched,
                        df_selisih_int,
                        df_selisih_bnk
                    ) = fast_match_bniva(
                        df_int_valid,
                        df_bank_valid,
                        recon_dates
                    )

                elif pilihan_bank == "BCAVA":

                    (
                        df_matched,
                        df_selisih_int,
                        df_selisih_bnk
                    ) = fast_match_bcava(
                        df_int_valid,
                        df_bank,
                        recon_dates
                    )

                elif pilihan_bank == "PERMATAVA":

                    (
                        df_matched,
                        df_selisih_int,
                        df_selisih_bnk
                    ) = fast_match_permatava(
                        df_int_valid, df_bank_valid, recon_dates
                    )

                elif pilihan_bank == "MANDIRIVA":

                    (
                        df_matched,
                        df_selisih_int,
                        df_selisih_bnk
                    ) = fast_match_mandiriva(
                        df_int_valid,
                        df_bank_valid,
                        recon_dates
                    )

                elif pilihan_bank == "BRIVA":

                    (
                        df_matched,
                        df_selisih_int,
                        df_selisih_bnk
                    ) = fast_match_briva(
                        df_int_valid,
                        df_bank_valid,
                        recon_dates
                    )

                else:

                    (
                        df_matched,
                        df_selisih_int,
                        df_selisih_bnk
                    ) = fast_match(
                        df_int_valid,
                        df_bank_valid
                    )

                # =================================================
                # BNIVA - FMSS POSTING DELAY MONITOR + H0 COVERAGE GUARD
                # =================================================
                # Delay card tidak mengubah MATCHED menjadi issue. Hanya strong
                # Journal+VA+Nominal same-day match yang dipakai untuk latency.
                # Coverage guard hanya mengklasifikasikan edge H0 agar file BNI
                # yang terpotong tidak menghasilkan false Issue FMSS/Bank.

                if pilihan_bank == "BNIVA":

                    (
                        df_bniva_fmss_delay,
                        df_bniva_delay_time_anomaly,
                        bniva_delay_meta
                    ) = analyze_bniva_fmss_delay(
                        df_matched
                    )

                    (
                        df_selisih_int,
                        df_selisih_bnk,
                        df_bniva_coverage_gap,
                        df_bniva_pending_fmss,
                        bniva_h0_coverage_meta
                    ) = apply_bniva_h0_coverage_guard(
                        df_selisih_int=df_selisih_int,
                        df_selisih_bnk=df_selisih_bnk,
                        df_int_valid=df_int_valid,
                        df_bank_valid=df_bank_valid,
                        recon_dates=recon_dates,
                        recon_mode=st.session_state.recon_mode,
                        bniva_delay_meta=bniva_delay_meta,
                        bniva_source_meta=bniva_coverage_meta
                    )

                    bniva_coverage_meta.update(
                        bniva_h0_coverage_meta
                    )

                # =================================================
                # MANDIRIVA - BANK UNMATCHED SETTLEMENT REGIME CLASSIFIER
                # =================================================
                # Core fast_match_mandiriva() TIDAK diubah. Seluruh unmatched Bank D
                # diklasifikasikan menggunakan pola lag dari transaksi MATCHED pada
                # file yang sama:
                # - live regime + FMSS coverage cukup -> confirmed/high-confidence Issue Bank
                # - backlog regime -> Potential H-1 Carryover
                # - bukti tidak cukup -> Need Verification

                if pilihan_bank == "MANDIRIVA" and not df_selisih_bnk.empty:

                    (
                        df_selisih_bnk,
                        df_mandiriva_bank_unverified
                    ) = classify_mandiriva_unmatched_bank_regime(
                        df_matched=df_matched,
                        df_unmatched_bank=df_selisih_bnk,
                        df_int_valid=df_int_valid
                    )

                # =================================================
                # MANDIRIVA - H0 FRESHNESS / TRUSTED WINDOW
                # =================================================
                # Core fast_match_mandiriva TIDAK diubah. Layer ini hanya
                # mengklasifikasikan unmatched FMSS paling akhir yang berada
                # di luar coverage bank H0 menjadi Pending Bank Update.

                if pilihan_bank == "MANDIRIVA":

                    (
                        df_selisih_int,
                        df_mandiriva_pending_bank_update,
                        mandiriva_freshness_meta
                    ) = apply_mandiriva_h0_freshness_guard(
                        df_matched=df_matched,
                        df_selisih_int=df_selisih_int,
                        df_int_valid=df_int_valid,
                        df_bank_valid=df_bank_valid,
                        fmss_filename=getattr(file_int, "name", ""),
                        bank_filename=getattr(file_bnk_general, "name", ""),
                        recon_dates=recon_dates,
                        recon_mode=st.session_state.recon_mode
                    )

                # =================================================
                # PERMATAVA H0 — CONSERVATIVE COVERAGE REVIEW
                # =================================================
                if pilihan_bank == "PERMATAVA":
                    (
                        df_selisih_int, df_selisih_bnk,
                        df_permata_pending_fmss, df_permata_pending_bank,
                        permata_h0_meta
                    ) = apply_permatava_h0_coverage_guard(
                        df_matched=df_matched,
                        df_selisih_int=df_selisih_int,
                        df_selisih_bnk=df_selisih_bnk,
                        df_int_valid=df_int_valid,
                        df_bank_valid=df_bank_valid,
                        fmss_filename=getattr(file_int, "name", ""),
                        recon_mode=st.session_state.recon_mode
                    )
                    permata_coverage_meta.update(permata_h0_meta)

                # =================================================
                # SUMMARY
                # =================================================

                matched_count = len(
                    df_matched
                )

                fmss_only_count = len(
                    df_selisih_int
                )

                bank_only_count = len(
                    df_selisih_bnk
                )

                invalid_int_count = len(
                    df_invalid_int
                )

                invalid_bnk_count = len(
                    df_invalid_bnk
                )

                matched_nominal = (
                    df_matched[
                        "NOMINAL_ASLI"
                    ].sum()
                    if (
                        not df_matched.empty
                        and "NOMINAL_ASLI"
                        in df_matched.columns
                    )
                    else 0
                )

                fmss_only_nominal = (
                    df_selisih_int[
                        "NOMINAL_ASLI"
                    ].sum()
                    if (
                        not df_selisih_int.empty
                        and "NOMINAL_ASLI"
                        in df_selisih_int.columns
                    )
                    else 0
                )

                bank_only_nominal = (
                    df_selisih_bnk[
                        "_CREDIT_NUM"
                    ].sum()
                    if (
                        not df_selisih_bnk.empty
                        and "_CREDIT_NUM"
                        in df_selisih_bnk.columns
                    )
                    else 0
                )

                summary = {
                    "matched_count":
                        matched_count,

                    "fmss_only_count":
                        fmss_only_count,

                    "bank_only_count":
                        bank_only_count,

                    "invalid_int_count":
                        invalid_int_count,

                    "invalid_bnk_count":
                        invalid_bnk_count,

                    "matched_nominal":
                        matched_nominal,

                    "fmss_only_nominal":
                        fmss_only_nominal,

                    "bank_only_nominal":
                        bank_only_nominal
                }

                # =================================================
                # SAVE SESSION
                # =================================================

                st.session_state.df_matched = (
                    df_matched
                )

                st.session_state.df_selisih_int = (
                    df_selisih_int
                )

                st.session_state.df_selisih_bnk = (
                    df_selisih_bnk
                )

                st.session_state.df_invalid_int = (
                    df_invalid_int
                )

                st.session_state.df_invalid_bnk = (
                    df_invalid_bnk
                )

                st.session_state.summary = (
                    summary
                )

                st.session_state.df_bniva_h1_cutoff = (
                    df_bniva_h1_cutoff
                )

                st.session_state.df_bniva_h1_retry = (
                    df_bniva_h1_retry
                )

                st.session_state.df_bniva_time_anomaly = (
                    df_bniva_time_anomaly
                )

                st.session_state.df_bniva_fmss_delay = (
                    df_bniva_fmss_delay
                )

                st.session_state.df_bniva_delay_time_anomaly = (
                    df_bniva_delay_time_anomaly
                )

                st.session_state.df_bniva_coverage_gap = (
                    df_bniva_coverage_gap
                )

                st.session_state.df_bniva_pending_fmss = (
                    df_bniva_pending_fmss
                )

                st.session_state.bniva_delay_meta = (
                    bniva_delay_meta
                )

                st.session_state.bniva_coverage_meta = (
                    bniva_coverage_meta
                )

                st.session_state.df_mandiriva_pending_bank_update = (
                    df_mandiriva_pending_bank_update
                )

                st.session_state.df_mandiriva_bank_unverified = (
                    df_mandiriva_bank_unverified
                )

                st.session_state.df_mandiriva_false_prefix = (
                    df_mandiriva_false_prefix
                )

                st.session_state.mandiriva_freshness_meta = (
                    mandiriva_freshness_meta
                )
                st.session_state.df_permata_pending_fmss = df_permata_pending_fmss
                st.session_state.df_permata_pending_bank = df_permata_pending_bank
                st.session_state.df_permata_non_faspay = df_permata_non_faspay
                st.session_state.permata_coverage_meta = permata_coverage_meta

                st.session_state.sudah_diproses = (
                    True
                )

        except Exception as e:

            st.session_state.sudah_diproses = False

            st.error(
                "❌ Terjadi kesalahan saat memproses data."
            )

            st.exception(e)


# ============================================================
# HASIL REKONSILIASI
# ============================================================

if st.session_state.sudah_diproses:

    if pilihan_bank == "INDOMARET":
        render_indomaret_dashboard()
        st.stop()

    if pilihan_bank == "BRI TIKET":
        render_britiket_dashboard()
        st.stop()

    df_matched = (
        st.session_state.df_matched
    )

    df_selisih_int = (
        st.session_state.df_selisih_int
    )

    df_selisih_bnk = (
        st.session_state.df_selisih_bnk
    )

    df_invalid_int = (
        st.session_state.df_invalid_int
    )

    df_invalid_bnk = (
        st.session_state.df_invalid_bnk
    )

    summary = (
        st.session_state.summary
    )

    df_bniva_h1_cutoff = (
        st.session_state.df_bniva_h1_cutoff
    )

    df_bniva_h1_retry = (
        st.session_state.df_bniva_h1_retry
    )

    df_bniva_time_anomaly = (
        st.session_state.df_bniva_time_anomaly
    )

    df_bniva_fmss_delay = (
        st.session_state.df_bniva_fmss_delay
    )

    df_bniva_delay_time_anomaly = (
        st.session_state.df_bniva_delay_time_anomaly
    )

    df_bniva_coverage_gap = (
        st.session_state.df_bniva_coverage_gap
    )

    df_bniva_pending_fmss = (
        st.session_state.df_bniva_pending_fmss
    )

    bniva_delay_meta = (
        st.session_state.bniva_delay_meta
    )

    bniva_coverage_meta = (
        st.session_state.bniva_coverage_meta
    )

    df_mandiriva_pending_bank_update = (
        st.session_state.df_mandiriva_pending_bank_update
    )

    df_mandiriva_bank_unverified = (
        st.session_state.df_mandiriva_bank_unverified
    )

    df_mandiriva_false_prefix = (
        st.session_state.df_mandiriva_false_prefix
    )

    mandiriva_freshness_meta = (
        st.session_state.mandiriva_freshness_meta
    )
    df_permata_pending_fmss = st.session_state.df_permata_pending_fmss
    df_permata_pending_bank = st.session_state.df_permata_pending_bank
    df_permata_non_faspay = st.session_state.df_permata_non_faspay
    permata_coverage_meta = st.session_state.permata_coverage_meta

    st.divider()

    # ========================================================
    # HEADER
    # ========================================================

    st.subheader(
        f"🎯 Ringkasan Rekonsiliasi {pilihan_bank}"
    )

    st.caption(
        f"Periode rekonsiliasi: "
        f"**{safe_date_string(st.session_state.recon_dates)}**"
    )

    if st.session_state.recon_mode == "H0":

        st.info(
            "🟦 **Rekonsiliasi H0 / Intraday terdeteksi.** "
            f"Tanggal target sama dengan hari ini. Waktu sistem: "
            f"**{st.session_state.recon_now_label}**. "
            "Hasil merupakan snapshot berjalan; engine akan memberi "
            "indikator khusus jika ditemukan aktivitas cross-day atau "
            "timestamp bank yang belum mungkin terjadi."
        )

    # ========================================================
    # METRIC
    # ========================================================

    m1, m2, m3, m4 = st.columns(4)

    m1.metric(
        "✅ Matched Sempurna",
        f"{summary['matched_count']:,} Trx"
    )

    m2.metric(
        "⚠️ Issue FMSS",
        f"{summary['fmss_only_count']:,} Trx"
    )

    m3.metric(
        "⚠️ Issue Bank",
        f"{summary['bank_only_count']:,} Trx"
    )

    m4.metric(
        "🚨 Invalid VA",
        f"{summary['invalid_int_count'] + summary['invalid_bnk_count']:,} Trx"
    )

    # ========================================================
    # PERMATAVA H0 COVERAGE INDICATOR
    # ========================================================
    if pilihan_bank == "PERMATAVA":
        if permata_coverage_meta.get("balance_check") not in ("PASS", "NOT_AVAILABLE", None):
            st.warning("⚠️ Kontrol saldo/total mutasi Permata memerlukan review: "
                       f"{permata_coverage_meta.get('balance_check')}.")
        if not df_permata_non_faspay.empty:
            st.warning(f"Ada {len(df_permata_non_faspay):,} kredit non-FASPAY yang dipisahkan dari "
                       "pool rekonsiliasi. Detail tersedia pada Excel audit.")
        if st.session_state.recon_mode == "H0":
            st.info(
                "ℹ️ **H0 PermataVA — waktu snapshot mutasi belum terverifikasi.** "
                "Nama file mutasi tidak mengandung jam ekspor; transaksi terakhir "
                "hanya menunjukkan aktivitas terakhir, bukan bukti cutoff/snapshot. "
                f"Last Bank Txn: **{str(permata_coverage_meta.get('last_bank_transaction') or '-')}**; "
                f"Last FMSS Txn: **{str(permata_coverage_meta.get('last_fmss_transaction') or '-')}**."
            )
            if not df_permata_pending_fmss.empty or not df_permata_pending_bank.empty:
                st.warning(
                    f"⏳ **Pending Bank Coverage Review: {len(df_permata_pending_fmss):,} trx** "
                    f"/ **Pending FMSS Update: {len(df_permata_pending_bank):,} trx**. "
                    "Transaksi tetap dapat diaudit, tetapi tidak menjadi false Issue H0 "
                    "sebelum coverage kedua sumber dapat dibandingkan secara layak."
                )
                with st.expander("🔎 Lihat detail Pending H0 PermataVA", expanded=False):
                    if not df_permata_pending_fmss.empty:
                        st.markdown("**FMSS menunggu verifikasi coverage bank**")
                        st.dataframe(df_permata_pending_fmss[
                            [c for c in ["KODE_VA", "_TANGGAL_DT", "NOMINAL_ASLI",
                                         "EXPECTED_BANK", "STATUS_MATCH", "PENDING_REASON"]
                             if c in df_permata_pending_fmss.columns]],
                            use_container_width=True,hide_index=True)
                    if not df_permata_pending_bank.empty:
                        st.markdown("**Bank menunggu update FMSS**")
                        st.dataframe(df_permata_pending_bank[
                            [c for c in ["KODE_VA", "_TANGGAL_DT", "_CREDIT_NUM",
                                         "STATUS_MATCH", "PENDING_REASON"]
                             if c in df_permata_pending_bank.columns]],
                            use_container_width=True,hide_index=True)

    # ========================================================
    # BNIVA CROSS-DAY / H0 INDICATOR
    # ========================================================

    if pilihan_bank == "BNIVA":

        bniva_cutoff_count = len(df_bniva_h1_cutoff)
        bniva_retry_count = len(df_bniva_h1_retry)
        bniva_time_anomaly_count = len(df_bniva_time_anomaly)

        bniva_cutoff_nominal = (
            df_bniva_h1_cutoff["_CREDIT_NUM"].sum()
            if (
                not df_bniva_h1_cutoff.empty
                and "_CREDIT_NUM" in df_bniva_h1_cutoff.columns
            )
            else 0
        )

        bniva_retry_nominal = (
            df_bniva_h1_retry["NOMINAL_ASLI"].sum()
            if (
                not df_bniva_h1_retry.empty
                and "NOMINAL_ASLI" in df_bniva_h1_retry.columns
            )
            else 0
        )

        if (
            bniva_cutoff_count > 0
            or bniva_retry_count > 0
            or bniva_time_anomaly_count > 0
        ):

            info_parts = []

            if bniva_cutoff_count > 0:
                info_parts.append(
                    f"**{bniva_cutoff_count:,} transaksi / "
                    f"{format_rupiah(bniva_cutoff_nominal)}** "
                    "ditandai sebagai **Potential H-1 Cutoff** "
                    "karena Post Date berada setelah waktu snapshot file / H0 "
                    "dan Journal No. valid tersedia."
                )

            if bniva_retry_count > 0:
                info_parts.append(
                    f"**{bniva_retry_count:,} transaksi FMSS / "
                    f"{format_rupiah(bniva_retry_nominal)}** "
                    "ditandai sebagai **H-1 Retry / Carryover** karena "
                    "keterangan FMSS menunjuk source transaction D-1."
                )

            if bniva_time_anomaly_count > 0:
                info_parts.append(
                    f"**{bniva_time_anomaly_count:,} transaksi bank** "
                    "memiliki timestamp future-time tetapi Journal No. "
                    "tidak cukup untuk klasifikasi cutoff; transaksi "
                    "dikarantina sebagai Bank Time Anomaly."
                )

            st.info(
                "ℹ️ **Aktivitas Cross-Day BNIVA terdeteksi.**  "
                + "  \n".join(info_parts)
            )

            with st.expander(
                "🔎 Lihat detail aktivitas Cross-Day BNIVA",
                expanded=False
            ):

                if not df_bniva_h1_cutoff.empty:
                    st.markdown(
                        "### Potential H-1 Cutoff — Bank"
                    )

                    cutoff_cols = [
                        col
                        for col in [
                            "_TANGGAL_DT",
                            "KODE_VA",
                            "BANK_JOURNAL",
                            "_CREDIT_NUM",
                            "STATUS_MATCH"
                        ]
                        if col in df_bniva_h1_cutoff.columns
                    ]

                    st.dataframe(
                        df_bniva_h1_cutoff[cutoff_cols],
                        use_container_width=True,
                        hide_index=True
                    )

                if not df_bniva_h1_retry.empty:
                    st.markdown(
                        "### H-1 Retry / Carryover — FMSS"
                    )

                    retry_cols = [
                        col
                        for col in [
                            "_TANGGAL_DT",
                            "FMSS_SOURCE_DATETIME",
                            "KODE_VA",
                            "NOMINAL_ASLI",
                            "STATUS_MATCH"
                        ]
                        if col in df_bniva_h1_retry.columns
                    ]

                    st.dataframe(
                        df_bniva_h1_retry[retry_cols],
                        use_container_width=True,
                        hide_index=True
                    )

                if not df_bniva_time_anomaly.empty:
                    st.markdown(
                        "### Bank Time Anomaly"
                    )

                    anomaly_cols = [
                        col
                        for col in [
                            "_TANGGAL_DT",
                            "KODE_VA",
                            "BANK_JOURNAL",
                            "_CREDIT_NUM",
                            "STATUS_MATCH"
                        ]
                        if col in df_bniva_time_anomaly.columns
                    ]

                    st.dataframe(
                        df_bniva_time_anomaly[anomaly_cols],
                        use_container_width=True,
                        hide_index=True
                    )

    # ========================================================
    # BNIVA - FMSS DELAY / H0 COVERAGE INDICATORS
    # ========================================================

    if pilihan_bank == "BNIVA":

        bniva_delay_count = len(df_bniva_fmss_delay)
        bniva_delay_nominal = (
            df_bniva_fmss_delay["NOMINAL_ASLI"].sum()
            if (
                not df_bniva_fmss_delay.empty
                and "NOMINAL_ASLI" in df_bniva_fmss_delay.columns
            )
            else 0
        )

        if bniva_delay_count > 0:
            with st.container(border=True):
                st.metric(
                    "⏱️ FMSS Delay — BNIVA",
                    f"{bniva_delay_count:,} Trx",
                    delta="> 3 menit",
                    delta_color="off"
                )

                delay_3_5 = int(bniva_delay_meta.get("delay_3_5_count", 0) or 0)
                delay_5_10 = int(bniva_delay_meta.get("delay_5_10_count", 0) or 0)
                delay_gt_10 = int(bniva_delay_meta.get("delay_gt_10_count", 0) or 0)
                delay_max = bniva_delay_meta.get("delay_max_seconds")

                delay_caption = (
                    f"Strong match Journal + VA + nominal yang baru tercatat di FMSS "
                    f"lebih dari 3 menit setelah uang masuk BNI. "
                    f"Nominal audit: **{format_rupiah(bniva_delay_nominal)}**. "
                    f"3–5 menit: **{delay_3_5:,}** | "
                    f"5–10 menit: **{delay_5_10:,}** | "
                    f">10 menit: **{delay_gt_10:,}**."
                )

                if delay_max is not None:
                    delay_caption += (
                        f" Max observed: **{float(delay_max) / 60:.2f} menit**."
                    )

                st.caption(delay_caption)

                if (delay_5_10 + delay_gt_10) > 0:
                    st.warning(
                        "🟠 **FMSS Delay Spike terdeteksi.** "
                        f"Ada **{delay_5_10 + delay_gt_10:,} transaksi** dengan delay "
                        "lebih dari 5 menit. Transaksi tetap berstatus MATCHED; "
                        "indikator ini ditujukan untuk monitoring potensi komplain."
                    )

                with st.expander(
                    f"🔎 Lihat detail FMSS Delay ({bniva_delay_count:,})",
                    expanded=False
                ):
                    delay_cols = [
                        col
                        for col in [
                            "FMSS_BANK_TIME",
                            "FMSS_POST_TIME",
                            "FMSS_DELAY_MINUTES",
                            "KODE_VA",
                            "FMSS_JOURNAL",
                            "BANK_JOURNAL",
                            "NOMINAL_ASLI",
                            "FMSS_DELAY_SEVERITY",
                            "MATCH_METHOD",
                            "MATCH_CONFIDENCE"
                        ]
                        if col in df_bniva_fmss_delay.columns
                    ]

                    delay_display = df_bniva_fmss_delay[delay_cols].copy()
                    delay_display = delay_display.rename(columns={
                        "FMSS_BANK_TIME": "WAKTU_BANK",
                        "FMSS_POST_TIME": "WAKTU_FMSS",
                        "FMSS_DELAY_MINUTES": "DELAY_MENIT",
                        "NOMINAL_ASLI": "NOMINAL"
                    })

                    if "DELAY_MENIT" in delay_display.columns:
                        delay_display["DELAY_MENIT"] = (
                            pd.to_numeric(
                                delay_display["DELAY_MENIT"],
                                errors="coerce"
                            ).round(3)
                        )

                    st.dataframe(
                        delay_display,
                        use_container_width=True,
                        hide_index=True
                    )

        coverage_gap_count = len(df_bniva_coverage_gap)
        coverage_gap_nominal = (
            df_bniva_coverage_gap["NOMINAL_ASLI"].sum()
            if (
                not df_bniva_coverage_gap.empty
                and "NOMINAL_ASLI" in df_bniva_coverage_gap.columns
            )
            else 0
        )

        if coverage_gap_count > 0:
            bank_start = bniva_coverage_meta.get("bank_coverage_start")
            trusted_start = bniva_coverage_meta.get("trusted_bank_coverage_start")
            raw_rows = bniva_coverage_meta.get("bank_raw_row_count")
            buffer_seconds = bniva_coverage_meta.get("coverage_buffer_seconds")

            info_parts = [
                f"**{coverage_gap_count:,} transaksi / "
                f"{format_rupiah(coverage_gap_nominal)}** dipindahkan dari Issue FMSS "
                "menjadi **Bank File Coverage Gap** karena file mutasi BNI H0 "
                "tidak mencakup awal hari secara penuh."
            ]

            if raw_rows:
                info_parts.append(f"Raw row file BNI: **{int(raw_rows):,}**.")
            if pd.notna(bank_start):
                info_parts.append(
                    "Bank coverage start: **"
                    f"{pd.Timestamp(bank_start).strftime('%H:%M:%S')} WIB**."
                )
            if pd.notna(trusted_start):
                info_parts.append(
                    "Trusted bank start setelah dynamic lag buffer: **"
                    f"{pd.Timestamp(trusted_start).strftime('%H:%M:%S')} WIB**."
                )
            if buffer_seconds:
                info_parts.append(
                    f"Dynamic buffer: **{int(buffer_seconds)} detik**."
                )

            st.info(
                "📄 **BNI File Coverage Gap — H0.**  \n"
                + "  \n".join(info_parts)
            )

            with st.expander(
                f"🔎 Lihat Bank File Coverage Gap ({coverage_gap_count:,})",
                expanded=False
            ):
                gap_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "KODE_VA",
                        "FMSS_JOURNAL",
                        "NOMINAL_ASLI",
                        "STATUS_MATCH",
                        "COVERAGE_REASON"
                    ]
                    if col in df_bniva_coverage_gap.columns
                ]
                st.dataframe(
                    df_bniva_coverage_gap[gap_cols],
                    use_container_width=True,
                    hide_index=True
                )

        pending_fmss_count = len(df_bniva_pending_fmss)
        pending_fmss_nominal = (
            df_bniva_pending_fmss["_CREDIT_NUM"].sum()
            if (
                not df_bniva_pending_fmss.empty
                and "_CREDIT_NUM" in df_bniva_pending_fmss.columns
            )
            else 0
        )

        if pending_fmss_count > 0:
            st.info(
                "⏳ **Pending FMSS Update — BNIVA.**  \n"
                f"**{pending_fmss_count:,} transaksi / "
                f"{format_rupiah(pending_fmss_nominal)}** sudah terlihat di mutasi BNI, "
                "tetapi masih berada di dalam dynamic posting window pada ujung "
                "snapshot H0. Transaksi tidak dihitung sebagai confirmed Issue Bank."
            )

            with st.expander(
                f"🔎 Lihat Pending FMSS Update ({pending_fmss_count:,})",
                expanded=False
            ):
                pending_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "KODE_VA",
                        "BANK_JOURNAL",
                        "_CREDIT_NUM",
                        "STATUS_MATCH",
                        "PENDING_REASON"
                    ]
                    if col in df_bniva_pending_fmss.columns
                ]
                st.dataframe(
                    df_bniva_pending_fmss[pending_cols],
                    use_container_width=True,
                    hide_index=True
                )

        if not df_bniva_delay_time_anomaly.empty:
            st.warning(
                "🕒 **Matched Time Anomaly — BNIVA.** "
                f"Ada **{len(df_bniva_delay_time_anomaly):,} transaksi strong match** "
                "dengan timestamp FMSS lebih awal daripada Post Date bank. "
                "Transaksi dikeluarkan dari perhitungan FMSS Delay dan tetap "
                "tersedia pada Excel audit."
            )

    # ========================================================
    # MANDIRIVA BANK ISSUE / H-1 / FRESHNESS INDICATOR
    # ========================================================

    if pilihan_bank == "MANDIRIVA":

        # ----------------------------------------------------
        # FALSE PREFIX / OUT OF SCOPE - DATA QUALITY CARD
        # ----------------------------------------------------
        # Tidak dihitung sebagai Issue Bank maupun Invalid VA, tetapi sengaja
        # tetap sangat terlihat agar PIC dapat melakukan audit terhadap raw mutasi.

        mandiri_false_prefix_count = len(df_mandiriva_false_prefix)
        mandiri_false_prefix_nominal = (
            df_mandiriva_false_prefix["_CREDIT_NUM"].sum()
            if (
                not df_mandiriva_false_prefix.empty
                and "_CREDIT_NUM" in df_mandiriva_false_prefix.columns
            )
            else 0
        )

        if mandiri_false_prefix_count > 0:
            with st.container(border=True):
                st.metric(
                    "⚪ False Prefix / Out of Scope — MANDIRIVA",
                    f"{mandiri_false_prefix_count:,} Trx",
                    delta=f"Audit {format_rupiah(mandiri_false_prefix_nominal)}",
                    delta_color="off"
                )
                st.caption(
                    "Mutasi mengandung substring 888984 tetapi tidak membentuk "
                    "full VA MANDIRIVA valid 15-19 digit. Tidak dihitung sebagai "
                    "Issue Bank/Invalid VA, namun tetap ditampilkan untuk audit PIC."
                )

            with st.expander(
                f"🔎 Lihat False Prefix / Out of Scope ({mandiri_false_prefix_count:,})",
                expanded=False
            ):
                false_prefix_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "FALSE_PREFIX_FULL_NUMBER",
                        "_CREDIT_NUM",
                        "STATUS_MATCH",
                        "RAW_REMARKS",
                        "FALSE_PREFIX_REASON"
                    ]
                    if col in df_mandiriva_false_prefix.columns
                ]

                false_prefix_display = (
                    df_mandiriva_false_prefix[false_prefix_cols].copy()
                )

                false_prefix_display = false_prefix_display.rename(
                    columns={
                        "_TANGGAL_DT": "TANGGAL_BANK",
                        "FALSE_PREFIX_FULL_NUMBER": "NOMOR_LENGKAP_RAW",
                        "_CREDIT_NUM": "NOMINAL_BANK",
                        "RAW_REMARKS": "REMARKS_ASLI",
                        "FALSE_PREFIX_REASON": "KETERANGAN"
                    }
                )

                st.dataframe(
                    false_prefix_display,
                    use_container_width=True,
                    hide_index=True
                )

        # ----------------------------------------------------
        # HIGH CONFIDENCE ISSUE BANK
        # ----------------------------------------------------
        mandiri_high_issue_count = len(df_selisih_bnk)
        mandiri_high_issue_nominal = (
            df_selisih_bnk["_CREDIT_NUM"].sum()
            if (
                not df_selisih_bnk.empty
                and "_CREDIT_NUM" in df_selisih_bnk.columns
            )
            else 0
        )

        if mandiri_high_issue_count > 0:
            st.error(
                "🚨 **High Confidence Bank Issue — MANDIRIVA.**  \n"
                f"Ditemukan **{mandiri_high_issue_count:,} transaksi / "
                f"{format_rupiah(mandiri_high_issue_nominal)}** yang masuk ke mutasi "
                "Mandiri tetapi tidak memiliki pasangan FMSS. Transaksi terjadi pada "
                "window ketika settlement Mandiri sedang berada pada **live regime** "
                "dan coverage FMSS sudah cukup melewati waktu transaksi, sehingga "
                "kecil kemungkinan merupakan carryover H-1."
            )

            with st.expander(
                f"🚨 Lihat High Confidence Issue Bank ({mandiri_high_issue_count:,})",
                expanded=True
            ):
                high_issue_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "KODE_VA",
                        "_CREDIT_NUM",
                        "EXPECTED_FMSS_NOMINAL",
                        "STATUS_MATCH",
                        "MANDIRI_LOCAL_MATCH_COUNT",
                        "MANDIRI_LOCAL_LAG_MEDIAN_SECONDS",
                        "MANDIRI_GLOBAL_LIVE_LAG_MEDIAN_SECONDS",
                        "MANDIRI_FMSS_COVERAGE_END"
                    ]
                    if col in df_selisih_bnk.columns
                ]

                st.dataframe(
                    df_selisih_bnk[high_issue_cols],
                    use_container_width=True,
                    hide_index=True
                )

        # ----------------------------------------------------
        # UNVERIFIED: H-1 CARRYOVER / NEED VERIFICATION
        # ----------------------------------------------------
        unverified_status = (
            df_mandiriva_bank_unverified.get(
                "STATUS_MATCH",
                pd.Series("", index=df_mandiriva_bank_unverified.index)
            ).astype(str)
            if not df_mandiriva_bank_unverified.empty
            else pd.Series(dtype="object")
        )

        mandiri_h1_mask = unverified_status.eq(
            "POTENTIAL H-1 CARRYOVER - MANDIRIVA"
        )
        mandiri_review_mask = unverified_status.eq(
            "BANK_UNMATCHED_NEED_VERIFICATION - MANDIRIVA"
        )

        df_mandiriva_h1 = (
            df_mandiriva_bank_unverified.loc[mandiri_h1_mask].copy()
            if not df_mandiriva_bank_unverified.empty
            else pd.DataFrame()
        )
        df_mandiriva_need_review = (
            df_mandiriva_bank_unverified.loc[mandiri_review_mask].copy()
            if not df_mandiriva_bank_unverified.empty
            else pd.DataFrame()
        )

        mandiri_h1_count = len(df_mandiriva_h1)
        mandiri_h1_nominal = (
            df_mandiriva_h1["_CREDIT_NUM"].sum()
            if (
                not df_mandiriva_h1.empty
                and "_CREDIT_NUM" in df_mandiriva_h1.columns
            )
            else 0
        )

        if mandiri_h1_count > 0:
            st.warning(
                "🟡 **Potential H-1 Carryover — MANDIRIVA.**  \n"
                f"Terdapat **{mandiri_h1_count:,} transaksi / "
                f"{format_rupiah(mandiri_h1_nominal)}** yang terjadi pada window "
                "settlement/backlog. Transaksi tidak dihitung sebagai confirmed "
                "Issue Bank dan tetap tersedia untuk audit."
            )

            with st.expander(
                f"🔎 Lihat Potential H-1 Carryover ({mandiri_h1_count:,})",
                expanded=False
            ):
                h1_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "KODE_VA",
                        "_CREDIT_NUM",
                        "EXPECTED_FMSS_NOMINAL",
                        "STATUS_MATCH",
                        "MANDIRI_LOCAL_MATCH_COUNT",
                        "MANDIRI_LOCAL_LAG_MEDIAN_SECONDS",
                        "MANDIRI_GLOBAL_LIVE_LAG_MEDIAN_SECONDS",
                        "UNVERIFIED_REASON"
                    ]
                    if col in df_mandiriva_h1.columns
                ]

                st.dataframe(
                    df_mandiriva_h1[h1_cols],
                    use_container_width=True,
                    hide_index=True
                )

        mandiri_review_count = len(df_mandiriva_need_review)
        mandiri_review_nominal = (
            df_mandiriva_need_review["_CREDIT_NUM"].sum()
            if (
                not df_mandiriva_need_review.empty
                and "_CREDIT_NUM" in df_mandiriva_need_review.columns
            )
            else 0
        )

        if mandiri_review_count > 0:
            st.warning(
                "🟠 **Bank Unmatched — Need Verification — MANDIRIVA.**  \n"
                f"Terdapat **{mandiri_review_count:,} transaksi / "
                f"{format_rupiah(mandiri_review_nominal)}** dengan bukti settlement "
                "regime yang belum cukup untuk menyimpulkan Issue Bank maupun H-1."
            )

            with st.expander(
                f"🔎 Lihat Need Verification ({mandiri_review_count:,})",
                expanded=False
            ):
                review_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "KODE_VA",
                        "_CREDIT_NUM",
                        "EXPECTED_FMSS_NOMINAL",
                        "STATUS_MATCH",
                        "MANDIRI_LOCAL_MATCH_COUNT",
                        "MANDIRI_LOCAL_LAG_MEDIAN_SECONDS",
                        "UNVERIFIED_REASON"
                    ]
                    if col in df_mandiriva_need_review.columns
                ]

                st.dataframe(
                    df_mandiriva_need_review[review_cols],
                    use_container_width=True,
                    hide_index=True
                )

        mandiri_pending_count = len(
            df_mandiriva_pending_bank_update
        )

        mandiri_pending_nominal = (
            df_mandiriva_pending_bank_update["NOMINAL_ASLI"].sum()
            if (
                not df_mandiriva_pending_bank_update.empty
                and "NOMINAL_ASLI" in df_mandiriva_pending_bank_update.columns
            )
            else 0
        )

        if mandiri_pending_count > 0:

            bank_snapshot = mandiriva_freshness_meta.get(
                "bank_snapshot"
            )

            fmss_snapshot = mandiriva_freshness_meta.get(
                "fmss_snapshot"
            )

            trusted_end = mandiriva_freshness_meta.get(
                "trusted_fmss_end"
            )

            safety_seconds = mandiriva_freshness_meta.get(
                "safety_window_seconds"
            )

            lag_median = mandiriva_freshness_meta.get(
                "observed_lag_median_seconds"
            )

            lag_p95 = mandiriva_freshness_meta.get(
                "observed_lag_p95_seconds"
            )

            gap_seconds = mandiriva_freshness_meta.get(
                "snapshot_gap_seconds"
            )

            info_lines = [
                f"**{mandiri_pending_count:,} transaksi / "
                f"{format_rupiah(mandiri_pending_nominal)}** ditahan sebagai "
                "**Pending Bank Update** dan tidak dihitung sebagai Issue FMSS."
            ]

            if pd.notna(bank_snapshot):
                info_lines.append(
                    "Snapshot Mandiri: "
                    f"**{pd.Timestamp(bank_snapshot).strftime('%d %B %Y %H:%M:%S')}**."
                )

            if pd.notna(fmss_snapshot):
                info_lines.append(
                    "Snapshot FMSS: "
                    f"**{pd.Timestamp(fmss_snapshot).strftime('%d %B %Y %H:%M:%S')}**."
                )

            if gap_seconds is not None and gap_seconds > 0:
                gap_minutes = gap_seconds / 60
                info_lines.append(
                    f"FMSS lebih fresh sekitar **{gap_minutes:.1f} menit** dibanding "
                    "file mutasi Mandiri."
                )

            if pd.notna(trusted_end):
                info_lines.append(
                    "Trusted FMSS End: "
                    f"**{pd.Timestamp(trusted_end).strftime('%H:%M:%S')} WIB**."
                )

            if safety_seconds is not None:
                info_lines.append(
                    f"Safety window H0: **{int(safety_seconds)} detik**."
                )

            if lag_median is not None and lag_p95 is not None:
                info_lines.append(
                    "Observed posting lag Mandiri dari transaksi matched: "
                    f"median **{lag_median:.1f} detik**, P95 **{lag_p95:.1f} detik**."
                )

            st.info(
                "⏳ **Coverage H0 MANDIRIVA belum seimbang.**  \n"
                + "  \n".join(info_lines)
            )

            with st.expander(
                f"🔎 Lihat Pending Bank Update ({mandiri_pending_count:,})",
                expanded=False
            ):

                pending_cols = [
                    col
                    for col in [
                        "_TANGGAL_DT",
                        "KODE_VA",
                        "NOMINAL_ASLI",
                        "EXPECTED_BANK",
                        "STATUS_MATCH",
                        "PENDING_REASON"
                    ]
                    if col in df_mandiriva_pending_bank_update.columns
                ]

                st.dataframe(
                    df_mandiriva_pending_bank_update[pending_cols],
                    use_container_width=True,
                    hide_index=True
                )



    # ========================================================
    # ALL VA - DYNAMIC POSTING PERFORMANCE
    # ========================================================
    # Observability only. Tidak mengubah hasil matching/issue.

    posting_performance = calculate_posting_performance(
        df_matched,
        pilihan_bank
    )

    posting_regime = analyze_dynamic_posting_regimes(
        df_matched,
        pilihan_bank,
        recon_mode=st.session_state.get("recon_mode", "")
    )

    if posting_regime.get("available"):
        normal_stats = posting_regime.get("normal", {})
        settlement_stats = posting_regime.get("settlement", {})
        outlier_stats = posting_regime.get("outlier", {})
        total_perf = (
            posting_regime.get("normal_count", 0)
            + posting_regime.get("settlement_count", 0)
            + posting_regime.get("outlier_count", 0)
        )

        with st.container(border=True):
            st.markdown("**⚡ Normal Posting Performance**")
            if normal_stats.get("count", 0) > 0:
                st.markdown(
                    f"Avg **{format_duration_compact(normal_stats.get('average_seconds'))}** · "
                    f"Median **{format_duration_compact(normal_stats.get('median_seconds'))}** · "
                    f"P95 **{format_duration_compact(normal_stats.get('p95_seconds'))}** · "
                    f"Fastest **{format_duration_compact(normal_stats.get('fastest_seconds'))}** · "
                    f"Slowest **{format_duration_compact(normal_stats.get('slowest_seconds'))}**"
                )
                normal_share = (
                    posting_regime.get("normal_count", 0) / total_perf * 100
                    if total_perf > 0 else 0
                )
                st.caption(
                    f"Basis **{posting_regime.get('normal_count', 0):,} transaksi** "
                    f"(**{normal_share:.1f}%** dari sampel performa). "
                    "Baseline dan batas slow dihitung otomatis dari distribusi latency hari ini."
                )
            else:
                st.caption("Belum ada transaksi yang dapat membentuk baseline normal.")

        if posting_regime.get("settlement_detected"):
            confidence = posting_regime.get("confidence", "MEDIUM")
            score_pct = posting_regime.get("confidence_score", 0) * 100
            provisional = posting_regime.get("provisional", False)
            settlement_title = "🌙 Inferred Settlement / Cutoff Pattern"
            if provisional:
                settlement_title += " — H0 Provisional"

            with st.container(border=True):
                st.markdown(f"**{settlement_title}**")
                st.markdown(
                    f"**{posting_regime.get('settlement_count', 0):,} trx** · "
                    f"Median **{format_duration_compact(settlement_stats.get('median_seconds'))}** · "
                    f"P95 **{format_duration_compact(settlement_stats.get('p95_seconds'))}** · "
                    f"Slowest **{format_duration_compact(settlement_stats.get('slowest_seconds'))}**"
                )
                st.markdown(
                    f"{posting_regime.get('source_side', 'Source')} window "
                    f"**{_format_time_window(posting_regime.get('source_window_start'), posting_regime.get('source_window_end'))}** · "
                    f"{posting_regime.get('release_side', 'Release')} release "
                    f"**{_format_time_window(posting_regime.get('release_window_start'), posting_regime.get('release_window_end'))}**"
                )
                st.caption(
                    f"Pattern confidence **{confidence} ({score_pct:.0f}%)**. "
                    "Window diinfer otomatis dari pola latency matched hari ini, bukan dari jam cutoff resmi/hardcode bank."
                )

                regime_frame = posting_regime.get("frame", pd.DataFrame())
                settlement_detail = regime_frame[
                    regime_frame.get("PERFORMANCE_CLASS", pd.Series(dtype=str)).eq("INFERRED_SETTLEMENT")
                ].copy() if not regime_frame.empty else pd.DataFrame()

                if not settlement_detail.empty:
                    with st.expander(
                        f"🔎 Lihat detail inferred settlement ({len(settlement_detail):,})",
                        expanded=False
                    ):
                        settlement_detail["LATENCY"] = settlement_detail[
                            "POSTING_LATENCY_SECONDS"
                        ].apply(format_duration_compact)
                        settlement_cols = [
                            col for col in [
                                "KODE_VA",
                                "POSTING_SOURCE_DATETIME",
                                "POSTING_RELEASE_DATETIME",
                                "LATENCY",
                                "MATCH_METHOD",
                                "MATCH_CONFIDENCE",
                            ] if col in settlement_detail.columns
                        ]
                        st.dataframe(
                            settlement_detail[settlement_cols],
                            use_container_width=True,
                            hide_index=True
                        )

        if posting_regime.get("outlier_count", 0) > 0:
            with st.container(border=True):
                st.markdown("**⚠️ Other Posting Outliers**")
                st.markdown(
                    f"**{posting_regime.get('outlier_count', 0):,} trx** · "
                    f"Median **{format_duration_compact(outlier_stats.get('median_seconds'))}** · "
                    f"Slowest **{format_duration_compact(outlier_stats.get('slowest_seconds'))}**"
                )
                st.caption(
                    "Transaksi lambat ini tidak memiliki evidence cluster/release concentration "
                    "yang cukup untuk diklasifikasikan sebagai settlement."
                )

        if posting_performance.get("excluded_cross_day", 0) > 0:
            st.caption(
                f"Posting Performance hanya memakai same-day. Cross-day yang dikeluarkan: "
                f"**{posting_performance.get('excluded_cross_day', 0):,}**."
            )
        if posting_performance.get("excluded_time_anomaly", 0) > 0:
            st.caption(
                f"Time anomaly yang dikeluarkan: "
                f"**{posting_performance.get('excluded_time_anomaly', 0):,}**."
            )
        if posting_performance.get("excluded_duplicate_pairing", 0) > 0:
            st.caption(
                f"Duplicate pairing BRIVA tidak dipakai untuk latency: "
                f"**{posting_performance.get('excluded_duplicate_pairing', 0):,}**."
            )

    elif pilihan_bank in POSTING_PERFORMANCE_SUPPORTED_VA:
        with st.container(border=True):
            st.markdown("**⚡ Posting Performance**")
            diagnostic_parts = [
                f"Matched input: **{posting_performance.get('matched_input_count', 0):,}**",
                f"timestamp valid: **{posting_performance.get('valid_timestamp_count', 0):,}**",
                f"same-day: **{posting_performance.get('same_day_count', 0):,}**",
                f"time anomaly: **{posting_performance.get('excluded_time_anomaly', 0):,}**",
            ]
            if posting_performance.get("excluded_duplicate_pairing", 0) > 0:
                diagnostic_parts.append(
                    f"duplicate pairing excluded: **{posting_performance.get('excluded_duplicate_pairing', 0):,}**"
                )
            st.caption(
                "Belum ada sampel latency yang lolos guard Posting Performance. "
                + " · ".join(diagnostic_parts)
                + ". Ini tidak mengubah hasil rekonsiliasi; hanya statistik latency yang belum dapat dihitung."
            )

    # ========================================================
    # MATCH RATE
    # ========================================================

    total_fmss_valid = (
        len(df_matched)
        + len(df_selisih_int)
    )

    total_bank_valid = (
        len(df_matched)
        + len(df_selisih_bnk)
    )

    fmss_match_rate = (
        len(df_matched)
        / total_fmss_valid
        * 100
        if total_fmss_valid > 0
        else 0
    )

    bank_match_rate = (
        len(df_matched)
        / total_bank_valid
        * 100
        if total_bank_valid > 0
        else 0
    )

    st.divider()

    r1, r2 = st.columns(2)

    fmss_rate_label = "📈 Match Rate FMSS"

    if (
        pilihan_bank == "MANDIRIVA"
        and not df_mandiriva_pending_bank_update.empty
    ) or (
        pilihan_bank == "PERMATAVA"
        and not df_permata_pending_fmss.empty
    ) or (
        pilihan_bank == "BNIVA"
        and not df_bniva_coverage_gap.empty
    ):
        fmss_rate_label = "📈 Match Rate FMSS (Trusted Window)"

    r1.metric(
        fmss_rate_label,
        f"{fmss_match_rate:.4f}%"
    )

    bank_rate_label = "📈 Match Rate Bank"

    if (
        pilihan_bank == "MANDIRIVA"
        and not df_mandiriva_bank_unverified.empty
    ) or (
        pilihan_bank == "BNIVA"
        and not df_bniva_pending_fmss.empty
    ):
        bank_rate_label = "📈 Match Rate Bank (Verified Scope)"

    r2.metric(
        bank_rate_label,
        f"{bank_match_rate:.4f}%"
    )

    # ========================================================
    # NOMINAL SUMMARY
    # ========================================================

    st.subheader(
        "💰 Ringkasan Nominal"
    )

    n1, n2, n3 = st.columns(3)

    n1.metric(
        "Matched",
        format_rupiah(
            summary["matched_nominal"]
        )
    )

    n2.metric(
        "Issue FMSS",
        format_rupiah(
            summary["fmss_only_nominal"]
        )
    )

    n3.metric(
        "Issue Bank",
        format_rupiah(
            summary["bank_only_nominal"]
        )
    )

    # ========================================================
    # ISSUE FMSS / BANK
    # ========================================================

    st.divider()

    col_issue1, col_issue2 = st.columns(2)

    # ========================================================
    # ISSUE FMSS
    # ========================================================

    with col_issue1:

        st.subheader(
            "🚨 Issue FMSS"
        )

        if not df_selisih_int.empty:

            # ====================================================
            # INFO KHUSUS BCAVA - PENDING CUTOFF
            # ====================================================
            # Tidak mengubah logic matching. Bagian ini hanya memberi
            # konteks kepada PIC jika report BCA setelah cut-off belum
            # ikut di-upload.

            if (
                pilihan_bank == "BCAVA"
                and "STATUS_MATCH" in df_selisih_int.columns
            ):

                pending_cutoff_mask = (
                    df_selisih_int["STATUS_MATCH"]
                    .astype(str)
                    .eq("PENDING_CUTOFF - BCAVA")
                )

                pending_cutoff_count = int(
                    pending_cutoff_mask.sum()
                )

                if pending_cutoff_count > 0:

                    st.caption(
                        f"⚠️ **{pending_cutoff_count:,} transaksi FMSS belum memiliki "
                        f"pasangan pada report BCA yang tersedia. Mohon dipastikan "
                        f"kembali bahwa file yang diunggah telah mengikutkan file "
                        f"setelah cut-off bank.**"
                    )

            display_int = pd.DataFrame()

            display_int["KODE VA"] = (
                df_selisih_int["KODE_VA"]
            )

            display_int["JENIS VA"] = (
                df_selisih_int["JENIS_VA"]
            )

            display_int["NOMINAL"] = (
                df_selisih_int["NOMINAL_ASLI"]
            )

            display_int["EXPECTED BANK"] = (
                df_selisih_int["EXPECTED_BANK"]
            )

            # Gunakan status asli dari engine.
            # Khusus BCAVA, transaksi setelah coverage bank terakhir
            # dapat tampil sebagai PENDING_CUTOFF - BCAVA, bukan
            # langsung dianggap confirmed FMSS_ONLY.
            if "STATUS_MATCH" in df_selisih_int.columns:

                display_int["ISSUE"] = (
                    df_selisih_int["STATUS_MATCH"]
                )

            else:

                display_int["ISSUE"] = (
                    "FMSS_ONLY"
                )

            st.dataframe(
                display_int,
                use_container_width=True,
                hide_index=True
            )

        else:

            if (
                pilihan_bank == "MANDIRIVA"
                and not df_mandiriva_pending_bank_update.empty
            ):

                st.info(
                    "Tidak ada **confirmed Issue FMSS** di dalam trusted window. "
                    f"Sebanyak **{len(df_mandiriva_pending_bank_update):,} transaksi** "
                    "masih berstatus **Pending Bank Update** karena coverage file bank "
                    "lebih tertinggal / masih berada dalam safety window H0."
                )

            elif pilihan_bank == "PERMATAVA" and not df_permata_pending_fmss.empty:
                st.info(
                    "Tidak ada Issue FMSS pada window yang dapat dievaluasi. "
                    f"Sebanyak {len(df_permata_pending_fmss):,} transaksi masih "
                    "Pending Bank Coverage Review (H0)."
                )
            elif pilihan_bank == "BNIVA" and not df_bniva_coverage_gap.empty:
                st.info(
                    "Tidak ada confirmed Issue FMSS di dalam trusted bank coverage. "
                    f"Sebanyak **{len(df_bniva_coverage_gap):,} transaksi** dipisahkan "
                    "sebagai **BNI File Coverage Gap** karena file bank H0 terpotong."
                )
            else:

                st.success(
                    "Tidak ada issue FMSS. "
                    "Semua transaksi FMSS memiliki pasangan bank."
                )

    # ========================================================
    # ISSUE BANK
    # ========================================================

    with col_issue2:

        st.subheader(
            "🚨 Issue Bank"
        )

        if not df_selisih_bnk.empty:

            display_bnk = pd.DataFrame()

            display_bnk["KODE VA"] = (
                df_selisih_bnk["KODE_VA"]
            )

            display_bnk["JENIS VA"] = (
                df_selisih_bnk["JENIS_VA"]
            )

            display_bnk["NOMINAL"] = (
                df_selisih_bnk["_CREDIT_NUM"]
            )

            display_bnk["SOURCE BANK"] = (
                df_selisih_bnk["SOURCE_BANK"]
            )

            display_bnk["TYPE"] = (
                df_selisih_bnk["_BANK_TYPE"]
            )

            display_bnk["ISSUE"] = (
                df_selisih_bnk["STATUS_MATCH"]
            )

            st.dataframe(
                display_bnk,
                use_container_width=True,
                hide_index=True
            )

        else:
            if (
                pilihan_bank == "MANDIRIVA"
                and not df_mandiriva_bank_unverified.empty
            ):
                status_review = df_mandiriva_bank_unverified.get(
                    "STATUS_MATCH",
                    pd.Series("", index=df_mandiriva_bank_unverified.index)
                ).astype(str)
                h1_count_info = int(
                    status_review.eq("POTENTIAL H-1 CARRYOVER - MANDIRIVA").sum()
                )
                review_count_info = int(
                    status_review.eq("BANK_UNMATCHED_NEED_VERIFICATION - MANDIRIVA").sum()
                )
                st.info(
                    "Tidak ada **confirmed Issue Bank**. "
                    f"Potential H-1: **{h1_count_info:,} trx**; "
                    f"Need Verification: **{review_count_info:,} trx**."
                )
            elif pilihan_bank == "PERMATAVA" and not df_permata_pending_bank.empty:
                st.info(f"Tidak ada Issue Bank pada trusted window; "
                        f"{len(df_permata_pending_bank):,} transaksi masih Pending FMSS Update (H0).")
            elif pilihan_bank == "BNIVA" and not df_bniva_pending_fmss.empty:
                st.info(
                    "Tidak ada confirmed Issue Bank. "
                    f"Sebanyak **{len(df_bniva_pending_fmss):,} transaksi** masih "
                    "berstatus **Pending FMSS Update** pada dynamic posting window H0."
                )
            else:
                st.success(
                    "Tidak ada issue Bank. "
                    "Semua transaksi bank memiliki pasangan FMSS."
                )

    # ========================================================
    # INVALID VA
    # ========================================================

    st.divider()

    with st.expander(
        "⚠️ Transaksi dengan VA Tidak Teridentifikasi",
        expanded=False
    ):

        iv1, iv2 = st.columns(2)

        # ----------------------------------------------------
        # INVALID FMSS
        # ----------------------------------------------------

        with iv1:

            st.markdown(
                "### FMSS Invalid VA"
            )

            if not df_invalid_int.empty:

                cols = [
                    col
                    for col in [
                        col_tanggal_int,
                        col_nominal_int,
                        col_keterangan_int
                    ]
                    if col in df_invalid_int.columns
                ]

                st.dataframe(
                    df_invalid_int[cols],
                    use_container_width=True,
                    hide_index=True
                )

            else:

                st.success(
                    "Tidak ada FMSS invalid VA."
                )

        # ----------------------------------------------------
        # INVALID BANK
        # ----------------------------------------------------

        with iv2:

            st.markdown(
                "### Bank Invalid VA"
            )

            if not df_invalid_bnk.empty:

                invalid_cols = []

                for col in [
                    "_TANGGAL_DT",
                    "_BANK_TYPE",
                    "SOURCE_BANK"
                ]:

                    if col in df_invalid_bnk.columns:

                        invalid_cols.append(
                            col
                        )

                if "KODE_VA" in df_invalid_bnk.columns:

                    invalid_cols.append(
                        "KODE_VA"
                    )

                if "_CREDIT_NUM" in df_invalid_bnk.columns:

                    invalid_cols.append(
                        "_CREDIT_NUM"
                    )

                st.dataframe(
                    df_invalid_bnk[
                        invalid_cols
                    ],
                    use_container_width=True,
                    hide_index=True
                )

            else:

                st.success(
                    "Tidak ada Bank invalid VA."
                )

    # ========================================================
    # DOWNLOAD REPORT
    # ========================================================

    st.divider()

    st.subheader(
        "📥 Download Laporan"
    )

    output = io.BytesIO()

    try:

        with pd.ExcelWriter(
            output,
            engine="openpyxl"
        ) as writer:

            # ------------------------------------------------
            # SUMMARY
            # ------------------------------------------------

            summary_export = pd.DataFrame({
                "METRIC": [
                    "Bank",
                    "Periode Rekonsiliasi",
                    "Matched",
                    "FMSS Only",
                    "Bank Only",
                    "FMSS Invalid VA",
                    "Bank Invalid VA",
                    "Match Rate FMSS",
                    "Match Rate Bank",
                    "Nominal Matched",
                    "Nominal FMSS Only",
                    "Nominal Bank Only"
                ],

                "VALUE": [
                    pilihan_bank,

                    safe_date_string(
                        st.session_state.recon_dates
                    ),

                    summary[
                        "matched_count"
                    ],

                    summary[
                        "fmss_only_count"
                    ],

                    summary[
                        "bank_only_count"
                    ],

                    summary[
                        "invalid_int_count"
                    ],

                    summary[
                        "invalid_bnk_count"
                    ],

                    f"{fmss_match_rate:.4f}%",

                    f"{bank_match_rate:.4f}%",

                    summary[
                        "matched_nominal"
                    ],

                    summary[
                        "fmss_only_nominal"
                    ],

                    summary[
                        "bank_only_nominal"
                    ]
                ]
            })

            if pilihan_bank == "BNIVA":

                extra_summary_rows = pd.DataFrame({
                    "METRIC": [
                        "Mode Rekonsiliasi",
                        "BNIVA Potential H-1 Cutoff",
                        "BNIVA H-1 Retry FMSS",
                        "BNIVA Bank Time Anomaly"
                    ],
                    "VALUE": [
                        st.session_state.recon_mode,
                        len(df_bniva_h1_cutoff),
                        len(df_bniva_h1_retry),
                        len(df_bniva_time_anomaly)
                    ]
                })

                summary_export = pd.concat(
                    [summary_export, extra_summary_rows],
                    ignore_index=True
                )

            if pilihan_bank == "MANDIRIVA":

                pending_nominal_export = (
                    df_mandiriva_pending_bank_update["NOMINAL_ASLI"].sum()
                    if (
                        not df_mandiriva_pending_bank_update.empty
                        and "NOMINAL_ASLI" in df_mandiriva_pending_bank_update.columns
                    )
                    else 0
                )

                unverified_bank_nominal_export = (
                    df_mandiriva_bank_unverified["_CREDIT_NUM"].sum()
                    if (
                        not df_mandiriva_bank_unverified.empty
                        and "_CREDIT_NUM" in df_mandiriva_bank_unverified.columns
                    )
                    else 0
                )

                export_unverified_status = (
                    df_mandiriva_bank_unverified.get(
                        "STATUS_MATCH",
                        pd.Series("", index=df_mandiriva_bank_unverified.index)
                    ).astype(str)
                    if not df_mandiriva_bank_unverified.empty
                    else pd.Series(dtype="object")
                )
                export_h1_mask = export_unverified_status.eq(
                    "POTENTIAL H-1 CARRYOVER - MANDIRIVA"
                )
                export_review_mask = export_unverified_status.eq(
                    "BANK_UNMATCHED_NEED_VERIFICATION - MANDIRIVA"
                )
                export_h1_count = int(export_h1_mask.sum())
                export_review_count = int(export_review_mask.sum())
                export_h1_nominal = (
                    df_mandiriva_bank_unverified.loc[
                        export_h1_mask, "_CREDIT_NUM"
                    ].sum()
                    if (
                        not df_mandiriva_bank_unverified.empty
                        and "_CREDIT_NUM" in df_mandiriva_bank_unverified.columns
                    )
                    else 0
                )
                export_review_nominal = (
                    df_mandiriva_bank_unverified.loc[
                        export_review_mask, "_CREDIT_NUM"
                    ].sum()
                    if (
                        not df_mandiriva_bank_unverified.empty
                        and "_CREDIT_NUM" in df_mandiriva_bank_unverified.columns
                    )
                    else 0
                )

                extra_summary_rows = pd.DataFrame({
                    "METRIC": [
                        "Mode Rekonsiliasi",
                        "MANDIRIVA Pending Bank Update",
                        "Nominal MANDIRIVA Pending Bank Update",
                        "MANDIRIVA Potential H-1 Carryover",
                        "Nominal MANDIRIVA Potential H-1 Carryover",
                        "MANDIRIVA Bank Unmatched Need Verification",
                        "Nominal MANDIRIVA Need Verification",
                        "MANDIRIVA FMSS Snapshot",
                        "MANDIRIVA Bank Snapshot",
                        "MANDIRIVA Trusted FMSS End",
                        "MANDIRIVA Safety Window Seconds",
                        "MANDIRIVA Observed Lag Median Seconds",
                        "MANDIRIVA Observed Lag P95 Seconds"
                    ],
                    "VALUE": [
                        st.session_state.recon_mode,
                        len(df_mandiriva_pending_bank_update),
                        pending_nominal_export,
                        export_h1_count,
                        export_h1_nominal,
                        export_review_count,
                        export_review_nominal,
                        str(mandiriva_freshness_meta.get("fmss_snapshot", "")),
                        str(mandiriva_freshness_meta.get("bank_snapshot", "")),
                        str(mandiriva_freshness_meta.get("trusted_fmss_end", "")),
                        mandiriva_freshness_meta.get("safety_window_seconds", ""),
                        mandiriva_freshness_meta.get("observed_lag_median_seconds", ""),
                        mandiriva_freshness_meta.get("observed_lag_p95_seconds", "")
                    ]
                })

                summary_export = pd.concat(
                    [summary_export, extra_summary_rows],
                    ignore_index=True
                )

            if pilihan_bank == "PERMATAVA":
                pend_fmss_nominal = (df_permata_pending_fmss["NOMINAL_ASLI"].sum()
                                     if not df_permata_pending_fmss.empty else 0)
                pend_bank_nominal = (df_permata_pending_bank["_CREDIT_NUM"].sum()
                                     if not df_permata_pending_bank.empty else 0)
                extra_perm = pd.DataFrame({"METRIC": [
                    "Mode Rekonsiliasi", "PERMATAVA Pending Bank Coverage",
                    "Nominal Pending Bank Coverage (FMSS)", "PERMATAVA Pending FMSS Update",
                    "Nominal Pending FMSS Update (Bank)", "Bank Snapshot Verified",
                    "Bank Statement Balance Check", "Permata Observed Last Bank Transaction",
                    "Permata Observed Last FMSS Transaction", "Permata Safety Window Seconds",
                    "Excluded Non-FASPAY Credit Count"],
                    "VALUE": [st.session_state.recon_mode, len(df_permata_pending_fmss),
                              pend_fmss_nominal, len(df_permata_pending_bank),pend_bank_nominal,
                              bool(permata_coverage_meta.get("bank_snapshot_verified",False)),
                              permata_coverage_meta.get("balance_check"),
                              str(permata_coverage_meta.get("last_bank_transaction") or ""),
                              str(permata_coverage_meta.get("last_fmss_transaction") or ""),
                              permata_coverage_meta.get("safety_window_seconds", ""),
                              len(df_permata_non_faspay)]})
                summary_export = pd.concat([summary_export, extra_perm],ignore_index=True)

            summary_export.to_excel(
                writer,
                sheet_name="SUMMARY",
                index=False
            )

            # ------------------------------------------------
            # MATCHED
            # ------------------------------------------------

            if not df_matched.empty:

                export_matched = (
                    df_matched.copy()
                )

                export_matched = (
                    export_matched.drop(
                        columns=[
                            "_STATUS_CLEAN",
                            "_TANGGAL_DT",
                            "_TANGGAL_ONLY"
                        ],
                        errors="ignore"
                    )
                )

                export_matched.to_excel(
                    writer,
                    sheet_name="MATCHED_OK",
                    index=False
                )

            else:

                pd.DataFrame({
                    "INFO": [
                        "Tidak ada data matched."
                    ]
                }).to_excel(
                    writer,
                    sheet_name="MATCHED_OK",
                    index=False
                )

            # ------------------------------------------------
            # FMSS ONLY
            # ------------------------------------------------

            if not df_selisih_int.empty:

                export_fmss = (
                    df_selisih_int.copy()
                )

                export_fmss = (
                    export_fmss.drop(
                        columns=[
                            "_STATUS_CLEAN",
                            "_TANGGAL_DT"
                        ],
                        errors="ignore"
                    )
                )

                export_fmss.to_excel(
                    writer,
                    sheet_name="ISSUE_FMSS",
                    index=False
                )

            else:

                pd.DataFrame({
                    "INFO": [
                        "Tidak ada issue FMSS."
                    ]
                }).to_excel(
                    writer,
                    sheet_name="ISSUE_FMSS",
                    index=False
                )

            # ------------------------------------------------
            # BANK ONLY
            # ------------------------------------------------

            if not df_selisih_bnk.empty:

                export_bank = (
                    df_selisih_bnk.copy()
                )

                export_bank = (
                    export_bank.drop(
                        columns=[
                            "_TANGGAL_DT",
                            "_TANGGAL_ONLY"
                        ],
                        errors="ignore"
                    )
                )

                export_bank.to_excel(
                    writer,
                    sheet_name="ISSUE_BANK",
                    index=False
                )

            else:

                pd.DataFrame({
                    "INFO": [
                        "Tidak ada issue Bank."
                    ]
                }).to_excel(
                    writer,
                    sheet_name="ISSUE_BANK",
                    index=False
                )

            # ------------------------------------------------
            # BNIVA CROSS-DAY ACTIVITY
            # ------------------------------------------------

            if pilihan_bank == "BNIVA":

                if not df_bniva_h1_cutoff.empty:
                    df_bniva_h1_cutoff.to_excel(
                        writer,
                        sheet_name="BNI_H1_BANK_CUTOFF",
                        index=False
                    )

                if not df_bniva_h1_retry.empty:
                    df_bniva_h1_retry.to_excel(
                        writer,
                        sheet_name="BNI_H1_FMSS_RETRY",
                        index=False
                    )

                if not df_bniva_time_anomaly.empty:
                    df_bniva_time_anomaly.to_excel(
                        writer,
                        sheet_name="BNI_TIME_ANOMALY",
                        index=False
                    )

                if not df_bniva_fmss_delay.empty:
                    df_bniva_fmss_delay.to_excel(
                        writer,
                        sheet_name="BNI_FMSS_DELAY",
                        index=False
                    )

                if not df_bniva_delay_time_anomaly.empty:
                    df_bniva_delay_time_anomaly.to_excel(
                        writer,
                        sheet_name="BNI_MATCH_TIME_ANOM",
                        index=False
                    )

                if not df_bniva_coverage_gap.empty:
                    df_bniva_coverage_gap.to_excel(
                        writer,
                        sheet_name="BNI_COVERAGE_GAP",
                        index=False
                    )

                if not df_bniva_pending_fmss.empty:
                    df_bniva_pending_fmss.to_excel(
                        writer,
                        sheet_name="BNI_PENDING_FMSS",
                        index=False
                    )

                pd.DataFrame({
                    "METRIC": list({**bniva_delay_meta, **bniva_coverage_meta}.keys()),
                    "VALUE": [
                        str(v)
                        for v in {**bniva_delay_meta, **bniva_coverage_meta}.values()
                    ]
                }).to_excel(
                    writer,
                    sheet_name="BNI_MONITOR_META",
                    index=False
                )

            # ------------------------------------------------
            # MANDIRIVA H0 PENDING BANK UPDATE
            # ------------------------------------------------

            if pilihan_bank == "MANDIRIVA":

                if not df_mandiriva_pending_bank_update.empty:
                    df_mandiriva_pending_bank_update.to_excel(
                        writer,
                        sheet_name="MANDIRI_PENDING_BANK",
                        index=False
                    )

                if not df_mandiriva_false_prefix.empty:
                    df_mandiriva_false_prefix.to_excel(
                        writer,
                        sheet_name="MANDIRI_FALSE_PREFIX",
                        index=False
                    )

                if not df_mandiriva_bank_unverified.empty:
                    export_status = df_mandiriva_bank_unverified.get(
                        "STATUS_MATCH",
                        pd.Series("", index=df_mandiriva_bank_unverified.index)
                    ).astype(str)

                    export_h1 = df_mandiriva_bank_unverified.loc[
                        export_status.eq("POTENTIAL H-1 CARRYOVER - MANDIRIVA")
                    ].copy()
                    export_review = df_mandiriva_bank_unverified.loc[
                        export_status.eq("BANK_UNMATCHED_NEED_VERIFICATION - MANDIRIVA")
                    ].copy()

                    if not export_h1.empty:
                        export_h1.to_excel(
                            writer,
                            sheet_name="MANDIRI_H1_CARRYOVER",
                            index=False
                        )

                    if not export_review.empty:
                        export_review.to_excel(
                            writer,
                            sheet_name="MANDIRI_BANK_REVIEW",
                            index=False
                        )

            # ------------------------------------------------
            # PERMATAVA H0 / BANK DATA QUALITY (OPTIONAL AUDIT SHEETS)
            # ------------------------------------------------
            if pilihan_bank == "PERMATAVA":
                if not df_permata_pending_fmss.empty:
                    df_permata_pending_fmss.to_excel(
                        writer, sheet_name="PERMATA_PENDING_BANK", index=False)
                if not df_permata_pending_bank.empty:
                    df_permata_pending_bank.to_excel(
                        writer, sheet_name="PERMATA_PENDING_FMSS", index=False)
                if not df_permata_non_faspay.empty:
                    df_permata_non_faspay.to_excel(
                        writer, sheet_name="PERMATA_NON_FASPAY", index=False)
                pd.DataFrame({"METRIC": list(permata_coverage_meta.keys()),
                              "VALUE": [str(v) for v in permata_coverage_meta.values()]}).to_excel(
                    writer, sheet_name="PERMATA_COVERAGE", index=False)

            # ------------------------------------------------
            # INVALID FMSS
            # ------------------------------------------------

            if not df_invalid_int.empty:

                export_invalid_int = (
                    df_invalid_int.copy()
                )

                export_invalid_int.to_excel(
                    writer,
                    sheet_name="INVALID_FMSS",
                    index=False
                )

            else:

                pd.DataFrame({
                    "INFO": [
                        "Tidak ada FMSS invalid VA."
                    ]
                }).to_excel(
                    writer,
                    sheet_name="INVALID_FMSS",
                    index=False
                )

            # ------------------------------------------------
            # INVALID BANK
            # ------------------------------------------------

            if not df_invalid_bnk.empty:

                export_invalid_bnk = (
                    df_invalid_bnk.copy()
                )

                export_invalid_bnk.to_excel(
                    writer,
                    sheet_name="INVALID_BANK",
                    index=False
                )

            else:

                pd.DataFrame({
                    "INFO": [
                        "Tidak ada Bank invalid VA."
                    ]
                }).to_excel(
                    writer,
                    sheet_name="INVALID_BANK",
                    index=False
                )

        output.seek(0)

        st.download_button(
            label="📥 Download Laporan Lengkap (.xlsx)",
            data=output.getvalue(),
            file_name=(
                f"Laporan_Rekonsiliasi_"
                f"{pilihan_bank}_"
                f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            ),
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            type="primary",
            use_container_width=True
        )

    except Exception as e:

        st.error(
            "❌ Gagal membuat file Excel."
        )

        st.exception(e)


# ============================================================
# INFO JIKA BELUM LENGKAP
# ============================================================

elif pilihan_bank == "BRIVA":

    st.info(
        "💡 Upload **3 file** terlebih dahulu: "
        "FMSS, Mutasi BRIVA 57888, dan Mutasi BRIVA 57708."
    )

elif pilihan_bank == "BRI TIKET":

    st.info(
        "💡 Upload **FMSS + Mutasi BRI Tiket tanggal target**. "
        "Jika transaksi mendekati cutoff/lintas hari, tambahkan mutasi **D+1** "
        "pada uploader Mutasi BRI Tiket yang sama."
    )

elif pilihan_bank != "":

    st.info(
        f"💡 Upload **2 file** terlebih dahulu: "
        f"FMSS dan Mutasi {pilihan_bank}."
    )

else:

    if file_int if "file_int" in locals() else False:

        st.info(
            "💡 Silakan pilih **Bank Sumber Mutasi** terlebih dahulu."
        )

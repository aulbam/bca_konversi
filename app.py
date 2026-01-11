import io
import re
import zipfile
import traceback
from datetime import datetime

import pandas as pd
import pdfplumber
import streamlit as st


# =========================
# Cleaning / Filters
# =========================
FOOTER_KEYWORDS = [
    "Apabila nasabah tidak melakukan sanggahan",
    "BCA berhak setiap saat melakukan koreksi",
    "Laporan Mutasi Rekening",
    "TANGGAL KETERANGAN CBG MUTASI SALDO",
]

# Potongan frasa yang sering "nyelip" ke Keterangan (kadang terpecah/tergabung)
FOOTER_PHRASES = [
    "• Apabila nasabah tidak melakukan sanggahan atas Laporan Mutasi",
    "• BCA berhak setiap saat melakukan koreksi apabila ada kesalahan pada Rekening ini sampai dengan akhir bulan berikutnya, nasabah dianggap",
    "Laporan Mutasi Rekening.",
    "telah menyetujui segala data yang tercantum pada Laporan Mutasi Rekening ini.",
    "TANGGAL KETERANGAN CBG MUTASI SALDO",
]


def normalize_whitespace(text: str) -> str:
    """Rapikan spasi: gabungkan whitespace berlebih jadi satu spasi + strip."""
    if not isinstance(text, str):
        return ""
    return re.sub(r"\s+", " ", text).strip()


def is_unwanted_line(text: str) -> bool:
    """Deteksi baris footer/header yang tidak diperlukan (berbasis keyword)."""
    if not isinstance(text, str):
        return False
    t = text.lower()
    return any(k.lower() in t for k in FOOTER_KEYWORDS)


def remove_footer_text(text: str) -> str:
    """
    Hapus teks footer/header yang sering nyelip ke Keterangan.
    Strategi:
      1) Jika ketemu header tabel "TANGGAL KETERANGAN CBG MUTASI SALDO",
         potong dari posisi itu sampai akhir string.
      2) Hapus frasa-frasa footer yang umum (case-insensitive).
      3) Normalize whitespace lagi.
    """
    if not isinstance(text, str):
        return ""

    t = text

    # 1) potong kalau ketemu header tabel
    m = re.search(r"TANGGAL\s+KETERANGAN\s+CBG\s+MUTASI\s+SALDO", t, flags=re.IGNORECASE)
    if m:
        t = t[: m.start()]

    # 2) hapus frasa footer (kalau nyelip di tengah)
    for phrase in FOOTER_PHRASES:
        t = re.sub(re.escape(phrase), " ", t, flags=re.IGNORECASE)

    # 3) rapikan spasi lagi
    t = normalize_whitespace(t)

    return t


# =========================
# Parsing Helpers
# =========================
def bersihkan_angka(teks) -> float:
    """Menghapus pemisah ribuan dan mengonversi ke float."""
    if not isinstance(teks, str):
        return 0.0
    teks_bersih = teks.replace(",", "").replace(" ", "")
    try:
        return float(teks_bersih)
    except ValueError:
        return 0.0


def safe_basename(filename: str) -> str:
    """Nama file aman untuk nama output."""
    base = filename.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    base = base.rsplit(".", 1)[0]
    base = re.sub(r"[^\w\-. ()]", "_", base)
    return base[:120] if len(base) > 120 else base


def proses_pdf_bca_bytes(pdf_bytes: bytes, logs: list[str]) -> pd.DataFrame:
    """
    Ekstrak data transaksi dari e-Statement PDF BCA (dari bytes) dan return DataFrame.

    Catatan:
    - Footer/header tidak relevan di-skip per line (keyword) + dibersihkan dari Keterangan (substring removal).
    - Keterangan dirapikan di Python (normalize whitespace) sehingga output Excel sudah "final value".
    """
    transaksi_bersih = []
    buffer_transaksi = {}

    # Contoh format:
    # 07/01  SOME DESCRIPTION  1,000,000.00 DB  12,345,678.90
    regex_baris_utama = re.compile(
        r"^(\d{2}/\d{2})\s+(.+?)\s+([\d,.]+\.\d{2})\s*(DB|CR)?\s*([\d,.]+\.\d{2})?$"
    )
    regex_saldo_awal = re.compile(r"SALDO AWAL\s+([\d,.]+\.\d{2})")

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        logs.append(f"[INFO] PDF terbaca. Halaman: {len(pdf.pages)}")

        for i, halaman in enumerate(pdf.pages, start=1):
            # Crop area tabel transaksi
            bbox = (0, 180, halaman.width, 780)
            halaman_tercrop = halaman.crop(bbox)

            teks_tabel = halaman_tercrop.extract_text(
                layout=True, x_density=1, y_density=1
            )

            if not teks_tabel:
                logs.append(
                    f"[WARN] Halaman {i}: teks kosong (mungkin PDF scan/image atau crop tidak pas)."
                )
                continue

            for line in teks_tabel.split("\n"):
                if not line.strip():
                    continue

                line_stripped = line.strip()

                # Skip footer/header yang jelas (per baris)
                if is_unwanted_line(line_stripped):
                    continue

                match = regex_baris_utama.match(line_stripped)

                if match:
                    # simpan transaksi sebelumnya
                    if buffer_transaksi:
                        transaksi_bersih.append(buffer_transaksi)

                    tanggal, keterangan, mutasi_str, tipe_str, saldo_str = match.groups()
                    tipe_str = tipe_str or ""
                    saldo_str = saldo_str or "0.00"

                    mutasi_amount = bersihkan_angka(mutasi_str)
                    saldo = bersihkan_angka(saldo_str)
                    debit, kredit = (
                        (mutasi_amount, 0.0) if tipe_str == "DB" else (0.0, mutasi_amount)
                    )

                    ket = remove_footer_text(normalize_whitespace(keterangan))

                    buffer_transaksi = {
                        "Tanggal": tanggal,
                        "Keterangan": ket,
                        "Debit": debit,
                        "Kredit": kredit,
                        "Saldo": saldo,
                    }

                elif "SALDO AWAL" in line_stripped and not transaksi_bersih:
                    match_awal = regex_saldo_awal.search(line_stripped)
                    if match_awal:
                        buffer_transaksi = {
                            "Tanggal": "00/00",
                            "Keterangan": "SALDO AWAL",
                            "Debit": 0.0,
                            "Kredit": 0.0,
                            "Saldo": bersihkan_angka(match_awal.group(1)),
                        }
                        logs.append("[INFO] SALDO AWAL terdeteksi.")
                else:
                    # baris lanjutan keterangan
                    if buffer_transaksi:
                        merged = normalize_whitespace(buffer_transaksi["Keterangan"] + " " + line_stripped)
                        buffer_transaksi["Keterangan"] = remove_footer_text(merged)

    if buffer_transaksi:
        transaksi_bersih.append(buffer_transaksi)

    if not transaksi_bersih:
        raise ValueError("Tidak ada transaksi terdeteksi (teks kosong / format berbeda).")

    df = pd.DataFrame(transaksi_bersih)

    # Isi saldo kosong (0) dengan forward/backfill
    df["Saldo"] = df["Saldo"].replace(to_replace=0.0, method="ffill")
    df["Saldo"] = df["Saldo"].replace(to_replace=0.0, method="bfill")

    # Safety net cleaning untuk Keterangan
    df["Keterangan"] = (
        df["Keterangan"]
        .astype(str)
        .map(lambda x: remove_footer_text(normalize_whitespace(x)))
    )

    return df


def df_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "BCA") -> bytes:
    """Export DataFrame langsung ke Excel (tanpa formula)."""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)

        # Optional ringan: lebar kolom agar nyaman dibaca
        ws = writer.book[sheet_name]
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 60
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 18

    return out.getvalue()


# =========================
# Caching for speed
# =========================
@st.cache_data(show_spinner=False)
def cached_convert(pdf_bytes: bytes) -> tuple[bytes, str]:
    """Return excel bytes + log text; cache based on pdf content bytes."""
    logs: list[str] = []
    df = proses_pdf_bca_bytes(pdf_bytes, logs)
    excel_bytes = df_to_excel_bytes(df, sheet_name="BCA")
    return excel_bytes, "\n".join(logs)


# =========================
# Streamlit UI
# =========================
st.set_page_config(page_title="Konverter e-Statement BCA", layout="wide")
st.title("Konverter e-Statement BCA PDF → Excel")

st.write("Dari Maul & Pak Taufik Akuntansi Ismail utk Etikon")
st.write(
    "Upload **banyak PDF** lalu klik **Proses**. "
    "Hasilnya **ZIP berisi file Excel**. "
    "Log proses tersedia di dropdown dan bisa didownload terpisah."
)

uploaded_files = st.file_uploader(
    "Upload PDF e-Statement BCA (boleh banyak boleh satu je)",
    type=["pdf"],
    accept_multiple_files=True,
)

col1, col2, col3 = st.columns([1, 1, 2])
do_process = col1.button("Proses Sekarang", type="primary", disabled=not uploaded_files)

if col2.button("Ulang dari Awal", disabled=("result" not in st.session_state)):
    st.session_state.pop("result", None)

col3.caption("Jika PDF berupa scan gambar, extract_text bisa kosong → akan muncul WARN di log.")

if do_process:
    total = len(uploaded_files)
    batch_logs: list[str] = []
    successes = 0
    failures = 0

    started = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    batch_logs.append(f"=== BATCH START {started} ===")
    batch_logs.append(f"Total file: {total}")

    progress = st.progress(0)
    status = st.empty()

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, up in enumerate(uploaded_files, start=1):
            fname = up.name
            base = safe_basename(fname)

            status.write(f"Memproses {idx}/{total}: **{fname}**")
            file_logs = [f"FILE: {fname}"]

            try:
                pdf_bytes = up.getvalue()
                file_logs.append(f"[INFO] Size bytes: {len(pdf_bytes):,}")

                excel_bytes, per_log_text = cached_convert(pdf_bytes)

                excel_name = f"{base}_hasilkonversi.xlsx"
                zf.writestr(excel_name, excel_bytes)

                successes += 1
                file_logs.append("[OK] Konversi berhasil.")
                if per_log_text:
                    file_logs.append(per_log_text)

            except Exception as e:
                failures += 1
                file_logs.append(f"[ERROR] {type(e).__name__}: {e}")
                file_logs.append("[TRACE]")
                file_logs.append(traceback.format_exc())

            batch_logs.append("")
            batch_logs.extend("  " + ln for ln in file_logs)

            progress.progress(int(idx / total * 100))

    ended = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    batch_logs.append("")
    batch_logs.append(f"=== BATCH END {ended} ===")
    batch_logs.append(f"Ringkasan: sukses={successes}, gagal={failures}")

    st.session_state["result"] = {
        "zip_bytes": zip_buffer.getvalue(),
        "log_text": "\n".join(batch_logs),
        "successes": successes,
        "failures": failures,
        "total": total,
    }

    status.empty()
    st.success(f"Selesai. Sukses: {successes} | Gagal: {failures}")


if "result" in st.session_state:
    res = st.session_state["result"]

    st.subheader("Download")
    cA, cB = st.columns([1, 1])
    with cA:
        st.download_button(
            "Download ZIP (Excel)",
            data=res["zip_bytes"],
            file_name="hasil_konversi_bca.zip",
            mime="application/zip",
        )
    with cB:
        st.download_button(
            "Download Log (TXT)",
            data=res["log_text"].encode("utf-8"),
            file_name="logs.txt",
            mime="text/plain",
        )

    st.subheader("Ringkasan")
    st.write(
        f"Total: **{res['total']}** | Sukses: **{res['successes']}** | Gagal: **{res['failures']}**"
    )

    with st.expander("Lihat Log Proses (dropdown)"):
        st.text_area("Logs", value=res["log_text"], height=320)


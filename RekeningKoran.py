import base64
import datetime
import io
import os
import re
from collections import Counter

import numpy as np
import pandas as pd
import streamlit as st
import xlrd

st.set_page_config(
    page_title="Bersihkan Rekening Koran | Jamkrindo",
    page_icon="📊",
    layout="wide",
)

# ---------------------------------------------------------------- Background Logo (File Lokal & Base64 Fallback)
def get_logo_data_uri():
    for candidate in ("logo_jamkrindo.png", "image_379c06.png"):
        if os.path.exists(candidate):
            with open(candidate, "rb") as f:
                return "data:image/png;base64," + base64.b64encode(f.read()).decode("utf-8")
    return ""


def inject_liquid_glass_ui():
    logo_uri = get_logo_data_uri()
    bg_logo_css = f"""
        .stApp::before {{
            content: "";
            position: fixed;
            inset: 0;
            background-image: url("{logo_uri}");
            background-repeat: no-repeat;
            background-position: center center;
            background-size: min(440px, 55vw);
            opacity: 0.13;
            pointer-events: none;
            z-index: 0;
        }}
    """ if logo_uri else ""

    st.markdown(
        f"""
        <style>
        /* Latar belakang utama */
        .stApp {{
            background: radial-gradient(circle at 12% 18%, rgba(14, 116, 144, 0.16), transparent 42%),
                        radial-gradient(circle at 88% 82%, rgba(29, 78, 216, 0.18), transparent 45%),
                        linear-gradient(135deg, #eef4fb 0%, #e2ecf8 50%, #edf3fa 100%) !important;
            background-attachment: fixed !important;
            color: #0f172a;
        }}

        {bg_logo_css}

        /* Container utama di atas watermark */
        .main .block-container {{
            position: relative;
            z-index: 2;
            padding-top: 2rem;
            padding-bottom: 3rem;
        }}

        /* Efek Liquid Glass pada card, uploader, metric, alert, dataframe, expander */
        [data-testid="stFileUploader"],
        [data-testid="stMetric"],
        [data-testid="stDataFrame"],
        [data-testid="stExpander"],
        div[data-testid="stAlert"] {{
            background: rgba(255, 255, 255, 0.52) !important;
            backdrop-filter: blur(18px) saturate(180%) !important;
            -webkit-backdrop-filter: blur(18px) saturate(180%) !important;
            border: 1px solid rgba(255, 255, 255, 0.78) !important;
            border-radius: 18px !important;
            box-shadow: 0 10px 32px rgba(15, 42, 86, 0.10),
                        inset 0 1px 0 rgba(255, 255, 255, 0.85) !important;
        }}

        [data-testid="stMetric"] {{
            padding: 1rem 1.25rem !important;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }}

        [data-testid="stMetric"]:hover {{
            transform: translateY(-2px);
            box-shadow: 0 14px 36px rgba(15, 42, 86, 0.14),
                        inset 0 1px 0 rgba(255, 255, 255, 0.9) !important;
        }}

        /* Hero Glass Header */
        .glass-hero {{
            background: linear-gradient(135deg, rgba(255, 255, 255, 0.65), rgba(255, 255, 255, 0.42));
            backdrop-filter: blur(20px) saturate(185%);
            -webkit-backdrop-filter: blur(20px) saturate(185%);
            border: 1px solid rgba(255, 255, 255, 0.85);
            border-radius: 22px;
            padding: 1.4rem 1.8rem;
            margin-bottom: 1.4rem;
            box-shadow: 0 12px 36px rgba(12, 45, 95, 0.10),
                        inset 0 1px 1px rgba(255, 255, 255, 0.9);
        }}

        .glass-hero h1 {{
            margin: 0 0 0.35rem 0;
            font-size: 1.9rem;
            font-weight: 700;
            color: #0b3b7a;
            letter-spacing: -0.02em;
        }}

        .glass-hero p {{
            margin: 0;
            color: #334155;
            font-size: 0.96rem;
        }}

        /* Glass Section Card */
        .glass-section-title {{
            background: rgba(255, 255, 255, 0.56);
            backdrop-filter: blur(14px) saturate(170%);
            -webkit-backdrop-filter: blur(14px) saturate(170%);
            border: 1px solid rgba(255, 255, 255, 0.8);
            border-radius: 14px;
            padding: 0.65rem 1.1rem;
            margin: 1.1rem 0 0.7rem 0;
            font-weight: 600;
            font-size: 1.12rem;
            color: #0b3b7a;
            box-shadow: 0 4px 16px rgba(15, 42, 86, 0.06);
        }}

        /* Tombol Liquid Glass */
        .stButton > button,
        .stDownloadButton > button {{
            background: linear-gradient(135deg, rgba(11, 79, 168, 0.88), rgba(29, 111, 216, 0.88)) !important;
            color: #ffffff !important;
            border: 1px solid rgba(255, 255, 255, 0.55) !important;
            border-radius: 14px !important;
            padding: 0.55rem 1.25rem !important;
            font-weight: 600 !important;
            backdrop-filter: blur(12px) !important;
            box-shadow: 0 8px 22px rgba(11, 79, 168, 0.25) !important;
            transition: all 0.2s ease !important;
        }}

        .stButton > button:hover,
        .stDownloadButton > button:hover {{
            transform: translateY(-1px);
            box-shadow: 0 12px 28px rgba(11, 79, 168, 0.34) !important;
        }}

        /* Ornamen gelembung lembut melayang */
        .glass-orb {{
            position: fixed;
            border-radius: 50%;
            pointer-events: none;
            z-index: 1;
            background: radial-gradient(circle at 30% 30%, rgba(255, 255, 255, 0.85), rgba(56, 139, 253, 0.16));
            border: 1px solid rgba(255, 255, 255, 0.65);
            box-shadow: inset 0 0 18px rgba(255, 255, 255, 0.7);
            animation: floatOrb 14s ease-in-out infinite alternate;
        }}
        .orb-1 {{ width: 170px; height: 170px; top: 8%; left: 4%; animation-duration: 13s; }}
        .orb-2 {{ width: 220px; height: 220px; bottom: 7%; right: 5%; animation-duration: 17s; }}
        .orb-3 {{ width: 110px; height: 110px; top: 55%; left: 10%; animation-duration: 11s; }}
        .orb-4 {{ width: 130px; height: 130px; top: 18%; right: 12%; animation-duration: 15s; }}

        @keyframes floatOrb {{
            0%   {{ transform: translate(0px, 0px) scale(1); }}
            50%  {{ transform: translate(18px, -22px) scale(1.04); }}
            100% {{ transform: translate(-14px, 16px) scale(0.97); }}
        }}
        </style>
        <div class="glass-orb orb-1"></div>
        <div class="glass-orb orb-2"></div>
        <div class="glass-orb orb-3"></div>
        <div class="glass-orb orb-4"></div>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------- logika pembacaan multi-format
def _norm_cell(val):
    """Normalisasi nilai sel dari xlrd maupun pandas agar seragam."""
    if val is None:
        return ""
    if isinstance(val, float) and np.isnan(val):
        return ""
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return pd.Timestamp(val).to_pydatetime()
    if isinstance(val, str):
        s = val.strip()
        return "" if s.lower() == "nan" else s
    if isinstance(val, np.integer):
        return int(val)
    if isinstance(val, np.floating):
        return float(val)
    return val


def _df_ke_rows(df_raw: pd.DataFrame):
    rows = []
    for raw_row in df_raw.itertuples(index=False, name=None):
        rows.append([_norm_cell(x) for x in raw_row])
    return rows


def baca_baris(file_bytes: bytes, filename: str):
    """
    Membaca isi file menjadi list of rows:
    - .xls  -> menggunakan xlrd
    - .xlsx / .xlsm -> menggunakan pandas (read_excel)
    - .csv / .tsv / .txt -> menggunakan pandas (read_csv dengan deteksi pemisah otomatis)
    """
    ext = os.path.splitext(filename.lower())[1]

    if ext == ".xls":
        wb = xlrd.open_workbook(file_contents=file_bytes)
        sh = wb.sheet_by_index(0)
        rows = []
        for r in range(sh.nrows):
            row_vals = [x.strip() if isinstance(x, str) else x for x in sh.row_values(r)]
            rows.append(row_vals)
        return rows, wb.datemode, "xlrd (.xls)"

    elif ext in (".xlsx", ".xlsm"):
        df_raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None, dtype=object)
        return _df_ke_rows(df_raw), None, f"pandas.read_excel ({ext})"

    elif ext in (".csv", ".tsv", ".txt"):
        last_err = None
        for enc in ("utf-8-sig", "utf-8", "latin1"):
            try:
                sep = "\t" if ext == ".tsv" else None
                df_raw = pd.read_csv(
                    io.BytesIO(file_bytes),
                    header=None,
                    sep=sep,
                    engine="python",
                    encoding=enc,
                    dtype=object,
                )
                return _df_ke_rows(df_raw), None, f"pandas.read_csv ({ext})"
            except Exception as e:
                last_err = e
        raise ValueError(f"Gagal membaca file teks/CSV: {last_err}")

    else:
        raise ValueError(f"Format file '{ext}' belum didukung. Gunakan .xls, .xlsx, .csv, .tsv, atau .txt.")


def terisi(v):
    return [(i, x) for i, x in enumerate(v) if x != "" and x is not None]


def adalah_tanggal(x):
    if isinstance(x, (datetime.datetime, datetime.date, pd.Timestamp)):
        return True
    if isinstance(x, (int, float)) and not isinstance(x, bool) and 20000 < x < 100000:
        return True
    if isinstance(x, str):
        s = x.strip()
        if re.match(r"^(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4}|\d{4}[/\-]\d{1,2}[/\-]\d{1,2})(\s+\d{1,2}:\d{2}(:\d{2})?)?$", s):
            return True
    return False


def konversi_tanggal(x, datemode):
    if isinstance(x, pd.Timestamp):
        return x.to_pydatetime()
    if isinstance(x, datetime.datetime):
        return x
    if isinstance(x, datetime.date):
        return datetime.datetime(x.year, x.month, x.day)
    if isinstance(x, (int, float)) and not isinstance(x, bool) and datemode is not None:
        try:
            return xlrd.xldate.xldate_as_datetime(float(x), datemode)
        except Exception:
            return x
    if isinstance(x, str) and adalah_tanggal(x):
        dt = pd.to_datetime(x.strip(), dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.to_pydatetime()
    return x


def ke_angka_jika_mungkin(x):
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        return float(x)
    if isinstance(x, str):
        s = x.strip().replace(" ", "")
        if re.match(r"^-?\d{1,3}(,\d{3})+(\.\d+)?$", s):
            return float(s.replace(",", ""))
        if re.match(r"^-?\d+(\.\d+)?$", s):
            return float(s)
    return x


def baris_transaksi(rows):
    """Baris transaksi = sel terisi pertama berupa tanggal & minimal 5 sel terisi."""
    out = []
    for r, v in enumerate(rows):
        t = terisi(v)
        if len(t) >= 5 and adalah_tanggal(t[0][1]):
            out.append(r)
    return out


def deteksi_layout(rows):
    """Semua dideteksi dari isi file: posisi kolom, nama header, kolom tanggal, kolom deskripsi."""
    trx = baris_transaksi(rows)
    if not trx:
        raise ValueError("Tidak ada baris transaksi yang dikenali (baris berawalan tanggal).")

    # 1) posisi kolom data = pola sel terisi terlengkap yang sering muncul
    pola = Counter(tuple(i for i, _ in terisi(rows[r])) for r in trx)
    kandidat = [k for k, n in pola.items() if n >= 0.05 * len(trx)] or list(pola.keys())
    terlengkap = max(len(k) for k in kandidat)
    kolom_data = list(max((k for k in kandidat if len(k) == terlengkap), key=lambda k: pola[k]))

    # 2) header = baris teks terdekat di atas transaksi pertama dengan jumlah sel teks = jumlah kolom data
    nama = None
    for r in range(trx[0] - 1, -1, -1):
        teks = [(i, str(x).strip()) for i, x in terisi(rows[r]) if isinstance(x, str) and not adalah_tanggal(x)]
        if len(teks) == len(kolom_data):
            nama = [n for _, n in teks]
            break
    if nama is None:
        raise ValueError(f"Baris header dengan {len(kolom_data)} kolom tidak ditemukan di atas transaksi pertama.")

    # 3) kolom tanggal = kolom yang hampir semua isinya tanggal
    kolom_tgl, panjang = [], {}
    for n, k in zip(nama, kolom_data):
        vals = [rows[r][k] for r in trx if k < len(rows[r]) and rows[r][k] != "" and rows[r][k] is not None]
        if vals and sum(1 for x in vals if adalah_tanggal(x)) >= 0.95 * len(vals):
            kolom_tgl.append(n)
        txt = [len(str(x)) for x in vals if isinstance(x, str) and not adalah_tanggal(x)]
        panjang[n] = sum(txt) / len(txt) if txt else 0

    # 4) kolom deskripsi = kolom teks dengan rata-rata isi terpanjang
    desc = max(panjang, key=panjang.get)
    return nama, kolom_data, kolom_tgl, desc


def proses(rows, datemode):
    nama, kol, kolom_tgl, desc = deteksi_layout(rows)
    idx_desc = kol[nama.index(desc)]
    trx = set(baris_transaksi(rows))

    data = []
    for r, v in enumerate(rows):
        if r in trx:
            rec = {}
            for n, k in zip(nama, kol):
                x = v[k] if k < len(v) else ""
                if n in kolom_tgl and adalah_tanggal(x):
                    x = konversi_tanggal(x, datemode)
                elif x != "" and x is not None:
                    x = ke_angka_jika_mungkin(x)
                rec[n] = None if (x == "" or x is None) else x
            data.append(rec)
        elif data and idx_desc < len(v) and v[idx_desc] != "" and v[idx_desc] is not None:
            sambungan = str(v[idx_desc]).strip()
            if sambungan and sambungan != desc and not re.match(r"^\s*Total\b", sambungan, re.I):
                data[-1][desc] = ((data[-1][desc] or "") + " " + sambungan).strip()
    return pd.DataFrame(data, columns=nama)


def cari_dbcr_amount(df):
    """Kolom DB/CR = kolom teks dengan <=4 nilai unik; Amount = kolom angka tepat sebelumnya."""
    for j, c in enumerate(df.columns):
        u = df[c].dropna().astype(str).str.strip().str.upper().unique()
        if 0 < len(u) <= 4 and all(len(x) <= 6 for x in u) and j > 0 and pd.api.types.is_numeric_dtype(df.iloc[:, j - 1]):
            return c, df.columns[j - 1]
    return None, None


def baca_footer(rows):
    """Baris footer 'Total Debet/Credit' dll: label teks + angka (jumlah transaksi, nominal)."""
    hasil = {}
    for v in rows:
        t = terisi(v)
        label = next((str(x) for _, x in t if isinstance(x, str) and re.match(r"\s*Total\b", x, re.I)), None)
        angka = [ke_angka_jika_mungkin(x) for _, x in t if isinstance(ke_angka_jika_mungkin(x), float)]
        if label and len(angka) >= 2:
            sisi = (
                "D" if re.search(r"debet|debit|\bdb\b", label, re.I)
                else "K" if re.search(r"credit|kredit|\bcr\b", label, re.I)
                else None
            )
            if sisi:
                hasil[sisi] = (int(angka[0]), angka[-1])
    return hasil


def ke_excel(df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="dd/mm/yyyy hh:mm:ss") as w:
        df.to_excel(w, index=False, sheet_name="Rekening Koran")
        ws = w.sheets["Rekening Koran"]
        for j, n in enumerate(df.columns, 1):
            huruf = ws.cell(row=1, column=j).column_letter
            ws.column_dimensions[huruf].width = 95 if "Description" in n else 20
            if any(k in n for k in ("Amount", "Balance")):
                for c in ws[huruf][1:]:
                    c.number_format = "#,##0"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    return buf.getvalue()


# ---------------------------------------------------------------- tampilan
inject_liquid_glass_ui()

st.markdown(
    """
    <div class="glass-hero">
        <h1>💧 Bersihkan Rekening Koran</h1>
        <p>Mendukung <b>.xls</b> (via <code>xlrd</code>), <b>.xlsx / .xlsm / .csv / .tsv / .txt</b> (via <code>pandas</code>).
        Merge cell, gambar, dan header halaman otomatis dibersihkan dengan deteksi layout cerdas.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

upload = st.file_uploader(
    "Pilih file rekening koran (.xls, .xlsx, .xlsm, .csv, .tsv, .txt)",
    type=["xls", "xlsx", "xlsm", "csv", "tsv", "txt"],
)

if upload:
    # ---- TAHAP 1: baca file & tampilkan header yang terdeteksi ----
    try:
        rows, dm, engine_info = baca_baris(upload.getvalue(), upload.name)
        nama, kol, kolom_tgl, desc = deteksi_layout(rows)
    except Exception as e:
        st.error(f"Gagal membaca layout file: {e}")
        st.stop()

    st.markdown('<div class="glass-section-title">1. Header yang Terdeteksi</div>', unsafe_allow_html=True)
    st.caption(f"Engine pembaca file: **{engine_info}** • File: **{upload.name}**")

    st.dataframe(
        pd.DataFrame({
            "No": range(1, len(nama) + 1),
            "Header (dari File)": nama,
            "Posisi Kolom Data": kol,
            "Jenis": [
                "Tanggal" if n in kolom_tgl
                else "Deskripsi (tempat sambungan teks)" if n == desc
                else "Umum"
                for n in nama
            ],
        }),
        hide_index=True,
        use_container_width=True,
    )
    st.write("Header terbaca:", " | ".join(nama))
    st.caption(f"{len(baris_transaksi(rows)):,} baris transaksi ditemukan. Periksa header di atas sebelum melanjutkan.")

    # ---- TAHAP 2: proses hanya setelah dikonfirmasi ----
    kunci = f"{upload.name}-{upload.size}"
    if st.button("Header sudah benar, lanjutkan proses", type="primary"):
        st.session_state["lanjut"] = kunci
    if st.session_state.get("lanjut") != kunci:
        st.stop()

    df = proses(rows, dm)
    st.markdown('<div class="glass-section-title">2. Hasil Pembersihan</div>', unsafe_allow_html=True)

    col_dbcr, col_amt = cari_dbcr_amount(df)
    if col_dbcr:
        kode = df[col_dbcr].astype(str).str.strip().str.upper()
        m_d = kode.isin(["D", "DB", "DEBIT", "DEBET"])
        m_k = kode.isin(["K", "CR", "KREDIT", "CREDIT"])
        deb = pd.to_numeric(df.loc[m_d, col_amt], errors="coerce").sum()
        kre = pd.to_numeric(df.loc[m_k, col_amt], errors="coerce").sum()
        n_d, n_k = int(m_d.sum()), int(m_k.sum())
    else:
        deb = kre = n_d = n_k = 0
        st.warning("Kolom DB/CR dan Amount tidak terdeteksi, total debet/kredit tidak dihitung.")

    c1, c2, c3 = st.columns(3)
    c1.metric("Jumlah Transaksi", f"{len(df):,}")
    c2.metric("Total Debet (D)", f"{deb:,.0f}")
    c3.metric("Total Kredit (K)", f"{kre:,.0f}")
    st.caption(f"Kolom terdeteksi: {', '.join(df.columns)}")

    foot = baca_footer(rows)
    if foot.get("D") and foot.get("K"):
        ok = (foot["D"] == (n_d, deb)) and (foot["K"] == (n_k, kre))
        if ok:
            st.success(f"✅ Cocok dengan footer file asli (Debet {foot['D'][0]:,} trx, Kredit {foot['K'][0]:,} trx).")
        else:
            st.error(
                f"❌ TIDAK cocok dengan footer. Footer: Debet {foot['D'][0]:,} trx / {foot['D'][1]:,.0f}, "
                f"Kredit {foot['K'][0]:,} trx / {foot['K'][1]:,.0f}. Ada baris yang terlewat atau layout berbeda."
            )
    else:
        st.warning("Footer 'Total Debet / Total Credit' tidak ditemukan, cocokkan total secara manual.")

    st.dataframe(df, use_container_width=True, height=450)

    nama_download = os.path.splitext(upload.name)[0] + "_bersih.xlsx"
    st.download_button(
        "⬇️ Download hasil (.xlsx)",
        data=ke_excel(df),
        file_name=nama_download,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

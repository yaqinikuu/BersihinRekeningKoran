import io
import re
from collections import Counter

import pandas as pd
import streamlit as st
import xlrd

st.set_page_config(page_title="Bersihkan Rekening Koran", layout="wide")


# ---------------------------------------------------------------- logika (tanpa Streamlit)
def baca_baris(file_bytes: bytes):
    wb = xlrd.open_workbook(file_contents=file_bytes)
    sh = wb.sheet_by_index(0)
    return [sh.row_values(r) for r in range(sh.nrows)], wb.datemode


def terisi(v):
    return [(i, x) for i, x in enumerate(v) if x != ""]


def adalah_tanggal(x):
    return isinstance(x, float) and x > 20000          # serial tanggal Excel (>~1954)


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

    # 1) posisi kolom data = pola sel terisi yang paling sering
    pola = Counter(tuple(i for i, _ in terisi(rows[r])) for r in trx)
    kolom_data = list(max(pola, key=lambda k: (pola[k], len(k))))
    # baris dengan sel kosong (mis. Balance kosong) tidak boleh jadi acuan: ambil pola terlengkap yang sering
    terlengkap = max(len(k) for k, n in pola.items() if n >= 0.05 * len(trx))
    kolom_data = list(max((k for k in pola if len(k) == terlengkap), key=lambda k: pola[k]))

    # 2) header = baris teks terdekat di atas transaksi pertama dengan jumlah sel teks = jumlah kolom data
    nama = None
    for r in range(trx[0] - 1, -1, -1):
        teks = [(i, str(x).strip()) for i, x in terisi(rows[r]) if isinstance(x, str)]
        if len(teks) == len(kolom_data):
            nama = [n for _, n in teks]
            break
    if nama is None:
        raise ValueError(f"Baris header dengan {len(kolom_data)} kolom tidak ditemukan di atas transaksi pertama.")

    # 3) kolom tanggal = kolom yang hampir semua isinya tanggal (rentang tahun 2000-2100)
    kolom_tgl, panjang = [], {}
    for n, k in zip(nama, kolom_data):
        vals = [rows[r][k] for r in trx if k < len(rows[r]) and rows[r][k] != ""]
        if vals and sum(isinstance(x, float) and 36526 <= x <= 73415 for x in vals) >= 0.95 * len(vals):
            kolom_tgl.append(n)
        txt = [len(x) for x in vals if isinstance(x, str)]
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
                    x = xlrd.xldate.xldate_as_datetime(x, datemode)
                rec[n] = None if x == "" else x
            data.append(rec)
        elif data and idx_desc < len(v) and v[idx_desc] != "" and str(v[idx_desc]).strip() != desc:
            data[-1][desc] = (data[-1][desc] or "") + " " + str(v[idx_desc])     # sambungan deskripsi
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
        angka = [x for _, x in t if isinstance(x, float)]
        if label and len(angka) >= 2:
            sisi = "D" if re.search(r"debet|debit|\bdb\b", label, re.I) else "K" if re.search(r"credit|kredit|\bcr\b", label, re.I) else None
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
if __name__ == "__main__" or True:
    st.title("Bersihkan Rekening Koran")
    st.caption("Upload file hasil export PDF → XLS. Merge cell, gambar, dan header halaman otomatis hilang. "
               "Header, posisi kolom, kolom tanggal, dan kolom deskripsi dideteksi otomatis dari isi file.")
    upload = st.file_uploader("Pilih file rekening koran (.xls)", type=["xls"])

    if upload:
        # ---- TAHAP 1: baca file & tampilkan header yang terdeteksi (belum diproses) ----
        try:
            rows, dm = baca_baris(upload.getvalue())
            nama, kol, kolom_tgl, desc = deteksi_layout(rows)
        except Exception as e:
            st.error(f"Gagal membaca layout file: {e}")
            st.stop()

        st.subheader("1. Header yang terdeteksi")
        st.dataframe(pd.DataFrame({
            "No": range(1, len(nama) + 1),
            "Header (dari Excel)": nama,
            "Posisi kolom data": kol,
            "Jenis": ["Tanggal" if n in kolom_tgl else "Deskripsi (tempat sambungan teks)" if n == desc else "Umum"
                      for n in nama],
        }), hide_index=True, width="stretch")
        st.write("Header terbaca: ", " | ".join(nama))
        st.caption(f"{len(baris_transaksi(rows)):,} baris transaksi ditemukan. Periksa header di atas sebelum melanjutkan.")

        # ---- TAHAP 2: proses hanya setelah dikonfirmasi ----
        kunci = f"{upload.name}-{upload.size}"
        if st.button("Header sudah benar, lanjutkan proses", type="primary"):
            st.session_state["lanjut"] = kunci
        if st.session_state.get("lanjut") != kunci:
            st.stop()

        df = proses(rows, dm)
        st.subheader("2. Hasil")

        col_dbcr, col_amt = cari_dbcr_amount(df)
        if col_dbcr:
            kode = df[col_dbcr].astype(str).str.strip().str.upper()
            m_d, m_k = kode.isin(["D", "DB", "DEBIT", "DEBET"]), kode.isin(["K", "CR", "KREDIT", "CREDIT"])
            deb, kre = df.loc[m_d, col_amt].sum(), df.loc[m_k, col_amt].sum()
            n_d, n_k = int(m_d.sum()), int(m_k.sum())
        else:
            deb = kre = n_d = n_k = 0
            st.warning("Kolom DB/CR dan Amount tidak terdeteksi, total debet/kredit tidak dihitung.")

        c1, c2, c3 = st.columns(3)
        c1.metric("Jumlah transaksi", f"{len(df):,}")
        c2.metric("Total debet (D)", f"{deb:,.0f}")
        c3.metric("Total kredit (K)", f"{kre:,.0f}")
        st.caption(f"Kolom terdeteksi: {', '.join(df.columns)}")

        foot = baca_footer(rows)
        if foot.get("D") and foot.get("K"):
            ok = (foot["D"] == (n_d, deb)) and (foot["K"] == (n_k, kre))
            if ok:
                st.success(f"✅ Cocok dengan footer file asli (Debet {foot['D'][0]:,} trx, Kredit {foot['K'][0]:,} trx).")
            else:
                st.error(f"❌ TIDAK cocok dengan footer. Footer: Debet {foot['D'][0]:,} trx / {foot['D'][1]:,.0f}, "
                         f"Kredit {foot['K'][0]:,} trx / {foot['K'][1]:,.0f}. Ada baris yang terlewat atau layout berbeda.")
        else:
            st.warning("Footer 'Total Debet / Total Credit' tidak ditemukan, cocokkan total secara manual.")

        st.dataframe(df, width="stretch", height=450)
        st.download_button("Download hasil (.xlsx)", data=ke_excel(df),
                           file_name="rekening_koran_bersih.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

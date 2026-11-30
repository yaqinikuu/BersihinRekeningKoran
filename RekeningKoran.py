import io
import pandas as pd
import streamlit as st
import xlrd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

st.set_page_config(
    page_title="Cleaner",
    page_icon="",
    layout="wide",
)

st.title("Pembersih Rekening Koran")
st.caption("Upload file rekening koran, gabung deskripsi yang terpotong, dan download hasil bersihnya (.xlsx).")


def bersihkan_nilai(val):
    if val is None:
        return None
    if isinstance(val, str):
        teks = val.strip()
        return None if teks == "" else teks
    return val


def adalah_serial_tanggal(val) -> bool:
    return isinstance(val, (float, int)) and not isinstance(val, bool) and val > 0


def ke_tanggal(val, datemode):
    if adalah_serial_tanggal(val):
        try:
            return xlrd.xldate.xldate_as_datetime(val, datemode)
        except Exception:
            return None
    return None


def ke_angka(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.strip().replace(" ", "")
        if not s:
            return None

        # Tangani format pemisah ribuan/desimal koma dan titik
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "," in s:
            parts = s.split(",")
            if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3):
                s = s.replace(",", "")
            else:
                s = s.replace(",", ".")

        try:
            return float(s)
        except ValueError:
            return None
    return None


def proses_rek_koran(file_bytes: bytes):
    wb = xlrd.open_workbook(file_contents=file_bytes)
    sheet = wb.sheet_by_index(0)

    transaksi = []
    baris_sambungan = 0

    for r in range(sheet.nrows):
        v = sheet.row_values(r)
        if len(v) < 31:
            continue

        # Kolom 1 (Posting Date) berupa serial tanggal (float/int) = baris transaksi utama
        if adalah_serial_tanggal(v[1]):
            nominal_jumlah = ke_angka(v[23])
            nominal_saldo = ke_angka(v[30])

            transaksi.append({
                "posting":   ke_tanggal(v[1], wb.datemode),
                "efektif":   ke_tanggal(v[5], wb.datemode),
                "cabang":    bersihkan_nilai(v[9]),
                "jurnal":    bersihkan_nilai(v[14]),
                "deskripsi": str(v[18]).strip() if v[18] is not None else "",
                "jumlah":    nominal_jumlah if nominal_jumlah is not None else 0.0,
                "dbcr":      bersihkan_nilai(v[28]),
                "saldo":     nominal_saldo,
            })
        else:
            # Tidak ada tanggal di kolom 1 -> cek apakah sambungan deskripsi
            teks_desc = str(v[18]).strip() if v[18] is not None else ""
            if transaksi and teks_desc != "" and teks_desc != "Transaction Description":
                transaksi[-1]["deskripsi"] = f"{transaksi[-1]['deskripsi']} {teks_desc}".strip()
                baris_sambungan += 1

    # Hitung total untuk verifikasi
    debet = sum(t["jumlah"] for t in transaksi if t["dbcr"] == "D")
    kredit = sum(t["jumlah"] for t in transaksi if t["dbcr"] == "K")
    sum_balance = sum(t["saldo"] for t in transaksi if isinstance(t["saldo"], (float, int)))

    # Tulis ke Excel baru (.xlsx)
    out = Workbook()
    ws = out.active
    ws.title = "Rek Koran Bersih"

    headers = [
        "Posting Date",
        "Effective Date",
        "Branch",
        "Journal",
        "Transaction Description",
        "Amount",
        "DB/CR",
        "Balance",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    rows_data = []
    for t in transaksi:
        row_list = [
            t["posting"],
            t["efektif"],
            t["cabang"],
            t["jurnal"],
            t["deskripsi"],
            t["jumlah"],
            t["dbcr"],
            t["saldo"],
        ]
        rows_data.append(row_list)
        ws.append(row_list)

        row_idx = ws.max_row
        if t["posting"] is not None:
            ws.cell(row=row_idx, column=1).number_format = "dd/mm/yyyy hh:mm:ss"
        if t["efektif"] is not None:
            ws.cell(row=row_idx, column=2).number_format = "dd/mm/yyyy hh:mm:ss"
        if isinstance(t["jumlah"], (float, int)):
            ws.cell(row=row_idx, column=6).number_format = "#,##0.00"
        if isinstance(t["saldo"], (float, int)):
            ws.cell(row=row_idx, column=8).number_format = "#,##0.00"

    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 70)

    buffer = io.BytesIO()
    out.save(buffer)
    buffer.seek(0)

    df_preview = pd.DataFrame(rows_data, columns=headers)
    stats = {
        "jumlah_transaksi": len(transaksi),
        "baris_sambungan": baris_sambungan,
        "debet": debet,
        "kredit": kredit,
        "sum_balance": sum_balance,
    }
    return buffer, df_preview, stats


# --- UI Upload ---
uploaded_files = st.file_uploader(
    "Pilih file rekening koran (.xls)",
    type=["xls"],
    accept_multiple_files=True,
)

if uploaded_files:
    for file in uploaded_files:
        st.divider()
        st.subheader(f"📄 {file.name}")

        try:
            excel_buffer, df, stats = proses_rek_koran(file.getvalue())

            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("Jumlah Transaksi", f"{stats['jumlah_transaksi']:,}")
            c2.metric("Sambungan Digabung", f"{stats['baris_sambungan']:,}")
            c3.metric("Total Debet (D)", f"{stats['debet']:,.0f}")
            c4.metric("Total Kredit (K)", f"{stats['kredit']:,.0f}")
            c5.metric("Sum Balance", f"{stats['sum_balance']:,.0f}")

            nama_output = file.name.rsplit(".", 1)[0] + "_hasil.xlsx"
            st.download_button(
                label=f"⬇️ Download {nama_output}",
                data=excel_buffer,
                file_name=nama_output,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_{file.name}",
            )

            with st.expander("Lihat Preview Data (100 baris pertama)", expanded=True):
                st.dataframe(df.head(100), width="stretch")

        except Exception as e:
            st.error(f"Gagal memproses `{file.name}`: {e}")

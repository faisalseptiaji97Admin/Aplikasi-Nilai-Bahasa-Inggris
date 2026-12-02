import io
import re
import pandas as pd
import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

st.set_page_config(
    page_title="Aplikasi Web Nilai Bahasa Inggris SD (Kelas 1 - 6)",
    page_icon="📘",
    layout="wide"
)

KKM_MAP = {
    1: 70, 2: 70, 3: 70,
    4: 75, 5: 75, 6: 75
}

KOLOM_NILAI = [
    "Tugas 1", "Tugas 2", "Tugas 3", "Tugas 4",
    "Ulangan 1", "Ulangan 2", "Ulangan 3", "Ulangan 4",
    "Nilai Praktek", "UTS", "UAS"
]

KOLOM_TABEL = ["No", "Nama Siswa"] + KOLOM_NILAI + ["Nilai Akhir", "Peringkat", "Komentar CP"]


def bersihkan_awal_cp(teks: str) -> str:
    s = str(teks).strip()
    pola = (
        r"^(siswa\s+(mampu|dapat|mapu|mengenal|memahami|menyebutkan|"
        r"mendeskripsikan|mengungkapkan|menyatakan|menanyakan|menjelaskan|"
        r"menghitung|membaca|menggunakan|membuat|menyusun|menulis)\s+"
        r"(dalam\s+|untuk\s+|tentang\s+)?)"
    )
    hasil = re.sub(pola, "", s, flags=re.IGNORECASE).strip()
    return hasil if hasil else s


@st.cache_resource
def get_gspread_client(creds_dict: dict):
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)


def muat_credentials():
    try:
        if "gcp_service_account" in st.secrets:
            return dict(st.secrets["gcp_service_account"])
    except Exception:
        pass
    try:
        import json
        with open("credentials.json", "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return None


def baca_sheet_df(spreadsheet, sheet_name: str) -> pd.DataFrame:
    ws = spreadsheet.worksheet(sheet_name)
    values = ws.get_all_values()
    if not values:
        return pd.DataFrame()
    headers = [h.strip() for h in values[0]]
    rows = values[1:]
    return pd.DataFrame(rows, columns=headers)


def tulis_sheet_df(spreadsheet, sheet_name: str, df: pd.DataFrame):
    df_clean = df.fillna("")
    payload = [list(df_clean.columns)] + df_clean.astype(str).values.tolist()
    try:
        ws = spreadsheet.worksheet(sheet_name)
        ws.clear()
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(title=sheet_name, rows=max(len(payload) + 10, 50), cols=max(len(df_clean.columns) + 5, 20))
    ws.update("A1", payload, value_input_option="USER_ENTERED")


def ambil_cp_unit(spreadsheet, kelas: int, semester: int) -> dict:
    sheet_cp = f"CP_Kls_{kelas}_Smt_{semester}"
    cp_map = {
        1: f"Unit 1 Kelas {kelas} Semester {semester}",
        2: f"Unit 2 Kelas {kelas} Semester {semester}",
        3: f"Unit 3 Kelas {kelas} Semester {semester}",
        4: f"Unit 4 Kelas {kelas} Semester {semester}",
    }
    try:
        df_cp = baca_sheet_df(spreadsheet, sheet_cp)
        for _, row in df_cp.iterrows():
            u_raw = str(row.get("Unit", "")).strip()
            if u_raw.isdigit():
                u = int(u_raw)
                desc = str(row.get("Deskripsi Capaian Pembelajaran", "")).strip()
                if u in cp_map and desc:
                    cp_map[u] = bersihkan_awal_cp(desc)
    except gspread.WorksheetNotFound:
        pass
    return cp_map


def buat_komentar_cp(row_dict: dict, kkm: int, cp_map: dict) -> str:
    skor_unit = {}
    ada_nilai = False

    for u in range(1, 5):
        t_val = float(row_dict.get(f"Tugas {u}", 0.0) or 0.0)
        u_val = float(row_dict.get(f"Ulangan {u}", 0.0) or 0.0)
        if t_val > 0 or u_val > 0:
            ada_nilai = True
        skor_unit[u] = (t_val + u_val) / 2.0

    if not ada_nilai:
        return "-"

    unit_tuntas = [cp_map[u] for u in range(1, 5) if skor_unit[u] > kkm]
    unit_terendah = min(skor_unit, key=skor_unit.get)
    cp_terendah = cp_map[unit_terendah]

    if unit_tuntas:
        bagian_mampu = f"Siswa mampu dalam {', '.join(unit_tuntas)}."
    else:
        bagian_mampu = "Siswa belum melampaui KKM pada unit pembelajaran."

    bagian_kurang = f" Namun, anak kurang mampu menguasai {cp_terendah}."
    return bagian_mampu + bagian_kurang


def hitung_dataframe(df_input: pd.DataFrame, kkm: int, cp_map: dict) -> pd.DataFrame:
    df = df_input.copy()
    if df.empty:
        return pd.DataFrame(columns=KOLOM_TABEL)

    records = []
    for idx, row in df.iterrows():
        nama = str(row.get("Nama Siswa", "")).strip()
        if not nama:
            continue
        no_raw = str(row.get("No", idx + 1)).strip()
        no_val = no_raw if no_raw else str(idx + 1)

        rec = {"No": no_val, "Nama Siswa": nama}
        total = 0.0
        terisi = []

        for col in KOLOM_NILAI:
            raw = row.get(col, 0.0)
            try:
                val = 0.0 if raw is None or str(raw).strip() == "" else float(raw)
            except (ValueError, TypeError):
                val = 0.0
            val = max(0.0, min(100.0, val))
            rec[col] = int(val) if val.is_integer() else round(val, 2)
            total += val
            if val > 0:
                terisi.append(val)

        na = round(total / len(KOLOM_NILAI), 2) if terisi else 0.0
        rec["Nilai Akhir"] = int(na) if float(na).is_integer() else na
        rec["Komentar CP"] = buat_komentar_cp(rec, kkm, cp_map)
        records.append(rec)

    res = pd.DataFrame(records)
    if res.empty:
        return pd.DataFrame(columns=KOLOM_TABEL)

    urut_na = sorted([float(x) for x in res["Nilai Akhir"]], reverse=True)
    peringkat_col = []
    for x in res["Nilai Akhir"]:
        fx = float(x)
        peringkat_col.append(urut_na.index(fx) + 1 if fx > 0 else "-")

    res["Peringkat"] = peringkat_col
    return res[KOLOM_TABEL]


def buat_excel_bytes(df_hasil: pd.DataFrame, kelas: int, semester: int, kkm: int) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_hasil.to_excel(writer, sheet_name="Hasil Penilaian", startrow=4, index=False)
        ws = writer.sheets["Hasil Penilaian"]

        ws["A1"] = "DAFTAR NILAI DAN KOMENTAR CAPAIAN PEMBELAJARAN BAHASA INGGRIS"
        ws["A2"] = f"Kelas: {kelas}   |   Semester: {semester}   |   KKM: {kkm}"
        ws["A1"].font = Font(size=13, bold=True)
        ws["A2"].font = Font(size=11, bold=True)

        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        red_font = Font(color="DC2626", bold=True)
        thin_border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )

        for col_idx in range(1, len(KOLOM_TABEL) + 1):
            cell = ws.cell(row=5, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        for row_idx in range(6, 6 + len(df_hasil)):
            for col_idx, col_name in enumerate(KOLOM_TABEL, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = thin_border
                if col_name == "Komentar CP":
                    cell.alignment = Alignment(wrap_text=True, vertical="center")
                elif col_name == "Nama Siswa":
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                if col_name in KOLOM_NILAI + ["Nilai Akhir"]:
                    try:
                        val = float(cell.value)
                        if 0 < val < kkm:
                            cell.font = red_font
                    except (ValueError, TypeError):
                        pass

        col_widths = {
            "A": 6, "B": 28,
            "C": 9, "D": 9, "E": 9, "F": 9,
            "G": 10, "H": 10, "I": 10, "J": 10,
            "K": 13, "L": 8, "M": 8,
            "N": 12, "O": 10, "P": 60
        }
        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

    output.seek(0)
    return output.getvalue()


def buat_pdf_bytes(df_hasil: pd.DataFrame, kelas: int, semester: int, kkm: int) -> bytes:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=landscape(A4),
        leftMargin=18, rightMargin=18, topMargin=22, bottomMargin=22
    )
    elements = []
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle("Title", parent=styles["Heading1"], fontSize=13, alignment=1, spaceAfter=4)
    sub_style = ParagraphStyle("Sub", parent=styles["Normal"], fontSize=10, alignment=1, spaceAfter=10)
    cell_style = ParagraphStyle("Cell", parent=styles["Normal"], fontSize=7.5, leading=9.5)

    elements.append(Paragraph("LAPORAN HASIL PENILAIAN MATA PELAJARAN BAHASA INGGRIS", title_style))
    elements.append(Paragraph(f"Kelas: {kelas}  |  Semester: {semester}  |  KKM: {kkm}", sub_style))

    headers = [
        "No", "Nama Siswa", "T1", "T2", "T3", "T4",
        "U1", "U2", "U3", "U4", "Prak", "UTS", "UAS",
        "Akhir", "Rank", "Komentar Capaian Pembelajaran (CP)"
    ]
    data = [headers]

    for _, rec in df_hasil.iterrows():
        row_cells = []
        for col in KOLOM_TABEL:
            val = rec[col]
            if col in ["Komentar CP", "Nama Siswa"]:
                row_cells.append(Paragraph(str(val), cell_style))
            else:
                row_cells.append(str(val))
        data.append(row_cells)

    col_widths = [26, 108, 23, 23, 23, 23, 23, 23, 23, 23, 30, 25, 25, 32, 28, 302]
    table = Table(data, colWidths=col_widths, repeatRows=1)

    ts = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("FONTSIZE", (0, 1), (-1, -1), 8),
        ("ALIGN", (0, 1), (0, -1), "CENTER"),
        ("ALIGN", (2, 1), (14, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
    ])

    for r_idx, (_, rec) in enumerate(df_hasil.iterrows(), start=1):
        for c_idx, col_name in enumerate(KOLOM_TABEL):
            if col_name in KOLOM_NILAI + ["Nilai Akhir"]:
                try:
                    v = float(rec[col_name])
                    if 0 < v < kkm:
                        ts.add("TEXTCOLOR", (c_idx, r_idx), (c_idx, r_idx), colors.red)
                        ts.add("FONTNAME", (c_idx, r_idx), (c_idx, r_idx), "Helvetica-Bold")
                except (ValueError, TypeError):
                    pass

    table.setStyle(ts)
    elements.append(table)
    elements.append(Spacer(1, 12))
    elements.append(Paragraph(
        "<i>Keterangan: T1-T4 = Tugas Unit 1-4, U1-U4 = Ulangan Unit 1-4, Prak = Nilai Praktek. Angka merah di bawah KKM.</i>",
        cell_style
    ))

    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()


# --- UI Utama ---
st.title("📘 Aplikasi Penilaian Bahasa Inggris SD (Kelas 1 - 6) — Real-Time Google Sheets")

creds_dict = muat_credentials()
try:
    spreadsheet_id = st.secrets.get("spreadsheet_id", "") if "spreadsheet_id" in st.secrets else ""
except Exception:
    spreadsheet_id = ""

with st.sidebar:
    st.header("⚙️ Koneksi Google Sheets")
    spreadsheet_id = st.text_input("Spreadsheet ID", value=spreadsheet_id, help="Salin ID dari URL Google Sheets Anda")
    if creds_dict is None:
        uploaded_creds = st.file_uploader("Upload credentials.json", type=["json"])
        if uploaded_creds is not None:
            import json
            creds_dict = json.load(uploaded_creds)

    st.divider()
    st.header("🗂️ Filter Kelas & Semester")
    kelas = st.selectbox("Pilih Kelas", options=[1, 2, 3, 4, 5, 6], index=0)
    semester = st.selectbox("Pilih Semester", options=[1, 2], index=0)
    kkm = KKM_MAP[kelas]
    st.info(f"**KKM Kelas {kelas}: {kkm}**")

if not creds_dict or not spreadsheet_id.strip():
    st.warning("Masukkan **Spreadsheet ID** dan pastikan **credentials.json** (atau `st.secrets`) sudah tersedia untuk menghubungkan ke Google Sheets.")
    st.stop()

try:
    client = get_gspread_client(creds_dict)
    spreadsheet = client.open_by_key(spreadsheet_id.strip())
except Exception as e:
    st.error(f"Gagal terhubung ke Google Sheets: {e}")
    st.stop()

sheet_nilai = f"Nilai_Kls_{kelas}_Smt_{semester}"
cp_map = ambil_cp_unit(spreadsheet, kelas, semester)

with st.expander("📖 Referensi Capaian Pembelajaran (CP) per Unit", expanded=True):
    st.markdown(f"- **Unit 1 (Tugas 1 & Ulangan 1):** {cp_map[1]}")
    st.markdown(f"- **Unit 2 (Tugas 2 & Ulangan 2):** {cp_map[2]}")
    st.markdown(f"- **Unit 3 (Tugas 3 & Ulangan 3):** {cp_map[3]}")
    st.markdown(f"- **Unit 4 (Tugas 4 & Ulangan 4):** {cp_map[4]}")

col_muat, col_simpan = st.columns([1, 1])
with col_muat:
    if st.button("🔄 Muat Ulang Data Terbaru dari Google Sheets", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

try:
    df_raw = baca_sheet_df(spreadsheet, sheet_nilai)
except gspread.WorksheetNotFound:
    st.error(f"Sheet **{sheet_nilai}** belum ditemukan di Google Sheets. Jalankan skrip *upload* master terlebih dahulu.")
    st.stop()

if df_raw.empty:
    st.warning(f"Sheet **{sheet_nilai}** masih kosong.")
    st.stop()

# Normalisasi nama kolom No / Nomor
if "No" not in df_raw.columns and "Nomor" in df_raw.columns:
    df_raw["No"] = df_raw["Nomor"]

df_siap_edit = hitung_dataframe(df_raw, kkm, cp_map)

st.subheader(f"Input Nilai — Kelas {kelas} Semester {semester} (`{sheet_nilai}`)")
st.caption("Edit langsung nilai pada tabel di bawah ini (0–100). Nilai Akhir, Peringkat, dan Komentar CP akan dihitung otomatis.")

edited_df = st.data_editor(
    df_siap_edit,
    use_container_width=True,
    num_rows="fixed",
    disabled=["No", "Nama Siswa", "Nilai Akhir", "Peringkat", "Komentar CP"],
    column_config={
        col: st.column_config.NumberColumn(col, min_value=0, max_value=100, step=1)
        for col in KOLOM_NILAI
    },
    key=f"editor_kls_{kelas}_smt_{semester}"
)

df_terhitung = hitung_dataframe(edited_df, kkm, cp_map)

with col_simpan:
    if st.button("💾 Simpan Real-Time ke Google Sheets", type="primary", use_container_width=True):
        try:
            df_to_save = df_terhitung.rename(columns={"No": "Nomor"})
            tulis_sheet_df(spreadsheet, sheet_nilai, df_to_save)
            st.success(f"Data **Kelas {kelas} Semester {semester}** berhasil disimpan langsung ke `{sheet_nilai}` di Google Sheets!")
        except Exception as e:
            st.error(f"Gagal menyimpan ke Google Sheets: {e}")

st.subheader("Rekap Hasil Penilaian & Komentar CP")
st.caption(f"Nilai di atas 0 yang kurang dari KKM ({kkm}) ditandai merah.")

def highlight_kkm(df):
    styles = pd.DataFrame("", index=df.index, columns=df.columns)
    for r_idx in df.index:
        for c_name in KOLOM_NILAI + ["Nilai Akhir"]:
            try:
                val = float(df.loc[r_idx, c_name])
                if 0 < val < kkm:
                    styles.loc[r_idx, c_name] = "color: #dc2626; font-weight: bold;"
            except (ValueError, TypeError):
                pass
    return styles

st.dataframe(
    df_terhitung.style.apply(highlight_kkm, axis=None),
    use_container_width=True,
    hide_index=True
)

st.divider()
st.subheader("🖨️ Cetak / Download Hasil Penilaian")
exp_col1, exp_col2 = st.columns(2)

with exp_col1:
    excel_bytes = buat_excel_bytes(df_terhitung, kelas, semester, kkm)
    st.download_button(
        label="📊 Download Excel (.xlsx)",
        data=excel_bytes,
        file_name=f"Hasil_Penilaian_Inggris_Kelas_{kelas}_Smt_{semester}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

with exp_col2:
    pdf_bytes = buat_pdf_bytes(df_terhitung, kelas, semester, kkm)
    st.download_button(
        label="📄 Download PDF (.pdf)",
        data=pdf_bytes,
        file_name=f"Hasil_Penilaian_Inggris_Kelas_{kelas}_Smt_{semester}.pdf",
        mime="application/pdf",
        use_container_width=True
    )
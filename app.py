import io
import os
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Laporan Kunjungan Toko", layout="wide")
st.markdown(
    "<style>.block-container{padding-top:1.5rem;padding-left:1.5rem;padding-right:1.5rem;max-width:100%;}</style>",
    unsafe_allow_html=True,
)
st.title("📊 Aplikasi Data Visit Toko")

NAMA_FILE = "data_visit.xlsx"


def hitung_status(row):
  visit, target = row["Visit times"], row["Target Visit times"]
  if pd.isna(visit) or str(visit).strip() == "":
    return "Not"
  try:
    v_num = int(float(visit))
    t_num = int(float(target)) if pd.notna(target) else 0
    return "" if t_num == 0 else ("Yes" if v_num >= t_num else "Not")
  except ValueError:
    return "Not"


def baca_dan_rapikan(sumber):
  is_csv = (hasattr(sumber, "name") and sumber.name.endswith(".csv")) or (
      isinstance(sumber, str) and sumber.endswith(".csv")
  )
  df = pd.read_csv(sumber) if is_csv else pd.read_excel(sumber)
  df.columns = df.columns.str.strip()
  if "Region3" in df.columns:
    df = df[df["Region3"].astype(str).str.upper() != "TOTAL"].copy()
  urutan = {
      "Brand Exclusive Shop": 1,
      "RKA": 2,
      "RMD": 3,
      "WMD": 4,
      "D2R": 5,
      "SR": 6,
  }
  df["Sort"] = df["Shop Type"].map(urutan).fillna(99)
  df = (
      df.sort_values(by=["Sort", "Shop Type", "Shop Name"])
      .drop(columns=["Sort"])
      .reset_index(drop=True)
  )
  for col in ["Supervisor ID", "Target Visit times", "Visit times"]:
    if col in df.columns:
      df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
  df["Is Or Not Achieved"] = df.apply(hitung_status, axis=1)
  return df


def tambah_baris_total(df_data):
  baris = {col: "" for col in df_data.columns}
  baris["Region3"] = "TOTAL"
  baris["Target Visit times"] = int(df_data["Target Visit times"].sum(skipna=True))
  baris["Visit times"] = int(df_data["Visit times"].sum(skipna=True))
  df_tot = pd.concat([df_data, pd.DataFrame([baris])], ignore_index=True)
  for col in ["Supervisor ID", "Target Visit times", "Visit times"]:
    if col in df_tot.columns:
      df_tot[col] = pd.to_numeric(df_tot[col], errors="coerce").astype("Int64")
  return df_tot


def buat_excel_berwarna(df_data):
  df_exp = tambah_baris_total(df_data)
  out = io.BytesIO()
  with pd.ExcelWriter(out, engine="openpyxl") as writer:
    df_exp.to_excel(writer, index=False, sheet_name="Data_Rapi")
    ws = writer.sheets["Data_Rapi"]
    h_fill = PatternFill("solid", fgColor="D9E8FB")
    h_font = Font(color="000000", bold=True)
    f1 = PatternFill("solid", fgColor="F2F2F2")
    f2 = PatternFill("solid", fgColor="FFFFFF")
    s = Side(style="thin", color="D9D9D9")
    bdr = Border(left=s, right=s, top=s, bottom=s)
    for c in range(1, len(df_exp.columns) + 1):
      cell = ws.cell(1, c)
      cell.fill, cell.font, cell.border = h_fill, h_font, bdr
      cell.alignment = Alignment(horizontal="left", vertical="center")
    last_r = len(df_exp) + 1
    for r in range(2, last_r + 1):
      is_tot = r == last_r
      fill = h_fill if is_tot else (f1 if r % 2 == 0 else f2)
      for c in range(1, len(df_exp.columns) + 1):
        cell = ws.cell(r, c)
        cell.fill, cell.border = fill, bdr
        if is_tot:
          cell.font = h_font
    for col in ws.columns:
      ws.column_dimensions[col[0].column_letter].width = (
          max(len(str(x.value or "")) for x in col) + 4
      )
    ws.auto_filter.ref = (
        f"A1:{get_column_letter(len(df_exp.columns))}{len(df_data) + 1}"
    )
  return out.getvalue()


if os.path.exists(NAMA_FILE):
  df_master = baca_dan_rapikan(NAMA_FILE)
else:
  st.warning(
      f"File **{NAMA_FILE}** belum ditemukan. Silakan unggah sekali di bawah ini:"
  )
  up = st.file_uploader(
      "Unggah file data kunjungan (Excel / CSV)",
      type=["xlsx", "xls", "csv"],
      key="up_awal",
  )
  if up:
    with open(NAMA_FILE, "wb") as f:
      f.write(buat_excel_berwarna(baca_dan_rapikan(up)))
    st.rerun()
  st.stop()

with st.expander("🔄 Ganti / Timpa File Master (Opsional)"):
  up_baru = st.file_uploader(
      "Unggah file baru:", type=["xlsx", "xls", "csv"], key="up_ganti"
  )
  if up_baru:
    with open(NAMA_FILE, "wb") as f:
      f.write(buat_excel_berwarna(baca_dan_rapikan(up_baru)))
    st.rerun()

# --- 5 KARTU RINGKASAN TERPISAH + PERSENTASE DI BAWAH ACHIEVED (YES) ---
t_toko = len(df_master)
s_tgt = int(df_master["Target Visit times"].sum(skipna=True))
s_vis = int(df_master["Visit times"].sum(skipna=True))
t_yes = len(df_master[df_master["Is Or Not Achieved"] == "Yes"])
t_not = len(df_master[df_master["Is Or Not Achieved"] == "Not"])
pct_target = (s_vis / s_tgt * 100) if s_tgt > 0 else 0

m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Total Toko", f"{t_toko}")
m2.metric("Total Target Visit", f"{s_tgt}")
m3.metric("Total Visit Aktual", f"{s_vis}")
m4.metric(
    "Achieved (Yes)",
    f"{t_yes}",
    f"{pct_target:.1f}% dari target visit",
    delta_color="off",
)
m5.metric("Not Achieved (Not)", f"{t_not}")
st.divider()

st.subheader("1️⃣ Isi / Edit Data (Tersimpan Otomatis)")
f1, f2, f3, f4 = st.columns([2, 1.5, 1.5, 1.5])
q = f1.text_input(
    "Filter Shop Name / ID:", placeholder="Ketik GSK, LMG, nama toko..."
)
spv = f2.selectbox(
    "Filter Supervisor:",
    ["Semua"] + sorted(df_master["Supervisor Name"].dropna().unique().tolist()),
)
typ = f3.selectbox(
    "Filter Shop Type:",
    ["Semua"] + sorted(df_master["Shop Type"].dropna().unique().tolist()),
)
sts = f4.selectbox(
    "Filter Status:", ["Semua", "Yes", "Not", "Target 0 (Kosong)"]
)

mask = pd.Series(True, index=df_master.index)
if q.strip():
  mask &= df_master["Shop Name"].astype(str).str.contains(
      q, case=False, na=False
  ) | df_master["Shop ID"].astype(str).str.contains(q, case=False, na=False)
if spv != "Semua":
  mask &= df_master["Supervisor Name"] == spv
if typ != "Semua":
  mask &= df_master["Shop Type"] == typ
if sts == "Target 0 (Kosong)":
  mask &= df_master["Is Or Not Achieved"] == ""
elif sts != "Semua":
  mask &= df_master["Is Or Not Achieved"] == sts

cfg = {
    "Region3": st.column_config.TextColumn("Region", width=85),
    "Shop ID": st.column_config.TextColumn("Shop ID", width=95),
    "Shop Name": st.column_config.TextColumn("Shop Name", width=340),
    "Supervisor ID": st.column_config.NumberColumn(
        "SPV ID", step=1, format="%d", width=85
    ),
    "Supervisor Name": st.column_config.TextColumn("Supervisor", width=110),
    "Shop Type": st.column_config.TextColumn("Shop Type", width=155),
    "Target Visit times": st.column_config.NumberColumn(
        "Target", min_value=0, step=1, format="%d", width=70
    ),
    "Visit times": st.column_config.NumberColumn(
        "Visit", min_value=0, step=1, format="%d", width=70
    ),
    "Is Or Not Achieved": st.column_config.TextColumn("Achieved", width=80),
}

no_flt = q.strip() == "" and spv == "Semua" and typ == "Semua" and sts == "Semua"
df_ed = st.data_editor(
    df_master[mask].copy(),
    use_container_width=True,
    hide_index=True,
    height=350,
    num_rows="dynamic" if no_flt else "fixed",
    key=f"ed_{q}_{spv}_{typ}_{sts}",
    disabled=["Is Or Not Achieved"],
    column_config=cfg,
)

df_baru = (
    df_ed.reset_index(drop=True).copy()
    if no_flt
    else df_master.copy()
)
if not no_flt:
  df_baru.update(df_ed)
for col in ["Supervisor ID", "Target Visit times", "Visit times"]:
  if col in df_baru.columns:
    df_baru[col] = pd.to_numeric(df_baru[col], errors="coerce").astype("Int64")
df_baru["Is Or Not Achieved"] = df_baru.apply(hitung_status, axis=1)

if not df_baru.equals(df_master):
  with open(NAMA_FILE, "wb") as f:
    f.write(buat_excel_berwarna(df_baru))
  st.rerun()

st.subheader("2️⃣ Preview Hasil Jadi Lengkap (Termasuk Baris TOTAL)")
df_prev = tambah_baris_total(df_master)


def warnai(r):
  if str(r["Region3"]).upper() == "TOTAL":
    return [
        "background-color: #D9E8FB; color: #000000; font-weight: bold"
    ] * len(r)
  bg = "#F2F2F2" if r.name % 2 == 0 else "#FFFFFF"
  return [f"background-color: {bg}; color: #000000"] * len(r)


fmt = {
    c: (lambda x: "" if pd.isna(x) else f"{int(x)}")
    for c in ["Supervisor ID", "Target Visit times", "Visit times"]
    if c in df_prev.columns
}
st.dataframe(
    df_prev.style.format(fmt)
    .apply(warnai, axis=1)
    .set_table_styles([
        {
            "selector": "th",
            "props": [
                ("background-color", "#D9E8FB"),
                ("color", "#000000"),
                ("font-weight", "bold"),
            ],
        }
    ]),
    use_container_width=True,
    hide_index=True,
    height=370,
    column_config=cfg,
)

with open(NAMA_FILE, "rb") as f:
  st.download_button("📥 Download Excel (.xlsx)", f.read(), "Laporan_Visit.xlsx")

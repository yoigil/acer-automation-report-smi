import io
from pathlib import Path
import re
import zipfile
import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd
import streamlit as st

st.set_page_config(page_title="ACER Report Automation App", layout="centered")

# --- APP HEADER ---
st.title("ACER Report Automation App")
target_date = st.text_input("Target Date (yyyymmdd)", value="20261127")

st.markdown(
    "Upload your master files below. You can upload all files at once and"
    " generate a single master download package."
)
st.divider()

# --- FILE UPLOAD WINDOWS ---
uploaded_tracker = st.file_uploader(
    "1. Upload Tracker Upload Invoice (.xlsx)",
    type=["xlsx"],
    key="tracker",
)
uploaded_ach = st.file_uploader(
    "2. Upload Achievement Rate Report (.xlsx)", type=["xlsx"], key="ach"
)
uploaded_sellout = st.file_uploader(
    "3. Upload Sellout Report (.xlsx)", type=["xlsx"], key="sellout"
)
uploaded_isp = st.file_uploader(
    "4. Upload Summary Upload Invoice / DATA ISP (.xlsx)",
    type=["xlsx"],
    key="isp",
)

st.divider()

# Initialize session state for persistent master zip download
if "master_zip_bytes" not in st.session_state:
  st.session_state.master_zip_bytes = None
if "master_zip_name" not in st.session_state:
  st.session_state.master_zip_name = None
if "processing_summary" not in st.session_state:
  st.session_state.processing_summary = []


# --- REGION / BRANCH MAPPING HELPERS ---
def get_tracker_branch(branch_value):
  if not branch_value or pd.isna(branch_value):
    return None
  val = str(branch_value).strip().lower()
  if val in [
      "north sumatera",
      "central sumatera",
      "south sumatera",
      "north sumatra",
      "central sumatra",
      "south sumatra",
      "sumatera",
  ]:
    return "Sumatera"
  elif val in ["east java", "hartono elektronika"]:
    return "East Java & Hartono Elektronika"
  return str(branch_value).strip()


def get_ach_region(region_value):
  val = str(region_value).strip()
  if val in [
      "South Sumatra",
      "North Sumatra",
      "Central Sumatra",
      "South Sumatera",
      "North Sumatera",
      "Central Sumatera",
      "Sumatra",
      "Sumatera",
  ]:
    return "Sumatera"
  elif val in ["Hartono Elektronika", "East Java"]:
    return "East Java & Hartono"
  return val


def get_sellout_branch(branch_value):
  if not branch_value:
    return "Other"
  val = str(branch_value).strip()
  if val in [
      "North Sumatera",
      "Central Sumatera",
      "South Sumatera",
      "North Sumatra",
      "Central Sumatra",
      "South Sumatra",
      "Sumatera",
      "Sumatra",
  ]:
    return "Sumatera"
  elif val in ["East Java", "Hartono Elektronika"]:
    return "East Java & Hartono"
  return val


def get_isp_branch(branch_value):
  if not branch_value or pd.isna(branch_value):
    return None
  val = str(branch_value).strip()
  if val in ["", "-", "nan", "None"]:
    return None
  val_lower = val.lower()
  if val_lower in [
      "north sumatera",
      "central sumatera",
      "south sumatera",
      "north sumatra",
      "central sumatra",
      "south sumatra",
      "sumatera",
  ]:
    return "Sumatera"
  elif val_lower in ["east java", "hartono elektronika"]:
    return "East Java & Hartono Elektronika"
  return val


# --- PROCESS BUTTON ---
if st.button("Process All Uploaded Reports", type="primary"):
  if not any([uploaded_tracker, uploaded_ach, uploaded_sellout, uploaded_isp]):
    st.warning("Please upload at least one master file before processing.")
  else:
    with st.spinner("Processing reports and building master package..."):
      master_zip_buffer = io.BytesIO()
      summary_logs = []

      with zipfile.ZipFile(
          master_zip_buffer, "w", zipfile.ZIP_DEFLATED
      ) as master_zf:

        # ==========================================
        # 1. TRACKER UPLOAD INVOICE PROCESSOR
        # ==========================================
        if uploaded_tracker is not None:
          try:
            file_bytes = uploaded_tracker.read()
            HEADER_ROW_IDX = 6
            DATA_START_ROW = 7
            TRACKER_SHEET = "Summary_WK"
            PERCENTAGE_COLS = {12, 13, 19, 20, 26, 27, 33, 34, 40, 41, 47, 48}

            df_vals = pd.read_excel(
                io.BytesIO(file_bytes),
                header=HEADER_ROW_IDX - 1,
                sheet_name=TRACKER_SHEET,
            )
            branch_col_name = next(
                (
                    c
                    for c in df_vals.columns
                    if "branch" in str(c).strip().lower()
                ),
                None,
            )

            if branch_col_name:
              df_vals["Target_Group"] = df_vals[branch_col_name].apply(
                  get_tracker_branch
              )
              valid_groups = df_vals["Target_Group"].dropna().unique()
              base_stem = Path(uploaded_tracker.name).stem

              wb_template = openpyxl.load_workbook(
                  io.BytesIO(file_bytes), data_only=False
              )
              ws_template = (
                  wb_template[TRACKER_SHEET]
                  if TRACKER_SHEET in wb_template.sheetnames
                  else wb_template.active
              )
              assert ws_template is not None

              max_r = ws_template.max_row
              if max_r >= DATA_START_ROW:
                ws_template.delete_rows(
                    DATA_START_ROW, max_r - DATA_START_ROW + 1
                )

              template_buffer = io.BytesIO()
              wb_template.save(template_buffer)
              template_bytes = template_buffer.getvalue()

              count = 0
              for group_name in valid_groups:
                group_df = df_vals[df_vals["Target_Group"] == group_name]
                if group_df.empty:
                  continue

                wb_branch = openpyxl.load_workbook(
                    io.BytesIO(template_bytes), data_only=False
                )
                ws_branch = (
                    wb_branch[TRACKER_SHEET]
                    if TRACKER_SHEET in wb_branch.sheetnames
                    else wb_branch.active
                )
                assert ws_branch is not None

                current_row = DATA_START_ROW
                for _, row in group_df.iterrows():
                  for col_idx, col_name in enumerate(
                      df_vals.columns[:-1], start=1
                  ):
                    val = row[col_name]
                    if pd.isna(val):
                      val = None
                    cell = ws_branch.cell(
                        row=current_row, column=col_idx, value=val
                    )
                    if col_idx in PERCENTAGE_COLS and val is not None:
                      cell.number_format = "0.0%"
                  current_row += 1

                safe_group = str(group_name).replace(" & ", "_").replace(
                    " ", "_"
                )
                fname = f"{base_stem}_{safe_group}_{target_date}.xlsx"
                buf = io.BytesIO()
                wb_branch.save(buf)
                master_zf.writestr(f"Tracker_Upload_Reports/{fname}", buf.getvalue())
                count += 1

              summary_logs.append(
                  f"Successfully generated {count} Tracker files."
              )
          except Exception as e:
            summary_logs.append(f"Tracker processing error: {e}")

        # ==========================================
        # 2. ACHIEVEMENT RATE PROCESSOR
        # ==========================================
        if uploaded_ach is not None:
          try:
            sheet_name = "All Branch"
            ach_bytes = uploaded_ach.read()
            wb_master = openpyxl.load_workbook(io.BytesIO(ach_bytes))

            if sheet_name in wb_master.sheetnames:
              ws_master = wb_master[sheet_name]
              region_col, user_col, ar_col = None, None, None

              for col in range(1, ws_master.max_column + 1):
                hval = ws_master.cell(row=4, column=col).value
                if hval == "REGION":
                  region_col = col
                elif hval == "USER NAME":
                  user_col = col
                elif hval == "AR% ALL SKU":
                  ar_col = col

              if region_col and user_col and ar_col:
                target_groups = set()
                for r in range(5, ws_master.max_row + 1):
                  r_val = ws_master.cell(row=r, column=region_col).value
                  u_val = ws_master.cell(row=r, column=user_col).value
                  if r_val is not None and str(u_val).strip() != "TBH":
                    target_groups.add(get_ach_region(r_val))

                count = 0
                for group_name in target_groups:
                  wb_b = openpyxl.load_workbook(
                      io.BytesIO(ach_bytes), data_only=False
                  )
                  wb_e = openpyxl.load_workbook(
                      io.BytesIO(ach_bytes), data_only=True
                  )

                  ws_b = wb_b[sheet_name]
                  ws_e = wb_e[sheet_name]
                  ws_b.title = str(group_name)[:31]

                  for r_idx in range(ws_b.max_row, 4, -1):
                    r_val = ws_b.cell(row=r_idx, column=region_col).value
                    u_val = ws_b.cell(row=r_idx, column=user_col).value
                    empty = all(
                        ws_b.cell(row=r_idx, column=c).value is None
                        for c in range(1, ws_b.max_column + 1)
                    )
                    r_group = (
                        get_ach_region(r_val) if r_val is not None else None
                    )
                    if (
                        empty
                        or r_group != group_name
                        or (u_val is not None and str(u_val).strip() == "TBH")
                    ):
                      ws_b.delete_rows(r_idx)
                      ws_e.delete_rows(r_idx)

                  max_col = ws_b.max_column
                  rows_data = []
                  for r_idx in range(5, ws_b.max_row + 1):
                    row_cells = [
                        ws_b.cell(row=r_idx, column=c)
                        for c in range(1, max_col + 1)
                    ]
                    eval_val = ws_e.cell(row=r_idx, column=ar_col).value
                    try:
                      sort_val = float(eval_val) if eval_val is not None else 0.0
                    except (ValueError, TypeError):
                      sort_val = 0.0
                    rows_data.append((sort_val, row_cells))

                  rows_data.sort(key=lambda x: x[0], reverse=True)
                  if ws_b.max_row >= 5:
                    ws_b.delete_rows(5, ws_b.max_row - 4 + 1)

                  target_r = 5
                  for _, row_cells in rows_data:
                    for c_idx, o_cell in enumerate(row_cells, start=1):
                      n_cell = ws_b.cell(row=target_r, column=c_idx)
                      n_cell.value = o_cell.value
                      if o_cell.has_style:
                        n_cell._style = o_cell._style
                    target_r += 1

                  for cur_r in range(5, ws_b.max_row + 1):
                    for c in range(1, ws_b.max_column + 1):
                      cell = ws_b.cell(row=cur_r, column=c)
                      if (
                          cell.value
                          and isinstance(cell.value, str)
                          and cell.value.startswith("=")
                      ):
                        cell.value = re.sub(
                            r"([A-Z]+)\d+",
                            lambda m: f"{m.group(1)}{cur_r}",
                            cell.value,
                        )

                  safe_group = str(group_name).replace(" & ", "_").replace(
                      " ", "_"
                  )
                  fname = f"Regional_Achievement_Rate_Report_{safe_group}_{target_date}.xlsx"
                  buf = io.BytesIO()
                  wb_b.save(buf)
                  master_zf.writestr(f"Achievement_Rate_Reports/{fname}", buf.getvalue())
                  count += 1

                summary_logs.append(
                    f"Successfully generated {count} Achievement Rate files."
                )
          except Exception as e:
            summary_logs.append(f"Achievement Rate processing error: {e}")

        # ==========================================
        # 3. SELLOUT REPORT PROCESSOR
        # ==========================================
        if uploaded_sellout is not None:
          try:
            sellout_bytes = uploaded_sellout.read()
            wb_master = openpyxl.load_workbook(
                io.BytesIO(sellout_bytes), data_only=False
            )
            ws_master = wb_master.active
            assert ws_master is not None
            max_col = ws_master.max_column

            header_row_idx, branch_col_idx = None, None
            for r in range(1, 15):
              for c in range(1, max_col + 1):
                val = ws_master.cell(row=r, column=c).value
                if val and "branch" in str(val).strip().lower():
                  header_row_idx = r
                  branch_col_idx = c
                  break
              if branch_col_idx:
                break

            if header_row_idx is not None and branch_col_idx is not None:
              branch_buckets = {}
              for r in range(header_row_idx + 1, ws_master.max_row + 1):
                if all(
                    ws_master.cell(row=r, column=c).value is None
                    for c in range(1, max_col + 1)
                ):
                  continue
                b_val = ws_master.cell(row=r, column=branch_col_idx).value
                if b_val is not None:
                  g_name = get_sellout_branch(b_val)
                  branch_buckets.setdefault(g_name, []).append(r)

              body_font = Font(
                  name="Calibri", size=10, bold=False, color="000000"
              )
              header_font = Font(
                  name="Calibri", size=10, bold=True, color="000000"
              )
              yellow_fill = PatternFill(
                  start_color="FFFF00", end_color="FFFF00", fill_type="solid"
              )
              green_fill = PatternFill(
                  start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
              )

              count = 0
              for group_name, row_indices in branch_buckets.items():
                if not row_indices:
                  continue
                wb_branch = openpyxl.Workbook()
                ws_branch = wb_branch.active
                assert ws_branch is not None
                ws_branch.title = str(group_name)[:31]

                for c in range(1, max_col + 1):
                  col_letter = openpyxl.utils.get_column_letter(c)
                  ws_branch.column_dimensions[col_letter].width = (
                      25.67 if c == max_col else 10.89
                  )

                for c in range(1, max_col + 1):
                  val = ws_master.cell(row=header_row_idx, column=c).value
                  cell = ws_branch.cell(row=header_row_idx, column=c, value=val)
                  cell.font = header_font
                  if c == max_col:
                    pass
                  elif c in [13, 29]:
                    cell.fill = green_fill
                  else:
                    cell.fill = yellow_fill

                start_data_row = header_row_idx + 1
                for r_offset, src_r in enumerate(row_indices):
                  cur_r = start_data_row + r_offset
                  for c in range(1, max_col + 1):
                    val = ws_master.cell(row=src_r, column=c).value
                    d_cell = ws_branch.cell(row=cur_r, column=c, value=val)
                    d_cell.font = body_font

                safe_group = str(group_name).replace(" & ", "_").replace(
                    " ", "_"
                )
                fname = f"Sellout_Report_{safe_group}_{target_date}.xlsx"
                buf = io.BytesIO()
                wb_branch.save(buf)
                master_zf.writestr(f"Sellout_Reports/{fname}", buf.getvalue())
                count += 1

              summary_logs.append(
                  f"Successfully generated {count} Sellout files."
              )
          except Exception as e:
            summary_logs.append(f"Sellout processing error: {e}")

        # ==========================================
        # 4. SUMMARY UPLOAD INVOICE / DATA ISP PROCESSOR
        # ==========================================
        if uploaded_isp is not None:
          try:
            df = pd.read_excel(
                uploaded_isp, sheet_name="DATA ISP", usecols="A:F"
            )
            df.columns = [str(c).strip() for c in df.columns]
            df["Target_Group"] = df["Branch"].apply(get_isp_branch)
            df_valid = df.dropna(subset=["Target_Group"]).copy()
            base_stem = Path(uploaded_isp.name).stem

            header_font = Font(
                name="Arial", size=10, bold=True, color="000000"
            )
            body_font = Font(
                name="Arial", size=10, bold=False, color="000000"
            )
            yellow_fill = PatternFill(
                start_color="FFFF00", end_color="FFFF00", fill_type="solid"
            )
            export_cols = [c for c in df.columns if c != "Target_Group"]

            count = 0
            for group_name, group_df in df_valid.groupby(
                "Target_Group", sort=False
            ):
              wb = openpyxl.Workbook()
              ws = wb.active
              assert ws is not None
              ws.title = "DATA ISP"

              for col_idx, col_name in enumerate(export_cols, start=1):
                cell = ws.cell(row=1, column=col_idx, value=col_name)
                cell.font = header_font
                cell.fill = yellow_fill

              for row_idx, row_vals in enumerate(
                  group_df[export_cols].itertuples(index=False, name=None),
                  start=2,
              ):
                for col_idx, val in enumerate(row_vals, start=1):
                  clean_val = None if pd.isna(val) else val
                  cell = ws.cell(row=row_idx, column=col_idx, value=clean_val)
                  cell.font = body_font

              for col_idx, col_name in enumerate(export_cols, start=1):
                col_letter = openpyxl.utils.get_column_letter(col_idx)
                max_len = max(
                    len(str(col_name)),
                    group_df[col_name].astype(str).map(len).max()
                    if not group_df.empty
                    else 0,
                )
                ws.column_dimensions[col_letter].width = max_len + 4

              safe_group = str(group_name).replace(" & ", "_").replace(
                  " ", "_"
              )
              fname = f"{base_stem}_{safe_group}_{target_date}.xlsx"
              buf = io.BytesIO()
              wb.save(buf)
              master_zf.writestr(f"Summary_Upload_Invoice_DATA_ISP/{fname}", buf.getvalue())
              count += 1

            summary_logs.append(
                f"Successfully generated {count} DATA ISP files."
            )
          except Exception as e:
            summary_logs.append(f"DATA ISP processing error: {e}")

      master_zip_buffer.seek(0)
      st.session_state.master_zip_bytes = master_zip_buffer.getvalue()
      st.session_state.master_zip_name = (
          f"All_ACER_Processed_Reports_{target_date}.zip"
      )
      st.session_state.processing_summary = summary_logs

# --- DISPLAY RESULTS & SINGLE MASTER DOWNLOAD BUTTON ---
if st.session_state.master_zip_bytes is not None:
  st.subheader("Processing Summary")
  for log in st.session_state.processing_summary:
    st.write(log)

  st.divider()

  st.subheader("Master Download")
  st.download_button(
      label="Download All Master Reports (ZIP)",
      data=st.session_state.master_zip_bytes,
      file_name=st.session_state.master_zip_name,
      mime="application/zip",
      type="primary",
  )

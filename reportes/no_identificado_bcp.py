from datetime import datetime
import io
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st


def clean_op(val):
  if pd.isna(val) or val is None:
    return ""
  val_str = str(val).strip().replace(".0", "")
  val_clean = re.sub(r"[^a-zA-Z0-9]", "", val_str)
  return val_clean.lstrip("0") if val_clean.lstrip("0") else val_clean


def format_op_display(val):
  if pd.isna(val) or val is None:
    return ""
  s = str(val).strip()
  return s[:-2] if s.endswith(".0") else s


def safe_float(val):
  if pd.isna(val) or val is None:
    return 0.0
  try:
    return float(str(val).replace(",", "").strip())
  except Exception:
    return 0.0


def smart_parse_date(val):
  if pd.isna(val) or val is None:
    return pd.NaT
  if isinstance(val, (datetime, pd.Timestamp)):
    return pd.to_datetime(val)
  s = str(val).strip()
  if re.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}", s):
    return pd.to_datetime(s, format="mixed", errors="coerce")
  return pd.to_datetime(s, dayfirst=True, errors="coerce")


def is_white_fill(cell):
  if not cell or not cell.fill:
    return True
  fill_type = str(cell.fill.fill_type or "").strip().lower()
  if fill_type in ["", "none"]:
    return True

  fg = cell.fill.fgColor or cell.fill.start_color
  if not fg:
    return True

  if fg.type == "theme":
    return fg.theme == 0 and abs(fg.tint or 0.0) < 0.01
  if fg.type == "rgb":
    rgb_val = str(fg.rgb or "").upper()
    return rgb_val in ["FFFFFFFF", "00000000", "FFFFFF", "000000", ""]
  if fg.type == "indexed":
    return fg.indexed in [64, 9, None]
  return False


def clean_comercio_nombre(raw_comercio, default_sheet_name=""):
  val = str(raw_comercio or "").strip().upper()
  if "MIRAFLORES" in val:
    return "Miraflores"
  elif "MOLINA" in val:
    return "La Molina"
  elif "LINK" in val or "Link" in default_sheet_name:
    return "Link"
  elif "POS" in default_sheet_name:
    return str(raw_comercio or "POS").strip()
  return str(raw_comercio or "").strip()


def classify_uploaded_files(uploaded_files):
  """Clasifica los archivos por su estructura interna y pestañas, sin depender del nombre."""
  bcp_file = None
  tarj_file = None
  pend_ant_file = None

  for f in uploaded_files:
    try:
      data = io.BytesIO(f.getvalue())
      wb = openpyxl.load_workbook(data, read_only=True, data_only=True)
      sheets = wb.sheetnames
      sheets_lower = [s.lower() for s in sheets]

      # 1. ¿Es el Reporte Anterior de Pendientes?
      if (
          any("soles" in s for s in sheets_lower)
          and any("dolar" in s for s in sheets_lower)
      ) or "tarjetas" in sheets_lower:
        pend_ant_file = f
        continue

      # 2. ¿Es el archivo de Pasarelas / Tarjetas?
      if any("culqi" in s or "mpago" in s for s in sheets_lower):
        tarj_file = f
        continue

      # 3. ¿Es el Extracto Bancario? (Verifica encabezados en las primeras 15 filas)
      ws = wb["Movimientos"] if "Movimientos" in sheets else wb[sheets[0]]
      found_bank_headers = False
      for row in ws.iter_rows(max_row=15, values_only=True):
        row_str = " ".join([str(v).lower() for v in row if v is not None])
        if (
            "fecha" in row_str
            and "monto" in row_str
            and ("operaci" in row_str or "observaci" in row_str)
        ):
          found_bank_headers = True
          break
      if found_bank_headers:
        bcp_file = f
    except Exception:
      continue

  return bcp_file, tarj_file, pend_ant_file


def render():
  st.subheader("Reporte Ejecutivo: Pendientes / No Identificados")
  st.caption(
      "Procesamiento directo desde Extracto Bancario, Reporte de Tarjetas y"
      " Reporte Anterior (Multi-empresa)."
  )

  uploaded_files = st.file_uploader(
      "Sube los archivos Excel (Extracto Bancario, Tarjetas y Reporte"
      " Anterior):",
      type=["xlsx"],
      accept_multiple_files=True,
      key="uploader_no_identificados",
  )

  if st.button("Generar Reporte de Pendientes", type="primary"):
    if not uploaded_files:
      st.error("Debes subir los archivos requeridos.")
      return

    bcp_file, tarj_file, pend_ant_file = classify_uploaded_files(uploaded_files)

    if not (bcp_file or tarj_file or pend_ant_file):
      st.error(
          "No se reconoció la estructura de ninguno de los archivos subidos."
      )
      return

    st.info(
        f"**Archivos detectados:**\n"
        f"- 🏦 **Extracto Bancario:** `{bcp_file.name if bcp_file else 'No cargado'}`\n"
        f"- 💳 **Reporte Tarjetas:** `{tarj_file.name if tarj_file else 'No cargado'}`\n"
        f"- 📂 **Reporte Anterior (Base):** `{pend_ant_file.name if pend_ant_file else 'No cargado (se iniciará desde cero)'}`"
    )

    with st.spinner("Procesando movimientos en blanco y consolidando histórico..."):
      # ------------------------------------------------------------------------
      # 1. PROCESAR EXTRACTO BANCARIO (SOLO EN BLANCO Y SIN OBSERVACIONES)
      # ------------------------------------------------------------------------
      unmatched_soles = []
      unmatched_dolares = []

      if bcp_file:
        bcp_bytes = io.BytesIO(bcp_file.getvalue())
        wb_b = openpyxl.load_workbook(bcp_bytes, data_only=True)
        ws_b = (
            wb_b["Movimientos"]
            if "Movimientos" in wb_b.sheetnames
            else wb_b.active
        )

        # Buscar fila de encabezados
        header_row = 1
        col_map = {}
        for r in range(1, 15):
          row_vals = [
              ws_b.cell(row=r, column=c).value
              for c in range(1, ws_b.max_column + 1)
          ]
          row_str = " ".join(
              [str(v).lower() for v in row_vals if v is not None]
          )
          if "fecha" in row_str and "monto" in row_str:
            header_row = r
            for c, val in enumerate(row_vals, start=1):
              if val is not None:
                v_l = str(val).strip().lower()
                if "fecha" in v_l

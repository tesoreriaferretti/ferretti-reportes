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
  if not cell or not cell.fill or not cell.fill.fill_type:
    return True
  fg = cell.fill.fgColor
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
                if "fecha" in v_l and "valuta" not in v_l and "f" not in col_map:
                  col_map["f"] = c
                elif "descrip" in v_l:
                  col_map["desc"] = c
                elif "monto" in v_l:
                  col_map["m"] = c
                elif "operaci" in v_l:
                  col_map["op"] = c
                elif "usuario" in v_l:
                  col_map["usr"] = c
                elif "moneda" in v_l:
                  col_map["mon"] = c
                elif "observaci" in v_l:
                  col_map["obs"] = c
            break

        for r in range(header_row + 1, ws_b.max_row + 1):
          f_val = ws_b.cell(row=r, column=col_map.get("f", 2)).value
          desc_val = ws_b.cell(row=r, column=col_map.get("desc", 4)).value
          m_val = ws_b.cell(row=r, column=col_map.get("m", 5)).value
          op_val = ws_b.cell(row=r, column=col_map.get("op", 7)).value
          usr_val = ws_b.cell(row=r, column=col_map.get("usr", 8)).value
          mon_val = ws_b.cell(row=r, column=col_map.get("mon", 10)).value
          obs_val = ws_b.cell(row=r, column=col_map.get("obs", 11)).value

          monto_num = safe_float(m_val)
          if monto_num <= 0:
            continue

          obs_str = str(obs_val).strip().lower() if obs_val is not None else ""
          if "egreso" in obs_str:
            continue

          # Validar celda estrictamente en blanco (sin color y sin observación)
          c_monto = ws_b.cell(row=r, column=col_map.get("m", 5))
          c_obs = ws_b.cell(row=r, column=col_map.get("obs", 11))

          if (
              is_white_fill(c_monto)
              and is_white_fill(c_obs)
              and obs_str in ["", "none", "nan"]
          ):
            op_cl = clean_op(op_val)
            if not op_cl:
              continue
            entry = {
                "Fecha": f_val,
                "Descripción operación": str(desc_val or "").strip(),
                "Monto": monto_num,
                "Nº operación": format_op_display(op_val),
                "Usuario": str(usr_val or "").strip(),
                "Detalle de la Operación - Rspta BCP": "",
                "RUC / DNI": "",
                "op_clean": op_cl,
            }
            if (
                "dolar" in str(mon_val).lower()
                or "usd" in str(mon_val).lower()
            ):
              unmatched_dolares.append(entry)
            else:
              unmatched_soles.append(entry)

      df_soles_nuevos = pd.DataFrame(unmatched_soles)
      df_dolares_nuevos = pd.DataFrame(unmatched_dolares)

      # ------------------------------------------------------------------------
      # 2. PUNTO DE PARTIDA: REPORTES ANTERIORES DE BANCOS
      # ------------------------------------------------------------------------
      def consolidar_desde_anterior_banco(df_nuevos, sheet_keywords, pend_file):
        df_hist = pd.DataFrame()
        if pend_file:
          try:
            wb_p = openpyxl.load_workbook(
                io.BytesIO(pend_file.getvalue()), data_only=True
            )
            target_sheet = next(
                (
                    s
                    for s in wb_p.sheetnames
                    if any(kw in s.lower() for kw in sheet_keywords)
                ),
                None,
            )
            if target_sheet:
              ws_p = wb_p[target_sheet]
              headers = {}
              header_r = 4
              for r in range(1, 10):
                vals = [
                    ws_p.cell(row=r, column=c).value
                    for c in range(1, ws_p.max_column + 1)
                ]
                if any(v and "operaci" in str(v).lower() for v in vals):
                  header_r = r
                  for c, val in enumerate(vals, start=1):
                    if val:
                      headers[str(val).strip()] = c
                  break

              col_f = headers.get("Fecha")
              col_desc = headers.get("Descripción operación")
              col_m = headers.get("Monto")
              col_op = headers.get("Nº operación")
              col_usr = headers.get("Usuario")
              col_det = headers.get("Detalle de la Operación - Rspta BCP")
              col_doc = headers.get("RUC / DNI")

              hist_rows = []
              for r in range(header_r + 1, ws_p.max_row + 1):
                m_val = ws_p.cell(row=r, column=col_m).value if col_m else None
                op_val = (
                    ws_p.cell(row=r, column=col_op).value if col_op else None
                )
                if (
                    m_val is not None
                    and str(m_val).strip() not in ["", "None", "Monto"]
                ):
                  hist_rows.append({
                      "Fecha": (
                          ws_p.cell(row=r, column=col_f).value if col_f else ""
                      ),
                      "Descripción operación": str(
                          ws_p.cell(row=r, column=col_desc).value or ""
                      ),
                      "Monto": safe_float(m_val),
                      "Nº operación": format_op_display(op_val),
                      "Usuario": (
                          str(ws_p.cell(row=r, column=col_usr).value or "")
                          if col_usr
                          else ""
                      ),
                      "Detalle de la Operación - Rspta BCP": (
                          str(ws_p.cell(row=r, column=col_det).value or "")
                          if col_det
                          else ""
                      ),
                      "RUC / DNI": (
                          str(ws_p.cell(row=r, column=col_doc).value or "")
                          if col_doc
                          else ""
                      ),
                      "op_clean": clean_op(op_val),
                  })
              df_hist = pd.DataFrame(hist_rows)
          except Exception as e:
            st.warning(f"Aviso leyendo histórico {sheet_keywords}: {e}")

        if df_hist.empty:
          return (
              df_nuevos.drop_duplicates(subset=["op_clean"])
              if not df_nuevos.empty
              else df_nuevos
          )

        if df_nuevos.empty:
          return df_hist.drop_duplicates(subset=["op_clean"])

        ops_historicas = set(df_hist["op_clean"])
        nuevos_filtrados = df_nuevos[
            ~df_nuevos["op_clean"].isin(ops_historicas)
        ].copy()
        res = pd.concat([df_hist, nuevos_filtrados], ignore_index=True)
        return res.drop_duplicates(subset=["op_clean"], keep="first")

      soles_final = consolidar_desde_anterior_banco(
          df_soles_nuevos, ["soles"], pend_ant_file
      )
      dolares_final = consolidar_desde_anterior_banco(
          df_dolares_nuevos, ["dolar"], pend_ant_file
      )

      # ------------------------------------------------------------------------
      # 3. PROCESAR REPORTE DE TARJETAS (SOLO EN BLANCO Y SIN PEDIDO/COMPROBANTE)
      # ------------------------------------------------------------------------
      tarjetas_blanco_list = []
      if tarj_file:
        wb_tarj = openpyxl.load_workbook(
            io.BytesIO(tarj_file.getvalue()), data_only=True
        )
        for s in wb_tarj.sheetnames:
          if "culqi" not in s.lower():
            continue
          ws_t = wb_tarj[s]
          header_r = 4
          headers = {}
          for r in range(1, 10):
            vals = [
                ws_t.cell(row=r, column=c).value
                for c in range(1, ws_t.max_column + 1)
            ]
            if any(v and "transaccion" in str(v).lower() for v in vals):
              header_r = r
              headers = {
                  str(v).strip(): c for c, v in enumerate(vals, start=1) if v
              }
              break

          col_emp = headers.get("Empresa")
          col_com = headers.get("Comercio")
          col_id = headers.get("ID Transaccion")
          col_est = headers.get("Estado")
          col_monto = headers.get("Venta Final")
          col_fecha = headers.get("Fecha de la transaccion")
          col_ped = headers.get("Nro. Pedido")
          col_comp = headers.get("Comprobante")
          col_cli = (
              headers.get("Nombre tarjetahabiente")
              or headers.get("Nombre y Apellido")
              or headers.get("Cliente")
          )
          if not col_cli:
            for h, c in headers.items():
              if any(k in h.lower() for k in ["tarjetahabiente", "nombre"]):
                col_cli = c
                break

          moneda_std = (
              "Dolares"
              if ("ME" in s.upper() or "USD" in str(s).upper())
              else "Soles"
          )

          for r in range(header_r + 1, ws_t.max_row + 1):
            est_val = (
                str(ws_t.cell(row=r, column=col_est).value).strip().lower()
                if col_est
                else ""
            )
            if est_val in ["aprobada", "abonada"]:
              # Candado 1: Descartar si ya tiene Nro. Pedido o Comprobante
              val_ped = (
                  str(ws_t.cell(row=r, column=col_ped).value or "").strip()
                  if col_ped
                  else ""
              )
              val_comp = (
                  str(ws_t.cell(row=r, column=col_comp).value or "").strip()
                  if col_comp
                  else ""
              )
              if val_ped not in ["", "None", "-"] or val_comp not in [
                  "",
                  "None",
                  "-",
              ]:
                continue

              # Candado 2: Verificar que las celdas clave estén estrictamente en blanco
              c_id_venta = ws_t.cell(row=r, column=4)
              c_ref = ws_t.cell(row=r, column=col_id) if col_id else c_id_venta
              c_est = ws_t.cell(row=r, column=col_est)
              c_comp = (
                  ws_t.cell(row=r, column=col_comp) if col_comp else c_id_venta
              )

              if (
                  is_white_fill(c_id_venta)
                  and is_white_fill(c_ref)
                  and is_white_fill(c_est)
                  and is_white_fill(c_comp)
              ):
                raw_id = (
                    ws_t.cell(row=r, column=col_id).value if col_id else ""
                )
                op_cl = clean_op(raw_id)
                if not op_cl:
                  continue

                val_monto = (
                    ws_t.cell(row=r, column=col_monto).value
                    if col_monto
                    else 0.0
                )
                val_fecha = (
                    ws_t.cell(row=r, column=col_fecha).value
                    if col_fecha
                    else ""
                )
                val_cli = (
                    ws_t.cell(row=r, column=col_cli).value if col_cli else ""
                )
                raw_comercio = ws_t.cell(row=r, column=col_com or 2).value
                comercio_final = clean_comercio_nombre(
                    raw_comercio, default_sheet_name=s
                )

                ruc_val = "20603632479"
                if col_emp:
                  emp_str = str(ws_t.cell(row=r, column=col_emp).value or "")
                  ruc_match = re.search(r"\b(20\d{9}|10\d{9})\b", emp_str)
                  if ruc_match:
                    ruc_val = ruc_match.group(1)

                tarjetas_blanco_list.append({
                    "RUC": ruc_val,
                    "Cod. Comercio": comercio_final,
                    "Moneda": moneda_std,
                    "Fecha operación": val_fecha,
                    "ID Operación": format_op_display(raw_id),
                    "Monto": safe_float(val_monto),
                    "Cliente": str(val_cli or "").strip(),
                    "op_clean": op_cl,
                })

      df_tarj_nuevas = pd.DataFrame(tarjetas_blanco_list)

      # ------------------------------------------------------------------------
      # 4. PUNTO DE PARTIDA: REPORTE ANTERIOR DE TARJETAS
      # ------------------------------------------------------------------------
      def consolidar_desde_anterior_tarjetas(df_nuevas, pend_file):
        df_hist = pd.DataFrame()
        if pend_file:
          try:
            wb_p = openpyxl.load_workbook(
                io.BytesIO(pend_file.getvalue()), data_only=True
            )
            target_sheet = next(
                (s for s in wb_p.sheetnames if "tarjeta" in s.lower()), None
            )
            if target_sheet:
              ws_p = wb_p[target_sheet]
              headers = {}
              header_r = 4
              for r in range(1, 10):
                vals = [
                    ws_p.cell(row=r, column=c).value
                    for c in range(1, ws_p.max_column + 1)
                ]
                if any(v and "id operaci" in str(v).lower() for v in vals):
                  header_r = r
                  headers = {
                      str(v).strip(): c
                      for c, v in enumerate(vals, start=1)
                      if v
                  }
                  break

              col_ruc = headers.get("RUC")
              col_com = headers.get("Cod. Comercio")
              col_mon = headers.get("Moneda")
              col_f = headers.get("Fecha operación")
              col_id = headers.get("ID Operación")
              col_m = headers.get("Monto")
              col_cli = headers.get("Cliente")

              if col_id and col_m:
                hist_rows = []
                for r in range(header_r + 1, ws_p.max_row + 1):
                  m_val = ws_p.cell(row=r, column=col_m).value
                  id_val = ws_p.cell(row=r, column=col_id).value
                  if (
                      m_val is not None
                      and str(m_val).strip() not in ["", "None", "Monto"]
                  ):
                    raw_com = (
                        ws_p.cell(row=r, column=col_com).value
                        if col_com
                        else ""
                    )
                    hist_rows.append({
                        "RUC": (
                            str(
                                ws_p.cell(row=r, column=col_ruc).value
                                or "20603632479"
                            ).strip()
                            if col_ruc
                            else "20603632479"
                        ),
                        "Cod. Comercio": clean_comercio_nombre(raw_com),
                        "Moneda": (
                            str(
                                ws_p.cell(row=r, column=col_mon).value or ""
                            ).strip()
                            if col_mon
                            else ""
                        ),
                        "Fecha operación": (
                            ws_p.cell(row=r, column=col_f).value if col_f else ""
                        ),
                        "ID Operación": format_op_display(id_val),
                        "Monto": safe_float(m_val),
                        "Cliente": (
                            str(
                                ws_p.cell(row=r, column=col_cli).value or ""
                            ).strip()
                            if col_cli
                            else ""
                        ),
                        "op_clean": clean_op(id_val),
                    })
                df_hist = pd.DataFrame(hist_rows)
          except Exception as e:
            st.warning(f"Aviso leyendo histórico tarjetas: {e}")

        if df_hist.empty:
          return (
              df_nuevas.drop_duplicates(subset=["op_clean"])
              if not df_nuevas.empty
              else df_nuevas
          )

        if df_nuevas.empty:
          return df_hist.drop_duplicates(subset=["op_clean"])

        ops_historicas = set(df_hist["op_clean"])
        nuevas_filtradas = df_nuevas[
            ~df_nuevas["op_clean"].isin(ops_historicas)
        ].copy()
        res = pd.concat([df_hist, nuevas_filtradas], ignore_index=True)
        return res.drop_duplicates(subset=["op_clean"], keep="first")

      df_tarjetas_final = consolidar_desde_anterior_tarjetas(
          df_tarj_nuevas, pend_ant_file
      )

      # ------------------------------------------------------------------------
      # 5. CONSTRUCCIÓN DE EXCEL CON ESTÉTICA POR AÑO Y MES
      # ------------------------------------------------------------------------
      wb_out = openpyxl.Workbook()
      wb_out.remove(wb_out.active)

      navy_fill = PatternFill(
          start_color="000080", end_color="000080", fill_type="solid"
      )
      header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
      title_font = Font(name="Calibri", size=13, bold=True, color="000000")

      fill_anio_anterior = PatternFill(
          start_color="E8EEF5", end_color="E8EEF5", fill_type="solid"
      )
      font_anio_anterior = Font(name="Calibri", size=10, color="334155")

      fill_mes_par = PatternFill(
          start_color="F8FAFC", end_color="F8FAFC", fill_type="solid"
      )
      fill_mes_impar = PatternFill(
          start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"
      )
      font_anio_actual = Font(name="Calibri", size=10, color="000000")

      thin_gray = Side(style="thin", color="E2E8F0")
      med_navy = Side(style="medium", color="1E3A8A")
      thin_accent = Side(style="thin", color="64748B")

      anio_actual = datetime.now().year

      def apply_row_aesthetics(ws, r_idx, col_start, col_end, dt_val, prev_dt_val):
        is_prev_year = pd.notna(dt_val) and dt_val.year < anio_actual
        prev_was_curr_year = (
            pd.notna(prev_dt_val) and prev_dt_val.year >= anio_actual
        )

        month_changed = (
            pd.notna(dt_val)
            and pd.notna(prev_dt_val)
            and (
                dt_val.year != prev_dt_val.year
                or dt_val.month != prev_dt_val.month
            )
        )
        year_boundary = is_prev_year and prev_was_curr_year

        if is_prev_year:
          row_fill = fill_anio_anterior
          row_font = font_anio_anterior
        else:
          m_num = dt_val.month if pd.notna(dt_val) else 0
          row_fill = fill_mes_par if (m_num % 2 == 0) else fill_mes_impar
          row_font = font_anio_actual

        if year_boundary:
          top_side = med_navy
        elif month_changed:
          top_side = thin_accent
        else:
          top_side = thin_gray

        cell_border = Border(
            left=thin_gray, right=thin_gray, top=top_side, bottom=thin_gray
        )

        for c in range(col_start, col_end + 1):
          cell = ws.cell(row=r_idx, column=c)
          cell.fill = row_fill
          cell.font = row_font
          cell.border = cell_border

      def build_bank_sheet(wb, title_sheet, main_title, df_data):
        ws = wb.create_sheet(title=title_sheet)
        ws.views.sheetView[0].showGridLines = True
        ws.cell(row=2, column=2, value=main_title).font = title_font

        headers = [
            "Fecha",
            "Descripción operación",
            "Monto",
            "Nº operación",
            "Usuario",
            "Detalle de la Operación - Rspta BCP",
            "RUC / DNI",
        ]
        for c_idx, h in enumerate(headers, start=2):
          cell = ws.cell(row=4, column=c_idx, value=h)
          cell.fill = navy_fill
          cell.font = header_font
          cell.alignment = Alignment(horizontal="center", vertical="center")

        if df_data.empty:
          return

        df_sorted = df_data.copy()
        df_sorted["Fecha_sort"] = df_sorted["Fecha"].apply(smart_parse_date)
        df_sorted = df_sorted.sort_values(by="Fecha_sort", ascending=False)

        r_idx = 5
        prev_dt = None
        for _, row in df_sorted.iterrows():
          dt_curr = row["Fecha_sort"]
          f_val = (
              dt_curr.strftime("%Y-%m-%d")
              if pd.notna(dt_curr)
              else str(row.get("Fecha", ""))[:10]
          )
          ws.cell(row=r_idx, column=2, value=f_val).alignment = Alignment(
              horizontal="center"
          )
          ws.cell(
              row=r_idx, column=3, value=str(row.get("Descripción operación", ""))
          )

          m_cell = ws.cell(
              row=r_idx, column=4, value=safe_float(row.get("Monto", 0))
          )
          m_cell.number_format = "#,##0.00"
          m_cell.alignment = Alignment(horizontal="right")

          c_op = ws.cell(
              row=r_idx, column=5, value=str(row.get("Nº operación", ""))
          )
          c_op.number_format = "@"
          c_op.alignment = Alignment(horizontal="center")

          ws.cell(
              row=r_idx, column=6, value=str(row.get("Usuario", ""))
          ).alignment = Alignment(horizontal="center")
          ws.cell(
              row=r_idx,
              column=7,
              value=str(row.get("Detalle de la Operación - Rspta BCP", "")),
          )
          ws.cell(
              row=r_idx, column=8, value=str(row.get("RUC / DNI", ""))
          ).alignment = Alignment(horizontal="center")

          apply_row_aesthetics(ws, r_idx, 2, 8, dt_curr, prev_dt)
          prev_dt = dt_curr
          r_idx += 1

        ws.column_dimensions["A"].width = 3.0
        widths = {
            "B": 14,
            "C": 28,
            "D": 14,
            "E": 16,
            "F": 12,
            "G": 38,
            "H": 18,
        }
        for col_l, w in widths.items():
          ws.column_dimensions[col_l].width = w

      build_bank_sheet(
          wb_out,
          "FP Soles",
          "DEPOSITOS NO IDENTIFICADOS - SOLES",
          soles_final,
      )
      build_bank_sheet(
          wb_out,
          "FP Dolares",
          "DEPOSITOS NO IDENTIFICADOS - DOLARES",
          dolares_final,
      )

      if not df_tarjetas_final.empty:
        ws_t = wb_out.create_sheet(title="TARJETAS")
        ws_t.views.sheetView[0].showGridLines = True
        ws_t.cell(
            row=2, column=2, value="TARJETAS NO IDENTIFICADOS"
        ).font = title_font

        headers_t = [
            "RUC",
            "Cod. Comercio",
            "Moneda",
            "Fecha operación",
            "ID Operación",
            "Monto",
            "Cliente",
        ]
        for c_idx, h in enumerate(headers_t, start=2):
          cell = ws_t.cell(row=4, column=c_idx, value=h)
          cell.fill = navy_fill
          cell.font = header_font
          cell.alignment = Alignment(horizontal="center", vertical="center")

        df_t_sorted = df_tarjetas_final.copy()
        df_t_sorted["Fecha_sort"] = df_t_sorted["Fecha operación"].apply(
            smart_parse_date
        )
        df_t_sorted = df_t_sorted.sort_values(by="Fecha_sort", ascending=False)

        r_idx = 5
        prev_dt = None
        for _, row in df_t_sorted.iterrows():
          dt_curr = row["Fecha_sort"]
          ws_t.cell(
              row=r_idx, column=2, value=str(row.get("RUC", "20603632479"))
          ).alignment = Alignment(horizontal="center")
          ws_t.cell(
              row=r_idx, column=3, value=str(row.get("Cod. Comercio", ""))
          ).alignment = Alignment(horizontal="center")
          ws_t.cell(
              row=r_idx, column=4, value=str(row.get("Moneda", ""))
          ).alignment = Alignment(horizontal="center")

          f_op = (
              dt_curr.strftime("%Y-%m-%d")
              if pd.notna(dt_curr)
              else str(row.get("Fecha operación", ""))[:10]
          )
          ws_t.cell(row=r_idx, column=5, value=f_op).alignment = Alignment(
              horizontal="center"
          )

          c_op_t = ws_t.cell(
              row=r_idx, column=6, value=str(row.get("ID Operación", ""))
          )
          c_op_t.number_format = "@"
          c_op_t.alignment = Alignment(horizontal="center")

          m_cell = ws_t.cell(
              row=r_idx, column=7, value=safe_float(row.get("Monto", 0))
          )
          m_cell.number_format = "#,##0.00"
          m_cell.alignment = Alignment(horizontal="right")

          ws_t.cell(row=r_idx, column=8, value=str(row.get("Cliente", "")))

          apply_row_aesthetics(ws_t, r_idx, 2, 8, dt_curr, prev_dt)
          prev_dt = dt_curr
          r_idx += 1

        ws_t.column_dimensions["A"].width = 3.0
        widths_t = {
            "B": 16,
            "C": 15,
            "D": 12,
            "E": 16,
            "F": 22,
            "G": 14,
            "H": 35,
        }
        for col_l, w in widths_t.items():
          ws_t.column_dimensions[col_l].width = w

      output = io.BytesIO()
      wb_out.save(output)
      output.seek(0)

      filename = f"Pendientes al {datetime.now().strftime('%d%m%Y')}.xlsx"
      st.success(
          f"✅ Reporte generado con éxito:\n"
          f"- **Soles:** {len(soles_final)} registros\n"
          f"- **Dólares:** {len(dolares_final)} registros\n"
          f"- **Tarjetas:** {len(df_tarjetas_final)} registros"
      )
      st.download_button(
          label=f"📥 Descargar '{filename}'",
          data=output,
          file_name=filename,
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      )

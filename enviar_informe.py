import io
import os
import json
import smtplib
import unicodedata
from email.message import EmailMessage
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from fpdf import FPDF


def limpiar_txt(t) -> str:
    """Convierte texto a latin-1 de forma segura para las fuentes estándar de FPDF."""
    return str(t).encode("latin-1", "replace").decode("latin-1")


def _normalizar_nombre(texto: str) -> str:
    s = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode("ascii")
    return " ".join(s.lower().strip().split())


def _a_numero(serie: pd.Series) -> pd.Series:
    """Convierte cadenas numéricas con formato español o inglés a float."""
    limpio = (
        serie.astype(str)
        .str.replace("\u20ac", "", regex=False)
        .str.replace("€", "", regex=False)
        .str.strip()
    )
    ambos = limpio.str.contains(r"\.", regex=True) & limpio.str.contains(",", regex=False)
    limpio = limpio.where(~ambos, limpio.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    solo_coma = (~ambos) & limpio.str.contains(",", regex=False)
    limpio = limpio.where(~solo_coma, limpio.str.replace(",", ".", regex=False))
    extraido = limpio.str.extract(r"(-?\d+(?:\.\d+)?)")[0]
    return pd.to_numeric(extraido, errors="coerce")


def _buscar_columna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    mapa = {_normalizar_nombre(c): c for c in df.columns}
    for cand in candidatos:
        norm = _normalizar_nombre(cand)
        if norm in mapa:
            return mapa[norm]
    for cand in candidatos:
        norm = _normalizar_nombre(cand)
        for col_norm, col_real in mapa.items():
            if norm in col_norm:
                return col_real
    return None


def _obtener_credenciales_y_cliente():
    raw_json = os.environ.get("GCP_SERVICE_ACCOUNT_JSON", "").strip()
    if not raw_json:
        raise ValueError("Falta el secreto GCP_SERVICE_ACCOUNT_JSON.")

    creds_dict = json.loads(raw_json)
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets.readonly",
        "https://www.googleapis.com/auth/drive.readonly",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return creds, gspread.authorize(creds)


def _leer_pestana_opcional(sh, nombre_env: str, candidatos: list[str]) -> tuple[pd.DataFrame, str | None]:
    """Busca una pestaña por variable de entorno o nombres candidatos."""
    pestanas_reales = {ws.title: ws for ws in sh.worksheets()}
    mapa_norm = {_normalizar_nombre(titulo): titulo for titulo in pestanas_reales}

    objetivos = []
    if os.environ.get(nombre_env, "").strip():
        objetivos.append(os.environ[nombre_env].strip())
    objetivos.extend(candidatos)

    titulo_encontrado = None
    for cand in objetivos:
        if cand in pestanas_reales:
            titulo_encontrado = cand
            break
        norm_cand = _normalizar_nombre(cand)
        if norm_cand in mapa_norm:
            titulo_encontrado = mapa_norm[norm_cand]
            break

    if not titulo_encontrado:
        return pd.DataFrame(), None

    ws = pestanas_reales[titulo_encontrado]
    registros = ws.get_all_records()
    df = pd.DataFrame(registros)
    if df.empty:
        return pd.DataFrame(), titulo_encontrado

    df.columns = [str(c).strip() for c in df.columns]
    return df, titulo_encontrado


def _leer_excel_desde_drive(
    creds,
    sheet_id: str,
    env_tab: str,
    candidatos_tab: list[str],
) -> tuple[pd.DataFrame, str | None]:
    """Descarga un archivo Office (.xlsx / .xls) desde Google Drive y lee su pestaña."""
    drive_service = build("drive", "v3", credentials=creds)
    meta = drive_service.files().get(fileId=sheet_id, fields="name").execute()
    nombre_archivo = meta.get("name", "Hoja externa")
    contenido = drive_service.files().get_media(fileId=sheet_id).execute()

    excel_file = io.BytesIO(contenido)
    xl = pd.ExcelFile(excel_file, engine="openpyxl")

    objetivos = []
    if os.environ.get(env_tab, "").strip():
        objetivos.append(os.environ[env_tab].strip())
    objetivos.extend(candidatos_tab)

    hoja_elegida = xl.sheet_names[0]
    mapa_hojas = {_normalizar_nombre(nombre): nombre for nombre in xl.sheet_names}
    encontrada = False

    for cand in objetivos:
        if cand in xl.sheet_names:
            hoja_elegida = cand
            encontrada = True
            break
        norm_cand = _normalizar_nombre(cand)
        if norm_cand in mapa_hojas:
            hoja_elegida = mapa_hojas[norm_cand]
            encontrada = True
            break

    if not encontrada:
        for nombre in xl.sheet_names:
            norm_n = _normalizar_nombre(nombre)
            if any(_normalizar_nombre(c) in norm_n for c in candidatos_tab):
                hoja_elegida = nombre
                break

    df = xl.parse(hoja_elegida)
    if not df.empty:
        df.columns = [str(c).strip() for c in df.columns]
    return df, f"{nombre_archivo} ({hoja_elegida})"


def _cargar_hoja_externa(
    creds,
    gc,
    env_id: str,
    env_tab: str,
    candidatos_tab: list[str],
    gid_fijo: int | None = None,
) -> tuple[pd.DataFrame, str | None]:
    """Abre una hoja externa por su secreto ID; si es un archivo Office, lo lee vía Drive API."""
    sheet_id = os.environ.get(env_id, "").strip()
    if not sheet_id:
        return pd.DataFrame(), None

    try:
        sh_ext = gc.open_by_key(sheet_id)
    except gspread.exceptions.APIError as exc:
        if "Office file" in str(exc) or "not supported for this document" in str(exc):
            return _leer_excel_desde_drive(creds, sheet_id, env_tab, candidatos_tab)
        raise

    if gid_fijo is not None:
        try:
            ws = sh_ext.get_worksheet_by_id(gid_fijo)
            df = pd.DataFrame(ws.get_all_records())
            if not df.empty:
                df.columns = [str(c).strip() for c in df.columns]
            return df, ws.title
        except Exception:
            pass

    return _leer_pestana_opcional(sh_ext, env_tab, candidatos_tab)


def cargar_datos_visitas(gc) -> pd.DataFrame:
    sheet_id = os.environ.get("SHEET_ID_TECNICOS", "").strip()
    if not sheet_id:
        raise ValueError("Falta el secreto SHEET_ID_TECNICOS.")

    sh = gc.open_by_key(sheet_id)

    nombre_pestana = os.environ.get("SHEET_TAB_TECNICOS", "Registro visitas").strip()
    pestanas_disponibles = [ws.title for ws in sh.worksheets()]
    if nombre_pestana not in pestanas_disponibles:
        raise ValueError(
            f"No se encontró la pestaña '{nombre_pestana}'. Pestañas disponibles: {pestanas_disponibles}"
        )

    ws = sh.worksheet(nombre_pestana)
    registros = ws.get_all_records()
    df = pd.DataFrame(registros)
    if df.empty:
        raise ValueError(f"La pestaña '{nombre_pestana}' no contiene registros.")

    df.columns = [str(c).strip() for c in df.columns]
    if "Fecha" not in df.columns:
        raise KeyError(f"No existe la columna 'Fecha'. Columnas encontradas: {list(df.columns)}")

    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, errors="coerce")
    df = df.dropna(subset=["Fecha"]).copy()
    if df.empty:
        raise ValueError("No hay filas con fechas válidas en la columna 'Fecha'.")

    return df


def _resumir_produccion_semana(
    df_prod: pd.DataFrame | None,
    sem_actual: pd.Timestamp,
    fecha_fin_sem: pd.Timestamp,
    max_filas: int = 25,
) -> tuple[pd.DataFrame, str]:
    """
    Filtra Producción a la semana actual y devuelve únicamente por familia:
    Familia | Kg Conf. | Coste MO (€/kg)
    """
    if df_prod is None or df_prod.empty:
        return pd.DataFrame(), "Sin datos de producción"

    work = df_prod.copy()
    col_fecha = _buscar_columna(work, ["FECHA", "Fecha"])
    etiqueta_sem = f"Semana {sem_actual.strftime('%d/%m/%Y')} al {fecha_fin_sem.strftime('%d/%m/%Y')}"

    if col_fecha:
        fechas = pd.to_datetime(work[col_fecha], dayfirst=True, errors="coerce")
        work["_fecha_dt"] = fechas
        validas = work.dropna(subset=["_fecha_dt"]).copy()
        if not validas.empty:
            sem_prod = validas[(validas["_fecha_dt"] >= sem_actual) & (validas["_fecha_dt"] <= fecha_fin_sem)].copy()
            if sem_prod.empty:
                validas["_ini_sem"] = validas["_fecha_dt"].dt.to_period("W").apply(lambda r: r.start_time.normalize())
                ult_ini = validas["_ini_sem"].max()
                ult_fin = ult_ini + pd.Timedelta(days=6)
                sem_prod = validas[validas["_ini_sem"] == ult_ini].copy()
                etiqueta_sem = f"Última semana con datos: {ult_ini.strftime('%d/%m/%Y')} al {ult_fin.strftime('%d/%m/%Y')}"
            work = sem_prod

    col_familia = _buscar_columna(
        work,
        ["FAMILIA", "Familia de producto", "Familia producto", "GÉNERO", "Genero", "Cultivo"],
    )
    if not col_familia:
        col_familia = work.columns[0]

    work["_familia"] = work[col_familia].fillna("Sin especificar").astype(str).str.strip()
    work["_familia"] = work["_familia"].replace("", "Sin especificar")

    col_mo_total = _buscar_columna(work, ["TOTAL IMPORTES", "Total importes", "Coste MO Total", "Importe MO"])
    col_imp_base = _buscar_columna(work, ["TOTAL IMPORTE", "Total importe"])
    col_imp_extra = _buscar_columna(work, ["TOTAL IMPORTE EXTRA", "Total importe extra"])
    col_kg = _buscar_columna(
        work,
        ["TOTAL KG CONFECCIONADOS", "Total kg confeccionados", "Kg confeccionados", "KG MOVIDOS", "Kg movidos", "Kilos"],
    )

    if col_mo_total:
        work["_mo_real"] = _a_numero(work[col_mo_total]).fillna(0.0)
    else:
        base_num = _a_numero(work[col_imp_base]).fillna(0.0) if col_imp_base else 0.0
        extra_num = _a_numero(work[col_imp_extra]).fillna(0.0) if col_imp_extra else 0.0
        work["_mo_real"] = base_num + extra_num

    work["_kg"] = _a_numero(work[col_kg]).fillna(0.0) if col_kg else 0.0

    agregado = (
        work.groupby("_familia", as_index=False, dropna=False)
        .agg(
            Kg_Conf=("_kg", "sum"),
            Coste_MO=("_mo_real", "sum"),
        )
        .sort_values("Kg_Conf", ascending=False)
        .head(max_filas)
    )

    agregado["Coste MO (€/kg)"] = agregado.apply(
        lambda r: round(r["Coste_MO"] / r["Kg_Conf"], 3) if r["Kg_Conf"] > 0 else 0.0,
        axis=1,
    )

    total_kg = float(agregado["Kg_Conf"].sum())
    total_mo = float(agregado["Coste_MO"].sum())
    total_eur_kg = round(total_mo / total_kg, 3) if total_kg > 0 else 0.0

    salida = pd.DataFrame({
        "Familia": agregado["_familia"],
        "Kg Conf.": agregado["Kg_Conf"].round(1),
        "Coste MO (€/kg)": agregado["Coste MO (€/kg)"],
    })
    fila_total = pd.DataFrame([{
        "Familia": "TOTAL",
        "Kg Conf.": round(total_kg, 1),
        "Coste MO (€/kg)": total_eur_kg,
    }])
    salida = pd.concat([salida, fila_total], ignore_index=True)
    return salida, etiqueta_sem


def _resumir_previsiones_retraso(
    df_prev: pd.DataFrame | None,
    fecha_ref: pd.Timestamp,
    inicio_campana: pd.Timestamp,
    max_filas: int = 30,
) -> pd.DataFrame:
    """
    Calcula agricultores de la campaña actual con más de 7 días sin previsión.
    Si existe columna de fecha de registro/alta, la prioriza sobre Fecha_ (día de entrega).
    """
    if df_prev is None or df_prev.empty:
        return pd.DataFrame()

    work = df_prev.copy()
    col_agr = _buscar_columna(
        work,
        ["Nombre", "Agricultor", "Agricultor/a", "Productor", "Cliente", "Socio"],
    )
    col_fecha_reg = _buscar_columna(
        work,
        [
            "Fecha_Registro", "Fecha registro", "Fecha alta", "Fecha_Alta",
            "Fecha creacion", "Fecha creación", "Fecha prevision", "Fecha previsión",
        ],
    )
    col_fecha_entrega = _buscar_columna(
        work,
        ["Fecha_", "Fecha", "FECHA"],
    )

    col_fecha = col_fecha_reg or col_fecha_entrega
    if not col_agr or not col_fecha:
        return pd.DataFrame()

    work["_agricultor"] = work[col_agr].fillna("").astype(str).str.strip()
    work["_fecha_prev"] = pd.to_datetime(work[col_fecha], dayfirst=True, errors="coerce").dt.normalize()
    work = work[(work["_agricultor"] != "") & work["_fecha_prev"].notna()].copy()
    if work.empty:
        return pd.DataFrame()

    # Filtrar campaña actual
    col_campana = _buscar_columna(work, ["Campaña", "Campana", "CAMPANA"])
    if col_campana and work[col_campana].notna().any():
        ult_campana = (
            work.dropna(subset=[col_campana])
            .groupby(col_campana)["_fecha_prev"]
            .max()
            .sort_values(ascending=True)
            .index[-1]
        )
        work = work[work[col_campana] == ult_campana].copy()
    else:
        work = work[work["_fecha_prev"] >= inicio_campana].copy()

    if work.empty:
        return pd.DataFrame()

    ref_norm = fecha_ref.normalize()
    # Si usamos fecha de entrega (Fecha_), no tomar entregas futuras como días transcurridos
    if col_fecha_reg is None:
        work = work[work["_fecha_prev"] <= ref_norm].copy()
        if work.empty:
            return pd.DataFrame()

    ult = (
        work.groupby("_agricultor", as_index=False, dropna=False)
        .agg(Ultima_Prev=("_fecha_prev", "max"))
    )
    ult["Días sin previsión"] = (ref_norm - ult["Ultima_Prev"]).dt.days
    ult["Última previsión"] = ult["Ultima_Prev"].dt.strftime("%Y-%m-%d")

    return (
        ult[ult["Días sin previsión"] > 7][
            ["_agricultor", "Última previsión", "Días sin previsión"]
        ]
        .rename(columns={"_agricultor": "Agricultor"})
        .sort_values("Días sin previsión", ascending=False)
        .head(max_filas)
    )



def construir_pdf(
    df: pd.DataFrame,
    df_prod: pd.DataFrame | None = None,
    nombre_hoja_prod: str | None = None,
    df_prev: pd.DataFrame | None = None,
    nombre_hoja_prev: str | None = None,
) -> tuple[bytes, str, str]:
    df = df.copy()
    df["Inicio_Semana"] = df["Fecha"].dt.to_period("W").apply(lambda r: r.start_time.normalize())
    sem_actual = df["Inicio_Semana"].max()
    sem_anterior = sem_actual - pd.Timedelta(days=7)

    df_act = df[df["Inicio_Semana"] == sem_actual].copy()
    df_ant = df[df["Inicio_Semana"] == sem_anterior].copy()

    fecha_fin_sem = sem_actual + pd.Timedelta(days=6)
    periodo_txt = f"{sem_actual.strftime('%d/%m/%Y')} al {fecha_fin_sem.strftime('%d/%m/%Y')}"

    env_inicio_campana = os.environ.get("INICIO_CAMPANA", "").strip()
    if env_inicio_campana and pd.notna(pd.to_datetime(env_inicio_campana, errors="coerce")):
        inicio_campana = pd.to_datetime(env_inicio_campana).normalize()
    else:
        anio_campana = fecha_fin_sem.year if fecha_fin_sem.month >= 8 else fecha_fin_sem.year - 1
        inicio_campana = pd.Timestamp(year=anio_campana, month=8, day=1)

    campana_txt = f"Campaña desde {inicio_campana.strftime('%d/%m/%Y')}"

    tot_vis = len(df_act)
    diff_vis = tot_vis - len(df_ant)
    agr_unicos = df_act["Agricultor/a"].nunique() if "Agricultor/a" in df_act.columns else 0
    tec_activos = df_act["Técnico/a"].nunique() if "Técnico/a" in df_act.columns else 0

    if "Técnico/a" in df_act.columns and not df_act.empty:
        agg_tec = {"Visitas": ("Fecha", "count")}
        if "Agricultor/a" in df_act.columns:
            agg_tec["Agricultores"] = ("Agricultor/a", "nunique")
        tab_tec = df_act.groupby("Técnico/a", as_index=False).agg(**agg_tec).sort_values("Visitas", ascending=False)
    else:
        tab_tec = pd.DataFrame()

    if "Género" in df_act.columns and not df_act.empty:
        tab_gen = (
            df_act.groupby("Género", as_index=False)
            .agg(Visitas=("Fecha", "count"))
            .sort_values("Visitas", ascending=False)
        )
    else:
        tab_gen = pd.DataFrame()

    if "Anotaciones" in df_act.columns and not df_act.empty:
        mask_precio = df_act["Anotaciones"].astype(str).str.contains("preci", case=False, na=False)
        cols_p = [c for c in ["Fecha", "Técnico/a", "Agricultor/a", "Anotaciones"] if c in df_act.columns]
        tab_precios = df_act[mask_precio][cols_p].copy()
        if "Fecha" in tab_precios.columns and not tab_precios.empty:
            tab_precios["Fecha"] = tab_precios["Fecha"].dt.strftime("%Y-%m-%d")
    else:
        tab_precios = pd.DataFrame()

    df_campana = df[(df["Fecha"] >= inicio_campana) & (df["Fecha"] <= fecha_fin_sem)].sort_values("Fecha")
    if "Agricultor/a" in df_campana.columns and not df_campana.empty:
        agg_ult = {"Ultima_Visita": ("Fecha", "max")}
        if "Técnico/a" in df_campana.columns:
            agg_ult["Tecnico"] = ("Técnico/a", lambda s: s.dropna().iloc[-1] if s.notna().any() else "-")
        ult_vis = df_campana.groupby("Agricultor/a", as_index=False).agg(**agg_ult)
        if "Tecnico" not in ult_vis.columns:
            ult_vis["Tecnico"] = "-"
        ult_vis["Días sin visita"] = (fecha_fin_sem - ult_vis["Ultima_Visita"]).dt.days
        ult_vis["Última visita"] = ult_vis["Ultima_Visita"].dt.strftime("%Y-%m-%d")
        tab_retraso = (
            ult_vis[ult_vis["Días sin visita"] > 30][
                ["Agricultor/a", "Tecnico", "Última visita", "Días sin visita"]
            ]
            .rename(columns={"Tecnico": "Técnico/a"})
            .sort_values("Días sin visita", ascending=False)
        )
    else:
        tab_retraso = pd.DataFrame()

    tab_prod, info_sem_prod = _resumir_produccion_semana(df_prod, sem_actual, fecha_fin_sem)
    tab_prev = _resumir_previsiones_retraso(df_prev, fecha_fin_sem, inicio_campana)

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    ancho_util = pdf.w - pdf.l_margin - pdf.r_margin

    def calcular_anchos(df_tab: pd.DataFrame, preferidos: list[float]) -> list[float]:
        n = len(df_tab.columns)
        if n == 0:
            return []
        if len(preferidos) == n and sum(preferidos) > 0:
            factor = ancho_util / sum(preferidos)
            return [w * factor for w in preferidos]
        return [ancho_util / n] * n

    def dibujar_tabla(
        titulo: str,
        df_tab: pd.DataFrame,
        preferidos: list[float],
        nota_vacia: str = "Sin registros en este apartado.",
        resaltar_ultima_fila: bool = False,
    ):
        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(0, 0, 0)
        pdf.cell(0, 7, limpiar_txt(titulo), ln=True)
        if df_tab.empty:
            pdf.set_font("Helvetica", "I", 9)
            pdf.cell(0, 6, limpiar_txt(nota_vacia), ln=True)
            pdf.ln(3)
            return

        anchos = calcular_anchos(df_tab, preferidos)

        pdf.set_font("Helvetica", "B", 8.5)
        pdf.set_fill_color(31, 41, 55)
        pdf.set_text_color(255, 255, 255)
        for col, w in zip(df_tab.columns, anchos):
            pdf.cell(w, 7, limpiar_txt(col)[:28], border=1, fill=True)
        pdf.ln()

        total_filas = len(df_tab)
        for idx, (_, row) in enumerate(df_tab.iterrows()):
            es_total = resaltar_ultima_fila and (idx == total_filas - 1)
            if es_total:
                pdf.set_font("Helvetica", "B", 8.5)
                pdf.set_fill_color(226, 232, 240)
            else:
                pdf.set_font("Helvetica", "", 8.5)
                pdf.set_fill_color(248, 250, 252) if idx % 2 == 1 else pdf.set_fill_color(255, 255, 255)
            pdf.set_text_color(0, 0, 0)
            for col, w in zip(df_tab.columns, anchos):
                max_chars = max(8, int(w / 2.2))
                val = limpiar_txt(row[col])[:max_chars]
                pdf.cell(w, 6.5, val, border=1, fill=True)
            pdf.ln()
        pdf.ln(4)

    pdf.add_page()
    pdf.set_font("Helvetica", "B", 15)
    pdf.cell(0, 9, limpiar_txt("INFORME EJECUTIVO SEMANAL"), ln=True)
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(90, 90, 90)
    pdf.cell(0, 6, limpiar_txt(f"Semana del {periodo_txt}  |  {campana_txt}"), ln=True)
    pdf.ln(4)

    pdf.set_text_color(0, 0, 0)
    pdf.set_fill_color(240, 244, 248)
    pdf.set_font("Helvetica", "B", 9.5)
    kpis = (
        f"Visitas: {tot_vis} ({diff_vis:+d} vs sem. ant.)  |  "
        f"Agricultores únicos: {agr_unicos}  |  "
        f"Técnicos activos: {tec_activos}"
    )
    pdf.cell(0, 10, limpiar_txt(kpis), border=1, ln=True, fill=True)
    pdf.ln(5)

    dibujar_tabla("1. Visitas por Técnico/a", tab_tec, [90, 45, 45])
    dibujar_tabla("2. Visitas por Cultivo / Género", tab_gen, [120, 60])
    dibujar_tabla("3. Menciones a Precios en la Semana", tab_precios, [25, 40, 45, 70])
    dibujar_tabla(
        f"4. Agricultores con > 30 días sin visita - {campana_txt} (Top 25)",
        tab_retraso.head(25),
        [65, 50, 32, 33],
    )

    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 9, limpiar_txt("PRODUCCIÓN Y PREVISIONES"), ln=True)
    pdf.ln(3)

    origen_prod = f" - {nombre_hoja_prod}" if nombre_hoja_prod else ""
    titulo_prod = f"5. Producción ({info_sem_prod}){origen_prod}"
    dibujar_tabla(
        titulo_prod,
        tab_prod,
        [80, 50, 50],
        nota_vacia="Hoja de producción no configurada o sin datos.",
        resaltar_ultima_fila=not tab_prod.empty,
    )

    origen_prev = f" - {nombre_hoja_prev}" if nombre_hoja_prev else ""
    titulo_prev = f"6. Agricultores con más de 7 días sin previsión - {campana_txt}{origen_prev}"
    dibujar_tabla(
        titulo_prev,
        tab_prev,
        [95, 42, 43],
        nota_vacia=f"No hay agricultores con más de 7 días sin previsión en {campana_txt.lower()}.",
    )

    cuerpo_mail = (
        f"Adjunto el informe semanal correspondiente a la semana del {periodo_txt} ({campana_txt}).\n\n"
        f"- Total visitas: {tot_vis} ({diff_vis:+d} vs semana anterior)\n"
        f"- Agricultores únicos visitados: {agr_unicos}\n"
        f"- Técnicos activos: {tec_activos}\n"
        f"- Menciones a precios en anotaciones: {len(tab_precios)}\n"
        f"- Agricultores con > 30 días sin visita ({campana_txt}): {len(tab_retraso)}\n"
        f"- Producción ({info_sem_prod}): {'Incluida' if not tab_prod.empty else 'Sin datos'}\n"
        f"- Agricultores con más de 7 días sin previsión ({campana_txt}): {len(tab_prev)}\n"
    )
    nombre_pdf = f"Informe_Semanal_{sem_actual.strftime('%Y_%m_%d')}.pdf"
    return bytes(pdf.output()), cuerpo_mail, nombre_pdf


def enviar_correo(pdf_bytes: bytes, cuerpo: str, nombre_pdf: str):
    remitente = os.environ["EMAIL_REMITENTE"].strip()
    password_app = os.environ["EMAIL_PASSWORD_APP"].strip()
    destinatarios = [d.strip() for d in os.environ["EMAIL_DESTINATARIOS"].split(",") if d.strip()]
    if not destinatarios:
        raise ValueError("EMAIL_DESTINATARIOS no contiene correos válidos.")

    msg = EmailMessage()
    msg["Subject"] = f"Informe Semanal - {nombre_pdf.replace('.pdf', '')}"
    msg["From"] = remitente
    msg["To"] = ", ".join(destinatarios)
    msg.set_content(cuerpo)
    msg.add_attachment(pdf_bytes, maintype="application", subtype="pdf", filename=nombre_pdf)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password_app)
        smtp.send_message(msg)


if __name__ == "__main__":
    creds_gcp, gc_client = _obtener_credenciales_y_cliente()
    df_visitas = cargar_datos_visitas(gc_client)

    df_prod, hoja_prod = _cargar_hoja_externa(
        creds_gcp,
        gc_client,
        "SHEET_ID_PRODUCCION",
        "SHEET_TAB_PRODUCCION",
        ["Producción", "Produccion", "Prod", "Registro", "Datos", "Hoja1"],
        gid_fijo=1803974226,
    )
    df_prev, hoja_prev = _cargar_hoja_externa(
        creds_gcp,
        gc_client,
        "SHEET_ID_PREVISIONES",
        "SHEET_TAB_PREVISIONES",
        ["Previsiones", "Prevision", "Estimaciones", "Datos"],
        gid_fijo=269665997,
    )

    pdf_data, texto_cuerpo, archivo_nombre = construir_pdf(
        df_visitas,
        df_prod=df_prod,
        nombre_hoja_prod=hoja_prod,
        df_prev=df_prev,
        nombre_hoja_prev=hoja_prev,
    )
    enviar_correo(pdf_data, texto_cuerpo, archivo_nombre)
    print(f"Informe '{archivo_nombre}' enviado correctamente.")

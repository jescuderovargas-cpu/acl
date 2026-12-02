import os
import json
import smtplib
from email.message import EmailMessage
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from fpdf import FPDF


def limpiar_txt(t) -> str:
    """Convierte texto a latin-1 de forma segura para las fuentes estándar de FPDF."""
    return str(t).encode("latin-1", "replace").decode("latin-1")


def cargar_datos_visitas() -> pd.DataFrame:
    raw_json = os.environ.get("GCP_SERVICE_ACCOUNT_JSON", "").strip()
    if not raw_json:
        raise ValueError("Falta el secreto GCP_SERVICE_ACCOUNT_JSON.")

    creds_dict = json.loads(raw_json)
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets.readonly",
        "https://www.googleapis.com/auth/drive.readonly",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    gc = gspread.authorize(creds)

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


def construir_pdf(df: pd.DataFrame) -> tuple[bytes, str, str]:
    df = df.copy()
    df["Inicio_Semana"] = df["Fecha"].dt.to_period("W").apply(lambda r: r.start_time.normalize())
    sem_actual = df["Inicio_Semana"].max()
    sem_anterior = sem_actual - pd.Timedelta(days=7)

    df_act = df[df["Inicio_Semana"] == sem_actual].copy()
    df_ant = df[df["Inicio_Semana"] == sem_anterior].copy()

    fecha_fin_sem = sem_actual + pd.Timedelta(days=6)
    periodo_txt = f"{sem_actual.strftime('%d/%m/%Y')} al {fecha_fin_sem.strftime('%d/%m/%Y')}"

    tot_vis = len(df_act)
    diff_vis = tot_vis - len(df_ant)
    agr_unicos = df_act["Agricultor/a"].nunique() if "Agricultor/a" in df_act.columns else 0
    tec_activos = df_act["Técnico/a"].nunique() if "Técnico/a" in df_act.columns else 0

    # 1. Desglose por Técnico/a
    if "Técnico/a" in df_act.columns and not df_act.empty:
        agg_tec = {"Visitas": ("Fecha", "count")}
        if "Agricultor/a" in df_act.columns:
            agg_tec["Agricultores"] = ("Agricultor/a", "nunique")
        tab_tec = df_act.groupby("Técnico/a", as_index=False).agg(**agg_tec).sort_values("Visitas", ascending=False)
    else:
        tab_tec = pd.DataFrame()

    # 2. Desglose por Cultivo / Género
    if "Género" in df_act.columns and not df_act.empty:
        tab_gen = (
            df_act.groupby("Género", as_index=False)
            .agg(Visitas=("Fecha", "count"))
            .sort_values("Visitas", ascending=False)
        )
    else:
        tab_gen = pd.DataFrame()

    # 3. Menciones a precios en la semana
    if "Anotaciones" in df_act.columns and not df_act.empty:
        mask_precio = df_act["Anotaciones"].astype(str).str.contains("preci", case=False, na=False)
        cols_p = [c for c in ["Fecha", "Técnico/a", "Agricultor/a", "Anotaciones"] if c in df_act.columns]
        tab_precios = df_act[mask_precio][cols_p].copy()
        if "Fecha" in tab_precios.columns and not tab_precios.empty:
            tab_precios["Fecha"] = tab_precios["Fecha"].dt.strftime("%Y-%m-%d")
    else:
        tab_precios = pd.DataFrame()
        

# Inicio de campaña actual (1 de agosto por defecto; sobrescribible con INICIO_CAMPANA=YYYY-MM-DD)
    env_inicio_campana = os.environ.get("INICIO_CAMPANA", "").strip()
    if env_inicio_campana and pd.notna(pd.to_datetime(env_inicio_campana, errors="coerce")):
        inicio_campana = pd.to_datetime(env_inicio_campana).normalize()
    else:
        anio_campana = fecha_fin_sem.year if fecha_fin_sem.month >= 8 else fecha_fin_sem.year - 1
        inicio_campana = pd.Timestamp(year=anio_campana, month=8, day=1)

    campana_txt = f"Campaña desde {inicio_campana.strftime('%d/%m/%Y')}"

    # 4. Agricultores con > 30 días sin visita en la campaña actual al cierre de la semana seleccionada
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

    # Maquetación del PDF
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 15)
    pdf.cell(0, 9, limpiar_txt("INFORME SEMANAL DE TÉCNICOS"), ln=True)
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

    def dibujar_tabla(titulo: str, df_tab: pd.DataFrame, anchos: list[int]):
        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(0, 0, 0)
        pdf.cell(0, 7, limpiar_txt(titulo), ln=True)
        if df_tab.empty:
            pdf.set_font("Helvetica", "I", 9)
            pdf.cell(0, 6, limpiar_txt("Sin registros en este apartado."), ln=True)
            pdf.ln(3)
            return

        pdf.set_font("Helvetica", "B", 9)
        pdf.set_fill_color(31, 41, 55)
        pdf.set_text_color(255, 255, 255)
        for col, w in zip(df_tab.columns, anchos):
            pdf.cell(w, 7, limpiar_txt(col), border=1, fill=True)
        pdf.ln()

        pdf.set_font("Helvetica", "", 8.5)
        pdf.set_text_color(0, 0, 0)
        for idx, (_, row) in enumerate(df_tab.iterrows()):
            pdf.set_fill_color(248, 250, 252) if idx % 2 == 1 else pdf.set_fill_color(255, 255, 255)
            for col, w in zip(df_tab.columns, anchos):
                val = limpiar_txt(row[col])[:45]
                pdf.cell(w, 6.5, val, border=1, fill=True)
            pdf.ln()
        pdf.ln(4)

    anchos_tec = [90, 45, 55][: len(tab_tec.columns)] if not tab_tec.empty else []
    dibujar_tabla("1. Visitas por Técnico/a", tab_tec, anchos_tec)
    dibujar_tabla("2. Visitas por Cultivo / Género", tab_gen, [120, 70])

    anchos_p = [25, 40, 45, 80][: len(tab_precios.columns)] if not tab_precios.empty else []
    dibujar_tabla("3. Menciones a Precios en la Semana", tab_precios, anchos_p)

    dibujar_tabla(
        f"4. Agricultores con > 30 días sin visita - {campana_txt} (Top 25)",
        tab_retraso.head(25),
        [65, 55, 35, 35],
    )

    cuerpo_mail = (
        f"Adjunto el informe semanal de técnicos correspondiente a la semana del {periodo_txt} ({campana_txt}).\n\n"
        f"- Total visitas: {tot_vis} ({diff_vis:+d} vs semana anterior)\n"
        f"- Agricultores únicos visitados: {agr_unicos}\n"
        f"- Técnicos activos: {tec_activos}\n"
        f"- Menciones a precios en anotaciones: {len(tab_precios)}\n"
        f"- Agricultores con > 30 días sin visita ({campana_txt}): {len(tab_retraso)}\n"
    )
    nombre_pdf = f"Informe_Tecnicos_{sem_actual.strftime('%Y_%m_%d')}.pdf"
    return bytes(pdf.output()), cuerpo_mail, nombre_pdf

def enviar_correo(pdf_bytes: bytes, cuerpo: str, nombre_pdf: str):
    remitente = os.environ["EMAIL_REMITENTE"].strip()
    password_app = os.environ["EMAIL_PASSWORD_APP"].strip()
    destinatarios = [d.strip() for d in os.environ["EMAIL_DESTINATARIOS"].split(",") if d.strip()]
    if not destinatarios:
        raise ValueError("EMAIL_DESTINATARIOS no contiene correos válidos.")

    msg = EmailMessage()
    msg["Subject"] = f"Informe Semanal de Técnicos - {nombre_pdf.replace('.pdf', '')}"
    msg["From"] = remitente
    msg["To"] = ", ".join(destinatarios)
    msg.set_content(cuerpo)
    msg.add_attachment(pdf_bytes, maintype="application", subtype="pdf", filename=nombre_pdf)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password_app)
        smtp.send_message(msg)


if __name__ == "__main__":
    df_visitas = cargar_datos_visitas()
    pdf_data, texto_cuerpo, archivo_nombre = construir_pdf(df_visitas)
    enviar_correo(pdf_data, texto_cuerpo, archivo_nombre)
    print(f"Informe '{archivo_nombre}' enviado correctamente.")

import os
import json
import smtplib
from email.message import EmailMessage
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from fpdf import FPDF


def limpiar_txt(t):
    return str(t).encode("latin-1", "replace").decode("latin-1")


def cargar_datos_visitas():
    creds_dict = json.loads(os.environ["GCP_SERVICE_ACCOUNT_JSON"])
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets.readonly",
        "https://www.googleapis.com/auth/drive.readonly",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    gc = gspread.authorize(creds)

    sheet_id = os.environ["SHEET_ID_TECNICOS"]
    ws = gc.open_by_key(sheet_id).worksheet("Registro visitas")
    data = ws.get_all_records()
    df = pd.DataFrame(data)

    # Normalización básica de columnas
    df.columns = [c.strip() for c in df.columns]
    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, errors="coerce")
    return df.dropna(subset=["Fecha"]).copy()


def construir_pdf(df: pd.DataFrame) -> tuple[bytes, str, str]:
    df["Inicio_Semana"] = df["Fecha"].dt.to_period("W").apply(lambda r: r.start_time.normalize())
    sem_actual = df["Inicio_Semana"].max()
    sem_anterior = sem_actual - pd.Timedelta(days=7)

    df_act = df[df["Inicio_Semana"] == sem_actual].copy()
    df_ant = df[df["Inicio_Semana"] == sem_anterior].copy()

    periodo_txt = f"{sem_actual.strftime('%d/%m/%Y')} al {(sem_actual + pd.Timedelta(days=6)).strftime('%d/%m/%Y')}"
    tot_vis = len(df_act)
    diff_vis = tot_vis - len(df_ant)
    agr_unicos = df_act["Agricultor/a"].nunique() if "Agricultor/a" in df_act.columns else 0
    tec_activos = df_act["Técnico/a"].nunique() if "Técnico/a" in df_act.columns else 0

    # Tablas
    tab_tec = (
        df_act.groupby("Técnico/a", as_index=False)
        .agg(Visitas=("Fecha", "count"), Agricultores=("Agricultor/a", "nunique"))
        .sort_values("Visitas", ascending=False)
        if "Técnico/a" in df_act.columns and not df_act.empty
        else pd.DataFrame()
    )

    tab_gen = (
        df_act.groupby("Género", as_index=False)
        .agg(Visitas=("Fecha", "count"))
        .sort_values("Visitas", ascending=False)
        if "Género" in df_act.columns and not df_act.empty
        else pd.DataFrame()
    )

    # Alertas > 30 días sin visita hasta cierre de semana
    fecha_corte = sem_actual + pd.Timedelta(days=6)
    df_hist = df[df["Fecha"] <= fecha_corte]
    ult_vis = df_hist.groupby("Agricultor/a", as_index=False).agg(
        Ultima_Visita=("Fecha", "max"),
        Tecnico=("Técnico/a", lambda s: s.dropna().iloc[-1] if s.notna().any() else "-"),
    )
    ult_vis["Días sin visita"] = (fecha_corte - ult_vis["Ultima_Visita"]).dt.days
    ult_vis["Última visita"] = ult_vis["Ultima_Visita"].dt.strftime("%Y-%m-%d")
    tab_retraso = (
        ult_vis[ult_vis["Días sin visita"] > 30][["Agricultor/a", "Tecnico", "Última visita", "Días sin visita"]]
        .rename(columns={"Tecnico": "Técnico/a"})
        .sort_values("Días sin visita", ascending=False)
    )

    # Maquetación PDF
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 15)
    pdf.cell(0, 9, limpiar_txt("INFORME SEMANAL DE TÉCNICOS"), ln=True)
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(90, 90, 90)
    pdf.cell(0, 6, limpiar_txt(f"Semana del {periodo_txt}"), ln=True)
    pdf.ln(4)

    pdf.set_text_color(0, 0, 0)
    pdf.set_fill_color(240, 244, 248)
    pdf.set_font("Helvetica", "B", 10)
    kpis = f"Visitas: {tot_vis} ({diff_vis:+d} vs sem. ant.)  |  Agricultores: {agr_unicos}  |  Técnicos: {tec_activos}"
    pdf.cell(0, 10, limpiar_txt(kpis), border=1, ln=True, fill=True)
    pdf.ln(5)

    def dibujar_tabla(titulo, df_tab, anchos):
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 7, limpiar_txt(titulo), ln=True)
        if df_tab.empty:
            pdf.set_font("Helvetica", "I", 9)
            pdf.cell(0, 6, limpiar_txt("Sin datos registrados."), ln=True)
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
                pdf.cell(w, 6.5, limpiar_txt(row[col])[:42], border=1, fill=True)
            pdf.ln()
        pdf.ln(4)

    dibujar_tabla("1. Visitas por Técnico/a", tab_tec, [90, 45, 55])
    dibujar_tabla("2. Visitas por Cultivo / Género", tab_gen, [120, 70])
    dibujar_tabla("3. Agricultores con > 30 días sin visita (Top 25)", tab_retraso.head(25), [65, 55, 35, 35])

    cuerpo_mail = (
        f"Adjunto el informe semanal de técnicos correspondiente a la semana del {periodo_txt}.\n\n"
        f"- Total visitas: {tot_vis} ({diff_vis:+d} vs semana anterior)\n"
        f"- Agricultores únicos visitados: {agr_unicos}\n"
        f"- Agricultores con > 30 días sin visita: {len(tab_retraso)}\n"
    )
    nombre_pdf = f"Informe_Tecnicos_{sem_actual.strftime('%Y_%m_%d')}.pdf"
    return bytes(pdf.output()), cuerpo_mail, nombre_pdf


def enviar_correo(pdf_bytes: bytes, cuerpo: str, nombre_pdf: str):
    remitente = os.environ["EMAIL_REMITENTE"]
    password_app = os.environ["EMAIL_PASSWORD_APP"]
    destinatarios = [d.strip() for d in os.environ["EMAIL_DESTINATARIOS"].split(",") if d.strip()]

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
    print("Informe enviado correctamente.")

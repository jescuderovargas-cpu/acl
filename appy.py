import io
import time
import os
import streamlit as st
import pandas as pd
import gspread
from gspread.exceptions import APIError
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload
from datetime import date
import json
import re
from google import genai

# ---------------------------------------------------------
# CONFIGURACIÓN DEL KANBAN (GOOGLE SHEETS + EXCEL INICIAL)
# ---------------------------------------------------------
COLUMNAS_KANBAN = [
    "ID",
    "TEMA / ACCIÓN",
    "DEPARTAMENTO",
    "RESPONSABLE",
    "FECHA COMPROMISO",
    "ESTADO",
    "INCIDENCIAS / OBSERVACIONES",
]

SCOPES_KANBAN = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",
]

# Cambia estos valores si usas otra hoja de Google Sheets o ruta local del Excel
SHEET_KANBAN_ID = "1jjsAzSUbsU42fmOGFzX6iGWug4UHGECIfv4ueo8T1uw"
PESTANA_KANBAN = "Tareas_Kanban"
EXCEL_KANBAN_INICIAL = "SEGUIMIENTO RESPONSABLES REINICIO TAREAS IMPORTANTES 10 12 2026.xlsx"


def _cliente_gspread_kanban(secreto_key: str = "gcp_service_account") -> gspread.Client:
    info = dict(st.secrets[secreto_key])
    creds = Credentials.from_service_account_info(info, scopes=SCOPES_KANBAN)
    return gspread.authorize(creds)


def cargar_tareas_kanban_excel(excel_source) -> pd.DataFrame:
    """Lee la hoja ACL ASI ACP y extrae la tabla de tareas a partir de la fila de cabecera 'ID'."""
    raw = pd.read_excel(excel_source, sheet_name="ACL ASI ACP", header=None)

    idx_header = raw.index[
        raw.apply(lambda r: r.astype(str).str.strip().eq("ID").any(), axis=1)
    ].tolist()
    if not idx_header:
        return pd.DataFrame(columns=COLUMNAS_KANBAN)

    h_row = idx_header[0]
    headers = [str(c).strip() if pd.notna(c) else f"Col_{i}" for i, c in enumerate(raw.iloc[h_row])]
    df = raw.iloc[h_row + 1 :].copy()
    df.columns = headers

    df["_id_num"] = pd.to_numeric(df["ID"], errors="coerce")
    df = df.dropna(subset=["_id_num"]).copy()
    df["ID"] = df["_id_num"].astype(int)

    for col in COLUMNAS_KANBAN:
        if col not in df.columns:
            df[col] = ""

    for col in ["TEMA / ACCIÓN", "DEPARTAMENTO", "RESPONSABLE", "ESTADO", "INCIDENCIAS / OBSERVACIONES"]:
        df[col] = df[col].fillna("").astype(str).str.strip()

    df["FECHA COMPROMISO"] = pd.to_datetime(df["FECHA COMPROMISO"], errors="coerce")
    df["ESTADO"] = df["ESTADO"].replace({
        "pendiente": "Pendiente",
        "en curso": "En curso",
        "terminado": "Terminado",
        "": "Pendiente",
    })
    return df[COLUMNAS_KANBAN].reset_index(drop=True)


def cargar_kanban_desde_sheet(
    sheet_id: str = SHEET_KANBAN_ID,
    pestana: str = PESTANA_KANBAN,
    fallback_excel_path: str | None = EXCEL_KANBAN_INICIAL,
    secreto_key: str = "gcp_service_account",
) -> pd.DataFrame:
    """Carga las tareas desde Google Sheets; si no existe la pestaña o está vacía, usa el Excel inicial."""
    try:
        gc = _cliente_gspread_kanban(secreto_key)
        sh = gc.open_by_key(sheet_id)
        ws = sh.worksheet(pestana)
        registros = ws.get_all_records()
        if registros:
            df = pd.DataFrame(registros)
            for col in COLUMNAS_KANBAN:
                if col not in df.columns:
                    df[col] = ""
            df["ID"] = pd.to_numeric(df["ID"], errors="coerce").fillna(0).astype(int)
            df["FECHA COMPROMISO"] = pd.to_datetime(df["FECHA COMPROMISO"], errors="coerce")
            for col in ["TEMA / ACCIÓN", "DEPARTAMENTO", "RESPONSABLE", "ESTADO", "INCIDENCIAS / OBSERVACIONES"]:
                df[col] = df[col].fillna("").astype(str).str.strip()
            df["ESTADO"] = df["ESTADO"].replace({"": "Pendiente"})
            return df[COLUMNAS_KANBAN].reset_index(drop=True)
    except gspread.WorksheetNotFound:
        pass
    except Exception as e:
        st.warning(f"No se pudo leer Google Sheets ({pestana}), intentando Excel inicial: {e}")

    if fallback_excel_path:
        try:
            return cargar_tareas_kanban_excel(fallback_excel_path)
        except Exception as e:
            st.error(f"No se pudo leer el Excel inicial '{fallback_excel_path}': {e}")

    return pd.DataFrame(columns=COLUMNAS_KANBAN)


def guardar_kanban_en_sheet(
    df_kanban: pd.DataFrame,
    sheet_id: str = SHEET_KANBAN_ID,
    pestana: str = PESTANA_KANBAN,
    secreto_key: str = "gcp_service_account",
) -> None:
    """Crea (si no existe) y sobrescribe la pestaña de tareas en Google Sheets."""
    gc = _cliente_gspread_kanban(secreto_key)
    sh = gc.open_by_key(sheet_id)
    try:
        ws = sh.worksheet(pestana)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=pestana, rows=200, cols=len(COLUMNAS_KANBAN))

    df_out = df_kanban.copy()
    for col in COLUMNAS_KANBAN:
        if col not in df_out.columns:
            df_out[col] = ""

    df_out["ID"] = pd.to_numeric(df_out["ID"], errors="coerce").fillna(0).astype(int)
    df_out["FECHA COMPROMISO"] = (
        pd.to_datetime(df_out["FECHA COMPROMISO"], errors="coerce")
        .dt.strftime("%Y-%m-%d")
        .fillna("")
    )
    for col in ["TEMA / ACCIÓN", "DEPARTAMENTO", "RESPONSABLE", "ESTADO", "INCIDENCIAS / OBSERVACIONES"]:
        df_out[col] = df_out[col].fillna("").astype(str)

    filas = [COLUMNAS_KANBAN] + df_out[COLUMNAS_KANBAN].values.tolist()
    ws.clear()
    ws.update(range_name="A1", values=filas)


def render_kanban_tareas(
    sheet_id: str = SHEET_KANBAN_ID,
    pestana: str = PESTANA_KANBAN,
    excel_inicial: str | None = EXCEL_KANBAN_INICIAL,
) -> None:
    """Renderiza el tablero Kanban completo con filtros, métricas, movimiento de estado y guardado."""
    if "kanban_df" not in st.session_state:
        st.session_state["kanban_df"] = cargar_kanban_desde_sheet(
            sheet_id=sheet_id,
            pestana=pestana,
            fallback_excel_path=excel_inicial,
        )

    df_k = st.session_state["kanban_df"].copy()

    col_t, col_save, col_reload = st.columns([4, 2, 1.5])
    with col_t:
        st.subheader("Tablero Kanban · Tareas y Seguimiento de Responsables")
    with col_save:
        if st.button(
            "💾 Guardar en Google Sheets",
            key="kb_guardar_gsheet",
            type="primary",
            use_container_width=True,
        ):
            try:
                guardar_kanban_en_sheet(df_k, sheet_id=sheet_id, pestana=pestana)
                st.success("Cambios guardados en Google Sheets.")
            except Exception as e:
                st.error(f"No se pudo guardar en Google Sheets: {e}")
    with col_reload:
        if st.button("🔄 Recargar", key="kb_recargar_gsheet", use_container_width=True):
            st.session_state["kanban_df"] = cargar_kanban_desde_sheet(
                sheet_id=sheet_id,
                pestana=pestana,
                fallback_excel_path=excel_inicial,
            )
            st.rerun()

    # Filtros superiores
    c_resp, c_dept, c_busq = st.columns([2, 2, 2])
    responsables = ["Todos"] + sorted(
        {r for val in df_k["RESPONSABLE"] for r in str(val).replace("/", " ").split() if len(r) > 2}
    )
    departamentos = ["Todos"] + sorted([d for d in df_k["DEPARTAMENTO"].unique() if d])

    with c_resp:
        resp_sel = st.selectbox("Responsable", responsables, key="kb_resp")
    with c_dept:
        dept_sel = st.selectbox("Departamento", departamentos, key="kb_dept")
    with c_busq:
        busq = st.text_input("Buscar tema u observación", key="kb_busq").strip().lower()

    mask = pd.Series(True, index=df_k.index)
    if resp_sel != "Todos":
        mask &= df_k["RESPONSABLE"].str.lower().str.contains(resp_sel.lower(), na=False)
    if dept_sel != "Todos":
        mask &= df_k["DEPARTAMENTO"] == dept_sel
    if busq:
        mask &= (
            df_k["TEMA / ACCIÓN"].str.lower().str.contains(busq, na=False)
            | df_k["INCIDENCIAS / OBSERVACIONES"].str.lower().str.contains(busq, na=False)
        )

    df_filt = df_k[mask].copy()
    hoy = pd.Timestamp(date.today())
    vencidas = df_filt[
        (df_filt["ESTADO"] != "Terminado")
        & (df_filt["FECHA COMPROMISO"].notna())
        & (df_filt["FECHA COMPROMISO"] < hoy)
    ]

    # Métricas rápidas
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Pendientes", int((df_filt["ESTADO"] == "Pendiente").sum()))
    m2.metric("En curso", int((df_filt["ESTADO"] == "En curso").sum()))
    m3.metric("Terminadas", int((df_filt["ESTADO"] == "Terminado").sum()))
    m4.metric("Vencidas (abiertas)", len(vencidas))

    # Columnas Kanban
    estados_col = ["Pendiente", "En curso", "Terminado"]
    cols_kb = st.columns(3)

    for col_ui, estado_col in zip(cols_kb, estados_col):
        sub = df_filt[df_filt["ESTADO"] == estado_col].sort_values(
            by=["FECHA COMPROMISO", "ID"], ascending=[True, True], na_position="last"
        )
        with col_ui:
            st.markdown(f"### {estado_col} ({len(sub)})")
            for _, row in sub.iterrows():
                idx_real = int(row.name)
                f_comp = row["FECHA COMPROMISO"]
                esta_vencida = (
                    estado_col != "Terminado"
                    and pd.notna(f_comp)
                    and f_comp < hoy
                )
                fecha_txt = f_comp.strftime("%d/%m/%Y") if pd.notna(f_comp) else "Sin fecha"
                alerta_f = " · 🔴 Vencida" if esta_vencida else ""

                with st.container(border=True):
                    st.markdown(f"**#{int(row['ID'])} · {row['TEMA / ACCIÓN']}**")
                    st.caption(
                        f"**Resp:** {row['RESPONSABLE'] or '-'} | "
                        f"**Depto:** {row['DEPARTAMENTO'] or '-'}\n"
                        f"**Compromiso:** {fecha_txt}{alerta_f}"
                    )

                    nuevo_estado = st.selectbox(
                        "Estado",
                        options=estados_col,
                        index=estados_col.index(estado_col),
                        key=f"estado_kb_{int(row['ID'])}_{idx_real}",
                        label_visibility="collapsed",
                    )
                    if nuevo_estado != estado_col:
                        st.session_state["kanban_df"].loc[idx_real, "ESTADO"] = nuevo_estado
                        st.rerun()

                    tarea_uid = f"{int(row['ID'])}_{idx_real}_{abs(hash(str(row['TEMA / ACCIÓN']))) % 100000}"
                    with st.expander("✏️ Editar tarea", expanded=False):
                        nuevo_tema = st.text_input(
                            "Tema / Acción",
                            value=str(row["TEMA / ACCIÓN"]),
                            key=f"edit_tema_{tarea_uid}",
                        )
                        nuevo_resp = st.text_input(
                            "Responsable",
                            value=str(row["RESPONSABLE"]),
                            key=f"edit_resp_{tarea_uid}",
                        )
                        nuevo_dept = st.text_input(
                            "Departamento",
                            value=str(row["DEPARTAMENTO"]),
                            key=f"edit_dept_{tarea_uid}",
                        )
                        f_actual = (
                            pd.to_datetime(row["FECHA COMPROMISO"], errors="coerce").date()
                            if pd.notna(row["FECHA COMPROMISO"])
                            else date.today()
                        )
                        nueva_fecha = st.date_input(
                            "Fecha compromiso",
                            value=f_actual,
                            key=f"edit_fecha_{tarea_uid}",
                        )
                        nuevas_obs = st.text_area(
                            "Incidencias / Observaciones",
                            value=str(row["INCIDENCIAS / OBSERVACIONES"]),
                            key=f"edit_obs_{tarea_uid}",
                        )
                        c_upd, c_del = st.columns(2)
                        with c_upd:
                            if st.button(
                                "Aplicar cambios",
                                key=f"btn_aplicar_kb_{tarea_uid}",
                                use_container_width=True,
                            ):
                                df_upd = st.session_state["kanban_df"].copy()
                                if idx_real in df_upd.index:
                                    df_upd.loc[idx_real, "TEMA / ACCIÓN"] = nuevo_tema.strip()
                                    df_upd.loc[idx_real, "RESPONSABLE"] = nuevo_resp.strip()
                                    df_upd.loc[idx_real, "DEPARTAMENTO"] = nuevo_dept.strip()
                                    df_upd.loc[idx_real, "FECHA COMPROMISO"] = pd.Timestamp(nueva_fecha)
                                    df_upd.loc[idx_real, "INCIDENCIAS / OBSERVACIONES"] = nuevas_obs.strip()
                                    st.session_state["kanban_df"] = df_upd
                                    st.rerun()
                        with c_del:
                            if st.button(
                                "Eliminar",
                                key=f"btn_borrar_kb_{tarea_uid}",
                                use_container_width=True,
                            ):
                                df_del = st.session_state["kanban_df"].copy()
                                if idx_real in df_del.index:
                                    st.session_state["kanban_df"] = (
                                        df_del.drop(index=idx_real).reset_index(drop=True)
                                    )
                                    st.rerun()

                    if row["INCIDENCIAS / OBSERVACIONES"]:
                        with st.expander("Incidencias / Observaciones", expanded=False):
                            st.write(row["INCIDENCIAS / OBSERVACIONES"])

    # Formulario de alta de nueva tarea/proyecto
    with st.expander("➕ Añadir nueva tarea o proyecto", expanded=False):
        with st.form("form_alta_tarea_pers", clear_on_submit=True):
            c1, c2 = st.columns([3, 1])
            tema = c1.text_input("Tema / Acción *")
            estado = c2.selectbox("Estado", estados_col, index=0)

            c3, c4, c5 = st.columns(3)
            resp = c3.text_input("Responsable")
            dept = c4.text_input("Departamento")
            f_comp = c5.date_input("Fecha compromiso", value=date.today())

            obs = st.text_area("Incidencias / Observaciones")
            guardar_ya = st.checkbox("Guardar en Google Sheets al añadir", value=True)
            enviado = st.form_submit_button("Crear tarea")

            if enviado and tema.strip():
                next_id = int(df_k["ID"].max()) + 1 if not df_k.empty else 1
                nueva = pd.DataFrame([{
                    "ID": next_id,
                    "TEMA / ACCIÓN": tema.strip(),
                    "DEPARTAMENTO": dept.strip(),
                    "RESPONSABLE": resp.strip(),
                    "FECHA COMPROMISO": pd.Timestamp(f_comp),
                    "ESTADO": estado,
                    "INCIDENCIAS / OBSERVACIONES": obs.strip(),
                }])
                actualizado = pd.concat([st.session_state["kanban_df"], nueva], ignore_index=True)
                st.session_state["kanban_df"] = actualizado
                if guardar_ya:
                    try:
                        guardar_kanban_en_sheet(actualizado, sheet_id=sheet_id, pestana=pestana)
                        st.toast("Tarea creada y guardada en Google Sheets.")
                    except Exception as e:
                        st.warning(f"Tarea añadida en sesión, pero falló el guardado en Sheets: {e}")
                st.rerun()


try:
    import plotly.express as px
    HAS_PLOTLY = True
except ImportError:
    HAS_PLOTLY = False

# ---------------------------------------------------------
# 1. CONFIGURACIÓN GENERAL Y FUENTES DE DATOS
# ---------------------------------------------------------
st.set_page_config(
    page_title="Cuadro de Mandos",
    layout="wide",
    initial_sidebar_state="auto",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2rem;
            padding-left: 1.5rem;
            padding-right: 1.5rem;
        }
        [data-testid="stMetric"] {
            background-color: #f8f9fb;
            border: 1px solid #e6e9ef;
            padding: 12px 16px;
            border-radius: 8px;
        }
        [data-testid="stMetricLabel"] {
            font-size: 0.8rem;
            font-weight: 600;
            color: #4a5568;
            text-transform: uppercase;
            letter-spacing: 0.03em;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem;
            font-weight: 700;
            color: #1a202c;
        }
        h1 {
            font-weight: 700;
            letter-spacing: -0.02em;
            color: #111827;
            margin-bottom: 0.2rem;
        }
        h2, h3 {
            font-weight: 600;
            color: #1f2937;
        }
        @media (max-width: 768px) {
            .block-container {
                padding-top: 0.8rem;
                padding-bottom: 1.2rem;
                padding-left: 0.75rem;
                padding-right: 0.75rem;
            }
            h1 {
                font-size: 1.45rem !important;
                line-height: 1.2 !important;
            }
            h2 {
                font-size: 1.15rem !important;
            }
            h3 {
                font-size: 1.05rem !important;
            }
            [data-testid="stMetric"] {
                padding: 10px 12px;
            }
            [data-testid="stMetricLabel"] {
                font-size: 0.72rem;
            }
            [data-testid="stMetricValue"] {
                font-size: 1.25rem;
            }
            .stButton > button {
                min-height: 2.6rem;
            }
        }
    </style>
    """,
    unsafe_allow_html=True,
)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

FUENTES = {
    "Campo": {
        "file_id": "1Sm-0JmTghLfQczZ3k-W57JNZRbH10waNQj6HVOXZdgk",
        "pestana": "Registro visitas",
        "formato": "gsheet",
        "tipo": "visitas",
        "archivo_local": "Tecnicos.xlsx",
        "secreto": "gcp_service_account",
    },
    "Producción": {
        "file_id": "11snS_ZAfyZY7ZMnTOe2QwvbXNYGTN8hl",
        "pestana": "Hoja1",
        "formato": "xlsx_drive",
        "tipo": "produccion",
        "archivo_local": "prueba (1).xlsx",
        "secreto": "gcp_service_account_prod",
    },
    
    "Produccion ejido": {
        "file_id": "1XVOW9WazzR5QO3XCZuYaSANoc-nMFoyttkX5mjjhIxE",
        "pestana": "Orden producción",  # cambia si la pestaña tiene otro nombre
        "formato": "gsheet",
        "tipo": "produccion",
        "archivo_local": "produccion_ejido.xlsx",
        "secreto": "gcp_service_account_prod",
    },

    "Previsiones": {
        "file_id": "1O3cZG22pczeI4OgDHvXe0yF9nwTNc_u4f3L9k6t0Ch8",
        "pestana": "Entregas",
        "formato": "gsheet",
        "tipo": "entregas",
        "archivo_local": "DB_CalidadACL.xlsx",
        "secreto": "gcp_service_account",
    },
    "Tareas / Kanban": {
        "file_id": "1jjsAzSUbsU42fmOGFzX6iGWug4UHGECIfv4ueo8T1uw",
        "pestana": "Tareas_Kanban",
        "formato": "gsheet",
        "tipo": "kanban",
        "archivo_local": "SEGUIMIENTO RESPONSABLES REINICIO TAREAS IMPORTANTES 10 12 2026.xlsx",
        "secreto": "gcp_service_account",
    },
    "Muestreos": {
        "file_id": "1_7s36DfJ6WbwXWLfegjcFviqKT42GnbG",
        "pestana": "Sheet",
        "formato": "xlsx_drive",
        "tipo": "muestreos",
        "archivo_local": "muestreos.xls",
        "secreto": "gcp_service_account",
    },
    "Precios de compra": {
        "file_id": "",
        "pestana": "compras_acl",
        "formato": "xlsx_drive",
        "tipo": "compras_acl",
        "archivo_local": "compras_acl.xls",
        "secreto": "gcp_service_account",
    },
}


def render_plotly_responsive(fig, height: int = 320, rotar_x: bool = True) -> None:
    fig.update_layout(
        height=height,
        margin=dict(l=10, r=10, t=42, b=15),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="left",
            x=0,
            title_text="",
        ),
        font=dict(size=12),
    )
    if rotar_x:
        fig.update_xaxes(tickangle=-35, automargin=True)
    fig.update_yaxes(automargin=True)
    st.plotly_chart(
        fig,
        use_container_width=True,
        config={"displayModeBar": False, "responsive": True},
    )


def exigir_contrasena() -> None:
    if st.session_state.get("autenticado", False):
        return

    clave_esperada = st.secrets.get("app_auth", {}).get("password")
    if not clave_esperada:
        st.error("No está configurada `st.secrets['app_auth']['password']`.")
        st.stop()

    st.title("Acceso al Cuadro de Mandos")
    st.caption("Introduce la contraseña para continuar")

    with st.form("login_form", clear_on_submit=False):
        clave_introducida = st.text_input("Contraseña", type="password")
        enviado = st.form_submit_button("Entrar", use_container_width=True)

    if enviado:
        if clave_introducida == clave_esperada:
            st.session_state["autenticado"] = True
            st.rerun()
        else:
            st.error("Contraseña incorrecta.")

    st.stop()


exigir_contrasena()


# ---------------------------------------------------------
# 2. CONEXIÓN Y CARGA CON CACHÉ
# ---------------------------------------------------------
@st.cache_resource
def obtener_credenciales(secreto_key: str = "gcp_service_account"):
    if secreto_key not in st.secrets:
        raise KeyError(f"No se encontró st.secrets['{secreto_key}'].")
    return Credentials.from_service_account_info(
        st.secrets[secreto_key],
        scopes=SCOPES,
    )


@st.cache_resource
def conectar_gsheets(secreto_key: str = "gcp_service_account"):
    return gspread.authorize(obtener_credenciales(secreto_key))


@st.cache_resource
def conectar_drive(secreto_key: str = "gcp_service_account"):
    return build(
        "drive",
        "v3",
        credentials=obtener_credenciales(secreto_key),
        cache_discovery=False,
    )


def descargar_xlsx_bytes(file_id: str, secreto_key: str = "gcp_service_account") -> io.BytesIO:
    ultimo_error = None
    for intento in range(3):
        try:
            drive_service = conectar_drive(secreto_key)
            request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
            fh = io.BytesIO()
            # chunksize moderado (2 MB) para evitar cortes de tubería ([Errno 32] Broken pipe) en streams largos
            downloader = MediaIoBaseDownload(fh, request, chunksize=2 * 1024 * 1024)
            done = False
            while not done:
                _, done = downloader.next_chunk(num_retries=5)
            fh.seek(0)
            return fh
        except Exception as e:
            ultimo_error = e
            conectar_drive.clear()
            time.sleep(1.5 * (intento + 1))
    raise ultimo_error


def _leer_bytes_tabla(fh: io.BytesIO, pestana: str) -> pd.DataFrame:
    raw_bytes = fh.getvalue()
    if not raw_bytes:
        raise ValueError("El archivo descargado de Drive está vacío.")

    errores_lectura: list[str] = []

    # 1. Intentar motores Excel disponibles (xlrd para .xls, openpyxl para .xlsx)
    for engine in ("xlrd", "openpyxl"):
        try:
            bio = io.BytesIO(raw_bytes)
            xl = pd.ExcelFile(bio, engine=engine)
            hoja_obj = pestana if pestana in xl.sheet_names else 0
            return pd.read_excel(xl, sheet_name=hoja_obj)
        except Exception as e:
            errores_lectura.append(f"{engine}: {type(e).__name__}: {e}")

    # 1b. Si es un archivo binario OLE2 (.xls, cabecera d0 cf 11 e0) y xlrd no está instalado,
    #     intentar fallback con calamine/pyxlsb o extracción directa de cadenas/registros BIFF
    if raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        for engine in ("calamine", "pyxlsb"):
            try:
                bio = io.BytesIO(raw_bytes)
                xl = pd.ExcelFile(bio, engine=engine)
                hoja_obj = pestana if pestana in xl.sheet_names else 0
                return pd.read_excel(xl, sheet_name=hoja_obj)
            except Exception as e:
                errores_lectura.append(f"{engine}: {type(e).__name__}: {e}")

    # 2. Algunos .xls exportados son tablas HTML, XML/SpreadsheetML o CSV/TSV
    for enc in ("utf-8", "utf-16", "latin-1", "cp1252"):
        try:
            texto = raw_bytes.decode(enc)
            texto_low = texto.lower()

            if "<table" in texto_low:
                try:
                    tablas = pd.read_html(io.StringIO(texto))
                    if tablas:
                        return tablas[0]
                except Exception as e:
                    errores_lectura.append(f"html({enc}): {e}")

            if "<workbook" in texto_low or "<worksheet" in texto_low:
                try:
                    import xml.etree.ElementTree as ET
                    root = ET.fromstring(texto)
                    filas = []
                    for row_el in root.iter():
                        if row_el.tag.endswith("Row"):
                            celdas = []
                            for cell_el in row_el:
                                if cell_el.tag.endswith("Cell"):
                                    partes = [t.text for t in cell_el.iter() if t.text]
                                    celdas.append("".join(partes).strip())
                            if any(celdas):
                                filas.append(celdas)
                    if len(filas) > 1:
                        cab = filas[0]
                        max_len = max(len(r) for r in filas)
                        cab_norm = [
                            cab[i] if i < len(cab) and cab[i] else f"Col_{i}"
                            for i in range(max_len)
                        ]
                        filas_norm = [
                            r + [""] * (max_len - len(r)) for r in filas[1:]
                        ]
                        return pd.DataFrame(filas_norm, columns=cab_norm)
                except Exception as e:
                    errores_lectura.append(f"xml({enc}): {e}")

            for sep in ("	", ";", ",", "|"):
                try:
                    df_txt = pd.read_csv(io.StringIO(texto), sep=sep)
                    if len(df_txt.columns) > 1:
                        return df_txt
                except Exception:
                    continue
        except Exception:
            continue

    cabecera_hex = raw_bytes[:32].hex(" ")
    cabecera_txt = repr(raw_bytes[:120])
    detalle_err = " | ".join(errores_lectura[-4:]) if errores_lectura else "sin detalle"
    raise ValueError(
        f"No se pudo leer el archivo descargado de Drive para la pestaña '{pestana}' "
        f"({len(raw_bytes)} bytes, hex={cabecera_hex}, inicio={cabecera_txt}). "
        f"Intentos: {detalle_err}"
    )


@st.cache_data(ttl=600)
def _resolver_ruta_local(cfg: dict) -> str | None:
    ruta = cfg.get("archivo_local")
    if cfg.get("tipo") == "compras_acl":
        for candidato in ("compras_acl.xls", "compras_acl.xlsx"):
            if os.path.exists(candidato):
                return candidato
    return ruta


def cargar_hoja_inteligente(
    file_id: str,
    pestana: str,
    formato_preferido: str = "auto",
    secreto_key: str = "gcp_service_account",
    archivo_local: str | None = None,
    mtime_local: float = 0.0,
) -> pd.DataFrame:
    if archivo_local and os.path.exists(archivo_local):
        with open(archivo_local, "rb") as f:
            return _leer_bytes_tabla(io.BytesIO(f.read()), pestana)

    if not file_id or file_id.startswith("ID_"):
        raise ValueError(
            "Falta configurar el ID real del archivo en FUENTES o subir 'archivo_local' al repositorio."
        )

    if formato_preferido != "xlsx_drive":
        try:
            cliente = conectar_gsheets(secreto_key)
            ws = cliente.open_by_key(file_id).worksheet(pestana)
            valores = ws.get_all_values(value_render_option="UNFORMATTED_VALUE")
            if not valores:
                return pd.DataFrame()
            cabecera = [str(c).strip() if str(c).strip() else f"Col_{i}" for i, c in enumerate(valores[0])]
            # Deduplicar cabeceras si existieran
            vistos: dict[str, int] = {}
            cab_unica = []
            for c in cabecera:
                n = vistos.get(c, 0)
                cab_unica.append(c if n == 0 else f"{c}_{n}")
                vistos[c] = n + 1
            filas = [r + [""] * (len(cab_unica) - len(r)) for r in valores[1:]]
            return pd.DataFrame(filas, columns=cab_unica)
        except APIError as err:
            msg = str(err)
            if (
                "not be an Office file" in msg
                or "Use the Drive API" in msg
                or "This operation is not supported for this document" in msg
            ):
                fh = descargar_xlsx_bytes(file_id, secreto_key=secreto_key)
                return _leer_bytes_tabla(fh, pestana)
            raise

    fh = descargar_xlsx_bytes(file_id, secreto_key=secreto_key)
    return _leer_bytes_tabla(fh, pestana)



# ---------------------------------------------------------
# 3. LIMPIEZA Y PREPARACIÓN DE DATOS
# ---------------------------------------------------------
def limpiar_numero_es(serie: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(serie):
        return serie.fillna(0.0)
    limpio = (
        serie.astype(str)
        .str.replace("\u20ac", "", regex=False)
        .str.replace("€", "", regex=False)
        .str.replace("\u00a0", "", regex=False)
        .str.strip()
    )
    ambos = limpio.str.contains(r"\.", regex=True) & limpio.str.contains(",", regex=False)
    limpio = limpio.where(
        ~ambos,
        limpio.str.replace(".", "", regex=False).str.replace(",", ".", regex=False),
    )
    solo_coma = (~ambos) & limpio.str.contains(",", regex=False)
    limpio = limpio.where(~solo_coma, limpio.str.replace(",", ".", regex=False))

    # Respeta decimales con punto (p. ej. "0.45"); solo quita puntos si es miles estricto ("12.500")
    solo_punto_miles = (
        (~ambos)
        & (~solo_coma)
        & limpio.str.match(r"^-?\d{1,3}(?:\.\d{3})+$")
    )
    limpio = limpio.where(~solo_punto_miles, limpio.str.replace(".", "", regex=False))

    extraido = limpio.str.extract(r"(-?\d+(?:\.\d+)?)")[0]
    return pd.to_numeric(extraido, errors="coerce").fillna(0.0)



def buscar_columna(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    columnas_norm = {c.lower().strip(): c for c in df.columns}
    for cand in candidatos:
        clave = cand.lower().strip()
        if clave in columnas_norm:
            return columnas_norm[clave]
    for cand in candidatos:
        clave = cand.lower().strip()
        for col_norm, col_orig in columnas_norm.items():
            if clave in col_norm:
                return col_orig
    return None


def calcular_coste_medio_agrupado(
    df: pd.DataFrame,
    grupo_cols: str | list[str],
    col_importe: str = "TOTAL IMPORTES",
    col_kg: str = "TOTAL KG CONFECCIONADOS",
    nombre_metrica: str = "Coste Medio MO (€/kg)",
) -> pd.DataFrame:
    if isinstance(grupo_cols, str):
        grupo_cols = [grupo_cols]
    df_sub = df.dropna(subset=grupo_cols).copy()
    if df_sub.empty:
        return pd.DataFrame(columns=grupo_cols + ["Importes", "Kg Confeccionados", nombre_metrica])

    agg = (
        df_sub.groupby(grupo_cols, as_index=False)
        .agg(
            Importes=(col_importe, "sum"),
            Kg_Confeccionados=(col_kg, "sum"),
        )
    )
    agg[nombre_metrica] = agg.apply(
        lambda r: (r["Importes"] / r["Kg_Confeccionados"]) if r["Kg_Confeccionados"] > 0 else 0.0,
        axis=1,
    )
    return agg


def _parsear_fecha_es(serie: pd.Series) -> pd.Series:
    s_num = pd.to_numeric(serie, errors="coerce")
    mask_serial = s_num.notna() & (s_num > 20000) & (s_num < 60000)
    out = pd.to_datetime(serie, errors="coerce", dayfirst=True, format="mixed")
    if mask_serial.any():
        out.loc[mask_serial] = pd.to_datetime(
            s_num.loc[mask_serial], unit="D", origin="1899-12-30", errors="coerce"
        )
    return out


def limpiar_visitas(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    if "Id" in df.columns and "Fecha" in df.columns:
        df = df.dropna(subset=["Id", "Fecha"], how="all")
        df = df[df["Id"].astype(str).str.strip() != ""]

    if "Fecha" in df.columns:
        df["Fecha"] = _parsear_fecha_es(df["Fecha"])
        df = df.dropna(subset=["Fecha"])
        df = df.sort_values("Fecha", ascending=False)

    if "Próxima visita" in df.columns:
        df["Próxima visita"] = _parsear_fecha_es(df["Próxima visita"])

    if "Semana" in df.columns:
        df["Semana"] = pd.to_numeric(df["Semana"], errors="coerce")

    for col in ["Técnico/a", "Agricultor/a", "Tipo de agricultor", "Género", "Campaña", "Anotaciones"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
            df.loc[df[col].isin(["nan", "None", ""]), col] = None

    df["Tiene foto"] = (
        df["Adjuntar foto"].notna() & (df["Adjuntar foto"].astype(str).str.strip() != "")
        if "Adjuntar foto" in df.columns
        else False
    )
    df["Tiene archivo"] = (
        df["Adjuntar archivo"].notna() & (df["Adjuntar archivo"].astype(str).str.strip() != "")
        if "Adjuntar archivo" in df.columns
        else False
    )
    return df


def limpiar_produccion(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    col_semana = buscar_columna(df, ["SEMANA", "Semana", "SEM"])
    if col_semana:
        df["Semana"] = pd.to_numeric(df[col_semana], errors="coerce")

    col_fecha = buscar_columna(df, ["FECHA", "Fecha"])
    if col_fecha:
        df["FECHA"] = _parsear_fecha_es(df[col_fecha])
        df = df.dropna(subset=["FECHA"])
        df = df.sort_values("FECHA", ascending=False)

    for col in [
        "KG CONFECCIONADOS 1",
        "KG CONFECCIONADOS 2",
        "KG CONFECCIONADOS 3",
        "TOTAL KG CONFECCIONADOS",
        "TOTAL IMPORTE",
        "TOTAL IMPORTE EXTRA",
        "TOTAL IMPORTES",
        "COSTE MO",
        "Coste Mo Estimado",
        "DESVIACION",
        "DESVIACIÓN",
        "DESVIACION MO",
        "DESVIACIÓN MO",
        "PERSONAL",
        "Personal",
        "OPERARIOS",
        "Operarios",
        "TRABAJADORES",
        "Trabajadores",
        "N PERSONAL",
        "Nº PERSONAL",
        "NUM PERSONAL",
    ]:
        if col in df.columns:
            df[col] = limpiar_numero_es(df[col])

    for col in [
        "FAMILIA",
        "Familia",
        "CONFECCION",
        "CONFECCIÓN",
        "LINEA PRODUCCIÓN",
        "RESPONSABLE LINEA",
        "JEFA DE LINEA",
        "JEFE DE LINEA",
        "GÉNERO",
        "PRODUCTO",
        "ARTÍCULO",
        "CLIENTE",
        "Campaña",
    ]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
            df.loc[df[col].isin(["nan", "None", ""]), col] = None

    return df





def limpiar_entregas(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    if "ID_Entrega" in df.columns:
        df = df.dropna(subset=["ID_Entrega"])
        df = df[df["ID_Entrega"].astype(str).str.strip() != ""]

    col_fecha = buscar_columna(df, ["Fecha_", "FECHA", "Fecha"])
    if col_fecha:
        df["Fecha_"] = _parsear_fecha_es(df[col_fecha])
        df = df.dropna(subset=["Fecha_"])
        df = df.sort_values("Fecha_", ascending=False)

    if "Semana" in df.columns:
        df["Semana"] = pd.to_numeric(df["Semana"], errors="coerce")

    for col in ["Kg", "Kg_Entregados", "Dif_Kg"]:
        if col in df.columns:
            df[col] = limpiar_numero_es(df[col])

    for col in ["Gestion", "Campaña", "Responsable", "Nombre", "Producto", "Calibre", "Ubicacion"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
            df.loc[df[col].isin(["nan", "None", ""]), col] = None

    return df



def _mascara_clasif_ii(df_in: pd.DataFrame) -> pd.Series:
    """Devuelve True en las filas cuya clasificación corresponde a II en cualquier variante textual."""
    mask = pd.Series(False, index=df_in.index)
    cols_revisar = [
        c for c in ("TipoClasif", "clasificacion", "clasificación", "CLASIFICACION", "CLASIFICACIÓN")
        if c in df_in.columns
    ]
    for col in cols_revisar:
        s_raw = df_in[col]
        if isinstance(s_raw, pd.DataFrame):
            s_raw = s_raw.iloc[:, 0]
        s_norm = s_raw.astype(str).str.strip().str.upper()
        # Evita falsos positivos con 'III' buscando 'II' como palabra/token independiente (II, II), II-, 2ª II, etc.)
        m_col = (
            s_norm.str.contains("II)", regex=False, na=False)
            | s_norm.str.contains(r"(?<![A-Z0-9])II(?![A-Z0-9])", regex=True, na=False)
        )
        mask = mask | m_col
    return mask


def limpiar_compras_acl(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    if df.columns.duplicated().any():
        cols_unicas = []
        vistos: dict[str, int] = {}
        for c in df.columns:
            cnt = vistos.get(c, 0)
            cols_unicas.append(c if cnt == 0 else f"{c}_{cnt}")
            vistos[c] = cnt + 1
        df.columns = cols_unicas

    col_fecha = buscar_columna(df, ["Fecha", "FECHA", "FechaAlbaran", "Fecha_Albaran", "FechaCompra"])
    if col_fecha:
        df["Fecha_Compra"] = _parsear_fecha_es(df[col_fecha])
        df = df.dropna(subset=["Fecha_Compra"]).sort_values("Fecha_Compra", ascending=False)
    else:
        df["Fecha_Compra"] = pd.NaT

    col_sem = buscar_columna(df, ["Fecha_Semana", "Semana", "SEMANA", "Sem"])
    if col_sem:
        df["Semana_Calc"] = pd.to_numeric(df[col_sem], errors="coerce")
    elif df["Fecha_Compra"].notna().any():
        df["Semana_Calc"] = df["Fecha_Compra"].dt.isocalendar().week.astype(int)
    else:
        df["Semana_Calc"] = None

    col_tercero = buscar_columna(df, ["Proveedor", "Agricultor", "NombreProveedor", "Nombre", "Cliente", "Empresa"])
    if col_tercero:
        df["Tercero_Compra"] = df[col_tercero].astype(str).str.strip()
        df.loc[df["Tercero_Compra"].isin(["", "nan", "None", "NaT"]), "Tercero_Compra"] = None
    else:
        df["Tercero_Compra"] = None

    col_serie = buscar_columna(df, ["Serie", "SERIE"])
    df["Tipo_Tercero"] = (
        df[col_serie].astype(str).str.strip().replace({"": "Sin clasificar", "nan": "Sin clasificar", "None": "Sin clasificar"})
        if col_serie
        else "Sin clasificar"
    )

    col_art = buscar_columna(df, ["Serie/Número Documento", "Articulo", "Artículo", "Producto", "Familia"])
    if col_art:
        df["Articulo_Compra"] = df[col_art].astype(str).str.strip()
        df.loc[df["Articulo_Compra"].isin(["", "nan", "None", "NaT"]), "Articulo_Compra"] = None
    else:
        df["Articulo_Compra"] = None

    col_kg = buscar_columna(df, ["Peso Neto", "PesoNeto", "Kg", "Kilos", "Cantidad"])
    df["Kg_Compra"] = limpiar_numero_es(df[col_kg]) if col_kg else 0.0

    mapeo_importes = {
        "Importe_Bruto": ["Importe Bruto", "Importe_Bruto", "Bruto"],
        "Mozos": ["MOZOS", "Mozos", "Mozo"],
        "Porte_Agricultor": ["PORTE AGR", "Porte Agricultor", "Porte", "Portes"],
        "Dto_Importe": ["DTO", "Dto", "Descuento", "Comision", "Comisión"],
        "Base_Imponible": ["Base Imponible", "Base_Imponible", "Base"],
    }
    for col_dest, candidatos in mapeo_importes.items():
        col_orig = buscar_columna(df, candidatos)
        df[col_dest] = limpiar_numero_es(df[col_orig]) if col_orig else 0.0

    # Si Base Imponible no viene informada en alguna fila, respaldo con la fórmula indicada
    mask_sin_base = df["Base_Imponible"] == 0.0
    if mask_sin_base.any():
        df.loc[mask_sin_base, "Base_Imponible"] = (
            df.loc[mask_sin_base, "Importe_Bruto"]
            - df.loc[mask_sin_base, "Mozos"]
            - df.loc[mask_sin_base, "Porte_Agricultor"]
            - df.loc[mask_sin_base, "Dto_Importe"]
        )

    # Porcentajes de origen (en el Excel vienen en ratio decimal, p. ej. 0.008 -> 0.8%)
    for dest, cands in [
        ("Pct_Mozos_Excel", ["% mozos", "% Mozos"]),
        ("Pct_Porte_Excel", ["% porte", "% Porte"]),
        ("Pct_Dto_Excel", ["% descuento", "% Dto"]),
    ]:
        col_p = buscar_columna(df, cands)
        if col_p:
            raw_p = limpiar_numero_es(df[col_p])
            df[dest] = raw_p.where(raw_p.abs() > 1.5, raw_p * 100.0)
        else:
            df[dest] = 0.0

    denom = df["Importe_Bruto"].where(df["Importe_Bruto"].abs() > 0, df["Base_Imponible"])
    df["Pct_Dto"] = ((df["Dto_Importe"].abs() / denom.abs()) * 100.0).where(denom.abs() > 0, 0.0)

    kg_safe = df["Kg_Compra"].where(df["Kg_Compra"] > 0)
    df["Precio_Bruto_Kg"] = (df["Importe_Bruto"] / kg_safe).fillna(0.0)

    col_pm = buscar_columna(df, ["Precio medio compra", "Precio medio", "Precio_Base_Kg"])
    if col_pm:
        df["Precio_Base_Kg"] = limpiar_numero_es(df[col_pm])
    else:
        df["Precio_Base_Kg"] = (df["Base_Imponible"] / kg_safe).fillna(0.0)

    return df



def limpiar_muestreos(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Deduplicar nombres de columna por si el .xls trae columnas repetidas
    if df.columns.duplicated().any():
        cols_unicas = []
        vistos: dict[str, int] = {}
        for c in df.columns:
            cnt = vistos.get(c, 0)
            cols_unicas.append(c if cnt == 0 else f"{c}_{cnt}")
            vistos[c] = cnt + 1
        df.columns = cols_unicas

    col_rec = buscar_columna(df, ["Recepcion", "Recepción", "RECEPCION", "RECEPCIÓN", "Albaran", "Albarán"])
    if col_rec:
        serie_rec = df[col_rec]
        if isinstance(serie_rec, pd.DataFrame):
            serie_rec = serie_rec.iloc[:, 0]

        def _map_serie(val) -> str | None:
            if val is None or (isinstance(val, float) and pd.isna(val)):
                return None
            if isinstance(val, (list, tuple, dict, set, pd.Series, pd.DataFrame)):
                r = str(val).strip().upper()
            else:
                try:
                    if pd.isna(val):
                        return None
                except Exception:
                    pass
                r = str(val).strip().upper()
            if not r or r in ("NAN", "NONE", "NAT"):
                return None
            if r.startswith("RCC"):
                return "RCC (La Cañada)"
            if r.startswith("RCE"):
                return "RCE (El Ejido)"
            if r.startswith("RC"):
                return "RC (ACL)"
            return None

        df["SerieRecepcion"] = serie_rec.map(_map_serie)
        df = df[df["SerieRecepcion"].notna()].copy()
    else:
        df["SerieRecepcion"] = "Sin serie"

    col_clasif = buscar_columna(df, ["clasificacion", "clasificación", "CLASIFICACION", "CLASIFICACIÓN"])
    if col_clasif:
        s_clasif = df[col_clasif]
        if isinstance(s_clasif, pd.DataFrame):
            s_clasif = s_clasif.iloc[:, 0]

        def _limpiar_clasif(val) -> str:
            if val is None:
                return "Sin clasificar"
            try:
                if pd.isna(val):
                    return "Sin clasificar"
            except Exception:
                pass
            txt = str(val).strip()
            if not txt or txt.lower() in ("nan", "none", "nat", "<na>"):
                return "Sin clasificar"
            return txt

        df["TipoClasif"] = s_clasif.map(_limpiar_clasif)
    else:
        df["TipoClasif"] = "Sin clasificar"

    col_fecha = buscar_columna(df, ["FechaRecepcion", "FECHA", "Fecha"])
    if col_fecha:
        df["FechaRecepcion"] = _parsear_fecha_es(df[col_fecha])
        df = df.dropna(subset=["FechaRecepcion"]).sort_values("FechaRecepcion", ascending=False)

    col_sem = buscar_columna(df, ["FechaRecepcion_Semana", "Semana", "SEMANA"])
    if col_sem:
        df["Semana"] = pd.to_numeric(df[col_sem], errors="coerce")

    for col_num in ["KilosTotales", "Porcentaje", "mediaperiodo", "Desviacion"]:
        if col_num in df.columns:
            df[col_num] = limpiar_numero_es(df[col_num])
    if "KilosTotales" not in df.columns:
        df["KilosTotales"] = 0.0

    for col_txt in ["Recepcion", "NombreArticulo", "clasificacion", "NombreProveedor", "Partida"]:
        if col_txt in df.columns:
            df[col_txt] = df[col_txt].astype(str).str.strip()
            df.loc[df[col_txt].isin(["nan", "None", ""]), col_txt] = None

    return df


# ---------------------------------------------------------
# 4. BARRA LATERAL Y CARGA DE FUENTE
# ---------------------------------------------------------
st.sidebar.title("Configuración")

fuente_seleccionada = st.sidebar.selectbox(
    "Selecciona hoja",
    options=list(FUENTES.keys()),
    index=0,
)
cfg = FUENTES[fuente_seleccionada]

if st.sidebar.button("Actualizar datos", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

if st.sidebar.button("Cerrar sesión", use_container_width=True):
    st.session_state["autenticado"] = False
    st.rerun()

if cfg.get("tipo") == "kanban":
    render_kanban_tareas(
        sheet_id=cfg["file_id"],
        pestana=cfg["pestana"],
        excel_inicial=cfg.get("archivo_local"),
    )
    st.stop()

secreto_actual = cfg.get("secreto", "gcp_service_account")
correo_cuenta_servicio = (
    st.secrets.get(secreto_actual, {}).get("client_email", secreto_actual)
    if secreto_actual in st.secrets
    else secreto_actual
)

try:
    ruta_local = _resolver_ruta_local(cfg)
    mtime_local = os.path.getmtime(ruta_local) if ruta_local and os.path.exists(ruta_local) else 0.0
    df_raw = cargar_hoja_inteligente(
        cfg["file_id"],
        cfg["pestana"],
        formato_preferido=cfg.get("formato", "auto"),
        secreto_key=secreto_actual,
        archivo_local=ruta_local,
        mtime_local=mtime_local,
    )
except HttpError as e:
    st.error(f"Error de Google Drive ({e.resp.status}) en '{fuente_seleccionada}': {e}")
    st.info(
        f"Revisa el ID del archivo, que esté compartido como Lector con `{correo_cuenta_servicio}` "
        "y que Google Drive API esté habilitada."
    )
    st.stop()
except Exception as e:
    st.error(f"No se pudo cargar '{fuente_seleccionada}' ({cfg['pestana']}): {e}")
    st.info(
        f"Revisa el ID del archivo, el nombre de la pestaña, que esté compartido con "
        f"`{correo_cuenta_servicio}` y que `st.secrets['{secreto_actual}']` esté configurado."
    )
    st.stop()

if df_raw.empty:
    st.warning("La hoja seleccionada no tiene datos.")
    st.stop()

if "alertas_controladas" not in st.session_state:
    st.session_state["alertas_controladas"] = set()


def _marcar_alerta_ok(clave_alerta: str) -> None:
    st.session_state["alertas_controladas"].add(clave_alerta)


def _restaurar_alertas() -> None:
    st.session_state["alertas_controladas"].clear()


# ---------------------------------------------------------
# 4.5 CENTRO DE ALERTAS OPERATIVAS (LINEA A LINEA)
# ---------------------------------------------------------
# Cada elemento de `alertas_activas` es una línea individual revisable con ✓ OK:
# {
#     "id": "...",
#     "area": "Previsiones" | "Campo" | "Producción",
#     "texto": "...",
# }
alertas_activas: list[dict[str, str]] = []

# 1. Líneas de alerta en Previsiones (> 7 días en la última campaña)
try:
    cfg_prev = next((v for v in FUENTES.values() if v.get("tipo") == "entregas"), None)
    if cfg_prev:
        df_prev_raw = cargar_hoja_inteligente(
            cfg_prev["file_id"],
            cfg_prev["pestana"],
            formato_preferido=cfg_prev.get("formato", "auto"),
            secreto_key=cfg_prev.get("secreto", "gcp_service_account"),
        )
        if not df_prev_raw.empty:
            df_prev = limpiar_entregas(df_prev_raw)
            col_agr = buscar_columna(df_prev, ["Nombre", "Agricultor", "Agricultor/a", "Productor"])
            col_camp = buscar_columna(df_prev, ["Campaña", "Campana"])
            if col_agr and "Fecha_" in df_prev.columns and not df_prev.empty:
                df_prev_sub = df_prev.dropna(subset=[col_agr, "Fecha_"]).copy()
                df_prev_sub["_f"] = pd.to_datetime(df_prev_sub["Fecha_"], errors="coerce").dt.normalize()
                df_prev_sub = df_prev_sub.dropna(subset=["_f"])

                camp_label = "all"
                if col_camp and df_prev_sub[col_camp].notna().any():
                    ultima_camp_prev = (
                        df_prev_sub.groupby(col_camp)["_f"]
                        .max()
                        .sort_values()
                        .index[-1]
                    )
                    camp_label = str(ultima_camp_prev)
                    df_prev_sub = df_prev_sub[df_prev_sub[col_camp] == ultima_camp_prev]

                if not df_prev_sub.empty:
                    f_ref = df_prev_sub["_f"].max()
                    ult_prev = df_prev_sub.groupby(col_agr, as_index=False)["_f"].max()
                    ult_prev["dias"] = (f_ref - ult_prev["_f"]).dt.days
                    retrasados_prev = ult_prev[ult_prev["dias"] > 7].sort_values("dias", ascending=False)

                    for _, fila in retrasados_prev.iterrows():
                        agr_nombre = str(fila[col_agr]).strip()
                        dias_num = int(fila["dias"])
                        f_ult_str = fila["_f"].strftime("%d/%m/%Y")
                        alertas_activas.append({
                            "id": f"prev_7d_{camp_label}_{agr_nombre}_{f_ult_str}",
                            "area": "Previsiones",
                            "texto": f"**{agr_nombre}** — {dias_num} días desde última fecha prevista ({f_ult_str})",
                        })
except Exception as e_prev_alerta:
    st.caption(f"Aviso alertas Previsiones: {e_prev_alerta}")

# 2. Líneas de alerta en Campo (> 7 días sin visita en la última campaña)
try:
    cfg_vis = next((v for v in FUENTES.values() if v.get("tipo") == "visitas"), None)
    if cfg_vis:
        df_vis_raw = cargar_hoja_inteligente(
            cfg_vis["file_id"],
            cfg_vis["pestana"],
            formato_preferido=cfg_vis.get("formato", "auto"),
            secreto_key=cfg_vis.get("secreto", "gcp_service_account"),
        )
        if not df_vis_raw.empty:
            df_vis = limpiar_visitas(df_vis_raw)
            col_agr_vis = buscar_columna(df_vis, ["Agricultor/a", "Agricultor", "Nombre"])
            col_camp_vis = buscar_columna(df_vis, ["Campaña", "Campana"])
            if col_agr_vis and "Fecha" in df_vis.columns and not df_vis.empty:
                df_vis_sub = df_vis.dropna(subset=[col_agr_vis, "Fecha"]).copy()
                df_vis_sub["_f"] = pd.to_datetime(df_vis_sub["Fecha"], errors="coerce").dt.normalize()
                df_vis_sub = df_vis_sub.dropna(subset=["_f"])

                camp_vis_label = "all"
                if col_camp_vis and df_vis_sub[col_camp_vis].notna().any():
                    ultima_camp_vis = (
                        df_vis_sub.groupby(col_camp_vis)["_f"]
                        .max()
                        .sort_values()
                        .index[-1]
                    )
                    camp_vis_label = str(ultima_camp_vis)
                    df_vis_sub = df_vis_sub[df_vis_sub[col_camp_vis] == ultima_camp_vis]

                if not df_vis_sub.empty:
                    f_vis_ref = df_vis_sub["_f"].max()
                    ult_vis = df_vis_sub.groupby(col_agr_vis, as_index=False)["_f"].max()
                    ult_vis["dias"] = (f_vis_ref - ult_vis["_f"]).dt.days
                    retrasados_vis = ult_vis[ult_vis["dias"] > 7].sort_values("dias", ascending=False)

                    for _, fila in retrasados_vis.iterrows():
                        agr_nombre = str(fila[col_agr_vis]).strip()
                        dias_num = int(fila["dias"])
                        f_ult_str = fila["_f"].strftime("%d/%m/%Y")
                        alertas_activas.append({
                            "id": f"campo_7d_{camp_vis_label}_{agr_nombre}_{f_ult_str}",
                            "area": "Campo",
                            "texto": f"**{agr_nombre}** — {dias_num} días sin visita (última: {f_ult_str})",
                        })
except Exception as e_vis_alerta:
    st.caption(f"Aviso alertas Campo: {e_vis_alerta}")

alertas_pendientes = [
    a for a in alertas_activas if a["id"] not in st.session_state["alertas_controladas"]
]

if alertas_pendientes:
    with st.expander(f"Bandeja de alertas pendientes ({len(alertas_pendientes)})", expanded=False):
        col_info, col_btn = st.columns([4, 1])
        with col_info:
            st.caption("Agrupadas por área. Marca **✓ OK** en cada línea revisada para retirarla de pendientes.")
        with col_btn:
            if st.session_state["alertas_controladas"]:
                st.button(
                    "Restaurar OK",
                    key="btn_restaurar_alertas",
                    on_click=_restaurar_alertas,
                    use_container_width=True,
                )

        areas_ordenadas = sorted({a["area"] for a in alertas_pendientes})

        for area in areas_ordenadas:
            items_area = [a for a in alertas_pendientes if a["area"] == area]
            with st.expander(f"{area} ({len(items_area)})", expanded=False):
                for idx, alerta in enumerate(items_area):
                    c_msg, c_btn = st.columns([7, 1])
                    with c_msg:
                        st.markdown(alerta["texto"])
                    with c_btn:
                        st.button(
                            "✓ OK",
                            key=f"ok_grp_{area}_{idx}_{alerta['id']}",
                            on_click=_marcar_alerta_ok,
                            args=(alerta["id"],),
                            use_container_width=True,
                        )
elif st.session_state["alertas_controladas"]:
    with st.expander("Alertas controladas en esta sesión (0 pendientes)", expanded=False):
        st.success("Todas las líneas de alerta han sido marcadas como OK en esta sesión.")
        st.button(
            "Mostrar de nuevo",
            key="btn_mostrar_alertas_de_nuevo",
            on_click=_restaurar_alertas,
            use_container_width=True,
        )





# ---------------------------------------------------------
# 5. VISTA A: REGISTRO DE VISITAS
# ---------------------------------------------------------
if cfg["tipo"] == "visitas":
    df = limpiar_visitas(df_raw)
    st.title("Cuadro de Mandos Campo")
    st.caption("Seguimiento comercial y técnico en campo")

    with st.expander("Filtros", expanded=False):
        f1, f2 = st.columns(2)

        with f1:
            if "Campaña" in df.columns and df["Campaña"].notna().any():
                if "Fecha" in df.columns:
                    campanas = (
                        df.dropna(subset=["Campaña"])
                        .groupby("Campaña")["Fecha"]
                        .max()
                        .sort_values(ascending=True)
                        .index.tolist()
                    )
                else:
                    campanas = sorted(df["Campaña"].dropna().unique())
                ultima_campana = [campanas[-1]] if campanas else []
                campanas_sel = st.multiselect("Campaña", campanas, default=ultima_campana)
                if campanas_sel:
                    df = df[df["Campaña"].isin(campanas_sel)]

        with f2:
            if "Técnico/a" in df.columns and df["Técnico/a"].notna().any():
                tecnicos = sorted(df["Técnico/a"].dropna().unique())
                tecnicos_sel = st.multiselect("Técnico/a", tecnicos, default=tecnicos)
                if tecnicos_sel:
                    df = df[df["Técnico/a"].isin(tecnicos_sel)]

        f3, f4 = st.columns(2)
        with f3:
            if "Género" in df.columns and df["Género"].notna().any():
                generos = sorted(df["Género"].dropna().unique())
                generos_sel = st.multiselect(
                    "Cultivo / Género", generos, default=[], placeholder="Todos los cultivos"
                )
                if generos_sel:
                    df = df[df["Género"].isin(generos_sel)]

        with f4:
            if "Tipo de agricultor" in df.columns and df["Tipo de agricultor"].notna().any():
                tipos = sorted(df["Tipo de agricultor"].dropna().unique())
                tipos_sel = st.multiselect(
                    "Tipo de agricultor", tipos, default=[], placeholder="Todos los tipos"
                )
                if tipos_sel:
                    df = df[df["Tipo de agricultor"].isin(tipos_sel)]

    st.caption(f"Registros filtrados: {len(df):,}")
    if df.empty:
        st.warning("No hay registros que coincidan con los filtros seleccionados.")
        st.stop()

    if "Anotaciones" in df.columns and df["Anotaciones"].notna().any():
        mask_precio = df["Anotaciones"].str.contains(r"\bpreci\w*", case=False, na=False)
        df_alertas_precio = df[mask_precio]
        if not df_alertas_precio.empty:
            st.warning(
                f"Alerta: se han detectado {len(df_alertas_precio)} visita(s) con menciones a 'precio' en Anotaciones."
            )
            cols_alerta = [
                c for c in ["Fecha", "Agricultor/a", "Técnico/a", "Género", "Anotaciones"]
                if c in df_alertas_precio.columns
            ]
            with st.expander("Ver visitas con mención a 'precio'", expanded=False):
                st.dataframe(df_alertas_precio[cols_alerta], use_container_width=True, hide_index=True)

    total_visitas = len(df)
    agricultores_unicos = df["Agricultor/a"].nunique() if "Agricultor/a" in df.columns else 0
    tecnicos_activos = df["Técnico/a"].nunique() if "Técnico/a" in df.columns else 0

    k1, k2, k3 = st.columns(3)
    k1.metric("Total Visitas", f"{total_visitas:,}")
    k2.metric("Agricultores Visitados", f"{agricultores_unicos:,}")
    k3.metric("Técnicos Activos", f"{tecnicos_activos:,}")

    # -----------------------------------------------------
    # ALERTAS: AGRICULTORES SIN VISITA Y > 30 DÍAS (1 MES)
    # -----------------------------------------------------
    if {"Agricultor/a", "Fecha"}.issubset(df.columns):
                df_valid_vis = df.dropna(subset=["Agricultor/a", "Fecha"]).copy()
                if not df_valid_vis.empty:
                    fecha_ref = df_valid_vis["Fecha"].max()

                    resumen_agr = (
                        df_valid_vis.groupby("Agricultor/a", as_index=False)
                        .agg(
                            Visitas=("Fecha", "count"),
                            Ultima_Visita=("Fecha", "max"),
                            Tecnico=(
                                "Técnico/a",
                                lambda s: s.dropna().iloc[-1] if s.notna().any() else "-",
                            ),
                            Genero=(
                                "Género",
                                lambda s: s.dropna().iloc[-1] if s.notna().any() else "-",
                            ),
                        )
                    )
                    resumen_agr["Dias_sin_visita"] = (
                        fecha_ref - resumen_agr["Ultima_Visita"]
                    ).dt.days
                    resumen_agr["Ultima_Visita_str"] = resumen_agr["Ultima_Visita"].dt.strftime(
                        "%Y-%m-%d"
                    )

                    # Agricultores sin ninguna visita registrada (si existe columna catálogo)
                    col_catalogo_agr = buscar_columna(
                        df_raw, ["AGRICULTORES", "LISTA AGRICULTORES"]
                    )
                    sin_visita_df = pd.DataFrame()
                    if col_catalogo_agr and col_catalogo_agr in df_raw.columns:
                        todos_agr = sorted(
                            {
                                str(x).strip()
                                for x in df_raw[col_catalogo_agr].dropna()
                                if str(x).strip() not in ("", "nan", "None")
                            }
                        )
                        visitados_set = set(resumen_agr["Agricultor/a"].dropna())
                        nunca_visitados = sorted(set(todos_agr) - visitados_set)
                        if nunca_visitados:
                            sin_visita_df = pd.DataFrame(
                                {
                                    "Agricultor/a": nunca_visitados,
                                    "Visitas": 0,
                                    "Ultima_Visita_str": "Sin visitas",
                                    "Dias_sin_visita": None,
                                    "Tecnico": "-",
                                    "Genero": "-",
                                }
                            )

                    if not sin_visita_df.empty:
                        st.error(
                            f"Alerta: {len(sin_visita_df)} agricultor(es) no tienen ninguna visita registrada."
                        )
                        with st.expander(
                            "Ver agricultores sin ninguna visita", expanded=False
                        ):
                            st.dataframe(
                                sin_visita_df[
                                    ["Agricultor/a", "Visitas", "Ultima_Visita_str"]
                                ],
                                use_container_width=True,
                                hide_index=True,
                            )

                    # Agricultores con más de 30 días (1 mes) sin visita
                    df_mas_de_un_mes = resumen_agr[
                        resumen_agr["Dias_sin_visita"] > 30
                    ].sort_values("Dias_sin_visita", ascending=False)

                    if not df_mas_de_un_mes.empty:
                        st.warning(
                            f"Alerta: {len(df_mas_de_un_mes)} agricultor(es) llevan más de 30 días (1 mes) sin visita."
                        )

                        import matplotlib
                        matplotlib.use("Agg")
                        import matplotlib.pyplot as plt

                        df_tabla_mes = df_mas_de_un_mes[
                            [
                                "Agricultor/a",
                                "Tecnico",
                                "Genero",
                                "Ultima_Visita_str",
                                "Dias_sin_visita",
                                "Visitas",
                            ]
                        ].rename(
                            columns={
                                "Ultima_Visita_str": "Última visita",
                                "Dias_sin_visita": "Días sin visita",
                                "Tecnico": "Técnico/a",
                                "Genero": "Género",
                            }
                        )

                        with st.expander(
                            "Ver agricultores con más de 1 mes sin visita", expanded=False
                        ):
                            st.dataframe(
                                df_tabla_mes, use_container_width=True, hide_index=True
                            )

                            c_dl1, c_dl2 = st.columns(2)

                            # 1. Descarga CSV (compatible con Excel en español)
                            csv_bytes = df_tabla_mes.to_csv(
                                index=False, sep=";"
                            ).encode("utf-8-sig")
                            with c_dl1:
                                st.download_button(
                                    label="Descargar CSV",
                                    data=csv_bytes,
                                    file_name="agricultores_mas_1_mes_sin_visita.csv",
                                    mime="text/csv",
                                    use_container_width=True,
                                    key="dl_csv_sin_visita",
                                )

                            # 2. Imagen PNG de la tabla para descargar o copiar
                            n_filas = len(df_tabla_mes)
                            fig_h = max(1.8, 0.55 + n_filas * 0.36)
                            fig, ax = plt.subplots(figsize=(9.5, fig_h), dpi=200)
                            ax.axis("off")

                            tabla_mpl = ax.table(
                                cellText=df_tabla_mes.astype(str).values,
                                colLabels=df_tabla_mes.columns,
                                loc="center",
                                cellLoc="left",
                            )
                            tabla_mpl.auto_set_font_size(False)
                            tabla_mpl.set_fontsize(9)
                            tabla_mpl.scale(1, 1.35)

                            for (row, col), cell in tabla_mpl.get_celld().items():
                                cell.set_edgecolor("#e2e8f0")
                                if row == 0:
                                    cell.set_facecolor("#1f2937")
                                    cell.set_text_props(
                                        color="white", weight="bold"
                                    )
                                elif row % 2 == 0:
                                    cell.set_facecolor("#f8f9fb")
                                else:
                                    cell.set_facecolor("#ffffff")

                            buf_img = io.BytesIO()
                            plt.savefig(
                                buf_img, format="png", bbox_inches="tight", dpi=200
                            )
                            plt.close(fig)
                            buf_img.seek(0)
                            img_bytes = buf_img.getvalue()

                            with c_dl2:
                                st.download_button(
                                    label="Descargar imagen (PNG)",
                                    data=img_bytes,
                                    file_name="agricultores_mas_1_mes_sin_visita.png",
                                    mime="image/png",
                                    use_container_width=True,
                                    key="dl_png_sin_visita",
                                )

                            with st.expander(
                                "Vista previa de imagen para copiar", expanded=False
                            ):
                                st.image(img_bytes, use_container_width=True)

    st.divider()

    df["Mes"] = df["Fecha"].dt.to_period("M").astype(str)
    visitas_mes = (
        df.groupby("Mes", as_index=False)
        .size()
        .rename(columns={"size": "Visitas"})
        .sort_values("Mes")
    )

    col_izq, col_der = st.columns(2)
    with col_izq:
        if "Técnico/a" in df.columns:
            conteo_col = "Id" if "Id" in df.columns else df.columns[0]
            visitas_tec = (
                df.groupby("Técnico/a", as_index=False)
                .agg(Visitas=(conteo_col, "count"))
                .sort_values("Visitas", ascending=False)
            )
            if HAS_PLOTLY:
                fig_tec = px.bar(
                    visitas_tec,
                    x="Técnico/a",
                    y="Visitas",
                    title="Visitas por técnico/a",
                    text_auto=True,
                )
                render_plotly_responsive(fig_tec, height=310)
            else:
                st.subheader("Visitas por técnico/a")
                st.bar_chart(visitas_tec.set_index("Técnico/a")["Visitas"])

    with col_der:
        if HAS_PLOTLY:
            fig_mes = px.bar(
                visitas_mes,
                x="Mes",
                y="Visitas",
                title="Visitas por mes",
                text_auto=True,
            )
            render_plotly_responsive(fig_mes, height=310)
        else:
            st.subheader("Visitas por mes")
            st.bar_chart(visitas_mes.set_index("Mes")["Visitas"])

    df["Dia"] = df["Fecha"].dt.strftime("%Y-%m-%d")
    df_tec_dia = df.dropna(subset=["Técnico/a"]) if "Técnico/a" in df.columns else df.copy()
    visitas_dia_tec = (
        df_tec_dia.groupby(["Dia", "Técnico/a"], as_index=False)
        .size()
        .rename(columns={"size": "Visitas"})
        .sort_values("Dia")
    )

    if HAS_PLOTLY:
        fig_dia = px.bar(
            visitas_dia_tec,
            x="Dia",
            y="Visitas",
            color="Técnico/a",
            barmode="group",
            title="Visitas por día y técnico/a",
            labels={"Dia": "Día"},
        )
        render_plotly_responsive(fig_dia, height=330)
    else:
        st.subheader("Visitas por día y técnico/a")
        piv_dia = visitas_dia_tec.pivot(
            index="Dia", columns="Técnico/a", values="Visitas"
        ).fillna(0)
        st.line_chart(piv_dia)

    df["Semana_inicio"] = (
        df["Fecha"].dt.to_period("W").apply(lambda r: r.start_time.strftime("%Y-%m-%d"))
    )
    df_tec_sem = df.dropna(subset=["Técnico/a"]) if "Técnico/a" in df.columns else df.copy()
    visitas_sem_tec = (
        df_tec_sem.groupby(["Semana_inicio", "Técnico/a"], as_index=False)
        .size()
        .rename(columns={"size": "Visitas"})
        .sort_values("Semana_inicio")
    )

    if HAS_PLOTLY:
        fig_sem = px.line(
            visitas_sem_tec,
            x="Semana_inicio",
            y="Visitas",
            color="Técnico/a",
            markers=True,
            title="Evolución semanal de visitas por técnico/a",
            labels={"Semana_inicio": "Semana (inicio)"},
        )
        render_plotly_responsive(fig_sem, height=330)
    else:
        st.subheader("Evolución semanal de visitas por técnico/a")
        piv_sem = visitas_sem_tec.pivot(
            index="Semana_inicio", columns="Técnico/a", values="Visitas"
        ).fillna(0)
        st.line_chart(piv_sem)

    cols_visibles = [
        c for c in [
            "Fecha", "Agricultor/a", "Técnico/a", "Género",
            "Anotaciones", "Campaña", "Semana", "Tipo de agricultor",
            "Próxima visita", "Tiene archivo"
        ]
        if c in df.columns
    ]



    # -----------------------------------------------------
    # RANKING DE AGRICULTORES MÁS VISITADOS
    # -----------------------------------------------------
    if "Agricultor/a" in df.columns and df["Agricultor/a"].notna().any():
        st.divider()
        st.subheader("Ranking de agricultores más visitados")

        conteo_col_agr = "Id" if "Id" in df.columns else df.columns[0]
        ranking_agr = (
            df.dropna(subset=["Agricultor/a"])
            .groupby("Agricultor/a", as_index=False)
            .agg(
                Visitas=(conteo_col_agr, "count"),
                Ultima_Visita=("Fecha", "max") if "Fecha" in df.columns else (conteo_col_agr, "count"),
                Tecnico=("Técnico/a", lambda s: s.dropna().iloc[-1] if "Técnico/a" in df.columns and s.notna().any() else "-"),
                Genero=("Género", lambda s: s.dropna().iloc[-1] if "Género" in df.columns and s.notna().any() else "-"),
            )
            .sort_values("Visitas", ascending=False)
            .reset_index(drop=True)
        )
        ranking_agr.insert(0, "Puesto", ranking_agr.index + 1)

        if "Fecha" in df.columns:
            ranking_agr["Última visita"] = pd.to_datetime(ranking_agr["Ultima_Visita"]).dt.strftime("%Y-%m-%d")
        else:
            ranking_agr["Última visita"] = "-"

        top_n = st.slider(
            "Mostrar en gráfico (Top N)",
            min_value=5,
            max_value=min(30, max(5, len(ranking_agr))),
            value=min(10, len(ranking_agr)),
            step=5,
            key="top_n_agricultores",
        )
        top_agr_graf = ranking_agr.head(top_n).sort_values("Visitas", ascending=True)

        if HAS_PLOTLY:
            fig_rank = px.bar(
                top_agr_graf,
                x="Visitas",
                y="Agricultor/a",
                orientation="h",
                text_auto=True,
                title=f"Top {top_n} agricultores más visitados",
                labels={"Agricultor/a": "", "Visitas": "Número de visitas"},
            )
            render_plotly_responsive(fig_rank, height=max(280, len(top_agr_graf) * 32), rotar_x=False)
        else:
            st.bar_chart(top_agr_graf.set_index("Agricultor/a")["Visitas"])

        st.dataframe(
            ranking_agr[["Puesto", "Agricultor/a", "Visitas", "Última visita", "Tecnico", "Genero"]].rename(
                columns={"Tecnico": "Técnico/a", "Genero": "Género"}
            ),
            use_container_width=True,
            hide_index=True,
        )
    with st.expander("Detalle de visitas filtradas", expanded=False):
        busqueda_visitas = st.text_input(
            "Buscar en el detalle",
            placeholder="Escribe agricultor, técnico, cultivo, anotación...",
            key="buscador_detalle_visitas",
        ).strip()

        df_detalle_visitas = df[cols_visibles]
        if busqueda_visitas:
            mask_busqueda_visitas = (
                df_detalle_visitas.astype(str)
                .apply(
                    lambda col: col.str.contains(
                        busqueda_visitas, case=False, na=False, regex=False
                    )
                )
                .any(axis=1)
            )
            df_detalle_visitas = df_detalle_visitas[mask_busqueda_visitas]

        st.caption(f"Mostrando {len(df_detalle_visitas):,} de {len(df):,} registros")
        st.dataframe(df_detalle_visitas, use_container_width=True, hide_index=True)

# -----------------------------------------------------
    # GENERADOR DE INFORME SEMANAL AUTOMÁTICO (EN LA APP)
    # -----------------------------------------------------
    st.divider()
    with st.expander("Generar Informe Semanal de Técnicos", expanded=False):
        if "Fecha" in df.columns and df["Fecha"].notna().any():
            df_inf = df.dropna(subset=["Fecha"]).copy()
            # Calculamos el lunes de inicio de cada semana para agrupar correctamente
            df_inf["Inicio_Semana"] = df_inf["Fecha"].dt.to_period("W").apply(lambda r: r.start_time.normalize())
            semanas_disp = sorted(df_inf["Inicio_Semana"].unique(), reverse=True)

            opciones_sem = {
                s: f"Semana del {s.strftime('%d/%m/%Y')} al {(s + pd.Timedelta(days=6)).strftime('%d/%m/%Y')}"
                for s in semanas_disp
            }

            sem_sel = st.selectbox(
                "Selecciona la semana del informe",
                options=semanas_disp,
                format_func=lambda s: opciones_sem[s],
                index=0,
                key="sel_semana_informe_tec",
            )

            df_sem_act = df_inf[df_inf["Inicio_Semana"] == sem_sel].copy()
            sem_ant = sem_sel - pd.Timedelta(days=7)
            df_sem_ant = df_inf[df_inf["Inicio_Semana"] == sem_ant].copy()

            # 1. KPIs de la semana y comparativa
            tot_vis_act = len(df_sem_act)
            tot_vis_ant = len(df_sem_ant)
            diff_vis = tot_vis_act - tot_vis_ant

            agr_unicos_act = df_sem_act["Agricultor/a"].nunique() if "Agricultor/a" in df_sem_act.columns else 0
            tec_activos = df_sem_act["Técnico/a"].nunique() if "Técnico/a" in df_sem_act.columns else 0

            m1, m2, m3 = st.columns(3)
            m1.metric("Visitas semana", f"{tot_vis_act}", delta=f"{diff_vis:+d} vs sem. ant.")
            m2.metric("Agricultores únicos", f"{agr_unicos_act}")
            m3.metric("Técnicos activos", f"{tec_activos}")

            # 2. Desglose por Técnico y por Cultivo
            c_inf1, c_inf2 = st.columns(2)
            with c_inf1:
                st.markdown("**Visitas por Técnico/a**")
                if "Técnico/a" in df_sem_act.columns and not df_sem_act.empty:
                    tab_tec = (
                        df_sem_act.groupby("Técnico/a", as_index=False)
                        .agg(
                            Visitas=("Fecha", "count"),
                            Agricultores=("Agricultor/a", "nunique") if "Agricultor/a" in df_sem_act.columns else ("Fecha", "count"),
                        )
                        .sort_values("Visitas", ascending=False)
                    )
                    st.dataframe(tab_tec, use_container_width=True, hide_index=True)
                else:
                    tab_tec = pd.DataFrame()

            with c_inf2:
                st.markdown("**Visitas por Cultivo / Género**")
                if "Género" in df_sem_act.columns and not df_sem_act.empty:
                    tab_gen = (
                        df_sem_act.groupby("Género", as_index=False)
                        .agg(Visitas=("Fecha", "count"))
                        .sort_values("Visitas", ascending=False)
                    )
                    st.dataframe(tab_gen, use_container_width=True, hide_index=True)
                else:
                    tab_gen = pd.DataFrame()

            # 3. Alertas de Precio en la semana
            tab_precios = pd.DataFrame()
            if "Anotaciones" in df_sem_act.columns:
                mask_precio = df_sem_act["Anotaciones"].astype(str).str.contains("preci", case=False, na=False)
                cols_p = [c for c in ["Fecha", "Técnico/a", "Agricultor/a", "Género", "Anotaciones"] if c in df_sem_act.columns]
                tab_precios = df_sem_act[mask_precio][cols_p].copy()
                if "Fecha" in tab_precios.columns:
                    tab_precios["Fecha"] = tab_precios["Fecha"].dt.strftime("%Y-%m-%d")

            st.markdown(f"**Menciones a precios esta semana ({len(tab_precios)})**")
            if not tab_precios.empty:
                st.dataframe(tab_precios, use_container_width=True, hide_index=True)
            else:
                st.caption("Sin menciones a precios registradas en esta semana.")

            # 4. Agricultores de la base con > 30 días sin visita hasta el cierre de esa semana
            fecha_corte = sem_sel + pd.Timedelta(days=6)
            df_hasta_corte = df_inf[df_inf["Fecha"] <= fecha_corte]
            tab_retraso_30 = pd.DataFrame()
            if "Agricultor/a" in df_hasta_corte.columns and not df_hasta_corte.empty:
                ult_vis = (
                    df_hasta_corte.groupby("Agricultor/a", as_index=False)
                    .agg(
                        Ultima_Visita=("Fecha", "max"),
                        Tecnico=("Técnico/a", lambda s: s.dropna().iloc[-1] if "Técnico/a" in df_hasta_corte.columns and s.notna().any() else "-"),
                    )
                )
                ult_vis["Días sin visita"] = (fecha_corte - ult_vis["Ultima_Visita"]).dt.days
                ult_vis["Última visita"] = ult_vis["Ultima_Visita"].dt.strftime("%Y-%m-%d")
                tab_retraso_30 = (
                    ult_vis[ult_vis["Días sin visita"] > 30][["Agricultor/a", "Tecnico", "Última visita", "Días sin visita"]]
                    .rename(columns={"Tecnico": "Técnico/a"})
                    .sort_values("Días sin visita", ascending=False)
                )

            st.markdown(f"**Agricultores con más de 30 días sin visita ({len(tab_retraso_30)})**")
            if not tab_retraso_30.empty:
                st.dataframe(tab_retraso_30, use_container_width=True, hide_index=True)

            # 5. Texto formateado listo para copiar/enviar por WhatsApp o Email + Descarga Excel
            lineas_txt = [
                f"*INFORME SEMANAL DE TÉCNICOS*",
                f"Periodo: {opciones_sem[sem_sel]}",
                f"",
                f"• Total visitas: {tot_vis_act} ({diff_vis:+d} respecto a la semana anterior)",
                f"• Agricultores únicos visitados: {agr_unicos_act}",
                f"• Técnicos activos: {tec_activos}",
                f"",
                f"*DESGLOSE POR TÉCNICO:*",
            ]
            if not tab_tec.empty:
                for _, r in tab_tec.iterrows():
                    lineas_txt.append(f"- {r['Técnico/a']}: {r['Visitas']} visitas ({r['Agricultores']} agric.)")

            lineas_txt.append("")
            lineas_txt.append("*DESGLOSE POR CULTIVO:*")
            if not tab_gen.empty:
                for _, r in tab_gen.iterrows():
                    lineas_txt.append(f"- {r['Género']}: {r['Visitas']} visitas")

            lineas_txt.append("")
            lineas_txt.append(f"*ALERTAS DE PRECIO ({len(tab_precios)}):*")
            if not tab_precios.empty:
                for _, r in tab_precios.iterrows():
                    lineas_txt.append(f"- [{r.get('Fecha', '')}] {r.get('Agricultor/a', '')} ({r.get('Técnico/a', '')}): {r.get('Anotaciones', '')}")
            else:
                lineas_txt.append("- Sin menciones esta semana.")

            lineas_txt.append("")
            lineas_txt.append(f"*SEGUIMIENTO (>30 DÍAS SIN VISITA):* {len(tab_retraso_30)} agricultores.")

            texto_informe = "\n".join(lineas_txt)

            st.text_area(
                "Resumen listo para copiar y pegar (WhatsApp / Email)",
                value=texto_informe,
                height=220,
                key="txt_informe_semanal",
            )

            # Exportación multi-pestaña en Excel (.xlsx)
            buf_inf_xlsx = io.BytesIO()
            with pd.ExcelWriter(buf_inf_xlsx, engine="openpyxl") as writer:
                pd.DataFrame({
                    "Métrica": ["Periodo", "Total Visitas", "Variación vs Sem. Ant.", "Agricultores Únicos", "Técnicos Activos"],
                    "Valor": [opciones_sem[sem_sel], tot_vis_act, diff_vis, agr_unicos_act, tec_activos]
                }).to_excel(writer, index=False, sheet_name="Resumen")
                if not tab_tec.empty:
                    tab_tec.to_excel(writer, index=False, sheet_name="Por_Tecnico")
                if not tab_gen.empty:
                    tab_gen.to_excel(writer, index=False, sheet_name="Por_Cultivo")
                if not tab_precios.empty:
                    tab_precios.to_excel(writer, index=False, sheet_name="Alertas_Precio")
                if not tab_retraso_30.empty:
                    tab_retraso_30.to_excel(writer, index=False, sheet_name="Mas_30_Dias_Sin_Visita")
            buf_inf_xlsx.seek(0)

            st.download_button(
                label="Descargar Informe Completo (Excel)",
                data=buf_inf_xlsx.getvalue(),
                file_name=f"Informe_Tecnicos_{sem_sel.strftime('%Y_%m_%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_informe_semanal_xlsx",
            )
# ---------------------------------------------------------
# 6. VISTA B: PRODUCCIÓN Y CONFECCIÓN (HOJA1 / PRODUCCION EJIDO)
# ---------------------------------------------------------
elif cfg["tipo"] == "produccion":
    df = limpiar_produccion(df_raw)
    st.title("Cuadro de Mandos Producción")
    st.caption("Coste medio de mano de obra, estimado y desviaciones")

    col_familia = buscar_columna(df, ["FAMILIA", "GÉNERO", "PRODUCTO", "ARTÍCULO", "GENERO"])
    col_confeccion = buscar_columna(df, ["CONFECCION", "CONFECCIÓN", "TIPO CONFECCION", "TIPO CONFECCIÓN"])
    col_jefa = buscar_columna(
        df,
        ["JEFA DE LINEA", "JEFE DE LINEA", "RESPONSABLE LINEA", "RESPONSABLE", "ENCARGADA"],
    )
    col_coste_mo = buscar_columna(df, ["COSTE MO"])
    col_coste_est = buscar_columna(df, ["Coste Mo Estimado", "COSTE MO ESTIMADO"])
    col_desv = buscar_columna(df, ["DESVIACION", "DESVIACIÓN", "DESVIACION MO", "DESVIACIÓN MO"])

    with st.expander("Filtros", expanded=False):
        f1, f2 = st.columns(2)

        with f1:
            if "Campaña" in df.columns and df["Campaña"].notna().any():
                if "FECHA" in df.columns:
                    campanas = (
                        df.dropna(subset=["Campaña"])
                        .groupby("Campaña")["FECHA"]
                        .max()
                        .sort_values(ascending=True)
                        .index.tolist()
                    )
                else:
                    campanas = sorted(df["Campaña"].dropna().unique())
                ultima_campana = [campanas[-1]] if campanas else []
                campanas_sel = st.multiselect("Campaña", campanas, default=ultima_campana)
                if campanas_sel:
                    df = df[df["Campaña"].isin(campanas_sel)]

        with f2:
            if "Semana" in df.columns and df["Semana"].notna().any():
                if "FECHA" in df.columns:
                    semanas = (
                        df.dropna(subset=["Semana"])
                        .assign(Semana_int=lambda d: d["Semana"].astype(int))
                        .groupby("Semana_int")["FECHA"]
                        .max()
                        .sort_values(ascending=True)
                        .index.tolist()
                    )
                else:
                    semanas = sorted(df["Semana"].dropna().astype(int).unique())
                semanas_sel = st.multiselect("Semana", semanas, default=[])
                if semanas_sel:
                    df = df[df["Semana"].isin(semanas_sel)]

        f3, f4 = st.columns(2)
        with f3:
            if col_familia and df[col_familia].notna().any():
                familias = sorted(df[col_familia].dropna().unique())
                familias_sel = st.multiselect("Familia de producto", familias, default=[])
                if familias_sel:
                    df = df[df[col_familia].isin(familias_sel)]

        with f4:
            if col_confeccion and df[col_confeccion].notna().any():
                confecciones = sorted(df[col_confeccion].dropna().unique())
                confecciones_sel = st.multiselect("Confección", confecciones, default=[])
                if confecciones_sel:
                    df = df[df[col_confeccion].isin(confecciones_sel)]

        f5, f6 = st.columns(2)
        with f5:
            if "LINEA PRODUCCIÓN" in df.columns and df["LINEA PRODUCCIÓN"].notna().any():
                lineas = sorted(df["LINEA PRODUCCIÓN"].dropna().unique())
                lineas_sel = st.multiselect("Línea de producción", lineas, default=[])
                if lineas_sel:
                    df = df[df["LINEA PRODUCCIÓN"].isin(lineas_sel)]

        with f6:
            if col_jefa and df[col_jefa].notna().any():
                jefas = sorted(df[col_jefa].dropna().unique())
                jefas_sel = st.multiselect("Jefa de línea", jefas, default=[])
                if jefas_sel:
                    df = df[df[col_jefa].isin(jefas_sel)]

    st.caption(f"Registros filtrados: {len(df):,}")
    if df.empty:
        st.warning("No hay registros que coincidan con los filtros seleccionados.")
        st.stop()

    col_personal = buscar_columna(
        df,
        ["PERSONAL", "OPERARIOS", "TRABAJADORES", "N PERSONAL", "Nº PERSONAL", "NUM PERSONAL"],
    )
    if col_personal:
        if "FECHA" in df.columns:
            personal_diario = df.groupby("FECHA")[col_personal].max()
            personal_val = personal_diario.mean() if not personal_diario.empty else 0.0
            etiqueta_personal = "Media Personal / Día"
        else:
            personal_val = df[col_personal].mean() if not df.empty else 0.0
            etiqueta_personal = "Media Personal"
    else:
        personal_val = df[col_jefa].nunique() if col_jefa else 0.0
        etiqueta_personal = "Personal / Responsables"

    kg_conf = df["TOTAL KG CONFECCIONADOS"].sum() if "TOTAL KG CONFECCIONADOS" in df.columns else 0.0
    imp_tot = df["TOTAL IMPORTES"].sum() if "TOTAL IMPORTES" in df.columns else 0.0
    coste_medio_mo_kg = (imp_tot / kg_conf) if kg_conf > 0 else 0.0

    k1, k2 = st.columns(2)
    k1.metric(etiqueta_personal, f"{personal_val:,.1f}")
    k2.metric("Total Kg Confeccionados", f"{kg_conf:,.0f} kg")

    k3, k4 = st.columns(2)
    k3.metric("Total Importes", f"{imp_tot:,.2f} €")
    k4.metric("Coste Medio MO (€/kg)", f"{coste_medio_mo_kg:,.3f} €/kg")

    st.divider()

    g1, g2 = st.columns(2)

    with g1:
        if col_familia and "TOTAL IMPORTES" in df.columns and "TOTAL KG CONFECCIONADOS" in df.columns:
            df_fam = calcular_coste_medio_agrupado(
                df, col_familia, nombre_metrica="Coste Medio MO (€/kg)"
            ).sort_values("Coste Medio MO (€/kg)", ascending=False)
            if HAS_PLOTLY:
                fig_fam = px.bar(
                    df_fam,
                    x=col_familia,
                    y="Coste Medio MO (€/kg)",
                    title="Coste medio MO por familia (€/kg)",
                    text_auto=".3f",
                )
                render_plotly_responsive(fig_fam, height=320)
            else:
                st.subheader("Coste medio MO por familia (€/kg)")
                st.bar_chart(df_fam.set_index(col_familia)["Coste Medio MO (€/kg)"])
        else:
            st.info("No se encuentran columnas de familia, TOTAL IMPORTES o TOTAL KG CONFECCIONADOS.")

    with g2:
        if col_jefa and "TOTAL IMPORTES" in df.columns and "TOTAL KG CONFECCIONADOS" in df.columns:
            df_jefa = calcular_coste_medio_agrupado(
                df, col_jefa, nombre_metrica="Coste Medio MO (€/kg)"
            ).sort_values("Coste Medio MO (€/kg)", ascending=False)
            if HAS_PLOTLY:
                fig_jefa = px.bar(
                    df_jefa,
                    x=col_jefa,
                    y="Coste Medio MO (€/kg)",
                    title="Coste medio MO por jefa de línea (€/kg)",
                    text_auto=".3f",
                )
                render_plotly_responsive(fig_jefa, height=320)
            else:
                st.subheader("Coste medio MO por jefa de línea (€/kg)")
                st.bar_chart(df_jefa.set_index(col_jefa)["Coste Medio MO (€/kg)"])
        else:
            st.info("No se encuentra columna de jefa/responsable de línea.")

    st.divider()

    g3, g4 = st.columns(2)

    with g3:
        if "FECHA" in df.columns and "TOTAL IMPORTES" in df.columns and "TOTAL KG CONFECCIONADOS" in df.columns:
            df["Semana_inicio"] = (
                df["FECHA"].dt.to_period("W").apply(lambda r: r.start_time.strftime("%Y-%m-%d"))
            )
            df_sem = calcular_coste_medio_agrupado(
                df, "Semana_inicio", nombre_metrica="Coste Medio MO (€/kg)"
            ).sort_values("Semana_inicio")
            if HAS_PLOTLY:
                fig_sem_mo = px.line(
                    df_sem,
                    x="Semana_inicio",
                    y="Coste Medio MO (€/kg)",
                    markers=True,
                    title="Coste medio MO semanal (€/kg)",
                    labels={"Semana_inicio": "Semana"},
                )
                render_plotly_responsive(fig_sem_mo, height=320)
            else:
                st.subheader("Coste medio MO semanal (€/kg)")
                st.line_chart(df_sem.set_index("Semana_inicio")["Coste Medio MO (€/kg)"])

    with g4:
        if "FECHA" in df.columns and "TOTAL IMPORTES" in df.columns and "TOTAL KG CONFECCIONADOS" in df.columns:
            modo_comp = st.radio(
                "Eje comparativa interanual",
                options=["Mes", "Semana del año"],
                horizontal=True,
                index=0,
            )
            df["Año"] = df["FECHA"].dt.year.astype(str)
            if modo_comp == "Mes":
                df["Tramo_anual"] = df["FECHA"].dt.strftime("%m")
                etiqueta_tramo = "Mes (01-12)"
            else:
                df["Tramo_anual"] = df["FECHA"].dt.isocalendar().week.astype(str).str.zfill(2)
                etiqueta_tramo = "Semana del año"

            df_inter = calcular_coste_medio_agrupado(
                df, ["Tramo_anual", "Año"], nombre_metrica="Coste Medio MO (€/kg)"
            ).sort_values(["Tramo_anual", "Año"])

            if HAS_PLOTLY:
                fig_inter = px.line(
                    df_inter,
                    x="Tramo_anual",
                    y="Coste Medio MO (€/kg)",
                    color="Año",
                    markers=True,
                    title="Coste medio MO vs. años anteriores (€/kg)",
                    labels={"Tramo_anual": etiqueta_tramo},
                )
                render_plotly_responsive(fig_inter, height=300, rotar_x=False)
            else:
                st.subheader("Coste medio MO vs. años anteriores (€/kg)")
                piv_inter = df_inter.pivot(
                    index="Tramo_anual", columns="Año", values="Coste Medio MO (€/kg)"
                )
                st.line_chart(piv_inter)

    st.divider()

    st.subheader("Desviaciones globales por familia y confección")
    if col_familia and col_confeccion and "TOTAL KG CONFECCIONADOS" in df.columns:
        df_desv_base = df.dropna(subset=[col_familia, col_confeccion]).copy()
        if not df_desv_base.empty:
            df_desv_base["_kg"] = df_desv_base["TOTAL KG CONFECCIONADOS"]
            df_desv_base["_imp"] = (
                df_desv_base["TOTAL IMPORTES"] if "TOTAL IMPORTES" in df_desv_base.columns else 0.0
            )
            df_desv_base["_est_pond"] = (
                df_desv_base[col_coste_est] * df_desv_base["_kg"]
                if col_coste_est
                else 0.0
            )
            df_desv_base["_real_pond"] = (
                df_desv_base[col_coste_mo] * df_desv_base["_kg"]
                if col_coste_mo
                else df_desv_base["_imp"]
            )
            df_desv_base["_desv_pond"] = (
                df_desv_base[col_desv] * df_desv_base["_kg"]
                if col_desv
                else (df_desv_base["_real_pond"] - df_desv_base["_est_pond"])
            )

            tabla_desv = (
                df_desv_base.groupby([col_familia, col_confeccion], as_index=False)
                .agg(
                    Kg_Confeccionados=("_kg", "sum"),
                    Importes_Totales=("_imp", "sum"),
                    Real_Pond=("_real_pond", "sum"),
                    Est_Pond=("_est_pond", "sum"),
                    Desv_Pond=("_desv_pond", "sum"),
                )
            )
            tabla_desv["Coste Real (€/kg)"] = tabla_desv.apply(
                lambda r: (r["Importes_Totales"] / r["Kg_Confeccionados"])
                if r["Kg_Confeccionados"] > 0
                else 0.0,
                axis=1,
            )
            tabla_desv["Coste Estimado (€/kg)"] = tabla_desv.apply(
                lambda r: (r["Est_Pond"] / r["Kg_Confeccionados"])
                if r["Kg_Confeccionados"] > 0
                else 0.0,
                axis=1,
            )
            tabla_desv["Desviación Global (€/kg)"] = tabla_desv.apply(
                lambda r: (r["Desv_Pond"] / r["Kg_Confeccionados"])
                if r["Kg_Confeccionados"] > 0
                else 0.0,
                axis=1,
            )
            tabla_desv["Desviación (%)"] = tabla_desv.apply(
                lambda r: ((r["Desviación Global (€/kg)"] / r["Coste Estimado (€/kg)"]) * 100)
                if r["Coste Estimado (€/kg)"] > 0
                else 0.0,
                axis=1,
            )
            tabla_desv = tabla_desv.sort_values("Desviación Global (€/kg)", ascending=True)
            tabla_desv["Familia_Confeccion"] = (
                tabla_desv[col_familia].astype(str) + " — " + tabla_desv[col_confeccion].astype(str)
            )

            if HAS_PLOTLY:
                altura_desv = max(300, len(tabla_desv) * 34)
                fig_desv = px.bar(
                    tabla_desv,
                    y="Familia_Confeccion",
                    x="Desviación Global (€/kg)",
                    color=col_confeccion,
                    orientation="h",
                    title="Desviación global real vs. estimado (€/kg)",
                    text_auto=".3f",
                    labels={
                        "Familia_Confeccion": "",
                        "Desviación Global (€/kg)": "Desviación (€/kg)",
                    },
                )
                render_plotly_responsive(fig_desv, height=altura_desv, rotar_x=False)
            else:
                st.bar_chart(tabla_desv.set_index("Familia_Confeccion")["Desviación Global (€/kg)"])

            tabla_desv_vista = tabla_desv.sort_values("Desviación Global (€/kg)", ascending=False)
            cols_tabla_desv = [
                col_familia,
                col_confeccion,
                "Kg_Confeccionados",
                "Coste Estimado (€/kg)",
                "Coste Real (€/kg)",
                "Desviación Global (€/kg)",
                "Desviación (%)",
            ]
            st.dataframe(
                tabla_desv_vista[cols_tabla_desv].style.format({
                    "Kg_Confeccionados": "{:,.0f}",
                    "Coste Estimado (€/kg)": "{:,.3f}",
                    "Coste Real (€/kg)": "{:,.3f}",
                    "Desviación Global (€/kg)": "{:+,.3f}",
                    "Desviación (%)": "{:+,.1f}%",
                }),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("No hay datos de familia y confección con los filtros actuales.")
    else:
        st.info("No se encuentran las columnas de familia, confección o TOTAL KG CONFECCIONADOS.")

    cols_prioritarias_prod = [
        c for c in [
            "FECHA", "Semana", "Campaña", col_familia, col_confeccion,
            "LINEA PRODUCCIÓN", col_jefa, "TOTAL KG CONFECCIONADOS",
            "TOTAL IMPORTES", col_coste_mo, col_coste_est, col_desv
        ]
        if c and c in df.columns
    ]
    cols_detalle_prod = list(dict.fromkeys(cols_prioritarias_prod + list(df.columns)))

    with st.expander("Detalle de producción filtrada", expanded=False):
        st.dataframe(df[cols_detalle_prod], use_container_width=True, hide_index=True)


# ---------------------------------------------------------
# 6B. VISTA MUESTREOS (RCC / RC / RCE)
# ---------------------------------------------------------
elif cfg["tipo"] == "muestreos":
    df = limpiar_muestreos(df_raw)
    st.title("Cuadro de Mandos Muestreos")
    st.caption("Recepciones RCC (La Cañada), RC (ACL) y RCE (El Ejido)")

    with st.expander("Filtros", expanded=True):
        f1, f2, f3 = st.columns(3)
        with f1:
            series_disp = sorted(df["SerieRecepcion"].dropna().unique())
            series_sel = st.multiselect(
                "Serie de recepción",
                options=series_disp,
                default=series_disp,
                key="mues_serie_rec",
            )
            if series_sel:
                df = df[df["SerieRecepcion"].isin(series_sel)]

        with f2:
            arts_disp = (
                sorted(df["NombreArticulo"].dropna().unique())
                if "NombreArticulo" in df.columns
                else []
            )
            arts_sel = st.multiselect(
                "Nombre de artículo",
                options=arts_disp,
                default=[],
                placeholder="Todos los artículos",
                key="mues_nombre_articulo",
            )
            if arts_sel:
                df = df[df["NombreArticulo"].isin(arts_sel)]

        with f3:
            provs_disp = (
                sorted(df["NombreProveedor"].dropna().unique())
                if "NombreProveedor" in df.columns
                else []
            )
            provs_sel = st.multiselect(
                "Nombre de proveedor",
                options=provs_disp,
                default=[],
                placeholder="Todos los proveedores",
                key="mues_nombre_proveedor",
            )
            if provs_sel:
                df = df[df["NombreProveedor"].isin(provs_sel)]

        f4, f5 = st.columns(2)
        with f4:
            tipos_disp = sorted(df["TipoClasif"].dropna().unique())
            tipos_sel = st.multiselect(
                "Clasificación",
                options=tipos_disp,
                default=[],
                placeholder="Todas las clasificaciones",
                key="mues_tipo_clasif",
            )
            if tipos_sel:
                df = df[df["TipoClasif"].isin(tipos_sel)]

        with f5:
            min_kg_prov = st.number_input(
                "Mínimo de kg para ranking de proveedores",
                min_value=0,
                max_value=500000,
                value=5000,
                step=1000,
                key="mues_min_kg_prov",
            )

    st.caption(f"Registros filtrados: {len(df):,}")
    if df.empty:
        st.warning("No hay muestreos que coincidan con los filtros seleccionados.")
        st.stop()

    with st.expander("Diagnóstico de clasificaciones en los datos cargados", expanded=False):
        s_diag = df["TipoClasif"].astype(str).str.strip()
        df_diag = (
            df.assign(_cl_norm=s_diag, _es_ii=_mascara_clasif_ii(df))
            .groupby(["_cl_norm", "_es_ii"], as_index=False)
            .agg(Filas=("KilosTotales", "count"), Kilos=("KilosTotales", "sum"))
            .sort_values("Kilos", ascending=False)
            .rename(columns={"_cl_norm": "Valor clasificación", "_es_ii": "Detectado como II"})
        )
        st.dataframe(df_diag, use_container_width=True, hide_index=True)

    total_kg = df["KilosTotales"].sum()
    res_clasif = (
        df.groupby("TipoClasif", as_index=False)["KilosTotales"]
        .sum()
        .sort_values("KilosTotales", ascending=False)
    )

    mask_ii = _mascara_clasif_ii(df)
    kg_ii_total = float(df.loc[mask_ii, "KilosTotales"].sum())
    pct_ii_total = (kg_ii_total / total_kg * 100) if total_kg > 0 else 0.0

    kg_destrio_total = float(
        df.loc[
            df["TipoClasif"].astype(str).str.upper().str.contains("DESTR", na=False),
            "KilosTotales",
        ].sum()
    )
    pct_destrio_total = (kg_destrio_total / total_kg * 100) if total_kg > 0 else 0.0

    k_cols = st.columns(3)
    k_cols[0].metric("Total Kilos", f"{total_kg:,.0f} kg")
    k_cols[1].metric("% II Total", f"{pct_ii_total:.2f}%", f"{kg_ii_total:,.0f} kg")
    k_cols[2].metric("% Destrío Total", f"{pct_destrio_total:.2f}%", f"{kg_destrio_total:,.0f} kg")

    st.divider()

    if "NombreArticulo" in df.columns and df["NombreArticulo"].notna().any():
        df_art_base = df.dropna(subset=["NombreArticulo"]).copy()
        df_art_base["_art_txt"] = df_art_base["NombreArticulo"].astype(str).str.strip()
        df_art_base = df_art_base[df_art_base["_art_txt"] != ""]
        if not df_art_base.empty:
            df_art_base["_es_destrio"] = (
                df_art_base["TipoClasif"].astype(str).str.upper().str.contains("DESTR", na=False)
            )
            df_art_base["_es_ii"] = _mascara_clasif_ii(df_art_base)

            tabla_art = (
                df_art_base.groupby("_art_txt", as_index=False)
                .agg(
                    Kg_Totales=("KilosTotales", "sum"),
                    Kg_Destrio=("KilosTotales", lambda s: s[df_art_base.loc[s.index, "_es_destrio"]].sum()),
                    Kg_II=("KilosTotales", lambda s: s[df_art_base.loc[s.index, "_es_ii"]].sum()),
                )
                .sort_values("Kg_Totales", ascending=False)
                .reset_index(drop=True)
            )
            tabla_art["% Destrío"] = (
                (tabla_art["Kg_Destrio"] / tabla_art["Kg_Totales"] * 100)
                .where(tabla_art["Kg_Totales"] > 0, 0.0)
            )
            tabla_art["% II"] = (
                (tabla_art["Kg_II"] / tabla_art["Kg_Totales"] * 100)
                .where(tabla_art["Kg_Totales"] > 0, 0.0)
            )
            tabla_art["% Destrío + II"] = tabla_art["% Destrío"] + tabla_art["% II"]
            tabla_art = tabla_art.rename(columns={"_art_txt": "Nombre de artículo"})

            st.subheader("Resumen por nombre de artículo (Kilos y % Destrío / II)")
            st.dataframe(
                tabla_art[
                    [
                        "Nombre de artículo",
                        "Kg_Totales",
                        "Kg_Destrio",
                        "% Destrío",
                        "Kg_II",
                        "% II",
                        "% Destrío + II",
                    ]
                ].rename(
                    columns={
                        "Kg_Totales": "Kg Totales",
                        "Kg_Destrio": "Kg Destrío",
                        "Kg_II": "Kg II",
                    }
                ).style.format({
                    "Kg Totales": "{:,.0f}",
                    "Kg Destrío": "{:,.0f}",
                    "% Destrío": "{:.2f}%",
                    "Kg II": "{:,.0f}",
                    "% II": "{:.2f}%",
                    "% Destrío + II": "{:.2f}%",
                }),
                use_container_width=True,
                hide_index=True,
            )
            st.divider()

    col_agr_mues = buscar_columna(
        df, ["NombreAgricultor", "Agricultor", "NombreProveedor", "Proveedor"]
    )
    if col_agr_mues and df[col_agr_mues].notna().any():
        df_agr_m_base = df.dropna(subset=[col_agr_mues]).copy()
        df_agr_m_base["_agr_txt"] = df_agr_m_base[col_agr_mues].astype(str).str.strip()
        df_agr_m_base = df_agr_m_base[df_agr_m_base["_agr_txt"] != ""]
        if not df_agr_m_base.empty:
            rank_agr_m = (
                df_agr_m_base.groupby("_agr_txt", as_index=False)
                .agg(
                    Muestreos=("KilosTotales", "count"),
                    Kilos=("KilosTotales", "sum"),
                )
                .sort_values("Kilos", ascending=False)
                .reset_index(drop=True)
            )
            rank_agr_m.insert(0, "Puesto", rank_agr_m.index + 1)
            rank_agr_m["% sobre el total"] = (
                (rank_agr_m["Kilos"] / total_kg * 100) if total_kg > 0 else 0.0
            )
            rank_agr_m = rank_agr_m.rename(columns={"_agr_txt": "Agricultor"})

            st.subheader("Ranking de agricultores por kilos y % sobre el total")
            st.dataframe(
                rank_agr_m[["Puesto", "Agricultor", "Muestreos", "Kilos", "% sobre el total"]].style.format({
                    "Kilos": "{:,.0f}",
                    "% sobre el total": "{:.2f}%",
                }),
                use_container_width=True,
                hide_index=True,
            )

    st.divider()

    prov_res = pd.DataFrame()
    if "NombreProveedor" in df.columns and df["NombreProveedor"].notna().any():
        df_p_base = df.dropna(subset=["NombreProveedor"]).copy()
        prov_res = df_p_base.groupby("NombreProveedor", as_index=False).agg(
            Registros=("KilosTotales", "count"),
            Kg_Total=("KilosTotales", "sum"),
            Kg_Destrio=("KilosTotales", lambda s: s[df_p_base.loc[s.index, "TipoClasif"].str.upper().str.contains("DESTR", na=False)].sum()),
            Kg_II=("KilosTotales", lambda s: s[_mascara_clasif_ii(df_p_base).loc[s.index]].sum()),
        )
        prov_res["% Destrío"] = (
            (prov_res["Kg_Destrio"] / prov_res["Kg_Total"] * 100)
            .where(prov_res["Kg_Total"] > 0, 0.0)
        )
        prov_res["% Destrío + II"] = (
            ((prov_res["Kg_Destrio"] + prov_res["Kg_II"]) / prov_res["Kg_Total"] * 100)
            .where(prov_res["Kg_Total"] > 0, 0.0)
        )

        prov_rank = prov_res[prov_res["Kg_Total"] >= min_kg_prov].copy()
        if prov_rank.empty:
            prov_rank = prov_res.copy()

        mejores_prov = prov_rank.sort_values(
            ["% Destrío + II", "Kg_Total"], ascending=[True, False]
        ).head(10)
        peores_prov = prov_rank.sort_values(
            ["% Destrío + II", "Kg_Total"], ascending=[False, False]
        ).head(10)

        st.subheader(f"Mejores y peores proveedores (criterio: % Destrío + II, mín. {min_kg_prov:,.0f} kg)")
        c_best, c_worst = st.columns(2)

        with c_best:
            st.markdown("**Top 10 Mejores proveedores (menor % Destrío + II)**")
            st.dataframe(
                mejores_prov[
                    ["NombreProveedor", "Kg_Total", "% Destrío", "% Destrío + II", "Kg_Destrio", "Kg_II"]
                ].style.format({
                    "Kg_Total": "{:,.0f}",
                    "% Destrío": "{:.2f}%",
                    "% Destrío + II": "{:.2f}%",
                    "Kg_Destrio": "{:,.0f}",
                    "Kg_II": "{:,.0f}",
                }),
                use_container_width=True,
                hide_index=True,
            )

        with c_worst:
            st.markdown("**Top 10 Peores proveedores (mayor % Destrío + II)**")
            st.dataframe(
                peores_prov[
                    ["NombreProveedor", "Kg_Total", "% Destrío", "% Destrío + II", "Kg_Destrio", "Kg_II"]
                ].style.format({
                    "Kg_Total": "{:,.0f}",
                    "% Destrío": "{:.2f}%",
                    "% Destrío + II": "{:.2f}%",
                    "Kg_Destrio": "{:,.0f}",
                    "Kg_II": "{:,.0f}",
                }),
                use_container_width=True,
                hide_index=True,
            )

    st.divider()
    g1, g2 = st.columns(2)
    with g1:
        res_serie = df.groupby(["SerieRecepcion", "TipoClasif"], as_index=False)["KilosTotales"].sum()
        if HAS_PLOTLY:
            fig_s = px.bar(
                res_serie,
                x="SerieRecepcion",
                y="KilosTotales",
                color="TipoClasif",
                barmode="stack",
                title="Kilos por serie de recepción y clasificación",
                labels={"SerieRecepcion": "Serie de recepción", "KilosTotales": "Kilos"},
            )
            render_plotly_responsive(fig_s, height=330)
        else:
            st.bar_chart(res_serie.pivot(index="SerieRecepcion", columns="TipoClasif", values="KilosTotales").fillna(0))

    with g2:
        if not prov_res.empty:
            top_kg_prov = prov_res.sort_values("Kg_Total", ascending=False).head(10)
            if HAS_PLOTLY:
                fig_p = px.bar(
                    top_kg_prov.sort_values("Kg_Total", ascending=True),
                    x="Kg_Total",
                    y="NombreProveedor",
                    orientation="h",
                    text_auto=".2s",
                    title="Top 10 proveedores por kilos totales",
                    labels={"NombreProveedor": "", "Kg_Total": "Kilos totales"},
                )
                render_plotly_responsive(fig_p, height=330, rotar_x=False)
            else:
                st.bar_chart(top_kg_prov.set_index("NombreProveedor")["Kg_Total"])

    with st.expander("Detalle de muestreos filtrados", expanded=False):
        busq_m = st.text_input("Buscar en el detalle", key="buscador_detalle_muestreos").strip()
        cols_m = [
            c for c in [
                "FechaRecepcion", "Semana", "SerieRecepcion", "Recepcion", "Partida",
                "NombreArticulo", "TipoClasif", "clasificacion", "NombreProveedor",
                "KilosTotales", "Porcentaje", "mediaperiodo", "Desviacion"
            ]
            if c in df.columns
        ]
        df_det = df[cols_m].copy()
        if busq_m:
            mask_m = df_det.astype(str).apply(lambda c: c.str.contains(busq_m, case=False, na=False, regex=False)).any(axis=1)
            df_det = df_det[mask_m]
        st.dataframe(df_det, use_container_width=True, hide_index=True)


# ---------------------------------------------------------
# 6C. VISTA PRECIOS DE COMPRA (COMPRAS_ACL)
# ---------------------------------------------------------
elif cfg["tipo"] == "compras_acl":
    df = limpiar_compras_acl(df_raw)
    st.title("Cuadro de Mandos · Precios de Compra")
    st.caption("Albaranes de compra (compras_acl): importes, % descuento/comisión (objetivo ~12%) y precios medios por semana")

    cols_req = {
        "Tercero_Compra": None,
        "Tipo_Tercero": "Sin clasificar",
        "Articulo_Compra": None,
        "Semana_Calc": None,
        "Kg_Compra": 0.0,
        "Importe_Bruto": 0.0,
        "Base_Imponible": 0.0,
        "Mozos": 0.0,
        "Dto_Importe": 0.0,
        "Porte_Agricultor": 0.0,
    }
    for col, default_val in cols_req.items():
        if col not in df.columns:
            df[col] = default_val

    for col_num in ["Kg_Compra", "Importe_Bruto", "Base_Imponible", "Mozos", "Dto_Importe", "Porte_Agricultor"]:
        df[col_num] = pd.to_numeric(df[col_num], errors="coerce").fillna(0.0)

    with st.expander("Filtros", expanded=True):
        f1, f2, f3 = st.columns(3)
        with f1:
            terceros_disp = sorted(df["Tercero_Compra"].dropna().astype(str).unique())
            terceros_sel = st.multiselect(
                "Agricultor / Empresa",
                options=terceros_disp,
                default=[],
                placeholder="Todos",
                key="comp_tercero",
            )
            if terceros_sel:
                df = df[df["Tercero_Compra"].astype(str).isin(terceros_sel)]

        with f2:
            tipos_disp = sorted(df["Tipo_Tercero"].dropna().astype(str).unique())
            tipos_sel = st.multiselect(
                "Tipo (Agricultor / Empresa)",
                options=tipos_disp,
                default=[],
                placeholder="Todos",
                key="comp_tipo",
            )
            if tipos_sel:
                df = df[df["Tipo_Tercero"].astype(str).isin(tipos_sel)]

        with f3:
            arts_disp = sorted(df["Articulo_Compra"].dropna().astype(str).unique())
            arts_sel = st.multiselect(
                "Artículo / Producto",
                options=arts_disp,
                default=[],
                placeholder="Todos",
                key="comp_art",
            )
            if arts_sel:
                df = df[df["Articulo_Compra"].astype(str).isin(arts_sel)]

        f4, f5, f6 = st.columns(3)
        with f4:
            semanas_num = pd.to_numeric(df["Semana_Calc"], errors="coerce").dropna().astype(int)
            semanas_disp = sorted(semanas_num.unique())
            semanas_sel = st.multiselect(
                "Semana",
                options=semanas_disp,
                default=[],
                placeholder="Todas las semanas",
                key="comp_sem",
            )
            if semanas_sel:
                df = df[pd.to_numeric(df["Semana_Calc"], errors="coerce").isin(semanas_sel)]

        with f5:
            objetivo_dto = st.number_input(
                "Objetivo comisión / % Dto (%)",
                min_value=0.0,
                max_value=50.0,
                value=12.0,
                step=0.5,
                key="comp_obj_dto",
            )

        with f6:
            base_precio_tercero = st.selectbox(
                "Base Precio Medio (terceros)",
                options=["Base Imponible", "Importe Bruto", "Neto (Base - Dto - Porte)"],
                index=0,
                key="comp_base_pm",
            )

    st.caption(f"Albaranes filtrados: {len(df):,}")
    if df.empty:
        st.warning("No hay albaranes de compra que coincidan con los filtros.")
        st.stop()

    total_kg_c = float(df["Kg_Compra"].sum())
    total_bruto = float(df["Importe_Bruto"].sum())
    total_base = float(df["Base_Imponible"].sum())
    total_mozos = float(df["Mozos"].sum())
    total_dto = float(df["Dto_Importe"].sum())
    total_porte = float(df["Porte_Agricultor"].sum())
    total_neto = total_base - abs(total_dto) - abs(total_porte)

    denom_global = total_bruto if abs(total_bruto) > 0 else total_base
    pct_dto_global = (abs(total_dto) / abs(denom_global) * 100.0) if abs(denom_global) > 0 else 0.0
    precio_medio_bruto = (total_bruto / total_kg_c) if total_kg_c > 0 else 0.0
    precio_medio_base = (total_base / total_kg_c) if total_kg_c > 0 else 0.0
    precio_medio_neto = (total_neto / total_kg_c) if total_kg_c > 0 else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Kg Comprados", f"{total_kg_c:,.0f} kg")
    k2.metric("Importe Bruto", f"{total_bruto:,.2f} €")
    k3.metric("Base Imponible", f"{total_base:,.2f} €")
    k4.metric(
        "% Dto / Comisión Global",
        f"{pct_dto_global:.2f}%",
        delta=f"{pct_dto_global - objetivo_dto:+.2f} pp vs {objetivo_dto:.1f}%",
    )

    k5, k6, k7, k8 = st.columns(4)
    k5.metric("Precio Medio Bruto", f"{precio_medio_bruto:,.3f} €/kg")
    k6.metric("Precio Medio Base", f"{precio_medio_base:,.3f} €/kg")
    k7.metric("Precio Medio Neto", f"{precio_medio_neto:,.3f} €/kg")
    k8.metric("Total Porte Agricultor", f"{total_porte:,.2f} €")

    st.caption(f"Total Mozos: {total_mozos:,.2f} € · Total Dto/Comisión: {total_dto:,.2f} €")
    st.divider()

    st.subheader("Control de % descuento / comisión por agricultor o empresa")
    if df["Tercero_Compra"].notna().any():
        df_t = df.dropna(subset=["Tercero_Compra"]).copy()
        res_tercero = (
            df_t.groupby(["Tercero_Compra", "Tipo_Tercero"], as_index=False, dropna=False)
            .agg(
                Albaranes=("Kg_Compra", "count"),
                Kg=("Kg_Compra", "sum"),
                Bruto=("Importe_Bruto", "sum"),
                Base=("Base_Imponible", "sum"),
                Mozos=("Mozos", "sum"),
                Dto=("Dto_Importe", "sum"),
                Porte=("Porte_Agricultor", "sum"),
            )
        )
        res_tercero["Neto"] = res_tercero["Base"] - res_tercero["Dto"].abs() - res_tercero["Porte"].abs()
        denom_t = res_tercero["Bruto"].where(res_tercero["Bruto"].abs() > 0, res_tercero["Base"])
        res_tercero["% Dto Real"] = (res_tercero["Dto"].abs() / denom_t.abs() * 100.0).where(denom_t.abs() > 0, 0.0)

        kg_safe_t = res_tercero["Kg"].where(res_tercero["Kg"] > 0)
        res_tercero["% Mozos / Kg"] = (res_tercero["Mozos"].abs() / kg_safe_t * 100.0).fillna(0.0)
        res_tercero["% Porte / Kg"] = (res_tercero["Porte"].abs() / kg_safe_t * 100.0).fillna(0.0)
        res_tercero["Desv vs Obj (pp)"] = res_tercero["% Dto Real"] - objetivo_dto

        if base_precio_tercero == "Importe Bruto":
            numerador_pm = res_tercero["Bruto"]
        elif base_precio_tercero == "Neto (Base - Dto - Porte)":
            numerador_pm = res_tercero["Neto"]
        else:
            numerador_pm = res_tercero["Base"]

        res_tercero["Precio Medio (€/kg)"] = (numerador_pm / kg_safe_t).fillna(0.0)
        res_tercero["Tramo Dto"] = pd.cut(
            res_tercero["% Dto Real"],
            bins=[-1, 6.0, 10.0, 14.0, 100.0],
            labels=["Bajo (~4%)", "Intermedio (6-10%)", "Objetivo (~12%)", "Alto (>14%)"],
        )
        res_tercero = res_tercero.sort_values("Kg", ascending=False)

        df_vista_tercero = res_tercero[
            [
                "Tercero_Compra", "Tipo_Tercero", "Tramo Dto", "Albaranes", "Kg",
                "Bruto", "Base", "Neto", "Mozos", "% Mozos / Kg", "Dto", "% Dto Real",
                "Porte", "% Porte / Kg", "Desv vs Obj (pp)", "Precio Medio (€/kg)",
            ]
        ].rename(columns={"Tercero_Compra": "Agricultor / Empresa", "Tipo_Tercero": "Tipo"})

        def _resaltar_porte(row):
            if float(row["Porte"]) != 0.0:
                return ["background-color: #fef3c7; color: #78350f; font-weight: 600;"] * len(row)
            return [""] * len(row)

        st.caption("Las filas sombreadas en ámbar corresponden a agricultores/empresas con porte.")
        st.dataframe(
            df_vista_tercero.style.apply(_resaltar_porte, axis=1).format({
                "Kg": "{:,.0f}",
                "Bruto": "{:,.2f} €",
                "Base": "{:,.2f} €",
                "Neto": "{:,.2f} €",
                "Mozos": "{:,.2f} €",
                "% Mozos / Kg": "{:.2f}%",
                "Dto": "{:,.2f} €",
                "% Dto Real": "{:.2f}%",
                "Porte": "{:,.2f} €",
                "% Porte / Kg": "{:.2f}%",
                "Desv vs Obj (pp)": "{:+.2f} pp",
                "Precio Medio (€/kg)": "{:,.3f} €/kg",
            }),
            width="stretch",
            hide_index=True,
        )

        st.download_button(
            "Descargar resumen por tercero (CSV)",
            data=df_vista_tercero.to_csv(index=False).encode("utf-8-sig"),
            file_name="compras_acl_resumen_terceros.csv",
            mime="text/csv",
            key="dl_comp_terceros",
        )

        if HAS_PLOTLY:
            fig_dto_t = px.bar(
                res_tercero.head(20).sort_values("% Dto Real", ascending=True),
                x="% Dto Real",
                y="Tercero_Compra",
                color="Tramo Dto",
                orientation="h",
                text_auto=".1f",
                title=f"% Descuento / comisión por agricultor o empresa (referencia {objetivo_dto:.1f}%)",
                labels={"Tercero_Compra": "", "% Dto Real": "% Descuento"},
            )
            fig_dto_t.add_vline(x=objetivo_dto, line_dash="dash", line_color="#dc2626")
            render_plotly_responsive(fig_dto_t, height=max(320, min(20, len(res_tercero)) * 28), rotar_x=False)

    st.divider()

    st.subheader("Evolución semanal: precios medios y % descuento")
    semanas_validas = pd.to_numeric(df["Semana_Calc"], errors="coerce")
    if semanas_validas.notna().any():
        df_s = df.loc[semanas_validas.notna()].copy()
        df_s["Semana_int"] = semanas_validas.loc[semanas_validas.notna()].astype(int)
        res_sem = (
            df_s.groupby("Semana_int", as_index=False)
            .agg(
                Kg=("Kg_Compra", "sum"),
                Bruto=("Importe_Bruto", "sum"),
                Base=("Base_Imponible", "sum"),
                Mozos=("Mozos", "sum"),
                Dto=("Dto_Importe", "sum"),
                Porte=("Porte_Agricultor", "sum"),
            )
            .sort_values("Semana_int")
        )
        res_sem["Neto"] = res_sem["Base"] - res_sem["Dto"].abs() - res_sem["Porte"].abs()
        kg_s = res_sem["Kg"].where(res_sem["Kg"] > 0)
        res_sem["Precio Medio Bruto (€/kg)"] = (res_sem["Bruto"] / kg_s).fillna(0.0)
        res_sem["Precio Medio Base (€/kg)"] = (res_sem["Base"] / kg_s).fillna(0.0)
        res_sem["Precio Medio Neto (€/kg)"] = (res_sem["Neto"] / kg_s).fillna(0.0)
        denom_s = res_sem["Bruto"].where(res_sem["Bruto"].abs() > 0, res_sem["Base"])
        res_sem["% Dto Semana"] = (res_sem["Dto"].abs() / denom_s.abs() * 100.0).where(denom_s.abs() > 0, 0.0)

        g1, g2 = st.columns(2)
        with g1:
            if HAS_PLOTLY:
                fig_pm_s = px.line(
                    res_sem,
                    x="Semana_int",
                    y=["Precio Medio Bruto (€/kg)", "Precio Medio Base (€/kg)", "Precio Medio Neto (€/kg)"],
                    markers=True,
                    title="Precio medio semanal (€/kg)",
                    labels={"Semana_int": "Semana", "value": "€/kg"},
                )
                render_plotly_responsive(fig_pm_s, height=330, rotar_x=False)
            else:
                st.line_chart(
                    res_sem.set_index("Semana_int")[
                        ["Precio Medio Bruto (€/kg)", "Precio Medio Base (€/kg)", "Precio Medio Neto (€/kg)"]
                    ]
                )

        with g2:
            if HAS_PLOTLY:
                fig_dto_s = px.line(
                    res_sem,
                    x="Semana_int",
                    y="% Dto Semana",
                    markers=True,
                    title=f"% Descuento / comisión semanal (objetivo {objetivo_dto:.1f}%)",
                    labels={"Semana_int": "Semana", "% Dto Semana": "% Dto"},
                )
                fig_dto_s.add_hline(y=objetivo_dto, line_dash="dash", line_color="#dc2626")
                render_plotly_responsive(fig_dto_s, height=330, rotar_x=False)
            else:
                st.line_chart(res_sem.set_index("Semana_int")["% Dto Semana"])

        st.dataframe(
            res_sem.style.format({
                "Kg": "{:,.0f}",
                "Bruto": "{:,.2f} €",
                "Base": "{:,.2f} €",
                "Neto": "{:,.2f} €",
                "Mozos": "{:,.2f} €",
                "Dto": "{:,.2f} €",
                "Porte": "{:,.2f} €",
                "Precio Medio Bruto (€/kg)": "{:,.3f} €/kg",
                "Precio Medio Base (€/kg)": "{:,.3f} €/kg",
                "Precio Medio Neto (€/kg)": "{:,.3f} €/kg",
                "% Dto Semana": "{:.2f}%",
            }),
            width="stretch",
            hide_index=True,
        )

    with st.expander("Detalle de albaranes de compra (compras_acl)", expanded=False):
        busq_c = st.text_input("Buscar en el detalle", key="buscador_detalle_compras_acl").strip()
        cols_c = [
            c for c in [
                "Fecha_Compra", "Semana_Calc", "Tercero_Compra", "Tipo_Tercero", "Articulo_Compra",
                "Kg_Compra", "Importe_Bruto", "Base_Imponible", "Mozos", "Dto_Importe",
                "Porte_Agricultor", "Pct_Dto", "Precio_Bruto_Kg", "Precio_Base_Kg", "Precio_Neto_Kg",
            ]
            if c in df.columns
        ]
        df_det_c = df[cols_c].copy()
        if busq_c:
            mask_c = df_det_c.astype(str).apply(
                lambda col: col.str.contains(busq_c, case=False, na=False, regex=False)
            ).any(axis=1)
            df_det_c = df_det_c[mask_c]
        st.dataframe(df_det_c, width="stretch", hide_index=True)
        st.download_button(
            "Descargar detalle filtrado (CSV)",
            data=df_det_c.to_csv(index=False).encode("utf-8-sig"),
            file_name="compras_acl_detalle.csv",
            mime="text/csv",
            key="dl_comp_detalle",
        )






# ---------------------------------------------------------
# 7. VISTA C: PREVISIONES / ENTREGAS
# ---------------------------------------------------------
else:
    df = limpiar_entregas(df_raw)
    st.title("Cuadro de Mandos Previsiones")
    st.caption("Seguimiento de kilos previstos por producto, semana y fecha")

    df_campana_prev = df.copy()

    with st.expander("Filtros", expanded=False):
        f1, f2 = st.columns(2)

        with f1:
            if "Campaña" in df.columns and df["Campaña"].notna().any():
                if "Fecha_" in df.columns:
                    campanas = (
                        df.dropna(subset=["Campaña"])
                        .groupby("Campaña")["Fecha_"]
                        .max()
                        .sort_values(ascending=True)
                        .index.tolist()
                    )
                else:
                    campanas = sorted(df["Campaña"].dropna().unique())
                ultima_campana = [campanas[-1]] if campanas else []
                campanas_sel = st.multiselect("Campaña", campanas, default=ultima_campana)
                if campanas_sel:
                    df = df[df["Campaña"].isin(campanas_sel)]
                    df_campana_prev = df.copy()

        with f2:
            if "Semana" in df.columns and df["Semana"].notna().any():
                if "Fecha_" in df.columns:
                    semanas = (
                        df.dropna(subset=["Semana"])
                        .assign(Semana_int=lambda d: d["Semana"].astype(int))
                        .groupby("Semana_int")["Fecha_"]
                        .max()
                        .sort_values(ascending=True)
                        .index.tolist()
                    )
                else:
                    semanas = sorted(df["Semana"].dropna().astype(int).unique())
                ultima_semana = [semanas[-1]] if semanas else []
                semanas_sel = st.multiselect("Semana", semanas, default=ultima_semana)
                if semanas_sel:
                    df = df[df["Semana"].isin(semanas_sel)]

        f3, f4 = st.columns(2)
        with f3:
            if "Producto" in df.columns and df["Producto"].notna().any():
                productos = sorted(df["Producto"].dropna().unique())
                productos_sel = st.multiselect("Familia de producto", productos, default=[])
                if productos_sel:
                    df = df[df["Producto"].isin(productos_sel)]

        with f4:
            if "Gestion" in df.columns and df["Gestion"].notna().any():
                gestiones = sorted(df["Gestion"].dropna().unique())
                gestiones_sel = st.multiselect("Gestión", gestiones, default=[])
                if gestiones_sel:
                    df = df[df["Gestion"].isin(gestiones_sel)]

        f5, f6 = st.columns(2)
        with f5:
            if "Fecha_" in df.columns and df["Fecha_"].notna().any():
                min_fecha = df["Fecha_"].min().date()
                max_fecha = df["Fecha_"].max().date()
                rango_fecha = st.date_input(
                    "Fecha",
                    value=(min_fecha, max_fecha),
                    min_value=min_fecha,
                    max_value=max_fecha,
                )
                if isinstance(rango_fecha, tuple) and len(rango_fecha) == 2:
                    f_ini, f_fin = rango_fecha
                    df = df[(df["Fecha_"].dt.date >= f_ini) & (df["Fecha_"].dt.date <= f_fin)]
                elif isinstance(rango_fecha, tuple) and len(rango_fecha) == 1:
                    df = df[df["Fecha_"].dt.date >= rango_fecha[0]]

        with f6:
            if "Responsable" in df.columns and df["Responsable"].notna().any():
                responsables = sorted(df["Responsable"].dropna().unique())
                responsables_sel = st.multiselect("Responsable", responsables, default=[])
                if responsables_sel:
                    df = df[df["Responsable"].isin(responsables_sel)]

    st.caption(f"Registros filtrados: {len(df):,}")
    if df.empty:
        st.warning("No hay registros que coincidan con los filtros seleccionados.")
        st.stop()

    kg_prev = df["Kg"].sum() if "Kg" in df.columns else 0.0

    k1, _ = st.columns([1, 2])
    k1.metric("Total Kg Previstos", f"{kg_prev:,.0f} kg")

        # -----------------------------------------------------
    # TABLA: AGRICULTORES CON MÁS DE 7 DÍAS SIN PREVISIÓN
    # -----------------------------------------------------
    col_agr_prev = buscar_columna(
        df_campana_prev, ["Nombre", "Agricultor", "Agricultor/a", "Productor"]
    )
    # Buscar fecha de registro/creación de la previsión; si no existe, usar Fecha_ (día de entrega)
    col_fecha_reg = buscar_columna(
        df_campana_prev,
        [
            "Fecha_Registro", "Fecha registro", "Fecha alta", "Fecha_Alta",
            "Fecha creacion", "Fecha creación", "Fecha prevision", "Fecha previsión",
            "Fecha_",
        ],
    )

    if col_agr_prev and col_fecha_reg:
        df_base_prev = df_campana_prev.copy()
        df_base_prev["_fecha_ref_calc"] = pd.to_datetime(
            df_base_prev[col_fecha_reg], errors="coerce"
        ).dt.normalize()
        df_base_prev["_agr_limpio"] = (
            df_base_prev[col_agr_prev].fillna("").astype(str).str.strip()
        )
        df_base_prev = df_base_prev[
            (df_base_prev["_agr_limpio"] != "") & df_base_prev["_fecha_ref_calc"].notna()
        ].copy()

        # Si estamos usando Fecha_ (día de entrega), no contar entregas futuras como "días transcurridos"
        hoy_norm = pd.Timestamp.today().normalize()
        if col_fecha_reg == "Fecha_":
            df_base_prev = df_base_prev[df_base_prev["_fecha_ref_calc"] <= hoy_norm].copy()

        if not df_base_prev.empty:
            if "Kg" in df_base_prev.columns:
                df_base_prev["_kg_num"] = pd.to_numeric(
                    df_base_prev["Kg"], errors="coerce"
                ).fillna(0.0)
                agg_kg = ("_kg_num", "sum")
            else:
                agg_kg = ("_fecha_ref_calc", "count")

            fecha_ref_prev = hoy_norm

            resumen_prev_agr = (
                df_base_prev.groupby("_agr_limpio", as_index=False)
                .agg(
                    Ultima_Prevision=("_fecha_ref_calc", "max"),
                    Previsiones=("_fecha_ref_calc", "count"),
                    Kg_Acumulados=agg_kg,
                    Producto=(
                        "Producto",
                        lambda s: s.dropna().iloc[-1]
                        if "Producto" in df_base_prev.columns and s.notna().any()
                        else "-",
                    ),
                    Responsable=(
                        "Responsable",
                        lambda s: s.dropna().iloc[-1]
                        if "Responsable" in df_base_prev.columns and s.notna().any()
                        else "-",
                    ),
                )
                .rename(columns={"_agr_limpio": col_agr_prev})
            )
            resumen_prev_agr["Días sin previsión"] = (
                fecha_ref_prev - resumen_prev_agr["Ultima_Prevision"]
            ).dt.days
            resumen_prev_agr["Última previsión"] = (
                resumen_prev_agr["Ultima_Prevision"].dt.strftime("%Y-%m-%d")
            )
            resumen_prev_agr["Kg_Acumulados"] = resumen_prev_agr["Kg_Acumulados"].round(0)

            df_sin_prev_7d = (
                resumen_prev_agr[resumen_prev_agr["Días sin previsión"] > 7]
                .sort_values("Días sin previsión", ascending=False)
                .reset_index(drop=True)
            )

            if not df_sin_prev_7d.empty:
                st.warning(
                    f"Aviso: {len(df_sin_prev_7d)} agricultor(es) de la campaña llevan más de 7 días sin previsión."
                )
                cols_sin_prev = [
                    c
                    for c in [
                        col_agr_prev,
                        "Responsable",
                        "Producto",
                        "Última previsión",
                        "Días sin previsión",
                        "Previsiones",
                        "Kg_Acumulados",
                    ]
                    if c in df_sin_prev_7d.columns
                ]
                with st.expander(
                    "Agricultores con más de 7 días sin previsión", expanded=False
                ):
                    st.dataframe(
                        df_sin_prev_7d[cols_sin_prev].rename(
                            columns={"Kg_Acumulados": "Kg previstos"}
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )


    st.divider()

    if "Fecha_" in df.columns and "Kg" in df.columns and "Producto" in df.columns:
        c_g1, c_g2 = st.columns(2)
        with c_g1:
            granularidad_prev = st.radio(
                "Agrupación temporal",
                options=["Semana", "Día"],
                horizontal=True,
                index=0,
            )
        with c_g2:
            modo_barras = st.radio(
                "Tipo de barras",
                options=["Total por producto", "Desglosado por periodo"],
                horizontal=True,
                index=0,
            )

        if granularidad_prev == "Día":
            df["Periodo_prev"] = df["Fecha_"].dt.strftime("%Y-%m-%d")
            etiqueta_per = "Día"
        else:
            df["Periodo_prev"] = df["Fecha_"].dt.to_period("W").apply(
                lambda r: r.start_time.strftime("%Y-%m-%d")
            )
            etiqueta_per = "Semana (inicio)"

        df_prod_base = df.dropna(subset=["Producto"]).copy()

        if modo_barras == "Total por producto":
            df_prev_graf = (
                df_prod_base.groupby("Producto", as_index=False)["Kg"]
                .sum()
                .sort_values("Kg", ascending=False)
            )
            if HAS_PLOTLY:
                fig_prev = px.bar(
                    df_prev_graf,
                    x="Producto",
                    y="Kg",
                    text_auto=".2s",
                    title=f"Kg previstos por producto ({granularidad_prev.lower()})",
                    labels={"Producto": "Producto", "Kg": "Kg previstos"},
                )
                render_plotly_responsive(fig_prev, height=330)
            else:
                st.subheader(f"Kg previstos por producto ({granularidad_prev.lower()})")
                st.bar_chart(df_prev_graf.set_index("Producto")["Kg"])
        else:
            df_prev_graf = (
                df_prod_base.groupby(["Producto", "Periodo_prev"], as_index=False)["Kg"]
                .sum()
                .sort_values(["Kg", "Periodo_prev"], ascending=[False, True])
            )
            if HAS_PLOTLY:
                fig_prev_desg = px.bar(
                    df_prev_graf,
                    x="Producto",
                    y="Kg",
                    color="Periodo_prev",
                    barmode="group",
                    title=f"Kg previstos por producto y {granularidad_prev.lower()}",
                    labels={"Producto": "Producto", "Kg": "Kg previstos", "Periodo_prev": etiqueta_per},
                )
                render_plotly_responsive(fig_prev_desg, height=340)
            else:
                st.subheader(f"Kg previstos por producto y {granularidad_prev.lower()}")
                piv_prev = df_prev_graf.pivot(
                    index="Producto", columns="Periodo_prev", values="Kg"
                ).fillna(0)
                st.bar_chart(piv_prev)

    DIAS_SEMANA_ES = {
        0: "Lunes",
        1: "Martes",
        2: "Miércoles",
        3: "Jueves",
        4: "Viernes",
        5: "Sábado",
        6: "Domingo",
    }

    cols_visibles = [
        c for c in [
            "Fecha_", "dia_semana", "Producto", "Kg", "Semana", "Nombre",
            "Responsable", "Gestion", "Calibre", "Campaña", "Ubicacion", "Observaciones"
        ]
        if c in df.columns
    ]
    with st.expander("Detalle de previsiones", expanded=False):
        busqueda_prev = st.text_input(
            "Buscar en el detalle",
            placeholder="Escribe nombre, producto, responsable, ubicación o día...",
            key="buscador_detalle_previsiones",
        ).strip()

        df_detalle_prev = df[cols_visibles].copy()

        if "Fecha_" in df_detalle_prev.columns:
            fechas_dt = pd.to_datetime(df_detalle_prev["Fecha_"], errors="coerce")
            df_detalle_prev["Fecha_"] = fechas_dt.dt.date

            if "dia_semana" not in df_detalle_prev.columns:
                df_detalle_prev.insert(
                    df_detalle_prev.columns.get_loc("Fecha_") + 1,
                    "dia_semana",
                    fechas_dt.dt.dayofweek.map(DIAS_SEMANA_ES).fillna(""),
                )

        if busqueda_prev:
            mask_busqueda = (
                df_detalle_prev.astype(str)
                .apply(lambda col: col.str.contains(busqueda_prev, case=False, na=False, regex=False))
                .any(axis=1)
            )
            df_detalle_prev = df_detalle_prev[mask_busqueda]

        st.caption(f"Mostrando {len(df_detalle_prev):,} de {len(df):,} registros")
        st.dataframe(
            df_detalle_prev,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Fecha_": st.column_config.DateColumn("Fecha_", format="DD/MM/YYYY"),
                "dia_semana": st.column_config.TextColumn("Día de la semana"),
            },
        )


# ---------------------------------------------------------
# 4.6 CHAT CON EL AGENTE OPERATIVO (GEMINI)
# ---------------------------------------------------------
if "mensajes_agente" not in st.session_state:
    st.session_state["mensajes_agente"] = []


def _construir_contexto_chat() -> dict:
    resumen: dict = {
        "fuente_activa": fuente_seleccionada,
        "tipo_fuente_activa": cfg.get("tipo"),
        "filas_fuente_activa": len(df_raw),
        "columnas_fuente_activa": list(df_raw.columns),
    }

    if cfg.get("tipo") == "visitas":
        df_v = limpiar_visitas(df_raw)
        col_tec = buscar_columna(df_v, ["Técnico/a", "Tecnico/a", "Técnico", "Tecnico"])
        col_agr = buscar_columna(df_v, ["Agricultor/a", "Agricultor", "Nombre"])
        col_cult = buscar_columna(df_v, ["Género", "Genero", "Cultivo", "Producto"])
        col_anot = buscar_columna(df_v, ["Anotaciones", "Observaciones", "Comentarios", "Notas"])

        if "Fecha" in df_v.columns and not df_v.empty:
            f_max = pd.to_datetime(df_v["Fecha"], errors="coerce").max()
            resumen["fecha_max_visitas"] = f_max.strftime("%d/%m/%Y") if pd.notna(f_max) else None
            ult_7d = df_v[pd.to_datetime(df_v["Fecha"], errors="coerce") >= (f_max - pd.Timedelta(days=7))]
            resumen["visitas_ultimos_7d"] = len(ult_7d)
            if col_tec and not ult_7d.empty:
                resumen["visitas_7d_por_tecnico"] = ult_7d[col_tec].value_counts().head(15).to_dict()
            if col_cult and not ult_7d.empty:
                resumen["visitas_7d_por_cultivo"] = ult_7d[col_cult].value_counts().head(15).to_dict()
            if col_anot and not ult_7d.empty:
                anot_muestra = []
                for _, r in ult_7d.dropna(subset=[col_anot]).head(25).iterrows():
                    anot_muestra.append({
                        "fecha": pd.to_datetime(r["Fecha"]).strftime("%d/%m/%Y") if pd.notna(r["Fecha"]) else "",
                        "tecnico": r[col_tec] if col_tec else "",
                        "agricultor": r[col_agr] if col_agr else "",
                        "cultivo": r[col_cult] if col_cult else "",
                        "nota": str(r[col_anot])[:220],
                    })
                resumen["anotaciones_recientes"] = anot_muestra

    elif cfg.get("tipo") == "entregas":
        df_e = limpiar_entregas(df_raw)
        col_agr = buscar_columna(df_e, ["Nombre", "Agricultor", "Agricultor/a", "Productor"])
        col_resp = buscar_columna(df_e, ["Responsable", "Comercial"])
        if "Fecha_" in df_e.columns and not df_e.empty:
            f_max = pd.to_datetime(df_e["Fecha_"], errors="coerce").max()
            resumen["fecha_max_previsiones"] = f_max.strftime("%d/%m/%Y") if pd.notna(f_max) else None
        if col_agr:
            resumen["agricultores_unicos"] = int(df_e[col_agr].nunique())
        if col_resp:
            resumen["entregas_por_responsable"] = df_e[col_resp].value_counts().head(15).to_dict()
        for col_num in ["Kg", "Kg_Entregados", "Dif_Kg"]:
            if col_num in df_e.columns:
                resumen[f"suma_{col_num}"] = round(float(df_e[col_num].sum()), 2)

    elif cfg.get("tipo") == "produccion":
        df_p = limpiar_produccion(df_raw)
        if "TOTAL KG CONFECCIONADOS" in df_p.columns:
            resumen["total_kg_confeccionados"] = round(float(df_p["TOTAL KG CONFECCIONADOS"].sum()), 2)
        if "TOTAL IMPORTES" in df_p.columns:
            resumen["total_importes"] = round(float(df_p["TOTAL IMPORTES"].sum()), 2)
            if "TOTAL KG CONFECCIONADOS" in df_p.columns and resumen["total_kg_confeccionados"] > 0:
                resumen["coste_medio_eur_kg"] = round(
                    resumen["total_importes"] / resumen["total_kg_confeccionados"], 4
                )

    if "kanban_df" in st.session_state and not st.session_state["kanban_df"].empty:
        df_kb_ctx = st.session_state["kanban_df"]
        resumen["kanban_total_tareas"] = int(len(df_kb_ctx))
        resumen["kanban_por_estado"] = df_kb_ctx["ESTADO"].value_counts().to_dict() if "ESTADO" in df_kb_ctx.columns else {}
        resumen["kanban_muestra_tareas"] = (
            df_kb_ctx[["ID", "TEMA / ACCIÓN", "RESPONSABLE", "DEPARTAMENTO", "ESTADO"]]
            .head(25)
            .to_dict(orient="records")
        )

    return resumen


def _responder_agente(pregunta: str, historial: list[dict[str, str]], contexto: dict) -> str:
    api_key = st.secrets.get("GEMINI_API_KEY")
    if not api_key:
        return "Falta configurar `GEMINI_API_KEY` en `st.secrets` para usar el agente dentro de la app."

    client = genai.Client(api_key=api_key)
    instruccion = (
        "Eres el asistente de consulta del Coordinador General en un cuadro de mandos hortofrutícola. "
        "Responde en español, de forma directa, clara y operativa. "
        "Usa únicamente los datos del contexto proporcionado y el historial; si un dato exacto no está en el resumen, "
        "indícalo sin inventar cifras ni nombres."
    )

    historial_texto = "\n".join(
        f"{m['role'].upper()}: {m['content']}" for m in historial[-6:]
    )
    prompt = (
        f"{instruccion}\n\n"
        f"Contexto de datos actual (JSON):\n{json.dumps(contexto, ensure_ascii=False)}\n\n"
        f"Historial reciente:\n{historial_texto}\n\n"
        f"Pregunta actual del Coordinador: {pregunta}"
    )

    resp = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
    )
    return (resp.text or "No se pudo generar respuesta.").strip()


st.divider()
with st.expander("Preguntar al Agente Operativo", expanded=False):
    col_limpiar, _ = st.columns([1, 4])
    with col_limpiar:
        if st.button("Limpiar chat", key="btn_limpiar_chat_agente"):
            st.session_state["mensajes_agente"] = []
            st.rerun()

    for msg in st.session_state["mensajes_agente"]:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    pregunta_usuario = st.chat_input(
        "Ej.: ¿Qué técnico tiene menos visitas esta semana o qué se comenta en anotaciones?",
        key="input_chat_agente_operativo",
    )

    if pregunta_usuario:
        st.session_state["mensajes_agente"].append({"role": "user", "content": pregunta_usuario})
        with st.chat_message("user"):
            st.markdown(pregunta_usuario)

        with st.chat_message("assistant"):
            with st.spinner("Consultando datos..."):
                ctx = _construir_contexto_chat()
                respuesta = _responder_agente(
                    pregunta_usuario,
                    st.session_state["mensajes_agente"],
                    ctx,
                )
            st.markdown(respuesta)

        st.session_state["mensajes_agente"].append({"role": "assistant", "content": respuesta})

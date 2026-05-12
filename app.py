# =============================================================================
# app.py — Dashboard Interactivo de Respuestas de Google Forms
# Stack: Python + Streamlit + Pandas + Plotly + XlsxWriter + FPDF
# Hosting: Streamlit Community Cloud (100% gratuito)
# =============================================================================

import io
import pandas as pd
import plotly.express as px
import streamlit as st
from fpdf import FPDF

# =============================================================================
# CONFIGURACIÓN DE LA PÁGINA
# Debe ser la primera instrucción de Streamlit en el script.
# =============================================================================
st.set_page_config(
    page_title="Dashboard de Respuestas",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# =============================================================================
# ESTILOS CSS PERSONALIZADOS
# Inyectamos CSS directamente para mejorar la apariencia del dashboard.
# =============================================================================
st.markdown("""
<style>
    /* Fondo general y tipografía */
    html, body, [class*="css"] {
        font-family: 'Segoe UI', sans-serif;
    }
    /* Tarjetas de métricas */
    [data-testid="metric-container"] {
        background-color: #1e293b;
        border: 1px solid #334155;
        border-radius: 12px;
        padding: 16px 20px;
    }
    [data-testid="metric-container"] label {
        color: #94a3b8 !important;
        font-size: 0.85rem;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    [data-testid="metric-container"] [data-testid="stMetricValue"] {
        color: #f1f5f9 !important;
        font-size: 2rem;
        font-weight: 700;
    }
    /* Encabezado principal */
    .main-header {
        background: linear-gradient(135deg, #0f172a 0%, #1e3a5f 100%);
        border-radius: 16px;
        padding: 28px 32px;
        margin-bottom: 28px;
        border: 1px solid #2d4a6e;
    }
    .main-header h1 { color: #e2e8f0; margin: 0; font-size: 1.9rem; font-weight: 700; }
    .main-header p  { color: #94a3b8; margin: 6px 0 0; font-size: 0.95rem; }
    /* Divisores de sección */
    .section-title {
        font-size: 1.1rem;
        font-weight: 600;
        color: #cbd5e1;
        border-left: 4px solid #3b82f6;
        padding-left: 12px;
        margin: 28px 0 16px;
    }
    /* Badge de estado */
    .status-badge {
        display: inline-block;
        background: #14532d;
        color: #86efac;
        font-size: 0.75rem;
        font-weight: 600;
        padding: 3px 10px;
        border-radius: 20px;
        border: 1px solid #166534;
        margin-left: 10px;
        vertical-align: middle;
    }
</style>
""", unsafe_allow_html=True)


# =============================================================================
# 1. CARGA DE DATOS DESDE GOOGLE SHEETS (CSV PÚBLICO)
# =============================================================================
# INSTRUCCIONES PARA OBTENER TU URL:
#   1. Abre tu Google Sheets.
#   2. Archivo → Compartir → Publicar en la web.
#   3. En "Enlace", selecciona la hoja correcta y elige formato "CSV".
#   4. Copia la URL generada y pégala en GOOGLE_SHEET_CSV_URL (abajo).
#
# FORMATO ESPERADO DE LA URL:
#   https://docs.google.com/spreadsheets/d/TU_ID/pub?gid=0&single=true&output=csv
# =============================================================================

GOOGLE_SHEET_CSV_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "TU_ID_DE_HOJA_AQUI"          # ← ⚠️ REEMPLAZA ESTE VALOR
    "/pub?gid=0&single=true&output=csv"
)

# --- Columnas clave de tu formulario ---
# Ajusta estos nombres EXACTAMENTE como aparecen en la cabecera de tu hoja.
COL_TIMESTAMP   = "Marca temporal"      # Columna de fecha/hora de Google Forms
COL_CATEGORIA   = "Categoría"           # Columna que se usará para el gráfico de pastel
COL_CALIFICACION = "Calificación"       # Columna numérica para el gráfico de barras


@st.cache_data(ttl=300)  # Cachea los datos 5 minutos (300 segundos)
def cargar_datos(url: str) -> pd.DataFrame:
    """
    Descarga y parsea el CSV público de Google Sheets.
    El decorador @st.cache_data evita recargas innecesarias en cada interacción.
    Retorna un DataFrame de pandas o lanza un error descriptivo.
    """
    try:
        df = pd.read_csv(url)
        # Intentamos convertir la columna de timestamp si existe
        if COL_TIMESTAMP in df.columns:
            df[COL_TIMESTAMP] = pd.to_datetime(
                df[COL_TIMESTAMP], dayfirst=True, errors="coerce"
            )
        return df
    except Exception as e:
        raise ConnectionError(
            f"No se pudo cargar el archivo CSV.\n\n"
            f"Verifica que:\n"
            f"1. La URL en GOOGLE_SHEET_CSV_URL sea correcta.\n"
            f"2. La hoja esté publicada en la web (Archivo → Publicar en la web).\n\n"
            f"Error técnico: {e}"
        )


# =============================================================================
# 2. FUNCIONES DE EXPORTACIÓN
# =============================================================================

def generar_excel(df: pd.DataFrame) -> bytes:
    """
    Convierte el DataFrame a un archivo .xlsx en memoria usando XlsxWriter.
    Retorna bytes listos para st.download_button.
    """
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Respuestas")

        # Estilo básico: ajustar ancho de columnas automáticamente
        workbook  = writer.book
        worksheet = writer.sheets["Respuestas"]

        # Formato de encabezado
        fmt_header = workbook.add_format({
            "bold": True, "bg_color": "#1e3a5f",
            "font_color": "#FFFFFF", "border": 1,
        })
        # Formato de filas alternas
        fmt_even = workbook.add_format({"bg_color": "#f0f4f8"})

        for col_num, value in enumerate(df.columns):
            worksheet.write(0, col_num, value, fmt_header)
            # Ajuste de ancho basado en el contenido
            col_width = max(len(str(value)), df[df.columns[col_num]].astype(str).map(len).max())
            worksheet.set_column(col_num, col_num, min(col_width + 4, 40))

        # Colorear filas pares
        for row_num in range(1, len(df) + 1):
            if row_num % 2 == 0:
                worksheet.set_row(row_num, None, fmt_even)

    return buffer.getvalue()


def generar_pdf(df: pd.DataFrame, total: int, num_cols: int) -> bytes:
    """
    Genera un reporte PDF con métricas clave y una tabla de datos usando FPDF2.
    Retorna bytes listos para st.download_button.
    """
    pdf = FPDF(orientation="L", unit="mm", format="A4")  # Landscape para más columnas
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # --- Encabezado del reporte ---
    pdf.set_fill_color(30, 58, 95)           # Azul oscuro
    pdf.rect(0, 0, 297, 28, style="F")
    pdf.set_font("Helvetica", "B", 18)
    pdf.set_text_color(225, 232, 240)
    pdf.cell(0, 18, "Reporte de Respuestas - Google Forms", align="C", ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(148, 163, 184)
    from datetime import datetime
    pdf.cell(0, 8, f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", align="C", ln=True)

    # --- Sección de KPIs ---
    pdf.set_y(36)
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(30, 58, 95)
    pdf.cell(0, 8, "Resumen Ejecutivo", ln=True)
    pdf.set_draw_color(59, 130, 246)
    pdf.set_line_width(0.8)
    pdf.line(10, pdf.get_y(), 287, pdf.get_y())
    pdf.ln(3)

    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(50, 50, 50)
    pdf.cell(90, 7, f"  Total de Respuestas: {total}", border=1)
    pdf.cell(90, 7, f"  Columnas de Datos: {num_cols}", border=1)
    if COL_TIMESTAMP in df.columns and df[COL_TIMESTAMP].notna().any():
        fecha_min = df[COL_TIMESTAMP].min().strftime("%d/%m/%Y")
        fecha_max = df[COL_TIMESTAMP].max().strftime("%d/%m/%Y")
        pdf.cell(107, 7, f"  Rango: {fecha_min} – {fecha_max}", border=1)
    pdf.ln(12)

    # --- Tabla de datos ---
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_text_color(30, 58, 95)
    pdf.cell(0, 7, "Tabla Completa de Datos", ln=True)
    pdf.ln(2)

    # Calculamos ancho de columna dinámicamente
    page_width = 277  # A4 landscape - márgenes
    cols_to_show = list(df.columns[:10])  # Máximo 10 columnas en PDF
    col_w = page_width / len(cols_to_show)

    # Encabezados de tabla
    pdf.set_fill_color(59, 130, 246)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 7)
    for col in cols_to_show:
        pdf.cell(col_w, 7, str(col)[:20], border=1, fill=True)
    pdf.ln()

    # Filas de datos
    pdf.set_font("Helvetica", "", 7)
    for i, (_, row) in enumerate(df.iterrows()):
        if i >= 500:  # Límite de 500 filas para no generar PDFs enormes
            break
        fill = i % 2 == 0
        pdf.set_fill_color(240, 244, 248) if fill else pdf.set_fill_color(255, 255, 255)
        pdf.set_text_color(50, 50, 50)
        for col in cols_to_show:
            val = str(row[col]) if pd.notna(row[col]) else ""
            pdf.cell(col_w, 6, val[:22], border=1, fill=True)
        pdf.ln()

    # Nota al pie si hay más de 500 filas
    if len(df) > 500:
        pdf.set_font("Helvetica", "I", 7)
        pdf.set_text_color(150, 150, 150)
        pdf.cell(0, 6, f"* Se muestran las primeras 500 filas de {len(df)} totales. Descarga el Excel para ver todas.", ln=True)

    return bytes(pdf.output())


# =============================================================================
# 3. INTERFAZ PRINCIPAL DEL DASHBOARD
# =============================================================================

def main():

    # --- Encabezado ---
    st.markdown("""
    <div class="main-header">
        <h1>📊 Dashboard de Respuestas
            <span class="status-badge">● LIVE</span>
        </h1>
        <p>Visualización en tiempo real de las respuestas de Google Forms · Se actualiza cada 5 minutos</p>
    </div>
    """, unsafe_allow_html=True)

    # --- Carga de datos ---
    try:
        df = cargar_datos(GOOGLE_SHEET_CSV_URL)
    except ConnectionError as e:
        st.error(str(e))
        st.stop()

    if df.empty:
        st.warning("⚠️ La hoja de cálculo está vacía o no tiene datos aún.")
        st.stop()

    # ==========================================================================
    # BARRA LATERAL — FILTROS Y EXPORTACIONES
    # ==========================================================================
    with st.sidebar:
        st.markdown("## ⚙️ Controles")
        st.divider()

        # --- Filtro de fechas (si existe la columna) ---
        if COL_TIMESTAMP in df.columns and df[COL_TIMESTAMP].notna().any():
            st.markdown("**📅 Rango de Fechas**")
            fecha_min = df[COL_TIMESTAMP].min().date()
            fecha_max = df[COL_TIMESTAMP].max().date()
            rango = st.date_input(
                "Selecciona rango",
                value=(fecha_min, fecha_max),
                min_value=fecha_min,
                max_value=fecha_max,
                label_visibility="collapsed",
            )
            if isinstance(rango, (list, tuple)) and len(rango) == 2:
                df = df[
                    (df[COL_TIMESTAMP].dt.date >= rango[0]) &
                    (df[COL_TIMESTAMP].dt.date <= rango[1])
                ]

        # --- Filtro de categoría (si existe la columna) ---
        if COL_CATEGORIA in df.columns:
            st.markdown("**🏷️ Filtrar por Categoría**")
            opciones = ["Todas"] + sorted(df[COL_CATEGORIA].dropna().unique().tolist())
            seleccion = st.selectbox("Categoría", opciones, label_visibility="collapsed")
            if seleccion != "Todas":
                df = df[df[COL_CATEGORIA] == seleccion]

        st.divider()

        # --- EXPORTACIONES ---
        st.markdown("## 📥 Exportar Datos")

        # Botón Excel
        excel_bytes = generar_excel(df)
        st.download_button(
            label="⬇️ Descargar Excel (.xlsx)",
            data=excel_bytes,
            file_name="respuestas_formulario.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        # Botón PDF
        pdf_bytes = generar_pdf(df, total=len(df), num_cols=len(df.columns))
        st.download_button(
            label="⬇️ Descargar Reporte PDF",
            data=pdf_bytes,
            file_name="reporte_respuestas.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

        st.divider()
        st.caption("🔄 Datos actualizados cada 5 min.")
        if st.button("🔃 Forzar Actualización", use_container_width=True):
            st.cache_data.clear()
            st.rerun()

    # ==========================================================================
    # SECCIÓN 1 — KPIs (MÉTRICAS CLAVE)
    # ==========================================================================
    st.markdown('<div class="section-title">📌 Métricas Clave</div>', unsafe_allow_html=True)

    kpi1, kpi2, kpi3, kpi4 = st.columns(4)

    with kpi1:
        st.metric("📋 Total Respuestas", f"{len(df):,}")

    with kpi2:
        st.metric("📂 Columnas de Datos", len(df.columns))

    with kpi3:
        if COL_TIMESTAMP in df.columns and df[COL_TIMESTAMP].notna().any():
            ultima = df[COL_TIMESTAMP].max()
            st.metric("🕒 Última Respuesta", ultima.strftime("%d/%m/%Y"))
        else:
            st.metric("🕒 Última Respuesta", "N/A")

    with kpi4:
        if COL_CALIFICACION in df.columns:
            promedio = pd.to_numeric(df[COL_CALIFICACION], errors="coerce").mean()
            st.metric("⭐ Calificación Prom.", f"{promedio:.1f}" if pd.notna(promedio) else "N/A")
        else:
            # Fallback: % de completitud de datos
            completitud = (df.notna().sum().sum() / df.size) * 100
            st.metric("✅ Completitud", f"{completitud:.1f}%")

    # ==========================================================================
    # SECCIÓN 2 — GRÁFICOS INTERACTIVOS
    # ==========================================================================
    st.markdown('<div class="section-title">📈 Análisis Visual</div>', unsafe_allow_html=True)

    col_izq, col_der = st.columns(2, gap="large")

    # --- Gráfico 1: Respuestas por Categoría (Pastel) ---
    with col_izq:
        if COL_CATEGORIA in df.columns:
            conteo = df[COL_CATEGORIA].value_counts().reset_index()
            conteo.columns = [COL_CATEGORIA, "Cantidad"]
            fig_pie = px.pie(
                conteo,
                names=COL_CATEGORIA,
                values="Cantidad",
                title=f"Distribución por {COL_CATEGORIA}",
                hole=0.45,          # Gráfico de dona
                color_discrete_sequence=px.colors.sequential.Blues_r,
            )
            fig_pie.update_traces(textposition="outside", textinfo="percent+label")
            fig_pie.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font_color="#cbd5e1",
                title_font_size=15,
                showlegend=False,
                margin=dict(t=50, b=10, l=10, r=10),
            )
            st.plotly_chart(fig_pie, use_container_width=True)
        else:
            # Fallback: distribución de la primera columna de texto
            primera_col = df.select_dtypes(include="object").columns
            if len(primera_col) > 0:
                c = primera_col[0]
                conteo = df[c].value_counts().head(8).reset_index()
                conteo.columns = [c, "Cantidad"]
                fig_pie = px.pie(
                    conteo, names=c, values="Cantidad",
                    title=f"Distribución por {c}", hole=0.45,
                    color_discrete_sequence=px.colors.sequential.Blues_r,
                )
                fig_pie.update_layout(
                    paper_bgcolor="rgba(0,0,0,0)",
                    font_color="#cbd5e1", showlegend=False,
                )
                st.plotly_chart(fig_pie, use_container_width=True)
            else:
                st.info("Configura COL_CATEGORIA en app.py para ver este gráfico.")

    # --- Gráfico 2: Respuestas a lo largo del tiempo (Línea) ---
    with col_der:
        if COL_TIMESTAMP in df.columns and df[COL_TIMESTAMP].notna().any():
            df_time = (
                df.set_index(COL_TIMESTAMP)
                .resample("D")
                .size()
                .reset_index(name="Respuestas")
            )
            fig_line = px.line(
                df_time,
                x=COL_TIMESTAMP,
                y="Respuestas",
                title="Respuestas por Día",
                markers=True,
                color_discrete_sequence=["#3b82f6"],
            )
            fig_line.update_traces(
                fill="tozeroy",
                fillcolor="rgba(59,130,246,0.12)",
                line_width=2.5,
            )
            fig_line.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font_color="#cbd5e1",
                title_font_size=15,
                xaxis=dict(showgrid=False, title=""),
                yaxis=dict(gridcolor="#1e293b", title="Nº de Respuestas"),
                margin=dict(t=50, b=10, l=10, r=10),
            )
            st.plotly_chart(fig_line, use_container_width=True)

        elif COL_CALIFICACION in df.columns:
            # Fallback: histograma de calificaciones
            df[COL_CALIFICACION] = pd.to_numeric(df[COL_CALIFICACION], errors="coerce")
            fig_hist = px.histogram(
                df, x=COL_CALIFICACION,
                title=f"Distribución de {COL_CALIFICACION}",
                color_discrete_sequence=["#3b82f6"],
                nbins=10,
            )
            fig_hist.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font_color="#cbd5e1", title_font_size=15,
                margin=dict(t=50, b=10, l=10, r=10),
            )
            st.plotly_chart(fig_hist, use_container_width=True)
        else:
            st.info("Configura COL_TIMESTAMP o COL_CALIFICACION en app.py para ver este gráfico.")

    # ==========================================================================
    # SECCIÓN 3 — TABLA COMPLETA DE DATOS
    # ==========================================================================
    st.markdown('<div class="section-title">🗃️ Tabla Completa de Datos</div>', unsafe_allow_html=True)

    busqueda = st.text_input(
        "🔍 Buscar en cualquier campo...",
        placeholder="Escribe para filtrar filas en tiempo real",
    )

    df_tabla = df.copy()
    if busqueda:
        mask = df_tabla.apply(
            lambda col: col.astype(str).str.contains(busqueda, case=False, na=False)
        ).any(axis=1)
        df_tabla = df_tabla[mask]
        st.caption(f"Mostrando {len(df_tabla):,} resultado(s) para '{busqueda}'")

    st.dataframe(
        df_tabla,
        use_container_width=True,
        height=420,
        hide_index=True,
    )

    # Pie de página
    st.divider()
    st.caption("🛠️ Construido con Streamlit · Datos desde Google Sheets · Hosting en Streamlit Community Cloud")


# =============================================================================
# PUNTO DE ENTRADA
# =============================================================================
if __name__ == "__main__":
    main()

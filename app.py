import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
from collections import Counter

st.set_page_config(
    page_title="Lineas Repetidas",
    page_icon="📊",
    layout="wide",
)

st.markdown("""
    <style>
    .block-container { padding-top: 2rem; }
    .metric-card {
        background-color: #1e1e2e;
        border-radius: 10px;
        padding: 1rem 1.5rem;
        margin-bottom: 0.5rem;
    }
    </style>
""", unsafe_allow_html=True)

st.title("📊 Análisis de Líneas Repetidas")
st.markdown("Subí el archivo Excel para clasificar reactivaciones y tipos de venta.")

uploaded_file = st.file_uploader("Seleccioná el archivo Excel", type=["xlsx"])


def clasificar_tipo(venta_id):
    if pd.isna(venta_id):
        return ""
    venta_id = int(venta_id)
    if venta_id < 20000:
        return "Venta Linea Nueva"
    elif venta_id < 100000:
        return "Baf"
    else:
        return "Convergente"


def procesar_archivo(file):
    df = pd.read_excel(file, engine="openpyxl")

    columnas_requeridas = ["Normalizado_NimPortado", "Venta_Date", "Venta_Id"]
    for col in columnas_requeridas:
        if col not in df.columns:
            st.error(f"❌ El nombre de la columna **'{col}'** es incorrecto o no existe en el archivo. Verificá el Excel e intentá de nuevo.")
            st.stop()

    conteo = Counter(df["Normalizado_NimPortado"].dropna().astype(str))

    df_sorted = df.sort_values(["Venta_Date", "Venta_Id"]).reset_index(drop=False)
    df_sorted["Reactivacion"] = ""
    tel_visto = set()

    for idx, row in df_sorted.iterrows():
        if pd.isna(row["Normalizado_NimPortado"]):
            df_sorted.at[idx, "Reactivacion"] = "No aplica - dato NULL"
            continue
        tel = str(row["Normalizado_NimPortado"])
        if conteo[tel] == 1:
            df_sorted.at[idx, "Reactivacion"] = "No"
        else:
            if tel not in tel_visto:
                df_sorted.at[idx, "Reactivacion"] = "Si - Camp. Original"
                tel_visto.add(tel)
            else:
                df_sorted.at[idx, "Reactivacion"] = "Si"

    df_sorted = df_sorted.sort_values("index").drop(columns=["index"])

    df_sorted["Venta_ID_Tipo"] = df_sorted["Venta_Id"].apply(clasificar_tipo)

    return df_sorted


def to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Procesado")
    return output.getvalue()


if uploaded_file:
    with st.spinner("Procesando archivo..."):
        df = procesar_archivo(uploaded_file)

    st.success(f"✅ Archivo procesado — {len(df):,} registros")
    st.divider()

    # --- MÉTRICAS GENERALES ---
    st.subheader("Resumen General")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total registros", f"{len(df):,}")
    col2.metric("Teléfonos únicos", f"{df['Normalizado_NimPortado'].nunique():,}")
    col3.metric("Reactivaciones", f"{(df['Reactivacion'] == 'Si').sum():,}")
    col4.metric("Camp. Originales", f"{(df['Reactivacion'] == 'Si - Camp. Original').sum():,}")

    st.divider()

    # --- GRÁFICOS ---
    col_izq, col_der = st.columns(2)

    with col_izq:
        st.subheader("Reactivación")
        reac_counts = df["Reactivacion"].value_counts().reset_index()
        reac_counts.columns = ["Tipo", "Cantidad"]
        colores_reac = {
            "No": "#4c72b0",
            "Si": "#dd8452",
            "Si - Camp. Original": "#55a868"
        }
        fig_reac = px.pie(
            reac_counts,
            names="Tipo",
            values="Cantidad",
            color="Tipo",
            color_discrete_map=colores_reac,
            hole=0.45,
        )
        fig_reac.update_traces(textposition="outside", textinfo="label+percent+value")
        fig_reac.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            legend=dict(orientation="h", yanchor="bottom", y=-0.2),
            margin=dict(t=20, b=20),
        )
        st.plotly_chart(fig_reac, use_container_width=True)

    with col_der:
        st.subheader("Tipo de Venta")
        tipo_counts = df["Venta_ID_Tipo"].value_counts().reset_index()
        tipo_counts.columns = ["Tipo", "Cantidad"]
        colores_tipo = {
            "Convergente": "#4c72b0",
            "Baf": "#dd8452",
            "Venta Linea Nueva": "#55a868"
        }
        fig_tipo = px.pie(
            tipo_counts,
            names="Tipo",
            values="Cantidad",
            color="Tipo",
            color_discrete_map=colores_tipo,
            hole=0.45,
        )
        fig_tipo.update_traces(textposition="outside", textinfo="label+percent+value")
        fig_tipo.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            legend=dict(orientation="h", yanchor="bottom", y=-0.2),
            margin=dict(t=20, b=20),
        )
        st.plotly_chart(fig_tipo, use_container_width=True)

    # --- GRÁFICO CRUZADO Reactivación x Tipo ---
    st.subheader("Reactivación por Tipo de Venta")
    cruzado = df.groupby(["Venta_ID_Tipo", "Reactivacion"]).size().reset_index(name="Cantidad")
    fig_bar = px.bar(
        cruzado,
        x="Venta_ID_Tipo",
        y="Cantidad",
        color="Reactivacion",
        barmode="group",
        color_discrete_map={
            "No": "#4c72b0",
            "Si": "#dd8452",
            "Si - Camp. Original": "#55a868"
        },
        text="Cantidad",
    )
    fig_bar.update_traces(textposition="outside")
    fig_bar.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        xaxis_title="",
        yaxis_title="Cantidad",
        legend_title="Reactivación",
        margin=dict(t=20, b=20),
    )
    st.plotly_chart(fig_bar, use_container_width=True)

    st.divider()

    # --- REPETICIONES ENTRE TIPOS DE VENTA ---
    st.subheader("Líneas repetidas entre tipos de venta")
    st.markdown("Teléfonos que aparecen en más de un tipo de venta.")

    tipos_por_tel = df.groupby("Normalizado_NimPortado")["Venta_ID_Tipo"].apply(
        lambda x: tuple(sorted(set(x)))
    ).reset_index()
    tipos_por_tel.columns = ["Normalizado_NimPortado", "Tipos"]

    cross_type = tipos_por_tel[tipos_por_tel["Tipos"].apply(len) > 1].copy()
    cross_type["Combinacion"] = cross_type["Tipos"].apply(lambda x: " + ".join(x))

    col_m1, col_m2 = st.columns(2)
    col_m1.metric("Teléfonos en múltiples tipos", f"{len(cross_type):,}")
    col_m2.metric("Combinaciones distintas", f"{cross_type['Combinacion'].nunique():,}")

    if len(cross_type) > 0:
        col_graf, col_tabla = st.columns([1, 1])

        with col_graf:
            combo_counts = cross_type["Combinacion"].value_counts().reset_index()
            combo_counts.columns = ["Combinacion", "Cantidad"]
            fig_cross = px.bar(
                combo_counts,
                x="Cantidad",
                y="Combinacion",
                orientation="h",
                text="Cantidad",
                color="Combinacion",
                color_discrete_sequence=px.colors.qualitative.Set2,
            )
            fig_cross.update_traces(textposition="outside", showlegend=False)
            fig_cross.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                xaxis_title="Cantidad de teléfonos",
                yaxis_title="",
                margin=dict(t=10, b=10),
            )
            st.plotly_chart(fig_cross, use_container_width=True)

        with col_tabla:
            col_campana = next((c for c in df.columns if "CAMP" in c.upper()), None)
            cols_detalle = ["Normalizado_NimPortado", "Venta_Date", "Venta_Id", "Venta_ID_Tipo", "Reactivacion"]
            if col_campana:
                cols_detalle.append(col_campana)
            detalle = df[df["Normalizado_NimPortado"].isin(cross_type["Normalizado_NimPortado"])].copy()
            detalle = detalle[cols_detalle].sort_values(["Normalizado_NimPortado", "Venta_Date"])
            st.dataframe(detalle, use_container_width=True, height=350)
    else:
        st.info("No hay teléfonos que aparezcan en más de un tipo de venta.")

    st.divider()

    # --- TABLA PREVIEW ---
    st.subheader("Vista previa del archivo procesado")
    st.dataframe(df.head(100), use_container_width=True, height=350)

    # --- DESCARGA ---
    st.divider()
    excel_bytes = to_excel(df)
    nombre_salida = uploaded_file.name.replace(".xlsx", "_procesado.xlsx")
    st.download_button(
        label="⬇️ Descargar archivo procesado",
        data=excel_bytes,
        file_name=nombre_salida,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

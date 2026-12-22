# -*- coding: utf-8 -*-
# ======================================================================
# Red interactiva de multirreincidencia por sector, sin nombres.
#
# Entradas: resultados/JC_SLP_completo.xlsx (lo genera reincidencia_slp.R)
# Salidas: ninguna
# Paquetes: networkx, openpyxl, pandas, pyvis, streamlit
# Nota: Se abre con: python -m streamlit run san_luis_potosi/red_multirreincidencia.py
# Ejecutar desde la carpeta principal del repositorio.
# ======================================================================

import streamlit as st
import pandas as pd
import networkx as nx
from pyvis.network import Network
import tempfile
import os

# --------------------------------------------------
# Configuración general
# --------------------------------------------------
st.set_page_config(layout="wide")
st.title("Red territorial de personas multirreincidentes")

# --------------------------------------------------
# Cargar de la base (XLSX)
# --------------------------------------------------
df = pd.read_excel(
    "resultados/JC_SLP_completo.xlsx",
    sheet_name="Multireincidentes")

# --------------------------------------------------
# Normalización de columnas
# --------------------------------------------------
df = df.rename(columns={
    "ID": "registro_id",
    "GRUPO": "group_id",
    "CONTEO_REINCIDE": "n_registros",
    "SECTOR DE LA DETENCION": "sector"
})

# --------------------------------------------------
# Filtro por reincidencia
# --------------------------------------------------
st.sidebar.header("Filtro")

min_r = int(df["n_registros"].min())
max_r = int(df["n_registros"].max())

umbral = st.sidebar.slider(
    "Mostrar personas con al menos N reincidencias",
    min_value=min_r,
    max_value=max_r,
    value=min_r
)

df_filtrado = df[df["n_registros"] >= umbral]

if df_filtrado.empty:
    st.warning("No hay registros con ese criterio.")
    st.stop()

# --------------------------------------------------
# Paleta por sector
# --------------------------------------------------
colores_sector = {
    "SUR": "#1f77b4",      # azul
    "CENTRO": "#ff7f0e",   # naranja
    "NORTE": "#2ca02c",    # verde
    "ORIENTE": "#7f7f7f",  # gris
    "PONIENTE": "#f1c40f"  # amarillo
}

# --------------------------------------------------
# Construcción del grafo
# --------------------------------------------------
G = nx.Graph()

for sector, df_sector in df_filtrado.groupby("sector"):

    color_sector = colores_sector.get(sector, "#cccccc")
    sector_node = f"Sector {sector}"

    # -------------------------------
    # Nodo sector (cuadrado)
    # -------------------------------
    G.add_node(
        sector_node,
        label=sector,
        color=color_sector,
        shape="box",
        size=150,
        title=f"Sector de la detención: {sector}"
    )

    for group_id, df_g in df_sector.groupby("group_id"):

        n_registros = int(df_g["n_registros"].iloc[0])
        grupo_node = f"Grupo {group_id}"

        # -------------------------------
        # Nodo persona (color del sector)
        # -------------------------------
        G.add_node(
            grupo_node,
            label=f"{group_id}\n({n_registros})",
            color=color_sector,
            size=25 + n_registros,
            title=f"""
            Grupo ID: {group_id}
            Reincidencias: {n_registros}
            Sector: {sector}
            """
        )

        G.add_edge(sector_node, grupo_node)

        # -------------------------------
        # Nodos de registros
        # etiqueta = registro_id
        # -------------------------------
        for _, row in df_g.iterrows():
            nodo_registro = f"reg_{row['registro_id']}"

            G.add_node(
                nodo_registro,
                label=str(row["registro_id"]),
                color=color_sector,
                size=12,
                title=f"""
                Registro ID: {row['registro_id']}
                Sector: {sector}
                """
            )

            G.add_edge(grupo_node, nodo_registro)

# --------------------------------------------------
# Visualización con PyVis
# --------------------------------------------------
net = Network(
    height="780px",
    width="100%",
    bgcolor="#ffffff",
    font_color="black"
)

net.from_nx(G)

net.set_options("""
var options = {
  "physics": {
    "enabled": true,
    "barnesHut": {
      "gravitationalConstant": -16000,
      "centralGravity": 0.15,
      "springLength": 260,
      "springConstant": 0.04,
      "avoidOverlap": 1
    },
    "stabilization": {
      "iterations": 200
    }
  },
  "nodes": {
    "font": {
      "size": 18
    }
  }
}
""")


# --------------------------------------------------
# Render en Streamlit
# --------------------------------------------------
with tempfile.NamedTemporaryFile(delete=False, suffix=".html") as tmp_file:
    net.save_graph(tmp_file.name)
    html_path = tmp_file.name

with open(html_path, "r", encoding="utf-8") as f:
    st.components.v1.html(f.read(), height=800)

os.remove(html_path)

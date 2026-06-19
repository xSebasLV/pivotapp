import streamlit as st
import pandas as pd
from pathlib import Path
import rpms_engine

st.title("Procesador RPMS")

hc_file = st.file_uploader("HC.csv")
cohorte_file = st.file_uploader("Cohorte PMS.xlsx")
reglas_file = st.file_uploader("Matriz de reglas.xlsx")

if st.button("Procesar"):

    Path("temp").mkdir(exist_ok=True)

    hc_path = "temp/HC.csv"
    cohorte_path = "temp/Cohorte.xlsx"
    reglas_path = "temp/Reglas.xlsx"

    with open(hc_path, "wb") as f:
        f.write(hc_file.getbuffer())

    with open(cohorte_path, "wb") as f:
        f.write(cohorte_file.getbuffer())

    with open(reglas_path, "wb") as f:
        f.write(reglas_file.getbuffer())

    rpms_engine.ARCHIVO_HC = hc_path
    rpms_engine.ARCHIVO_COHORTE = cohorte_path
    rpms_engine.ARCHIVO_REGLAS = reglas_path

    rpms_engine.main()

    with open(rpms_engine.ARCHIVO_SALIDA, "rb") as f:
        st.download_button(
            "Descargar cohorte diligenciada",
            f,
            file_name="Cohorte_PMS_Diligenciada.xlsx"
        )

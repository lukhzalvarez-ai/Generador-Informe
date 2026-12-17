"""Generador de reportes técnicos: inicio y navegación por marca."""
from pathlib import Path

import streamlit as st
from interfaz import aplicar_estilo, encabezado, tarjeta

st.set_page_config(
    page_title="Reportes Técnicos",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="expanded",
)

RAIZ = Path(__file__).resolve().parent


def pagina_inicio() -> None:
    aplicar_estilo("inicio")
    encabezado("inicio", "Generador de reportes técnicos",
               "Selecciona la marca del vehículo para preparar o completar un informe.")
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown(tarjeta("astara", "Reporte de Falla",
                            "Plantilla en español · fotos en grilla · límite de 25 MB."),
                    unsafe_allow_html=True)
        if st.button("Abrir Astara →", type="primary", use_container_width=True, key="ir_astara"):
            st.switch_page(PAGINA_ASTARA)
    with c2:
        st.markdown(tarjeta("byd", "Service Report",
                            "Plantilla en inglés · piezas, mano de obra, repuestos y factura."),
                    unsafe_allow_html=True)
        if st.button("Abrir BYD →", type="primary", use_container_width=True, key="ir_byd"):
            st.switch_page(PAGINA_BYD)
    st.caption("Cambia de informe desde el menú lateral. Los borradores y archivos se gestionan por separado.")


PAGINA_INICIO = st.Page(pagina_inicio, title="Inicio", icon="🏠", default=True)
PAGINA_ASTARA = st.Page(str(RAIZ / "informe_astara.py"), title="Reporte Astara", icon="🚗",
                        url_path="astara")
PAGINA_BYD = st.Page(str(RAIZ / "Reporte tecnico BYD" / "pagina_byd.py"), title="Reporte BYD",
                     icon="🔋", url_path="byd")

st.navigation([PAGINA_INICIO, PAGINA_ASTARA, PAGINA_BYD]).run()

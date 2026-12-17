"""Presentación compartida por Inicio, Astara y BYD.
No maneja estado, archivos, fotografías ni lógica de generación.
"""
from base64 import b64encode
from functools import lru_cache
from html import escape
from pathlib import Path

import streamlit as st

RAIZ = Path(__file__).resolve().parent

PALETAS = {
    "inicio": ("#101722", "#182334", "#26354A", "#A7BCD7", "#101722", "#D4DEEB", "#27364B"),
    "astara": ("#10192D", "#172541", "#314366", "#FFC000", "#111B32", "#FFE08A", "#38486D"),
    "byd": ("#17191D", "#22252B", "#3C414A", "#D50C1B", "#FFFFFF", "#FF8B94", "#40272D"),
}

_CSS = """
<style>
.stApp {
    background: radial-gradient(ellipse at 92% 0%, var(--rp-glow) 0%, transparent 40rem), var(--rp-bg);
}
[data-testid="stHeader"] { background: var(--rp-bg); }
[data-testid="stSidebar"] {
    background: var(--rp-panel);
    border-right: 1px solid var(--rp-border);
}
[data-testid="stSidebarNav"] a[aria-current="page"] {
    background: rgba(148, 163, 184, .12);
    border-left: 3px solid var(--rp-accent);
    border-radius: 6px;
}
[data-testid="stMainBlockContainer"], .main .block-container {
    max-width: 1440px;
    padding-top: 3.8rem;
    padding-bottom: 3rem;
}
.rp-hero {
    display: flex; align-items: center; gap: 1.2rem; flex-wrap: wrap;
    padding: 1.35rem 1.6rem; border: 1px solid var(--rp-border);
    border-left: 4px solid var(--rp-accent); border-radius: 14px;
    background: var(--rp-panel);
}
.rp-hero-copy { flex: 1 1 260px; min-width: 0; }
.rp-hero h1 { color: #F4F7FB !important; font-size: clamp(1.5rem, 3vw, 2rem);
    line-height: 1.2; font-weight: 720; margin: 0; padding: 0; letter-spacing: -.025em; }
.rp-hero p { color: #B9C4D5 !important; margin: .5rem 0 0; font-size: .94rem; }
.rp-hero-logo { display: grid; place-items: center; width: 148px; min-height: 64px;
    background: #FFF; border-radius: 9px; padding: 10px 14px; }
.rp-hero-logo img { max-width: 100%; max-height: 44px; object-fit: contain; }
.rp-nav { display: flex; flex-wrap: wrap; gap: .45rem; margin: .1rem 0 .6rem; }
.rp-nav a { display: inline-flex; gap: .35rem; align-items: center; text-decoration: none !important;
    background: var(--rp-panel); border: 1px solid var(--rp-border); border-radius: 8px;
    padding: .55rem .85rem; color: #E6ECF7 !important; font-size: .85rem; }
.rp-nav a:hover, .rp-nav a:focus-visible {
    color: var(--rp-highlight) !important; border-color: var(--rp-accent);
}
.rp-nav a:focus-visible { outline: 2px solid var(--rp-highlight); outline-offset: 2px; }
.rp-anchor { scroll-margin-top: 5rem; height: 1px; }
.stApp h4 { color: #F1F5F9 !important; font-weight: 650; font-size: 1.15rem; }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] * {
    color: #B6C1D1 !important;
}
[data-testid="stFileUploaderDropzone"] {
    background: var(--rp-panel) !important;
    border: 1.5px dashed var(--rp-border) !important; border-radius: 12px;
}
[data-testid="stFileUploaderDropzone"]:hover { border-color: var(--rp-accent) !important; }
[data-testid="stFileUploaderDropzone"] small { color: #B6C1D1 !important; }
[data-testid="stVerticalBlockBorderWrapper"], [data-testid="stForm"] {
    border-color: var(--rp-border) !important; border-radius: 12px !important;
}
[data-baseweb="input"], [data-baseweb="textarea"], [data-baseweb="base-input"],
[data-baseweb="select"] > div {
    background-color: var(--rp-panel) !important;
}
[data-baseweb="input"]:focus-within, [data-baseweb="textarea"]:focus-within {
    border-color: var(--rp-highlight) !important;
}
.stButton button, .stDownloadButton button {
    border-radius: 9px;
    transition: border-color .15s, background-color .15s, box-shadow .15s;
}
.stButton button[kind="secondary"], .stDownloadButton button[kind="secondary"] {
    background: var(--rp-panel); border-color: var(--rp-border);
}
.stButton button[kind="secondary"]:hover, .stDownloadButton button[kind="secondary"]:hover {
    border-color: var(--rp-highlight); color: var(--rp-highlight);
}
.stButton button[kind="primary"], .stDownloadButton button[kind="primary"],
button[data-testid="stBaseButton-primaryFormSubmit"], button[data-testid="stBaseButton-primary"] {
    background: var(--rp-accent) !important; color: var(--rp-on-accent) !important;
    border-color: var(--rp-accent) !important; font-weight: 650;
}
.stButton button[kind="primary"] p, .stDownloadButton button[kind="primary"] p,
button[data-testid="stBaseButton-primaryFormSubmit"] p, button[data-testid="stBaseButton-primary"] p {
    color: var(--rp-on-accent) !important;
}
.stButton button[kind="primary"]:not(:disabled):hover,
.stDownloadButton button[kind="primary"]:not(:disabled):hover {
    box-shadow: inset 0 0 0 2px rgba(255,255,255,.35);
}
.stButton button:disabled, .stDownloadButton button:disabled { opacity: .45; }
.stButton button:focus-visible, .stDownloadButton button:focus-visible {
    outline: 2px solid var(--rp-highlight); outline-offset: 2px;
}
.rp-status-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 175px), 1fr)); gap: .65rem; }
.rp-status { display: flex; flex-direction: column; gap: .3rem; border-radius: 10px;
    border: 1px solid var(--rp-border); background: var(--rp-panel); padding: .85rem .95rem; min-width: 0; }
.rp-status-label { display: flex; align-items: center; gap: .4rem; color: #C9D3E2 !important; font-size: .82rem; }
.rp-status-dot { display: inline-block; flex: 0 0 8px; height: 8px; border-radius: 50%; background: #768398; }
.rp-status.ok .rp-status-dot { background: #63D6A5; }
.rp-status.warn .rp-status-dot { background: #F2C266; }
.rp-status-value { color: #F2F5FA !important; font-weight: 650; font-size: .92rem; overflow-wrap: anywhere; }
.rp-status.pending .rp-status-value { color: #ADB9CA !important; font-weight: 500; }
[data-testid="stMetric"] { border: 1px solid var(--rp-border); border-radius: 10px;
    background: var(--rp-panel); padding: .8rem 1rem; }
[data-testid="stMetricValue"] { color: var(--rp-highlight) !important; }
.rp-meter { display: grid; gap: .35rem; margin: .25rem 0 .8rem; }
.rp-meter-label { display: flex; justify-content: space-between; gap: 1rem; color: #B9C4D5 !important; font-size: .83rem; }
.rp-meter-track { background: var(--rp-border); border-radius: 9px; height: 7px; overflow: hidden; }
.rp-meter-fill { height: 100%; background: var(--rp-accent); border-radius: 9px; }
.rp-meter-fill.over { background: #FF737B; }
.rp-home-card { border: 1px solid var(--rp-border); border-radius: 16px; background: var(--rp-panel);
    overflow: hidden; transition: transform .15s, border-color .15s; }
.rp-home-card:hover { transform: translateY(-2px); border-color: var(--card-accent); }
.rp-home-card .rp-home-logo { height: 154px; background: #FFF; display: grid; place-items: center; padding: 24px; }
.rp-home-logo img { max-width: 74%; max-height: 80px; object-fit: contain; }
.rp-home-logo b { color: #172033 !important; font-size: 1.6rem; }
.rp-home-card .rp-home-copy { padding: 1.25rem 1.3rem; border-top: 4px solid var(--card-accent); min-height: 142px; }
.rp-home-copy h2 { margin: 0 0 .45rem; padding: 0; font-size: 1.35rem; color: #F4F7FB !important; }
.rp-home-copy p { margin: 0; color: #BDC8D6 !important; font-size: .95rem; line-height: 1.5; }
.rp-home-card.astara { --card-accent: #FFC000; }
.rp-home-card.byd { --card-accent: #D50C1B; }
.st-key-ir_astara button { background: #FFC000 !important; border-color: #FFC000 !important; }
.st-key-ir_astara button, .st-key-ir_astara button p { color: #111B32 !important; }
.st-key-ir_byd button { background: #D50C1B !important; border-color: #D50C1B !important; }
.st-key-ir_byd button, .st-key-ir_byd button p { color: #FFFFFF !important; }
@media (max-width: 640px) {
    .rp-hero { flex-direction: column; align-items: flex-start; gap: .8rem; padding: 1rem; }
    .rp-hero-copy { flex-basis: auto; }
    .rp-hero-logo { width: 112px; min-height: 48px; }
    .rp-nav a { flex: 1 1 42%; justify-content: center; }
    .rp-home-card .rp-home-copy { min-height: 0; }
}
@media (prefers-reduced-motion: reduce) {
    .rp-home-card, .stButton button, .stDownloadButton button { transition: none; }
    .rp-home-card:hover { transform: none; }
}
</style>
"""


def aplicar_estilo(marca: str) -> None:
    bg, panel, border, accent, on_accent, highlight, glow = PALETAS[marca]
    variables = f"""<style>:root {{
        --rp-bg: {bg}; --rp-panel: {panel}; --rp-border: {border};
        --rp-accent: {accent}; --rp-on-accent: {on_accent}; --rp-highlight: {highlight};
        --rp-glow: {glow};
    }}</style>"""
    st.markdown(variables + _CSS, unsafe_allow_html=True)


@lru_cache(maxsize=2)
def logo(marca: str) -> str:
    try:
        return "data:image/png;base64," + b64encode((RAIZ / "assets" / f"logo_{marca}.png").read_bytes()).decode("ascii")
    except OSError:
        return ""


def encabezado(marca: str, titulo: str, descripcion: str) -> None:
    src = logo(marca) if marca != "inicio" else ""
    imagen = f'<div class="rp-hero-logo"><img src="{src}" alt="{escape(marca.upper())}"></div>' if src else ""
    st.markdown(
        f'<div class="rp-hero">{imagen}<div class="rp-hero-copy"><h1>{escape(titulo)}</h1>'
        f'<p>{escape(descripcion)}</p></div></div>', unsafe_allow_html=True,
    )


_SECCIONES = (("archivos", "Carga de archivos"), ("fotos", "Fotos"),
              ("datos", "Datos del informe"), ("generar", "Generar y descargar"))


def navegacion(marca: str) -> None:
    enlaces = "".join(f'<a href="#{marca}-{id_}">{escape(nombre)}</a>' for id_, nombre in _SECCIONES)
    st.markdown(f'<nav class="rp-nav" aria-label="Secciones del informe">{enlaces}</nav>', unsafe_allow_html=True)


def ancla(marca: str, seccion: str) -> None:
    st.markdown(f'<div class="rp-anchor" id="{marca}-{seccion}"></div>', unsafe_allow_html=True)


def estado_pdf(etiqueta: str, nombre: str, texto: str):
    if texto:
        return (etiqueta, nombre or "Leído", "ok")
    if nombre:
        return (etiqueta, f"{nombre} · Sin texto legible", "warn")
    return (etiqueta, "Sin adjuntar", "pending")


def estados(items) -> None:
    """Cada elemento: (etiqueta, valor, estado). Sin inferir campos obligatorios."""
    celdas = []
    for etiqueta, valor, estado in items:
        if estado not in ("ok", "warn", "pending"):
            raise ValueError("Estado visual desconocido")
        celdas.append(
            f'<div class="rp-status {estado}"><span class="rp-status-label">'
            f'<span aria-hidden="true" class="rp-status-dot"></span>{escape(str(etiqueta))}</span>'
            f'<span class="rp-status-value">{escape(str(valor))}</span></div>'
        )
    st.markdown('<div class="rp-status-grid">' + "".join(celdas) + '</div>', unsafe_allow_html=True)


def indicador_peso(peso: int, limite: int) -> None:
    if limite <= 0:
        return
    porcentaje = 100 * peso / limite
    ancho = min(100, max(0, porcentaje))
    st.markdown(
        f'<div class="rp-meter"><div class="rp-meter-label"><span>Uso del límite de tamaño</span>'
        f'<span>{porcentaje:.1f}%</span></div>'
        f'<div class="rp-meter-track" role="progressbar" aria-label="Uso del límite de tamaño" '
        f'aria-valuemin="0" aria-valuemax="100" aria-valuenow="{ancho:.1f}" '
        f'aria-valuetext="{porcentaje:.1f}% del límite">'
        f'<div class="rp-meter-fill{" over" if porcentaje > 100 else ""}" style="width:{ancho:.2f}%"></div>'
        f'</div></div>', unsafe_allow_html=True,
    )


def tarjeta(marca: str, titulo: str, descripcion: str) -> str:
    src = logo(marca)
    imagen = f'<img src="{src}" alt="{escape(marca.upper())}">' if src else f'<b>{escape(marca.upper())}</b>'
    return (f'<div class="rp-home-card {marca}"><div class="rp-home-logo">{imagen}</div>'
            f'<div class="rp-home-copy"><h2>{escape(titulo)}</h2><p>{escape(descripcion)}</p></div></div>')

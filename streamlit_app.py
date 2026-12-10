from __future__ import annotations

import base64
import os
import sys
from datetime import datetime
from html import escape
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st
from PIL import Image, ImageOps


SYSTEM = Path(__file__).resolve().parent / "wardip"
LOGO_PATH = SYSTEM / "assets" / "wardip-logo-transparent-300.png"
sys.path.insert(0, str(SYSTEM / "scripts"))

from wardip_web_service import (
    WebServiceError, archive_return, generate_pdf, read_download,
    read_snapshot, read_startup_snapshot, refresh,
)
from wardip_web_views import TRAINING_PAGE_VIEWS, startup


def wardip_favicon() -> Image.Image | None:
    if not LOGO_PATH.is_file():
        return None
    with Image.open(LOGO_PATH) as logo:
        # The emblem is the first 87 pixels of the 300 px wide wordmark.
        emblem = logo.convert("RGBA").crop((0, 0, 87, logo.height))
        return ImageOps.pad(emblem, (64, 64), method=Image.Resampling.LANCZOS)


st.set_page_config(
    page_title="WARDIP | Painel de monitorização",
    page_icon=wardip_favicon(),
    layout="wide",
    initial_sidebar_state="collapsed",
)

TRAINING_ACTIVITY = "Formações e seguimento"
STARTUP_ACTIVITY = "Startup"
PDF_PAGE = "Relatório PDF"
FILES_PAGE = "Ficheiros ODC e Excel"
STARTUP_REGISTRATION_PAGE = "Registo de participantes"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def apply_styles() -> None:
    st.html("""
        <style>
          .stMainBlockContainer {max-width: 1380px; padding-top: 4.1rem; padding-bottom: 3rem;}
          [data-testid="stAppDeployButton"] {display: none;}
          .st-key-wardip_banner {
              padding: clamp(1.05rem, 2.9vw, 2.25rem);
              background: linear-gradient(120deg, #103f50 5%, #104f60 63%, #14626a 100%);
              border-radius: 1rem;
              border-bottom: 4px solid #53c7b3;
              color: white;
          }
          .wardip-brand {display: flex; align-items: center; gap: clamp(.9rem, 2.5vw, 2rem);}
          .wardip-brand img {width: clamp(96px, 15vw, 172px); height: auto; flex: none;}
          .wardip-brand h1 {
              margin: 0; padding: 0; color: #fff; font-size: clamp(1.5rem, 2.8vw, 2.5rem);
              font-weight: 740; line-height: 1.1; letter-spacing: -.025em;
          }
          .wardip-brand p {margin: .55rem 0 0; color: #def1f1; font-size: .95rem;}
          .st-key-wardip_update_panel {
              background: #112f3d66; border: 1px solid #9ed3d04a; border-radius: .75rem;
              padding: .8rem .95rem;
          }
          .st-key-wardip_update_panel [data-testid="stVerticalBlock"] {gap: .45rem;}
          .wardip-context {font-size: .9rem; font-weight: 650; color: #e5f5f3;}
          .wardip-status {color: #ddedee; font-size: .83rem; line-height: 1.35;}
          .st-key-wardip_refresh button {
              min-height: 2.65rem; background: #e5faf3; color: #12423d; border-color: transparent;
              border-radius: .55rem; font-weight: 700;
          }
          .st-key-wardip_refresh button:hover {background: #c7f3e5; color: #12423d; border-color: transparent;}
          .st-key-wardip_activity_selector, .st-key-wardip_navigation {
              background: #fff; border: 1px solid #dbe6e9; border-radius: .85rem;
              padding: .65rem .85rem;
          }
          .st-key-wardip_activity_selector {border-left: 4px solid #258c7c;}
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"] {
              display: flex; flex-wrap: wrap; gap: .35rem .45rem;
          }
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"] label {
              min-height: 2.5rem; margin: 0; padding: .35rem .7rem; background: #f1f6f7;
              color: #163c49; border: 1px solid transparent; border-radius: .5rem;
              cursor: pointer; transition: background-color .15s, border-color .15s;
          }
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"] label:hover {
              background: #e7f3f0; border-color: #91c9bb;
          }
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"] label:has(input:checked) {
              color: #fff; background: #0f5c53; border-color: #0f5c53; font-weight: 700;
          }
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"] label:focus-within,
          .st-key-wardip_refresh button:focus-visible {
              outline: 2px solid #258c7c; outline-offset: 2px;
          }
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"]
            label > div > div:first-child:has(+ [data-testid="stMarkdownContainer"]) {
              display: none;
          }
          :is(.st-key-wardip_activity_selector,.st-key-wardip_navigation) [role="radiogroup"] label p {
              margin: 0; font-size: .91rem;
          }
          .wardip-table-guide {
              display: flex; align-items: baseline; gap: .55rem;
              padding: .55rem .8rem; border: 1px solid #d6e7e3;
              border-left: 3px solid #258c7c; border-radius: .5rem;
              background: #eef6f5; color: #25464f; font-size: .86rem;
          }
          .wardip-guide-icon {color: #0f5c53; font-weight: 700;}
          .wardip-table-guide p {margin: 0; font-size: inherit; line-height: 1.45;}
          .wardip-table-guide strong {display: inline-block; margin-right: .3rem; color: #124e51;}
          .wardip-table-guide summary {width: fit-content; color: #0f5c53; cursor: pointer;}
          .wardip-table-guide details {margin-top: .22rem;}
          .wardip-table-guide summary:focus-visible {outline: 2px solid #258c7c; outline-offset: 2px;}
          .wardip-table-guide dl {
              display: grid; grid-template-columns: minmax(7rem, max-content) minmax(0, 1fr);
              gap: .35rem .8rem; margin: .45rem 0 .1rem;
          }
          .wardip-table-guide dt {font-weight: 650;}
          .wardip-table-guide dd {margin: 0;}
          @media (max-width: 680px) {
              .stMainBlockContainer {padding-top: 3.9rem;}
              .wardip-brand {flex-wrap: wrap; gap: .55rem;}
              .wardip-brand img {width: 112px;}
              .wardip-brand p {margin-top: .35rem;}
              .st-key-wardip_activity_selector, .st-key-wardip_navigation {padding: .6rem;}
              .wardip-table-guide dl {display: block;}
              .wardip-table-guide dd + dt {margin-top: .3rem;}
          }
        </style>
    """)


def header(activity: str) -> tuple[bool, st.delta_generator.DeltaGenerator]:
    logo = ""
    if LOGO_PATH.is_file():
        logo_data = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
        logo = f'<img alt="WARDIP Guiné-Bissau" src="data:image/png;base64,{logo_data}">'

    brand, action = st.columns([2.7, 1.3], vertical_alignment="center")
    brand.html(f"""
        <header class="wardip-brand">
            {logo}
            <div><h1>Painel de monitorização</h1>
            <p>Formações, seguimento e Startup</p></div>
        </header>
    """)
    with action.container(key="wardip_update_panel"):
        st.html(f'<div class="wardip-context">{escape(activity)}</div>')
        refresh_clicked = st.button(
            "Atualizar dados", key="wardip_refresh", icon=":material/refresh:",
            type="primary", width="stretch",
        )
        freshness = st.empty()
    return refresh_clicked, freshness


def load_host_token() -> None:
    if os.environ.get("KOBO_TOKEN", "").strip():
        return
    try:
        token = st.secrets.get("KOBO_TOKEN", "")
    except FileNotFoundError:
        return
    if isinstance(token, str) and token.strip():
        os.environ["KOBO_TOKEN"] = token.strip()


def update_kobo(activity: str, is_startup: bool, pdf_key: str) -> None:
    st.session_state.pop(pdf_key, None)
    try:
        with st.spinner(f"A consultar o Kobo · {activity}…"):
            load_host_token()
            refresh(startup=is_startup)
        st.success(f"Dados atualizados · {activity}.")
    except (WebServiceError, ValueError) as exc:
        st.error(str(exc))


def report_page(activity: str, is_startup: bool, pdf_key: str) -> None:
    st.header(f"Relatório PDF · {activity}")
    st.write("Escolha as datas das submissões. Ao preparar o PDF, o painel atualiza os dados desta atividade no Kobo.")
    today = datetime.now(ZoneInfo("Africa/Bissau")).date()

    first, second = st.columns(2)
    start = first.date_input(
        "Data inicial", today.replace(month=1, day=1), format="DD/MM/YYYY", key=f"{pdf_key}_start",
        help="Primeiro dia do período de submissão no Kobo. A data escolhida está incluída.",
    )
    end = second.date_input(
        "Data final", today, format="DD/MM/YYYY", key=f"{pdf_key}_end",
        help="Último dia do período de submissão no Kobo. A data escolhida está incluída.",
    )
    prepare = st.button("Preparar PDF", type="primary")

    if prepare:
        st.session_state.pop(pdf_key, None)
        if start is None or end is None or start > end:
            st.error("Indique as duas datas. A data final deve ser igual ou posterior à inicial.")
            return
        try:
            with st.spinner("A consultar o Kobo e a preparar o PDF…"):
                load_host_token()
                filename, data = generate_pdf(start, end, startup=is_startup)
            st.session_state[pdf_key] = (start, end, filename, data)
        except (WebServiceError, ValueError) as exc:
            st.error(str(exc))
            return

    prepared = st.session_state.get(pdf_key)
    if prepared and prepared[:2] == (start, end):
        _, _, filename, data = prepared
        st.success(f"Relatório pronto para o período de {start:%d/%m/%Y} a {end:%d/%m/%Y}.")
        st.download_button(f"Baixar PDF · {activity}", data, filename, "application/pdf",
                           type="primary", on_click="ignore")


def files_page() -> None:
    st.header("Ficheiros ODC e Excel")
    st.write("Para preparar ficheiros com os dados mais recentes, clique em **Atualizar dados**.")
    options = [
        ("dashboard", "Baixar dashboard Excel"),
        ("odc", "Baixar ficheiro para a ODC"),
    ]
    for column, (kind, label) in zip(st.columns(2), options):
        try:
            download = read_download(kind)
        except (WebServiceError, ValueError) as exc:
            column.error(str(exc))
            continue
        if download is None:
            column.caption(f"{label} · disponível após a primeira atualização.")
            continue
        filename, data = download
        column.download_button(label, data, filename, XLSX_MIME, on_click="ignore")

    st.subheader("Guardar retorno preenchido pela ODC")
    st.caption("O ficheiro é guardado no histórico do painel de formações.")
    with st.form("odc_return", clear_on_submit=True):
        uploaded = st.file_uploader("Ficheiro preenchido pela ODC (.xlsx)", type=["xlsx"])
        save = st.form_submit_button("Guardar retorno")
    if save:
        if uploaded is None:
            st.warning("Escolha o ficheiro preenchido antes de guardar.")
            return
        try:
            archive_return(uploaded.name, uploaded.getvalue())
        except (WebServiceError, ValueError) as exc:
            st.error(str(exc))
        else:
            st.success("Retorno guardado no histórico.")


def activity_snapshot(is_startup: bool) -> dict | None:
    try:
        return read_startup_snapshot() if is_startup else read_snapshot()
    except (WebServiceError, ValueError) as exc:
        st.warning(str(exc))
        return None


def freshness_label(bundle: dict | None) -> str:
    generated_at = str((bundle or {}).get("meta", {}).get("generated_at", ""))
    if not generated_at:
        return "Sem atualização registada"
    try:
        value = datetime.fromisoformat(generated_at.removesuffix(" UTC"))
        generated_at = value.strftime("%d/%m/%Y às %H:%M")
    except ValueError:
        pass
    return f"Atualizado em {generated_at}"


def main() -> None:
    apply_styles()
    banner = st.container(key="wardip_banner")
    with st.container(key="wardip_activity_selector"):
        activity = st.radio(
            "Atividade", [TRAINING_ACTIVITY, STARTUP_ACTIVITY], horizontal=True, key="wardip_activity",
        )
    is_startup = activity == STARTUP_ACTIVITY
    activity_key = "startup" if is_startup else "training"
    pdf_key = f"prepared_pdf_{activity_key}"

    with banner:
        refresh_clicked, freshness = header(activity)
    if refresh_clicked:
        update_kobo(activity, is_startup, pdf_key)

    if is_startup:
        pages = [STARTUP_REGISTRATION_PAGE, PDF_PAGE]
    else:
        overview, *details = TRAINING_PAGE_VIEWS
        pages = [overview, PDF_PAGE, *details, FILES_PAGE]
    with st.container(key="wardip_navigation"):
        page = st.radio("Consultar", pages, horizontal=True, key=f"{activity_key}_page")
    if page == PDF_PAGE:
        report_page(activity, is_startup, pdf_key)

    bundle = activity_snapshot(is_startup)
    freshness.html(f'<div class="wardip-status" role="status">{escape(freshness_label(bundle))}</div>')
    if page == FILES_PAGE:
        files_page()
    elif page != PDF_PAGE:
        if bundle is None:
            st.info("Ainda não há dados guardados para esta atividade. Clique em Atualizar dados para consultar o Kobo.")
        elif is_startup:
            startup(bundle)
        else:
            TRAINING_PAGE_VIEWS[page](bundle)


if __name__ == "__main__":
    main()

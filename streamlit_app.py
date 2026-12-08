from __future__ import annotations

import base64
import os
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st


SYSTEM = Path(__file__).resolve().parent / "wardip"
sys.path.insert(0, str(SYSTEM / "scripts"))

from wardip_web_service import (
    WebServiceError, archive_return, generate_pdf, read_download,
    read_snapshot, read_startup_snapshot, refresh,
)
from wardip_web_views import TRAINING_PAGE_VIEWS, startup


st.set_page_config(page_title="WARDIP | Painel de monitorização", layout="wide", initial_sidebar_state="collapsed")

TRAINING_ACTIVITY = "Formações e seguimento"
STARTUP_ACTIVITY = "Startup"
PDF_PAGE = "Relatório PDF"
FILES_PAGE = "Ficheiros ODC e Excel"
STARTUP_REGISTRATION_PAGE = "Registo de participantes"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def header() -> None:
    logo_file = SYSTEM / "assets" / "wardip-logo-transparent-300.png"
    logo = ""
    if logo_file.is_file():
        logo_data = base64.b64encode(logo_file.read_bytes()).decode("ascii")
        logo = f'<img alt="WARDIP Guiné-Bissau" src="data:image/png;base64,{logo_data}">'

    st.html(f"""
        <style>
          .stMainBlockContainer {{max-width: 1380px; padding-top: 4.35rem; padding-bottom: 3rem;}}
          [data-testid="stAppDeployButton"] {{display:none;}}
          .wardip-hero {{display:flex; gap:clamp(1rem,3vw,2.5rem); align-items:center;
              padding:clamp(1.2rem,3vw,2.3rem); color:#fff; background:#0F4C5C;
              border-radius:.75rem; border-bottom:5px solid #2A9D8F;}}
          .wardip-hero img {{width:clamp(110px,17vw,190px); height:auto; flex:none;}}
          .wardip-hero h1 {{color:#fff; font-size:clamp(1.45rem,3vw,2.35rem);
              line-height:1.15; margin:0; padding:0;}}
          .wardip-hero p {{color:#E8F4F6; margin:.45rem 0 0;}}
          @media(max-width:580px) {{
              .wardip-hero {{align-items:flex-start; flex-direction:column; gap:.7rem;}}
          }}
        </style>
        <header class="wardip-hero">
          {logo}
          <div><h1>Painel de monitorização WARDIP</h1>
          <p>Guiné-Bissau · Formações, seguimento e Startup</p></div>
        </header>
    """)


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
    start = first.date_input("Data inicial", today.replace(month=1, day=1), format="DD/MM/YYYY", key=f"{pdf_key}_start")
    end = second.date_input("Data final", today, format="DD/MM/YYYY", key=f"{pdf_key}_end")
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


def show_freshness(bundle: dict | None) -> None:
    if not bundle:
        return
    generated_at = str(bundle.get("meta", {}).get("generated_at", ""))
    if not generated_at:
        return
    try:
        value = datetime.fromisoformat(generated_at.removesuffix(" UTC"))
        generated_at = value.strftime("%d/%m/%Y às %H:%M")
    except ValueError:
        pass
    st.caption(f"Última atualização desta atividade · {generated_at}")


def main() -> None:
    header()
    activity = st.radio("Escolha a atividade", [TRAINING_ACTIVITY, STARTUP_ACTIVITY], horizontal=True)
    is_startup = activity == STARTUP_ACTIVITY
    activity_key = "startup" if is_startup else "training"
    pdf_key = f"prepared_pdf_{activity_key}"
    st.caption(
        "Inscrições no programa e perfil dos participantes."
        if is_startup else "Inscrições, conclusões e resultados do seguimento aos seis meses."
    )
    if st.button(f"Atualizar dados · {activity}", type="primary"):
        update_kobo(activity, is_startup, pdf_key)

    freshness = st.empty()
    if is_startup:
        pages = [STARTUP_REGISTRATION_PAGE, PDF_PAGE]
    else:
        overview, *details = TRAINING_PAGE_VIEWS
        pages = [overview, PDF_PAGE, *details, FILES_PAGE]
    page = st.radio(f"Consultar · {activity}", pages, horizontal=True, key=f"{activity_key}_page")
    if page == PDF_PAGE:
        report_page(activity, is_startup, pdf_key)

    bundle = activity_snapshot(is_startup)
    with freshness.container():
        show_freshness(bundle)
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

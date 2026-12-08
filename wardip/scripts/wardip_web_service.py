"""Local server operations for the WARDIP Streamlit dashboard."""

from __future__ import annotations

import json
from datetime import date, datetime, timezone
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import RLock
from uuid import uuid4
from zipfile import BadZipFile, ZipFile

import pandas as pd

from startup_wardip import STARTUP_RAW_NAME, analyse_startup


SYSTEM_DIR = Path(__file__).resolve().parents[1]
SNAPSHOT_PATH = SYSTEM_DIR / "data" / "controlo" / "bundle_operacional_atual.json"
STARTUP_PATH = SYSTEM_DIR / "data" / "raw_kobo" / STARTUP_RAW_NAME
OUTPUT_DIR = SYSTEM_DIR / "outputs" / "entregaveis"
RETURN_DIR = SYSTEM_DIR / "outputs" / "historico" / "retornos_odc"
WORKBOOKS = {"dashboard": "WARDIP_Dashboard.xlsx", "odc": "WARDIP_ODC_Confirmacao.xlsx"}
ODC_SHEETS = {"1_Controle_Cursos_ODC", "2_Validacao_Alunos_ODC"}
MAX_RETURN_SIZE = 20 * 1024 * 1024
OPERATIONS = RLock()


class WebServiceError(RuntimeError):
    """An operational error safe to display in the browser."""


def read_snapshot() -> dict | None:
    with OPERATIONS:
        try:
            snapshot = json.loads(SNAPSHOT_PATH.read_text(encoding="utf-8"))
        except FileNotFoundError:
            return None
        except (OSError, UnicodeError, json.JSONDecodeError):
            raise WebServiceError("Não foi possível ler os indicadores guardados. Tente atualizar os dados.") from None
        if not isinstance(snapshot, dict) or not isinstance(snapshot.get("kpis"), dict):
            raise WebServiceError("O ficheiro de indicadores está incompleto. Atualize os dados para o reconstruir.")
        return snapshot


def read_startup_snapshot() -> dict | None:
    with OPERATIONS:
        try:
            # The last successful Startup export also provides its own update date.
            updated_at = datetime.fromtimestamp(STARTUP_PATH.stat().st_mtime, timezone.utc)
            records = pd.read_excel(STARTUP_PATH).to_dict("records")
        except FileNotFoundError:
            return None
        except (OSError, ValueError, KeyError, BadZipFile):
            raise WebServiceError("Não foi possível ler os registos de Startup guardados. Tente atualizar os dados de Startup.") from None
        return {"startup": analyse_startup(records), "meta": {"generated_at": updated_at.isoformat()}}


def refresh(*, startup: bool = False) -> None:
    """Refresh only the selected activity using read-only Kobo requests."""
    import fluxo_odc_wardip as fluxo
    from requests import RequestException

    # The same credential is used by both interfaces. Missing configuration
    # raises an actionable ValueError before any files or external data change.
    try:
        fluxo.get_kobo_token()
    except (OSError, UnicodeError):
        raise WebServiceError("Não foi possível ler a configuração local do Kobo. Verifique o ficheiro do token.") from None
    # Africa/Bissau is UTC and has no daylight saving time.
    analysis_date = pd.Timestamp(datetime.now(timezone.utc).date())
    with OPERATIONS:
        try:
            if startup:
                fluxo.download_kobo_export(fluxo.STARTUP_SOURCE)
            else:
                fluxo.update_dashboard_file(
                    analysis_date,
                    fluxo.gestor.DEFAULT_LOW_ENROLLMENT_THRESHOLD,
                    delete_wrong_courses=False,
                )
        except RequestException:
            raise WebServiceError(
                "Não foi possível consultar o Kobo. Verifique a ligação e as permissões do formulário."
            ) from None
        except OSError:
            raise WebServiceError(
                "Não foi possível atualizar os ficheiros. Feche os ficheiros WARDIP no Excel e tente novamente."
            ) from None
        except Exception:
            raise WebServiceError(
                "Não foi possível concluir a atualização. Verifique a ligação ao Kobo e tente novamente."
            ) from None


def generate_pdf(start: date, end: date, *, startup: bool = False) -> tuple[str, bytes]:
    if not isinstance(start, date) or not isinstance(end, date):
        raise ValueError("Indique a data inicial e a data final.")
    start_date = pd.Timestamp(start).normalize()
    end_date = pd.Timestamp(end).normalize()
    if start_date > end_date:
        raise ValueError("A data inicial deve ser anterior ou igual à data final.")

    activity = "Startup" if startup else "Formacoes_e_Seguimento"
    name = f"WARDIP_{activity}_{start_date:%Y-%m-%d}_a_{end_date:%Y-%m-%d}.pdf"
    with OPERATIONS:
        refresh(startup=startup)
        try:
            from gerar_pdf_wardip import build_pdf, build_startup_pdf

            with TemporaryDirectory(prefix="wardip_pdf_") as temp_dir:
                output_path = Path(temp_dir) / name
                build_report = build_startup_pdf if startup else build_pdf
                build_report(start_date, end_date, output_path)
                return name, output_path.read_bytes()
        except (Exception, SystemExit):
            raise WebServiceError(
                "Os dados foram atualizados, mas o PDF não foi preparado. Confirme os componentes da instalação e tente novamente."
            ) from None


def read_download(kind: str) -> tuple[str, bytes] | None:
    name = WORKBOOKS.get(kind)
    if name is None:
        raise ValueError("Escolha um ficheiro disponível para descarregar.")
    with OPERATIONS:
        try:
            return name, (OUTPUT_DIR / name).read_bytes()
        except FileNotFoundError:
            return None
        except OSError:
            raise WebServiceError("Não foi possível abrir o ficheiro. Feche o Excel e tente novamente.") from None


def archive_return(name: str, data: bytes) -> str:
    """Keep a completed ODC workbook in the local history."""
    if Path(name).suffix.lower() != ".xlsx" or not data:
        raise ValueError("Escolha o ficheiro Excel (.xlsx) preenchido pela ODC.")
    if len(data) > MAX_RETURN_SIZE:
        raise ValueError("O ficheiro de retorno deve ter até 20 MB.")
    try:
        from openpyxl import load_workbook

        with ZipFile(BytesIO(data)) as contents:
            if sum(item.file_size for item in contents.infolist()) > 10 * MAX_RETURN_SIZE:
                raise ValueError
        workbook = load_workbook(BytesIO(data), read_only=True, data_only=True)
        try:
            if not ODC_SHEETS.issubset(workbook.sheetnames):
                raise ValueError
        finally:
            workbook.close()
    except Exception:
        raise ValueError("Use o ficheiro de retorno da ODC com as folhas originais do painel.") from None

    stamp = datetime.now(timezone.utc).strftime("%Y-%m-%d_%H%M%S")
    archive_name = f"WARDIP_ODC_Acoes_Realizadas_{stamp}_{uuid4().hex[:8]}.xlsx"
    with OPERATIONS:
        try:
            RETURN_DIR.mkdir(parents=True, exist_ok=True)
            (RETURN_DIR / archive_name).write_bytes(data)
        except OSError:
            raise WebServiceError("Não foi possível guardar o retorno da ODC no histórico.") from None
    return archive_name

from __future__ import annotations

import argparse
import json
import os
import shutil
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import requests
from openpyxl import load_workbook

import gestor_wardip as gestor
from gerar_excel_wardip import build_dashboard_workbook, build_odc_workbook_simples
from seguimento_wardip import FOLLOWUP_ASSET_UID, analyse_followup
from analise_niveis import aggregate_levels, outside_catalog, payload as analysis_payload
from startup_wardip import STARTUP_ASSET_UID, STARTUP_RAW_NAME


ROOT = gestor.ROOT
RAW_DIR = gestor.RAW_DIR
FORM_DIR = gestor.FORM_DIR
OUTPUT_DIR = ROOT / "outputs" / "entregaveis"
ARCHIVE_DIR = ROOT / "outputs" / "historico"
RAW_ARCHIVE_DIR = ARCHIVE_DIR / "raw_kobo"
CONTROL_DIR = ROOT / "data" / "controlo"
OPERATIONAL_DIR = ROOT / "data" / "operacional"
DECISIONS_PATH = CONTROL_DIR / "decisoes_odc.xlsx"
DELETE_LOG_PATH = CONTROL_DIR / "apagamentos_kobo.csv"
DELETE_PREVIEW_PATH = CONTROL_DIR / "previsao_apagamentos_kobo.xlsx"
HISTORY_PATH = CONTROL_DIR / "historico_execucoes.csv"
BUNDLE_PATH = CONTROL_DIR / "bundle_operacional_atual.json"
ODC_PATH = OUTPUT_DIR / "WARDIP_ODC_Confirmacao.xlsx"
DASHBOARD_PATH = OUTPUT_DIR / "WARDIP_Dashboard.xlsx"
REG_OPERATIONAL_PATH = OPERATIONAL_DIR / "reg_operacional.xlsx"
EVAL_OPERATIONAL_PATH = OPERATIONAL_DIR / "eval_operacional.xlsx"
FOLLOWUP_OPERATIONAL_PATH = OPERATIONAL_DIR / "seguimento_operacional.xlsx"

KOBO_TIMEOUT_SECONDS = 120


@dataclass(frozen=True)
class KoboSource:
    slug: str
    asset_uid: str
    export_url: str
    raw_path: Path
    archive_prefix: str
    kind: str
    allow_empty: bool = False

    @property
    def data_url(self) -> str:
        return f"https://kf.kobotoolbox.org/api/v2/assets/{self.asset_uid}/data/"

    def submission_url(self, submission_id: str) -> str:
        return f"{self.data_url}{submission_id}/"


KOBO_SOURCES: dict[str, KoboSource] = {
    "reg_v2": KoboSource(
        slug="reg_v2",
        asset_uid="aeLjnVxq4wcuWaUnr7MVNN",
        export_url=gestor.REG_V2_URL,
        raw_path=RAW_DIR / "reg_v2.xlsx",
        archive_prefix="reg_v2",
        kind="registo",
    ),
    "eval_v2": KoboSource(
        slug="eval_v2",
        asset_uid="aw6yopP4wVFfpBMwz2Qhmk",
        export_url=gestor.EVAL_V2_URL,
        raw_path=RAW_DIR / "eval_v2.xlsx",
        archive_prefix="eval_v2",
        kind="avaliacao",
    ),
    "followup_v1": KoboSource(
        slug="followup_v1",
        asset_uid=FOLLOWUP_ASSET_UID,
        export_url="",
        raw_path=RAW_DIR / "followup_v1.xlsx",
        archive_prefix="followup_v1",
        kind="seguimento",
        allow_empty=True,
    ),
}
STARTUP_SOURCE = KoboSource(
    slug="startup_v1",
    asset_uid=STARTUP_ASSET_UID,
    export_url="",
    raw_path=RAW_DIR / STARTUP_RAW_NAME,
    archive_prefix="startup_v1",
    kind="startup",
    allow_empty=True,
)

COURSE_DECISION_COLUMNS = [
    "decision_ts",
    "course_code",
    "course_label",
    "estado_odc",
    "edicao_odc",
    "source_file",
]
STUDENT_DECISION_COLUMNS = [
    "decision_ts",
    "decision_key",
    "reference_type",
    "reference_value",
    "person_course_key",
    "submission_id_reg",
    "submission_id_eval",
    "course_code",
    "course_label",
    "full_name",
    "email",
    "estado_registo",
    "classificacao_sistema",
    "comentario_sistema",
    "confirmacao_odc",
    "acao_odc",
    "comentario_odc",
    "source_file",
]
DELETE_LOG_COLUMNS = [
    "timestamp",
    "tipo_base",
    "asset_uid",
    "submission_id",
    "course_code",
    "course_label",
    "full_name",
    "email",
    "motivo",
    "http_status",
    "resultado",
    "source_file",
]
HISTORY_COLUMNS = [
    "timestamp",
    "etapa",
    "registos_brutos",
    "avaliacoes_brutas",
    "registos_operacionais",
    "avaliacoes_operacionais",
    "dashboard",
    "ficheiro_odc",
    "nota",
]

STATUS_ORDER = {
    "Registo por rever": 1,
    "Avaliacao por rever": 2,
    "Duplicado no registo": 3,
    "Duplicado na avaliacao": 4,
    "Avaliou curso diferente": 5,
    "Inscrito sem avaliar": 6,
    "Inscrito e avaliou": 7,
}

SUCCESSFUL_DELETE_RESULTS = {"apagado", "ja_nao_existia"}


@dataclass
class DecisionState:
    courses_raw: pd.DataFrame
    students_raw: pd.DataFrame
    latest_course: dict[str, dict[str, object]]
    latest_student: dict[str, dict[str, object]]


@dataclass
class DecisionFilters:
    courses_not_started: set[str]
    reg_removed_submission_ids: set[str]
    eval_removed_submission_ids: set[str]
    legacy_reg_removed_keys: set[str]
    legacy_eval_removed_keys: set[str]


def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path


def timestamp_now() -> str:
    return pd.Timestamp.now("UTC").strftime("%Y-%m-%d %H:%M:%S UTC")


def stamp_for_file() -> str:
    return pd.Timestamp.now().strftime("%Y-%m-%d_%H%M%S")


def text(value: object) -> str:
    return gestor.text(value)


def norm_text(value: object) -> str:
    return gestor.norm_text(value)


def normalize_submission_id(value: object) -> str:
    raw = text(value)
    if raw == "":
        return ""
    try:
        numeric = float(raw)
        if numeric.is_integer():
            return str(int(numeric))
    except Exception:
        pass
    return raw


def normalize_course_status(value: object) -> str:
    raw = norm_text(value)
    mapping = {
        "nao iniciou": "nao_iniciou",
        "nao iniciaram": "nao_iniciou",
        "nao iniciado": "nao_iniciou",
        "nao iniciada": "nao_iniciou",
        "nao iniciou ainda": "nao_iniciou",
        "iniciou": "iniciou",
        "em curso": "em_curso",
        "realizada": "realizada",
        "concluido": "realizada",
        "concluida": "realizada",
    }
    return mapping.get(raw, raw)


def normalize_action(value: object) -> str:
    raw = norm_text(value)
    mapping = {
        "": "",
        "manter": "manter",
        "ok": "manter",
        "apagar registo": "apagar_registo",
        "apagar_registo": "apagar_registo",
        "apagar registro": "apagar_registo",
        "apagar avaliacao": "apagar_avaliacao",
        "apagar_avaliacao": "apagar_avaliacao",
        "apagar avaliacao e pedir nova": "apagar_avaliacao",
        "apagar ambos": "apagar_ambos",
        "apagar_ambos": "apagar_ambos",
        "apagar registo e avaliacao": "apagar_ambos",
        "apagar registro e avaliacao": "apagar_ambos",
        "reinscrever e reavaliar": "apagar_ambos",
    }
    return mapping.get(raw, raw)


def normalize_confirmation(value: object) -> str:
    raw = norm_text(value)
    mapping = {
        "": "",
        "correto": "correto",
        "correcto": "correto",
        "ok": "correto",
        "sim": "correto",
        "pertence": "correto",
        "pertence a turma": "correto",
        "curso errado": "curso_errado",
        "errado": "curso_errado",
        "incorreto": "curso_errado",
        "incorrecto": "curso_errado",
        "nao pertence": "curso_errado",
        "nao pertence a turma": "curso_errado",
        "turma errada": "curso_errado",
    }
    return mapping.get(raw, raw)


def display_confirmation_value(latest: dict[str, object]) -> str:
    confirmation = normalize_confirmation(latest.get("confirmacao_odc"))
    if confirmation:
        return confirmation
    action = normalize_action(latest.get("acao_odc"))
    return "curso_errado" if action in {"apagar_registo", "apagar_avaliacao", "apagar_ambos"} else ""


def action_removes_registration(action: str) -> bool:
    return action in {"apagar_registo", "apagar_ambos"}


def action_removes_evaluation(action: str) -> bool:
    return action in {"apagar_avaliacao", "apagar_ambos"}


def copy_with_date(source: Path, prefix: str, target_dir: Path | None = None) -> Path:
    archive_dir = ensure_dir(target_dir or ARCHIVE_DIR)
    target = archive_dir / f"{prefix}_{stamp_for_file()}{source.suffix}"
    shutil.copy2(source, target)
    return target


def ensure_columns(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    frame = df.copy()
    for column in columns:
        if column not in frame.columns:
            frame[column] = ""
    return frame[columns].copy()


def get_kobo_token() -> str:
    token = os.environ.get("KOBO_TOKEN", "").strip()
    local_file = ROOT / "data" / "kobo_token.local"
    if not token and local_file.is_file():
        token = local_file.read_text(encoding="utf-8-sig").strip()
    if not token:
        raise ValueError("Configure KOBO_TOKEN no servidor ou o ficheiro data/kobo_token.local para atualizar os dados.")
    return token


def kobo_headers() -> dict[str, str]:
    return {"Authorization": f"Token {get_kobo_token()}"}


def flatten_kobo_submission(record: dict[str, object]) -> dict[str, object]:
    """Converte uma submissao JSON do Kobo nas colunas usadas pelo sistema."""
    flattened: dict[str, object] = {}
    for key, value in record.items():
        column = str(key)
        if isinstance(value, (dict, list)):
            value = json.dumps(value, ensure_ascii=False)
        flattened[column] = value
        short_column = column.rsplit("/", 1)[-1]
        if short_column not in flattened:
            flattened[short_column] = value
    return flattened


def download_kobo_export(source: KoboSource) -> dict[str, object]:
    """Le todas as submissoes atuais diretamente da API de dados do Kobo."""
    ensure_dir(source.raw_path.parent)
    url: str | None = source.data_url
    params: dict[str, object] | None = {"limit": 1000}
    records: list[dict[str, object]] = []
    resolved_url = source.data_url
    while url:
        response = requests.get(
            url,
            headers=kobo_headers(),
            params=params,
            timeout=KOBO_TIMEOUT_SECONDS,
        )
        try:
            response.raise_for_status()
            payload = response.json()
            page_records = payload.get("results", []) if isinstance(payload, dict) else []
            if not isinstance(page_records, list):
                raise ValueError(f"Resposta inesperada da API Kobo para {source.slug}.")
            records.extend(flatten_kobo_submission(record) for record in page_records if isinstance(record, dict))
            resolved_url = response.url
            next_url = payload.get("next") if isinstance(payload, dict) else None
            url = str(next_url) if next_url else None
            params = None
        finally:
            response.close()

    if not records and not source.allow_empty:
        raise ValueError(f"O Kobo nao devolveu submissoes para {source.slug}; a base anterior foi preservada.")

    temp_path = source.raw_path.with_name(f"{source.raw_path.stem}.download{source.raw_path.suffix}")
    try:
        pd.DataFrame(records).to_excel(temp_path, index=False, engine="openpyxl")
        temp_path.replace(source.raw_path)
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)

    archived = copy_with_date(source.raw_path, source.archive_prefix, RAW_ARCHIVE_DIR)
    return {
        "slug": source.slug,
        "kind": source.kind,
        "raw_path": str(source.raw_path),
        "historico": str(archived),
        "resolved_url": resolved_url,
        "submissoes": len(records),
    }


def download_kobo_exports() -> dict[str, dict[str, object]]:
    results: dict[str, dict[str, object]] = {}
    for source in KOBO_SOURCES.values():
        results[source.slug] = download_kobo_export(source)
    return results


def build_student_decision_key(
    submission_id_reg: object = "",
    submission_id_eval: object = "",
    person_course_key: object = "",
    reference_type: object = "",
    reference_value: object = "",
) -> str:
    parts: list[str] = []
    reg_id = normalize_submission_id(submission_id_reg)
    eval_id = normalize_submission_id(submission_id_eval)
    if reg_id:
        parts.append(f"reg:{reg_id}")
    if eval_id:
        parts.append(f"eval:{eval_id}")
    if parts:
        return "|".join(parts)

    person_course = text(person_course_key)
    if person_course:
        return f"pc:{person_course}"

    ref_type = text(reference_type)
    ref_value = text(reference_value)
    if ref_type or ref_value:
        return f"ref:{ref_type}:{ref_value}"
    return ""


def decision_lookup_keys(
    submission_id_reg: object = "",
    submission_id_eval: object = "",
    person_course_key: object = "",
    reference_type: object = "",
    reference_value: object = "",
) -> list[str]:
    keys: list[str] = []
    for candidate in [
        build_student_decision_key(submission_id_reg, submission_id_eval, person_course_key, reference_type, reference_value),
        build_student_decision_key(submission_id_reg=submission_id_reg),
        build_student_decision_key(submission_id_eval=submission_id_eval),
        build_student_decision_key(person_course_key=person_course_key),
        build_student_decision_key(reference_type=reference_type, reference_value=reference_value),
    ]:
        if candidate and candidate not in keys:
            keys.append(candidate)
    return keys


def latest_student_decision(
    latest_student: dict[str, dict[str, object]],
    submission_id_reg: object = "",
    submission_id_eval: object = "",
    person_course_key: object = "",
    reference_type: object = "",
    reference_value: object = "",
) -> dict[str, object]:
    for key in decision_lookup_keys(
        submission_id_reg=submission_id_reg,
        submission_id_eval=submission_id_eval,
        person_course_key=person_course_key,
        reference_type=reference_type,
        reference_value=reference_value,
    ):
        if key in latest_student:
            return latest_student[key]
    return {}


def load_decisions() -> DecisionState:
    ensure_dir(CONTROL_DIR)
    if not DECISIONS_PATH.exists():
        return DecisionState(
            courses_raw=pd.DataFrame(columns=COURSE_DECISION_COLUMNS),
            students_raw=pd.DataFrame(columns=STUDENT_DECISION_COLUMNS),
            latest_course={},
            latest_student={},
        )

    courses = ensure_columns(pd.read_excel(DECISIONS_PATH, sheet_name="cursos"), COURSE_DECISION_COLUMNS)
    students = ensure_columns(pd.read_excel(DECISIONS_PATH, sheet_name="alunos"), STUDENT_DECISION_COLUMNS)

    latest_course: dict[str, dict[str, object]] = {}
    if len(courses):
        ordered = courses.copy()
        ordered["decision_ts_sort"] = pd.to_datetime(ordered["decision_ts"], errors="coerce")
        ordered = ordered.sort_values(["decision_ts_sort", "course_label"], ascending=[True, True]).reset_index(drop=True)
        for _, row in ordered.iterrows():
            course_code = text(row.get("course_code"))
            if not course_code:
                continue
            latest_course[course_code] = row.to_dict()

    latest_student: dict[str, dict[str, object]] = {}
    if len(students):
        ordered = students.copy()
        ordered["decision_ts_sort"] = pd.to_datetime(ordered["decision_ts"], errors="coerce")
        ordered = ordered.sort_values(["decision_ts_sort", "course_label", "full_name"], ascending=[True, True, True]).reset_index(drop=True)
        for _, row in ordered.iterrows():
            action = normalize_action(row.get("acao_odc"))
            if not action:
                continue
            decision_key = text(row.get("decision_key")) or build_student_decision_key(
                submission_id_reg=row.get("submission_id_reg"),
                submission_id_eval=row.get("submission_id_eval"),
                person_course_key=row.get("person_course_key"),
                reference_type=row.get("reference_type"),
                reference_value=row.get("reference_value"),
            )
            if not decision_key:
                continue
            payload = row.to_dict()
            payload["decision_key"] = decision_key
            latest_student[decision_key] = payload

    return DecisionState(courses_raw=courses, students_raw=students, latest_course=latest_course, latest_student=latest_student)


def save_decisions(courses_new: pd.DataFrame, students_new: pd.DataFrame) -> None:
    state = load_decisions()
    courses_new = ensure_columns(courses_new, COURSE_DECISION_COLUMNS)
    students_new = ensure_columns(students_new, STUDENT_DECISION_COLUMNS)

    courses = pd.concat([state.courses_raw, courses_new], ignore_index=True) if len(courses_new) else state.courses_raw
    students = pd.concat([state.students_raw, students_new], ignore_index=True) if len(students_new) else state.students_raw

    ensure_dir(CONTROL_DIR)
    with pd.ExcelWriter(DECISIONS_PATH, engine="openpyxl") as writer:
        courses.to_excel(writer, sheet_name="cursos", index=False)
        students.to_excel(writer, sheet_name="alunos", index=False)


def load_delete_log() -> pd.DataFrame:
    ensure_dir(CONTROL_DIR)
    if not DELETE_LOG_PATH.exists():
        return pd.DataFrame(columns=DELETE_LOG_COLUMNS)
    return ensure_columns(pd.read_csv(DELETE_LOG_PATH), DELETE_LOG_COLUMNS)


def append_delete_log(rows: list[dict[str, object]]) -> None:
    if not rows:
        return
    ensure_dir(CONTROL_DIR)
    df = pd.DataFrame(rows, columns=DELETE_LOG_COLUMNS)
    if DELETE_LOG_PATH.exists():
        df.to_csv(DELETE_LOG_PATH, mode="a", header=False, index=False, encoding="utf-8-sig")
    else:
        df.to_csv(DELETE_LOG_PATH, index=False, encoding="utf-8-sig")


def build_delete_summary(targets: list[dict[str, object]]) -> dict[str, object]:
    by_type: dict[str, int] = {}
    by_reason: dict[str, int] = {}
    for target in targets:
        tipo = text(target.get("tipo_base"))
        motivo = text(target.get("motivo"))
        by_type[tipo] = by_type.get(tipo, 0) + 1
        by_reason[motivo] = by_reason.get(motivo, 0) + 1

    return {
        "total": len(targets),
        "por_tipo_base": [{"tipo_base": key, "quantidade": value} for key, value in sorted(by_type.items())],
        "por_motivo": [{"motivo": key, "quantidade": value} for key, value in sorted(by_reason.items(), key=lambda item: (-item[1], item[0]))],
    }


def build_delete_samples(targets: list[dict[str, object]], limit: int = 15) -> list[dict[str, object]]:
    sample: list[dict[str, object]] = []
    for target in targets[:limit]:
        sample.append(
            {
                "tipo_base": text(target.get("tipo_base")),
                "submission_id": normalize_submission_id(target.get("submission_id")),
                "full_name": text(target.get("full_name")),
                "email": text(target.get("email")),
                "course_label": text(target.get("course_label")),
                "motivo": text(target.get("motivo")),
            }
        )
    return sample


def write_delete_preview_file(targets: list[dict[str, object]]) -> str:
    ensure_dir(CONTROL_DIR)
    columns = ["tipo_base", "submission_id", "full_name", "email", "course_label", "course_code", "motivo", "source_file"]
    df = pd.DataFrame(targets)
    if len(df):
        df = df[columns].copy()
    else:
        df = pd.DataFrame(columns=columns)
    df.to_excel(DELETE_PREVIEW_PATH, index=False)
    return str(DELETE_PREVIEW_PATH)


def format_delete_result_human(result: dict[str, object]) -> str:
    lines: list[str] = []
    escopo = text(result.get("escopo"))
    title = "PRE-VISUALIZACAO DE APAGAMENTO KOBO" if result.get("simular") else "RESULTADO DO APAGAMENTO KOBO"
    lines.append(title)
    lines.append(f"Modo: {escopo}")
    lines.append(f"Pendentes: {int(result.get('pendentes') or 0)}")

    summary = result.get("resumo") or {}
    by_type = summary.get("por_tipo_base") or []
    if by_type:
        lines.append("Por tipo:")
        for row in by_type:
            lines.append(f"- {row['tipo_base']}: {row['quantidade']}")

    by_reason = summary.get("por_motivo") or []
    if by_reason:
        lines.append("Por motivo:")
        for row in by_reason:
            lines.append(f"- {row['motivo']}: {row['quantidade']}")

    samples = result.get("amostra") or []
    if samples:
        lines.append("Amostra do que sera apagado:")
        for row in samples:
            lines.append(
                f"- [{row['tipo_base']}] {row['submission_id']} | {row['full_name']} | {row['email']} | {row['course_label']} | {row['motivo']}"
            )

    preview_file = text(result.get("preview_file"))
    if preview_file:
        lines.append(f"Lista completa: {preview_file}")

    if not result.get("simular"):
        lines.append(f"Apagados: {int(result.get('apagados') or 0)}")
        lines.append(f"Ja nao existiam: {int(result.get('ja_nao_existiam') or 0)}")
        lines.append(f"Erros: {int(result.get('erros') or 0)}")

    return "\n".join(lines)


def append_history(row: dict[str, object]) -> None:
    ensure_dir(CONTROL_DIR)
    df = pd.DataFrame([row], columns=HISTORY_COLUMNS)
    if HISTORY_PATH.exists():
        df.to_csv(HISTORY_PATH, mode="a", header=False, index=False, encoding="utf-8-sig")
    else:
        df.to_csv(HISTORY_PATH, index=False, encoding="utf-8-sig")


def build_decision_filters(state: DecisionState) -> DecisionFilters:
    courses_not_started = {
        course_code
        for course_code, row in state.latest_course.items()
        if normalize_course_status(row.get("estado_odc")) == "nao_iniciou"
    }

    reg_removed_submission_ids: set[str] = set()
    eval_removed_submission_ids: set[str] = set()
    legacy_reg_removed_keys: set[str] = set()
    legacy_eval_removed_keys: set[str] = set()

    for row in state.latest_student.values():
        action = normalize_action(row.get("acao_odc"))
        if not action:
            continue

        person_course_key = text(row.get("person_course_key"))
        reg_id = normalize_submission_id(row.get("submission_id_reg"))
        eval_id = normalize_submission_id(row.get("submission_id_eval"))
        reference_type = text(row.get("reference_type"))
        reference_value = normalize_submission_id(row.get("reference_value")) or text(row.get("reference_value"))

        if action_removes_registration(action):
            if reg_id:
                reg_removed_submission_ids.add(reg_id)
            elif reference_type in {"submission_reg", "duplicate_reg", "unresolved_reg"} and reference_value:
                reg_removed_submission_ids.add(reference_value)
            elif person_course_key:
                legacy_reg_removed_keys.add(person_course_key)

        if action_removes_evaluation(action):
            if eval_id:
                eval_removed_submission_ids.add(eval_id)
            elif reference_type in {"submission_eval", "duplicate_eval", "invalid_eval"} and reference_value:
                eval_removed_submission_ids.add(reference_value)
            elif person_course_key:
                legacy_eval_removed_keys.add(person_course_key)

    return DecisionFilters(
        courses_not_started=courses_not_started,
        reg_removed_submission_ids=reg_removed_submission_ids,
        eval_removed_submission_ids=eval_removed_submission_ids,
        legacy_reg_removed_keys=legacy_reg_removed_keys,
        legacy_eval_removed_keys=legacy_eval_removed_keys,
    )


def base_student_row(
    *,
    course_label: str,
    full_name: str,
    email: str,
    estado_registo: str,
    acao_sistema: str,
    classificacao_sistema: str,
    comentario_sistema: str,
    confirmacao_odc: str,
    acao_odc: str,
    comentario_odc: str,
    course_code: str,
    submission_id_reg: str,
    submission_id_eval: str,
    person_course_key: str,
    reference_type: str,
    reference_value: str,
) -> list[object]:
    decision_key = build_student_decision_key(
        submission_id_reg=submission_id_reg,
        submission_id_eval=submission_id_eval,
        person_course_key=person_course_key,
        reference_type=reference_type,
        reference_value=reference_value,
    )
    return [
        course_label,
        full_name,
        email,
        estado_registo,
        acao_sistema,
        classificacao_sistema,
        comentario_sistema,
        confirmacao_odc,
        acao_odc,
        comentario_odc,
        course_code,
        submission_id_reg,
        submission_id_eval,
        decision_key,
        person_course_key,
        reference_type,
        reference_value,
    ]


def build_people_rows(reg_clean: pd.DataFrame, eval_course: pd.DataFrame, latest_student: dict[str, dict[str, object]]) -> list[list[object]]:
    people: dict[str, dict[str, object]] = {}

    for _, row in reg_clean.iterrows():
        key = text(row.get("person_course_key"))
        if not key:
            continue
        current = people.setdefault(
            key,
            {
                "course_label": text(row.get("course_label")),
                "full_name": text(row.get("full_name")),
                "email": text(row.get("email")),
                "course_code": text(row.get("course_code")),
                "submission_id_reg": "",
                "submission_id_eval": "",
                "has_registration": False,
                "has_evaluation": False,
            },
        )
        current["has_registration"] = True
        current["submission_id_reg"] = normalize_submission_id(row.get("submission_id"))
        current["course_label"] = current["course_label"] or text(row.get("course_label"))
        current["full_name"] = current["full_name"] or text(row.get("full_name"))
        current["email"] = current["email"] or text(row.get("email"))
        current["course_code"] = current["course_code"] or text(row.get("course_code"))

    for _, row in eval_course.iterrows():
        key = text(row.get("person_course_key"))
        if not key:
            continue
        current = people.setdefault(
            key,
            {
                "course_label": text(row.get("course_label")),
                "full_name": text(row.get("full_name")),
                "email": text(row.get("email")),
                "course_code": text(row.get("course_code")),
                "submission_id_reg": "",
                "submission_id_eval": "",
                "has_registration": False,
                "has_evaluation": False,
            },
        )
        current["has_evaluation"] = True
        current["submission_id_eval"] = normalize_submission_id(row.get("submission_id"))
        current["course_label"] = current["course_label"] or text(row.get("course_label"))
        current["full_name"] = current["full_name"] or text(row.get("full_name"))
        current["email"] = current["email"] or text(row.get("email"))
        current["course_code"] = current["course_code"] or text(row.get("course_code"))

    registered_courses_by_email: dict[str, list[str]] = {}
    for _, reg_row in reg_clean.iterrows():
        email_key = norm_text(reg_row.get("email"))
        course_label = text(reg_row.get("course_label"))
        if email_key and course_label:
            registered_courses_by_email.setdefault(email_key, []).append(course_label)
    registered_courses_by_email = {
        key: sorted(set(labels)) for key, labels in registered_courses_by_email.items()
    }

    rows: list[list[object]] = []
    for person_course_key, record in people.items():
        status = "Inscrito e avaliou"
        system_action = "ODC confirmar turma"
        classification = "Valido"
        system_comment = "Sem acao imediata. A ODC so precisa marcar curso_errado se confirmar que o aluno nao pertence a esta turma."
        if record["has_registration"] and not record["has_evaluation"]:
            status = "Inscrito sem avaliar"
            system_action = "Pedir avaliacao ao aluno"
            classification = "Falta avaliacao"
            system_comment = "O aluno esta inscrito, mas ainda nao preencheu a avaliacao final. A ODC deve pedir ao aluno para fazer a avaliacao."
        elif not record["has_registration"] and record["has_evaluation"]:
            correct_courses = registered_courses_by_email.get(norm_text(record["email"]), [])
            courses_text = "; ".join(correct_courses) if correct_courses else "os cursos da inscricao"
            status = "Avaliou curso diferente"
            system_action = f"Avaliacao errada sera apagada. Pedir avaliacao em: {courses_text}"
            classification = "Apagamento automatico"
            system_comment = f"O aluno avaliou {record['course_label']}, mas nao esta inscrito nesse curso. O sistema apaga automaticamente esta avaliacao. A ODC deve pedir a avaliacao dos cursos corretos: {courses_text}."

        latest = latest_student_decision(
            latest_student,
            submission_id_reg=record["submission_id_reg"],
            submission_id_eval=record["submission_id_eval"],
            person_course_key=person_course_key,
            reference_type="person_course",
            reference_value=person_course_key,
        )
        rows.append(
            base_student_row(
                course_label=record["course_label"],
                full_name=record["full_name"],
                email=record["email"],
                estado_registo=status,
                acao_sistema=system_action,
                classificacao_sistema=classification,
                comentario_sistema=system_comment,
                confirmacao_odc=display_confirmation_value(latest),
                acao_odc=normalize_action(latest.get("acao_odc")),
                comentario_odc=text(latest.get("comentario_odc")),
                course_code=record["course_code"],
                submission_id_reg=record["submission_id_reg"],
                submission_id_eval=record["submission_id_eval"],
                person_course_key=person_course_key,
                reference_type="person_course",
                reference_value=person_course_key,
            )
        )

    rows.sort(key=lambda row: (text(row[0]), STATUS_ORDER.get(text(row[3]), 99), text(row[1])))
    return rows


def build_issue_rows(
    source_df: pd.DataFrame,
    *,
    issue_type: str,
    system_action: str,
    classification: str,
    system_comment: str,
    submission_kind: str,
    reference_type: str,
    latest_student: dict[str, dict[str, object]],
) -> list[list[object]]:
    if not len(source_df):
        return []

    frame = source_df.copy()
    for column in ["course_label", "course_raw", "full_name", "submission_time"]:
        if column not in frame.columns:
            frame[column] = ""

    ordered = frame.sort_values(
        ["course_label", "course_raw", "full_name", "submission_time"],
        ascending=[True, True, True, False],
        na_position="last",
    ).reset_index(drop=True)
    rows: list[list[object]] = []
    for _, row in ordered.iterrows():
        person_course_key = text(row.get("person_course_key"))
        submission_id = normalize_submission_id(row.get("submission_id"))
        course_label = text(row.get("course_label")) or text(row.get("course_raw")) or "(Curso por confirmar)"
        full_name = text(row.get("full_name"))
        email = text(row.get("email"))
        course_code = text(row.get("course_code"))
        submission_id_reg = submission_id if submission_kind == "reg" else ""
        submission_id_eval = submission_id if submission_kind == "eval" else ""
        reference_value = submission_id or person_course_key

        latest = latest_student_decision(
            latest_student,
            submission_id_reg=submission_id_reg,
            submission_id_eval=submission_id_eval,
            person_course_key=person_course_key,
            reference_type=reference_type,
            reference_value=reference_value,
        )
        rows.append(
            base_student_row(
                course_label=course_label,
                full_name=full_name,
                email=email,
                estado_registo=issue_type,
                acao_sistema=system_action,
                classificacao_sistema=classification,
                comentario_sistema=system_comment,
                confirmacao_odc=display_confirmation_value(latest),
                acao_odc=normalize_action(latest.get("acao_odc")),
                comentario_odc=text(latest.get("comentario_odc")),
                course_code=course_code,
                submission_id_reg=submission_id_reg,
                submission_id_eval=submission_id_eval,
                person_course_key=person_course_key,
                reference_type=reference_type,
                reference_value=reference_value,
            )
        )
    return rows


def build_course_payload(course_summary: pd.DataFrame, latest_course: dict[str, dict[str, object]]) -> dict[str, object]:
    filtered = course_summary.loc[
        (course_summary["registrations_clean"] > 0) | (course_summary["finalistas"] > 0),
        ["course_label", "course_code", "registrations_clean"],
    ].copy()
    filtered = filtered.sort_values(["course_label"]).reset_index(drop=True)
    rows: list[list[object]] = []
    for _, row in filtered.iterrows():
        course_code = text(row.get("course_code"))
        latest = latest_course.get(course_code, {})
        rows.append(
            [
                text(row.get("course_label")),
                text(latest.get("estado_odc")),
                text(latest.get("edicao_odc")),
                int(row.get("registrations_clean") or 0),
                course_code,
            ]
        )
    return {
        "columns": ["course_label", "estado_odc", "edicao_odc", "numero_alunos_inscritos", "course_code"],
        "rows": rows,
    }


def build_enrollment_roster_payload(reg_clean: pd.DataFrame, eval_course: pd.DataFrame) -> dict[str, object]:
    """Lista corrida de inscricoes validas e respetivo estado de avaliacao."""
    if "linked_registration" in eval_course.columns:
        evaluated_keys = set(eval_course.loc[eval_course["linked_registration"] == True, "person_course_key"])  # noqa: E712
    else:
        evaluated_keys = set(eval_course["person_course_key"])

    rows: list[list[object]] = []
    ordered = reg_clean.sort_values(["course_label", "full_name", "email"], na_position="last")
    for _, row in ordered.iterrows():
        person_course_key = text(row.get("person_course_key"))
        rows.append([
            text(row.get("course_label")), text(row.get("full_name")),
            text(row.get("email")), text(row.get("phone")),
            "Fez avaliacao" if person_course_key in evaluated_keys else "Nao fez avaliacao",
        ])
    return {
        "columns": ["course_label", "full_name", "email", "phone", "estado_avaliacao"],
        "rows": rows,
    }


def build_student_payload(
    reg_all: pd.DataFrame,
    reg_clean: pd.DataFrame,
    eval_all: pd.DataFrame,
    eval_course: pd.DataFrame,
    latest_student: dict[str, dict[str, object]],
) -> dict[str, object]:
    reg_dup = reg_all.loc[reg_all["qa_status"].isin(["dropped_duplicate", "dropped_duplicate_unresolved"])].copy()
    eval_dup = eval_all.loc[eval_all["qa_status"].isin(["dropped_duplicate_same_start", "dropped_duplicate_same_course"])].copy()
    reg_unresolved = reg_all.loc[reg_all["qa_status"] == "kept_unresolved"].copy()
    eval_invalid = eval_all.loc[eval_all["qa_status"] == "excluded_missing_course"].copy()

    rows = build_people_rows(reg_clean, eval_course, latest_student)
    rows.extend(
        build_issue_rows(
            reg_unresolved,
            issue_type="Registo por rever",
            system_action="ODC confirmar turma",
            classification="Curso por confirmar",
            system_comment="O curso informado nao bate com a lista oficial. A ODC so precisa marcar curso_errado se confirmar que este aluno nao pertence a esta turma.",
            submission_kind="reg",
            reference_type="unresolved_reg",
            latest_student=latest_student,
        )
    )
    rows.extend(
        build_issue_rows(
            eval_invalid,
            issue_type="Avaliacao por rever",
            system_action="ODC: pedir ao aluno uma nova avaliacao valida",
            classification="Seguimento da ODC com o aluno",
            system_comment="A avaliacao nao tem curso valido. A ODC deve pedir ao aluno que volte a avaliar corretamente; a ODC nao altera o Kobo.",
            submission_kind="eval",
            reference_type="invalid_eval",
            latest_student=latest_student,
        )
    )
    rows.extend(
        build_issue_rows(
            reg_dup,
            issue_type="Duplicado no registo",
            system_action="Informativo: Dona Filomena vai apagar o duplicado",
            classification="Informacao para a ODC",
            system_comment="Esta linha e apenas informativa para a ODC. Depois de enviar o ficheiro, Dona Filomena apaga este duplicado no painel.",
            submission_kind="reg",
            reference_type="duplicate_reg",
            latest_student=latest_student,
        )
    )
    rows.extend(
        build_issue_rows(
            eval_dup,
            issue_type="Duplicado na avaliacao",
            system_action="Informativo: Dona Filomena vai apagar o duplicado",
            classification="Informacao para a ODC",
            system_comment="Esta linha e apenas informativa para a ODC. Depois de enviar o ficheiro, Dona Filomena apaga este duplicado no painel.",
            submission_kind="eval",
            reference_type="duplicate_eval",
            latest_student=latest_student,
        )
    )
    rows.sort(key=lambda row: (text(row[0]), STATUS_ORDER.get(text(row[3]), 99), text(row[1]), text(row[4])))
    return {
        "columns": [
            "course_label",
            "full_name",
            "email",
            "estado_registo",
            "acao_sistema",
            "classificacao_sistema",
            "comentario_sistema",
            "confirmacao_odc",
            "acao_odc",
            "comentario_odc",
            "course_code",
            "submission_id_reg",
            "submission_id_eval",
            "decision_key",
            "person_course_key",
            "reference_type",
            "reference_value",
        ],
        "rows": rows,
    }


def build_bundle_operacional(
    catalog: pd.DataFrame,
    reg_all: pd.DataFrame,
    eval_all: pd.DataFrame,
    eval_edition_oper: pd.DataFrame,
    reg_oper: pd.DataFrame,
    eval_oper: pd.DataFrame,
    analysis_date: pd.Timestamp,
    threshold: int,
    decision_note: str,
    excluded_reg_count: int,
    excluded_eval_count: int,
) -> dict[str, object]:
    course_summary, top_courses, low_courses, started_courses, polo_summary, program_summary, modality_summary, status_summary = gestor.summarize_courses(
        catalog=catalog,
        reg_clean=reg_oper,
        eval_edition=eval_edition_oper,
        eval_course=eval_oper,
        analysis_date=analysis_date,
        threshold=threshold,
    )
    date_diagnostic = gestor.summarize_date_diagnostics(eval_oper)
    audit_df, reg_issues, eval_issues, source_summary, gender_summary, kpis, notes = gestor.build_audit_tables(
        reg_all=reg_all,
        eval_all=eval_all,
        reg_clean=reg_oper,
        eval_course=eval_oper,
        course_summary=course_summary,
        threshold=threshold,
    )

    extra_metrics = pd.DataFrame(
        [
            {"metric": "Registos excluidos por decisao ODC/curso", "value": excluded_reg_count, "note": "Excluidos da base operacional por curso nao iniciado ou decisao da ODC"},
            {"metric": "Avaliacoes excluidas por decisao ODC/curso", "value": excluded_eval_count, "note": "Excluidas da base operacional por curso nao iniciado ou decisao da ODC"},
        ]
    )
    audit_df = pd.concat([audit_df, extra_metrics], ignore_index=True)

    notes.insert(
        0,
        {
            "topic": "Base operacional",
            "note": decision_note,
        },
    )

    reg_clean_export = reg_oper[
        [
            "source_version",
            "submission_id",
            "submission_time",
            "participant_code",
            "full_name",
            "email",
            "phone",
            "gender",
            "age",
            "birth_date",
            "education",
            "locality",
            "special_needs",
            "special_needs_type",
            "course_code",
            "course_label",
            "program_code",
            "program_label",
            "polo_code",
            "polo_label",
            "registration_date",
            "resolution_method",
            "person_course_key",
        ]
    ].sort_values(["polo_label", "program_label", "course_label", "full_name"]).reset_index(drop=True)

    eval_clean_export = eval_oper[
        [
            "source_version",
            "submission_id",
            "submission_time",
            "full_name",
            "email",
            "gender",
            "age",
            "locality",
            "special_needs",
            "special_needs_type",
            "course_code",
            "course_label",
            "program_code",
            "program_label",
            "polo_code",
            "polo_label",
            "start_date",
            "end_date",
            "modality",
            "completed_training",
            "recommend",
            "satisfaction_score",
            "linked_registration",
            "multi_edition_same_course",
            "person_course_key",
        ]
    ].sort_values(["polo_label", "program_label", "course_label", "full_name"]).reset_index(drop=True)

    date_export = date_diagnostic[
        [
            "course_label",
            "program_label",
            "polo_label",
            "finalistas",
            "inicios_distintos",
            "fins_distintos",
            "modalidades",
            "primeira_data",
            "ultima_data",
            "edicao_assumida",
            "avg_satisfaction",
            "alerta_datas",
        ]
    ]

    course_export = course_summary[
        [
            "polo_label",
            "program_label",
            "course_code",
            "course_label",
            "edicao_assumida",
            "registrations_clean",
            "beneficiaries_unique",
            "finalistas",
            "finalistas_ligados",
            "finalistas_sem_registo",
            "response_rate",
            "satisfaction_avg",
            "recommend_yes",
            "men",
            "women",
            "other_gender",
            "gender_blank",
            "special_needs",
            "first_registration_date",
            "last_registration_date",
            "first_start_date",
            "last_end_date",
            "modalities",
            "datas_reportadas",
            "inicios_distintos",
            "fins_distintos",
            "alerta_datas",
            "status_formacao",
            "alerta_inscritos",
        ]
    ]

    return {
        "meta": {
            "generated_at": timestamp_now(),
            "analysis_date": analysis_date.strftime("%Y-%m-%d"),
            "low_enrollment_threshold": threshold,
            "scope": "base_operacional_validada",
            "scope_label": "base operacional local validada",
            "scope_note": decision_note,
            "coverage_note": "O dashboard usa apenas a base operacional local, depois da limpeza automatica e das decisoes da ODC.",
            "edition_note": "Todos os cursos foram tratados como estando ainda na 1a edicao. Quando aparecem varias datas no mesmo curso, isso e tratado como inconsistencia de preenchimento.",
            "source_urls": [gestor.REG_V2_URL, gestor.EVAL_V2_URL],
        },
        "kpis": kpis,
        "notes": notes,
        "tables": {
            "course_summary": gestor.df_payload(course_export, list(course_export.columns)),
            "date_diagnostic": gestor.df_payload(date_export, list(date_export.columns)),
            "polo_summary": gestor.df_payload(
                polo_summary[
                    [
                        "polo_label",
                        "registrations_clean",
                        "finalistas",
                        "response_rate",
                        "courses_with_registrations",
                        "courses_started",
                        "avg_satisfaction",
                    ]
                ],
                ["polo_label", "registrations_clean", "finalistas", "response_rate", "courses_with_registrations", "courses_started", "avg_satisfaction"],
            ),
            "program_summary": gestor.df_payload(
                program_summary[
                    [
                        "polo_label",
                        "program_label",
                        "registrations_clean",
                        "finalistas",
                        "response_rate",
                        "courses_with_registrations",
                        "avg_satisfaction",
                    ]
                ],
                ["polo_label", "program_label", "registrations_clean", "finalistas", "response_rate", "courses_with_registrations", "avg_satisfaction"],
            ),
            "modality_summary": gestor.df_payload(modality_summary, list(modality_summary.columns)),
            "status_summary": gestor.df_payload(status_summary, list(status_summary.columns)),
            "top_courses": gestor.df_payload(top_courses, list(top_courses.columns)),
            "low_courses": gestor.df_payload(low_courses, list(low_courses.columns)),
            "started_courses": gestor.df_payload(started_courses, list(started_courses.columns)),
            "source_summary": gestor.df_payload(source_summary, list(source_summary.columns)),
            "gender_summary": gestor.df_payload(gender_summary, list(gender_summary.columns)),
            "registrations_clean": gestor.df_payload(reg_clean_export, list(reg_clean_export.columns)),
            "evaluations_clean": gestor.df_payload(eval_clean_export, list(eval_clean_export.columns)),
            "audit_metrics": gestor.df_payload(audit_df, list(audit_df.columns)),
            "registration_issues": gestor.df_payload(reg_issues, list(reg_issues.columns)),
            "evaluation_issues": gestor.df_payload(eval_issues, list(eval_issues.columns)),
            "notes_table": {
                "columns": ["topic", "note"],
                "rows": [[note["topic"], note["note"]] for note in notes],
            },
        },
    }


def save_operational_files(bundle: dict[str, object]) -> None:
    ensure_dir(OPERATIONAL_DIR)
    reg_df = pd.DataFrame(bundle["tables"]["registrations_clean"]["rows"], columns=bundle["tables"]["registrations_clean"]["columns"])
    eval_df = pd.DataFrame(bundle["tables"]["evaluations_clean"]["rows"], columns=bundle["tables"]["evaluations_clean"]["columns"])
    reg_df.to_excel(REG_OPERATIONAL_PATH, index=False)
    eval_df.to_excel(EVAL_OPERATIONAL_PATH, index=False)
    ensure_dir(CONTROL_DIR)
    BUNDLE_PATH.write_text(json.dumps(bundle, ensure_ascii=False, indent=2), encoding="utf-8")


def build_followup_analysis(
    registrations: pd.DataFrame,
    catalog: pd.DataFrame,
    evaluations: pd.DataFrame | None = None,
    analysis_date: pd.Timestamp | None = None,
) -> dict[str, object]:
    if KOBO_SOURCES["followup_v1"].raw_path.exists():
        followup = pd.read_excel(KOBO_SOURCES["followup_v1"].raw_path)
    else:
        followup = pd.DataFrame()
    course_labels = dict(catalog[["course_code", "course_label"]].drop_duplicates().itertuples(index=False, name=None))
    analysis = analyse_followup(
        followup.to_dict("records"),
        registrations.to_dict("records"),
        course_labels,
        evaluation_records=[] if evaluations is None else evaluations.to_dict("records"),
        analysis_date=analysis_date,
    )
    operational_rows = []
    if not followup.empty:
        operational_rows = followup.to_dict("records")
    ensure_dir(OPERATIONAL_DIR)
    pd.DataFrame(operational_rows).to_excel(FOLLOWUP_OPERATIONAL_PATH, index=False)
    return analysis


def build_context(
    analysis_date: pd.Timestamp, threshold: int, *, read_only_kobo: bool = False
) -> dict[str, object]:
    catalog = gestor.load_catalog()
    reg_all = gestor.prepare_registrations(catalog)
    participant_lookup = gestor.build_participant_lookup(reg_all)
    eval_all, eval_edition, eval_course = gestor.prepare_evaluations(catalog, participant_lookup)

    reg_clean_raw = reg_all.loc[reg_all["qa_status"] == "kept_clean"].copy()
    eval_course_raw = eval_course.copy()
    eval_edition_raw = eval_edition.copy()
    registration_keys_raw = set(reg_clean_raw["person_course_key"])
    eval_course_raw["linked_registration"] = eval_course_raw["person_course_key"].isin(registration_keys_raw)
    eval_edition_raw["linked_registration"] = eval_edition_raw["person_course_key"].isin(registration_keys_raw)

    raw_course_summary, *_ = gestor.summarize_courses(
        catalog=catalog,
        reg_clean=reg_clean_raw,
        eval_edition=eval_edition_raw,
        eval_course=eval_course_raw,
        analysis_date=analysis_date,
        threshold=threshold,
    )

    state = load_decisions()
    filters = build_decision_filters(state)

    reg_oper = reg_clean_raw.loc[
        ~reg_clean_raw["course_code"].isin(filters.courses_not_started)
        & ~reg_clean_raw["submission_id"].astype(str).isin(filters.reg_removed_submission_ids)
        & ~reg_clean_raw["person_course_key"].isin(filters.legacy_reg_removed_keys)
    ].copy()

    eval_edition_oper = eval_edition_raw.loc[
        ~eval_edition_raw["course_code"].isin(filters.courses_not_started)
        & ~eval_edition_raw["submission_id"].astype(str).isin(filters.eval_removed_submission_ids)
        & ~eval_edition_raw["person_course_key"].isin(filters.legacy_eval_removed_keys)
        & eval_edition_raw["linked_registration"]
    ].copy()

    eval_oper = eval_course_raw.loc[
        ~eval_course_raw["course_code"].isin(filters.courses_not_started)
        & ~eval_course_raw["submission_id"].astype(str).isin(filters.eval_removed_submission_ids)
        & ~eval_course_raw["person_course_key"].isin(filters.legacy_eval_removed_keys)
        & eval_course_raw["linked_registration"]
    ].copy()
    eval_oper["linked_registration"] = eval_oper["person_course_key"].isin(set(reg_oper["person_course_key"]))

    excluded_reg_count = int(len(reg_clean_raw) - len(reg_oper))
    excluded_eval_count = int(len(eval_course_raw) - len(eval_oper))
    decision_note = (
        "O dashboard usa apenas a base operacional local, depois da limpeza automatica e das decisoes acumuladas da ODC. "
        "Ficam fora dos indicadores: cursos marcados como nao iniciados, duplicados, avaliacoes feitas em curso diferente e casos que a ODC confirmou como curso errado. "
        "O ficheiro ODC indica os cursos corretos que o aluno precisa avaliar."
    )
    if not read_only_kobo:
        decision_note += " As avaliacoes feitas no curso errado sao apagadas automaticamente na atualizacao do painel de escritorio."

    bundle_oper = build_bundle_operacional(
        catalog=catalog,
        reg_all=reg_all,
        eval_all=eval_all,
        eval_edition_oper=eval_edition_oper,
        reg_oper=reg_oper,
        eval_oper=eval_oper,
        analysis_date=analysis_date,
        threshold=threshold,
        decision_note=decision_note,
        excluded_reg_count=excluded_reg_count,
        excluded_eval_count=excluded_eval_count,
    )
    bundle_oper["followup"] = build_followup_analysis(reg_oper, catalog, eval_oper, analysis_date)
    level_rows = aggregate_levels(reg_oper.to_dict("records"), eval_oper.to_dict("records"))
    bundle_oper["level_analysis"] = analysis_payload(
        level_rows,
        ["level", "inscritos_homens", "inscritos_mulheres", "inscritos_outros", "inscritos_total",
         "finalistas_homens", "finalistas_mulheres", "finalistas_outros", "finalistas_total",
         "def_inscritos_homens", "def_inscritos_mulheres", "def_inscritos_outros", "def_inscritos_total",
         "def_finalistas_homens", "def_finalistas_mulheres", "def_finalistas_outros", "def_finalistas_total"],
    )
    valid_course_codes = set(catalog["course_code"].fillna("").astype(str))
    outside_rows = outside_catalog(eval_all.to_dict("records"), valid_course_codes)
    bundle_oper["outside_catalog"] = analysis_payload(
        outside_rows,
        ["course_raw", "course_label", "source", "homens", "mulheres", "outros", "total"],
    )

    course_payload = build_course_payload(raw_course_summary, state.latest_course)
    student_payload = build_student_payload(reg_all, reg_clean_raw, eval_all, eval_course_raw, state.latest_student)
    roster_payload = build_enrollment_roster_payload(reg_clean_raw, eval_course_raw)

    return {
        "catalog": catalog,
        "reg_all": reg_all,
        "eval_all": eval_all,
        "reg_clean_raw": reg_clean_raw,
        "eval_course_raw": eval_course_raw,
        "bundle_oper": bundle_oper,
        "course_payload": course_payload,
        "student_payload": student_payload,
        "roster_payload": roster_payload,
        "state": state,
        "filters": filters,
        "excluded_reg_count": excluded_reg_count,
        "excluded_eval_count": excluded_eval_count,
    }


def read_sheet_records(path: Path, sheet_name: str, header_row: int) -> list[dict[str, object]]:
    wb = load_workbook(path, data_only=False)
    try:
        ws = wb[sheet_name]
        headers = [text(cell.value) for cell in ws[header_row]]
        records: list[dict[str, object]] = []
        for row_idx in range(header_row + 1, ws.max_row + 1):
            values = [ws.cell(row=row_idx, column=idx + 1).value for idx in range(len(headers))]
            if all(text(value) == "" for value in values):
                continue
            records.append(dict(zip(headers, values)))
        return records
    finally:
        wb.close()


def parse_return_file(return_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    course_records = read_sheet_records(return_path, "1_Controle_Cursos_ODC", 7)
    student_records = read_sheet_records(return_path, "2_Validacao_Alunos_ODC", 7)
    ts = timestamp_now()

    course_rows = []
    for record in course_records:
        course_code = text(record.get("Codigo curso"))
        estado = text(record.get("Estado"))
        edicao = text(record.get("Edicao"))
        if course_code == "" or (estado == "" and edicao == ""):
            continue
        course_rows.append(
            {
                "decision_ts": ts,
                "course_code": course_code,
                "course_label": text(record.get("Curso")),
                "estado_odc": estado,
                "edicao_odc": edicao,
                "source_file": str(return_path),
            }
        )

    student_rows = []
    for record in student_records:
        confirmation = normalize_confirmation(record.get("Confirmacao ODC") or record.get("Acao ODC"))
        comment = text(record.get("Comentario ODC"))

        submission_id_reg = normalize_submission_id(record.get("ID submissao registo"))
        submission_id_eval = normalize_submission_id(record.get("ID submissao avaliacao"))
        person_course_key = text(record.get("person_course_key"))
        reference_type = text(record.get("reference_type"))
        reference_value = normalize_submission_id(record.get("reference_value")) or text(record.get("reference_value"))
        estado_registo = text(record.get("Estado do sistema") or record.get("Estado do registo"))
        classificacao_sistema = text(record.get("Classificacao sistema"))
        comentario_sistema = text(record.get("Comentario do sistema"))

        action = ""
        if estado_registo == "Duplicado no registo" or reference_type == "duplicate_reg":
            action = "apagar_registo"
        elif estado_registo == "Duplicado na avaliacao" or reference_type == "duplicate_eval":
            action = "apagar_avaliacao"
        elif reference_type == "invalid_eval" or estado_registo == "Avaliacao por rever":
            action = "apagar_avaliacao"
        elif confirmation == "curso_errado":
            if submission_id_reg and submission_id_eval:
                action = "apagar_ambos"
            elif submission_id_reg:
                action = "apagar_registo"
            elif submission_id_eval:
                action = "apagar_avaliacao"
            elif estado_registo == "Inscrito sem avaliar":
                action = "apagar_registo"
            elif estado_registo in {"Avaliou sem registo", "Avaliou curso diferente"}:
                action = "apagar_avaliacao"
            else:
                action = "apagar_ambos"

        if action == "" and confirmation == "" and comment == "":
            continue

        decision_key = text(record.get("decision_key")) or build_student_decision_key(
            submission_id_reg=submission_id_reg,
            submission_id_eval=submission_id_eval,
            person_course_key=person_course_key,
            reference_type=reference_type,
            reference_value=reference_value,
        )

        student_rows.append(
            {
                "decision_ts": ts,
                "decision_key": decision_key,
                "reference_type": reference_type,
                "reference_value": reference_value,
                "person_course_key": person_course_key,
                "submission_id_reg": submission_id_reg,
                "submission_id_eval": submission_id_eval,
                "course_code": text(record.get("Codigo curso")),
                "course_label": text(record.get("Curso")),
                "full_name": text(record.get("Nome aluno")),
                "email": text(record.get("Email")),
                "estado_registo": estado_registo,
                "classificacao_sistema": classificacao_sistema,
                "comentario_sistema": comentario_sistema,
                "confirmacao_odc": confirmation,
                "acao_odc": action,
                "comentario_odc": comment,
                "source_file": str(return_path),
            }
        )

    return (
        ensure_columns(pd.DataFrame(course_rows), COURSE_DECISION_COLUMNS),
        ensure_columns(pd.DataFrame(student_rows), STUDENT_DECISION_COLUMNS),
    )


def archive_return_file(return_path: Path) -> Path:
    return copy_with_date(return_path, "WARDIP_ODC_Retorno_Recebido")


def delete_wrong_course_evaluations(context: dict[str, object]) -> list[dict[str, object]]:
    automatic_targets = build_kobo_delete_targets(context, escopo="automatico")
    wrong_course_targets = [
        target
        for target in automatic_targets
        if "curso onde o aluno nao esta inscrito" in text(target.get("motivo"))
    ]
    results = execute_kobo_deletions(wrong_course_targets, simular=False)
    append_delete_log(results)
    return results


def prepare_odc_file(analysis_date: pd.Timestamp, threshold: int) -> dict[str, object]:
    downloads = download_kobo_exports()
    context = build_context(analysis_date, threshold)
    save_operational_files(context["bundle_oper"])

    ensure_dir(OUTPUT_DIR)
    odc_path = build_odc_workbook_simples(
        course_payload=context["course_payload"],
        student_payload=context["student_payload"],
        roster_payload=context["roster_payload"],
        output_path=ODC_PATH,
        analysis_date=analysis_date.strftime("%Y-%m-%d"),
        scope_note="Envie este ficheiro a ODC para indicar os alunos que precisam de voltar a registar-se ou avaliar. A ODC contacta os alunos e nao altera o Kobo.",
    )
    archived = copy_with_date(odc_path, "WARDIP_ODC_Confirmacao")

    append_history(
        {
            "timestamp": timestamp_now(),
            "etapa": "preparar_odc",
            "registos_brutos": int(len(context["reg_all"])),
            "avaliacoes_brutas": int(len(context["eval_all"])),
            "registos_operacionais": int(context["bundle_oper"]["kpis"]["registrations_clean"]),
            "avaliacoes_operacionais": int(context["bundle_oper"]["kpis"]["finalistas_total"]),
            "dashboard": "",
            "ficheiro_odc": str(archived),
            "nota": "Download Kobo atualizado e ficheiro ODC preparado para validacao externa.",
        }
    )
    return {
        "ficheiro_odc": str(odc_path),
        "ficheiro_odc_historico": str(archived),
        "registos_brutos": int(len(context["reg_all"])),
        "avaliacoes_brutas": int(len(context["eval_all"])),
        "downloads": downloads,
    }


def update_dashboard_file(
    analysis_date: pd.Timestamp, threshold: int, *, delete_wrong_courses: bool = True
) -> dict[str, object]:
    """Atualiza os dados e o dashboard sem exigir um novo retorno da ODC."""
    downloads = download_kobo_exports()
    context = build_context(analysis_date, threshold, read_only_kobo=not delete_wrong_courses)
    save_operational_files(context["bundle_oper"])

    ensure_dir(OUTPUT_DIR)
    dashboard_path = build_dashboard_workbook(context["bundle_oper"], DASHBOARD_PATH)
    scope_note = "Envie este ficheiro a ODC para indicar os alunos que precisam de voltar a registar-se ou avaliar."
    if delete_wrong_courses:
        scope_note += " Depois de enviar, Dona Filomena pode apagar os duplicados no painel."
    odc_path = build_odc_workbook_simples(
        course_payload=context["course_payload"],
        student_payload=context["student_payload"],
        roster_payload=context["roster_payload"],
        output_path=ODC_PATH,
        analysis_date=analysis_date.strftime("%Y-%m-%d"),
        scope_note=scope_note,
    )

    # A ficha ODC e criada com a ocorrencia visivel antes de a submissao errada
    # ser removida do Kobo. Assim, a ODC sabe o que aconteceu e quais cursos
    # corretos ainda precisam de avaliacao.
    deletion_results = delete_wrong_course_evaluations(context) if delete_wrong_courses else []
    dashboard_archive = copy_with_date(dashboard_path, "WARDIP_Dashboard")
    odc_archive = copy_with_date(odc_path, "WARDIP_ODC_Confirmacao")
    deleted_count = sum(1 for row in deletion_results if row["resultado"] in SUCCESSFUL_DELETE_RESULTS)
    update_note = "Dados Kobo, dashboard e ficheiro ODC atualizados num unico passo."
    if delete_wrong_courses:
        update_note += f" Avaliacoes em curso errado apagadas automaticamente: {deleted_count}."
    else:
        update_note += " Consulta do Kobo em modo de leitura."

    append_history(
        {
            "timestamp": timestamp_now(),
            "etapa": "atualizar_dashboard",
            "registos_brutos": int(len(context["reg_all"])),
            "avaliacoes_brutas": int(len(context["eval_all"])),
            "registos_operacionais": int(context["bundle_oper"]["kpis"]["registrations_clean"]),
            "avaliacoes_operacionais": int(context["bundle_oper"]["kpis"]["finalistas_total"]),
            "dashboard": str(dashboard_archive),
            "ficheiro_odc": str(odc_archive),
            "nota": update_note,
        }
    )
    return {
        "dashboard": str(dashboard_path),
        "ficheiro_odc": str(odc_path),
        "registos_operacionais": int(context["bundle_oper"]["kpis"]["registrations_clean"]),
        "finalistas_operacionais": int(context["bundle_oper"]["kpis"]["finalistas_total"]),
        "avaliacoes_curso_errado_apagadas": deleted_count,
        "downloads": downloads,
    }


def submission_lookup(df: pd.DataFrame) -> dict[str, dict[str, object]]:
    lookup: dict[str, dict[str, object]] = {}
    for _, row in df.iterrows():
        submission_id = normalize_submission_id(row.get("submission_id"))
        if submission_id and submission_id not in lookup:
            lookup[submission_id] = row.to_dict()
    return lookup


def add_delete_target(
    targets: dict[tuple[str, str], dict[str, object]],
    *,
    source: KoboSource,
    submission_id: object,
    course_code: object,
    course_label: object,
    full_name: object,
    email: object,
    motivo: str,
    source_file: object = "",
) -> None:
    normalized_submission_id = normalize_submission_id(submission_id)
    if not normalized_submission_id:
        return
    key = (source.slug, normalized_submission_id)
    if key not in targets:
        targets[key] = {
            "tipo_base": source.kind,
            "asset_uid": source.asset_uid,
            "source_slug": source.slug,
            "submission_id": normalized_submission_id,
            "course_code": text(course_code),
            "course_label": text(course_label),
            "full_name": text(full_name),
            "email": text(email),
            "motivo": motivo,
            "source_file": text(source_file),
        }
    else:
        existing = targets[key]
        reasons = {part.strip() for part in text(existing["motivo"]).split(" | ") if part.strip()}
        reasons.add(motivo)
        existing["motivo"] = " | ".join(sorted(reasons))
        if not text(existing["course_label"]):
            existing["course_label"] = text(course_label)
        if not text(existing["full_name"]):
            existing["full_name"] = text(full_name)
        if not text(existing["email"]):
            existing["email"] = text(email)


def build_kobo_delete_targets(context: dict[str, object], escopo: str) -> list[dict[str, object]]:
    if escopo not in {"duplicados", "automatico", "completo"}:
        raise ValueError(f"Escopo de apagamento invalido: {escopo}")

    state: DecisionState = context["state"]
    filters: DecisionFilters = context["filters"]
    reg_all: pd.DataFrame = context["reg_all"]
    eval_all: pd.DataFrame = context["eval_all"]

    reg_lookup = submission_lookup(reg_all)
    eval_lookup = submission_lookup(eval_all)
    targets: dict[tuple[str, str], dict[str, object]] = {}

    reg_duplicates = reg_all.loc[reg_all["qa_status"].isin(["dropped_duplicate", "dropped_duplicate_unresolved"])].copy()
    eval_duplicates = eval_all.loc[eval_all["qa_status"].isin(["dropped_duplicate_same_start", "dropped_duplicate_same_course"])].copy()
    eval_invalid = eval_all.loc[eval_all["qa_status"] == "excluded_missing_course"].copy()
    eval_wrong_course = context["eval_course_raw"].loc[~context["eval_course_raw"]["linked_registration"]].copy()

    for _, row in reg_duplicates.iterrows():
        add_delete_target(
            targets,
            source=KOBO_SOURCES["reg_v2"],
            submission_id=row.get("submission_id"),
            course_code=row.get("course_code"),
            course_label=row.get("course_label") or row.get("course_raw"),
            full_name=row.get("full_name"),
            email=row.get("email"),
            motivo="Duplicado automatico no registo",
        )

    for _, row in eval_duplicates.iterrows():
        add_delete_target(
            targets,
            source=KOBO_SOURCES["eval_v2"],
            submission_id=row.get("submission_id"),
            course_code=row.get("course_code"),
            course_label=row.get("course_label") or row.get("course_raw"),
            full_name=row.get("full_name"),
            email=row.get("email"),
            motivo="Duplicado automatico na avaliacao",
        )

    for _, row in eval_invalid.iterrows() if escopo != "duplicados" else []:
        add_delete_target(
            targets,
            source=KOBO_SOURCES["eval_v2"],
            submission_id=row.get("submission_id"),
            course_code=row.get("course_code"),
            course_label=row.get("course_label") or row.get("course_raw"),
            full_name=row.get("full_name"),
            email=row.get("email"),
            motivo="Avaliacao sem curso valido",
        )

    for _, row in eval_wrong_course.iterrows() if escopo != "duplicados" else []:
        add_delete_target(
            targets,
            source=KOBO_SOURCES["eval_v2"],
            submission_id=row.get("submission_id"),
            course_code=row.get("course_code"),
            course_label=row.get("course_label") or row.get("course_raw"),
            full_name=row.get("full_name"),
            email=row.get("email"),
            motivo="Avaliacao feita em curso onde o aluno nao esta inscrito",
        )

    if escopo == "completo" and filters.courses_not_started:
        reg_rows = reg_all.loc[reg_all["course_code"].isin(filters.courses_not_started)].copy()
        eval_rows = eval_all.loc[eval_all["course_code"].isin(filters.courses_not_started)].copy()
        for _, row in reg_rows.iterrows():
            add_delete_target(
                targets,
                source=KOBO_SOURCES["reg_v2"],
                submission_id=row.get("submission_id"),
                course_code=row.get("course_code"),
                course_label=row.get("course_label"),
                full_name=row.get("full_name"),
                email=row.get("email"),
                motivo="Curso marcado pela ODC como nao iniciado",
            )
        for _, row in eval_rows.iterrows():
            add_delete_target(
                targets,
                source=KOBO_SOURCES["eval_v2"],
                submission_id=row.get("submission_id"),
                course_code=row.get("course_code"),
                course_label=row.get("course_label") or row.get("course_raw"),
                full_name=row.get("full_name"),
                email=row.get("email"),
                motivo="Curso marcado pela ODC como nao iniciado",
            )

    if escopo == "completo":
        for row in state.latest_student.values():
            action = normalize_action(row.get("acao_odc"))
            if action_removes_registration(action):
                submission_id = normalize_submission_id(row.get("submission_id_reg"))
                record = reg_lookup.get(submission_id, {})
                add_delete_target(
                    targets,
                    source=KOBO_SOURCES["reg_v2"],
                    submission_id=submission_id,
                    course_code=record.get("course_code") or row.get("course_code"),
                    course_label=record.get("course_label") or row.get("course_label"),
                    full_name=record.get("full_name") or row.get("full_name"),
                    email=record.get("email") or row.get("email"),
                    motivo=f"Acao ODC: {action}",
                    source_file=row.get("source_file"),
                )
            if action_removes_evaluation(action):
                submission_id = normalize_submission_id(row.get("submission_id_eval"))
                record = eval_lookup.get(submission_id, {})
                add_delete_target(
                    targets,
                    source=KOBO_SOURCES["eval_v2"],
                    submission_id=submission_id,
                    course_code=record.get("course_code") or row.get("course_code"),
                    course_label=record.get("course_label") or row.get("course_label"),
                    full_name=record.get("full_name") or row.get("full_name"),
                    email=record.get("email") or row.get("email"),
                    motivo=f"Acao ODC: {action}",
                    source_file=row.get("source_file"),
                )

    return sorted(
        targets.values(),
        key=lambda row: (text(row["tipo_base"]), text(row["course_label"]), text(row["full_name"]), text(row["submission_id"])),
    )


def execute_kobo_deletions(targets: list[dict[str, object]], *, simular: bool) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    source_by_slug = {source.slug: source for source in KOBO_SOURCES.values()}
    for target in targets:
        source = source_by_slug[target["source_slug"]]
        if simular:
            rows.append(
                {
                    "timestamp": timestamp_now(),
                    "tipo_base": target["tipo_base"],
                    "asset_uid": target["asset_uid"],
                    "submission_id": target["submission_id"],
                    "course_code": target["course_code"],
                    "course_label": target["course_label"],
                    "full_name": target["full_name"],
                    "email": target["email"],
                    "motivo": target["motivo"],
                    "http_status": "",
                    "resultado": "simulado",
                    "source_file": target["source_file"],
                }
            )
            continue

        response = requests.delete(
            source.submission_url(text(target["submission_id"])),
            headers=kobo_headers(),
            timeout=KOBO_TIMEOUT_SECONDS,
        )
        if 200 <= response.status_code < 300:
            result = "apagado"
        elif response.status_code == 404:
            result = "ja_nao_existia"
        else:
            result = "erro"

        rows.append(
            {
                "timestamp": timestamp_now(),
                "tipo_base": target["tipo_base"],
                "asset_uid": target["asset_uid"],
                "submission_id": target["submission_id"],
                "course_code": target["course_code"],
                "course_label": target["course_label"],
                "full_name": target["full_name"],
                "email": target["email"],
                "motivo": target["motivo"],
                "http_status": response.status_code,
                "resultado": result,
                "source_file": target["source_file"],
            }
        )
    return rows


def delete_confirmed_on_kobo(
    analysis_date: pd.Timestamp,
    threshold: int,
    *,
    simular: bool = False,
    escopo: str = "automatico",
) -> dict[str, object]:
    context_before = build_context(analysis_date, threshold)
    targets_all = build_kobo_delete_targets(context_before, escopo=escopo)
    pending_targets = targets_all
    summary = build_delete_summary(pending_targets)
    sample = build_delete_samples(pending_targets)
    preview_file = write_delete_preview_file(pending_targets)

    if not pending_targets:
        append_history(
            {
                "timestamp": timestamp_now(),
                "etapa": ("apagar_confirmados_kobo" if not simular else "simular_apagar_confirmados_kobo") + f"_{escopo}",
                "registos_brutos": int(len(context_before["reg_all"])),
                "avaliacoes_brutas": int(len(context_before["eval_all"])),
                "registos_operacionais": int(context_before["bundle_oper"]["kpis"]["registrations_clean"]),
                "avaliacoes_operacionais": int(context_before["bundle_oper"]["kpis"]["finalistas_total"]),
                "dashboard": "",
                "ficheiro_odc": "",
                "nota": f"Nao havia submissoes novas para apagar no Kobo no modo {escopo}.",
            }
        )
        return {
            "escopo": escopo,
            "simular": simular,
            "pendentes": 0,
            "apagados": 0,
            "ja_nao_existiam": 0,
            "erros": 0,
            "resumo": summary,
            "amostra": sample,
            "preview_file": preview_file,
        }

    results = execute_kobo_deletions(pending_targets, simular=simular)
    if not simular:
        append_delete_log(results)

    deleted_count = sum(1 for row in results if row["resultado"] == "apagado")
    already_missing_count = sum(1 for row in results if row["resultado"] == "ja_nao_existia")
    error_count = sum(1 for row in results if row["resultado"] == "erro")

    dashboard_archive = ""
    odc_archive = ""
    downloads: dict[str, dict[str, object]] = {}
    registos_operacionais = int(context_before["bundle_oper"]["kpis"]["registrations_clean"])
    finalistas_operacionais = int(context_before["bundle_oper"]["kpis"]["finalistas_total"])

    if not simular and (deleted_count > 0 or already_missing_count > 0):
        downloads = download_kobo_exports()
        context_after = build_context(analysis_date, threshold)
        save_operational_files(context_after["bundle_oper"])
        ensure_dir(OUTPUT_DIR)
        dashboard_path = build_dashboard_workbook(context_after["bundle_oper"], DASHBOARD_PATH)
        odc_path = build_odc_workbook_simples(
            course_payload=context_after["course_payload"],
            student_payload=context_after["student_payload"],
            roster_payload=context_after["roster_payload"],
            output_path=ODC_PATH,
            analysis_date=analysis_date.strftime("%Y-%m-%d"),
            scope_note="A lista foi atualizada depois das correcoes no Kobo. Envie-a a ODC apenas para orientar novas acoes.",
        )
        dashboard_archive = str(copy_with_date(dashboard_path, "WARDIP_Dashboard"))
        odc_archive = str(copy_with_date(odc_path, "WARDIP_ODC_Confirmacao"))
        registos_operacionais = int(context_after["bundle_oper"]["kpis"]["registrations_clean"])
        finalistas_operacionais = int(context_after["bundle_oper"]["kpis"]["finalistas_total"])

    note_prefix = f"Simulacao de apagamento Kobo ({escopo})" if simular else f"Apagamento Kobo executado ({escopo})"
    append_history(
        {
            "timestamp": timestamp_now(),
            "etapa": ("simular_apagar_confirmados_kobo" if simular else "apagar_confirmados_kobo") + f"_{escopo}",
            "registos_brutos": int(len(context_before["reg_all"])),
            "avaliacoes_brutas": int(len(context_before["eval_all"])),
            "registos_operacionais": registos_operacionais,
            "avaliacoes_operacionais": finalistas_operacionais,
            "dashboard": dashboard_archive,
            "ficheiro_odc": odc_archive,
            "nota": f"{note_prefix}: pendentes={len(pending_targets)}, apagados={deleted_count}, ja_nao_existiam={already_missing_count}, erros={error_count}.",
        }
    )

    return {
        "escopo": escopo,
        "simular": simular,
        "pendentes": len(pending_targets),
        "apagados": deleted_count,
        "ja_nao_existiam": already_missing_count,
        "erros": error_count,
        "resumo": summary,
        "amostra": sample,
        "preview_file": preview_file,
        "dashboard": str(dashboard_path) if dashboard_archive else "",
        "dashboard_historico": dashboard_archive,
        "ficheiro_odc": str(odc_path) if odc_archive else "",
        "ficheiro_odc_historico": odc_archive,
        "downloads": downloads,
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Fluxo WARDIP para atualizar o dashboard, preparar a lista de acoes da ODC e administrar o Kobo."
    )
    parser.add_argument("--modo", choices=["atualizar_dashboard", "preparar_odc", "apagar_duplicados_kobo"], required=True)
    parser.add_argument("--analysis-date", default=pd.Timestamp.today().normalize().strftime("%Y-%m-%d"))
    parser.add_argument("--low-enrollment-threshold", type=int, default=gestor.DEFAULT_LOW_ENROLLMENT_THRESHOLD)
    parser.add_argument("--escopo", choices=["duplicados", "automatico", "completo"], default="automatico")
    parser.add_argument("--saida", choices=["json", "human"], default="json")
    parser.add_argument("--simular", action="store_true")
    return parser.parse_args()


def emit_result(result: dict[str, object], *, modo: str, saida: str) -> None:
    if saida == "human" and modo == "apagar_confirmados_kobo":
        print(format_delete_result_human(result))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))


def main() -> None:
    try:
        args = parse_args()
        analysis_date = gestor.parse_date(args.analysis_date)
        if pd.isna(analysis_date):
            raise ValueError(f"Data de analise invalida: {args.analysis_date}")

        if args.modo == "atualizar_dashboard":
            result = update_dashboard_file(analysis_date=analysis_date, threshold=args.low_enrollment_threshold)
        elif args.modo == "preparar_odc":
            result = prepare_odc_file(analysis_date=analysis_date, threshold=args.low_enrollment_threshold)
        else:
            result = delete_confirmed_on_kobo(
                analysis_date=analysis_date,
                threshold=args.low_enrollment_threshold,
                simular=False,
                escopo="duplicados",
            )

        emit_result(result, modo=args.modo, saida=args.saida)
    except (PermissionError, FileNotFoundError, ValueError, requests.RequestException) as exc:
        print(str(exc))
        raise SystemExit(1)


if __name__ == "__main__":
    main()

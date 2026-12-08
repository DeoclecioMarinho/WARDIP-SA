from __future__ import annotations

import argparse
import json
import re
import shutil
from pathlib import Path
from unicodedata import normalize

import pandas as pd
from openpyxl import load_workbook
from gerar_excel_wardip import build_dashboard_workbook, build_odc_workbook


ROOT = Path(__file__).resolve().parents[1]
FORM_DIR = ROOT / "data" / "forms"
RAW_DIR = ROOT / "data" / "raw_kobo"
PROCESSED_DIR = ROOT / "data" / "processed"
DEFAULT_OUTPUT_DIR = ROOT / "outputs" / "entregaveis"
DEFAULT_BUNDLE_PATH = PROCESSED_DIR / "wardip_dashboard_bundle.json"
DEFAULT_LOW_ENROLLMENT_THRESHOLD = 10
DEFAULT_DASHBOARD_NAME = "WARDIP_Dashboard.xlsx"
DEFAULT_ODC_NAME = "WARDIP_ODC_Confirmacao.xlsx"
REG_V2_URL = "https://kf.kobotoolbox.org/api/v2/assets/aeLjnVxq4wcuWaUnr7MVNN/export-settings/esrwwRnJYNFZpWzKi9cNG5K/data.xlsx"
EVAL_V2_URL = "https://kf.kobotoolbox.org/api/v2/assets/aw6yopP4wVFfpBMwz2Qhmk/export-settings/esELD7GE6473KpuDjA8c4bU/data.xlsx"


def text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    value = str(value).strip()
    if value.lower() == "nan":
        return ""
    return value


def norm_text(value: object) -> str:
    value = text(value).lower()
    value = normalize("NFKD", value).encode("ascii", "ignore").decode("ascii")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def norm_email(value: object) -> str:
    return norm_text(value).replace(" ", "")


def norm_phone(value: object) -> str:
    return re.sub(r"\D+", "", text(value))


def parse_timestamp(value: object) -> pd.Timestamp | pd.NaT:
    if text(value) == "":
        return pd.NaT
    return pd.to_datetime(value, errors="coerce")


def parse_date(value: object) -> pd.Timestamp | pd.NaT:
    if text(value) == "":
        return pd.NaT
    ts = pd.to_datetime(value, errors="coerce")
    if pd.isna(ts):
        return pd.NaT
    return ts.normalize()


def date_string(value: object) -> str:
    ts = parse_date(value)
    if pd.isna(ts):
        return ""
    return ts.strftime("%Y-%m-%d")


def timestamp_string(value: object) -> str:
    ts = parse_timestamp(value)
    if pd.isna(ts):
        return ""
    return ts.strftime("%Y-%m-%d %H:%M:%S")


def number_or_none(value: object) -> float | int | None:
    raw = text(value)
    if raw == "":
        return None
    num = pd.to_numeric(raw, errors="coerce")
    if pd.isna(num):
        return None
    if float(num).is_integer():
        return int(num)
    return float(num)


def pick_group_label(values: pd.Series) -> str:
    cleaned = [text(value) for value in values if text(value)]
    if not cleaned:
        return ""
    return ", ".join(sorted(set(cleaned)))


def training_status(
    first_start: pd.Timestamp | pd.NaT,
    last_end: pd.Timestamp | pd.NaT,
    reg_count: int,
    eval_count: int,
    analysis_date: pd.Timestamp,
) -> str:
    if eval_count == 0:
        return "Inscricoes sem evidencia de inicio" if reg_count > 0 else "Sem inscricoes"
    if not pd.isna(first_start) and first_start > analysis_date:
        return "Planeada"
    if not pd.isna(last_end) and last_end < analysis_date:
        return "Realizada"
    return "Em curso"


def low_enrollment_flag(reg_count: int, threshold: int) -> str:
    if reg_count == 0:
        return "Sem inscricoes"
    if reg_count < threshold:
        return "ALERTA"
    return "OK"


def df_payload(df: pd.DataFrame, columns: list[str]) -> dict[str, object]:
    rows: list[list[object]] = []
    for record in df[columns].itertuples(index=False, name=None):
        row: list[object] = []
        for value in record:
            if isinstance(value, pd.Timestamp):
                row.append(value.strftime("%Y-%m-%d"))
            elif pd.isna(value):
                row.append(None)
            else:
                row.append(value)
        rows.append(row)
    return {"columns": columns, "rows": rows}


def ensure_workspace_path(path: Path) -> Path:
    resolved = path.resolve()
    if not resolved.is_relative_to(ROOT.resolve()):
        raise ValueError(f"Path outside workspace: {resolved}")
    return resolved


def remove_path(path: Path) -> None:
    target = ensure_workspace_path(path)
    if not target.exists():
        return
    if target.is_dir():
        shutil.rmtree(target)
    else:
        target.unlink()


def clean_directory(path: Path) -> None:
    target = ensure_workspace_path(path)
    target.mkdir(parents=True, exist_ok=True)
    for child in target.iterdir():
        if child.is_dir():
            shutil.rmtree(child)
        else:
            child.unlink()


def load_catalog() -> pd.DataFrame:
    choices_v1 = pd.read_excel(FORM_DIR / "form_reg_v1.xlsx", sheet_name="choices")
    choices_v2 = pd.read_excel(FORM_DIR / "form_reg_v2.xlsx", sheet_name="choices")

    polos_source = choices_v2 if (choices_v2["list_name"] == "polos").any() else choices_v1
    programs_source = choices_v2 if (choices_v2["list_name"] == "programas").any() else choices_v1
    courses_source = choices_v2 if (choices_v2["list_name"] == "cursos").any() else choices_v1

    polos = polos_source.loc[polos_source["list_name"] == "polos", ["name", "label"]].copy()
    polos.columns = ["polo_code", "polo_label"]

    programs = programs_source.loc[programs_source["list_name"] == "programas", ["name", "label", "filter"]].copy()
    programs.columns = ["program_code", "program_label", "polo_code"]

    courses = courses_source.loc[courses_source["list_name"] == "cursos", ["name", "label", "filter"]].copy()
    courses.columns = ["course_code", "course_label", "program_code"]

    catalog = (
        courses.merge(programs, on="program_code", how="left")
        .merge(polos, on="polo_code", how="left")
        .sort_values(["polo_label", "program_label", "course_label"])
        .reset_index(drop=True)
    )
    return catalog


def prepare_registrations(catalog: pd.DataFrame) -> pd.DataFrame:
    valid_courses = set(catalog["course_code"])
    valid_programs = set(catalog["program_code"])
    valid_polos = set(catalog["polo_code"])

    course_to_program = dict(catalog[["course_code", "program_code"]].itertuples(index=False, name=None))
    course_to_label = dict(catalog[["course_code", "course_label"]].itertuples(index=False, name=None))
    program_to_label = dict(catalog[["program_code", "program_label"]].itertuples(index=False, name=None))
    program_to_polo = dict(catalog[["program_code", "polo_code"]].itertuples(index=False, name=None))
    polo_to_label = dict(catalog[["polo_code", "polo_label"]].itertuples(index=False, name=None))

    df = pd.read_excel(RAW_DIR / "reg_v2.xlsx")
    records: list[dict[str, object]] = []
    for _, row in df.iterrows():
        email_key = norm_email(row.get("email"))
        phone_key = norm_phone(row.get("telefone"))
        raw_course = text(row.get("curso"))
        raw_program = text(row.get("programa_formacao"))
        raw_polo = text(row.get("polo_formacao"))

        course_code = raw_course if raw_course in valid_courses else ""
        resolution_method = "direto" if course_code else "por_resolver"

        program_code = raw_program if raw_program in valid_programs else ""
        if not program_code and course_code:
            program_code = course_to_program.get(course_code, "")

        polo_code = raw_polo if raw_polo in valid_polos else ""
        if not polo_code and program_code:
            polo_code = program_to_polo.get(program_code, "")

        special_needs_raw = text(row.get("deficiente")) or text(row.get("informacao_p/deficiente"))
        special_needs_type = text(row.get("tipo_deficiencia")) or text(row.get("informacao_p/tipo_deficiencia"))
        record = {
            "source_version": "reg_v2",
            "source_priority": 2,
            "submission_id": text(row.get("_id")),
            "submission_time": timestamp_string(row.get("_submission_time")),
            "submission_ts": parse_timestamp(row.get("_submission_time")),
            "participant_code": text(row.get("codigo_participante")),
            "full_name": text(row.get("nome_completo")),
            "email": text(row.get("email")),
            "email_key": email_key,
            "phone": text(row.get("telefone")),
            "phone_key": phone_key,
            "person_key": email_key or phone_key or norm_text(row.get("nome_completo")),
            "gender": text(row.get("genero")),
            "birth_date": date_string(row.get("Data_nascimento")),
            "age": number_or_none(row.get("idade")),
            "education": text(row.get("escolaridade")),
            "locality": text(row.get("localidade")),
            "special_needs": norm_text(special_needs_raw) == "sim",
            "special_needs_type": special_needs_type,
            "registration_date": date_string(row.get("data_inscricao")),
            "registration_ts": parse_date(row.get("data_inscricao")),
            "course_raw": raw_course,
            "program_raw": raw_program,
            "polo_raw": raw_polo,
            "interest_raw": text(row.get("area_interesse")),
            "course_code": course_code,
            "course_label": course_to_label.get(course_code, ""),
            "program_code": program_code,
            "program_label": program_to_label.get(program_code, ""),
            "polo_code": polo_code,
            "polo_label": polo_to_label.get(polo_code, ""),
            "resolution_method": resolution_method,
        }
        records.append(record)

    reg = pd.DataFrame(records)
    reg["course_group_key"] = reg.apply(
        lambda row: row["course_code"]
        or f"UNRESOLVED::{row['program_code'] or row['program_raw']}::{row['polo_code'] or row['polo_raw']}::{row['interest_raw']}",
        axis=1,
    )
    reg["person_course_key"] = reg["person_key"] + "|" + reg["course_group_key"]
    reg["completeness_score"] = (
        reg[["full_name", "gender", "age", "phone", "birth_date", "course_code", "program_code", "polo_code"]]
        .fillna("")
        .astype(str)
        .ne("")
        .sum(axis=1)
    )

    reg = reg.sort_values(
        ["person_course_key", "submission_ts", "registration_ts", "completeness_score"],
        ascending=[True, False, False, False],
        na_position="last",
    ).reset_index(drop=True)
    reg["dedupe_rank"] = reg.groupby("person_course_key").cumcount() + 1

    def reg_status(row: pd.Series) -> str:
        if row["dedupe_rank"] == 1 and row["course_code"]:
            return "kept_clean"
        if row["dedupe_rank"] == 1:
            return "kept_unresolved"
        if row["course_code"]:
            return "dropped_duplicate"
        return "dropped_duplicate_unresolved"

    reg["qa_status"] = reg.apply(reg_status, axis=1)
    reg["qa_reason"] = reg["qa_status"].map(
        {
            "kept_clean": "Mantido como registo principal do beneficiario no curso",
            "kept_unresolved": "Mantido apenas para auditoria; o curso nao foi resolvido",
            "dropped_duplicate": "Registo duplicado removido; ficou a submissao mais recente",
            "dropped_duplicate_unresolved": "Registo duplicado e por resolver removido",
        }
    )
    return reg


def build_participant_lookup(reg_all: pd.DataFrame) -> pd.DataFrame:
    fields = ["full_name", "gender", "age", "phone", "birth_date", "education", "locality", "participant_code", "special_needs", "special_needs_type"]
    lookup = (
        reg_all.sort_values(
            ["email_key", "submission_ts", "registration_ts", "completeness_score"],
            ascending=[True, False, False, False],
            na_position="last",
        )
        .drop_duplicates("email_key")
        .set_index("email_key")[fields]
    )
    return lookup


def prepare_evaluations(catalog: pd.DataFrame, participant_lookup: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    valid_courses = set(catalog["course_code"])
    valid_programs = set(catalog["program_code"])
    valid_polos = set(catalog["polo_code"])

    course_to_program = dict(catalog[["course_code", "program_code"]].itertuples(index=False, name=None))
    course_to_label = dict(catalog[["course_code", "course_label"]].itertuples(index=False, name=None))
    program_to_label = dict(catalog[["program_code", "program_label"]].itertuples(index=False, name=None))
    course_to_polo = dict(catalog[["course_code", "polo_code"]].itertuples(index=False, name=None))
    polo_to_label = dict(catalog[["polo_code", "polo_label"]].itertuples(index=False, name=None))

    df = pd.read_excel(RAW_DIR / "eval_v2.xlsx")
    records: list[dict[str, object]] = []
    for _, row in df.iterrows():
        email_key = norm_email(row.get("email"))
        course_code = text(row.get("curso_avaliado"))
        course_code = course_code if course_code in valid_courses else ""

        program_code = text(row.get("programa_formacao"))
        polo_code = text(row.get("polo_formacao"))
        program_code = program_code if program_code in valid_programs else ""
        polo_code = polo_code if polo_code in valid_polos else ""
        if not program_code and course_code:
            program_code = course_to_program.get(course_code, "")
        if not polo_code and course_code:
            polo_code = course_to_polo.get(course_code, "")

        participant = participant_lookup.loc[email_key] if email_key in participant_lookup.index else None
        age_value = number_or_none(row.get("idade"))

        record = {
            "source_version": "eval_v2",
            "source_priority": 2,
            "submission_id": text(row.get("_id")),
            "submission_time": timestamp_string(row.get("_submission_time")),
            "submission_ts": parse_timestamp(row.get("_submission_time")),
            "email": text(row.get("email")),
            "email_key": email_key,
            "person_key": email_key or norm_text(row.get("nome_completo")),
            "full_name": text(row.get("nome_completo")) or (participant["full_name"] if participant is not None else ""),
            "gender": text(row.get("genero")) or (participant["gender"] if participant is not None else ""),
            "age": age_value if age_value is not None else (participant["age"] if participant is not None else None),
            "locality": text(row.get("localidade")) or (participant["locality"] if participant is not None else ""),
            "special_needs": bool(participant["special_needs"]) if participant is not None else False,
            "special_needs_type": text(participant["special_needs_type"]) if participant is not None else "",
            "course_raw": text(row.get("curso_avaliado")),
            "course_code": course_code,
            "course_label": course_to_label.get(course_code, ""),
            "program_code": program_code,
            "program_label": program_to_label.get(program_code, ""),
            "polo_code": polo_code,
            "polo_label": polo_to_label.get(polo_code, ""),
            "start_date": date_string(row.get("data_inicio")),
            "start_ts": parse_date(row.get("data_inicio")),
            "end_date": date_string(row.get("data_fim")),
            "end_ts": parse_date(row.get("data_fim")),
            "modality": text(row.get("modalidade")),
            "completed_training": text(row.get("Concluiu_a_forma_o_nesta_edi_o")),
            "recommend": text(row.get("recomenda")),
            "satisfaction_score": number_or_none(row.get("avaliacao_geral")),
        }
        records.append(record)

    eval_all = pd.DataFrame(records)
    eval_all["person_course_key"] = eval_all["person_key"] + "|" + eval_all["course_code"].fillna("")
    eval_all["person_course_start_key"] = eval_all.apply(
        lambda row: f"{row['person_key']}|{row['course_code']}|{row['start_date'] or 'NO_START'}",
        axis=1,
    )
    eval_all["completeness_score"] = (
        eval_all[["full_name", "gender", "age", "start_date", "end_date", "modality", "completed_training", "satisfaction_score"]]
        .fillna("")
        .astype(str)
        .ne("")
        .sum(axis=1)
    )
    eval_all["base_status"] = eval_all["course_code"].map(lambda value: "valid" if value else "missing_course")

    valid = eval_all.loc[eval_all["base_status"] == "valid"].copy()
    valid = valid.sort_values(
        ["person_course_start_key", "submission_ts", "completeness_score"],
        ascending=[True, False, False],
        na_position="last",
    ).reset_index(drop=True)
    valid["dedupe_rank"] = valid.groupby("person_course_start_key").cumcount() + 1

    same_start_kept = valid.loc[valid["dedupe_rank"] == 1].copy()
    same_start_kept["edition_count_for_person_course"] = same_start_kept.groupby("person_course_key")["person_course_start_key"].transform("nunique")
    same_start_kept["multi_edition_same_course"] = same_start_kept["edition_count_for_person_course"].gt(1)
    same_start_kept = same_start_kept.sort_values(
        ["person_course_key", "start_ts", "submission_ts", "completeness_score"],
        ascending=[True, False, False, False],
        na_position="last",
    ).reset_index(drop=True)
    same_start_kept["course_rank"] = same_start_kept.groupby("person_course_key").cumcount() + 1
    same_start_kept["qa_status"] = same_start_kept["course_rank"].map(
        lambda rank: "kept_course" if rank == 1 else "dropped_duplicate_same_course"
    )
    same_start_kept["qa_reason"] = same_start_kept["qa_status"].map(
        {
            "kept_course": "Mantida como avaliacao principal do beneficiario no curso",
            "dropped_duplicate_same_course": "Avaliacao duplicada removida para o mesmo beneficiario e curso; na 1a edicao ficou a submissao mais recente",
        }
    )

    same_start_duplicates = valid.loc[valid["dedupe_rank"] > 1].copy()
    same_start_duplicates["edition_count_for_person_course"] = same_start_duplicates.groupby("person_course_key")["person_course_start_key"].transform("nunique")
    same_start_duplicates["multi_edition_same_course"] = same_start_duplicates["edition_count_for_person_course"].gt(1)
    same_start_duplicates["course_rank"] = None
    same_start_duplicates["qa_status"] = "dropped_duplicate_same_start"
    same_start_duplicates["qa_reason"] = "Avaliacao duplicada removida para o mesmo beneficiario, curso e data de inicio"

    missing = eval_all.loc[eval_all["base_status"] == "missing_course"].copy()
    missing["dedupe_rank"] = 1
    missing["edition_count_for_person_course"] = 0
    missing["multi_edition_same_course"] = False
    missing["course_rank"] = None
    missing["qa_status"] = "excluded_missing_course"
    missing["qa_reason"] = "Excluida porque o curso avaliado estava vazio ou invalido"

    eval_edition = same_start_kept.copy()
    eval_course = eval_edition.loc[eval_edition["qa_status"] == "kept_course"].copy().reset_index(drop=True)
    eval_all = pd.concat([eval_edition, same_start_duplicates, missing], ignore_index=True, sort=False)

    return eval_all, eval_edition, eval_course


def summarize_courses(
    catalog: pd.DataFrame,
    reg_clean: pd.DataFrame,
    eval_edition: pd.DataFrame,
    eval_course: pd.DataFrame,
    analysis_date: pd.Timestamp,
    threshold: int,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    reg_by_course = reg_clean.groupby("course_code").agg(
        registrations_clean=("person_course_key", "nunique"),
        beneficiaries_unique=("person_key", "nunique"),
        men=("gender", lambda series: int((series.fillna("").str.lower() == "masculino").sum())),
        women=("gender", lambda series: int((series.fillna("").str.lower() == "feminino").sum())),
        other_gender=("gender", lambda series: int((series.fillna("").str.lower() == "outro").sum())),
        gender_blank=("gender", lambda series: int((series.fillna("").str.strip() == "").sum())),
        special_needs=("special_needs", lambda series: int(series.fillna(False).astype(bool).sum())),
        first_registration_date=("registration_ts", "min"),
        last_registration_date=("registration_ts", "max"),
    ).reset_index()

    eval_course["linked_registration"] = eval_course["person_course_key"].isin(set(reg_clean["person_key"] + "|" + reg_clean["course_code"]))

    eval_by_course = eval_course.groupby("course_code").agg(
        finalistas=("person_course_key", "nunique"),
        finalistas_ligados=("linked_registration", lambda series: int(series.sum())),
        finalistas_sem_registo=("linked_registration", lambda series: int((~series).sum())),
        recommend_yes=("recommend", lambda series: int((series.fillna("").str.lower() == "sim").sum())),
        satisfaction_avg=("satisfaction_score", "mean"),
    ).reset_index()

    edition_by_course = eval_edition.groupby("course_code").agg(
        first_start_date=("start_ts", "min"),
        last_end_date=("end_ts", "max"),
        modalities=("modality", pick_group_label),
        datas_reportadas=("person_course_start_key", lambda series: int(series.nunique())),
        inicios_distintos=("start_date", lambda series: int(len({text(value) for value in series if text(value)}))),
        fins_distintos=("end_date", lambda series: int(len({text(value) for value in series if text(value)}))),
    ).reset_index()

    course_summary = (
        catalog.merge(reg_by_course, on="course_code", how="left")
        .merge(eval_by_course, on="course_code", how="left")
        .merge(edition_by_course, on="course_code", how="left")
    )

    count_columns = [
        "registrations_clean",
        "beneficiaries_unique",
        "men",
        "women",
        "other_gender",
        "gender_blank",
        "special_needs",
        "finalistas",
        "finalistas_ligados",
        "finalistas_sem_registo",
        "recommend_yes",
        "datas_reportadas",
        "inicios_distintos",
        "fins_distintos",
    ]
    for column in count_columns:
        course_summary[column] = course_summary[column].fillna(0).astype(int)

    course_summary["satisfaction_avg"] = course_summary["satisfaction_avg"].round(2)
    course_summary["first_registration_date"] = course_summary["first_registration_date"].map(lambda value: value.strftime("%Y-%m-%d") if not pd.isna(value) else "")
    course_summary["last_registration_date"] = course_summary["last_registration_date"].map(lambda value: value.strftime("%Y-%m-%d") if not pd.isna(value) else "")
    course_summary["first_start_date"] = course_summary["first_start_date"].map(lambda value: value.strftime("%Y-%m-%d") if not pd.isna(value) else "")
    course_summary["last_end_date"] = course_summary["last_end_date"].map(lambda value: value.strftime("%Y-%m-%d") if not pd.isna(value) else "")
    course_summary["response_rate"] = course_summary.apply(
        lambda row: round(row["finalistas"] / row["registrations_clean"], 4) if row["registrations_clean"] else None,
        axis=1,
    )
    course_summary["status_formacao"] = course_summary.apply(
        lambda row: training_status(parse_date(row["first_start_date"]), parse_date(row["last_end_date"]), row["registrations_clean"], row["finalistas"], analysis_date),
        axis=1,
    )
    course_summary["alerta_inscritos"] = course_summary["registrations_clean"].map(lambda value: low_enrollment_flag(value, threshold))
    course_summary["edicao_assumida"] = course_summary.apply(
        lambda row: 1 if (row["registrations_clean"] > 0 or row["finalistas"] > 0) else None,
        axis=1,
    )
    course_summary["alerta_datas"] = course_summary.apply(
        lambda row: "ALERTA" if (row["inicios_distintos"] > 1 or row["fins_distintos"] > 1) else ("OK" if row["finalistas"] > 0 else ""),
        axis=1,
    )

    course_summary = course_summary.sort_values(
        ["polo_label", "program_label", "registrations_clean", "course_label"],
        ascending=[True, True, False, True],
    ).reset_index(drop=True)

    top_courses = course_summary.loc[course_summary["registrations_clean"] > 0, ["course_label", "registrations_clean"]].copy()
    top_courses = top_courses.sort_values(["registrations_clean", "course_label"], ascending=[False, True]).head(10).reset_index(drop=True)

    low_courses = course_summary.loc[
        (course_summary["registrations_clean"] > 0) & (course_summary["registrations_clean"] < threshold),
        ["course_label", "polo_label", "program_label", "registrations_clean", "status_formacao", "alerta_inscritos"],
    ].copy()
    low_courses = low_courses.sort_values(["registrations_clean", "course_label"], ascending=[True, True]).head(12).reset_index(drop=True)

    started_courses = course_summary.loc[
        course_summary["status_formacao"].isin(["Em curso", "Realizada"]),
        ["course_label", "polo_label", "program_label", "first_start_date", "last_end_date", "registrations_clean", "finalistas", "status_formacao", "edicao_assumida"],
    ].copy()
    started_courses = started_courses.sort_values(["status_formacao", "first_start_date", "course_label"], ascending=[True, True, True]).head(12).reset_index(drop=True)

    polo_summary = course_summary.groupby(["polo_label"]).agg(
        registrations_clean=("registrations_clean", "sum"),
        finalistas=("finalistas", "sum"),
        courses_with_registrations=("registrations_clean", lambda series: int((series > 0).sum())),
        courses_started=("status_formacao", lambda series: int(series.isin(["Em curso", "Realizada"]).sum())),
        avg_satisfaction=("satisfaction_avg", "mean"),
    ).reset_index()
    polo_summary["response_rate"] = polo_summary.apply(
        lambda row: round(row["finalistas"] / row["registrations_clean"], 4) if row["registrations_clean"] else None,
        axis=1,
    )
    polo_summary["avg_satisfaction"] = polo_summary["avg_satisfaction"].round(2)

    program_summary = course_summary.groupby(["program_label", "polo_label"]).agg(
        registrations_clean=("registrations_clean", "sum"),
        finalistas=("finalistas", "sum"),
        courses_with_registrations=("registrations_clean", lambda series: int((series > 0).sum())),
        avg_satisfaction=("satisfaction_avg", "mean"),
    ).reset_index()
    program_summary["response_rate"] = program_summary.apply(
        lambda row: round(row["finalistas"] / row["registrations_clean"], 4) if row["registrations_clean"] else None,
        axis=1,
    )
    program_summary["avg_satisfaction"] = program_summary["avg_satisfaction"].round(2)
    program_summary = program_summary.sort_values(["polo_label", "registrations_clean", "program_label"], ascending=[True, False, True]).reset_index(drop=True)

    modality_summary = eval_course.groupby("modality").agg(
        finalistas=("person_course_key", "nunique"),
        avg_satisfaction=("satisfaction_score", "mean"),
    ).reset_index()
    modality_summary["avg_satisfaction"] = modality_summary["avg_satisfaction"].round(2)
    modality_summary = modality_summary.sort_values(["finalistas", "modality"], ascending=[False, True]).reset_index(drop=True)

    status_summary = course_summary.groupby("status_formacao").agg(
        courses=("course_code", "nunique"),
        registrations_clean=("registrations_clean", "sum"),
    ).reset_index().sort_values(["courses", "status_formacao"], ascending=[False, True]).reset_index(drop=True)

    return course_summary, top_courses, low_courses, started_courses, polo_summary, program_summary, modality_summary, status_summary


def summarize_date_diagnostics(eval_course: pd.DataFrame) -> pd.DataFrame:
    date_summary = eval_course.groupby(["course_label", "program_label", "polo_label"], dropna=False).agg(
        finalistas=("person_course_key", "nunique"),
        inicios_distintos=("start_date", lambda series: int(len({text(value) for value in series if text(value)}))),
        fins_distintos=("end_date", lambda series: int(len({text(value) for value in series if text(value)}))),
        modalidades=("modality", pick_group_label),
        primeira_data=("start_ts", "min"),
        ultima_data=("end_ts", "max"),
        avg_satisfaction=("satisfaction_score", "mean"),
    ).reset_index()
    date_summary["avg_satisfaction"] = date_summary["avg_satisfaction"].round(2)
    date_summary["primeira_data"] = date_summary["primeira_data"].map(lambda value: value.strftime("%Y-%m-%d") if not pd.isna(value) else "")
    date_summary["ultima_data"] = date_summary["ultima_data"].map(lambda value: value.strftime("%Y-%m-%d") if not pd.isna(value) else "")
    date_summary["edicao_assumida"] = 1
    date_summary["alerta_datas"] = date_summary.apply(
        lambda row: "ALERTA" if (row["inicios_distintos"] > 1 or row["fins_distintos"] > 1) else "OK",
        axis=1,
    )
    date_summary = date_summary.sort_values(["alerta_datas", "finalistas", "course_label"], ascending=[False, False, True]).reset_index(drop=True)
    return date_summary


def summarize_source_contributions(reg_all: pd.DataFrame, eval_all: pd.DataFrame, reg_clean: pd.DataFrame, eval_course: pd.DataFrame) -> pd.DataFrame:
    rows = [
        {
            "tipo_base": "Inscritos",
            "fonte": "reg_v2",
            "linhas_brutas": int(len(reg_all)),
            "curso_utilizavel": int((reg_all["course_code"].fillna("") != "").sum()),
            "beneficiario_curso_unicos": int(reg_all.loc[reg_all["course_code"].fillna("") != "", "person_course_key"].nunique()),
            "aproveitados_dashboard": int(len(reg_clean)),
            "duplicados_removidos": int(reg_all["qa_status"].isin(["dropped_duplicate", "dropped_duplicate_unresolved"]).sum()),
            "por_resolver": int((reg_all["qa_status"] == "kept_unresolved").sum()),
            "recuperados_via_avaliacao": 0,
        },
        {
            "tipo_base": "Finalistas",
            "fonte": "eval_v2",
            "linhas_brutas": int(len(eval_all)),
            "curso_utilizavel": int((eval_all["course_code"].fillna("") != "").sum()),
            "beneficiario_curso_unicos": int(eval_all.loc[eval_all["course_code"].fillna("") != "", "person_course_key"].nunique()),
            "aproveitados_dashboard": int(len(eval_course)),
            "duplicados_removidos": int(max(((eval_all["course_code"].fillna("") != "").sum() - len(eval_course)), 0)),
            "por_resolver": 0,
            "recuperados_via_avaliacao": 0,
        },
    ]
    return pd.DataFrame(rows)


def summarize_gender_overall(reg_clean: pd.DataFrame, eval_course: pd.DataFrame) -> pd.DataFrame:
    def counts(df: pd.DataFrame) -> dict[str, int]:
        series = df["gender"].fillna("").astype(str).str.lower().str.strip()
        return {
            "homens": int((series == "masculino").sum()),
            "mulheres": int((series == "feminino").sum()),
            "outro_genero": int((series == "outro").sum()),
            "genero_branco": int((series == "").sum()),
            "total": int(len(df)),
        }

    return pd.DataFrame(
        [
            {"indicador": "Inscritos limpos", **counts(reg_clean)},
            {"indicador": "Finalistas (avaliaram)", **counts(eval_course)},
        ]
    )


def build_audit_tables(
    reg_all: pd.DataFrame,
    eval_all: pd.DataFrame,
    reg_clean: pd.DataFrame,
    eval_course: pd.DataFrame,
    course_summary: pd.DataFrame,
    threshold: int,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, dict[str, object], list[dict[str, str]]]:
    source_summary = summarize_source_contributions(reg_all, eval_all, reg_clean, eval_course)
    gender_summary = summarize_gender_overall(reg_clean, eval_course)
    evaluations_valid_with_course = int((eval_all["course_code"].fillna("") != "").sum())
    unique_people_evaluated = int(eval_course["person_key"].nunique())
    multi_course_evaluators = int(eval_course.groupby("person_key")["course_code"].nunique().gt(1).sum()) if len(eval_course) else 0

    audit_metrics = [
        {"metric": "Registos brutos", "value": int(len(reg_all)), "note": "Base v2 antes da limpeza"},
        {"metric": "Avaliacoes brutas", "value": int(len(eval_all)), "note": "Base v2 antes da limpeza"},
        {"metric": "Avaliacoes validas com curso", "value": evaluations_valid_with_course, "note": "Submissoes de avaliacao com curso reconhecido antes da deduplicacao final"},
        {"metric": "Registos limpos com curso resolvido", "value": int(len(reg_clean)), "note": "Base principal para indicadores por curso"},
        {"metric": "Beneficiarios unicos limpos", "value": int(reg_clean["person_key"].nunique()), "note": "Pessoas unicas apos a deduplicacao"},
        {"metric": "Pessoas com necessidades especiais", "value": int(reg_clean.loc[reg_clean["special_needs"], "person_key"].nunique()), "note": "Campo deficiente da nova versao do formulario de registo"},
        {"metric": "Finalistas unicos (avaliaram)", "value": int(len(eval_course)), "note": "Regra de negocio aplicada: quem avaliou, concluiu"},
        {"metric": "Pessoas unicas que avaliaram", "value": unique_people_evaluated, "note": "Uma mesma pessoa pode aparecer mais de uma vez se concluiu mais de um curso"},
        {"metric": "Pessoas que avaliaram mais de um curso", "value": multi_course_evaluators, "note": "Ajuda a explicar a diferenca entre pessoas unicas e finalistas por beneficiario + curso"},
        {"metric": "Taxa de resposta global", "value": round(float(len(eval_course)) / len(reg_clean), 4) if len(reg_clean) else None, "note": "Finalistas unicos dividido por inscritos limpos"},
        {"metric": "Registos por resolver", "value": int((reg_all["qa_status"] == "kept_unresolved").sum()), "note": "Mantidos apenas para auditoria"},
        {"metric": "Registos duplicados removidos", "value": int(reg_all["qa_status"].isin(["dropped_duplicate", "dropped_duplicate_unresolved"]).sum()), "note": "Duplicados por beneficiario + curso"},
        {"metric": "Avaliacoes duplicadas removidas", "value": int(max(((eval_all['course_code'].fillna('') != '').sum() - len(eval_course)), 0)), "note": "Duplicados por beneficiario + curso, assumindo que todos os cursos estao na 1a edicao"},
        {"metric": "Avaliacoes incompletas removidas", "value": int((eval_all["qa_status"] == "excluded_missing_course").sum()), "note": "Sem curso valido informado"},
        {"metric": "Avaliacoes sem registo correspondente", "value": int((~eval_course["linked_registration"]).sum()), "note": "Podem indicar problemas de registo ainda por confirmar"},
        {"metric": "Cursos com alerta de datas", "value": int((course_summary["alerta_datas"] == "ALERTA").sum()), "note": "Mais de uma data de inicio ou fim reportada para o mesmo curso"},
        {"metric": "Cursos com alerta de baixa inscricao", "value": int((course_summary["alerta_inscritos"] == "ALERTA").sum()), "note": f"Limite atual: menos de {threshold} inscritos limpos"},
    ]
    audit_df = pd.DataFrame(audit_metrics)

    reg_issues = reg_all.loc[
        reg_all["qa_status"] != "kept_clean",
        [
            "qa_status",
            "qa_reason",
            "source_version",
            "submission_time",
            "participant_code",
            "full_name",
            "email",
            "course_raw",
            "program_raw",
            "polo_raw",
            "course_code",
            "course_label",
            "registration_date",
            "resolution_method",
        ],
    ].copy()
    reg_issues = reg_issues.sort_values(["qa_status", "submission_time", "full_name"], ascending=[True, False, True]).reset_index(drop=True)

    eval_issues = eval_all.loc[
        eval_all["qa_status"] != "kept_course",
        [
            "qa_status",
            "qa_reason",
            "source_version",
            "submission_time",
            "full_name",
            "email",
            "course_code",
            "course_label",
            "start_date",
            "end_date",
            "modality",
        ],
    ].copy()
    eval_issues = eval_issues.sort_values(["qa_status", "submission_time", "full_name"], ascending=[True, False, True]).reset_index(drop=True)

    kpis = {
        "registrations_raw": int(len(reg_all)),
        "registrations_clean": int(len(reg_clean)),
        "registration_duplicates": int(reg_all["qa_status"].isin(["dropped_duplicate", "dropped_duplicate_unresolved"]).sum()),
        "beneficiaries_unique": int(reg_clean["person_key"].nunique()),
        "evaluations_raw": int(len(eval_all)),
        "evaluation_duplicates": int(eval_all["qa_status"].isin(["dropped_duplicate_same_start", "dropped_duplicate_same_course"]).sum()),
        "finalistas_total": int(len(eval_course)),
        "evaluations_valid_with_course": evaluations_valid_with_course,
        "unique_people_evaluated": unique_people_evaluated,
        "multi_course_evaluators": multi_course_evaluators,
        "evaluation_response_rate": round(float(len(eval_course)) / len(reg_clean), 4) if len(reg_clean) else None,
        "courses_in_catalog": int(course_summary["course_code"].nunique()),
        "courses_started": int(course_summary["status_formacao"].isin(["Em curso", "Realizada"]).sum()),
        "courses_with_alert": int((course_summary["alerta_inscritos"] == "ALERTA").sum()),
        "courses_with_date_alert": int((course_summary["alerta_datas"] == "ALERTA").sum()),
        "avg_satisfaction": round(float(eval_course["satisfaction_score"].dropna().mean()), 2) if eval_course["satisfaction_score"].dropna().size else None,
        "men_registered": int((reg_clean["gender"].fillna("").str.lower() == "masculino").sum()),
        "women_registered": int((reg_clean["gender"].fillna("").str.lower() == "feminino").sum()),
        "men_finalistas": int((eval_course["gender"].fillna("").str.lower() == "masculino").sum()),
        "women_finalistas": int((eval_course["gender"].fillna("").str.lower() == "feminino").sum()),
        "special_needs_registered": int(reg_clean.loc[reg_clean["special_needs"], "person_key"].nunique()),
        "special_needs_finalistas": int(eval_course.loc[eval_course["special_needs"], "person_course_key"].nunique()),
        "special_needs_people_evaluated": int(eval_course.loc[eval_course["special_needs"], "person_key"].nunique()),
        "special_needs_men": int(reg_clean.loc[reg_clean["special_needs"] & (reg_clean["gender"].fillna("").str.lower() == "masculino"), "person_key"].nunique()),
        "special_needs_women": int(reg_clean.loc[reg_clean["special_needs"] & (reg_clean["gender"].fillna("").str.lower() == "feminino"), "person_key"].nunique()),
        "special_needs_other_gender": int(reg_clean.loc[reg_clean["special_needs"] & ~reg_clean["gender"].fillna("").str.lower().isin(["masculino", "feminino"]), "person_key"].nunique()),
        "special_needs_men_finalistas": int(eval_course.loc[eval_course["special_needs"] & (eval_course["gender"].fillna("").str.lower() == "masculino"), "person_course_key"].nunique()),
        "special_needs_women_finalistas": int(eval_course.loc[eval_course["special_needs"] & (eval_course["gender"].fillna("").str.lower() == "feminino"), "person_course_key"].nunique()),
        "special_needs_other_gender_finalistas": int(eval_course.loc[eval_course["special_needs"] & ~eval_course["gender"].fillna("").str.lower().isin(["masculino", "feminino"]), "person_course_key"].nunique()),
        "unresolved_registrations": int((reg_all["qa_status"] == "kept_unresolved").sum()),
    }

    notes = [
        {
            "topic": "Cobertura da base",
            "note": "Este gestor operacional usa a base consolidada em v2. Os registos validos migrados da v1 ja foram incorporados nos ficheiros operacionais reg_v2 e eval_v2.",
        },
        {
            "topic": "Catalogo de cursos",
            "note": "O catalogo de cursos vem do formulario de registo v2. Como o v2 nao traz as listas de programa e polo no ficheiro de escolhas, os rotulos de programa e polo foram reaproveitados do formulario v1 apenas para nomear as tabelas.",
        },
        {
            "topic": "Regra de conclusao",
            "note": "Regra de negocio aplicada: quem avaliou foi tratado como finalista/concluinte.",
        },
        {
            "topic": "Duplicados",
            "note": "As inscricoes e avaliacoes duplicadas sao identificadas antes do calculo. Ficam fora de todos os indicadores e analises da base limpa.",
        },
        {
            "topic": "Primeira edicao",
            "note": "Todos os cursos foram tratados como estando ainda na 1a edicao. Quando aparecem varias datas no mesmo curso, isso e tratado como inconsistencia de preenchimento.",
        },
        {
            "topic": "Necessidades especiais",
            "note": "A nova versao do formulario de registo capta se a pessoa se identifica como pessoa com deficiencia e o respetivo tipo. O dashboard usa esse campo nos indicadores.",
        },
        {
            "topic": "Impacto no emprego",
            "note": "Tambem nao ha variaveis sobre promocao, emprego ou autoemprego nas bases atuais. O dashboard deixa esta lacuna explicita para evitar leituras enganosas.",
        },
    ]

    return audit_df, reg_issues, eval_issues, source_summary, gender_summary, kpis, notes


def build_bundle(analysis_date: pd.Timestamp, threshold: int) -> dict[str, object]:
    catalog = load_catalog()
    reg_all = prepare_registrations(catalog)
    participant_lookup = build_participant_lookup(reg_all)
    eval_all, eval_edition, eval_course = prepare_evaluations(catalog, participant_lookup)

    reg_clean = reg_all.loc[reg_all["qa_status"] == "kept_clean"].copy()

    course_summary, top_courses, low_courses, started_courses, polo_summary, program_summary, modality_summary, status_summary = summarize_courses(
        catalog=catalog,
        reg_clean=reg_clean,
        eval_edition=eval_edition,
        eval_course=eval_course,
        analysis_date=analysis_date,
        threshold=threshold,
    )
    date_diagnostic = summarize_date_diagnostics(eval_course)
    audit_df, reg_issues, eval_issues, source_summary, gender_summary, kpis, notes = build_audit_tables(
        reg_all=reg_all,
        eval_all=eval_all,
        reg_clean=reg_clean,
        eval_course=eval_course,
        course_summary=course_summary,
        threshold=threshold,
    )

    reg_clean_export = reg_clean[
        [
            "source_version",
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

    eval_clean_export = eval_course[
        [
            "source_version",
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
            "generated_at": pd.Timestamp.now("UTC").strftime("%Y-%m-%d %H:%M:%S UTC"),
            "analysis_date": analysis_date.strftime("%Y-%m-%d"),
            "low_enrollment_threshold": threshold,
            "scope": "v2_consolidada",
            "scope_label": "base consolidada em v2",
            "scope_note": "O dashboard usa a base operacional consolidada em v2. Os registos validos migrados da v1 ja estao incorporados nesta base.",
            "coverage_note": "Usa os ficheiros operacionais v2 ja consolidados, removendo duplicacoes por beneficiario + curso.",
            "edition_note": "Todos os cursos foram tratados como estando ainda na 1a edicao. Quando aparecem varias datas no mesmo curso, isso e tratado como inconsistencia de preenchimento.",
            "source_urls": [REG_V2_URL, EVAL_V2_URL],
        },
        "kpis": kpis,
        "notes": notes,
        "tables": {
            "catalog_courses": df_payload(
                catalog[["polo_label", "program_label", "course_code", "course_label"]],
                ["polo_label", "program_label", "course_code", "course_label"],
            ),
            "course_summary": df_payload(course_export, list(course_export.columns)),
            "date_diagnostic": df_payload(date_export, list(date_export.columns)),
            "polo_summary": df_payload(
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
            "program_summary": df_payload(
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
            "modality_summary": df_payload(modality_summary, list(modality_summary.columns)),
            "status_summary": df_payload(status_summary, list(status_summary.columns)),
            "top_courses": df_payload(top_courses, list(top_courses.columns)),
            "low_courses": df_payload(low_courses, list(low_courses.columns)),
            "started_courses": df_payload(started_courses, list(started_courses.columns)),
            "source_summary": df_payload(source_summary, list(source_summary.columns)),
            "gender_summary": df_payload(gender_summary, list(gender_summary.columns)),
            "registrations_clean": df_payload(reg_clean_export, list(reg_clean_export.columns)),
            "evaluations_clean": df_payload(eval_clean_export, list(eval_clean_export.columns)),
            "audit_metrics": df_payload(audit_df, list(audit_df.columns)),
            "registration_issues": df_payload(reg_issues, list(reg_issues.columns)),
            "evaluation_issues": df_payload(eval_issues, list(eval_issues.columns)),
            "notes_table": {
                "columns": ["topic", "note"],
                "rows": [[note["topic"], note["note"]] for note in notes],
            },
        },
    }


def write_bundle(bundle: dict[str, object], bundle_path: Path) -> None:
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    ensure_workspace_path(bundle_path.parent).mkdir(parents=True, exist_ok=True)
    bundle_path.write_text(json.dumps(bundle, ensure_ascii=False, indent=2), encoding="utf-8")


def validate_workbook(path: Path, required_sheets: list[str]) -> None:
    workbook = load_workbook(path, read_only=True)
    try:
        sheets = workbook.sheetnames
    finally:
        workbook.close()
    missing = [sheet for sheet in required_sheets if sheet not in sheets]
    if missing:
        raise RuntimeError(f"Workbook missing expected sheets: {missing} in {path}")


def cleanup_workspace(output_dir: Path) -> None:
    old_output_dir = ROOT / "outputs" / "wardip_dashboard_2026-07-09"
    if old_output_dir.resolve() != output_dir.resolve():
        remove_path(old_output_dir)

    old_manager_dir = ROOT / "outputs" / "wardip_manager"
    if old_manager_dir.resolve() != output_dir.resolve():
        remove_path(old_manager_dir)

    remove_path(ROOT / "tmp")
    remove_path(ROOT / "odc_build_error.log")
    remove_path(PROCESSED_DIR / "test.txt")

    outputs_root = ROOT / "outputs"
    if outputs_root.exists():
        for path in outputs_root.rglob("*.inspect.ndjson"):
            remove_path(path)
        for path in outputs_root.rglob("*.png"):
            remove_path(path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Gestor unico WARDIP para limpeza v2 e geracao dos ficheiros finais.")
    parser.add_argument("--analysis-date", default=pd.Timestamp.today().normalize().strftime("%Y-%m-%d"))
    parser.add_argument("--low-enrollment-threshold", type=int, default=DEFAULT_LOW_ENROLLMENT_THRESHOLD)
    parser.add_argument("--bundle-path", default=str(DEFAULT_BUNDLE_PATH))
    parser.add_argument("--output-dir", default=str(DEFAULT_OUTPUT_DIR))
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    analysis_date = parse_date(args.analysis_date)
    if pd.isna(analysis_date):
        raise ValueError(f"Invalid analysis date: {args.analysis_date}")

    bundle_path = Path(args.bundle_path)
    if not bundle_path.is_absolute():
        bundle_path = ROOT / bundle_path
    bundle_path = ensure_workspace_path(bundle_path)

    output_dir = Path(args.output_dir)
    if not output_dir.is_absolute():
        output_dir = ROOT / output_dir
    output_dir = ensure_workspace_path(output_dir)

    bundle = build_bundle(analysis_date=analysis_date, threshold=args.low_enrollment_threshold)
    write_bundle(bundle, bundle_path)

    clean_directory(output_dir)
    build_dashboard_workbook(bundle, output_dir / DEFAULT_DASHBOARD_NAME)
    build_odc_workbook(bundle, output_dir / DEFAULT_ODC_NAME)

    validate_workbook(output_dir / DEFAULT_DASHBOARD_NAME, ["Dashboard", "Cursos", "Auditoria"])
    validate_workbook(output_dir / DEFAULT_ODC_NAME, ["Resumo_Cursos", "Estado_Geral_ODC"])

    cleanup_workspace(output_dir)

    result = {
        "bundle": str(bundle_path),
        "dashboard": str(output_dir / DEFAULT_DASHBOARD_NAME),
        "odc_confirmation": str(output_dir / DEFAULT_ODC_NAME),
        "registrations_clean": bundle["kpis"]["registrations_clean"],
        "finalistas_total": bundle["kpis"]["finalistas_total"],
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

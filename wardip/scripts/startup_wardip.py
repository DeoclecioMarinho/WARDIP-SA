"""Aggregate the Kobo registration form for the Startup programme."""

from collections import defaultdict
from typing import Iterable, Mapping

from seguimento_wardip import clean_text, normal_key, phone_key, submission_sort_key


STARTUP_ASSET_UID = "aoaxJv23iX8r4r4Hkab3NN"
STARTUP_RAW_NAME = "startup_v1.xlsx"

AGE_LABELS = {
    "18_24": "18–24 anos",
    "25_34": "25–34 anos",
    "35_44": "35–44 anos",
    "45_54": "45–54 anos",
    "55_mais": "55 anos ou mais",
    "prefiro_nao_informar": "Prefere não informar",
}
DIMENSIONS = (
    ("Projeto / Startup", "nome_projeto"),
    ("Edição do programa", "edicao_programa"),
    ("Área de atividade", "area_atividade_projeto"),
    ("Região de residência", "regiao_residencia"),
    ("Faixa etária", "faixa_etaria"),
    ("Função no projeto", "funcao_no_projeto"),
    ("Escolaridade", "nivel_escolaridade"),
    ("Dedicação ao projeto", "dedicacao_no_projeto"),
)
DEMOGRAPHIC_KEYS = (
    "men", "women", "other", "gender_unknown",
    "disability_yes", "disability_no", "disability_unknown",
)


def field(row: Mapping[str, object], name: str) -> str:
    value = clean_text(row.get(name))
    if value:
        return value
    for key, candidate in row.items():
        if key.endswith("/" + name) and clean_text(candidate):
            return clean_text(candidate)
    return ""


def identity(row: Mapping[str, object]) -> str:
    email = field(row, "email").lower()
    if "@" in email:
        return f"email:{email}"
    phone = phone_key(field(row, "telefone"))
    if len(phone) >= 8:
        return f"phone:{phone}"
    code = field(row, "codigo_participante")
    return f"code:{code.casefold()}" if code else ""


def demographic_counts() -> dict[str, int]:
    return dict.fromkeys(DEMOGRAPHIC_KEYS, 0)


def count_demographics(counts: dict[str, int], row: Mapping[str, object]) -> None:
    sex = normal_key(field(row, "sexo"))
    disability = normal_key(field(row, "Pessoa_portadora_de_defici_ncia"))
    gender_key = {
        "masculino": "men", "feminino": "women", "femenino": "women",
        "outro": "other", "prefiro nao informar": "other",
        "prefiro nao indicar": "other", "prefiro nao dizer": "other",
    }.get(sex, "gender_unknown")
    disability_key = {"sim": "disability_yes", "nao": "disability_no", "n o": "disability_no"}.get(
        disability, "disability_unknown",
    )
    counts[gender_key] += 1
    counts[disability_key] += 1


def choice_label(row: Mapping[str, object], name: str, code: str) -> str:
    if name == "faixa_etaria" and code in AGE_LABELS:
        return AGE_LABELS[code]
    explicit_label = field(row, f"{name}_label")
    if explicit_label:
        return explicit_label
    return code.replace("_", " ").capitalize() if code else "Sem informação"


def analyse_startup(records: Iterable[Mapping[str, object]]) -> dict[str, object]:
    """Count one registration per identifiable person, project and edition."""
    latest = {}
    raw_count = 0
    for index, row in enumerate(records):
        raw_count += 1
        person = identity(row)
        project = field(row, "nome_projeto") or field(row, "nome_projeto_label")
        edition = field(row, "edicao_programa") or field(row, "edicao_programa_label")
        if not person:
            submission = field(row, "_id") or field(row, "_uuid")
            person = f"submission:{submission}" if submission else f"row:{index}"
        key = (person, normal_key(project), normal_key(edition))
        order = submission_sort_key(row, index)
        if key not in latest or order >= latest[key][0]:
            latest[key] = (order, row)

    rows = [item[1] for item in latest.values()]
    totals = demographic_counts()
    projects = set()
    for row in rows:
        count_demographics(totals, row)
        project = normal_key(field(row, "nome_projeto") or field(row, "nome_projeto_label"))
        if project:
            projects.add(project)

    breakdowns = []
    for label, name in DIMENSIONS:
        groups = defaultdict(lambda: {"total": 0, **demographic_counts()})
        labels = {}
        for row in rows:
            code = field(row, name)
            display_label = choice_label(row, name, code)
            key = normal_key(code or display_label)
            if key not in labels or field(row, f"{name}_label"):
                labels[key] = display_label
            groups[key]["total"] += 1
            count_demographics(groups[key], row)
        breakdowns.append({
            "label": label,
            "rows": sorted(
                ({"label": labels[key], **counts} for key, counts in groups.items()),
                key=lambda item: (-item["total"], item["label"].casefold()),
            ),
        })

    return {
        "kpis": {
            "registrations": len(rows),
            "projects": len(projects),
            "submissions_raw": raw_count,
            "duplicates_removed": raw_count - len(rows),
            **totals,
        },
        "breakdowns": breakdowns,
    }

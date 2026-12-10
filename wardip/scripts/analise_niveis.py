from __future__ import annotations

from collections import defaultdict
from typing import Iterable, Mapping

from competencias_digitais import gender_group, positive_flag
from course_levels import course_level


LEVEL_ORDER = ["Basico", "Basico-Intermedio", "Intermedio", "Intermedio-Avancado", "Avancado", "Nao informado"]
LEVEL_NAMES = {
    "Basico": "Básico",
    "Basico-Intermedio": "Básico-Intermédio",
    "Intermedio": "Intermédio",
    "Intermedio-Avancado": "Intermédio-Avançado",
    "Avancado": "Avançado",
    "Nao informado": "Sem nível definido",
}
LEVEL_BREAKDOWN_HEADERS = ("Nível", "Total", "Homens", "Mulheres", "Outro / não declarado", "Com deficiência")
LEVEL_DISABILITY_HEADERS = ("Nível", "Homens", "Mulheres", "Outro / não declarado", "Total com deficiência")
LEVEL_PERCENT_NOTE = (
    "As percentagens usam o total de conclusões ou de inscrições do próprio nível. "
    "A deficiência confirmada já está incluída no total e na desagregação por género. "
    "O traço indica que não há base para calcular a percentagem. Uma pessoa pode aparecer em mais de um curso."
)


def level_breakdown_rows(
    level_rows: Iterable[Mapping[str, object]], stage: str, *, disability_only: bool = False,
) -> list[tuple[str, ...]]:
    """Format both views with the same denominator for each stage and level."""
    rows = []
    for row in level_rows:
        level = str(row.get("level") or "Nao informado")
        level_name = LEVEL_NAMES.get(level, level)
        total = int(row.get(f"{stage}_total") or 0)

        def cell(key: str) -> str:
            count = int(row.get(key) or 0)
            percent = f"{count / total:.1%}".replace(".", ",") if total else "—"
            label = f"{count:,}".replace(",", "\u202f")
            return f"{label} ({percent})"

        prefix = f"def_{stage}" if disability_only else stage
        groups = tuple(cell(f"{prefix}_{group}") for group in ("homens", "mulheres", "outros"))
        disability = cell(f"def_{stage}_total")
        cells = groups if disability_only else (f"{total:,}".replace(",", "\u202f"), *groups)
        rows.append((level_name, *cells, disability))
    return rows


def aggregate_levels(
    registrations: Iterable[Mapping[str, object]],
    evaluations: Iterable[Mapping[str, object]],
) -> list[dict[str, object]]:
    rows = {
        level: {
            "level": level,
            "inscritos_homens": 0, "inscritos_mulheres": 0, "inscritos_outros": 0, "inscritos_total": 0,
            "finalistas_homens": 0, "finalistas_mulheres": 0, "finalistas_outros": 0, "finalistas_total": 0,
            "def_inscritos_homens": 0, "def_inscritos_mulheres": 0, "def_inscritos_outros": 0, "def_inscritos_total": 0,
            "def_finalistas_homens": 0, "def_finalistas_mulheres": 0, "def_finalistas_outros": 0, "def_finalistas_total": 0,
        }
        for level in LEVEL_ORDER
    }

    def add(records: Iterable[Mapping[str, object]], prefix: str) -> None:
        for record in records:
            level = course_level(record.get("course_code"))
            if level not in rows:
                level = "Nao informado"
            gender = gender_group(record.get("gender"))
            rows[level][f"{prefix}_{gender}"] += 1
            rows[level][f"{prefix}_total"] += 1
            if positive_flag(record.get("special_needs")):
                rows[level][f"def_{prefix}_{gender}"] += 1
                rows[level][f"def_{prefix}_total"] += 1

    add(registrations, "inscritos")
    add(evaluations, "finalistas")
    return [rows[level] for level in LEVEL_ORDER]


def outside_catalog(
    records: Iterable[Mapping[str, object]],
    valid_course_codes: set[str],
    *,
    source_label: str = "Avaliacao",
) -> list[dict[str, object]]:
    grouped: dict[tuple[str, str, str], dict[str, object]] = defaultdict(dict)
    for record in records:
        raw_code = str(record.get("course_code") or record.get("course_raw") or record.get("curso_avaliado") or record.get("curso") or "").strip()
        normalized_code = str(record.get("course_code") or "").strip()
        if not raw_code or normalized_code in valid_course_codes or raw_code in valid_course_codes:
            continue
        label = str(record.get("course_label") or raw_code).strip()
        key = (raw_code, label, source_label)
        row = grouped[key]
        row.setdefault("course_raw", raw_code)
        row.setdefault("course_label", label)
        row.setdefault("source", source_label)
        for field in ("homens", "mulheres", "outros", "total"):
            row.setdefault(field, 0)
        gender = gender_group(record.get("gender") or record.get("genero"))
        row[gender] += 1
        row["total"] += 1
    return sorted(grouped.values(), key=lambda row: (str(row["source"]), str(row["course_label"])))


def payload(rows: list[dict[str, object]], columns: list[str]) -> dict[str, object]:
    return {"columns": columns, "rows": [[row.get(column, "") for column in columns] for row in rows]}

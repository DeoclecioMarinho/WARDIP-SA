from __future__ import annotations

from collections import defaultdict
from typing import Iterable, Mapping


DIGITAL_PROGRAM_CODES = frozenset({
    "dados_ia_seguranca",
    "desenvolvimento_programacao",
    "design_marketing",
    "outras_tecnologias",
    "reparacao_manutencao",
    "suporte_experiencia",
    "tecnologias_conectividade",
})


def gender_group(value: object) -> str:
    normalized = str(value or "").strip().lower()
    if normalized in {"masculino", "homem", "m"}:
        return "homens"
    if normalized in {"feminino", "mulher", "f"}:
        return "mulheres"
    return "outros"


def positive_flag(value: object) -> bool:
    return value is True or str(value or "").strip().lower() in {"true", "1", "sim", "yes"}


def is_digital_record(record: Mapping[str, object]) -> bool:
    return str(record.get("program_code") or "").strip().lower() in DIGITAL_PROGRAM_CODES


def aggregate_by_course(
    registrations: Iterable[Mapping[str, object]],
    evaluations: Iterable[Mapping[str, object]],
) -> list[dict[str, object]]:
    grouped: dict[tuple[str, str, str, str], dict[str, object]] = defaultdict(dict)

    def add(records: Iterable[Mapping[str, object]], prefix: str) -> None:
        for record in records:
            if not is_digital_record(record):
                continue
            key = (
                str(record.get("program_code") or ""),
                str(record.get("program_label") or ""),
                str(record.get("course_code") or ""),
                str(record.get("course_label") or ""),
            )
            row = grouped[key]
            row.setdefault("program_code", key[0])
            row.setdefault("program_label", key[1])
            row.setdefault("course_code", key[2])
            row.setdefault("course_label", key[3])
            bucket = gender_group(record.get("gender"))
            field = f"{prefix}_{bucket}"
            row[field] = int(row.get(field) or 0) + 1
            if positive_flag(record.get("special_needs")):
                disability_field = f"def_{prefix}_{bucket}"
                row[disability_field] = int(row.get(disability_field) or 0) + 1

    add(registrations, "inscritos")
    add(evaluations, "finalistas")
    rows = []
    for row in grouped.values():
        for prefix in ("inscritos", "finalistas"):
            for bucket in ("homens", "mulheres", "outros"):
                row.setdefault(f"{prefix}_{bucket}", 0)
                row.setdefault(f"def_{prefix}_{bucket}", 0)
            row[f"{prefix}_total"] = sum(int(row[f"{prefix}_{bucket}"]) for bucket in ("homens", "mulheres", "outros"))
            row[f"def_{prefix}_total"] = sum(int(row[f"def_{prefix}_{bucket}"]) for bucket in ("homens", "mulheres", "outros"))
        rows.append(row)
    return sorted(rows, key=lambda row: (str(row["program_label"]), str(row["course_label"])))


def totals(rows: Iterable[Mapping[str, object]]) -> dict[str, int]:
    result = {f"{prefix}_{bucket}": 0 for prefix in ("inscritos", "finalistas") for bucket in ("homens", "mulheres", "outros", "total")}
    result.update({f"def_{prefix}_{bucket}": 0 for prefix in ("inscritos", "finalistas") for bucket in ("homens", "mulheres", "outros", "total")})
    for row in rows:
        for field in result:
            result[field] += int(row.get(field) or 0)
    return result

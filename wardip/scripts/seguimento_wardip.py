from __future__ import annotations

import re
import unicodedata
from datetime import datetime
from math import isnan
from collections import defaultdict
from typing import Iterable, Mapping

from course_levels import course_level


FOLLOWUP_ASSET_UID = "agQwMfFfP7pdPt6dy5HmjQ"

FIELD_LABELS = {
    "aplicou_competencias": "Aplicou as competencias",
    "frequencia_uso": "Frequencia de uso",
    "EM_QUE_CONTEXTOS_TEM_DIGITAIS_APRENDIDAS": "Contexto de utilizacao",
    "tarefas_digitais": "Tarefas digitais melhoradas",
    "N_VEL_ATUAL_DE_COMPET_NCIAS_DIGITAIS": "Nivel atual de competencias digitais",
    "evolucao_competencias": "Evolucao das competencias",
    "J_OBTEVE_ALGUMA_OPO_PET_NCIAS_ADQUIRIDAS": "Obteve oportunidade relacionada",
    "houve_novo_rendimento": "Novo rendimento ou aumento",
    "GOSTARIA_DE_PARTICIP_N_VEL_MAIS_AVAN_ADO": "Interesse em formacao avancada",
    "J_EXPERIMENTOU_ALGU_SEGUINTES_RESULTADOS": "Resultados profissionais depois do curso",
    "contribuicao_formacao": "Contribuicao da formacao",
    "situacao_verificacao": "Situação da verificação",
}

MULTIPLE_FIELDS = {
    "EM_QUE_CONTEXTOS_TEM_DIGITAIS_APRENDIDAS",
    "tarefas_digitais",
    "J_EXPERIMENTOU_ALGU_SEGUINTES_RESULTADOS",
}

CHOICE_LABELS = {
    "sim": "Sim",
    "n_o": "Nao",
    "nao": "Nao",
    "ns": "Nao sabe / nao se recorda",
    "parcial": "Sim, algumas vezes",
    "diaria": "Diariamente",
    "semanal": "Semanalmente",
    "mensal": "Mensalmente",
    "rara": "Raramente",
    "estudos": "Estudos",
    "trabalho": "Trabalho",
    "procura_de_emprego": "Procura de emprego",
    "vida_pessoal": "Vida pessoal",
    "empreendedorismo": "Negocio / empreendedorismo",
    "outros": "Outros",
    "igual": "Manteve-se",
    "melhorou": "Melhorou",
    "piorou": "Piorou",
    "elementar": "Elementar",
    "b_sico": "Basico",
    "interm_dio": "Intermedio",
    "avan_ado": "Avancado",
    "office": "Documentos, folhas de calculo ou apresentacoes",
    "programacao": "Programacao / criacao de aplicacoes",
    "design": "Design grafico / conteudos",
    "marketing": "Marketing / redes sociais profissionais",
    "dados": "Analise de dados",
    "reparacao": "Reparacao / fabricacao tecnologica",
    "ciber": "Seguranca digital",
    "comercio": "Comercio online / pagamentos digitais",
    "outra": "Outra",
    "nenhuma": "Ainda nenhuma",
    "conseguiu_um_novo_emprego": "Novo emprego",
    "mudan_a_de_fun_o_ou_promo_o": "Mudanca de funcao / promocao",
    "maior_autonomia_no_trabalho": "Maior autonomia no trabalho",
    "novo_rendimento": "Novo / aumento de rendimento",
    "estagio": "Estagio",
    "projeto": "Novo projeto / servico",
    "outro__especificar": "Outro resultado",
    "nenhum": "Nenhum resultado",
    "principal": "Foi determinante",
    "declarado": "Declarado",
    "documento": "Documento",
    "odc": "ODC",
    "pendente": "Pendente",
}

# Current Kobo submissions use Portuguese codes. Older exports may use the
# English aliases. Map both to the same status before comparing transitions.
PROFESSIONAL_STATUS_ALIASES = {
    "student": "estudante",
    "unemployed": "desempregado",
    "employed": "empregado",
    "independent": "independente",
    "entrepreneur": "empreendedor",
    "internship": "estagio",
    "inactive": "inativo",
    "other": "outro",
}
PROFESSIONAL_STATUS_LABELS = {
    "estudante": "Estudante",
    "desempregado": "Desempregado",
    "empregado": "Empregado",
    "independente": "Trabalhador independente",
    "empreendedor": "Empreendedor",
    "estagio": "Estágio",
    "inativo": "Inativo",
    "outro": "Outra situação",
}

SUBSTANTIVE_FIELDS = (
    *(field for field in FIELD_LABELS if field != "situacao_verificacao"),
    "situacao_antes",
    "situacao_atual",
)


OUTCOME_DEFINITIONS = (
    ("used_competencies", "Aplicou as competencias", "aplicou_competencias", lambda value: value in {"sim", "parcial"}),
    ("new_job", "Conseguiu novo emprego", "J_EXPERIMENTOU_ALGU_SEGUINTES_RESULTADOS", lambda value: "conseguiu_um_novo_emprego" in value.split()),
    ("related_opportunity", "Obteve oportunidade relacionada", "J_OBTEVE_ALGUMA_OPO_PET_NCIAS_ADQUIRIDAS", lambda value: value == "sim"),
    ("new_income", "Teve novo/aumento de rendimento", "houve_novo_rendimento", lambda value: value == "sim"),
    ("skills_improved", "Competencias melhoraram", "evolucao_competencias", lambda value: value == "melhorou"),
    ("training_contributed", "Formacao contribuiu para o resultado", "contribuicao_formacao", lambda value: value in {"principal", "parcial"}),
    ("wants_advanced", "Quer formacao mais avancada", "GOSTARIA_DE_PARTICIP_N_VEL_MAIS_AVAN_ADO", lambda value: value == "sim"),
)


def clean_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and isnan(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "nat", "none", "null"} else text


def normal_key(value: object) -> str:
    raw = unicodedata.normalize("NFKD", clean_text(value)).encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"[^a-z0-9]+", " ", raw).strip()


def phone_key(value: object) -> str:
    digits = "".join(character for character in clean_text(value) if character.isdigit())
    return digits[-8:] if len(digits) >= 8 else digits


def gender_bucket(value: object) -> str:
    normalized = normal_key(value)
    if normalized in {"masculino", "homem", "m"}:
        return "homens"
    if normalized in {"feminino", "mulher", "f"}:
        return "mulheres"
    return "outros"


def record_gender_bucket(record: Mapping[str, object]) -> str:
    """Gender bucket that does not confuse an unmatched identity with another gender."""
    if not record.get("identity_matched") or not clean_text(record.get("gender")):
        return "nao_identificado"
    return gender_bucket(record.get("gender"))


def positive_flag(value: object) -> bool:
    return value is True or clean_text(value).lower() in {"true", "1", "sim", "yes"}


def display_choice(value: object) -> str:
    raw = clean_text(value)
    return CHOICE_LABELS.get(raw, raw.replace("_", " ").strip().capitalize())


def professional_status(value: object) -> str:
    code = normal_key(value)
    return PROFESSIONAL_STATUS_ALIASES.get(code, code)


def followup_consent(record: Mapping[str, object]) -> str:
    consent = normal_key(record.get("consentimento"))
    if consent in {"sim", "yes", "true", "1"}:
        return "accepted"
    if consent in {"nao", "n o", "no", "false", "0"}:
        return "refused"
    if not consent:
        # Histórico sem a pergunta de consentimento: exige pelo menos uma
        # resposta substantiva. Identificação ou verificação isolada não basta.
        if any(clean_text(record.get(field)) for field in SUBSTANTIVE_FIELDS):
            return "legacy"
    return "unconfirmed"


def percentage(numerator: int, denominator: int) -> float | None:
    return numerator / denominator if denominator else None


def identity_key(record: Mapping[str, object]) -> str:
    email = clean_text(record.get("email")).lower()
    if email:
        return f"email:{email}"
    phone = phone_key(record.get("telefone") or record.get("phone"))
    if phone:
        return f"phone:{phone}"
    name = normal_key(record.get("nome_completo") or record.get("full_name"))
    if name:
        return f"name:{name}"
    person_course = clean_text(record.get("person_course_key"))
    if "|" in person_course:
        return f"person:{person_course.rsplit('|', 1)[0]}"
    return ""


def submission_sort_key(record: Mapping[str, object], index: int) -> tuple[str, int]:
    for field in ("_submission_time", "submission_time", "data_submissao", "_submitted_at", "end"):
        raw = clean_text(record.get(field))
        if not raw:
            continue
        try:
            parsed = datetime.fromisoformat(raw.replace("Z", "+00:00"))
            return parsed.isoformat(), index
        except ValueError:
            return raw, index
    return "", index


def deduplicate_followup(records: Iterable[Mapping[str, object]]) -> tuple[list[dict[str, object]], int]:
    """Keep the newest response for each identifiable person/course pair."""
    newest: dict[tuple[str, str], tuple[tuple[str, int], dict[str, object]]] = {}
    anonymous: list[dict[str, object]] = []
    raw_count = 0
    for index, source in enumerate(records):
        raw_count += 1
        record = dict(source)
        person = identity_key(record)
        course = clean_text(record.get("curso") or record.get("course_code")).lower()
        if not person:
            stable_id = clean_text(record.get("_uuid") or record.get("_id"))
            if stable_id:
                person = f"submission:{stable_id}"
            else:
                anonymous.append(record)
                continue
        key = (person, course)
        order = submission_sort_key(record, index)
        if key not in newest or order >= newest[key][0]:
            newest[key] = (order, record)
    deduplicated = [item[1] for item in sorted(newest.values(), key=lambda item: item[0])]
    deduplicated.extend(anonymous)
    return deduplicated, raw_count - len(deduplicated)


def _merge_profile(current: dict[str, object] | None, registration: Mapping[str, object]) -> dict[str, object]:
    gender = clean_text(registration.get("gender"))
    has_disability = positive_flag(registration.get("special_needs"))
    if current is None:
        return {"gender": gender, "special_needs": has_disability}
    if not clean_text(current.get("gender")) and gender:
        current["gender"] = gender
    current["special_needs"] = bool(current.get("special_needs")) or has_disability
    return current


def attach_gender(
    followup_records: Iterable[Mapping[str, object]],
    registration_records: Iterable[Mapping[str, object]],
) -> list[dict[str, object]]:
    by_email: dict[str, dict[str, object]] = {}
    by_phone: dict[str, dict[str, object]] = {}
    by_name: dict[str, dict[str, object]] = {}
    for registration in registration_records:
        email = clean_text(registration.get("email")).lower()
        phone = phone_key(registration.get("phone"))
        name = normal_key(registration.get("full_name"))
        profile: dict[str, object] | None = None
        for lookup, key in ((by_email, email), (by_phone, phone), (by_name, name)):
            if key and key in lookup:
                profile = _merge_profile(lookup[key], registration)
                break
        profile = _merge_profile(profile, registration)
        if email:
            by_email[email] = profile
        if phone:
            by_phone[phone] = profile
        if name:
            by_name[name] = profile

    enriched = []
    for source in followup_records:
        record = dict(source)
        email = clean_text(record.get("email")).lower()
        phone = phone_key(record.get("telefone"))
        name = normal_key(record.get("nome_completo"))
        profile = by_email.get(email) if email else None
        if not profile and phone:
            profile = by_phone.get(phone)
        if not profile and name:
            profile = by_name.get(name)
        record["identity_matched"] = profile is not None
        record["gender"] = profile["gender"] if profile else ""
        record["special_needs"] = bool(profile["special_needs"]) if profile else None
        record["disability_status"] = (
            "com_deficiencia" if profile and profile["special_needs"]
            else "sem_deficiencia" if profile
            else "nao_identificado"
        )
        record["gender_match"] = bool(profile and profile["gender"])
        enriched.append(record)
    return enriched


def _as_datetime(value: object) -> datetime | None:
    if isinstance(value, datetime):
        return value
    raw = clean_text(value)
    if not raw:
        return None
    try:
        return datetime.fromisoformat(raw.replace("Z", "+00:00"))
    except ValueError:
        for format_string in ("%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d"):
            try:
                return datetime.strptime(raw[:10], format_string)
            except ValueError:
                continue
    return None


def _six_month_cutoff(value: object) -> datetime | None:
    date_value = _as_datetime(value)
    if date_value is None:
        return None
    month_index = date_value.year * 12 + date_value.month - 1 - 6
    year, zero_based_month = divmod(month_index, 12)
    month = zero_based_month + 1
    import calendar
    day = min(date_value.day, calendar.monthrange(year, month)[1])
    return date_value.replace(year=year, month=month, day=day)


def _evaluation_identity(record: Mapping[str, object]) -> str:
    person_course = clean_text(record.get("person_course_key"))
    if "|" in person_course:
        raw = person_course.rsplit("|", 1)[0].strip().lower()
        if "@" in raw:
            return f"email:{raw}"
        digits = phone_key(raw)
        if digits and len(digits) >= 8:
            return f"phone:{digits}"
        normalized_name = normal_key(raw)
        return f"name:{normalized_name}" if normalized_name else ""
    return identity_key(record)


def build_followup_coverage(
    evaluation_records: Iterable[Mapping[str, object]] | None,
    analysis_date: object,
    followup_records: Iterable[Mapping[str, object]],
) -> dict[str, object]:
    """Calculate six-month eligibility from course end dates.

    A completion is eligible when ``end_date`` is on or before six calendar
    months before ``analysis_date``.  People are deduplicated overall and
    inside each course level; a person may therefore appear in two levels.
    """
    cutoff = _six_month_cutoff(analysis_date)
    evaluations = list(evaluation_records or [])
    respondents = list(followup_records)
    eligible_people: set[str] = set()
    eligible_gender: dict[str, str] = {}
    eligible_disability: set[str] = set()
    eligible_completion_count = 0
    missing_end_date = 0
    future_or_not_yet_eligible = 0
    future_end_date = 0
    by_level: dict[str, dict[str, object]] = {}
    for index, evaluation in enumerate(evaluations):
        end_date = _as_datetime(evaluation.get("end_date"))
        if end_date is None:
            missing_end_date += 1
            continue
        if cutoff is None or end_date.date() > cutoff.date():
            future_or_not_yet_eligible += 1
            analysis_datetime = _as_datetime(analysis_date)
            if analysis_datetime and end_date.date() > analysis_datetime.date():
                future_end_date += 1
            continue
        eligible_completion_count += 1
        person = _evaluation_identity(evaluation) or f"completion:{index}"
        eligible_people.add(person)
        gender = gender_bucket(evaluation.get("gender")) if clean_text(evaluation.get("gender")) else "nao_identificado"
        if person not in eligible_gender or eligible_gender[person] == "nao_identificado":
            eligible_gender[person] = gender
        if positive_flag(evaluation.get("special_needs")):
            eligible_disability.add(person)
        level = course_level(evaluation.get("course_code"))
        row = by_level.setdefault(level, {
            "level": level, "eligible_completions": 0, "people": set(),
            "homens": set(), "mulheres": set(), "outros": set(), "nao_identificado": set(), "deficiencia": set(),
        })
        row["eligible_completions"] = int(row["eligible_completions"]) + 1
        row["people"].add(person)
        row[gender].add(person)
        if positive_flag(evaluation.get("special_needs")):
            row["deficiencia"].add(person)

    respondent_people = {identity_key(record) for record in respondents if identity_key(record)}
    respondents_by_level: dict[str, set[str]] = defaultdict(set)
    for record in respondents:
        person = identity_key(record)
        if person:
            respondents_by_level[course_level(record.get("curso"))].add(person)
    eligible_respondents = len(eligible_people & respondent_people)
    level_rows = []
    for level, row in sorted(by_level.items()):
        level_respondents = len(row["people"] & respondents_by_level.get(level, set()))
        level_rows.append([
            level, row["eligible_completions"], len(row["people"]), len(row["homens"]),
            len(row["mulheres"]), len(row["outros"]), len(row["nao_identificado"]), len(row["deficiencia"]),
            level_respondents, percentage(level_respondents, len(row["people"])),
        ])
    eligible_count = len(eligible_people)
    return {
        "analysis_date": clean_text(analysis_date),
        "cutoff_date": cutoff.date().isoformat() if cutoff else "",
        "eligible_completions": eligible_completion_count,
        "eligible_people": eligible_count,
        "eligible_men": sum(1 for value in eligible_gender.values() if value == "homens"),
        "eligible_women": sum(1 for value in eligible_gender.values() if value == "mulheres"),
        "eligible_other": sum(1 for value in eligible_gender.values() if value == "outros"),
        "eligible_gender_unknown": sum(1 for value in eligible_gender.values() if value == "nao_identificado"),
        "eligible_disability": len(eligible_disability),
        "respondents": len(respondents),
        "eligible_respondents": eligible_respondents,
        "response_rate": percentage(eligible_respondents, eligible_count),
        "missing_end_date": missing_end_date,
        "not_yet_eligible": future_or_not_yet_eligible,
        "future_end_date": future_end_date,
        "by_level": {
            "columns": ["level", "eligible_completions", "eligible_people", "homens", "mulheres", "outros", "nao_identificado", "deficiencia", "eligible_respondents", "response_rate"],
            "rows": level_rows,
        },
    }


def analyse_followup(
    followup_records: Iterable[Mapping[str, object]],
    registration_records: Iterable[Mapping[str, object]],
    course_labels: Mapping[str, str] | None = None,
    evaluation_records: Iterable[Mapping[str, object]] | None = None,
    analysis_date: object = None,
) -> dict[str, object]:
    consent_counts: dict[str, int] = defaultdict(int)
    eligible_records = []
    for record in followup_records:
        consent = followup_consent(record)
        consent_counts[consent] += 1
        if consent in {"accepted", "legacy"}:
            eligible_records.append(record)
    submissions_raw = sum(consent_counts.values())
    consent_stats = {
        "consent_refused": consent_counts["refused"],
        "consent_unconfirmed_excluded": consent_counts["unconfirmed"],
    }
    deduplicated, duplicates_removed = deduplicate_followup(eligible_records)
    records = attach_gender(deduplicated, registration_records)
    labels = dict(course_labels or {})
    gender_keys = ("homens", "mulheres", "outros", "nao_identificado")

    def empty_gender_counts() -> dict[str, int]:
        return {**{key: 0 for key in gender_keys}, "total": 0}

    breakdown: dict[tuple[str, str], dict[str, int]] = defaultdict(empty_gender_counts)
    course_rows: dict[str, dict[str, object]] = {}
    level_groups: dict[str, list[dict[str, object]]] = defaultdict(list)

    for record in records:
        gender = record_gender_bucket(record)
        course_code = clean_text(record.get("curso"))
        level = course_level(course_code)
        level_groups[level].append(record)
        if course_code:
            row = course_rows.setdefault(course_code, {
                "course_code": course_code,
                "course_label": labels.get(course_code, course_code.replace("_", " ").title()),
                "level": level,
                "homens": 0, "mulheres": 0, "outros": 0, "nao_identificado": 0, "total": 0,
                "def_homens": 0, "def_mulheres": 0, "def_outros": 0, "def_nao_identificado": 0,
                "def_total": 0, "def_unknown": 0,
            })
            row[gender] = int(row[gender]) + 1
            row["total"] = int(row["total"]) + 1
            if record.get("disability_status") == "com_deficiencia":
                row[f"def_{gender}"] = int(row[f"def_{gender}"]) + 1
                row["def_total"] = int(row["def_total"]) + 1
            elif record.get("disability_status") == "nao_identificado":
                row["def_unknown"] = int(row["def_unknown"]) + 1

        for field, indicator in FIELD_LABELS.items():
            raw = clean_text(record.get(field))
            if not raw:
                continue
            values = raw.split() if field in MULTIPLE_FIELDS else [raw]
            for value in values:
                response_label = "Nao contribuiu" if field == "contribuicao_formacao" and value == "nenhuma" else display_choice(value)
                counts = breakdown[(indicator, response_label)]
                counts[gender] += 1
                counts["total"] += 1

    gender_counts = {key: 0 for key in gender_keys}
    disability_gender_counts = {key: 0 for key in gender_keys}
    disability_status_counts = {key: 0 for key in ("com_deficiencia", "sem_deficiencia", "nao_identificado")}
    for record in records:
        gender = record_gender_bucket(record)
        gender_counts[gender] += 1
        status = clean_text(record.get("disability_status")) or "nao_identificado"
        disability_status_counts[status] += 1
        if status == "com_deficiencia":
            disability_gender_counts[gender] += 1

    def calculate_outcome(subset: Iterable[Mapping[str, object]], definition: tuple[object, ...]) -> tuple[int, int, float | None, dict[str, int]]:
        _code, _indicator, field, positive_rule = definition
        positives = 0
        valid = 0
        positive_gender = {key: 0 for key in gender_keys}
        for record in subset:
            value = clean_text(record.get(str(field)))
            if not value:
                continue
            valid += 1
            if positive_rule(value):
                positives += 1
                positive_gender[record_gender_bucket(record)] += 1
        return positives, valid, percentage(positives, valid), positive_gender

    overall_outcomes: dict[str, dict[str, object]] = {}
    outcome_rows = []
    for definition in OUTCOME_DEFINITIONS:
        code, indicator, _field, _rule = definition
        positive, valid, rate, positive_gender = calculate_outcome(records, definition)
        overall_outcomes[str(code)] = {"positive": positive, "valid": valid, "percent": rate}
        outcome_rows.append([code, indicator, positive, valid, rate])

    level_summary_rows = []
    level_result_rows = []
    legacy_level_outcomes = []
    disability_by_level_rows = []
    disability_level_result_rows = []
    level_order = {name: index for index, name in enumerate(("Basico", "Basico-Intermedio", "Intermedio", "Intermedio-Avancado", "Avancado", "Nao informado"))}
    for level in sorted(level_groups, key=lambda item: (level_order.get(item, 99), item)):
        subset = level_groups[level]
        counts = {key: sum(1 for record in subset if record_gender_bucket(record) == key) for key in gender_keys}
        disability_subset = [record for record in subset if record.get("disability_status") == "com_deficiencia"]
        disability_unknown = sum(1 for record in subset if record.get("disability_status") == "nao_identificado")
        level_summary_rows.append([
            level, counts["homens"], counts["mulheres"], counts["outros"], counts["nao_identificado"], len(subset),
            len(disability_subset), disability_unknown,
        ])
        def_gender = {key: sum(1 for record in disability_subset if record_gender_bucket(record) == key) for key in gender_keys}
        disability_by_level_rows.append([
            level, def_gender["homens"], def_gender["mulheres"], def_gender["outros"], def_gender["nao_identificado"], len(disability_subset),
        ])
        for definition in OUTCOME_DEFINITIONS:
            code, indicator, _field, _rule = definition
            positive, valid, rate, positive_gender = calculate_outcome(subset, definition)
            level_result_rows.append([
                level, code, indicator, positive, valid, rate, positive_gender["homens"], positive_gender["mulheres"],
                positive_gender["outros"], positive_gender["nao_identificado"],
            ])
            if positive:
                legacy_level_outcomes.append([
                    level, indicator, positive_gender["homens"], positive_gender["mulheres"], positive_gender["outros"], positive,
                ])
            def_positive, def_valid, def_rate, def_positive_gender = calculate_outcome(disability_subset, definition)
            disability_level_result_rows.append([
                level, code, indicator, def_positive_gender["homens"], def_positive_gender["mulheres"],
                def_positive_gender["outros"], def_positive_gender["nao_identificado"], def_positive, def_valid, def_rate,
            ])

    disability_records = [record for record in records if record.get("disability_status") == "com_deficiencia"]
    disability_result_rows = []
    disability_comparison_rows = []
    for definition in OUTCOME_DEFINITIONS:
        code, indicator, _field, _rule = definition
        positive, valid, rate, positive_gender = calculate_outcome(disability_records, definition)
        disability_result_rows.append([
            code, indicator, positive_gender["homens"], positive_gender["mulheres"], positive_gender["outros"],
            positive_gender["nao_identificado"], positive, valid, rate,
        ])
        comparison = []
        for status in ("com_deficiencia", "sem_deficiencia", "nao_identificado"):
            status_records = [record for record in records if record.get("disability_status") == status]
            status_positive, status_valid, status_rate, _gender = calculate_outcome(status_records, definition)
            comparison.extend([status_positive, status_valid, status_rate])
        disability_comparison_rows.append([code, indicator, *comparison])

    transition_groups: dict[tuple[str, str], dict[str, int]] = defaultdict(empty_gender_counts)
    transition_to_employment = 0
    transition_valid = 0
    for record in records:
        before = professional_status(record.get("situacao_antes"))
        current = professional_status(record.get("situacao_atual"))
        if before not in PROFESSIONAL_STATUS_LABELS or current not in PROFESSIONAL_STATUS_LABELS:
            continue
        transition_valid += 1
        gender = record_gender_bucket(record)
        counts = transition_groups[(PROFESSIONAL_STATUS_LABELS[before], PROFESSIONAL_STATUS_LABELS[current])]
        counts[gender] += 1
        counts["total"] += 1
        if before != "empregado" and current == "empregado":
            transition_to_employment += 1

    professional_choice_codes = (
        "conseguiu_um_novo_emprego", "mudan_a_de_fun_o_ou_promo_o", "maior_autonomia_no_trabalho",
        "novo_rendimento", "estagio", "projeto", "outro__especificar", "nenhum",
    )
    professional_valid = sum(1 for record in records if clean_text(record.get("J_EXPERIMENTOU_ALGU_SEGUINTES_RESULTADOS")))
    professional_result_rows = []
    professional_counts: dict[str, int] = {}
    for choice in professional_choice_codes:
        gender_counts_for_choice = {key: 0 for key in gender_keys}
        positive = 0
        for record in records:
            selected = clean_text(record.get("J_EXPERIMENTOU_ALGU_SEGUINTES_RESULTADOS")).split()
            if choice not in selected:
                continue
            positive += 1
            gender_counts_for_choice[record_gender_bucket(record)] += 1
        professional_counts[choice] = positive
        professional_result_rows.append([
            choice, display_choice(choice), gender_counts_for_choice["homens"], gender_counts_for_choice["mulheres"],
            gender_counts_for_choice["outros"], gender_counts_for_choice["nao_identificado"], positive,
            professional_valid, percentage(positive, professional_valid),
        ])

    matched = sum(1 for record in records if record.get("identity_matched"))
    gender_matched = sum(1 for record in records if record.get("gender_match"))
    kpis: dict[str, object] = {
        "submissions_raw": submissions_raw,
        **consent_stats,
        "duplicates_removed": duplicates_removed,
        "responses": len(records),
        "respondents_unique": len(records),
        "identity_matched": matched,
        "identity_unmatched": len(records) - matched,
        "gender_matched": gender_matched,
        "gender_unmatched": len(records) - gender_matched,
        "men": gender_counts["homens"],
        "women": gender_counts["mulheres"],
        "other": gender_counts["outros"],
        "gender_unknown": gender_counts["nao_identificado"],
        "applied_regularly": sum(1 for record in records if clean_text(record.get("aplicou_competencias")) == "sim"),
        "disability_total": disability_status_counts["com_deficiencia"],
        "disability_no": disability_status_counts["sem_deficiencia"],
        "disability_unknown": disability_status_counts["nao_identificado"],
        "disability_men": disability_gender_counts["homens"],
        "disability_women": disability_gender_counts["mulheres"],
        "disability_other": disability_gender_counts["outros"],
        "disability_gender_unknown": disability_gender_counts["nao_identificado"],
        "transition_to_employment": transition_to_employment,
        "transition_valid": transition_valid,
        "transition_percent": percentage(transition_to_employment, transition_valid),
        "professional_results_valid": professional_valid,
        "promotion_or_role_change": professional_counts["mudan_a_de_fun_o_ou_promo_o"],
        "greater_autonomy": professional_counts["maior_autonomia_no_trabalho"],
        "internship": professional_counts["estagio"],
        "new_project_or_service": professional_counts["projeto"],
    }
    for code, values in overall_outcomes.items():
        kpis[code] = values["positive"]
        kpis[f"{code}_valid"] = values["valid"]
        kpis[f"{code}_percent"] = values["percent"]

    coverage = build_followup_coverage(evaluation_records, analysis_date, records)
    return {
        "meta": {
            "asset_uid": FOLLOWUP_ASSET_UID, "responses": len(records),
            "submissions_raw": submissions_raw, "duplicates_removed": duplicates_removed,
            **consent_stats,
        },
        "coverage": coverage,
        "kpis": kpis,
        "outcomes": {
            "columns": ["code", "indicator", "positive", "valid", "percent"],
            "rows": outcome_rows,
        },
        "course_summary": {
            "columns": [
                "course_code", "course_label", "level", "homens", "mulheres", "outros", "nao_identificado", "total",
                "def_homens", "def_mulheres", "def_outros", "def_nao_identificado", "def_total", "def_unknown",
            ],
            "rows": [[row[column] for column in [
                "course_code", "course_label", "level", "homens", "mulheres", "outros", "nao_identificado", "total",
                "def_homens", "def_mulheres", "def_outros", "def_nao_identificado", "def_total", "def_unknown",
            ]] for row in sorted(course_rows.values(), key=lambda item: str(item["course_label"]))],
        },
        "breakdown": {
            "columns": ["indicator", "response", "homens", "mulheres", "outros", "nao_identificado", "total"],
            "rows": [[indicator, response, counts["homens"], counts["mulheres"], counts["outros"], counts["nao_identificado"], counts["total"]]
                     for (indicator, response), counts in sorted(breakdown.items())],
        },
        "level_summary": {
            "columns": ["level", "homens", "mulheres", "outros", "nao_identificado", "total", "def_total", "def_unknown"],
            "rows": level_summary_rows,
        },
        "level_results": {
            "columns": ["level", "code", "indicator", "positive", "valid", "percent", "homens", "mulheres", "outros", "nao_identificado"],
            "rows": level_result_rows,
        },
        "level_outcomes": {
            "columns": ["level", "indicator", "homens", "mulheres", "outros", "total"],
            "rows": legacy_level_outcomes,
        },
        "disability_results": {
            "columns": ["code", "indicator", "homens", "mulheres", "outros", "nao_identificado", "positive", "valid", "percent"],
            "rows": disability_result_rows,
        },
        "disability_by_level": {
            "columns": ["level", "homens", "mulheres", "outros", "nao_identificado", "total"],
            "rows": disability_by_level_rows,
        },
        "disability_level_results": {
            "columns": ["level", "code", "indicator", "homens", "mulheres", "outros", "nao_identificado", "positive", "valid", "percent"],
            "rows": disability_level_result_rows,
        },
        "disability_comparison": {
            "columns": [
                "code", "indicator", "com_positive", "com_valid", "com_percent",
                "sem_positive", "sem_valid", "sem_percent", "unknown_positive", "unknown_valid", "unknown_percent",
            ],
            "rows": disability_comparison_rows,
        },
        "employment_transitions": {
            "columns": ["before", "current", "homens", "mulheres", "outros", "nao_identificado", "total"],
            "rows": [[before, current, counts["homens"], counts["mulheres"], counts["outros"], counts["nao_identificado"], counts["total"]]
                     for (before, current), counts in sorted(transition_groups.items())],
        },
        "professional_transitions": {
            "columns": ["before", "current", "homens", "mulheres", "outros", "nao_identificado", "total", "percent"],
            "rows": [[before, current, counts["homens"], counts["mulheres"], counts["outros"], counts["nao_identificado"], counts["total"], percentage(counts["total"], transition_valid)]
                     for (before, current), counts in sorted(transition_groups.items())],
        },
        "professional_results": {
            "columns": ["code", "indicator", "homens", "mulheres", "outros", "nao_identificado", "positive", "valid", "percent"],
            "rows": professional_result_rows,
        },
    }

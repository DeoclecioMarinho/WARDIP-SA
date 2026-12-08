"""Páginas de consulta do painel WARDIP na Web."""

from __future__ import annotations

from collections import Counter
from datetime import date
from html import escape
from math import isfinite
from typing import Any

import pandas as pd
import streamlit as st

from analise_niveis import LEVEL_ORDER, aggregate_levels
from competencias_digitais import aggregate_by_course, totals
from course_levels import course_level


NAVY = "#1D5F73"
TEAL = "#21766D"
BLUE = "#356799"
MEN = "#4D6D87"
WOMEN = "#94475B"
OTHER = "#6D597A"
PURPLE = "#744E87"
ALERT = "#A94C34"
LEVEL_NAMES = {
    "Basico": "Básico",
    "Basico-Intermedio": "Básico–Intermédio",
    "Intermedio": "Intermédio",
    "Intermedio-Avancado": "Intermédio–Avançado",
    "Avancado": "Avançado",
    "Nao informado": "Sem nível definido",
}
COURSE_STATUS = {
    "Inscricoes sem evidencia de inicio": "Inscrições recebidas",
    "Sem inscricoes": "Sem inscrições",
}
OUTCOME_LABELS = {
    "used_competencies": "Aplicou as competências",
    "new_job": "Conseguiu novo emprego",
    "related_opportunity": "Obteve oportunidade relacionada",
    "new_income": "Obteve ou aumentou rendimento",
    "skills_improved": "Melhorou as competências",
    "training_contributed": "A formação contribuiu",
    "wants_advanced": "Quer formação mais avançada",
}
Card = tuple[str, object, str]
Record = dict[str, Any]


def records(payload: Record | None) -> list[Record]:
    payload = payload or {}
    columns = payload.get("columns", [])
    return [dict(zip(columns, row)) for row in payload.get("rows", [])]


def bundle_table(bundle: Record, name: str) -> list[Record]:
    return records(bundle.get("tables", {}).get(name))


def number(row: Record, key: str) -> int:
    return int(row.get(key) or 0)


def fmt_count(value: int) -> str:
    return f"{value:,}".replace(",", "\u202f")


def pct(value: float | None) -> str:
    if value is None or not isfinite(value):
        return "—"
    return f"{value:.1%}".replace(".", ",")


def ratio(count: int, base: int) -> float | None:
    return count / base if base else None


def count_share(count: int, base: int) -> str:
    label = fmt_count(count)
    return f"{label} ({pct(count / base)})" if base else label


def score(value: float | None) -> str:
    return f"{value:.2f} / 5".replace(".", ",") if value else "—"


def outcome_cell(positive: int, valid: int) -> str:
    return f"{positive} de {valid} · {pct(positive / valid)}" if valid else "Sem base"


def level_label(value: str) -> str:
    return LEVEL_NAMES.get(value, value or "Sem nível definido")


def date_label(value: str | None) -> str:
    if not value:
        return "—"
    try:
        return date.fromisoformat(value[:10]).strftime("%d/%m/%Y")
    except ValueError:
        return "—"


def show_cards(cards: list[Card], columns: int = 4) -> None:
    items = "".join(
        f'<article class="wardip-kpi-tile" style="--wardip-kpi-color:{color}">'
        f'<div class="wardip-kpi-label">{escape(label)}</div>'
        f'<div class="wardip-kpi-value">{escape(str(value))}</div></article>'
        for label, value, color in cards
    )
    st.html(f"""
    <style>
      .wardip-kpi-grid {{
        display: grid;
        grid-template-columns: repeat(var(--wardip-kpi-columns), minmax(0, 1fr));
        gap: .75rem;
        margin: .15rem 0 .55rem;
      }}
      .wardip-kpi-tile {{
        background: var(--wardip-kpi-color);
        color: white;
        border-radius: .45rem;
        min-height: 6.6rem;
        padding: .9rem 1rem;
        box-sizing: border-box;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        gap: .45rem;
      }}
      .wardip-kpi-label {{font-size: .89rem; line-height: 1.35; font-weight: 550;}}
      .wardip-kpi-value {{
        font-size: clamp(1rem, 1.7vw, 1.65rem);
        font-weight: 720;
        line-height: 1.2;
        overflow-wrap: anywhere;
      }}
      @media (max-width: 820px) {{
        .wardip-kpi-grid {{grid-template-columns: repeat(2, minmax(0, 1fr));}}
      }}
      @media (max-width: 350px) {{
        .wardip-kpi-grid {{grid-template-columns: 1fr;}}
      }}
    </style>
    <div class="wardip-kpi-grid" style="--wardip-kpi-columns:{columns}">{items}</div>
    """)


def show_table(rows: list[tuple], headers: list[str], empty: str = "Sem dados para apresentar.") -> None:
    if not rows:
        st.info(empty)
        return
    st.dataframe(pd.DataFrame(rows, columns=headers), hide_index=True, width="stretch")


def overview(bundle: Record) -> None:
    kpis = bundle.get("kpis", {})
    registrations = number(kpis, "registrations_clean")
    completions = number(kpis, "finalistas_total")
    people = number(kpis, "beneficiaries_unique")
    disability = number(kpis, "special_needs_registered")
    men = number(kpis, "men_registered")
    women = number(kpis, "women_registered")
    other = max(registrations - men - women, 0)
    st.header("Visão geral")
    show_cards([
        ("Inscrições válidas", fmt_count(registrations), NAVY),
        ("Conclusões e certificados", fmt_count(completions), NAVY),
        ("Percentagem que concluiu", pct(kpis.get("evaluation_response_rate") if registrations else None), TEAL),
        ("Satisfação média", score(kpis.get("avg_satisfaction")), BLUE),
    ])
    show_cards([
        ("Homens inscritos", count_share(men, registrations), MEN),
        ("Mulheres inscritas", count_share(women, registrations), WOMEN),
        ("Outro / não declarado", count_share(other, registrations), OTHER),
        ("Pessoas inscritas com deficiência confirmada", count_share(disability, people), PURPLE),
        ("Cursos com poucas inscrições", number(kpis, "courses_with_alert"), ALERT),
    ], columns=5)
    final_people = number(kpis, "unique_people_evaluated")
    st.caption(f"{fmt_count(people)} pessoas únicas inscritas e {fmt_count(final_people)} pessoas únicas que concluíram. "
               "Uma pessoa pode participar em vários cursos.")
    st.subheader("Participação por género")
    final_men, final_women = (number(kpis, f"{gender}_finalistas") for gender in ("men", "women"))
    final_other = max(completions - final_men - final_women, 0)
    show_table([
        ("Homens", count_share(men, registrations), count_share(final_men, completions)),
        ("Mulheres", count_share(women, registrations), count_share(final_women, completions)),
        ("Outro / não declarado", count_share(other, registrations), count_share(final_other, completions)),
        ("Total", fmt_count(registrations), fmt_count(completions)),
    ], ["Género", "Inscrições válidas", "Conclusões"])
    st.subheader("Deficiência confirmada")
    show_table([
        (
            label,
            count_share(number(kpis, f"special_needs_{gender}"), people),
            count_share(number(kpis, f"special_needs_{gender}_finalistas"), completions),
        )
        for label, gender in (("Homens", "men"), ("Mulheres", "women"), ("Outro / não declarado", "other_gender"))
    ] + [
        ("Total", count_share(disability, people),
         count_share(number(kpis, "special_needs_finalistas"), completions)),
    ], ["Género", "Pessoas únicas inscritas", "Conclusões"])
    st.caption("As percentagens usam o total de pessoas únicas inscritas ou o total de conclusões, conforme a coluna.")
    with st.expander("Mais indicadores"):
        metrics = [
            ("Cursos previstos", "courses_in_catalog"),
            ("Cursos iniciados ou realizados", "courses_started"),
            ("Cursos com alerta de datas", "courses_with_date_alert"),
            ("Inscrições recebidas no Kobo", "registrations_raw"),
            ("Inscrições duplicadas excluídas", "registration_duplicates"),
            ("Avaliações recebidas no Kobo", "evaluations_raw"),
            ("Avaliações duplicadas excluídas", "evaluation_duplicates"),
            ("Avaliações com curso reconhecido", "evaluations_valid_with_course"),
            ("Pessoas que avaliaram mais de um curso", "multi_course_evaluators"),
            ("Registos por resolver", "unresolved_registrations"),
        ]
        show_table([(label, number(kpis, key)) for label, key in metrics], ["Indicador", "Total"])


def levels(bundle: Record) -> None:
    st.header("Níveis dos cursos")
    kpis = bundle.get("kpis", {})
    level_rows = records(bundle.get("level_analysis"))
    evaluations = bundle_table(bundle, "evaluations_clean")
    if not level_rows or "def_finalistas_total" not in level_rows[0]:
        level_rows = aggregate_levels(bundle_table(bundle, "registrations_clean"), evaluations)
    unknown_courses = Counter(
        row.get("course_label") or row.get("course_code") or "Curso sem nome"
        for row in evaluations
        if course_level(row.get("course_code")) == "Nao informado"
    )
    completion_total = sum(number(row, "finalistas_total") for row in level_rows)
    level_rates = {
        level_label(row.get("level")): number(row, "finalistas_total") / number(row, "inscritos_total")
        for row in level_rows
        if number(row, "inscritos_total") > 0
    }
    best = max(level_rates, key=level_rates.get, default=None)
    lowest = min(level_rates, key=level_rates.get, default=None)
    most = max(level_rows, key=lambda row: number(row, "finalistas_total"), default={})
    summary, gender, disability = st.tabs(["Resumo", "Género", "Pessoas com deficiência"])
    with summary:
        show_cards([
            ("Conclusões e certificados", fmt_count(completion_total), NAVY),
            ("Pessoas únicas que concluíram", fmt_count(number(kpis, "unique_people_evaluated")), TEAL),
            ("Conclusões em cursos sem nível definido", fmt_count(sum(unknown_courses.values())), ALERT),
            ("Nível com mais conclusões",
             f"{level_label(most.get('level'))} · {number(most, 'finalistas_total')}" if completion_total else "—", NAVY),
            ("Melhor taxa de conclusão", f"{best} · {pct(level_rates[best])}" if best else "—", BLUE),
            ("Menor taxa de conclusão", f"{lowest} · {pct(level_rates[lowest])}" if lowest else "—", ALERT),
        ], columns=3)
        show_table([
            (
                level_label(row.get("level")),
                number(row, "inscritos_total"),
                number(row, "finalistas_total"),
                pct(ratio(number(row, "finalistas_total"), number(row, "inscritos_total"))),
                pct(ratio(number(row, "finalistas_total"), completion_total)),
            )
            for row in level_rows
        ], ["Nível", "Inscrições", "Conclusões", "Taxa de conclusão", "% das conclusões"])
        if unknown_courses:
            with st.expander("Ver cursos sem nível definido", expanded=True):
                show_table(unknown_courses.most_common(), ["Curso", "Conclusões"])
    with gender:
        st.caption("A percentagem usa o total de inscrições ou de conclusões do próprio nível.")
        for prefix, title in (("inscritos", "Inscrições por género"), ("finalistas", "Conclusões por género")):
            st.subheader(title)
            show_table([
                (
                    level_label(row.get("level")),
                    *(count_share(number(row, f"{prefix}_{group}"), number(row, f"{prefix}_total"))
                      for group in ("homens", "mulheres", "outros")),
                    number(row, f"{prefix}_total"),
                )
                for row in level_rows
            ], ["Nível", "Homens", "Mulheres", "Outro / não declarado", "Total"])
    with disability:
        registrations = sum(number(row, "def_inscritos_total") for row in level_rows)
        completions = sum(number(row, "def_finalistas_total") for row in level_rows)
        show_cards([
            ("Pessoas únicas inscritas com deficiência", fmt_count(number(kpis, "special_needs_registered")), PURPLE),
            ("Inscrições de pessoas com deficiência", fmt_count(registrations), PURPLE),
            ("Conclusões de pessoas com deficiência", count_share(completions, completion_total), TEAL),
        ], columns=3)
        st.caption("O total pode incluir a mesma pessoa em vários cursos. As percentagens usam as inscrições ou conclusões de cada nível.")
        for prefix, title in (
            ("inscritos", "Inscrições de pessoas com deficiência"),
            ("finalistas", "Conclusões de pessoas com deficiência"),
        ):
            st.subheader(title)
            show_table([
                (
                    level_label(row.get("level")),
                    *(number(row, f"def_{prefix}_{group}") for group in ("homens", "mulheres", "outros")),
                    count_share(number(row, f"def_{prefix}_total"), number(row, f"{prefix}_total")),
                )
                for row in level_rows
            ], ["Nível", "Homens", "Mulheres", "Outro / não declarado", "Total e percentagem"])
        flagged_levels = [
            level_label(row.get("level"))
            for row in level_rows if number(row, "def_finalistas_total") > number(row, "def_inscritos_total")
        ]
        if flagged_levels:
            st.warning("Há mais conclusões do que inscrições com deficiência identificada nos níveis "
                       + ", ".join(flagged_levels) + ".")


def startup(bundle: Record) -> None:
    st.header("Registo de participantes")
    st.caption("Inscrições e projetos da Startup / WARDIP. A inscrição indica que o registo foi recebido.")
    summary = bundle.get("startup")
    if not summary or "registrations" not in summary.get("kpis", {}):
        st.info("Carregue em Atualizar dados para consultar as inscrições de Startup no Kobo.")
        return

    kpis = summary["kpis"]
    registrations = number(kpis, "registrations")
    gender_groups = (
        ("Homens", "men"),
        ("Mulheres", "women"),
        ("Outro / não declarado", "other"),
        ("Género não identificado", "gender_unknown"),
    )
    project_count = kpis.get("projects")
    disability_answers = number(kpis, "disability_yes") + number(kpis, "disability_no")
    show_cards([
        ("Inscrições válidas", fmt_count(registrations), NAVY),
        ("Projetos identificados", fmt_count(project_count) if project_count is not None else "—", TEAL),
        ("Homens inscritos", count_share(number(kpis, "men"), registrations), MEN),
        ("Mulheres inscritas", count_share(number(kpis, "women"), registrations), WOMEN),
        ("Inscrições com deficiência declarada",
         count_share(number(kpis, "disability_yes"), registrations) if disability_answers else "Sem informação",
         PURPLE),
    ], columns=5)
    if not registrations:
        st.info("O formulário Startup ainda não tem inscrições para apresentar.")
        return

    duplicates = number(kpis, "duplicates_removed")
    if duplicates:
        st.caption(f"{fmt_count(number(kpis, 'submissions_raw'))} submissões recebidas. "
                   f"{fmt_count(duplicates)} registos repetidos excluídos.")

    profile, details = st.tabs(["Género e deficiência", "Projetos e perfil dos inscritos"])
    with profile:
        st.subheader("Inscrições por género")
        show_table([
            (label, count_share(number(kpis, key), registrations))
            for label, key in gender_groups
        ], ["Género", "Inscrições"])
        st.subheader("Deficiência declarada")
        show_table([
            (label, count_share(number(kpis, key), registrations)
             if disability_answers or key == "disability_unknown" else "Sem informação")
            for label, key in (
                ("Com deficiência", "disability_yes"),
                ("Sem deficiência", "disability_no"),
                ("Situação não informada", "disability_unknown"),
            )
        ], ["Situação de deficiência", "Inscrições"])
        st.caption("A percentagem é calculada sobre todas as inscrições válidas de Startup.")

    with details:
        breakdowns = [group for group in summary.get("breakdowns", []) if group.get("rows")]
        if not breakdowns:
            st.info("Ainda não há dados sobre os projetos ou o perfil dos inscritos.")
        for index, group in enumerate(breakdowns):
            with st.expander(group["label"], expanded=index == 0):
                show_table([
                    (
                        row.get("label"),
                        *(number(row, key) for _, key in gender_groups),
                        str(number(row, "disability_yes"))
                        if number(row, "disability_yes") or number(row, "disability_no")
                        else "Sem informação",
                        count_share(number(row, "total"), registrations),
                    )
                    for row in group["rows"]
                ], [
                    group["label"], *(label for label, _ in gender_groups),
                    "Com deficiência", "Total e percentagem",
                ])


def followup_results(outcomes: list[Record], *, group_by_level: bool = False) -> None:
    headers = ["Resultado", "Homens", "Mulheres", "Outro / não declarado", "Género não identificado", "Resultado / respostas válidas"]
    if group_by_level:
        headers.insert(0, "Nível")
    show_table([
        (
            *((level_label(row.get("level")),) if group_by_level else ()),
            OUTCOME_LABELS.get(row.get("code"), row.get("indicator")),
            *(number(row, group) for group in ("homens", "mulheres", "outros", "nao_identificado")),
            outcome_cell(number(row, "positive"), number(row, "valid")),
        )
        for row in outcomes
    ], headers, "Ainda não há resultados para apresentar.")


def followup(bundle: Record) -> None:
    st.header("Seguimento 6 meses após a formação")
    data = bundle.get("followup")
    if not data or "responses" not in data.get("kpis", {}):
        st.info("Carregue em Atualizar dados para consultar o questionário de seguimento.")
        return
    kpis = data["kpis"]
    coverage = data.get("coverage", {})
    responses = number(kpis, "responses")
    summary, levels_tab, disability = st.tabs(["Resumo", "Por nível e género", "Pessoas com deficiência"])
    with summary:
        eligible = coverage.get("eligible_people")
        coverage_rate = coverage.get("response_rate")
        show_cards([
            ("Pessoas elegíveis", fmt_count(eligible) if eligible is not None else "—", NAVY),
            ("Respostas ao questionário", fmt_count(responses), TEAL),
            ("Cobertura entre elegíveis", pct(coverage_rate), BLUE),
            ("Respostas ligadas ao registo", fmt_count(number(kpis, "identity_matched")), MEN),
        ])
        if coverage.get("cutoff_date"):
            st.caption(f"Elegibilidade até {date_label(coverage['cutoff_date'])} pela data de fim do curso. "
                       f"{number(coverage, 'missing_end_date')} conclusões sem data de fim.")
        refused = number(kpis, "consent_refused")
        unconfirmed = number(kpis, "consent_unconfirmed_excluded")
        if refused or unconfirmed:
            exclusions = []
            if refused:
                exclusions.append(f"{fmt_count(refused)} recusas de consentimento excluídas.")
            if unconfirmed:
                exclusions.append(f"{fmt_count(unconfirmed)} submissões excluídas por consentimento não confirmado.")
            st.caption(" ".join(exclusions))
        if not responses:
            st.info("Ainda não há respostas elegíveis para análise no questionário de seguimento.")
        else:
            unmatched = number(kpis, "identity_unmatched")
            duplicates = number(kpis, "duplicates_removed")
            st.caption(f"{unmatched} respostas sem correspondência no registo de inscrição. "
                       f"{duplicates} respostas repetidas excluídas.")
            st.subheader("Resultados após a formação")
            outcomes = records(data.get("outcomes"))
            if outcomes:
                colors = [TEAL, BLUE, MEN, PURPLE, TEAL, WOMEN, OTHER]
                show_cards([
                    (OUTCOME_LABELS.get(row.get("code"), row.get("indicator") or "Resultado"),
                     outcome_cell(number(row, "positive"), number(row, "valid")), color)
                    for row, color in zip(outcomes, colors)
                ])
                st.caption("A percentagem é calculada sobre as respostas válidas de cada pergunta.")
            else:
                st.info("Atualize os dados para obter os resultados com a base de respostas válidas.")
            st.subheader("Respostas por género")
            show_table([
                (label, count_share(number(kpis, key), responses))
                for label, key in (
                    ("Homens", "men"), ("Mulheres", "women"), ("Outro / não declarado", "other"),
                    ("Género não identificado", "gender_unknown"),
                )
            ], ["Género", "Respostas"])
            with st.expander("Situação profissional antes e depois"):
                show_table([
                    (row.get("before"), row.get("current"), *(number(row, key) for key in
                     ("homens", "mulheres", "outros", "nao_identificado", "total")), pct(row.get("percent")))
                    for row in records(data.get("professional_transitions"))
                ], ["Antes", "Agora", "Homens", "Mulheres", "Outro / não declarado", "Género não identificado", "Total", "Percentagem"])
            with st.expander("Outros resultados profissionais"):
                followup_results(records(data.get("professional_results")))
    with levels_tab:
        level_rows = {row["level"]: row for row in records(data.get("level_summary"))}
        eligible_rows = {row["level"]: row for row in records(coverage.get("by_level"))}
        active_levels = [level for level in LEVEL_ORDER if level in level_rows or level in eligible_rows]
        st.subheader("Cobertura por nível")
        show_table([
            (
                level_label(level),
                number(eligible_rows.get(level, {}), "eligible_people"),
                number(eligible_rows.get(level, {}), "eligible_respondents"),
                pct(eligible_rows.get(level, {}).get("response_rate")),
            )
            for level in active_levels
        ], ["Nível", "Pessoas elegíveis", "Elegíveis que responderam", "Cobertura"])
        st.caption("Uma pessoa pode ser elegível em mais de um nível, de acordo com os cursos que concluiu.")
        if not responses:
            st.info("Ainda não há respostas elegíveis para analisar por nível e género.")
        else:
            st.subheader("Respostas por nível e género")
            show_table([
                (level_label(level), *(number(row, key) for key in ("homens", "mulheres", "outros", "nao_identificado", "total")))
                for level, row in level_rows.items()
            ], ["Nível", "Homens", "Mulheres", "Outro / não declarado", "Género não identificado", "Total"])
            st.subheader("Resultados por nível e género")
            followup_results(records(data.get("level_results")), group_by_level=True)
    with disability:
        if not responses:
            st.info("Ainda não há respostas elegíveis para analisar a participação de pessoas com deficiência.")
        else:
            confirmed = number(kpis, "disability_total")
            unknown = number(kpis, "disability_unknown")
            identified = confirmed + number(kpis, "disability_no")
            show_cards([
                ("Respostas de pessoas com deficiência", count_share(confirmed, identified), PURPLE),
                ("Respostas com deficiência não identificada", unknown, ALERT),
            ], columns=2)
            st.caption("A percentagem usa apenas as respostas com situação de deficiência identificada no registo.")
            st.subheader("Respostas de pessoas com deficiência por nível")
            show_table([
                (level_label(row.get("level")), *(number(row, key) for key in ("homens", "mulheres", "outros", "nao_identificado", "total")))
                for row in records(data.get("disability_by_level"))
            ], ["Nível", "Homens", "Mulheres", "Outro / não declarado", "Género não identificado", "Total"])
            st.subheader("Resultados por situação de deficiência")
            show_table([
                (
                    OUTCOME_LABELS.get(row.get("code"), row.get("indicator")),
                    *(outcome_cell(number(row, f"{group}_positive"), number(row, f"{group}_valid"))
                      for group in ("com", "sem", "unknown")),
                )
                for row in records(data.get("disability_comparison"))
            ], ["Resultado", "Com deficiência", "Sem deficiência", "Situação não identificada"])
            with st.expander("Resultados das pessoas com deficiência por género"):
                followup_results(records(data.get("disability_results")))
            with st.expander("Resultados das pessoas com deficiência por nível e género"):
                followup_results(records(data.get("disability_level_results")), group_by_level=True)


def digital(bundle: Record) -> None:
    st.header("Competências digitais")
    rows = aggregate_by_course(bundle_table(bundle, "registrations_clean"), bundle_table(bundle, "evaluations_clean"))
    counts = totals(rows)
    show_cards([
        ("Cursos digitais com atividade", len(rows), NAVY),
        ("Inscrições em cursos digitais", fmt_count(counts["inscritos_total"]), TEAL),
        ("Conclusões em cursos digitais", fmt_count(counts["finalistas_total"]), BLUE),
        ("Inscrições com deficiência confirmada", count_share(counts["def_inscritos_total"], counts["inscritos_total"]), PURPLE),
    ])
    participants, disability = st.tabs(["Participação por género", "Pessoas com deficiência"])
    for tab, prefix in ((participants, ""), (disability, "def_")):
        with tab:
            for stage, title in (("inscritos", "Inscrições"), ("finalistas", "Conclusões")):
                st.subheader(title)
                group = f"{prefix}{stage}"
                show_table([
                    (
                        row.get("course_label"),
                        level_label(course_level(row.get("course_code"))),
                        *(number(row, f"{group}_{gender}") for gender in ("homens", "mulheres", "outros")),
                        count_share(number(row, f"{group}_total"), number(row, f"{stage}_total"))
                        if prefix else number(row, f"{group}_total"),
                    )
                    for row in rows
                ], ["Curso", "Nível", "Homens", "Mulheres", "Outro / não declarado", "Total"])


def course_rows(rows: list[Record]) -> list[tuple]:
    return [
        (
            row.get("course_label"),
            level_label(course_level(row.get("course_code"))),
            number(row, "registrations_clean"),
            number(row, "finalistas"),
            pct(row.get("response_rate") if number(row, "registrations_clean") else None),
            score(row.get("satisfaction_avg")),
            COURSE_STATUS.get(row.get("status_formacao"), row.get("status_formacao")),
        )
        for row in rows
    ]


COURSE_HEADERS = ["Curso", "Nível", "Inscrições", "Conclusões", "Taxa de conclusão", "Satisfação", "Estado"]


def courses(bundle: Record) -> None:
    st.header("Resumo dos cursos")
    query = st.text_input("Procurar curso pelo nome", key="wardip_course_search").strip().casefold()
    rows = bundle_table(bundle, "course_summary")
    if query:
        rows = [row for row in rows if query in (row.get("course_label") or "").casefold()]
    show_table(course_rows(rows), COURSE_HEADERS, "Nenhum curso encontrado.")


def alerts(bundle: Record) -> None:
    st.header("Cursos em alerta")
    threshold = bundle.get("meta", {}).get("low_enrollment_threshold", 10)
    rows = bundle_table(bundle, "course_summary")
    low = [row for row in rows if row.get("alerta_inscritos") == "ALERTA"]
    dates = [row for row in bundle_table(bundle, "date_diagnostic") if row.get("alerta_datas") == "ALERTA"]
    enrolled_tab, dates_tab = st.tabs(["Poucas inscrições", "Datas a verificar"])
    with enrolled_tab:
        st.subheader(f"{len(low)} cursos com menos de {threshold} inscrições")
        show_table(course_rows(low), COURSE_HEADERS, "Não há cursos com este alerta.")
    with dates_tab:
        st.subheader(f"{len(dates)} cursos com datas a verificar")
        show_table([
            (row.get("course_label"), number(row, "inicios_distintos"), number(row, "fins_distintos"),
             date_label(row.get("primeira_data")), date_label(row.get("ultima_data")))
            for row in dates
        ], ["Curso", "Datas de início distintas", "Datas de fim distintas", "Primeira data", "Última data"],
        "Não há cursos com este alerta.")


TRAINING_PAGE_VIEWS = {
    "Visão geral": overview,
    "Níveis": levels,
    "Seguimento": followup,
    "Competências digitais": digital,
    "Resumo dos cursos": courses,
    "Cursos em alerta": alerts,
}

# Transitional name for callers that still import the page dictionary.
PAGE_VIEWS = TRAINING_PAGE_VIEWS

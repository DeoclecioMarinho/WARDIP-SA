"""Páginas de consulta do painel WARDIP na Web."""

from __future__ import annotations

from collections import Counter
from datetime import date
from html import escape
from math import isfinite
from typing import Any

import pandas as pd
import streamlit as st

from analise_niveis import (
    LEVEL_BREAKDOWN_HEADERS,
    LEVEL_DISABILITY_HEADERS,
    LEVEL_NAMES,
    LEVEL_ORDER,
    LEVEL_PERCENT_NOTE,
    aggregate_levels,
    level_breakdown_rows,
)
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
COLUMN_HELP = {
    "Nível": "Nível atribuído ao curso no catálogo. «Sem nível definido» agrupa cursos sem nível atribuído.",
    "Curso": "Nome do curso identificado no painel.",
    "Género": "Género registado para a inscrição ou resposta.",
    "Homens": "Número de registos do grupo de homens.",
    "Mulheres": "Número de registos do grupo de mulheres.",
    "Outro / não declarado": "Registos de outro género ou sem indicação de género.",
    "Género não identificado": "Registos em que não foi possível identificar o género.",
    "Total": "Soma dos registos apresentados nessa linha.",
    "Inscrições": "Inscrições válidas após a limpeza e a remoção de duplicados.",
    "Inscrições válidas": "Inscrições válidas após a limpeza e a remoção de duplicados.",
    "Conclusões": "Conclusões contabilizadas a partir das avaliações válidas.",
    "Pessoas únicas inscritas": "Pessoas inscritas contadas uma vez, mesmo com inscrições em vários cursos.",
    "Com deficiência": "Registos de pessoas com deficiência identificada.",
    "Total com deficiência": "Soma dos registos com deficiência confirmada de todos os géneros nessa linha.",
    "Situação de deficiência": "Condição declarada no formulário. A falta de resposta é apresentada separadamente.",
    "Indicador": "O que está a ser contado nesta linha.",
    "Taxa de conclusão": "Conclusões divididas pelas inscrições válidas da linha.",
    "% das conclusões": "Conclusões deste nível divididas pelo total de conclusões de todos os níveis.",
    "Projeto / Startup": "Nome do projeto informado na inscrição.",
    "Edição do programa": "Edição da Startup / WARDIP indicada na inscrição.",
    "Área de atividade": "Setor de atividade do projeto indicado na inscrição.",
    "Região de residência": "Região onde a pessoa declarou residir.",
    "Faixa etária": "Grupo de idade indicado na inscrição.",
    "Função no projeto": "Papel ou responsabilidade da pessoa no projeto.",
    "Escolaridade": "Nível de escolaridade declarado na inscrição.",
    "Dedicação ao projeto": "Grau de dedicação ao projeto declarado na inscrição.",
    "Total e percentagem": "Inscrições da linha e a sua percentagem sobre todas as inscrições válidas de Startup.",
    "Resultado": "Indicador medido no questionário de seguimento.",
    "Resultado / respostas válidas": "Número que reportou o resultado, total de respostas válidas e percentagem para essa pergunta.",
    "Respostas": "Respostas analisadas nesse grupo e percentagem sobre o total de respostas analisadas.",
    "Antes": "Situação profissional declarada para antes da formação.",
    "Agora": "Situação profissional declarada na altura do seguimento.",
    "Percentagem": "Respostas com esta mudança ou permanência, divididas pelas respostas com as duas situações válidas.",
    "Pessoas elegíveis": "Pessoas únicas que terminaram um curso há pelo menos seis meses na data de referência.",
    "Elegíveis que responderam": "Pessoas elegíveis com uma resposta de seguimento associada.",
    "Cobertura": "Elegíveis que responderam, a dividir pelo total de elegíveis.",
    "Situação não identificada": "Grupo em que não foi possível identificar a situação de deficiência.",
    "Satisfação": "Média da satisfação indicada nas avaliações disponíveis, numa escala de 1 a 5.",
    "Estado": "Situação atribuída ao curso a partir dos registos de participação e das datas disponíveis.",
    "Datas de início distintas": "Número de datas de início diferentes registadas para o curso.",
    "Datas de fim distintas": "Número de datas de fim diferentes registadas para o curso.",
    "Primeira data": "Primeira data de início registada para o curso.",
    "Última data": "Última data de fim registada para o curso.",
}
GENDER_COLUMNS = ("Homens", "Mulheres", "Outro / não declarado")
FOLLOWUP_GENDER_COLUMNS = (*GENDER_COLUMNS, "Género não identificado")
OTHER_DECLARED_HELP = "Registos com outro género indicado ou com opção explícita de não declarar."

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


def show_cards(cards: list[Card], columns: int = 4, *, compact: bool = False) -> None:
    items = "".join(
        f'<article class="wardip-kpi-tile" style="--wardip-kpi-color:{color}">'
        f'<div class="wardip-kpi-label">{escape(label)}</div>'
        f'<div class="wardip-kpi-value">{escape(str(value))}</div></article>'
        for label, value, color in cards
    )
    grid_class = "wardip-kpi-grid wardip-kpi-grid--compact" if compact else "wardip-kpi-grid"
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
      .wardip-kpi-grid--compact .wardip-kpi-tile {{min-height: 5.35rem; padding: .7rem .8rem;}}
      .wardip-kpi-grid--compact .wardip-kpi-value {{font-size: clamp(1rem, 1.55vw, 1.45rem);}}
      @media (max-width: 1100px) {{
        .wardip-kpi-grid--compact {{grid-template-columns: repeat(3, minmax(0, 1fr));}}
      }}
      @media (max-width: 820px) {{
        .wardip-kpi-grid {{grid-template-columns: repeat(2, minmax(0, 1fr));}}
      }}
      @media (max-width: 350px) {{
        .wardip-kpi-grid {{grid-template-columns: 1fr;}}
      }}
    </style>
    <div class="{grid_class}" style="--wardip-kpi-columns:{columns}">{items}</div>
    """)


def show_table(
    rows: list[tuple],
    headers: list[str] | tuple[str, ...],
    empty: str = "Sem dados para apresentar.",
    *,
    note: str,
    help_text: dict[str, str] | None = None,
) -> None:
    if not rows:
        st.info(empty)
        return
    descriptions = COLUMN_HELP.copy()
    if "Género não identificado" in headers:
        descriptions["Outro / não declarado"] = OTHER_DECLARED_HELP
    descriptions.update(help_text or {})
    st.dataframe(
        pd.DataFrame(rows, columns=headers),
        hide_index=True,
        width="stretch",
        column_config={
            header: st.column_config.Column(f"{header} ⓘ", help=descriptions[header])
            for header in headers
        },
    )
    definitions = "".join(
        f"<dt>{escape(header)}</dt><dd>{escape(descriptions[header])}</dd>"
        for header in headers
    )
    st.html(f"""
        <aside class="wardip-table-guide" aria-label="Como ler a tabela">
            <span class="wardip-guide-icon" aria-hidden="true">ⓘ</span>
            <div>
                <p><strong>Como ler</strong> {escape(note)}</p>
                <details><summary>Significado das colunas</summary><dl>{definitions}</dl></details>
            </div>
        </aside>
    """)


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
    ], ["Género", "Inscrições válidas", "Conclusões"],
        note="Cada percentagem usa o total da sua coluna. Uma pessoa pode contar em vários cursos.",
        help_text={
            "Inscrições válidas": "Inscrições do grupo e percentagem sobre todas as inscrições válidas.",
            "Conclusões": "Conclusões do grupo e percentagem sobre todas as conclusões.",
        })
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
    ], ["Género", "Pessoas únicas inscritas", "Conclusões"],
        note="A primeira percentagem usa todas as pessoas únicas inscritas. A segunda usa todas as conclusões.",
        help_text={
            "Pessoas únicas inscritas": "Pessoas únicas com deficiência confirmada e sua percentagem entre todas as pessoas únicas inscritas.",
            "Conclusões": "Conclusões de pessoas com deficiência confirmada e sua percentagem entre todas as conclusões.",
        })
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
        show_table(
            [(label, number(kpis, key)) for label, key in metrics], ["Indicador", "Total"],
            note="Os totais recebidos no Kobo incluem todos os envios. As linhas de exclusões mostram o que foi retirado na limpeza.",
            help_text={"Total": "Contagem do indicador, na unidade indicada na primeira coluna."},
        )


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
    show_cards([
        ("Conclusões e certificados", fmt_count(completion_total), NAVY),
        ("Pessoas únicas que concluíram", fmt_count(number(kpis, "unique_people_evaluated")), TEAL),
        ("Conclusões em cursos sem nível definido", fmt_count(sum(unknown_courses.values())), ALERT),
        ("Nível com mais conclusões",
         f"{level_label(most.get('level'))} · {fmt_count(number(most, 'finalistas_total'))}" if completion_total else "—", NAVY),
        ("Melhor taxa de conclusão", f"{best} · {pct(level_rates[best])}" if best else "—", BLUE),
        ("Menor taxa de conclusão", f"{lowest} · {pct(level_rates[lowest])}" if lowest else "—", ALERT),
    ], columns=6, compact=True)

    stage_label = st.radio("Ver por nível", ["Conclusões", "Inscrições"], horizontal=True, key="level_stage")
    stage = "finalistas" if stage_label == "Conclusões" else "inscritos"
    base = f"todas as {stage_label.lower()} desse nível"
    gender_help = {
        header: f"{COLUMN_HELP[header]} A percentagem usa {base}."
        for header in GENDER_COLUMNS
    }
    show_table(
        level_breakdown_rows(level_rows, stage), LEVEL_BREAKDOWN_HEADERS,
        note=LEVEL_PERCENT_NOTE,
        help_text={
            **gender_help,
            "Total": f"Número de {stage_label.lower()} de todos os géneros neste nível.",
            "Com deficiência": f"Número com deficiência confirmada e percentagem sobre {base}.",
        },
    )

    st.subheader("Deficiência confirmada por género")
    show_table(
        level_breakdown_rows(level_rows, stage, disability_only=True), LEVEL_DISABILITY_HEADERS,
        note=f"As percentagens usam {base}. O traço indica que não há base para o cálculo.",
        help_text={
            header: f"{COLUMN_HELP[header]} A contagem inclui só deficiência confirmada. A percentagem usa {base}."
            for header in LEVEL_DISABILITY_HEADERS[1:]
        },
    )
    flagged_levels = [
        level_label(row.get("level"))
        for row in level_rows if number(row, "def_finalistas_total") > number(row, "def_inscritos_total")
    ]
    if flagged_levels:
        st.warning("Há mais conclusões do que inscrições com deficiência identificada nos níveis "
                   + ", ".join(flagged_levels) + ".")

    with st.expander("Ver taxas de conclusão por nível"):
        show_table([
            (
                level_label(row.get("level")),
                number(row, "inscritos_total"),
                number(row, "finalistas_total"),
                pct(ratio(number(row, "finalistas_total"), number(row, "inscritos_total"))),
                pct(ratio(number(row, "finalistas_total"), completion_total)),
            )
            for row in level_rows
        ], ["Nível", "Inscrições", "Conclusões", "Taxa de conclusão", "% das conclusões"],
            note="A taxa compara conclusões e inscrições do mesmo nível. A última coluna mostra o peso do nível no total de conclusões.")
        registrations = sum(number(row, "def_inscritos_total") for row in level_rows)
        completions = sum(number(row, "def_finalistas_total") for row in level_rows)
        show_cards([
            ("Pessoas únicas inscritas com deficiência", fmt_count(number(kpis, "special_needs_registered")), PURPLE),
            ("Inscrições de pessoas com deficiência", fmt_count(registrations), PURPLE),
            ("Conclusões de pessoas com deficiência", count_share(completions, completion_total), TEAL),
        ], columns=3)
    if unknown_courses:
        with st.expander("Ver cursos sem nível definido"):
            show_table(
                unknown_courses.most_common(), ["Curso", "Conclusões"],
                note="Inclui os cursos com conclusões que ainda não têm nível atribuído no catálogo.",
            )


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
        ], ["Género", "Inscrições"],
            note="Cada percentagem usa todas as inscrições válidas da atividade Startup.",
            help_text={"Inscrições": "Inscrições da linha e percentagem sobre todas as inscrições válidas de Startup."})
        st.subheader("Deficiência declarada")
        show_table([
            (label, count_share(number(kpis, key), registrations)
             if disability_answers or key == "disability_unknown" else "Sem informação")
            for label, key in (
                ("Com deficiência", "disability_yes"),
                ("Sem deficiência", "disability_no"),
                ("Situação não informada", "disability_unknown"),
            )
        ], ["Situação de deficiência", "Inscrições"],
            note="As percentagens usam todas as inscrições válidas de Startup, incluindo as que ficaram sem resposta sobre deficiência.",
            help_text={"Inscrições": "Inscrições em cada situação e percentagem sobre todas as inscrições válidas de Startup."})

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
                ], note="A percentagem de cada grupo usa todas as inscrições válidas de Startup.",
                    help_text={
                        "Com deficiência": "Inscrições com deficiência declarada. Sem informação indica que ninguém respondeu à pergunta neste grupo.",
                    })


def followup_results(
    outcomes: list[Record], *, group_by_level: bool = False, multiple_choices: bool = False,
) -> None:
    headers = ["Resultado", *FOLLOWUP_GENDER_COLUMNS, "Resultado / respostas válidas"]
    if group_by_level:
        headers.insert(0, "Nível")
    note = "A percentagem usa as respostas válidas à pergunta, dentro do grupo apresentado."
    if multiple_choices:
        note += " Uma pessoa pode ter indicado mais de um resultado."
    elif group_by_level:
        note = "A percentagem usa as respostas válidas à pergunta dentro de cada nível."
    show_table([
        (
            *((level_label(row.get("level")),) if group_by_level else ()),
            OUTCOME_LABELS.get(row.get("code"), row.get("indicator")),
            *(number(row, group) for group in ("homens", "mulheres", "outros", "nao_identificado")),
            outcome_cell(number(row, "positive"), number(row, "valid")),
        )
        for row in outcomes
    ], headers, "Ainda não há resultados para apresentar.", note=note,
        help_text={
            "Homens": "Homens que reportaram este resultado.",
            "Mulheres": "Mulheres que reportaram este resultado.",
            "Outro / não declarado": f"{OTHER_DECLARED_HELP} Conta apenas quem reportou este resultado.",
            "Género não identificado": "Pessoas que reportaram este resultado e cujo género não foi identificado.",
        })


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
            ], ["Género", "Respostas"],
                note="A percentagem usa todas as respostas analisadas. O género é obtido do registo de inscrição associado.",
                help_text={"Género": "Género do registo de inscrição associado à resposta, quando disponível."})
            with st.expander("Situação profissional antes e depois"):
                show_table([
                    (row.get("before"), row.get("current"), *(number(row, key) for key in
                     ("homens", "mulheres", "outros", "nao_identificado", "total")), pct(row.get("percent")))
                    for row in records(data.get("professional_transitions"))
                ], ["Antes", "Agora", *FOLLOWUP_GENDER_COLUMNS, "Total", "Percentagem"],
                    note="Cada linha mostra uma mudança ou permanência. A percentagem usa as respostas com situação válida nos dois momentos.")
            with st.expander("Outros resultados profissionais"):
                followup_results(records(data.get("professional_results")), multiple_choices=True)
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
        ], ["Nível", "Pessoas elegíveis", "Elegíveis que responderam", "Cobertura"],
            note="A cobertura usa o total de elegíveis de cada nível. Uma pessoa pode ser elegível em mais de um nível.")
        if not responses:
            st.info("Ainda não há respostas elegíveis para analisar por nível e género.")
        else:
            st.subheader("Respostas por nível e género")
            show_table([
                (level_label(level), *(number(row, key) for key in ("homens", "mulheres", "outros", "nao_identificado", "total")))
                for level, row in level_rows.items()
            ], ["Nível", *FOLLOWUP_GENDER_COLUMNS, "Total"],
                note="São contadas as respostas ao seguimento pelo nível do curso indicado no questionário.")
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
            ], ["Nível", *FOLLOWUP_GENDER_COLUMNS, "Total"],
                note="Conta as respostas com deficiência confirmada no registo associado, pelo nível do curso indicado.")
            st.subheader("Resultados por situação de deficiência")
            show_table([
                (
                    OUTCOME_LABELS.get(row.get("code"), row.get("indicator")),
                    *(outcome_cell(number(row, f"{group}_positive"), number(row, f"{group}_valid"))
                      for group in ("com", "sem", "unknown")),
                )
                for row in records(data.get("disability_comparison"))
            ], ["Resultado", "Com deficiência", "Sem deficiência", "Situação não identificada"],
                note="Cada percentagem usa as respostas válidas à pergunta dentro da situação de deficiência indicada no cabeçalho.",
                help_text={
                    "Com deficiência": "Resultados de respostas associadas a uma inscrição com deficiência confirmada.",
                    "Sem deficiência": "Resultados de respostas associadas a uma inscrição sem deficiência confirmada.",
                    "Situação não identificada": "Resultados de respostas em que a situação de deficiência não foi identificada no registo.",
                })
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
                ], ["Curso", "Nível", *GENDER_COLUMNS, "Total"],
                    note=(
                        f"A percentagem usa todas as {title.lower()} do mesmo curso, de todos os géneros."
                        if prefix else f"A tabela conta {title.lower()} por curso e género. Uma pessoa pode aparecer em vários cursos."
                    ),
                    help_text={
                        "Total": f"Número com deficiência confirmada e percentagem sobre as {title.lower()} do curso.",
                    } if prefix else None)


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
COURSE_NOTE = "A taxa compara conclusões e inscrições válidas do mesmo curso. A satisfação usa as avaliações disponíveis."


def courses(bundle: Record) -> None:
    st.header("Resumo dos cursos")
    query = st.text_input("Procurar curso pelo nome", key="wardip_course_search").strip().casefold()
    rows = bundle_table(bundle, "course_summary")
    if query:
        rows = [row for row in rows if query in (row.get("course_label") or "").casefold()]
    show_table(course_rows(rows), COURSE_HEADERS, "Nenhum curso encontrado.", note=COURSE_NOTE)


def alerts(bundle: Record) -> None:
    st.header("Cursos em alerta")
    threshold = bundle.get("meta", {}).get("low_enrollment_threshold", 10)
    rows = bundle_table(bundle, "course_summary")
    low = [row for row in rows if row.get("alerta_inscritos") == "ALERTA"]
    dates = [row for row in bundle_table(bundle, "date_diagnostic") if row.get("alerta_datas") == "ALERTA"]
    enrolled_tab, dates_tab = st.tabs(["Poucas inscrições", "Datas a verificar"])
    with enrolled_tab:
        st.subheader(f"{len(low)} cursos com menos de {threshold} inscrições")
        show_table(
            course_rows(low), COURSE_HEADERS, "Não há cursos com este alerta.",
            note=f"O alerta aplica-se a cursos com pelo menos uma inscrição válida e menos de {threshold}.",
        )
    with dates_tab:
        st.subheader(f"{len(dates)} cursos com datas a verificar")
        show_table([
            (row.get("course_label"), number(row, "inicios_distintos"), number(row, "fins_distintos"),
             date_label(row.get("primeira_data")), date_label(row.get("ultima_data")))
            for row in dates
        ], ["Curso", "Datas de início distintas", "Datas de fim distintas", "Primeira data", "Última data"],
        "Não há cursos com este alerta.",
            note="O alerta aparece quando há mais de uma data de início ou de fim nas avaliações do mesmo curso.")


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

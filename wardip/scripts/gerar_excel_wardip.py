from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet


COLORS = {
    "title": "0F4C5C",
    "section": "1D5F73",
    "fill": "EAF4F4",
    "fill_alt": "F7F3E9",
    "border": "D5E0E3",
    "white": "FFFFFF",
    "ink": "16323F",
    "alert": "E76F51",
    "ok": "2A9D8F",
    "warn": "E9C46A",
}

THIN_BORDER = Border(
    left=Side(style="thin", color=COLORS["border"]),
    right=Side(style="thin", color=COLORS["border"]),
    top=Side(style="thin", color=COLORS["border"]),
    bottom=Side(style="thin", color=COLORS["border"]),
)

HEADER_LABELS = {
    "acao_odc": "Acao realizada pela ODC",
    "acao_sistema": "Acao do sistema",
    "age": "Idade",
    "alerta_datas": "Alerta datas",
    "alerta_inscritos": "Alerta inscritos",
    "avaliaram_sem_registo": "Avaliaram sem registo",
    "avg_satisfaction": "Satisfacao media",
    "beneficiaries_unique": "Beneficiarios unicos",
    "birth_date": "Data nascimento",
    "classificacao_sistema": "Classificacao sistema",
    "comentario_odc": "Comentario ODC",
    "comentario_sistema": "Comentario do sistema",
    "confirmacao_odc": "Estado confirmado pela ODC",
    "completed_training": "Concluiu a formacao",
    "course_code": "Codigo curso",
    "course_label": "Curso",
    "course_raw": "Curso bruto",
    "courses": "Cursos",
    "courses_started": "Cursos iniciados",
    "courses_with_registrations": "Cursos com inscritos",
    "duplicados_removidos": "Duplicados removidos",
    "duplicados_identificados": "Quantidade",
    "edicao_assumida": "Edicao assumida",
    "edicao_odc": "Edicao",
    "email": "Email",
    "end_date": "Data fim",
    "estado_dado": "Estado do dado",
    "estado_odc": "Estado",
    "estado_registo": "Estado do sistema",
    "estado_avaliacao": "Estado da avaliacao",
    "evaluation_response_rate": "Percentagem que concluiu",
    "first_start_date": "Data de inicio",
    "finalistas": "Concluintes",
    "finalistas_ligados": "Finalistas ligados",
    "finalistas_sem_registo": "Finalistas sem registo",
    "fins_distintos": "Fins distintos",
    "full_name": "Nome aluno",
    "gender": "Genero",
    "gender_blank": "Genero em branco",
    "homens": "Homens",
    "indicador": "Indicador",
    "inicios_distintos": "Inicios distintos",
    "inscritos_e_avaliaram": "Inscritos e avaliaram",
    "inscritos_sem_avaliar": "Inscritos sem avaliar",
    "last_end_date": "Ultimo fim",
    "last_registration_date": "Ultima inscricao",
    "linked_registration": "Ligado a registo",
    "locality": "Localidade",
    "men": "Homens",
    "men_finalistas": "Homens finalistas",
    "men_registered": "Homens inscritos",
    "metric": "Indicador",
    "modalidades": "Modalidades",
    "modality": "Modalidade",
    "mulheres": "Mulheres",
    "necessidades_especiais": "Necessidades especiais",
    "note": "Nota",
    "numero_alunos_inscritos": "Numero alunos inscritos",
    "other_gender": "Outro genero",
    "outro_nao_declarado": "Outro / nao declarado",
    "participant_code": "Codigo participante",
    "phone": "Telefone",
    "polo_code": "Codigo polo",
    "polo_label": "Polo",
    "polo_raw": "Polo bruto",
    "por_resolver": "Por resolver",
    "percentagem_homens": "% homens",
    "percentagem_mulheres": "% mulheres",
    "percentagem_outro": "% outro",
    "percentagem_inscritos": "% dos inscritos",
    "percentagem_finalistas": "% dos finalistas",
    "primeira_data": "Primeira data",
    "program_code": "Codigo programa",
    "program_label": "Programa",
    "program_raw": "Programa bruto",
    "qa_reason": "Motivo",
    "qa_status": "Estado QA",
    "recommend": "Recomenda",
    "recommend_yes": "Recomenda (sim)",
    "registration_date": "Data inscricao",
    "registrations_clean": "Inscritos",
    "resolution_method": "Metodo resolucao",
    "response_rate": "Percentagem que concluiu",
    "satisfaction_avg": "Satisfacao media",
    "satisfaction_score": "Avaliacao geral",
    "sexo": "Sexo",
    "source_version": "Fonte",
    "start_date": "Data inicio",
    "status_formacao": "Estado do curso",
    "submission_id": "ID submissao",
    "submission_id_eval": "ID submissao avaliacao",
    "submission_id_reg": "ID submissao registo",
    "submission_time": "Hora submissao",
    "tipo_base": "Tipo base",
    "topic": "Tema",
    "total": "Total",
    "ultima_data": "Ultima data",
    "unresolved_registrations": "Registos por resolver",
    "value": "Valor",
    "valor_geral": "Valor geral",
    "women": "Mulheres",
    "women_finalistas": "Mulheres finalistas",
    "women_registered": "Mulheres inscritas",
}

DATE_COLUMNS = {
    "birth_date",
    "end_date",
    "first_registration_date",
    "first_start_date",
    "last_end_date",
    "last_registration_date",
    "primeira_data",
    "registration_date",
    "start_date",
    "ultima_data",
}
PERCENT_COLUMNS = {"response_rate", "percentagem", "percentagem_homens", "percentagem_mulheres", "percentagem_outro", "percentagem_inscritos", "percentagem_finalistas"}
DECIMAL_COLUMNS = {"avg_satisfaction", "satisfaction_avg", "satisfaction_score"}
INTEGER_COLUMNS = {
    "age",
    "beneficiaries_unique",
    "courses",
    "courses_started",
    "courses_with_registrations",
    "datas_reportadas",
    "duplicados_removidos",
    "edicao_assumida",
    "evaluations_linked",
    "evaluations_unique",
    "evaluations_without_registration",
    "finalistas",
    "finalistas_ligados",
    "finalistas_sem_registo",
    "gender_blank",
    "homens",
    "inicios_distintos",
    "inscritos_e_avaliaram",
    "inscritos_sem_avaliar",
    "linhas_brutas",
    "men",
    "men_finalistas",
    "men_registered",
    "other_gender",
    "por_resolver",
    "registrations_clean",
    "total",
    "unresolved_registrations",
    "value",
    "women",
    "women_finalistas",
    "women_registered",
    "avaliaram_sem_registo",
}


def normalize_header(column: str) -> str:
    return HEADER_LABELS.get(column, column)


def payload_records(payload: dict[str, object]) -> list[dict[str, object]]:
    columns = payload["columns"]
    return [dict(zip(columns, row)) for row in payload["rows"]]


def select_columns(payload: dict[str, object], columns: list[str], predicate=None) -> dict[str, object]:
    records = payload_records(payload)
    if predicate is not None:
        records = [record for record in records if predicate(record)]
    return {"columns": columns, "rows": [[record.get(column) for column in columns] for record in records]}


def fit_columns(ws: Worksheet, extra: dict[str, int] | None = None) -> None:
    extra = extra or {}
    for idx, column_cells in enumerate(ws.columns, start=1):
        letter = get_column_letter(idx)
        header = str(column_cells[0].value or "")
        max_len = len(header)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            if "\n" in value:
                value = max(value.splitlines(), key=len)
            max_len = max(max_len, len(value))
        width = min(max(max_len + 2, 10), 50)
        ws.column_dimensions[letter].width = max(width, extra.get(letter, 0))


def save_workbook_checked(wb: Workbook, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(output_path)
        return output_path
    except PermissionError as exc:
        dated_path = output_path.with_name(
            f"{output_path.stem}_{datetime.now().strftime('%Y-%m-%d_%H%M%S')}{output_path.suffix}"
        )
        try:
            wb.save(dated_path)
            return dated_path
        except PermissionError:
            raise PermissionError(
                f"Nao foi possivel gravar '{output_path.name}' nem criar uma copia com data. Feche o ficheiro no Excel ou no OneDrive e tente novamente."
            ) from exc


def merge_and_style(
    ws: Worksheet,
    cell_range: str,
    value: str,
    fill: str,
    font_size: int = 12,
    bold: bool = True,
    wrap: bool = False,
) -> None:
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = value
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(color=COLORS["white"] if fill != COLORS["fill_alt"] else COLORS["ink"], bold=bold, size=font_size)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=wrap)
    for row in ws[cell_range]:
        for member in row:
            member.border = THIN_BORDER


def write_table(
    ws: Worksheet,
    start_row: int,
    start_col: int,
    payload: dict[str, object],
    wrap_columns: Iterable[str] | None = None,
) -> tuple[int, int]:
    wrap_columns = set(wrap_columns or [])
    columns = payload["columns"]
    rows = payload["rows"]

    for col_offset, column in enumerate(columns):
        cell = ws.cell(row=start_row, column=start_col + col_offset, value=normalize_header(column))
        cell.fill = PatternFill("solid", fgColor=COLORS["section"])
        cell.font = Font(color=COLORS["white"], bold=True, size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for row_offset, row in enumerate(rows, start=1):
        for col_offset, value in enumerate(row):
            column_name = columns[col_offset]
            cell = ws.cell(row=start_row + row_offset, column=start_col + col_offset, value=coerce_value(column_name, value))
            cell.font = Font(color=COLORS["ink"], size=10)
            cell.alignment = Alignment(
                horizontal="left",
                vertical="center",
                wrap_text=column_name in wrap_columns,
            )
            cell.border = THIN_BORDER
            apply_number_format(cell, column_name)
            if column_name in {"alerta_inscritos", "alerta_datas"}:
                style_alert_cell(cell, value)
            if column_name == "status_formacao":
                style_status_cell(cell, value)
            if column_name == "acao_sistema":
                style_system_action_cell(cell, value)
            if column_name == "estado_odc":
                style_course_control_cell(cell, value)

    if rows:
        end_col = start_col + len(columns) - 1
        end_row = start_row + len(rows)
        ws.auto_filter.ref = f"{get_column_letter(start_col)}{start_row}:{get_column_letter(end_col)}{end_row}"
    return start_row + len(rows), start_col + len(columns) - 1


def apply_number_format(cell, column_name: str) -> None:
    if column_name in DATE_COLUMNS and isinstance(cell.value, datetime):
        cell.number_format = "yyyy-mm-dd"
    elif column_name in PERCENT_COLUMNS and isinstance(cell.value, (int, float)):
        cell.number_format = "0.0%"
    elif column_name in DECIMAL_COLUMNS and isinstance(cell.value, (int, float)):
        cell.number_format = "0.00"
    elif column_name in INTEGER_COLUMNS and isinstance(cell.value, (int, float)):
        cell.number_format = "#,##0"


def coerce_value(column_name: str, value: object) -> object:
    if value is None or value == "":
        return None if column_name in INTEGER_COLUMNS | PERCENT_COLUMNS | DECIMAL_COLUMNS else ""
    if isinstance(value, bool):
        return "Sim" if value else "Nao"
    if column_name in DATE_COLUMNS and isinstance(value, str):
        try:
            return datetime.strptime(value, "%Y-%m-%d")
        except ValueError:
            return value
    if column_name in INTEGER_COLUMNS:
        try:
            return int(value)
        except Exception:
            return value
    if column_name in PERCENT_COLUMNS | DECIMAL_COLUMNS:
        try:
            return float(value)
        except Exception:
            return value
    return value


def style_alert_cell(cell, value: object) -> None:
    if value == "ALERTA":
        cell.fill = PatternFill("solid", fgColor=COLORS["alert"])
        cell.font = Font(color=COLORS["white"], bold=True)
    elif value == "OK":
        cell.fill = PatternFill("solid", fgColor=COLORS["ok"])
        cell.font = Font(color=COLORS["white"], bold=True)
    elif value == "Sem inscricoes":
        cell.fill = PatternFill("solid", fgColor=COLORS["warn"])
        cell.font = Font(color=COLORS["ink"], bold=True)


def style_status_cell(cell, value: object) -> None:
    if value == "Em curso":
        cell.fill = PatternFill("solid", fgColor="D8F3DC")
    elif value == "Realizada":
        cell.fill = PatternFill("solid", fgColor="E9F5FF")
    elif value == "Inscricoes sem evidencia de inicio":
        cell.fill = PatternFill("solid", fgColor="FFF3BF")


def style_system_action_cell(cell, value: object) -> None:
    if value in {"ODC confirmar turma", "Pedir avaliacao ao aluno"} or str(value).startswith("Avaliacao errada sera apagada"):
        cell.fill = PatternFill("solid", fgColor=COLORS["alert"])
        cell.font = Font(color=COLORS["white"], bold=True, size=10)
    elif value == "Apagar automaticamente":
        cell.fill = PatternFill("solid", fgColor=COLORS["warn"])
        cell.font = Font(color=COLORS["ink"], bold=True, size=10)


def style_course_control_cell(cell, value: object) -> None:
    if value == "Nao iniciou":
        cell.fill = PatternFill("solid", fgColor=COLORS["alert"])
        cell.font = Font(color=COLORS["white"], bold=True, size=10)
    elif value == "Iniciou":
        cell.fill = PatternFill("solid", fgColor=COLORS["warn"])
        cell.font = Font(color=COLORS["ink"], bold=True, size=10)
    elif value == "Em curso":
        cell.fill = PatternFill("solid", fgColor=COLORS["ok"])
        cell.font = Font(color=COLORS["white"], bold=True, size=10)
    elif value == "Realizada":
        cell.fill = PatternFill("solid", fgColor="4D96FF")
        cell.font = Font(color=COLORS["white"], bold=True, size=10)


def add_list_validation(ws: Worksheet, cell_range: str, values: list[str], prompt_title: str, prompt: str) -> None:
    joined = ",".join(values)
    validation = DataValidation(type="list", formula1=f'"{joined}"', allow_blank=True)
    validation.promptTitle = prompt_title
    validation.prompt = prompt
    validation.errorTitle = "Valor invalido"
    validation.error = f"Escolha uma destas opcoes: {', '.join(values)}"
    validation.showInputMessage = True
    validation.showErrorMessage = True
    ws.add_data_validation(validation)
    validation.add(cell_range)


def add_course_status_formatting(ws: Worksheet, start_row: int, end_row: int, col_letter: str = "B") -> None:
    if end_row < start_row:
        return
    target = f"{col_letter}{start_row}:{col_letter}{end_row}"
    rules = [
        ("Nao iniciou", COLORS["alert"], COLORS["white"]),
        ("Iniciou", COLORS["warn"], COLORS["ink"]),
        ("Em curso", COLORS["ok"], COLORS["white"]),
        ("Realizada", "4D96FF", COLORS["white"]),
    ]
    for value, fill_color, font_color in rules:
        ws.conditional_formatting.add(
            target,
            FormulaRule(
                formula=[f'${col_letter}{start_row}="{value}"'],
                fill=PatternFill("solid", fgColor=fill_color),
                font=Font(color=font_color, bold=True, size=10),
            ),
        )


def write_kpi_card(ws: Worksheet, title_range: str, value_range: str, title: str, value: object, fmt: str = "number", fill: str = "EAF4F4") -> None:
    merge_and_style(ws, title_range, title, fill=fill, font_size=10)
    merge_and_style(ws, value_range, format_kpi(value, fmt), fill=fill, font_size=20)
    title_cell = ws[title_range.split(":")[0]]
    title_cell.font = Font(color=COLORS["ink"], bold=True, size=10)
    start_cell = ws[value_range.split(":")[0]]
    start_cell.alignment = Alignment(horizontal="center", vertical="center")
    start_cell.font = Font(color=COLORS["title"], bold=True, size=20)


def format_kpi(value: object, kind: str) -> str:
    if value in (None, ""):
        return "-"
    if kind == "percent":
        return f"{float(value) * 100:.1f}%"
    if kind == "decimal":
        return f"{float(value):.2f}"
    try:
        return f"{int(value):,}".replace(",", " ")
    except Exception:
        return str(value)


def count_with_percent(count: object, total: object) -> str:
    count_value = int(count or 0)
    total_value = int(total or 0)
    percent = count_value / total_value if total_value else 0
    return f"{count_value} ({percent:.1%})"


def gender_percentage_payload(bundle: dict[str, object]) -> dict[str, object]:
    kpis = bundle["kpis"]
    registered_total = int(kpis.get("registrations_clean") or 0)
    finalists_total = int(kpis.get("finalistas_total") or 0)
    men_registered = int(kpis.get("men_registered") or 0)
    women_registered = int(kpis.get("women_registered") or 0)
    men_finalists = int(kpis.get("men_finalistas") or 0)
    women_finalists = int(kpis.get("women_finalistas") or 0)
    return {
        "columns": ["indicador", "homens", "percentagem_homens", "mulheres", "percentagem_mulheres", "outro_nao_declarado", "percentagem_outro", "total"],
        "rows": [
            ["Inscritos", men_registered, men_registered / registered_total if registered_total else 0, women_registered, women_registered / registered_total if registered_total else 0, registered_total - men_registered - women_registered, (registered_total - men_registered - women_registered) / registered_total if registered_total else 0, registered_total],
            ["Finalistas", men_finalists, men_finalists / finalists_total if finalists_total else 0, women_finalists, women_finalists / finalists_total if finalists_total else 0, finalists_total - men_finalists - women_finalists, (finalists_total - men_finalists - women_finalists) / finalists_total if finalists_total else 0, finalists_total],
        ],
    }


def disability_percentage_payload(bundle: dict[str, object]) -> dict[str, object]:
    kpis = bundle["kpis"]
    registered_total = int(kpis.get("registrations_clean") or 0)
    finalists_total = int(kpis.get("finalistas_total") or 0)
    rows = []
    groups = [
        ("Homens", "special_needs_men", "special_needs_men_finalistas"),
        ("Mulheres", "special_needs_women", "special_needs_women_finalistas"),
        ("Outro / nao declarado", "special_needs_other_gender", "special_needs_other_gender_finalistas"),
        ("Total", "special_needs_registered", "special_needs_finalistas"),
    ]
    for label, registered_key, finalist_key in groups:
        registered = int(kpis.get(registered_key) or 0)
        finalists = int(kpis.get(finalist_key) or 0)
        rows.append([label, registered, registered / registered_total if registered_total else 0, finalists, finalists / finalists_total if finalists_total else 0])
    return {
        "columns": ["sexo", "inscritos", "percentagem_inscritos", "finalistas", "percentagem_finalistas"],
        "rows": rows,
    }


def short_status(value: str) -> str:
    return "Sem inicio" if value == "Inscricoes sem evidencia de inicio" else value


def truncate_sheet_name(name: str, used: set[str]) -> str:
    cleaned = "".join(ch for ch in name if ch.isalnum() or ch in " _()-").strip() or "Curso"
    cleaned = " ".join(cleaned.split())
    base = cleaned[:31]
    candidate = base
    counter = 2
    while candidate in used:
        suffix = f" {counter}"
        candidate = f"{base[:31-len(suffix)]}{suffix}"
        counter += 1
    used.add(candidate)
    return candidate


def find_record(payload: dict[str, object], key: str, value: object) -> dict[str, object]:
    for record in payload_records(payload):
        if record.get(key) == value:
            return record
    return {}


def build_filomena_payload(bundle: dict[str, object]) -> dict[str, object]:
    kpis = bundle["kpis"]
    reg_gender = find_record(bundle["tables"]["gender_summary"], "indicador", "Inscritos limpos")
    fin_gender = find_record(bundle["tables"]["gender_summary"], "indicador", "Finalistas (avaliaram)")
    rows = [
        ["Cursos previstos / disponibilizados", kpis.get("courses_in_catalog", ""), "", "", "", "Sem dado", "Proxy", "Usa o catalogo do formulario de registo v2 como proxy."],
        ["Cursos ja iniciados / realizados", kpis.get("courses_started", ""), "", "", "", "Sem dado", "Calculado", "Inferido a partir das datas e do status das formacoes observadas."],
        ["Inscritos limpos", kpis.get("registrations_clean", ""), reg_gender.get("homens", ""), reg_gender.get("mulheres", ""), reg_gender.get("outro_genero", ""), kpis.get("special_needs_registered", 0), "Calculado", bundle["meta"]["coverage_note"]],
        ["Inscricoes duplicadas excluidas", kpis.get("registration_duplicates", 0), "", "", "", "Sem dado", "Controlo", "Nao entram nos indicadores nem nas analises."],
        ["Finalistas (avaliaram)", kpis.get("finalistas_total", ""), fin_gender.get("homens", ""), fin_gender.get("mulheres", ""), fin_gender.get("outro_genero", ""), kpis.get("special_needs_finalistas", 0), "Calculado", "Regra aplicada: quem avaliou foi tratado como concluinte/finalista."],
        ["Pessoas unicas que avaliaram", kpis.get("unique_people_evaluated", ""), "", "", "", kpis.get("special_needs_people_evaluated", 0), "Diagnostico", "Uma pessoa pode concluir mais de um curso."],
        ["Avaliacoes validas com curso", kpis.get("evaluations_valid_with_course", ""), "", "", "", "Sem dado", "Diagnostico", "Antes da deduplicacao final."],
        ["Avaliacoes duplicadas excluidas", kpis.get("evaluation_duplicates", 0), "", "", "", "Sem dado", "Controlo", "Nao entram nos indicadores nem nas analises."],
        ["Certificados emitidos / devidos", kpis.get("finalistas_total", ""), fin_gender.get("homens", ""), fin_gender.get("mulheres", ""), fin_gender.get("outro_genero", ""), kpis.get("special_needs_finalistas", 0), "Calculado", "Regra WARDIP: quem terminou o curso e preencheu a avaliacao recebe certificado."],
        ["Taxa de resposta da avaliacao", kpis.get("evaluation_response_rate", ""), "", "", "", "Sem dado", "Calculado", f"{kpis.get('finalistas_total', '')} finalistas / {kpis.get('registrations_clean', '')} inscritos."],
        ["Satisfacao media", kpis.get("avg_satisfaction", ""), "", "", "", "Sem dado", "Calculado", "Media da avaliacao geral informada pelos finalistas."],
        ["Impacto no mercado de trabalho", "Sem dado", "", "", "", "Sem dado", "Lacuna", "Os formularios atuais nao capturam promocao, emprego ou autoemprego."],
        ["Pessoas com necessidades especiais", kpis.get("special_needs_registered", 0), kpis.get("special_needs_men", 0), kpis.get("special_needs_women", 0), kpis.get("special_needs_other_gender", 0), kpis.get("special_needs_registered", 0), "Calculado", "Campo recolhido na nova versao do formulario de registo."],
    ]
    return {
        "columns": ["indicador", "valor_geral", "homens", "mulheres", "outro_genero", "necessidades_especiais", "estado_dado", "note"],
        "rows": rows,
    }


def build_dashboard_workbook(bundle: dict[str, object], output_path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False

    merge_and_style(ws, "A1:N2", "WARDIP - Resumo das Formações", COLORS["title"], font_size=18)
    merge_and_style(
        ws,
        "A3:N3",
        f"DADOS ATUALIZADOS EM {bundle['meta']['analysis_date']}  |  Este painel usa os dados limpos e validados.",
        COLORS["fill_alt"],
        font_size=10,
        bold=False,
        wrap=True,
    )
    write_kpi_card(ws, "A5:C5", "A6:C8", "Inscrições válidas", bundle["kpis"]["registrations_clean"], fill=COLORS["fill"])
    write_kpi_card(ws, "D5:F5", "D6:F8", "Conclusões e certificados", bundle["kpis"]["finalistas_total"], fill=COLORS["fill"])
    write_kpi_card(ws, "G5:I5", "G6:I8", "Percentagem que concluiu", bundle["kpis"]["evaluation_response_rate"], fmt="percent", fill=COLORS["fill"])
    write_kpi_card(ws, "J5:L5", "J6:L8", "Satisfação média (0 a 5)", bundle["kpis"]["avg_satisfaction"], fmt="decimal", fill=COLORS["fill"])
    write_kpi_card(ws, "A10:C10", "A11:C13", "Homens inscritos", count_with_percent(bundle["kpis"]["men_registered"], bundle["kpis"]["registrations_clean"]), fill=COLORS["fill_alt"])
    write_kpi_card(ws, "D10:F10", "D11:F13", "Mulheres inscritas", count_with_percent(bundle["kpis"]["women_registered"], bundle["kpis"]["registrations_clean"]), fill=COLORS["fill_alt"])
    write_kpi_card(ws, "G10:I10", "G11:I13", "Cursos que ja iniciaram", bundle["kpis"]["courses_started"], fill=COLORS["fill_alt"])
    write_kpi_card(ws, "J10:L10", "J11:L13", "Cursos que precisam de atenção", bundle["kpis"]["courses_with_alert"], fill=COLORS["fill_alt"])
    merge_and_style(
        ws,
        "A15:N16",
        "REGRA WARDIP: quem terminou o curso e preencheu a avaliação recebe certificado. Veja abaixo os cursos que precisam de atenção.",
        COLORS["warn"],
        font_size=10,
        bold=False,
        wrap=True,
    )

    merge_and_style(ws, "A18:H18", "Participantes por género - número e percentagem", COLORS["title"])
    write_table(ws, 19, 1, gender_percentage_payload(bundle))
    merge_and_style(ws, "I18:M18", "Deficiência confirmada no formulário novo", "7A5195")
    write_table(ws, 19, 9, disability_percentage_payload(bundle))
    low_payload = select_columns(
        bundle["tables"]["low_courses"],
        ["course_label", "polo_label", "registrations_clean", "status_formacao", "alerta_inscritos"],
    )
    for row in low_payload["rows"]:
        row[3] = short_status(row[3])
    merge_and_style(ws, "A24:E24", "ATENÇÃO: cursos com menos de 10 inscritos", COLORS["alert"])
    write_table(ws, 25, 1, low_payload, wrap_columns=["course_label", "status_formacao"])
    date_alert_payload = select_columns(
        bundle["tables"]["date_diagnostic"],
        ["course_label", "polo_label", "inicios_distintos", "fins_distintos", "alerta_datas"],
        predicate=lambda r: r.get("alerta_datas") == "ALERTA",
    )
    merge_and_style(ws, "H24:L24", "ATENÇÃO: cursos com datas diferentes", COLORS["alert"])
    write_table(ws, 25, 8, date_alert_payload, wrap_columns=["course_label"])

    merge_and_style(ws, "A40:H40", "Todos os Indicadores da Dona Filomena", COLORS["title"])
    write_table(ws, 41, 1, build_filomena_payload(bundle), wrap_columns=["indicador", "note"])
    fit_columns(ws)
    ws.sheet_properties.tabColor = COLORS["ok"]
    ws.sheet_view.zoomScale = 85
    ws.freeze_panes = "A5"

    courses = wb.create_sheet("Cursos")
    courses.sheet_view.showGridLines = False
    course_summary = select_columns(
        bundle["tables"]["course_summary"],
        ["course_label", "program_label", "polo_label", "registrations_clean", "finalistas", "response_rate", "satisfaction_avg", "status_formacao", "alerta_inscritos"],
        predicate=lambda r: int(r.get("registrations_clean") or 0) > 0 or int(r.get("finalistas") or 0) > 0,
    )
    merge_and_style(courses, "A1:I1", "Resumo Simplificado por Curso", COLORS["title"])
    write_table(courses, 2, 1, course_summary, wrap_columns=["course_label", "program_label", "status_formacao"])
    courses.freeze_panes = "A3"
    fit_columns(courses)
    courses.sheet_properties.tabColor = COLORS["section"]

    dates = wb.create_sheet("Diagnostico_Datas")
    dates.sheet_view.showGridLines = False
    merge_and_style(dates, "A1:K1", "Diagnostico de Datas nas Avaliacoes", COLORS["title"])
    write_table(dates, 2, 1, bundle["tables"]["date_diagnostic"], wrap_columns=["course_label", "program_label", "modalidades"])
    dates.freeze_panes = "A3"
    fit_columns(dates)

    summary = wb.create_sheet("Polos_Programas")
    summary.sheet_view.showGridLines = False
    merge_and_style(summary, "A1:G1", "Resumo por Polo", COLORS["title"])
    write_table(summary, 2, 1, bundle["tables"]["polo_summary"])
    merge_and_style(summary, "A10:G10", "Resumo por Programa", COLORS["title"])
    write_table(summary, 11, 1, bundle["tables"]["program_summary"], wrap_columns=["program_label"])
    merge_and_style(summary, "J1:L1", "Resumo por Modalidade", COLORS["title"])
    write_table(summary, 2, 10, bundle["tables"]["modality_summary"])
    merge_and_style(summary, "J10:K10", "Status dos Cursos", COLORS["title"])
    write_table(summary, 11, 10, bundle["tables"]["status_summary"])
    merge_and_style(summary, "N1:O1", "Top Cursos", COLORS["title"])
    write_table(summary, 2, 14, bundle["tables"]["top_courses"], wrap_columns=["course_label"])
    fit_columns(summary)

    diag = wb.create_sheet("Diagnostico_Fontes")
    diag.sheet_view.showGridLines = False
    merge_and_style(diag, "A1:I1", "Contributo de Cada Base", COLORS["title"])
    write_table(diag, 2, 1, bundle["tables"]["source_summary"], wrap_columns=["tipo_base"])
    merge_and_style(diag, "A12:F12", "Resumo por Genero", COLORS["title"])
    write_table(diag, 13, 1, bundle["tables"]["gender_summary"])
    fit_columns(diag)

    reg = wb.create_sheet("Registos_Limpos")
    reg.sheet_view.showGridLines = False
    merge_and_style(reg, "A1:T1", "Registos Limpos", COLORS["title"])
    write_table(reg, 2, 1, bundle["tables"]["registrations_clean"], wrap_columns=["full_name", "course_label", "program_label"])
    reg.freeze_panes = "A3"
    fit_columns(reg)

    eval_ws = wb.create_sheet("Avaliacoes_Limpas")
    eval_ws.sheet_view.showGridLines = False
    merge_and_style(eval_ws, "A1:U1", "Avaliacoes Limpas", COLORS["title"])
    write_table(eval_ws, 2, 1, bundle["tables"]["evaluations_clean"], wrap_columns=["full_name", "course_label", "program_label"])
    eval_ws.freeze_panes = "A3"
    fit_columns(eval_ws)

    audit = wb.create_sheet("Auditoria")
    audit.sheet_view.showGridLines = False
    merge_and_style(audit, "A1:C1", "Resumo de Qualidade", COLORS["title"])
    write_table(audit, 2, 1, bundle["tables"]["audit_metrics"], wrap_columns=["note"])
    reg_start = 2 + len(bundle["tables"]["audit_metrics"]["rows"]) + 3
    merge_and_style(audit, f"A{reg_start}:N{reg_start}", "Registos com Problemas", COLORS["title"])
    write_table(audit, reg_start + 1, 1, bundle["tables"]["registration_issues"], wrap_columns=["full_name", "qa_reason", "course_label"])
    eval_start = reg_start + 1 + len(bundle["tables"]["registration_issues"]["rows"]) + 3
    merge_and_style(audit, f"A{eval_start}:K{eval_start}", "Avaliacoes com Problemas", COLORS["title"])
    write_table(audit, eval_start + 1, 1, bundle["tables"]["evaluation_issues"], wrap_columns=["full_name", "qa_reason", "course_label"])
    fit_columns(audit)

    notes = wb.create_sheet("Notas")
    notes.sheet_view.showGridLines = False
    merge_and_style(notes, "A1:H2", "Notas de Leitura do Dashboard", COLORS["title"], font_size=16)
    merge_and_style(notes, "A4:H5", bundle["meta"]["scope_note"], COLORS["fill_alt"], font_size=10, bold=False, wrap=True)
    merge_and_style(notes, "A8:B8", "Assuncoes e Lacunas", COLORS["title"])
    write_table(notes, 9, 1, bundle["tables"]["notes_table"], wrap_columns=["topic", "note"])
    merge_and_style(notes, "A18:B18", "Fontes Kobo", COLORS["title"])
    source_payload = {"columns": ["topic", "note"], "rows": [["Registo v2", bundle["meta"]["source_urls"][0]], ["Avaliacao v2", bundle["meta"]["source_urls"][1]]]}
    write_table(notes, 19, 1, source_payload, wrap_columns=["note"])
    fit_columns(notes)

    # A Dona Filomena ve apenas as duas folhas necessarias. As restantes ficam
    # disponiveis para auditoria, mas ocultas para nao complicar a utilizacao.
    for technical_sheet in (dates, summary, diag, reg, eval_ws, audit, notes):
        technical_sheet.sheet_state = "hidden"
    wb.active = 0

    return save_workbook_checked(wb, output_path)


def canonical_person_key(record: dict[str, object]) -> str:
    email = str(record.get("email") or "").strip().lower()
    if email:
        return f"email:{email}"
    name = str(record.get("full_name") or "").strip().lower()
    return f"name:{name}" if name else ""


def build_course_state(course_label: str, reg_payload: dict[str, object], eval_payload: dict[str, object]) -> dict[str, object]:
    reg_records = [r for r in payload_records(reg_payload) if r.get("course_label") == course_label]
    eval_records = [r for r in payload_records(eval_payload) if r.get("course_label") == course_label]
    reg_rows = sorted([[r.get("full_name", ""), r.get("course_label", course_label), r.get("email", "")] for r in reg_records], key=lambda x: str(x[0]))
    eval_rows = sorted([[r.get("full_name", ""), r.get("course_label", course_label), r.get("email", "")] for r in eval_records], key=lambda x: str(x[0]))

    people: dict[str, dict[str, object]] = {}
    for record in reg_records + eval_records:
        key = canonical_person_key(record)
        if not key:
            continue
        people.setdefault(key, {"full_name": record.get("full_name", ""), "course_label": course_label, "email": record.get("email", ""), "has_registration": False, "has_evaluation": False})
        if record in reg_records:
            people[key]["has_registration"] = True
        if record in eval_records:
            people[key]["has_evaluation"] = True
        if not people[key]["full_name"]:
            people[key]["full_name"] = record.get("full_name", "")
        if not people[key]["email"]:
            people[key]["email"] = record.get("email", "")

    rows = []
    for record in people.values():
        status = "Inscrito e avaliou"
        classificacao = "Valido"
        if record["has_registration"] and not record["has_evaluation"]:
            status = "Inscrito sem avaliar"
        elif not record["has_registration"] and record["has_evaluation"]:
            status = "Avaliou curso diferente"
            classificacao = "Apagamento automatico"
        rows.append([record["full_name"], record["course_label"], record["email"], status, classificacao])
    status_order = {"Avaliou curso diferente": 1, "Inscrito sem avaliar": 2, "Inscrito e avaliou": 3}
    rows.sort(key=lambda x: (status_order.get(x[3], 99), str(x[0])))
    return {
        "status_payload": {"columns": ["full_name", "course_label", "email", "estado_registo", "classificacao_sistema"], "rows": rows},
        "counts": {
            "registered": len(reg_rows),
            "evaluated": len(eval_rows),
            "both": sum(1 for row in rows if row[3] == "Inscrito e avaliou"),
            "reg_only": sum(1 for row in rows if row[3] == "Inscrito sem avaliar"),
            "eval_only": sum(1 for row in rows if row[3] == "Avaliou curso diferente"),
        },
    }


def normalize_course_label(record: dict[str, object]) -> str:
    return str(record.get("course_label") or record.get("course_raw") or "").strip()


def build_issue_rows(bundle: dict[str, object]) -> list[list[object]]:
    rows = []
    for record in payload_records(bundle["tables"]["registration_issues"]):
        if record.get("qa_status") in {"dropped_duplicate", "dropped_duplicate_unresolved"}:
            rows.append([record.get("full_name", ""), normalize_course_label(record), record.get("email", ""), "Duplicado no registo", "Duplicado no mesmo curso", "", ""])
        else:
            rows.append([record.get("full_name", ""), normalize_course_label(record), record.get("email", ""), "Registo por rever", "Rever com ODC", "", ""])
    for record in payload_records(bundle["tables"]["evaluation_issues"]):
        if record.get("qa_status") in {"dropped_duplicate_same_start", "dropped_duplicate_same_course"}:
            rows.append([record.get("full_name", ""), normalize_course_label(record), record.get("email", ""), "Duplicado na avaliacao", "Duplicado no mesmo curso", "", ""])
        else:
            rows.append([record.get("full_name", ""), normalize_course_label(record), record.get("email", ""), "Avaliacao por rever", "Rever com ODC", "", ""])
    order = {"Duplicado no mesmo curso": 1, "Rever com ODC": 2, "Valido": 3}
    rows.sort(key=lambda x: (order.get(x[4], 99), str(x[1]), str(x[0])))
    return rows


def build_odc_workbook(bundle: dict[str, object], output_path: Path) -> Path:
    wb = Workbook()
    used_names = set()
    ws = wb.active
    ws.title = "Resumo_Cursos"
    used_names.add(ws.title)
    ws.sheet_view.showGridLines = False

    merge_and_style(ws, "A1:I2", "WARDIP - Ficheiro para Confirmacao ODC", COLORS["title"], font_size=18)
    merge_and_style(
        ws,
        "A3:I4",
        f"Cada planilha de curso traz apenas Nome aluno, Curso e Email, com um estado do registo para orientar a ODC. Esta versao usa a base limpa atual ({bundle['meta']['scope_label']}), mantendo apenas um registo e uma avaliacao por aluno + curso.",
        COLORS["fill_alt"],
        font_size=10,
        bold=False,
        wrap=True,
    )

    reg_payload = bundle["tables"]["registrations_clean"]
    eval_payload = bundle["tables"]["evaluations_clean"]
    course_rows = []
    actionable_rows = []
    for row in bundle["tables"]["course_summary"]["rows"]:
        record = dict(zip(bundle["tables"]["course_summary"]["columns"], row))
        if int(record.get("registrations_clean") or 0) == 0 and int(record.get("finalistas") or 0) == 0:
            continue
        state = build_course_state(record["course_label"], reg_payload, eval_payload)
        course_rows.append([
            record["course_label"],
            record["program_label"],
            record["polo_label"],
            state["counts"]["registered"],
            state["counts"]["evaluated"],
            state["counts"]["both"],
            state["counts"]["reg_only"],
            state["counts"]["eval_only"],
        ])
        for status_row in state["status_payload"]["rows"]:
            if status_row[3] != "Inscrito e avaliou":
                actionable_rows.append(status_row + ["", ""])

    for issue_row in build_issue_rows(bundle):
        actionable_rows.append(issue_row)

    merge_and_style(ws, "A6:H6", "Estado do Registo por Curso", COLORS["title"])
    course_summary_payload = {
        "columns": ["course_label", "program_label", "polo_label", "registrations_clean", "finalistas", "inscritos_e_avaliaram", "inscritos_sem_avaliar", "avaliaram_sem_registo"],
        "rows": course_rows,
    }
    write_table(ws, 7, 1, course_summary_payload, wrap_columns=["course_label", "program_label"])
    fit_columns(ws)

    issues = wb.create_sheet("Estado_Geral_ODC")
    used_names.add(issues.title)
    issues.sheet_view.showGridLines = False
    merge_and_style(issues, "A1:G1", "Alunos com Acao Necessaria", COLORS["title"])
    issue_payload = {
        "columns": ["full_name", "course_label", "email", "estado_registo", "classificacao_sistema", "acao_odc", "comentario_odc"],
        "rows": actionable_rows,
    }
    write_table(issues, 2, 1, issue_payload, wrap_columns=["full_name", "course_label", "estado_registo", "classificacao_sistema", "comentario_odc"])
    fit_columns(issues)

    duplicates = wb.create_sheet("Duplicados_Apagar")
    used_names.add(duplicates.title)
    duplicates.sheet_view.showGridLines = False
    merge_and_style(duplicates, "A1:E1", "Duplicados Claros para Apagar", COLORS["title"])
    duplicate_rows = [row[:5] for row in actionable_rows if row[4] == "Duplicado no mesmo curso"]
    duplicate_payload = {
        "columns": ["full_name", "course_label", "email", "estado_registo", "classificacao_sistema"],
        "rows": duplicate_rows,
    }
    write_table(duplicates, 2, 1, duplicate_payload, wrap_columns=["full_name", "course_label", "estado_registo", "classificacao_sistema"])
    fit_columns(duplicates)

    for row in bundle["tables"]["course_summary"]["rows"]:
        record = dict(zip(bundle["tables"]["course_summary"]["columns"], row))
        if int(record.get("registrations_clean") or 0) == 0 and int(record.get("finalistas") or 0) == 0:
            continue
        title = truncate_sheet_name(record["course_label"], used_names)
        sheet = wb.create_sheet(title)
        sheet.sheet_view.showGridLines = False
        merge_and_style(sheet, "A1:K2", record["course_label"], COLORS["title"], font_size=16)
        state = build_course_state(record["course_label"], reg_payload, eval_payload)
        merge_and_style(sheet, "A4:D4", "Resumo do Curso", COLORS["title"])
        summary_payload = {
            "columns": ["note", "value"],
            "rows": [
                ["Programa", record["program_label"]],
                ["Polo", record["polo_label"]],
                ["Inscritos", state["counts"]["registered"]],
                ["Avaliaram", state["counts"]["evaluated"]],
                ["Inscrito e avaliou", state["counts"]["both"]],
                ["Inscrito sem avaliar", state["counts"]["reg_only"]],
                ["Avaliou curso diferente", state["counts"]["eval_only"]],
                ["Observacao", "A avaliação feita num curso onde o aluno não está inscrito é apagada automaticamente. A ODC deve pedir a avaliação dos cursos corretos."],
            ],
        }
        write_table(sheet, 5, 1, summary_payload, wrap_columns=["note", "value"])
        merge_and_style(sheet, "A15:E15", "Estado do Registo", COLORS["title"])
        write_table(sheet, 16, 1, state["status_payload"], wrap_columns=["full_name", "course_label", "estado_registo", "classificacao_sistema"])
        fit_columns(sheet)

    return save_workbook_checked(wb, output_path)


def build_odc_workbook_simples(
    course_payload: dict[str, object],
    student_payload: dict[str, object],
    roster_payload: dict[str, object],
    output_path: Path,
    analysis_date: str,
    scope_note: str,
) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "1_Controle_Cursos_ODC"
    ws.sheet_view.showGridLines = False

    merge_and_style(ws, "A1:F2", "WARDIP - Resumo dos Cursos", COLORS["title"], font_size=16)
    merge_and_style(
        ws,
        "A3:F4",
        f"Atualizado em {analysis_date}. A ODC deve confirmar o estado atual das turmas, contactar os alunos indicados e registar as acoes realizadas. A ODC nao altera diretamente os dados no Kobo. O ficheiro preenchido pode ser guardado como historico; nao atualiza automaticamente o sistema. {scope_note}",
        COLORS["fill_alt"],
        font_size=10,
        bold=False,
        wrap=True,
    )
    merge_and_style(ws, "A6:F6", "Cursos com Inscricoes", COLORS["title"])
    course_columns = course_payload["columns"]
    label_idx = course_columns.index("course_label")
    count_idx = course_columns.index("numero_alunos_inscritos")
    status_idx = course_columns.index("estado_odc")
    edition_idx = course_columns.index("edicao_odc")
    course_view = {
        "columns": ["course_label", "numero_alunos_inscritos", "estado_odc", "edicao_odc"],
        "rows": [[row[label_idx], row[count_idx], row[status_idx], row[edition_idx]] for row in course_payload["rows"]],
    }
    courses_last_row, _ = write_table(ws, 7, 1, course_view)
    student_columns_for_counts = student_payload["columns"]
    student_state_idx = student_columns_for_counts.index("estado_registo")
    duplicate_reg_count = sum(1 for row in student_payload["rows"] if row[student_state_idx] == "Duplicado no registo")
    duplicate_eval_count = sum(1 for row in student_payload["rows"] if row[student_state_idx] == "Duplicado na avaliacao")
    duplicate_summary = {
        "columns": ["tipo_base", "duplicados_identificados"],
        "rows": [
            ["Inscricoes duplicadas", duplicate_reg_count],
            ["Avaliacoes duplicadas", duplicate_eval_count],
            ["Total de duplicados", duplicate_reg_count + duplicate_eval_count],
        ],
    }
    write_table(ws, 7, 5, duplicate_summary)
    ws["E11"] = "Nota: os duplicados nao entram nos indicadores nem nas analises."
    ws["E11"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("E11:F12")
    if courses_last_row >= 8:
        add_list_validation(ws, f"C8:C{courses_last_row}", ["Nao iniciou", "Iniciou", "Em curso", "Realizada"], "Estado da turma", "Escolha o estado atual confirmado pela ODC.")
        add_course_status_formatting(ws, 8, courses_last_row, "C")
    ws.freeze_panes = "A8"
    fit_columns(ws)

    # Retirar casos ja validos da vista da ODC. Permanecem apenas os casos que
    # precisam de acompanhamento, os automaticos e as decisoes anteriores.
    columns = student_payload["columns"]
    class_idx = columns.index("classificacao_sistema")
    confirmation_idx = columns.index("confirmacao_odc")
    action_idx = columns.index("acao_odc")
    visible_rows = [
        row for row in student_payload["rows"]
        if row[class_idx] != "Valido" or row[confirmation_idx] or row[action_idx]
    ]
    # Manter os campos de confirmacao e acao para a ODC registar o seguimento.
    # Os identificadores tecnicos continuam fora da vista.
    student_payload = {"columns": columns[:10], "rows": [row[:10] for row in visible_rows]}

    students = wb.create_sheet("2_Validacao_Alunos_ODC")
    students.sheet_view.showGridLines = False
    merge_and_style(students, "A1:J2", "WARDIP - PASSO 2: Ações de Seguimento dos Alunos", COLORS["title"], font_size=16)
    merge_and_style(
        students,
        "A3:J4",
        "A ODC deve confirmar o estado, contactar os alunos que precisam de voltar a registar-se ou avaliar e preencher as tres colunas amarelas com o seguimento realizado. Os duplicados sao apenas informativos: Dona Filomena apaga-os no painel. O ficheiro preenchido fica como historico e nao atualiza automaticamente o Kobo.",
        COLORS["fill_alt"],
        font_size=10,
        bold=False,
        wrap=True,
    )
    merge_and_style(students, "A6:J6", "Seguimento de Registos e Avaliacoes", COLORS["title"])
    students_last_row, _ = write_table(
        students,
        7,
        1,
        student_payload,
        wrap_columns=["course_label", "estado_registo", "acao_sistema", "comentario_sistema", "comentario_odc"],
    )
    students.freeze_panes = "A8"
    fit_columns(students)
    students.column_dimensions["G"].width = 65
    for editable_col in ("H", "I", "J"):
        students[f"{editable_col}7"].fill = PatternFill("solid", fgColor=COLORS["warn"])
        students[f"{editable_col}7"].font = Font(color=COLORS["ink"], bold=True, size=10)
        for row_number in range(8, students_last_row + 1):
            students[f"{editable_col}{row_number}"].fill = PatternFill("solid", fgColor=COLORS["warn"])
    if students_last_row >= 8:
        add_list_validation(students, f"H8:H{students_last_row}", ["Confirmado", "Contactado", "Pendente", "Nao localizado"], "Seguimento ODC", "Registe o estado do seguimento deste aluno.")
    for row_number in range(8, students_last_row + 1):
        students.row_dimensions[row_number].height = 42
    for hidden_column in (
        "classificacao_sistema",
        "comentario_sistema",
        "course_code",
        "submission_id_reg",
        "submission_id_eval",
        "decision_key",
        "person_course_key",
        "reference_type",
        "reference_value",
    ):
        if hidden_column in student_payload["columns"]:
            idx = student_payload["columns"].index(hidden_column) + 1
            students.column_dimensions[get_column_letter(idx)].hidden = True

    roster = wb.create_sheet("3_Alunos_por_Curso")
    roster.sheet_view.showGridLines = False
    merge_and_style(roster, "A1:E2", "WARDIP - Alunos Inscritos por Curso", COLORS["title"], font_size=16)
    merge_and_style(
        roster, "A3:E4",
        "Lista completa das inscricoes validas, organizada por curso. Cada linha corresponde a um aluno inscrito num curso e indica se ja fez uma avaliacao valida desse mesmo curso. Os duplicados e as avaliacoes de cursos errados nao entram nesta lista.",
        COLORS["fill_alt"], font_size=10, bold=False, wrap=True,
    )
    merge_and_style(roster, "A6:E6", "Lista Completa de Alunos", COLORS["title"])
    roster_last_row, _ = write_table(
        roster, 7, 1, roster_payload,
        wrap_columns=["course_label", "full_name", "email"],
    )
    roster.freeze_panes = "A8"
    fit_columns(roster)
    roster.column_dimensions["A"].width = 48
    roster.column_dimensions["B"].width = 34
    roster.column_dimensions["C"].width = 34
    roster.column_dimensions["D"].width = 20
    roster.column_dimensions["E"].width = 21
    if roster_last_row >= 8:
        green_fill = PatternFill("solid", fgColor="D9EAD3")
        orange_fill = PatternFill("solid", fgColor="FCE5CD")
        for row_number in range(8, roster_last_row + 1):
            roster.row_dimensions[row_number].height = 28
            status_cell = roster[f"E{row_number}"]
            status_cell.font = Font(color=COLORS["ink"], bold=True, size=10)
            status_cell.fill = green_fill if status_cell.value == "Fez avaliacao" else orange_fill

    ws.sheet_properties.tabColor = COLORS["ok"]
    students.sheet_properties.tabColor = COLORS["warn"]
    roster.sheet_properties.tabColor = COLORS["section"]
    wb.active = 0

    return save_workbook_checked(wb, output_path)

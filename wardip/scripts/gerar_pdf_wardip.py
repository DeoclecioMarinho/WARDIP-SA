from __future__ import annotations

import argparse
import json
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

from competencias_digitais import aggregate_by_course, totals
from course_levels import course_level
from seguimento_wardip import analyse_followup
from analise_niveis import aggregate_levels
from startup_wardip import STARTUP_RAW_NAME, analyse_startup

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
except ModuleNotFoundError:
    requirements_path = Path(__file__).resolve().parents[1] / "requirements.txt"
    installation = subprocess.run(
        [sys.executable, "-m", "pip", "install", "-r", str(requirements_path)],
        text=True,
        capture_output=True,
    )
    if installation.returncode != 0:
        detail = (installation.stderr or installation.stdout or "Erro desconhecido").strip().splitlines()[-1]
        print(f"Nao foi possivel instalar o componente PDF automaticamente. Confirme a ligacao a Internet e instale as dependencias de requirements.txt. Detalhe: {detail}")
        raise SystemExit(1)
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


ROOT = Path(__file__).resolve().parents[1]
OPERATIONAL_DIR = ROOT / "data" / "operacional"
OUTPUT_DIR = ROOT / "outputs" / "entregaveis"
REG_PATH = OPERATIONAL_DIR / "reg_operacional.xlsx"
EVAL_PATH = OPERATIONAL_DIR / "eval_operacional.xlsx"
LOGO_PATH = ROOT / "assets" / "wardip-logo-transparent-300.png"
FOLLOWUP_PATH = ROOT / "data" / "raw_kobo" / "followup_v1.xlsx"
STARTUP_PATH = ROOT / "data" / "raw_kobo" / STARTUP_RAW_NAME

NAVY = colors.HexColor("#0F4C5C")
TEAL = colors.HexColor("#2A9D8F")
LIGHT_TEAL = colors.HexColor("#E8F4F6")
LIGHT_GREY = colors.HexColor("#F3F7F8")
MID_GREY = colors.HexColor("#617780")
ORANGE = colors.HexColor("#E76F51")


def parse_date(value: str, label: str) -> pd.Timestamp:
    parsed = pd.to_datetime(value, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        raise ValueError(f"{label} invalida. Use DD/MM/AAAA.")
    return pd.Timestamp(parsed).normalize()


def date_series(df: pd.DataFrame, column: str) -> pd.Series:
    if column not in df.columns:
        raise ValueError(f"A base operacional nao contem a coluna obrigatoria: {column}")
    return pd.to_datetime(df[column], errors="coerce", format="mixed", utc=True).dt.tz_convert(None).dt.normalize()


def text(value: object, fallback: str = "") -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return fallback
    return str(value).strip()


def percentage(count: int, total: int) -> str:
    return f"{(count / total):.1%}" if total else "0.0%"


def followup_fraction(positive: object, valid: object) -> str:
    count, total = int(positive or 0), int(valid or 0)
    return f"{count}/{total} ({percentage(count, total)})" if total else "-"


def positive_flag(series: pd.Series) -> pd.Series:
    return series.fillna(False).map(
        lambda value: value is True or str(value).strip().lower() in {"true", "1", "sim", "yes"}
    )


def person_key(row: pd.Series) -> str:
    email = text(row.get("email")).lower()
    if email:
        return f"email:{email}"
    phone = "".join(character for character in text(row.get("phone")) if character.isdigit())
    if phone:
        return f"phone:{phone}"
    return f"name:{text(row.get('full_name')).lower()}"


def read_operational_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    if not REG_PATH.exists() or not EVAL_PATH.exists():
        raise FileNotFoundError("Ainda nao existem dados operacionais. Primeiro clique em ATUALIZAR DADOS.")
    return pd.read_excel(REG_PATH), pd.read_excel(EVAL_PATH)


def filter_period(
    start_date: pd.Timestamp,
    end_date: pd.Timestamp,
    *,
    operational_data: tuple[pd.DataFrame, pd.DataFrame] | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    if start_date > end_date:
        raise ValueError("A data inicial nao pode ser posterior a data final.")
    registrations, evaluations = read_operational_data() if operational_data is None else operational_data
    # O dashboard geral usa as submissoes atuais do Kobo. Para que um periodo
    # completo termine com os mesmos totais, o PDF filtra pelo momento em que
    # cada resposta entrou no Kobo, e nao por datas declaradas no formulario.
    registration_dates = date_series(registrations, "submission_time")
    evaluation_dates = date_series(evaluations, "submission_time")
    registrations = registrations.loc[registration_dates.between(start_date, end_date, inclusive="both")].copy()
    evaluations = evaluations.loc[evaluation_dates.between(start_date, end_date, inclusive="both")].copy()
    return registrations, evaluations


def load_kobo_period(path: Path, start_date: pd.Timestamp, end_date: pd.Timestamp) -> list[dict[str, object]]:
    if not path.exists():
        return []
    frame = pd.read_excel(path)
    if frame.empty:
        return []
    column = "_submission_time" if "_submission_time" in frame.columns else "submission_time"
    dates = date_series(frame, column)
    return frame.loc[dates.between(start_date, end_date, inclusive="both")].to_dict("records")


def load_followup_period(start_date: pd.Timestamp, end_date: pd.Timestamp) -> list[dict[str, object]]:
    return load_kobo_period(FOLLOWUP_PATH, start_date, end_date)


def refresh_from_kobo() -> dict[str, object]:
    """Atualiza as bases locais diretamente do Kobo antes de gerar o PDF."""
    import fluxo_odc_wardip as fluxo

    return fluxo.update_dashboard_file(
        analysis_date=pd.Timestamp.today().normalize(),
        threshold=fluxo.gestor.DEFAULT_LOW_ENROLLMENT_THRESHOLD,
        delete_wrong_courses=False,
    )


def course_summary(registrations: pd.DataFrame, evaluations: pd.DataFrame) -> pd.DataFrame:
    group_cols = ["polo_label", "program_label", "course_label"]
    for frame in (registrations, evaluations):
        for column in group_cols:
            if column not in frame.columns:
                frame[column] = ""

    if registrations.empty:
        reg_summary = pd.DataFrame(columns=group_cols + ["inscritos", "beneficiarios"])
    else:
        reg_work = registrations.copy()
        reg_work["person_key_report"] = reg_work.apply(person_key, axis=1)
        reg_summary = reg_work.groupby(group_cols, dropna=False).agg(
            inscritos=("course_label", "size"),
            beneficiarios=("person_key_report", "nunique"),
        ).reset_index()

    if evaluations.empty:
        eval_summary = pd.DataFrame(columns=group_cols + ["finalistas", "satisfacao_media", "recomendariam", "inicios_distintos", "fins_distintos"])
    else:
        eval_work = evaluations.copy()
        eval_work["satisfaction_score"] = pd.to_numeric(eval_work.get("satisfaction_score"), errors="coerce")
        eval_work["recommend_yes"] = eval_work.get("recommend", pd.Series(index=eval_work.index, dtype=object)).fillna("").astype(str).str.lower().eq("sim").astype(int)
        eval_summary = eval_work.groupby(group_cols, dropna=False).agg(
            finalistas=("course_label", "size"),
            satisfacao_media=("satisfaction_score", "mean"),
            recomendariam=("recommend_yes", "sum"),
            inicios_distintos=("start_date", lambda values: values.dropna().astype(str).nunique()),
            fins_distintos=("end_date", lambda values: values.dropna().astype(str).nunique()),
        ).reset_index()

    summary = reg_summary.merge(eval_summary, on=group_cols, how="outer")
    for column in ["inscritos", "beneficiarios", "finalistas", "recomendariam", "inicios_distintos", "fins_distintos"]:
        summary[column] = pd.to_numeric(summary[column], errors="coerce").fillna(0).astype(int)
    summary["satisfacao_media"] = pd.to_numeric(summary["satisfacao_media"], errors="coerce")
    return summary.sort_values(["polo_label", "program_label", "course_label"], na_position="last").reset_index(drop=True)


def paragraph(value: object, style: ParagraphStyle) -> Paragraph:
    safe = text(value).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return Paragraph(safe, style)


def payload_records(payload: object) -> list[dict[str, object]]:
    """Converte um payload {columns, rows} numa lista, tolerando payload vazio."""
    if not isinstance(payload, dict):
        return []
    columns = list(payload.get("columns") or [])
    if not columns:
        return []
    return [dict(zip(columns, row)) for row in (payload.get("rows") or [])]


def prepare_report(
    output_path: Path, title: str, start_date: pd.Timestamp, end_date: pd.Timestamp
):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="WardipTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=20, leading=24, textColor=NAVY, alignment=TA_LEFT, spaceAfter=3 * mm))
    styles.add(ParagraphStyle(name="WardipSubtitle", parent=styles["Normal"], fontName="Helvetica", fontSize=10, leading=14, textColor=MID_GREY, spaceAfter=5 * mm))
    styles.add(ParagraphStyle(name="WardipSection", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=NAVY, spaceBefore=4 * mm, spaceAfter=3 * mm))
    styles.add(ParagraphStyle(name="WardipSmall", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10, textColor=colors.HexColor("#263D46")))
    styles.add(ParagraphStyle(name="WardipCardValue", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=18, leading=21, textColor=NAVY))
    styles.add(ParagraphStyle(name="WardipCardValueSmall", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=14, leading=16, textColor=NAVY))
    styles.add(ParagraphStyle(name="WardipCell", parent=styles["Normal"], fontName="Helvetica", fontSize=7.2, leading=9, textColor=colors.HexColor("#17313B")))
    styles.add(ParagraphStyle(name="WardipTinyCell", parent=styles["Normal"], fontName="Helvetica", fontSize=6.4, leading=7.4, textColor=colors.HexColor("#17313B")))
    styles.add(ParagraphStyle(name="WardipHeaderCell", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=7.2, leading=9, textColor=colors.white, alignment=TA_CENTER))

    doc = SimpleDocTemplate(
        str(output_path), pagesize=landscape(A4), rightMargin=14 * mm, leftMargin=14 * mm,
        topMargin=14 * mm, bottomMargin=14 * mm, title=title, author="WARDIP",
    )
    logo = (
        Image(str(LOGO_PATH), width=35 * mm, height=18 * mm, kind="proportional")
        if LOGO_PATH.exists() else Paragraph("WARDIP", styles["WardipTitle"])
    )
    header = Table([[logo, paragraph(title, styles["WardipTitle"])]], colWidths=[45 * mm, 210 * mm])
    header.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, -1), 1.5, TEAL),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4 * mm),
    ]))
    period = f"Período: {start_date:%d/%m/%Y} a {end_date:%d/%m/%Y}"
    return doc, styles, [header, Spacer(1, 4 * mm), Paragraph(period, styles["WardipSubtitle"])]


def report_footer(canvas, document) -> None:
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#B9C9CE"))
    canvas.line(14 * mm, 10 * mm, landscape(A4)[0] - 14 * mm, 10 * mm)
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(MID_GREY)
    canvas.drawString(14 * mm, 6 * mm, f"Gerado em {datetime.now():%d/%m/%Y %H:%M}")
    canvas.drawRightString(landscape(A4)[0] - 14 * mm, 6 * mm, f"Página {document.page}")
    canvas.restoreState()


def add_startup_section(
    story: list,
    styles,
    analysis: dict[str, object] | None,
) -> None:
    story.extend([
        Paragraph("Resumo das inscrições", styles["WardipSection"]),
        Paragraph(
            "Inscrições selecionadas pela data de envio ao Kobo. Conta-se uma inscrição por pessoa, projeto e edição quando a identificação está disponível. "
            "A presença e a conclusão ficam por confirmar.",
            styles["WardipSubtitle"],
        ),
    ])
    if analysis is None:
        story.append(Paragraph("Atualize os dados para consultar o formulário de Startup.", styles["WardipSubtitle"]))
        return

    kpis = analysis["kpis"]
    total = kpis["registrations"]
    summary_cards = []
    for label, value in [
        ("Inscrições válidas", total),
        ("Projetos identificados", kpis["projects"]),
        ("Submissões recebidas", kpis["submissions_raw"]),
        ("Duplicados excluídos", kpis["duplicates_removed"]),
    ]:
        summary_cards.append([
            paragraph(label, styles["WardipSmall"]),
            paragraph(value, styles["WardipCardValue"]),
        ])
    summary_table = Table(list(zip(*summary_cards)), colWidths=[63.5 * mm] * 4)
    summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_TEAL),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#B9D5DB")),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D2E5E8")),
        ("LEFTPADDING", (0, 0), (-1, -1), 3 * mm),
        ("TOPPADDING", (0, 0), (-1, -1), 2 * mm),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
    ]))
    story.extend([summary_table, Spacer(1, 4 * mm)])
    if not total:
        story.append(Paragraph("Ainda não há inscrições de Startup no período selecionado.", styles["WardipSubtitle"]))
        return

    breakdown_table_style = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [LIGHT_GREY, colors.white]),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.7 * mm),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1.7 * mm),
    ])
    summary_rows = [[paragraph(label, styles["WardipHeaderCell"]) for label in (
        "Perfil dos inscritos", "Inscrições", "% das inscrições",
    )]]
    for label, key in [
        ("Homens", "men"), ("Mulheres", "women"), ("Outro / não declarado", "other"),
        ("Género não identificado", "gender_unknown"),
        ("Com deficiência declarada", "disability_yes"), ("Sem deficiência declarada", "disability_no"),
        ("Situação de deficiência não indicada", "disability_unknown"),
    ]:
        unknown_disability = key in {"disability_yes", "disability_no"} and kpis["disability_unknown"] == total
        summary_rows.append([
            paragraph(label, styles["WardipCell"]),
            "Sem informação" if unknown_disability else str(kpis[key]),
            "-" if unknown_disability else percentage(kpis[key], total),
        ])
    profile_table = Table(summary_rows, colWidths=[150 * mm, 52 * mm, 52 * mm], repeatRows=1)
    profile_table.setStyle(breakdown_table_style)
    story.append(profile_table)

    for breakdown in analysis["breakdowns"]:
        if not breakdown["rows"]:
            continue
        table_rows = [[paragraph(label, styles["WardipHeaderCell"]) for label in (
            breakdown["label"], "Inscrições (% do total)", "Homens", "Mulheres", "Outro / não declarado",
            "Género não identificado", "Com deficiência",
        )]]
        for row in breakdown["rows"]:
            disability = "Sem informação" if row["disability_unknown"] == row["total"] else str(row["disability_yes"])
            table_rows.append([
                paragraph(row["label"], styles["WardipCell"]),
                f"{row['total']} ({percentage(row['total'], total)})",
                *(str(row[key]) for key in ("men", "women", "other", "gender_unknown")),
                disability,
            ])
        breakdown_table = Table(
            table_rows, colWidths=[77 * mm, 40 * mm, 24 * mm, 24 * mm, 24 * mm, 34 * mm, 31 * mm], repeatRows=1,
        )
        breakdown_table.setStyle(breakdown_table_style)
        story.extend([Spacer(1, 4 * mm), breakdown_table])


def build_startup_pdf(start_date: pd.Timestamp, end_date: pd.Timestamp, output_path: Path) -> dict[str, object]:
    if start_date > end_date:
        raise ValueError("A data inicial não pode ser posterior à data final.")
    analysis = None
    if STARTUP_PATH.exists():
        analysis = analyse_startup(load_kobo_period(STARTUP_PATH, start_date, end_date))
    doc, styles, story = prepare_report(output_path, "Startup / WARDIP - Registo de participantes", start_date, end_date)
    add_startup_section(story, styles, analysis)
    doc.build(story, onFirstPage=report_footer, onLaterPages=report_footer)

    kpis = analysis["kpis"] if analysis else {}
    return {
        "relatorio_pdf": str(output_path), "data_inicial": start_date.strftime("%Y-%m-%d"),
        "data_final": end_date.strftime("%Y-%m-%d"), "inscricoes": kpis.get("registrations"),
        "projetos": kpis.get("projects"),
    }


def build_pdf(start_date: pd.Timestamp, end_date: pd.Timestamp, output_path: Path) -> dict[str, object]:
    registration_history, evaluation_history = read_operational_data()
    registrations, evaluations = filter_period(
        start_date, end_date, operational_data=(registration_history, evaluation_history)
    )
    courses = course_summary(registrations, evaluations)
    digital_rows = aggregate_by_course(registrations.to_dict("records"), evaluations.to_dict("records"))
    digital_totals = totals(digital_rows)
    followup_records = load_followup_period(start_date, end_date)
    course_labels = {}
    for frame in (registration_history, evaluations):
        if {"course_code", "course_label"}.issubset(frame.columns):
            course_labels.update(dict(frame[["course_code", "course_label"]].dropna().drop_duplicates().itertuples(index=False, name=None)))
    evaluations_to_end = evaluation_history.loc[date_series(evaluation_history, "submission_time").le(end_date)]
    followup_analysis = analyse_followup(
        followup_records,
        registration_history.to_dict("records"),
        course_labels,
        evaluation_records=evaluations_to_end.to_dict("records"),
        analysis_date=end_date,
    )
    level_rows = aggregate_levels(registrations.to_dict("records"), evaluations.to_dict("records"))

    reg_people = registrations.apply(person_key, axis=1).nunique() if not registrations.empty else 0
    eval_people = evaluations.apply(person_key, axis=1).nunique() if not evaluations.empty else 0
    satisfaction = pd.to_numeric(evaluations.get("satisfaction_score", pd.Series(dtype=float)), errors="coerce").mean()
    satisfaction_text = "Sem dados" if pd.isna(satisfaction) else f"{satisfaction:.2f} / 5"
    courses_active = int(((courses["inscritos"] > 0) | (courses["finalistas"] > 0)).sum()) if not courses.empty else 0
    gender_reg = registrations.get("gender", pd.Series(index=registrations.index, dtype=object)).fillna("").astype(str).str.lower()
    gender_eval = evaluations.get("gender", pd.Series(index=evaluations.index, dtype=object)).fillna("").astype(str).str.lower()
    men_registered = int(gender_reg.isin(["masculino", "homem", "m"]).sum())
    women_registered = int(gender_reg.isin(["feminino", "mulher", "f"]).sum())
    men_finalists = int(gender_eval.isin(["masculino", "homem", "m"]).sum())
    women_finalists = int(gender_eval.isin(["feminino", "mulher", "f"]).sum())
    other_registered = int(len(registrations) - men_registered - women_registered)
    other_finalists = int(len(evaluations) - men_finalists - women_finalists)
    special_reg_mask = positive_flag(registrations.get("special_needs", pd.Series(index=registrations.index, dtype=object)))
    special_eval_mask = positive_flag(evaluations.get("special_needs", pd.Series(index=evaluations.index, dtype=object)))
    special_reg_gender = gender_reg.loc[special_reg_mask]
    special_eval_gender = gender_eval.loc[special_eval_mask]
    special_counts = {
        "Homens": (
            int(special_reg_gender.isin(["masculino", "homem", "m"]).sum()),
            int(special_eval_gender.isin(["masculino", "homem", "m"]).sum()),
        ),
        "Mulheres": (
            int(special_reg_gender.isin(["feminino", "mulher", "f"]).sum()),
            int(special_eval_gender.isin(["feminino", "mulher", "f"]).sum()),
        ),
    }
    special_counts["Outro / nao declarado"] = (
        int(special_reg_mask.sum()) - special_counts["Homens"][0] - special_counts["Mulheres"][0],
        int(special_eval_mask.sum()) - special_counts["Homens"][1] - special_counts["Mulheres"][1],
    )
    special_reg_people = registrations.loc[special_reg_mask].apply(person_key, axis=1).nunique() if special_reg_mask.any() else 0
    special_eval_people = evaluations.loc[special_eval_mask].apply(person_key, axis=1).nunique() if special_eval_mask.any() else 0
    low_courses = courses.loc[(courses["inscritos"] > 0) & (courses["inscritos"] < 10)].copy()
    date_alerts = courses.loc[(courses["inicios_distintos"] > 1) | (courses["fins_distintos"] > 1)].copy()
    response_rate = len(evaluations) / len(registrations) if len(registrations) else 0

    doc, styles, story = prepare_report(output_path, "WARDIP - Formações e seguimento", start_date, end_date)

    cards = [
        ("Inscricoes validas", len(registrations)),
        ("Conclusoes e certificados", len(evaluations)),
        ("Percentagem que concluiu", f"{response_rate:.1%}"),
        ("Satisfacao media", satisfaction_text),
        ("Homens inscritos", f"{men_registered} ({percentage(men_registered, len(registrations))})"),
        ("Mulheres inscritas", f"{women_registered} ({percentage(women_registered, len(registrations))})"),
        ("Pessoas unicas com deficiencia", f"{special_reg_people} ({percentage(special_reg_people, reg_people)})"),
        ("Cursos que precisam de atencao", len(low_courses)),
    ]
    card_cells = []
    for label, value in cards:
        cell = Table(
            [[Paragraph(label, styles["WardipSmall"])], [Paragraph(str(value), styles["WardipCardValue"])]],
            colWidths=[57 * mm], rowHeights=[8 * mm, 10 * mm],
        )
        cell.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
        card_cells.append(cell)
    card_rows = [card_cells[:4], card_cells[4:]]
    card_table = Table(card_rows, colWidths=[63.5 * mm] * 4, rowHeights=[21 * mm] * 2)
    card_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_TEAL), ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#B9D5DB")),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D2E5E8")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3 * mm), ("RIGHTPADDING", (0, 0), (-1, -1), 3 * mm),
        ("TOPPADDING", (0, 0), (-1, -1), 2 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
    ]))
    story.extend([Paragraph("Dashboard do periodo", styles["WardipSection"]), card_table, Spacer(1, 4 * mm)])

    gender_data = [
        [paragraph("Participantes por genero", styles["WardipHeaderCell"]), paragraph("Homens", styles["WardipHeaderCell"]), paragraph("Mulheres", styles["WardipHeaderCell"]), paragraph("Outro / nao declarado", styles["WardipHeaderCell"]), paragraph("Total", styles["WardipHeaderCell"])],
        [paragraph("Inscritos", styles["WardipCell"]), f"{men_registered} ({percentage(men_registered, len(registrations))})", f"{women_registered} ({percentage(women_registered, len(registrations))})", f"{other_registered} ({percentage(other_registered, len(registrations))})", str(len(registrations))],
        [paragraph("Finalistas", styles["WardipCell"]), f"{men_finalists} ({percentage(men_finalists, len(evaluations))})", f"{women_finalists} ({percentage(women_finalists, len(evaluations))})", f"{other_finalists} ({percentage(other_finalists, len(evaluations))})", str(len(evaluations))],
    ]
    gender_table = Table(gender_data, colWidths=[60 * mm, 38 * mm, 38 * mm, 55 * mm, 32 * mm])
    gender_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -1), LIGHT_GREY), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
    ]))
    story.extend([gender_table, Spacer(1, 3 * mm)])

    special_data = [[
        paragraph("Participacoes com deficiencia confirmada", styles["WardipHeaderCell"]),
        paragraph("Inscritos", styles["WardipHeaderCell"]),
        paragraph("% dos inscritos", styles["WardipHeaderCell"]),
        paragraph("Finalistas", styles["WardipHeaderCell"]),
        paragraph("% dos finalistas", styles["WardipHeaderCell"]),
    ]]
    for label, (registered_count, finalist_count) in special_counts.items():
        special_data.append([
            paragraph(label, styles["WardipCell"]), str(registered_count), percentage(registered_count, len(registrations)),
            str(finalist_count), percentage(finalist_count, len(evaluations)),
        ])
    special_data.append([
        paragraph("Total", styles["WardipCell"]), str(int(special_reg_mask.sum())), percentage(int(special_reg_mask.sum()), len(registrations)),
        str(int(special_eval_mask.sum())), percentage(int(special_eval_mask.sum()), len(evaluations)),
    ])
    special_table = Table(special_data, colWidths=[70 * mm, 24 * mm, 34 * mm, 24 * mm, 34 * mm])
    special_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A5195")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -2), colors.HexColor("#F5EFF8")), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E9DDF0")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C8B3D3")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.5 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5 * mm),
    ]))
    story.extend([special_table, Spacer(1, 3 * mm)])

    note = (
        "Criterio temporal: inscricoes nas formacoes, avaliacoes e respostas de seguimento sao filtradas pela data de submissao no Kobo. "
        "O dashboard PDF usa a base operacional validada mais recente e nao altera dados no Kobo."
    )
    note_box = Table([[Paragraph(note, styles["WardipSmall"])]], colWidths=[255 * mm])
    note_box.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF7E6")), ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#E4C875")), ("PADDING", (0, 0), (-1, -1), 3 * mm)]))
    story.append(note_box)

    level_final_total = sum(int(row["finalistas_total"]) for row in level_rows)
    level_def_total = sum(int(row.get("def_finalistas_total") or 0) for row in level_rows)
    level_def_men = sum(int(row.get("def_finalistas_homens") or 0) for row in level_rows)
    level_def_women = sum(int(row.get("def_finalistas_mulheres") or 0) for row in level_rows)
    level_def_other = sum(int(row.get("def_finalistas_outros") or 0) for row in level_rows)
    mapped_rows = [row for row in level_rows if str(row["level"]) != "Nao informado"]
    levels_with_registrations = sorted(
        (row for row in level_rows if int(row["inscritos_total"])),
        key=lambda row: int(row["finalistas_total"]) / int(row["inscritos_total"]),
    )
    best_level = levels_with_registrations[-1] if levels_with_registrations else None
    weakest_level = levels_with_registrations[0] if levels_with_registrations else None
    largest_level = max(level_rows, key=lambda row: int(row["finalistas_total"])) if level_final_total else None
    unknown_evaluations = evaluations.loc[evaluations.get("course_code", pd.Series(index=evaluations.index, dtype=object)).map(course_level).eq("Nao informado")].copy()
    unknown_courses = []
    if not unknown_evaluations.empty:
        unknown_courses = [
            (text(code, "Sem codigo"), text(label, text(code, "Sem nome")), int(len(group)))
            for (code, label), group in unknown_evaluations.groupby(["course_code", "course_label"], dropna=False)
        ]

    story.extend([PageBreak(), Paragraph("Niveis dos cursos - resumo e genero", styles["WardipSection"])])
    level_cards_data = [
        ("Conclusoes / certificados", level_final_total),
        ("Pessoas unicas formadas", eval_people),
        ("Nivel com mais conclusoes", f"{largest_level['level']}: {largest_level['finalistas_total']}" if largest_level else "Sem dados"),
        ("Melhor taxa de conclusao", f"{best_level['level']}: {percentage(int(best_level['finalistas_total']), int(best_level['inscritos_total']))}" if best_level else "Sem dados"),
        ("Menor taxa de conclusao", f"{weakest_level['level']}: {percentage(int(weakest_level['finalistas_total']), int(weakest_level['inscritos_total']))}" if weakest_level else "Sem dados"),
        ("Cursos sem nivel definido", f"{len(unknown_courses)} cursos / {len(unknown_evaluations)} conclusoes"),
    ]
    level_card_cells = []
    for label, value in level_cards_data:
        cell = Table([[Paragraph(label, styles["WardipSmall"])], [Paragraph(str(value), styles["WardipCardValueSmall"])]], colWidths=[78 * mm], rowHeights=[8 * mm, 13 * mm])
        cell.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
        level_card_cells.append(cell)
    level_cards_table = Table([level_card_cells[:3], level_card_cells[3:]], colWidths=[85 * mm] * 3, rowHeights=[24 * mm] * 2)
    level_cards_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_TEAL), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B9D5DB")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 3 * mm),
    ]))
    story.extend([level_cards_table, Spacer(1, 4 * mm)])

    level_summary_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
        "Nivel", "Inscricoes", "Conclusoes / certificados", "Taxa de conclusao", "% das conclusoes",
    ]]]
    for row in level_rows:
        registered = int(row["inscritos_total"])
        finalists = int(row["finalistas_total"])
        label = "Sem nivel definido" if str(row["level"]) == "Nao informado" else row["level"]
        if str(row["level"]) == "Nao informado" and unknown_courses:
            label += " - " + "; ".join(item[1] for item in sorted(unknown_courses, key=lambda item: item[2], reverse=True))
        level_summary_data.append([
            paragraph(label, styles["WardipCell"]), str(registered), str(finalists),
            percentage(finalists, registered), percentage(finalists, level_final_total),
        ])
    level_summary_table = Table(level_summary_data, colWidths=[68 * mm, 38 * mm, 54 * mm, 46 * mm, 46 * mm], repeatRows=1)
    level_summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -1), LIGHT_GREY), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.5 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5 * mm),
    ]))
    story.extend([level_summary_table, Spacer(1, 4 * mm), Paragraph("Conclusoes por nivel e genero", styles["WardipSubtitle"])])
    gender_level_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in ["Nivel", "Homens", "Mulheres", "Outros / nao declarado", "Total"]]]
    for row in level_rows:
        finalists = int(row["finalistas_total"])
        label = "Sem nivel definido" if str(row["level"]) == "Nao informado" else row["level"]
        gender_level_data.append([
            paragraph(label, styles["WardipCell"]),
            f"{row['finalistas_homens']} ({percentage(int(row['finalistas_homens']), finalists)})",
            f"{row['finalistas_mulheres']} ({percentage(int(row['finalistas_mulheres']), finalists)})",
            f"{row['finalistas_outros']} ({percentage(int(row['finalistas_outros']), finalists)})", str(finalists),
        ])
    gender_level_table = Table(gender_level_data, colWidths=[68 * mm, 44 * mm, 44 * mm, 56 * mm, 40 * mm], repeatRows=1)
    gender_level_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), TEAL), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -1), LIGHT_TEAL), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.5 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5 * mm),
    ]))
    story.append(gender_level_table)

    story.extend([PageBreak(), Paragraph("Deficiencia por nivel dos cursos", styles["WardipSection"])])
    disability_cards = [
        ("Pessoas unicas inscritas com deficiencia", special_reg_people),
        ("Participacoes em cursos", int(special_reg_mask.sum())),
        ("Pessoas formadas com deficiencia", special_eval_people),
        ("Homens formados", f"{level_def_men} ({percentage(level_def_men, level_def_total)})"),
        ("Mulheres formadas", f"{level_def_women} ({percentage(level_def_women, level_def_total)})"),
        ("Peso nas conclusoes", f"{level_def_total} de {level_final_total} ({percentage(level_def_total, level_final_total)})"),
    ]
    disability_card_cells = []
    for label, value in disability_cards:
        cell = Table([[Paragraph(label, styles["WardipSmall"])], [Paragraph(str(value), styles["WardipCardValue"])]], colWidths=[78 * mm], rowHeights=[7 * mm, 9 * mm])
        cell.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
        disability_card_cells.append(cell)
    disability_cards_table = Table([disability_card_cells[:3], disability_card_cells[3:]], colWidths=[85 * mm] * 3, rowHeights=[20 * mm] * 2)
    disability_cards_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F2EAF7")), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C7B4D3")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 3 * mm),
    ]))
    story.extend([disability_cards_table, Spacer(1, 4 * mm)])
    disability_level_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
        "Nivel", "Inscricoes c/ deficiencia", "Conclusoes c/ deficiencia", "Homens", "Mulheres", "Outros", "% das conclusoes do nivel",
    ]]]
    inconsistency_rows = []
    for row in level_rows:
        finalists = int(row["finalistas_total"])
        registered_disabled = int(row.get("def_inscritos_total") or 0)
        disabled = int(row.get("def_finalistas_total") or 0)
        label = "Sem nivel definido" if str(row["level"]) == "Nao informado" else row["level"]
        disability_level_data.append([
            paragraph(label, styles["WardipCell"]), str(registered_disabled), str(disabled),
            str(row.get("def_finalistas_homens", 0)), str(row.get("def_finalistas_mulheres", 0)),
            str(row.get("def_finalistas_outros", 0)), percentage(disabled, finalists),
        ])
        if disabled > registered_disabled:
            inconsistency_rows.append(f"{label}: {disabled} conclusao(oes) e {registered_disabled} inscricao(oes) com deficiencia identificada")
    disability_level_table = Table(disability_level_data, colWidths=[57 * mm, 43 * mm, 45 * mm, 25 * mm, 25 * mm, 25 * mm, 43 * mm], repeatRows=1)
    disability_level_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A5195")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#F2EAF7")),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C7B4D3")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
    ]))
    story.append(disability_level_table)
    if inconsistency_rows:
        warning = "Verificar correspondencia entre registo e avaliacao - " + "; ".join(inconsistency_rows) + "."
        warning_box = Table([[Paragraph(warning, styles["WardipSmall"])]], colWidths=[255 * mm])
        warning_box.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF0EC")), ("BOX", (0, 0), (-1, -1), 0.5, ORANGE), ("PADDING", (0, 0), (-1, -1), 3 * mm)]))
        story.extend([Spacer(1, 4 * mm), warning_box])

    story.extend([PageBreak(), Paragraph("Cursos de competencias digitais por genero", styles["WardipSection"])])
    story.append(Paragraph(
        f"{len(digital_rows)} curso(s) com dados no periodo | {digital_totals['inscritos_total']} inscritos | "
        f"{digital_totals['finalistas_total']} finalistas",
        styles["WardipSubtitle"],
    ))
    digital_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
        "Curso", "Nivel", "H inscritos", "M inscritas", "Outros", "Total inscritos",
        "H conclusoes", "M conclusoes", "Outros", "Total conclusoes",
    ]]]
    if not digital_rows:
        digital_data.append([paragraph("Nao existem dados de competencias digitais no periodo.", styles["WardipCell"])] + [""] * 9)
    else:
        for row in digital_rows:
            digital_data.append([
                paragraph(row["course_label"], styles["WardipTinyCell"]),
                paragraph(course_level(row.get("course_code")), styles["WardipTinyCell"]),
                str(row["inscritos_homens"]), str(row["inscritos_mulheres"]), str(row["inscritos_outros"]), str(row["inscritos_total"]),
                str(row["finalistas_homens"]), str(row["finalistas_mulheres"]), str(row["finalistas_outros"]), str(row["finalistas_total"]),
            ])
        digital_data.append([
            paragraph("TOTAL", styles["WardipCell"]), "",
            str(digital_totals["inscritos_homens"]), str(digital_totals["inscritos_mulheres"]), str(digital_totals["inscritos_outros"]), str(digital_totals["inscritos_total"]),
            str(digital_totals["finalistas_homens"]), str(digital_totals["finalistas_mulheres"]), str(digital_totals["finalistas_outros"]), str(digital_totals["finalistas_total"]),
        ])
    digital_table = Table(digital_data, colWidths=[63 * mm, 35 * mm, 19 * mm, 19 * mm, 16 * mm, 22 * mm, 20 * mm, 20 * mm, 16 * mm, 24 * mm], repeatRows=1)
    digital_style = [
        ("BACKGROUND", (0, 0), (-1, 0), TEAL), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (1, 1), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("TOPPADDING", (0, 0), (-1, -1), 1.0 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.0 * mm),
    ]
    for row_index in range(1, len(digital_data)):
        digital_style.append(("BACKGROUND", (0, row_index), (-1, row_index), colors.white if row_index % 2 else LIGHT_TEAL))
    if len(digital_data) > 1:
        digital_style.extend([("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9EFEB"))])
    digital_table.setStyle(TableStyle(digital_style))
    story.append(digital_table)

    story.extend([PageBreak(), Paragraph("Pessoas com deficiencia nos cursos digitais por genero", styles["WardipSection"])])
    story.append(Paragraph(
        f"{digital_totals['def_inscritos_total']} inscritos com deficiencia | "
        f"{digital_totals['def_finalistas_total']} conclusoes de pessoas com deficiencia",
        styles["WardipSubtitle"],
    ))
    digital_disability_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
        "Curso", "Nivel", "H inscritos", "M inscritas", "Outros", "Total inscritos",
        "H conclusoes", "M conclusoes", "Outros", "Total conclusoes",
    ]]]
    digital_disability_rows = [row for row in digital_rows if int(row.get("def_inscritos_total") or 0) or int(row.get("def_finalistas_total") or 0)]
    for row in digital_disability_rows:
        digital_disability_data.append([
            paragraph(row["course_label"], styles["WardipCell"]), paragraph(course_level(row.get("course_code")), styles["WardipCell"]),
            str(row["def_inscritos_homens"]), str(row["def_inscritos_mulheres"]), str(row["def_inscritos_outros"]),
            f"{row['def_inscritos_total']} ({percentage(int(row['def_inscritos_total']), int(row['inscritos_total']))})",
            str(row["def_finalistas_homens"]), str(row["def_finalistas_mulheres"]), str(row["def_finalistas_outros"]),
            f"{row['def_finalistas_total']} ({percentage(int(row['def_finalistas_total']), int(row['finalistas_total']))})",
        ])
    digital_disability_data.append([
        paragraph("TOTAL", styles["WardipCell"]), "",
        str(digital_totals["def_inscritos_homens"]), str(digital_totals["def_inscritos_mulheres"]), str(digital_totals["def_inscritos_outros"]),
        f"{digital_totals['def_inscritos_total']} ({percentage(digital_totals['def_inscritos_total'], digital_totals['inscritos_total'])})",
        str(digital_totals["def_finalistas_homens"]), str(digital_totals["def_finalistas_mulheres"]), str(digital_totals["def_finalistas_outros"]),
        f"{digital_totals['def_finalistas_total']} ({percentage(digital_totals['def_finalistas_total'], digital_totals['finalistas_total'])})",
    ])
    digital_disability_table = Table(digital_disability_data, colWidths=[63 * mm, 35 * mm, 19 * mm, 19 * mm, 16 * mm, 22 * mm, 20 * mm, 20 * mm, 16 * mm, 24 * mm], repeatRows=1)
    digital_disability_style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A5195")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (2, 1), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C8B3D3")),
        ("TOPPADDING", (0, 0), (-1, -1), 1.8 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8 * mm),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E9DDF0")),
    ]
    for row_index in range(1, len(digital_disability_data) - 1):
        digital_disability_style.append(("BACKGROUND", (0, row_index), (-1, row_index), colors.white if row_index % 2 else colors.HexColor("#F5EFF8")))
    digital_disability_table.setStyle(TableStyle(digital_disability_style))
    story.append(digital_disability_table)

    story.extend([PageBreak(), Paragraph("Questionario de seguimento - 6 meses apos a formacao", styles["WardipSection"])])
    followup_kpis = dict(followup_analysis.get("kpis") or {})

    def followup_int(*names: str) -> int:
        for name in names:
            if name in followup_kpis and followup_kpis.get(name) not in {None, ""}:
                try:
                    return int(followup_kpis.get(name) or 0)
                except (TypeError, ValueError):
                    pass
        return 0

    followup_total = followup_int("respondents_unique", "unique_responses", "responses")
    followup_matched = followup_int("identity_matched", "matched_to_registration", "gender_matched")
    followup_unmatched = followup_int("identity_unmatched", "unmatched_to_registration", "gender_unmatched")
    duplicate_submissions = followup_int("duplicate_submissions", "duplicates_removed")
    consent_refused = followup_int("consent_refused")
    consent_unconfirmed = followup_int("consent_unconfirmed_excluded")
    followup_coverage = dict(followup_analysis.get("coverage") or {})
    eligibility_cutoff = pd.to_datetime(followup_coverage.get("cutoff_date"), errors="coerce")
    if pd.isna(eligibility_cutoff):
        eligibility_cutoff = end_date - pd.DateOffset(months=6)
    eligible_people = int(followup_coverage.get("eligible_people") or 0)
    coverage_rate = followup_coverage.get("response_rate")
    coverage_cells = []
    for label, value in [
        ("Pessoas elegiveis", eligible_people),
        ("Respostas por pessoa/curso", followup_total),
        ("Taxa de cobertura", f"{float(coverage_rate):.1%}" if coverage_rate is not None else "-"),
        ("Ligados ao registo", followup_matched),
        ("Sem correspondencia", followup_unmatched),
    ]:
        cell = Table([[Paragraph(label, styles["WardipSmall"])], [Paragraph(str(value), styles["WardipCardValue"])]], colWidths=[44 * mm], rowHeights=[7 * mm, 9 * mm])
        cell.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
        coverage_cells.append(cell)
    coverage_table = Table([coverage_cells], colWidths=[51 * mm] * 5, rowHeights=[21 * mm])
    coverage_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_TEAL), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B9D5DB")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 3 * mm),
    ]))
    story.extend([
        Paragraph(
            f"Elegiveis: formacoes terminadas ate {eligibility_cutoff.strftime('%d/%m/%Y')}, segundo as avaliacoes recebidas ate ao fim do periodo. "
            "Genero e deficiencia sao recuperados do formulario de registo.",
            styles["WardipSubtitle"],
        ),
        coverage_table,
        Spacer(1, 4 * mm),
    ])
    if consent_refused:
        story.append(Paragraph(
            f"{consent_refused} submissões excluídas por recusa de consentimento.",
            styles["WardipSubtitle"],
        ))
    if consent_unconfirmed:
        story.append(Paragraph(
            f"{consent_unconfirmed} submissões excluídas por falta de confirmação de consentimento.",
            styles["WardipSubtitle"],
        ))
    if followup_total == 0:
        empty_box = Table([[
            Paragraph(
                "Sem respostas analisáveis no período selecionado.",
                styles["WardipSubtitle"],
            )
        ]], colWidths=[255 * mm])
        empty_box.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF7E6")),
            ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#E4C875")),
            ("PADDING", (0, 0), (-1, -1), 6 * mm),
        ]))
        story.append(empty_box)
    else:
        outcome_specs = [
            ("Aplicou competencias", "used_competencies", "used_competencies_valid"),
            ("Conseguiu novo emprego", "new_job", "new_job_valid"),
            ("Oportunidade relacionada", "related_opportunity", "related_opportunity_valid"),
            ("Novo / aumento de rendimento", "new_income", "new_income_valid"),
            ("Competencias melhoraram", "skills_improved", "skills_improved_valid"),
            ("Formacao contribuiu", "training_contributed", "training_contributed_valid"),
            ("Quer formacao avancada", "wants_advanced", "wants_advanced_valid"),
        ]
        outcome_cells = []
        for label, positive_key, valid_key in outcome_specs:
            positive = followup_int(positive_key)
            valid = followup_int(valid_key)
            result_text = followup_fraction(positive, valid) if valid else "Sem respostas"
            cell = Table(
                [[Paragraph(label, styles["WardipSmall"])], [Paragraph(result_text, styles["WardipCardValueSmall"])]],
                colWidths=[57 * mm], rowHeights=[7 * mm, 9 * mm],
            )
            cell.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
            outcome_cells.append(cell)
        outcome_cells.append("")
        outcome_cards = Table([outcome_cells[:4], outcome_cells[4:]], colWidths=[63.5 * mm] * 4, rowHeights=[20 * mm] * 2)
        outcome_cards.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#E4F5F0")), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 3 * mm),
        ]))
        story.extend([Paragraph("Resultados do seguimento", styles["WardipSubtitle"]), outcome_cards, Spacer(1, 4 * mm)])

        demographic_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
            "Base de respondentes", "Homens", "Mulheres", "Outro / nao declarado", "Genero nao identificado", "Duplicados removidos",
        ]], [
            str(followup_total), str(followup_int("men")), str(followup_int("women")), str(followup_int("other")),
            str(followup_int("gender_unknown", "gender_unmatched")), str(duplicate_submissions),
        ]]
        demographic_table = Table(demographic_data, colWidths=[48 * mm, 35 * mm, 35 * mm, 50 * mm, 48 * mm, 38 * mm])
        demographic_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("BACKGROUND", (0, 1), (-1, 1), LIGHT_GREY), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
            ("ALIGN", (0, 1), (-1, -1), "CENTER"), ("TOPPADDING", (0, 0), (-1, -1), 2 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
        ]))
        story.append(demographic_table)

        level_demographic_rows = payload_records(followup_analysis.get("level_summary"))
        level_result_rows = payload_records(followup_analysis.get("level_results"))
        results_by_level_code = {(text(row.get("level")), text(row.get("code"))): row for row in level_result_rows}
        if level_demographic_rows:
            story.extend([PageBreak(), Paragraph("Seguimento por nivel e genero", styles["WardipSection"])])
            level_followup_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
                "Nivel", "Respondentes", "Homens", "Mulheres", "Outros", "Nao identificado", "Novo emprego", "Aplicou competencias", "Novo rendimento", "Melhorou competencias",
            ]]]
            for counts in level_demographic_rows:
                level = text(counts.get("level"), "Nao informado")
                def result(code: str) -> str:
                    row = results_by_level_code.get((level, code), {})
                    return followup_fraction(row.get("positive"), row.get("valid"))
                level_followup_data.append([
                    paragraph("Sem nivel definido" if level == "Nao informado" else level, styles["WardipCell"]), str(counts.get("total", 0)),
                    str(counts.get("homens", 0)), str(counts.get("mulheres", 0)), str(counts.get("outros", 0)),
                    str(counts.get("nao_identificado", 0)), result("new_job"), result("used_competencies"),
                    result("new_income"), result("skills_improved"),
                ])
            level_followup_table = Table(level_followup_data, colWidths=[36 * mm, 24 * mm, 19 * mm, 19 * mm, 19 * mm, 27 * mm, 30 * mm, 33 * mm, 31 * mm, 33 * mm], repeatRows=1)
            level_followup_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, 1), (-1, -1), LIGHT_GREY), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
                ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 2 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
            ]))
            story.append(level_followup_table)

        disability_total = followup_int("disability_total")
        disability_unknown = followup_int("disability_unknown", "disability_unmatched")
        disability_outcome_rows = payload_records(
            followup_analysis.get("disability_outcomes") or followup_analysis.get("disability_results")
        )
        disability_comparison_rows = payload_records(
            followup_analysis.get("disability_comparison") or followup_analysis.get("comparison_by_disability")
        )
        disability_level_rows = payload_records(followup_analysis.get("disability_by_level"))
        if disability_total or disability_unknown or disability_outcome_rows or disability_comparison_rows:
            story.extend([PageBreak(), Paragraph("Deficiencia no seguimento", styles["WardipSection"])])
            disability_summary = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
                "Com deficiencia", "Homens", "Mulheres", "Outros", "Deficiencia nao identificada",
            ]], [
                followup_fraction(disability_total, max(followup_total - disability_unknown, 0)),
                str(followup_int("disability_men")), str(followup_int("disability_women")),
                str(followup_int("disability_other")), str(disability_unknown),
            ]]
            disability_summary_table = Table(disability_summary, colWidths=[51 * mm] * 5)
            disability_summary_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A5195")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F2EAF7")), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C7B4D3")),
                ("ALIGN", (0, 1), (-1, -1), "CENTER"), ("TOPPADDING", (0, 0), (-1, -1), 2 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * mm),
            ]))
            story.append(disability_summary_table)
            if disability_level_rows:
                story.extend([Spacer(1, 4 * mm), Paragraph("Respondentes com deficiencia por nivel", styles["WardipSubtitle"])])
                level_disability_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
                    "Nivel", "Homens", "Mulheres", "Outros", "Genero nao identificado", "Total",
                ]]]
                for row in disability_level_rows:
                    level = text(row.get("level"), "Nao informado")
                    level_disability_data.append([
                        paragraph("Sem nivel definido" if level == "Nao informado" else level, styles["WardipCell"]),
                        str(row.get("homens", 0)), str(row.get("mulheres", 0)), str(row.get("outros", 0)),
                        str(row.get("nao_identificado", 0)), str(row.get("total", 0)),
                    ])
                level_disability_table = Table(level_disability_data, colWidths=[66 * mm, 34 * mm, 34 * mm, 34 * mm, 52 * mm, 34 * mm], repeatRows=1)
                level_disability_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A5195")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#F2EAF7")), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C7B4D3")),
                    ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]))
                story.append(level_disability_table)
            if disability_outcome_rows:
                story.extend([Spacer(1, 4 * mm), Paragraph("Resultados das pessoas com deficiencia", styles["WardipSubtitle"])])
                keys = ["indicator", "homens", "mulheres", "outros", "nao_identificado", "positive", "valid", "percent"]
                labels = {"indicator": "Indicador", "homens": "Homens", "mulheres": "Mulheres", "outros": "Outros", "nao_identificado": "Genero nao identificado", "positive": "Positivos", "valid": "Respostas validas", "percent": "%"}
                data = [[paragraph(labels[key], styles["WardipHeaderCell"]) for key in keys]]
                for row in disability_outcome_rows:
                    rate = row.get("percent")
                    data.append([
                        paragraph(row.get("indicator"), styles["WardipCell"]),
                        *(str(row.get(key, "")) for key in keys[1:-1]),
                        f"{float(rate):.1%}" if rate is not None else "-",
                    ])
                widths = [72 * mm, 24 * mm, 24 * mm, 24 * mm, 42 * mm, 24 * mm, 32 * mm, 25 * mm]
                disability_outcome_table = Table(data, colWidths=widths, repeatRows=1)
                disability_outcome_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A5195")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#F2EAF7")), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C7B4D3")),
                    ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]))
                story.append(disability_outcome_table)
            if disability_comparison_rows:
                story.extend([Spacer(1, 4 * mm), Paragraph("Comparacao dos resultados", styles["WardipSubtitle"])])
                comparison_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in [
                    "Indicador", "Com deficiencia", "Sem deficiencia", "Situacao nao identificada",
                ]]]
                for row in disability_comparison_rows:
                    comparison_data.append([
                        paragraph(row.get("indicator"), styles["WardipCell"]),
                        followup_fraction(row.get("com_positive"), row.get("com_valid")),
                        followup_fraction(row.get("sem_positive"), row.get("sem_valid")),
                        followup_fraction(row.get("unknown_positive"), row.get("unknown_valid")),
                    ])
                comparison_table = Table(comparison_data, colWidths=[92 * mm, 54 * mm, 54 * mm, 54 * mm], repeatRows=1)
                comparison_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("BACKGROUND", (0, 1), (-1, -1), LIGHT_GREY), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
                    ("ALIGN", (1, 1), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]))
                story.append(comparison_table)

    story.extend([PageBreak(), Paragraph("Cursos que precisam de atencao", styles["WardipSection"])])
    alert_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in ["Curso", "Polo", "Inscritos", "Estado"]]]
    if low_courses.empty:
        alert_data.append([paragraph("Nenhum curso com menos de 10 inscritos no periodo.", styles["WardipCell"]), "", "", ""])
    else:
        for _, row in low_courses.iterrows():
            alert_data.append([paragraph(row["course_label"], styles["WardipCell"]), paragraph(row["polo_label"], styles["WardipCell"]), str(row["inscritos"]), "ATENCAO"])
    alert_table = Table(alert_data, colWidths=[130 * mm, 65 * mm, 25 * mm, 30 * mm], repeatRows=1)
    alert_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), ORANGE), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#FFF0EC")), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D5B0A7")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (2, 1), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.8 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8 * mm),
    ]))
    story.append(alert_table)

    story.extend([PageBreak(), Paragraph("Cursos com datas diferentes", styles["WardipSection"])])
    date_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in ["Curso", "Polo", "Inicios distintos", "Fins distintos"]]]
    if date_alerts.empty:
        date_data.append([paragraph("Nenhum alerta de datas no periodo.", styles["WardipCell"]), "", "", ""])
    else:
        for _, row in date_alerts.iterrows():
            date_data.append([paragraph(row["course_label"], styles["WardipCell"]), paragraph(row["polo_label"], styles["WardipCell"]), str(row["inicios_distintos"]), str(row["fins_distintos"])])
    date_table = Table(date_data, colWidths=[130 * mm, 65 * mm, 28 * mm, 28 * mm], repeatRows=1)
    date_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, -1), LIGHT_GREY), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (2, 1), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.8 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8 * mm),
    ]))
    story.append(date_table)

    story.extend([PageBreak(), Paragraph("Resumo de todos os cursos", styles["WardipSection"])])
    table_data = [[paragraph(label, styles["WardipHeaderCell"]) for label in ["Polo", "Programa", "Curso", "Inscritos", "Pessoas", "Conclusoes", "Satisfacao", "Recomendam"]]]
    if courses.empty:
        table_data.append([paragraph("Nao existem dados no periodo selecionado.", styles["WardipCell"])] + [""] * 7)
    else:
        for _, row in courses.iterrows():
            sat = "-" if pd.isna(row["satisfacao_media"]) else f"{row['satisfacao_media']:.2f}"
            table_data.append([
                paragraph(row["polo_label"], styles["WardipCell"]), paragraph(row["program_label"], styles["WardipCell"]),
                paragraph(row["course_label"], styles["WardipCell"]), str(row["inscritos"]), str(row["beneficiarios"]),
                str(row["finalistas"]), sat, str(row["recomendariam"]),
            ])
    course_table = Table(table_data, colWidths=[27 * mm, 38 * mm, 79 * mm, 18 * mm, 18 * mm, 20 * mm, 20 * mm, 23 * mm], repeatRows=1)
    course_style = [
        ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (3, 1), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B6C8CD")),
        ("TOPPADDING", (0, 0), (-1, -1), 1.8 * mm), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8 * mm),
    ]
    for row_index in range(1, len(table_data)):
        course_style.append(("BACKGROUND", (0, row_index), (-1, row_index), colors.white if row_index % 2 else LIGHT_GREY))
    course_table.setStyle(TableStyle(course_style))
    story.append(course_table)

    doc.build(story, onFirstPage=report_footer, onLaterPages=report_footer)
    return {
        "relatorio_pdf": str(output_path), "data_inicial": start_date.strftime("%Y-%m-%d"),
        "data_final": end_date.strftime("%Y-%m-%d"), "inscricoes": int(len(registrations)),
        "conclusoes": int(len(evaluations)), "cursos": courses_active,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera um relatorio PDF WARDIP por intervalo de datas.")
    parser.add_argument("--data-inicial", required=True)
    parser.add_argument("--data-final", required=True)
    parser.add_argument("--output")
    args = parser.parse_args()
    try:
        start_date = parse_date(args.data_inicial, "Data inicial")
        end_date = parse_date(args.data_final, "Data final")
        refresh_from_kobo()
        filename = f"WARDIP_Dashboard_PDF_{start_date.strftime('%Y-%m-%d')}_a_{end_date.strftime('%Y-%m-%d')}.pdf"
        output_path = Path(args.output).resolve() if args.output else OUTPUT_DIR / filename
        print(json.dumps(build_pdf(start_date, end_date, output_path), ensure_ascii=False, indent=2))
    except Exception as exc:
        print(f"Nao foi possivel atualizar os dados diretamente do Kobo e gerar o dashboard PDF: {exc}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()

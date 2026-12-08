from __future__ import annotations


# Fonte: folha "Matrice de suivi" do ficheiro Reporting KPI WardIP.
# Os codigos correspondem aos codigos estaveis usados nos formularios Kobo.
COURSE_LEVELS = {
    "fullstack": "Avancado",
    "frontend": "Intermedio-Avancado",
    "backend": "Intermedio-Avancado",
    "excel_powerbi": "Intermedio",
    "mobile_react": "Intermedio-Avancado",
    "marketing_design": "Basico-Intermedio",
    "ia": "Intermedio",
    "it_support": "Intermedio",
    "ux_design": "Intermedio-Avancado",
    "data_analytics": "Intermedio-Avancado",
    "ciberseguranca": "Intermedio-Avancado",
    "bigdata_powerbi": "Avancado",
    "softskills_lideranca": "Basico",
    "analise_financeira": "Intermedio",
    "educacao_financeira": "Basico",
    "design_thinking": "Basico",
    "coursera_business": "Intermedio",
    "coursera_startingup": "Intermedio",
    "coursera_growth": "Intermedio",
    "projetos_cv": "Basico",
    "gestao_projetos": "Intermedio",
    "reparacao_computadores": "Intermedio",
    "reparacao_smartphones": "Intermedio",
    "reparacao_gab": "Intermedio",
    "iot_arduino": "Avancado",
    "desenvolvimento_iot": "Avancado",
}


def course_level(course_code: object) -> str:
    return COURSE_LEVELS.get(str(course_code or "").strip().lower(), "Nao informado")

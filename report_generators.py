# -*- coding: utf-8 -*-
"""
Motor de processamento de dados e geração de PDF (ReportLab) e Excel (OpenPyXL)
para os 5 relatórios da Plataforma Logbook - Egas Moniz.
"""

import io
import re
from datetime import datetime, date
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape, portrait
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER

from rules_data import (
    ALL_SPECIES,
    LIVESTOCK_SPECIES,
    COMPANION_SPECIES,
    EQUINE_SPECIES,
    parse_rule_blocks,
)

LCB_INHERITED_NOTE_EN = (
    "Note: Competences acquired up to the 3rd year of LCB were inherited and added to MIMV from the 4th year onwards."
)

REPORT_4_SPECIES_CODES = [
    ("D", "Dog", "Dog"),
    ("C", "Cat", "Cat"),
    ("R", "Rabbit", "Rabbit"),
    ("ExB", "Exotic - Bird", "Exotic Birds"),
    ("ExRo", "Exotic - Rodents", "Exotic Rodents"),
    ("ExO", "Exotic - Others", "Exotic Others"),
    ("F", "Fish", "Fish"),
    ("E", "Equine", "Equine"),
    ("B", "Bovine", "Bovine"),
    ("O", "Ovine", "Ovine"),
    ("S", "Swine", "Swine"),
    ("G", "Goat", "Goat"),
    ("P", "Poultry", "Poultry"),
]

SPECIES_LEGEND_TEXT = (
    "Legenda de Espécies: "
    + " | ".join(f"{code} = {label}" for code, _, label in REPORT_4_SPECIES_CODES)
    + " | Any = Any specie"
)


def get_report_1_col_colors() -> dict:
    """
    Retorna mapeamento {coluna: (hex_header, hex_celula)} para sombrear
    cada espécie e a respetiva coluna de total de categoria com a mesma família de cor:
    - Espécie Pecuária (Swine, Ovine, Bovine, Goat, Poultry): Verde
    - Animais de Cia (Dog, Cat, Exotic - Bird, Exotic - Others, Exotic - Rodents, Rabbit, Fish): Azul
    - Equinos (Equine): Âmbar
    """
    cmap = {}
    for sp in LIVESTOCK_SPECIES:
        cmap[sp] = ("1E6B38", "E6F4EA")
    cmap["Espécie Pecuária"] = ("1E6B38", "C8E6C9")

    for sp in COMPANION_SPECIES:
        cmap[sp] = ("155E75", "E0F2FE")
    cmap["Animais de Cia"] = ("155E75", "BAE6FD")

    for sp in EQUINE_SPECIES:
        cmap[sp] = ("9A5B13", "FEF3C7")
    cmap["Equinos"] = ("9A5B13", "FDE68A")

    cmap["Totais"] = ("1B365D", "EEF2F6")
    return cmap


# ---------------------------------------------------------------------------
# EXTRAÇÃO DE METADADOS DO NOME DO FICHEIRO E NORMALIZAÇÃO DOS CSVs
# ---------------------------------------------------------------------------

def format_subject_pt(subject: str) -> str:
    """Converte '4th Year Logbook' -> '4º Ano', '5th Year Specialization Logbook' -> '5º Ano Specialization'."""
    s = str(subject or "").strip()
    s_no_lb = re.sub(r"\s*Logbook\s*$", "", s, flags=re.IGNORECASE).strip()
    m = re.match(r"^(\d+)(?:st|nd|rd|th)\s+Year(?:\s+(.*))?$", s_no_lb, flags=re.IGNORECASE)
    if m:
        num = m.group(1)
        extra = (m.group(2) or "").strip()
        return f"{num}º Ano {extra}".strip()
    return s_no_lb or s


def format_subject_display(subject) -> str:
    """Retorna string legível para subtítulos e tabelas a partir de str ou list."""
    if not subject:
        return "Todos (Acumulado)"
    if isinstance(subject, str):
        s = subject.strip()
        return s if s else "Todos (Acumulado)"
    items = [str(x).strip() for x in subject if str(x).strip()]
    return ", ".join(items) if items else "Todos (Acumulado)"


def format_course_year_label(curso: str, subjects=None) -> str:
    """Retorna 'MIMV - 4º Ano' quando houver ano(s) selecionado(s), ou apenas 'MIMV' caso contrário."""
    if not subjects:
        return str(curso).strip()
    if isinstance(subjects, str):
        subj_list = [subjects] if subjects.strip() else []
    else:
        subj_list = [str(x).strip() for x in subjects if str(x).strip()]
    if not subj_list:
        return str(curso).strip()
    formatted = [format_subject_pt(x) for x in subj_list]
    return f"{curso} - {', '.join(formatted)}"


def extract_date_from_filename(filename: str):
    """
    Extrai a data no formato dd_mm_aaaa (ou dd-mm-aaaa como contingência) do nome do ficheiro.
    Retorna (date_obj | None, str_dd_mm_yyyy | None).
    """
    m = re.search(r"(\d{2})[_-](\d{2})[_-](\d{4})", str(filename))
    if not m:
        return None, None
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        dt_obj = date(year, month, day)
        return dt_obj, dt_obj.strftime("%d/%m/%Y")
    except ValueError:
        return None, None


def build_source_note(df_subset: pd.DataFrame) -> str:
    """
    Gera a nota padrão de rastreabilidade do ficheiro e data de extração:
    'Report gerado com dados obtidos do LogBook em dd/mm/aaaa (Ficheiro: ...).'
    """
    if df_subset is None or df_subset.empty or "Source_File" not in df_subset.columns:
        return "Report gerado com dados obtidos do LogBook."

    pairs = (
        df_subset[["Source_File", "Extraction_Date_Str"]]
        .drop_duplicates()
        .to_records(index=False)
    )
    entries = []
    dates_found = []
    for fname, dstr in pairs:
        if dstr and str(dstr) != "None" and str(dstr) != "nan":
            dates_found.append(str(dstr))
            entries.append(f"{fname} ({dstr})")
        else:
            entries.append(f"{fname}")

    unique_dates = sorted(set(dates_found), key=lambda s: datetime.strptime(s, "%d/%m/%Y"))
    files_str = "; ".join(entries)

    if len(unique_dates) == 1:
        return f"Report gerado com dados obtidos do LogBook em {unique_dates[0]} (Ficheiro: {files_str})."
    elif len(unique_dates) > 1:
        dates_joined = ", ".join(unique_dates[:-1]) + f" e {unique_dates[-1]}"
        return f"Report gerado com dados obtidos do LogBook em {dates_joined} (Ficheiros: {files_str})."
    else:
        return f"Report gerado com dados obtidos do LogBook (Ficheiro: {files_str})."


def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).replace("\ufeff", "").strip().strip('"') for c in df.columns]
    return df


def parse_dt_series(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s, errors="coerce", utc=True).dt.tz_localize(None)


def _extract_students_from_row(row) -> list[str]:
    nome_est = str(row.get("Nome do estudante", "") or "").strip()
    if nome_est and nome_est.lower() != "nan":
        parts = [p.strip() for p in nome_est.split(",") if p.strip()]
        parts = [p for p in parts if p.lower() != "student"]
        if parts:
            return parts
    criado = str(row.get("Criado por", "") or "").strip()
    perfil = str(row.get("Perfil", "") or "").strip().upper()
    if criado and criado.lower() != "nan" and perfil == "STUDENT":
        return [criado]
    return []


def _parse_species_cell(val) -> list[str]:
    s = str(val or "").strip()
    if not s or s.lower() == "nan":
        return []
    return [x.strip() for x in s.split(",") if x.strip()]


def prepare_clinical_activities(df_raw: pd.DataFrame, curso_tag: str, source_filename: str = "") -> pd.DataFrame:
    """
    Normaliza clinical-activities:
    - Deduplica por 'Código do Log' (mantendo o registro mais recente)
    - Filtra apenas Estado == 'APPROVED' ou Atividade == 'direct_attribution' ('Approved como DA')
    - Explode alunos (Criado por quando STUDENT; Nome do estudante separado por vírgula quando TEACHER/direct_attribution)
    """
    df = clean_columns(df_raw)
    ext_dt, ext_str = extract_date_from_filename(source_filename)
    df["Curso_Tag"] = curso_tag
    df["Source_File"] = source_filename
    df["Extraction_Date"] = ext_dt
    df["Extraction_Date_Str"] = ext_str

    if "Atualização da Aprovação" in df.columns:
        df["_upd"] = parse_dt_series(df["Atualização da Aprovação"])
        df = df.sort_values("_upd", ascending=False)

    df = df.drop_duplicates(subset=["Código do Log"], keep="first").copy()

    estado = df["Estado do Log"].fillna("").astype(str).str.strip().str.upper()
    ativ = df["Atividade"].fillna("").astype(str).str.strip()

    is_approved = estado == "APPROVED"
    is_da = ativ.str.lower() == "direct_attribution"

    df = df[is_approved | is_da].copy()
    df["Status_Report"] = "Approved"
    df.loc[is_da & (~is_approved), "Status_Report"] = "Approved como DA"

    df["Data_Atividade_Dt"] = parse_dt_series(df["Data da Atividade"]).dt.date
    df["Lista_Alunos"] = df.apply(_extract_students_from_row, axis=1)
    df = df[df["Lista_Alunos"].map(len) > 0].copy()
    df_exp = df.explode("Lista_Alunos").rename(columns={"Lista_Alunos": "Aluno"})
    df_exp["Lista_Especies"] = df_exp["Espécie"].apply(_parse_species_cell)
    return df_exp


def prepare_clinical_awaiting_metadata(df_raw: pd.DataFrame, curso_tag: str, source_filename: str = "") -> pd.DataFrame:
    """
    Extrai metadados por 'Código do Log' a partir de clinical-activities para o sub-report
    de casos em AWAITING_APPROVAL, preservando Subject, Atividade, Espécies, Estudantes e Código do Caso.
    """
    df = clean_columns(df_raw)
    ext_dt, ext_str = extract_date_from_filename(source_filename)
    if df.empty or "Código do Log" not in df.columns:
        return pd.DataFrame(columns=[
            "Curso_Tag", "Source_File", "Extraction_Date", "Extraction_Date_Str",
            "Código do Log", "Estado_Norm", "Subject_Clean", "Atividade_Clean",
            "Origem_Norm", "Codigo_Caso", "Estudantes_Str", "Especies_Str", "Lista_Especies"
        ])

    df["Curso_Tag"] = curso_tag
    df["Source_File"] = source_filename
    df["Extraction_Date"] = ext_dt
    df["Extraction_Date_Str"] = ext_str
    df["Estado_Norm"] = df["Estado do Log"].fillna("").astype(str).str.strip().str.upper()

    if "Atualização da Aprovação" in df.columns:
        df["_upd"] = parse_dt_series(df["Atualização da Aprovação"])
        df = df.sort_values(["Estado_Norm", "_upd"], ascending=[True, False])

    df_dedup = df.drop_duplicates(subset=["Código do Log"], keep="first").copy()
    df_dedup["Subject_Clean"] = df_dedup["Subject"].fillna("").astype(str).str.strip() if "Subject" in df_dedup.columns else ""
    df_dedup["Atividade_Clean"] = df_dedup["Atividade"].fillna("").astype(str).str.strip() if "Atividade" in df_dedup.columns else ""
    df_dedup["Origem_Norm"] = df_dedup["Origem da atribuição"].fillna("").astype(str).str.strip().str.lower() if "Origem da atribuição" in df_dedup.columns else ""
    df_dedup["Codigo_Caso"] = df_dedup["Código do Caso"].fillna("").astype(str).str.strip() if "Código do Caso" in df_dedup.columns else ""
    df_dedup["Lista_Especies"] = df_dedup["Espécie"].apply(_parse_species_cell) if "Espécie" in df_dedup.columns else [[] for _ in range(len(df_dedup))]
    df_dedup["Especies_Str"] = df_dedup["Lista_Especies"].apply(lambda lst: ", ".join(lst) if lst else "-")
    df_dedup["Estudantes_Str"] = df_dedup.apply(
        lambda r: ", ".join(_extract_students_from_row(r)) or str(r.get("Criado por", "") or "-").strip(),
        axis=1,
    )

    return df_dedup[[
        "Curso_Tag", "Source_File", "Extraction_Date", "Extraction_Date_Str",
        "Código do Log", "Estado_Norm", "Subject_Clean", "Atividade_Clean",
        "Origem_Norm", "Codigo_Caso", "Estudantes_Str", "Especies_Str", "Lista_Especies"
    ]].copy()


def prepare_approval_control(df_raw: pd.DataFrame, curso_tag: str, source_filename: str = "") -> pd.DataFrame:
    """
    Normaliza approval-control suportando o layout atual de 1 linha por log
    (com colunas 'Status de aprovação' e 'Sub-aprovador (Monitor)') e mantendo
    retrocompatibilidade com exportações antigas.
    """
    df = clean_columns(df_raw)
    ext_dt, ext_str = extract_date_from_filename(source_filename)
    df["Curso_Tag"] = curso_tag
    df["Source_File"] = source_filename
    df["Extraction_Date"] = ext_dt
    df["Extraction_Date_Str"] = ext_str

    estado = df["Estado do Log"].fillna("").astype(str).str.strip().str.upper()
    df_aw = df[estado == "AWAITING_APPROVAL"].copy()
    if df_aw.empty:
        return pd.DataFrame(columns=list(df.columns) + ["Perfil_Norm", "Nome_Aprovador_Clean", "Solicitado_Dt"])

    df_aw["Solicitado_Dt"] = parse_dt_series(df_aw["Solicitado para Aprovação em"])

    if "Sub-aprovador (Monitor)" in df_aw.columns and "Status de aprovação" in df_aw.columns:
        mon_col = df_aw["Sub-aprovador (Monitor)"].fillna("").astype(str).str.strip()
        sem_monitor = (mon_col == "") | (mon_col.str.lower() == "nan")
        status_aprov = df_aw["Status de aprovação"].fillna("").astype(str).str.strip().str.lower()

        mask_mon = (~sem_monitor) & (status_aprov == "awaiting_approval")
        mon_pending = df_aw[mask_mon].copy()
        mon_pending["Perfil_Norm"] = "MONITOR"
        mon_pending["Nome_Aprovador_Clean"] = mon_col[mask_mon]

        mask_prof = (sem_monitor & (status_aprov == "awaiting_approval")) | (
            status_aprov.isin(["conform_monitor", "non_conform_monitor"])
        )
        prof_pending = df_aw[mask_prof].copy()
        prof_pending["Perfil_Norm"] = "TEACHER"
        prof_pending["Nome_Aprovador_Clean"] = (
            prof_pending["Nome do Aprovador"].fillna("Sem Nome Atribuído").astype(str).str.strip()
        )

        return pd.concat([mon_pending, prof_pending], ignore_index=True)

    df_aw["Perfil_Norm"] = df_aw["Perfil do Aprovador"].fillna("").astype(str).str.strip().str.upper()
    df_aw["Nome_Aprovador_Clean"] = df_aw["Nome do Aprovador"].fillna("Sem Nome Atribuído").astype(str).str.strip()

    mon_rows = df_aw[df_aw["Perfil_Norm"] == "MONITOR"].copy()
    mon_pending_rows = mon_rows[mon_rows["Aprovado"].isna()].copy()
    logs_blocked_by_monitor = set(mon_pending_rows["Código do Log"].dropna().unique())

    tea_rows = df_aw[df_aw["Perfil_Norm"] == "TEACHER"].copy()
    tea_pending_rows = tea_rows[
        tea_rows["Aprovado"].isna() & (~tea_rows["Código do Log"].isin(logs_blocked_by_monitor))
    ].copy()

    return pd.concat([mon_pending_rows, tea_pending_rows], ignore_index=True)


def prepare_subcompetences(df_raw: pd.DataFrame, curso_tag: str, source_filename: str = "") -> pd.DataFrame:
    """Normaliza sub-competences-student-subject mantendo apenas colunas necessárias (baixo consumo de RAM)."""
    df = clean_columns(df_raw)
    ext_dt, ext_str = extract_date_from_filename(source_filename)

    criacao_col = df["Criação do log"] if "Criação do log" in df.columns else pd.Series([pd.NA] * len(df), index=df.index)
    criacao_dt = parse_dt_series(criacao_col)

    out = pd.DataFrame({
        "Curso_Tag": curso_tag,
        "Source_File": source_filename,
        "Extraction_Date": ext_dt,
        "Extraction_Date_Str": ext_str,
        "Nome_Clean": df["Nome"].fillna("").astype(str).str.strip(),
        "Codigo_Clean": df["Código da Subcompetência"].fillna("").astype(str).str.strip(),
        "Especie_Clean": df["Espécie"].fillna("").astype(str).str.strip(),
        "Subject_Clean": df["Subject"].fillna("").astype(str).str.strip(),
        "Origem_Clean": df["Origem da atribuição"].fillna("").astype(str).str.strip(),
        "Criacao_Log_Dt": criacao_dt,
    })
    return out


def merge_lcb_to_mimv_subcompetences(df_sub_all: pd.DataFrame) -> tuple[pd.DataFrame, int, set]:
    """
    Para alunos que transitam de LCB para MIMV (presentes em MIMV a partir do 4.º ano),
    soma as competências adquiridas até o 3.º ano de LCB (1st, 2nd e 3rd Year) ao MIMV.
    Retorna (df_sub_com_lcb_somado, qtd_linhas_transferidas, conjunto_alunos_com_heranca).
    """
    if df_sub_all.empty:
        return df_sub_all.copy(), 0, set()

    subj_s = df_sub_all["Subject_Clean"].fillna("").astype(str)
    is_1_to_3 = subj_s.str.contains(r"\b(?:1st|2nd|3rd)\s+Year\b", case=False, regex=True)

    mimv_4plus_students = set(
        df_sub_all.loc[
            (df_sub_all["Curso_Tag"] == "MIMV") & (~is_1_to_3),
            "Nome_Clean",
        ].dropna().unique()
    )
    mimv_4plus_students = {n for n in mimv_4plus_students if n and str(n).lower() != "nan"}

    if not mimv_4plus_students:
        return df_sub_all.copy(), 0, set()

    lcb_transfer = df_sub_all[
        (df_sub_all["Curso_Tag"] == "LCB")
        & is_1_to_3
        & df_sub_all["Nome_Clean"].isin(mimv_4plus_students)
    ].copy()

    if lcb_transfer.empty:
        return df_sub_all.copy(), 0, set()

    inherited_students = {
        n for n in lcb_transfer["Nome_Clean"].dropna().unique()
        if n and str(n).lower() != "nan"
    }
    lcb_transfer["Curso_Tag"] = "MIMV"
    combined = pd.concat([df_sub_all, lcb_transfer], ignore_index=True)
    return combined, len(lcb_transfer), inherited_students


def filter_sixth_year_cohort_subcompetences(
    df_sub_curso: pd.DataFrame,
    cohort_start: date = date(2025, 9, 1),
    cohort_end: date = date(2026, 7, 31),
    cutoff_date: date = date(2026, 8, 7),
    cohort_subjects: list | None = None,
) -> tuple[list[str], pd.DataFrame]:
    """
    Identifica alunos da coorte do 6.º ano (5.º ano no ano letivo anterior com Subject contendo '5th Year')
    no intervalo [cohort_start, cohort_end] e retorna (lista_alunos, df_acumulado_ate_cutoff_mais_da).
    """
    if df_sub_curso.empty:
        return [], df_sub_curso.copy()

    subj_targets = cohort_subjects or ["5th Year Logbook", "5th Year Specialization Logbook"]
    dt_series = df_sub_curso["Criacao_Log_Dt"] if "Criacao_Log_Dt" in df_sub_curso.columns else pd.Series(pd.NaT, index=df_sub_curso.index)
    dt_dates = dt_series.dt.date

    in_cohort_window = (
        df_sub_curso["Subject_Clean"].isin(subj_targets)
        & dt_dates.notna()
        & (dt_dates >= cohort_start)
        & (dt_dates <= cohort_end)
    )
    cohort_students = sorted([
        n for n in df_sub_curso.loc[in_cohort_window, "Nome_Clean"].unique().tolist()
        if n and str(n).lower() != "nan"
    ])

    is_da = df_sub_curso["Origem_Clean"].fillna("").astype(str).str.strip().str.lower() == "direct_attribution"
    within_cutoff = dt_dates.notna() & (dt_dates <= cutoff_date)

    df_filtered = df_sub_curso[
        df_sub_curso["Nome_Clean"].isin(cohort_students) & (within_cutoff | is_da)
    ].copy()
    return cohort_students, df_filtered


# ---------------------------------------------------------------------------
# LÓGICA DE CÁLCULO DOS 5 REPORTS + SUB-REPORT AWAITING_APPROVAL
# ---------------------------------------------------------------------------

def build_report_1_uc(
    df_act_exp: pd.DataFrame,
    uc_name: str,
    dt_start: date,
    dt_end: date,
    selected_species: list,
    selected_activities: list,
    subject_filter: list = None,
) -> tuple[pd.DataFrame, dict]:
    """
    Gera matriz Alunos x Espécies + Totais (Total Geral, Espécie Pecuária, Animais de Cia, Equinos)
    para uma UC no período e filtros configurados, excluindo registos com
    Origem da atribuição == 'direct_attribution'.
    """
    df = df_act_exp.copy()
    if "Origem da atribuição" in df.columns:
        origem_norm = df["Origem da atribuição"].fillna("").astype(str).str.strip().str.lower()
        df = df[origem_norm != "direct_attribution"].copy()

    df = df[(df["Data_Atividade_Dt"] >= dt_start) & (df["Data_Atividade_Dt"] <= dt_end)]

    if subject_filter:
        df = df[df["Subject"].isin(subject_filter)]

    if selected_activities:
        df = df[df["Atividade"].isin(selected_activities)]

    df_sp = df.explode("Lista_Especies").rename(columns={"Lista_Especies": "Especie_Item"})
    df_sp = df_sp[df_sp["Especie_Item"].notna() & (df_sp["Especie_Item"] != "")]

    if selected_species:
        df_sp = df_sp[df_sp["Especie_Item"].isin(selected_species)]

    if subject_filter:
        all_students = sorted(df["Aluno"].unique())
    else:
        all_students = sorted(df_sp["Aluno"].unique())

    cols_species = [sp for sp in ALL_SPECIES if (not selected_species or sp in selected_species)]
    if not cols_species:
        cols_species = list(ALL_SPECIES)

    if df_sp.empty:
        piv = pd.DataFrame(0, index=all_students, columns=cols_species)
    else:
        piv = pd.crosstab(df_sp["Aluno"], df_sp["Especie_Item"])
        piv = piv.reindex(index=all_students, columns=cols_species, fill_value=0)

    piv.index.name = "Alunos"
    res = piv.reset_index()

    livestock_cols = [c for c in LIVESTOCK_SPECIES if c in res.columns]
    companion_cols = [c for c in COMPANION_SPECIES if c in res.columns]
    equine_cols = [c for c in EQUINE_SPECIES if c in res.columns]

    res["Totais"] = res[cols_species].sum(axis=1)
    res["Espécie Pecuária"] = res[livestock_cols].sum(axis=1) if livestock_cols else 0
    res["Animais de Cia"] = res[companion_cols].sum(axis=1) if companion_cols else 0
    res["Equinos"] = res[equine_cols].sum(axis=1) if equine_cols else 0

    totals_row = {"Alunos": "TOTAL GERAL"}
    for c in cols_species + ["Totais", "Espécie Pecuária", "Animais de Cia", "Equinos"]:
        totals_row[c] = int(res[c].sum())
    res = pd.concat([res, pd.DataFrame([totals_row])], ignore_index=True)

    curso_tag_val = str(df_act_exp["Curso_Tag"].iloc[0]) if not df_act_exp.empty else ""
    meta = {
        "uc_name": uc_name,
        "curso_header": format_course_year_label(curso_tag_val, subject_filter),
        "dt_start": dt_start.strftime("%d/%m/%Y"),
        "dt_end": dt_end.strftime("%d/%m/%Y"),
        "activities": ", ".join(selected_activities) if selected_activities else "Todas",
        "species": ", ".join(selected_species) if selected_species else "Todas",
        "logs_approved": int(df[df["Status_Report"] == "Approved"]["Código do Log"].nunique()) if not df.empty else 0,
        "logs_da": int(df[df["Status_Report"] == "Approved como DA"]["Código do Log"].nunique()) if not df.empty else 0,
        "source_note": build_source_note(df_act_exp),
    }
    return res, meta


def build_report_1_awaiting_subreport(
    df_act_await_meta: pd.DataFrame,
    df_app_all: pd.DataFrame,
    curso_tag: str,
    dt_start: date,
    dt_end: date,
    selected_species: list,
    selected_activities: list,
    subject_filter: list = None,
) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    """
    Sub-report do Report 1:
    - Filtra approval-control pelo curso e por 'Solicitado para Aprovação em' entre [dt_start, dt_end]
      (estado AWAITING_APPROVAL já normalizado em prepare_approval_control).
    - Cruza por 'Código do Log' com os metadados de clinical-activities filtrados por
      subject_filter, selected_activities, selected_species e excluindo 'direct_attribution'.
    - Contabiliza 'Código do Log' únicos por Monitor e Professor e devolve resumo + lista de casos.
    """
    sum_cols = ["Perfil", "Avaliador", "Qtd. Casos", "Solicitação Mais Antiga"]
    case_cols = [
        "Perfil", "Avaliador", "Código do Log", "Código do Caso",
        "Estudante(s)", "Subject", "Atividade", "Espécie(s)", "Solicitado em"
    ]

    if df_app_all is None or df_app_all.empty:
        return (
            pd.DataFrame(columns=sum_cols),
            pd.DataFrame(columns=case_cols),
            {"has_app_data": False, "unique_logs": 0, "source_note": ""},
        )

    app_c = df_app_all[df_app_all["Curso_Tag"] == curso_tag].copy()
    if app_c.empty:
        return (
            pd.DataFrame(columns=sum_cols),
            pd.DataFrame(columns=case_cols),
            {"has_app_data": True, "unique_logs": 0, "source_note": build_source_note(df_app_all)},
        )

    sol_dates = app_c["Solicitado_Dt"].dt.date
    app_win = app_c[sol_dates.notna() & (sol_dates >= dt_start) & (sol_dates <= dt_end)].copy()
    if app_win.empty:
        return (
            pd.DataFrame(columns=sum_cols),
            pd.DataFrame(columns=case_cols),
            {"has_app_data": True, "unique_logs": 0, "source_note": build_source_note(app_c)},
        )

    meta_c = df_act_await_meta[df_act_await_meta["Curso_Tag"] == curso_tag].copy() if (df_act_await_meta is not None and not df_act_await_meta.empty) else pd.DataFrame()
    if not meta_c.empty:
        if "Origem_Norm" in meta_c.columns:
            meta_c = meta_c[meta_c["Origem_Norm"] != "direct_attribution"].copy()
        if subject_filter:
            meta_c = meta_c[meta_c["Subject_Clean"].isin(subject_filter)].copy()
        if selected_activities:
            meta_c = meta_c[meta_c["Atividade_Clean"].isin(selected_activities)].copy()
        if selected_species:
            sp_set = set(selected_species)
            meta_c = meta_c[meta_c["Lista_Especies"].apply(lambda lst: bool(set(lst) & sp_set))].copy()

        # Se algum dos filtros do Report 1 foi especificado, restringe aos logs que satisfazem esses filtros
        if subject_filter or selected_activities or selected_species:
            valid_logs = set(meta_c["Código do Log"].dropna().unique())
            app_win = app_win[app_win["Código do Log"].isin(valid_logs)].copy()

    if app_win.empty:
        return (
            pd.DataFrame(columns=sum_cols),
            pd.DataFrame(columns=case_cols),
            {"has_app_data": True, "unique_logs": 0, "source_note": build_source_note(app_c)},
        )

    app_u = (
        app_win.sort_values("Solicitado_Dt", ascending=True)
        .drop_duplicates(subset=["Perfil_Norm", "Nome_Aprovador_Clean", "Código do Log"], keep="first")
        .copy()
    )

    if not meta_c.empty:
        meta_u = meta_c.drop_duplicates(subset=["Código do Log"], keep="first")
        merged = app_u.merge(
            meta_u[["Código do Log", "Codigo_Caso", "Estudantes_Str", "Subject_Clean", "Atividade_Clean", "Especies_Str"]],
            on="Código do Log",
            how="left",
        )
    else:
        merged = app_u.copy()
        merged["Codigo_Caso"] = ""
        merged["Estudantes_Str"] = "-"
        merged["Subject_Clean"] = "-"
        merged["Atividade_Clean"] = "-"
        merged["Especies_Str"] = "-"

    merged["Codigo_Caso"] = merged["Codigo_Caso"].fillna("").astype(str)
    merged["Estudantes_Str"] = merged["Estudantes_Str"].fillna("-").astype(str)
    merged["Subject_Clean"] = merged["Subject_Clean"].fillna("-").astype(str)
    merged["Atividade_Clean"] = merged["Atividade_Clean"].fillna("-").astype(str)
    merged["Especies_Str"] = merged["Especies_Str"].fillna("-").astype(str)
    merged["Solicitado_Fmt"] = merged["Solicitado_Dt"].apply(
        lambda x: x.strftime("%d/%m/%Y %H:%M") if pd.notna(x) else "-"
    )

    perfil_order = {"MONITOR": 0, "TEACHER": 1}
    merged["_p_ord"] = merged["Perfil_Norm"].map(perfil_order).fillna(9)

    agg = merged.groupby(["Perfil_Norm", "Nome_Aprovador_Clean"], as_index=False).agg(
        Qtd_Casos=("Código do Log", "nunique"),
        Solicitacao_Mais_Antiga=("Solicitado_Dt", "min"),
        _p_ord=("_p_ord", "first"),
    )
    agg["Solicitação Mais Antiga"] = agg["Solicitacao_Mais_Antiga"].apply(
        lambda x: x.strftime("%d/%m/%Y %H:%M") if pd.notna(x) else "-"
    )
    agg = agg.sort_values(["_p_ord", "Qtd_Casos", "Nome_Aprovador_Clean"], ascending=[True, False, True]).reset_index(drop=True)

    df_summary = pd.DataFrame({
        "Perfil": agg["Perfil_Norm"],
        "Avaliador": agg["Nome_Aprovador_Clean"],
        "Qtd. Casos": agg["Qtd_Casos"].astype(int),
        "Solicitação Mais Antiga": agg["Solicitação Mais Antiga"],
    })
    total_unique_logs = int(merged["Código do Log"].nunique())
    total_row = pd.DataFrame([{
        "Perfil": "TOTAL GERAL",
        "Avaliador": f"{total_unique_logs} caso(s) / log(s) único(s)",
        "Qtd. Casos": int(df_summary["Qtd. Casos"].sum()),
        "Solicitação Mais Antiga": df_summary["Solicitação Mais Antiga"].min() if not df_summary.empty else "-",
    }])
    df_summary = pd.concat([df_summary, total_row], ignore_index=True)

    df_cases = merged.sort_values(["_p_ord", "Nome_Aprovador_Clean", "Solicitado_Dt"], ascending=[True, True, True])[[
        "Perfil_Norm", "Nome_Aprovador_Clean", "Código do Log", "Codigo_Caso",
        "Estudantes_Str", "Subject_Clean", "Atividade_Clean", "Especies_Str", "Solicitado_Fmt"
    ]].rename(columns={
        "Perfil_Norm": "Perfil",
        "Nome_Aprovador_Clean": "Avaliador",
        "Codigo_Caso": "Código do Caso",
        "Estudantes_Str": "Estudante(s)",
        "Subject_Clean": "Subject",
        "Atividade_Clean": "Atividade",
        "Especies_Str": "Espécie(s)",
        "Solicitado_Fmt": "Solicitado em",
    }).reset_index(drop=True)

    src_parts = [build_source_note(app_c)]
    if df_act_await_meta is not None and not df_act_await_meta.empty:
        src_parts.append(build_source_note(df_act_await_meta))

    return df_summary, df_cases, {
        "has_app_data": True,
        "unique_logs": total_unique_logs,
        "source_note": " | ".join([p for p in src_parts if p]),
    }


def build_report_2_3_delays(
    df_app_all: pd.DataFrame,
    perfil: str,
    ref_date: date,
    grace_days: int = 3,
) -> tuple[pd.DataFrame, str]:
    """
    Calcula pendentes com 0 dias (todos AWAITING_APPROVAL sem decisão)
    e com carência (> grace_days), além do maior atraso em dias à data de referência.
    Retorna (DataFrame, source_note).
    """
    source_note = build_source_note(df_app_all)
    df = df_app_all[df_app_all["Perfil_Norm"] == perfil].copy()
    if df.empty:
        return pd.DataFrame(columns=[
            "Nome", "Cursos", "Pendentes (0 dias)", f"Em Atraso (> {grace_days} dias)", "Maior Atraso (dias)"
        ]), source_note

    ref_ts = pd.Timestamp(datetime.combine(ref_date, datetime.max.time()))
    df["Dias_Atraso"] = (ref_ts - df["Solicitado_Dt"]).dt.days.clip(lower=0).fillna(0).astype(int)

    df_u = df.drop_duplicates(subset=["Nome_Aprovador_Clean", "Código do Log"]).copy()
    df_u["Atraso_Carencia"] = (df_u["Dias_Atraso"] > grace_days).astype(int)

    agg = df_u.groupby("Nome_Aprovador_Clean").agg(
        Cursos=("Curso_Tag", lambda x: ", ".join(sorted(set(x)))),
        Pendentes_0=("Código do Log", "count"),
        Atraso_Carencia=("Atraso_Carencia", "sum"),
        Maior_Atraso=("Dias_Atraso", "max"),
    ).reset_index()

    agg = agg.rename(columns={
        "Nome_Aprovador_Clean": "Nome",
        "Pendentes_0": "Pendentes (0 dias)",
        "Atraso_Carencia": f"Em Atraso (> {grace_days} dias)",
        "Maior_Atraso": "Maior Atraso (dias)",
    })

    agg = agg.sort_values(
        by=[f"Em Atraso (> {grace_days} dias)", "Pendentes (0 dias)", "Maior Atraso (dias)", "Nome"],
        ascending=[False, False, False, True],
    ).reset_index(drop=True)

    total_row = pd.DataFrame([{
        "Nome": "TOTAL GERAL",
        "Cursos": "-",
        "Pendentes (0 dias)": int(agg["Pendentes (0 dias)"].sum()),
        f"Em Atraso (> {grace_days} dias)": int(agg[f"Em Atraso (> {grace_days} dias)"].sum()),
        "Maior Atraso (dias)": int(agg["Maior Atraso (dias)"].max()) if not agg.empty else 0,
    }])
    return pd.concat([agg, total_row], ignore_index=True), source_note


def evaluate_student_competences(
    df_sub_filtered: pd.DataFrame,
    students: list,
    rules_df: pd.DataFrame,
) -> dict:
    """
    Avalia cada aluno contra todas as regras ativas do catálogo.
    """
    active_rules = rules_df[rules_df["Estado"] == "Ativa"].copy()
    parsed_rules = []
    for _, r in active_rules.iterrows():
        blocks = parse_rule_blocks(r["Regra Espécies"], r["Regra Mínimo"])
        total_min = sum(b["min"] for b in blocks)
        parsed_rules.append({
            "code": str(r["Código"]).strip(),
            "desc": str(r["Subcompetência"]).strip(),
            "sp_rule": str(r["Regra Espécies"]).strip(),
            "min_rule": str(r["Regra Mínimo"]).strip(),
            "blocks": blocks,
            "total_min": total_min,
        })

    if df_sub_filtered.empty:
        counts_map = {}
    else:
        grp = df_sub_filtered.groupby(["Nome_Clean", "Codigo_Clean", "Especie_Clean"]).size()
        counts_map = grp.to_dict()

    results_by_student = {}
    for st in students:
        rows = []
        for pr in parsed_rules:
            code = pr["code"]
            sp_counts = {sp: counts_map.get((st, code, sp), 0) for sp in ALL_SPECIES}
            applicable_species = set()
            block_statuses = []
            all_blocks_ok = True
            for b in pr["blocks"]:
                applicable_species.update(b["species"])
                b_obt = sum(sp_counts.get(sp, 0) for sp in b["species"])
                b_req = b["min"]
                if b_obt < b_req:
                    all_blocks_ok = False
                block_statuses.append(f"{b['label']}: {b_obt}/{b_req}")

            total_obt = sum(sp_counts.get(sp, 0) for sp in applicable_species)
            total_bruto = sum(sp_counts.values())
            status = "Atingido" if all_blocks_ok else "Abaixo do Mínimo"
            row_dict = {
                "Código": code,
                "Subcompetência": pr["desc"],
                "Regra Espécies": pr["sp_rule"],
                "Mínimo": pr["min_rule"],
                "Obtido": total_obt,
                "Total Bruto": total_bruto,
                "Progresso Blocos": " | ".join(block_statuses),
                "Status": status,
            }
            for sp_code, full_sp, _ in REPORT_4_SPECIES_CODES:
                if full_sp in applicable_species:
                    row_dict[sp_code] = str(sp_counts[full_sp])
                else:
                    row_dict[sp_code] = "-"
            rows.append(row_dict)

        results_by_student[st] = pd.DataFrame(rows)
    return results_by_student


def build_report_5_managerial(
    results_by_student: dict,
    curso: str,
    subject: str,
) -> pd.DataFrame:
    """
    Consolida para todos os alunos do curso/ano quais competências estão abaixo do mínimo.
    """
    total_students = len(results_by_student)
    if total_students == 0:
        return pd.DataFrame()

    all_dfs = []
    for st, df_st in results_by_student.items():
        tmp = df_st[["Código", "Subcompetência", "Regra Espécies", "Mínimo", "Obtido", "Status"]].copy()
        tmp["Aluno"] = st
        all_dfs.append(tmp)

    concat_df = pd.concat(all_dfs, ignore_index=True)
    below = concat_df[concat_df["Status"] == "Abaixo do Mínimo"]

    summary = (
        concat_df[["Código", "Subcompetência", "Regra Espécies", "Mínimo"]]
        .drop_duplicates(subset=["Código"])
        .reset_index(drop=True)
    )

    below_counts = below.groupby("Código").agg(
        Alunos_Abaixo=("Aluno", "count"),
        Lista_Alunos=("Aluno", lambda x: ", ".join(sorted(x))),
    ).reset_index()

    merged = summary.merge(below_counts, on="Código", how="left")
    merged["Alunos_Abaixo"] = merged["Alunos_Abaixo"].fillna(0).astype(int)
    merged["Lista_Alunos"] = merged["Lista_Alunos"].fillna("-")
    merged.insert(0, "Curso", curso)
    merged.insert(1, "Ano / Subject", format_subject_display(subject))
    merged["Total Alunos"] = total_students
    merged["% Abaixo do Mínimo"] = merged["Alunos_Abaixo"].apply(
        lambda x: "Atingido" if x == 0 else f"{(x / total_students * 100):.1f}%"
    )

    merged = merged.rename(columns={
        "Alunos_Abaixo": "Alunos Abaixo do Mínimo",
        "Lista_Alunos": "Estudantes Pendentes",
    })

    merged = merged.sort_values(
        by=["Alunos Abaixo do Mínimo", "Código"], ascending=[False, True]
    ).reset_index(drop=True)
    return merged


# ---------------------------------------------------------------------------
# EXPORTAÇÃO EXCEL (.XLSX)
# ---------------------------------------------------------------------------

def _style_worksheet(
    ws,
    title: str,
    subtitle: str,
    source_note: str = "",
    green_cols=None,
    highlight_red_col=None,
    col_color_map=None,
    footer_note: str = "",
):
    green_cols = green_cols or set()
    col_color_map = dict(col_color_map or {})
    for gc in green_cols:
        col_color_map.setdefault(gc, ("1E6B38", "E6F4EA"))

    navy_fill = PatternFill("solid", fgColor="1B365D")
    zebra_fill = PatternFill("solid", fgColor="F5F7FA")
    total_fill = PatternFill("solid", fgColor="D9E2EC")
    red_font = Font(name="Calibri", size=10, bold=True, color="B00020")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="111111")
    bold_font = Font(name="Calibri", size=10, bold=True, color="111111")
    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.insert_rows(1, 4)
    ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1B365D")
    ws["A2"] = subtitle
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws["A3"] = source_note
    ws["A3"].font = Font(name="Calibri", size=9.5, bold=True, color="1E3A8A")

    header_row = 5
    max_col = ws.max_column
    max_row = ws.max_row

    for c in range(1, max_col + 1):
        cell = ws.cell(header_row, c)
        col_name = str(cell.value or "")
        if col_name in col_color_map:
            cell.fill = PatternFill("solid", fgColor=col_color_map[col_name][0])
        else:
            cell.fill = navy_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[header_row].height = 28

    for r in range(header_row + 1, max_row + 1):
        first_val = str(ws.cell(r, 1).value or "")
        is_total = "TOTAL GERAL" in first_val.upper()
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            col_name = str(ws.cell(header_row, c).value or "")
            cell.border = border
            if is_total:
                cell.fill = total_fill
                cell.font = bold_font
            else:
                if col_name in col_color_map:
                    cell.fill = PatternFill("solid", fgColor=col_color_map[col_name][1])
                elif r % 2 == 1:
                    cell.fill = zebra_fill
                cell.font = body_font

            if highlight_red_col and col_name == highlight_red_col and str(cell.value) == "Abaixo do Mínimo":
                cell.font = red_font

            if c > 2 and (isinstance(cell.value, (int, float)) or str(cell.value).strip() == "-"):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for c in range(1, max_col + 1):
        col_letter = get_column_letter(c)
        max_len = 10
        for r in range(header_row, max_row + 1):
            val = str(ws.cell(r, c).value or "")
            max_len = max(max_len, min(len(val) + 3, 48))
        ws.column_dimensions[col_letter].width = max_len

    foot_row = max_row + 2
    if footer_note:
        ws.cell(foot_row, 1, footer_note)
        ws.cell(foot_row, 1).font = Font(name="Calibri", size=9, italic=True, color="475569")
        foot_row += 1
    ws.cell(foot_row, 1, "Report criado por Paulo H S Fernandes")
    ws.cell(foot_row, 1).font = Font(name="Calibri", size=9, bold=True, italic=True, color="1B365D")

    ws.freeze_panes = f"A{header_row + 1}"


def to_excel_bytes(
    sheets_dict: dict,
    green_cols=None,
    highlight_red_col=None,
    col_color_map=None,
    footer_note: str = "",
) -> bytes:
    """
    sheets_dict: {sheet_name: (df, title, subtitle, source_note) | (df, title, subtitle, source_note, sheet_footer)}
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name, item in sheets_dict.items():
        sheet_footer = footer_note
        if len(item) == 5:
            df, title, subtitle, source_note, extra_foot = item
            sheet_footer = f"{extra_foot} | {footer_note}" if (extra_foot and footer_note) else (extra_foot or footer_note)
        elif len(item) == 4:
            df, title, subtitle, source_note = item
        else:
            df, title, subtitle = item
            source_note = ""
        safe_name = str(sheet_name)[:31].replace("/", "-").replace(":", "-")
        ws = wb.create_sheet(title=safe_name)
        ws.append(list(df.columns))
        for row in df.itertuples(index=False):
            clean_row = [int(v) if isinstance(v, str) and v.isdigit() else v for v in row]
            ws.append(clean_row)
        _style_worksheet(
            ws, title, subtitle, source_note=source_note,
            green_cols=green_cols, highlight_red_col=highlight_red_col,
            col_color_map=col_color_map, footer_note=sheet_footer
        )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# EXPORTAÇÃO PDF (REPORTLAB)
# ---------------------------------------------------------------------------

def _get_pdf_styles():
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="InstHeader", fontName="Helvetica-Bold", fontSize=13,
        textColor=colors.HexColor("#1B365D"), spaceAfter=2
    ))
    styles.add(ParagraphStyle(
        name="SectionHeader", fontName="Helvetica-Bold", fontSize=10.5,
        textColor=colors.HexColor("#1B365D"), spaceBefore=10, spaceAfter=3
    ))
    styles.add(ParagraphStyle(
        name="InstSub", fontName="Helvetica", fontSize=8.5,
        textColor=colors.HexColor("#475569"), spaceAfter=2
    ))
    styles.add(ParagraphStyle(
        name="SourceNote", fontName="Helvetica-Bold", fontSize=8,
        textColor=colors.HexColor("#1E3A8A"), spaceAfter=6
    ))
    styles.add(ParagraphStyle(
        name="CellTxt", fontName="Helvetica", fontSize=7.5, leading=9,
        textColor=colors.HexColor("#111111")
    ))
    styles.add(ParagraphStyle(
        name="CellBold", fontName="Helvetica-Bold", fontSize=7.5, leading=9,
        textColor=colors.HexColor("#111111")
    ))
    styles.add(ParagraphStyle(
        name="CellRed", fontName="Helvetica-Bold", fontSize=7.5, leading=9,
        textColor=colors.HexColor("#B00020")
    ))
    styles.add(ParagraphStyle(
        name="HdrTxt", fontName="Helvetica-Bold", fontSize=7.2, leading=8.5,
        textColor=colors.white, alignment=TA_CENTER
    ))
    styles.add(ParagraphStyle(
        name="FootNote", fontName="Helvetica-Oblique", fontSize=7.5,
        textColor=colors.HexColor("#475569"), spaceBefore=6
    ))
    return styles


def _add_page_number(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.HexColor("#64748B"))
    dt_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    canvas.drawString(12 * mm, 8 * mm, f"Egas Moniz School of Health & Science — Emitido em {dt_str} | Report criado por Paulo H S Fernandes")
    canvas.drawRightString(doc.pagesize[0] - 12 * mm, 8 * mm, f"Página {doc.page}")
    canvas.restoreState()


def generate_pdf_report_1(
    df: pd.DataFrame,
    meta: dict,
    curso: str,
    awaiting_summary_df: pd.DataFrame | None = None,
    awaiting_cases_df: pd.DataFrame | None = None,
    awaiting_meta: dict | None = None,
) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(A4),
        leftMargin=10 * mm, rightMargin=10 * mm, topMargin=12 * mm, bottomMargin=14 * mm
    )
    styles = _get_pdf_styles()
    story = []

    hdr_r1 = meta.get("curso_header") or curso
    story.append(Paragraph(f"RELATÓRIO DE ATIVIDADES CLÍNICAS POR UC — {hdr_r1}", styles["InstHeader"]))
    story.append(Paragraph(
        f"<b>UC de referência:</b> {meta['uc_name']} &nbsp;|&nbsp; "
        f"<b>Período:</b> {meta['dt_start']} a {meta['dt_end']} &nbsp;|&nbsp; "
        f"<b>Atividades:</b> {meta['activities']}",
        styles["InstSub"]
    ))
    if meta.get("source_note"):
        story.append(Paragraph(meta["source_note"], styles["SourceNote"]))

    col_colors = get_report_1_col_colors()
    cols = list(df.columns)
    header_row = [Paragraph(c, styles["HdrTxt"]) for c in cols]
    table_data = [header_row]

    for _, r in df.iterrows():
        is_tot = str(r["Alunos"]) == "TOTAL GERAL"
        st_use = styles["CellBold"] if is_tot else styles["CellTxt"]
        row_cells = [Paragraph(str(r["Alunos"]), st_use)]
        for c in cols[1:]:
            row_cells.append(str(int(r[c])))
        table_data.append(row_cells)

    avail_w = landscape(A4)[0] - 20 * mm
    name_w = 46 * mm
    other_w = (avail_w - name_w) / max(1, len(cols) - 1)
    col_widths = [name_w] + [other_w] * (len(cols) - 1)

    t = Table(table_data, colWidths=col_widths, repeatRows=1)
    ts = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (1, 1), (-1, -1), 7.5),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    for idx, c in enumerate(cols):
        if c in col_colors:
            hdr_hex, cell_hex = col_colors[c]
            ts.append(("BACKGROUND", (idx, 0), (idx, 0), colors.HexColor(f"#{hdr_hex}")))
            ts.append(("BACKGROUND", (idx, 1), (idx, -2), colors.HexColor(f"#{cell_hex}")))

    t.setStyle(TableStyle(ts))
    story.append(t)
    story.append(Paragraph(
        "Legenda de Categorias: "
        "<font color='#1E6B38'><b>■ Verde — Espécie Pecuária</b></font> (Swine, Ovine, Bovine, Goat, Poultry) &nbsp;|&nbsp; "
        "<font color='#155E75'><b>■ Azul — Animais de Cia</b></font> (Dog, Cat, Exotic - Bird, Exotic - Others, Exotic - Rodents, Rabbit, Fish) &nbsp;|&nbsp; "
        "<font color='#9A5B13'><b>■ Âmbar — Equinos</b></font> (Equine).<br/>"
        "Nota: Contabilizados apenas registos com estado 'Approved' e excluídos os casos com Origem da atribuição 'direct_attribution'.",
        styles["FootNote"]
    ))

    if awaiting_summary_df is not None and not awaiting_summary_df.empty:
        story.append(Spacer(1, 4 * mm))
        story.append(Paragraph(
            f"SUB-REPORT — CASOS EM AWAITING_APPROVAL POR MONITOR / PROFESSOR "
            f"(Solicitado entre {meta['dt_start']} e {meta['dt_end']})",
            styles["SectionHeader"]
        ))
        if awaiting_meta and awaiting_meta.get("source_note"):
            story.append(Paragraph(awaiting_meta["source_note"], styles["InstSub"]))

        sum_cols = list(awaiting_summary_df.columns)
        sum_data = [[Paragraph(c, styles["HdrTxt"]) for c in sum_cols]]
        for _, r in awaiting_summary_df.iterrows():
            is_tot = str(r["Perfil"]) == "TOTAL GERAL"
            st_u = styles["CellBold"] if is_tot else styles["CellTxt"]
            sum_data.append([
                Paragraph(str(r[sum_cols[0]]), st_u),
                Paragraph(str(r[sum_cols[1]]), st_u),
                str(r[sum_cols[2]]),
                str(r[sum_cols[3]]),
            ])
        t_sum = Table(sum_data, colWidths=[avail_w * 0.16, avail_w * 0.44, avail_w * 0.16, avail_w * 0.24], repeatRows=1)
        t_sum.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
            ("ALIGN", (2, 1), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTSIZE", (2, 1), (-1, -1), 7.5),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(t_sum)

        if awaiting_cases_df is not None and not awaiting_cases_df.empty:
            story.append(Spacer(1, 3 * mm))
            c_cols = list(awaiting_cases_df.columns)
            c_data = [[Paragraph(c, styles["HdrTxt"]) for c in c_cols]]
            for _, r in awaiting_cases_df.iterrows():
                c_data.append([
                    Paragraph(str(r["Perfil"]), styles["CellBold"]),
                    Paragraph(str(r["Avaliador"]), styles["CellTxt"]),
                    Paragraph(str(r["Código do Log"]), styles["CellTxt"]),
                    Paragraph(str(r["Código do Caso"]), styles["CellTxt"]),
                    Paragraph(str(r["Estudante(s)"]), styles["CellTxt"]),
                    Paragraph(str(r["Subject"]), styles["CellTxt"]),
                    Paragraph(str(r["Atividade"]), styles["CellTxt"]),
                    Paragraph(str(r["Espécie(s)"]), styles["CellTxt"]),
                    str(r["Solicitado em"]),
                ])
            c_widths = [
                avail_w * 0.08, avail_w * 0.17, avail_w * 0.10, avail_w * 0.09,
                avail_w * 0.17, avail_w * 0.12, avail_w * 0.08, avail_w * 0.09, avail_w * 0.10
            ]
            t_cases = Table(c_data, colWidths=c_widths, repeatRows=1)
            t_cases.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("ALIGN", (-1, 1), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ]))
            story.append(t_cases)

    doc.build(story, onFirstPage=_add_page_number, onLaterPages=_add_page_number)
    return buf.getvalue()


def generate_pdf_report_2_3(df: pd.DataFrame, titulo: str, ref_date: date, grace_days: int, source_note: str = "") -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=portrait(A4),
        leftMargin=14 * mm, rightMargin=14 * mm, topMargin=14 * mm, bottomMargin=15 * mm
    )
    styles = _get_pdf_styles()
    story = []

    story.append(Paragraph(titulo, styles["InstHeader"]))
    story.append(Paragraph(
        f"<b>Data de referência do cálculo:</b> {ref_date.strftime('%d/%m/%Y')} &nbsp;|&nbsp; "
        f"<b>Carência aplicada:</b> {grace_days} dias (todos os cursos carregados)",
        styles["InstSub"]
    ))
    if source_note:
        story.append(Paragraph(source_note, styles["SourceNote"]))

    cols = list(df.columns)
    table_data = [[Paragraph(c, styles["HdrTxt"]) for c in cols]]
    for _, r in df.iterrows():
        is_tot = str(r["Nome"]) == "TOTAL GERAL"
        st_use = styles["CellBold"] if is_tot else styles["CellTxt"]
        table_data.append([
            Paragraph(str(r[cols[0]]), st_use),
            Paragraph(str(r[cols[1]]), st_use),
            str(r[cols[2]]),
            str(r[cols[3]]),
            str(r[cols[4]]),
        ])

    avail_w = portrait(A4)[0] - 28 * mm
    col_widths = [avail_w * 0.36, avail_w * 0.16, avail_w * 0.16, avail_w * 0.16, avail_w * 0.16]
    t = Table(table_data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
        ("ALIGN", (1, 1), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (1, 1), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(t)
    story.append(Paragraph(
        f"Observação: A coluna 'Pendentes (0 dias)' reflete todos os logs em estado AWAITING_APPROVAL sem decisão registada. "
        f"A coluna 'Em Atraso (> {grace_days} dias)' aplica o período de carência de {grace_days} dias após a solicitação de aprovação. "
        f"O 'Maior Atraso (dias)' corresponde ao caso mais antigo pendente de cada avaliador.",
        styles["FootNote"]
    ))
    doc.build(story, onFirstPage=_add_page_number, onLaterPages=_add_page_number)
    return buf.getvalue()


def generate_pdf_report_4_student(
    student_name: str,
    df_st: pd.DataFrame,
    curso: str,
    subject: str,
    only_below: bool,
    source_note: str = "",
    extra_subtitle: str = "",
    inherited_from_lcb: bool = False,
) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(A4),
        leftMargin=9 * mm, rightMargin=9 * mm, topMargin=11 * mm, bottomMargin=13 * mm
    )
    styles = _get_pdf_styles()
    story = []

    df_view = df_st[df_st["Status"] == "Abaixo do Mínimo"].copy() if only_below else df_st.copy()
    modo_txt = "Apenas competências abaixo do mínimo" if only_below else "Todas as competências avaliadas"

    curso_ano_4 = format_course_year_label(curso, subject)
    story.append(Paragraph(f"RELATÓRIO INDIVIDUAL DE COMPETÊNCIAS — {curso_ano_4}", styles["InstHeader"]))
    sub_line = (
        f"<b>Estudante:</b> {student_name} &nbsp;|&nbsp; "
        f"<b>Ano / Subject:</b> {format_subject_display(subject)} &nbsp;|&nbsp; "
        f"<b>Filtro:</b> {modo_txt}"
    )
    if extra_subtitle:
        sub_line += f" &nbsp;|&nbsp; <b>Critério:</b> {extra_subtitle}"
    story.append(Paragraph(sub_line, styles["InstSub"]))
    if inherited_from_lcb:
        story.append(Paragraph(f"<b>{LCB_INHERITED_NOTE_EN}</b>", styles["SourceNote"]))
    if source_note:
        story.append(Paragraph(source_note, styles["SourceNote"]))

    if df_view.empty:
        story.append(Paragraph("Nenhuma subcompetência pendente para os filtros selecionados.", styles["CellBold"]))
    else:
        sp_codes = [code for code, _, _ in REPORT_4_SPECIES_CODES]
        headers = ["Cód.", "Subcompetência", "Regra", "Mín.", "Obt.", "Total Bruto", "Blocos"] + sp_codes + ["Estado"]
        table_data = [[Paragraph(h, styles["HdrTxt"]) for h in headers]]

        for _, r in df_view.iterrows():
            is_low = r["Status"] == "Abaixo do Mínimo"
            st_state = styles["CellRed"] if is_low else styles["CellTxt"]
            row_cells = [
                Paragraph(str(r["Código"]), styles["CellBold"]),
                Paragraph(str(r["Subcompetência"]), styles["CellTxt"]),
                Paragraph(str(r["Regra Espécies"]), styles["CellTxt"]),
                str(r["Mínimo"]),
                str(r["Obtido"]),
                str(r.get("Total Bruto", r["Obtido"])),
                Paragraph(str(r["Progresso Blocos"]), styles["CellTxt"]),
            ]
            for sp_code in sp_codes:
                row_cells.append(str(r.get(sp_code, "-")))
            row_cells.append(Paragraph("Abaixo" if is_low else "OK", st_state))
            table_data.append(row_cells)

        avail_w = landscape(A4)[0] - 18 * mm
        w_cod = 13 * mm
        w_desc = 58 * mm
        w_reg = 26 * mm
        w_min = 11 * mm
        w_obt = 10 * mm
        w_bruto = 12 * mm
        w_blk = 32 * mm
        w_est = 13 * mm
        rem_w = avail_w - (w_cod + w_desc + w_reg + w_min + w_obt + w_bruto + w_blk + w_est)
        w_sp = rem_w / len(sp_codes)
        col_widths = [w_cod, w_desc, w_reg, w_min, w_obt, w_bruto, w_blk] + [w_sp] * len(sp_codes) + [w_est]

        t = Table(table_data, colWidths=col_widths, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
            ("ALIGN", (3, 1), (5, -1), "CENTER"),
            ("ALIGN", (7, 1), (-2, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTSIZE", (3, 1), (-2, -1), 6.6),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ("LEFTPADDING", (0, 0), (-1, -1), 2),
            ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ]))
        story.append(t)

    legend_parts = []
    if inherited_from_lcb:
        legend_parts.append(f"<b>{LCB_INHERITED_NOTE_EN}</b>")
    legend_parts.append(
        "<b>Legenda de Espécies:</b> "
        + " &nbsp;|&nbsp; ".join(f"<b>{code}</b> = {label}" for code, _, label in REPORT_4_SPECIES_CODES)
        + " &nbsp;|&nbsp; <b>Any</b> = Any specie &nbsp;|&nbsp; <b>-</b> = Espécie não aplicável à subcompetência.<br/>"
        "<b>Nota:</b> A coluna <b>Total Bruto</b> soma todas as competências realizadas sem levar em consideração os mínimos por espécie, "
        "ou seja, inclui espécies não consideradas para contagem daquela competência (enquanto <b>Obt.</b> soma apenas as espécies válidas para a regra)."
    )
    story.append(Paragraph("<br/>".join(legend_parts), styles["FootNote"]))

    doc.build(story, onFirstPage=_add_page_number, onLaterPages=_add_page_number)
    return buf.getvalue()


def generate_pdf_report_5(
    df: pd.DataFrame,
    curso: str,
    subject: str,
    source_note: str = "",
    extra_subtitle: str = "",
) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(A4),
        leftMargin=11 * mm, rightMargin=11 * mm, topMargin=12 * mm, bottomMargin=14 * mm
    )
    styles = _get_pdf_styles()
    story = []

    curso_ano_5 = format_course_year_label(curso, subject)
    story.append(Paragraph(f"RELATÓRIO GERENCIAL — COMPETÊNCIAS ABAIXO DO MÍNIMO ({curso_ano_5})", styles["InstHeader"]))
    sub_line_5 = f"<b>Curso:</b> {curso} &nbsp;|&nbsp; <b>Ano / Subject:</b> {format_subject_display(subject)}"
    if extra_subtitle:
        sub_line_5 += f" &nbsp;|&nbsp; <b>Critério:</b> {extra_subtitle}"
    story.append(Paragraph(sub_line_5, styles["InstSub"]))
    if source_note:
        story.append(Paragraph(source_note, styles["SourceNote"]))

    cols = ["Código", "Subcompetência", "Regra Espécies", "Mínimo", "Alunos Abaixo do Mínimo", "Total Alunos", "% Abaixo do Mínimo"]
    table_data = [[Paragraph(c, styles["HdrTxt"]) for c in cols]]

    for _, r in df.iterrows():
        table_data.append([
            Paragraph(str(r["Código"]), styles["CellBold"]),
            Paragraph(str(r["Subcompetência"]), styles["CellTxt"]),
            Paragraph(str(r["Regra Espécies"]), styles["CellTxt"]),
            str(r["Mínimo"]),
            str(r["Alunos Abaixo do Mínimo"]),
            str(r["Total Alunos"]),
            str(r["% Abaixo do Mínimo"]),
        ])

    avail_w = landscape(A4)[0] - 22 * mm
    col_widths = [
        avail_w * 0.08, avail_w * 0.40, avail_w * 0.18, avail_w * 0.08,
        avail_w * 0.09, avail_w * 0.08, avail_w * 0.09
    ]
    t = Table(table_data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
        ("ALIGN", (3, 1), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (3, 1), (-1, -1), 7.5),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(t)
    doc.build(story, onFirstPage=_add_page_number, onLaterPages=_add_page_number)
    return buf.getvalue()

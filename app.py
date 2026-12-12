# -*- coding: utf-8 -*-
"""
Plataforma de Emissão de Reports do Logbook (MIMV, LEV, LCB)
Egas Moniz School of Health & Science
"""

import io
import os
import json
import zipfile
from datetime import date, timedelta
import pandas as pd
import streamlit as st

from rules_data import (
    ALL_SPECIES,
    get_default_rules_list,
)
from report_generators import (
    LCB_INHERITED_NOTE_EN,
    SPECIES_LEGEND_TEXT,
    get_report_1_col_colors,
    format_subject_display,
    format_course_year_label,
    extract_date_from_filename,
    build_source_note,
    prepare_clinical_activities,
    prepare_clinical_awaiting_metadata,
    prepare_approval_control,
    prepare_subcompetences,
    merge_lcb_to_mimv_subcompetences,
    filter_sixth_year_cohort_subcompetences,
    build_report_1_uc,
    build_report_1_awaiting_subreport,
    build_report_2_3_delays,
    evaluate_student_competences,
    build_report_5_managerial,
    to_excel_bytes,
    generate_pdf_report_1,
    generate_pdf_report_2_3,
    generate_pdf_report_4_student,
    generate_pdf_report_5,
)

st.set_page_config(
    page_title="Report Logbook - Egas Moniz",
    page_icon="",
    layout="wide",
)

UC_CONFIG_FILE = "uc_config.json"
RULES_CONFIG_FILE = "competences_rules_custom.json"

DEFAULT_UC_ROWS = [
    {
        "Curso": "MIMV",
        "UC / Disciplina": "Clínica de Animais de Companhia I",
        "Ano / Subject": "5th Year Logbook",
        "Data Início": date(2026, 2, 1),
        "Data Fim": date(2026, 5, 31),
        "Espécies": "Dog, Cat, Rabbit, Exotic - Bird, Exotic - Rodents, Exotic - Others",
        "Atividades": "Clinical Case, direct_attribution",
    },
    {
        "Curso": "MIMV",
        "UC / Disciplina": "Clínica de Espécies Pecuárias e Equinos",
        "Ano / Subject": "5th Year Logbook",
        "Data Início": date(2026, 2, 1),
        "Data Fim": date(2026, 5, 31),
        "Espécies": "Equine, Bovine, Ovine, Goat, Swine, Poultry",
        "Atividades": "Clinical Case, Herd Case, direct_attribution",
    },
]


def load_uc_config() -> pd.DataFrame:
    if os.path.exists(UC_CONFIG_FILE):
        try:
            with open(UC_CONFIG_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            df = pd.DataFrame(raw)
            df["Data Início"] = pd.to_datetime(df["Data Início"]).dt.date
            df["Data Fim"] = pd.to_datetime(df["Data Fim"]).dt.date
            return df
        except Exception:
            pass
    return pd.DataFrame(DEFAULT_UC_ROWS)


def save_uc_config(df: pd.DataFrame):
    out = df.copy()
    out["Data Início"] = out["Data Início"].astype(str)
    out["Data Fim"] = out["Data Fim"].astype(str)
    with open(UC_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(out.to_dict(orient="records"), f, ensure_ascii=False, indent=2)


def load_rules_config() -> pd.DataFrame:
    if os.path.exists(RULES_CONFIG_FILE):
        try:
            with open(RULES_CONFIG_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            return pd.DataFrame(raw)
        except Exception:
            pass
    return pd.DataFrame(get_default_rules_list())


def save_rules_config(df: pd.DataFrame):
    with open(RULES_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(df.to_dict(orient="records"), f, ensure_ascii=False, indent=2)


def detect_course_from_filename(filename: str) -> str:
    up = filename.upper()
    for c in ("MIMV", "LEV", "LCB"):
        if c in up:
            return c
    return "MIMV"


# ---------------------------------------------------------------------------
# SIDEBAR CARREGAMENTO DE FICHEIROS CSV POR CURSO
# ---------------------------------------------------------------------------

st.sidebar.title("Base de Dados (CSVs)")
st.sidebar.caption(
    "Carregue os ficheiros CSV exportados da plataforma (com data `dd_mm_aaaa` no nome). "
    "Se o nome contiver **MIMV**, **LEV** ou **LCB**, o curso será identificado automaticamente."
)

uploaded_files = st.sidebar.file_uploader(
    "Selecione os CSVs (approval-control, clinical-activities, sub-competences)",
    type=["csv"],
    accept_multiple_files=True,
)


@st.cache_data(show_spinner="A processar ficheiro CSV...")
def parse_uploaded_csv_cached(file_bytes: bytes, fname: str, course_choice: str):
    """Lê e normaliza o CSV em cache para evitar reprocessamento de ficheiros grandes (>100 MB) a cada clique."""
    header_df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig", nrows=0)
    cols_clean = [str(c).replace("\ufeff", "").strip().strip('"') for c in header_df.columns]

    if "Perfil do Aprovador" in cols_clean or "Sub-aprovador (Monitor)" in cols_clean:
        raw_df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig")
        return "app", "Approval Control", prepare_approval_control(raw_df, course_choice, source_filename=fname)
    elif "ID Case Instance" in cols_clean or "Data da Atividade" in cols_clean:
        raw_df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig")
        return "act", "Clinical Activities", prepare_clinical_activities(raw_df, course_choice, source_filename=fname)
    elif "Código da Subcompetência" in cols_clean:
        needed_cols = [
            c for c in header_df.columns
            if str(c).replace("\ufeff", "").strip().strip('"') in {
                "Nome", "Código da Subcompetência", "Espécie", "Subject", "Origem da atribuição", "Criação do log"
            }
        ]
        raw_df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig", usecols=needed_cols)
        return "sub", "Sub-Competences", prepare_subcompetences(raw_df, course_choice, source_filename=fname)
    else:
        return "unknown", "Desconhecido", pd.DataFrame()


@st.cache_data(show_spinner="A indexar casos AWAITING_APPROVAL...")
def parse_uploaded_csv_awaiting_cached(file_bytes: bytes, fname: str, course_choice: str) -> pd.DataFrame:
    header_df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig", nrows=0)
    cols_clean = [str(c).replace("\ufeff", "").strip().strip('"') for c in header_df.columns]
    if "ID Case Instance" in cols_clean or "Data da Atividade" in cols_clean:
        raw_df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig")
        return prepare_clinical_awaiting_metadata(raw_df, course_choice, source_filename=fname)
    return pd.DataFrame()


act_list = []
act_await_list = []
app_list = []
sub_list = []
file_summary = []

if uploaded_files:
    seen_files = set()
    for idx_up, up in enumerate(uploaded_files):
        fname = up.name
        if fname in seen_files:
            st.sidebar.warning(f"Ficheiro duplicado ignorado: {fname}")
            continue
        seen_files.add(fname)

        detected_course = detect_course_from_filename(fname)
        _, ext_str = extract_date_from_filename(fname)
        course_choice = st.sidebar.selectbox(
            f"Curso de: {fname}",
            options=["MIMV", "LEV", "LCB"],
            index=["MIMV", "LEV", "LCB"].index(detected_course),
            key=f"crs_{idx_up}_{fname}",
        )
        try:
            kind, label_tipo, norm_df = parse_uploaded_csv_cached(up.getvalue(), fname, course_choice)
            if kind == "app":
                app_list.append(norm_df)
                file_summary.append((fname, course_choice, label_tipo, len(norm_df), ext_str))
            elif kind == "act":
                act_list.append(norm_df)
                aw_meta_df = parse_uploaded_csv_awaiting_cached(up.getvalue(), fname, course_choice)
                if not aw_meta_df.empty:
                    act_await_list.append(aw_meta_df)
                file_summary.append((fname, course_choice, label_tipo, len(norm_df), ext_str))
            elif kind == "sub":
                sub_list.append(norm_df)
                file_summary.append((fname, course_choice, label_tipo, len(norm_df), ext_str))
            else:
                st.sidebar.warning(f"Estrutura não reconhecida em: {fname}")
        except Exception as e:
            st.sidebar.error(f"Erro ao ler {fname}: {e}")

df_act_all = pd.concat(act_list, ignore_index=True) if act_list else pd.DataFrame()
df_act_await_all = pd.concat(act_await_list, ignore_index=True) if act_await_list else pd.DataFrame()
df_app_all = pd.concat(app_list, ignore_index=True) if app_list else pd.DataFrame()
df_sub_all = pd.concat(sub_list, ignore_index=True) if sub_list else pd.DataFrame()

if file_summary:
    st.sidebar.markdown("---")
    st.sidebar.subheader("Ficheiros Ativos")
    for fn, crs, tipo, cnt, d_str in file_summary:
        dt_tag = f" | Extraído: `{d_str}`" if d_str else ""
        st.sidebar.markdown(f"- **{crs}** | {tipo} ({cnt} reg.){dt_tag}")


# ---------------------------------------------------------------------------
# PÁGINA PRINCIPAL E AVISOS METODOLÓGICOS
# ---------------------------------------------------------------------------

st.title("Plataforma de Emissão de Reports do Logbook")

with st.expander("Notas Metodológicas e Exceções Configuradas (Ler antes da emissão)", expanded=True):
    st.markdown(
        """
**Report 1 (Unidades Curriculares):** Contabiliza registos com estado **Approved** excluindo os casos com **Origem da atribuição == `direct_attribution`**, desdobrando os estudantes quando registados em grupo. Inclui também o **sub-report de casos em `AWAITING_APPROVAL` por Monitor e Professor** com base em **Solicitado para Aprovação em** no intervalo selecionado e contagem de `Código do Log` únicos. As colunas de espécies e respetivos somatórios de categoria são sombreadas por cor: **Verde — Espécie Pecuária** (`Swine`, `Ovine`, `Bovine`, `Goat`, `Poultry`), **Azul — Animais de Cia** (`Dog`, `Cat`, `Exotic - Bird`, `Exotic - Others`, `Exotic - Rodents`, `Rabbit`, `Fish`) e **Âmbar — Equinos** (`Equine`).

**Reports 2 e 3 (Monitores e Professores em Atraso):** Considera todos os cursos carregados (`MIMV`, `LEV`, `LCB`) onde `Estado do Log == AWAITING_APPROVAL` e o avaliador ainda não registou decisão. Usa por padrão a **data de extração do ficheiro** (`dd_mm_aaaa`) como data de referência e apresenta **Pendentes (0 dias)** vs. **Em Atraso (> 3 dias de carência)**, além do **Maior Atraso (dias)**.

**Reports 4 e 5 (Competências e Mínimos):** Aplicam-se as regras oficiais do catálogo a todos os anos curriculares, com as seguintes exceções definidas pela coordenação:
1. **`2-US02` (*Echographic examination training on a phantom - Skill LAB*):** Desconsiderada da avaliação.
2. **`3-Su12` a `3-Su17` (*Suturas / QE*):** Desconsideradas até definição específica de registo.
3. **`3-Su01` (*Preparing and sterilizing surgical instruments and equipment*):** Mantida sem mínimo definido até segunda ordem (não gera pendência).
4. **Registos curriculares (`UC01`-`UC63`) e dissecções (`3-Diss1`-`3-Diss7`):** Não entram na matriz de subcompetências clínicas.
5. **Transição LCB → MIMV:** Para alunos que passam de **LCB** para **MIMV** (presentes no MIMV a partir do 4.º ano), as competências adquiridas até o 3.º ano de **LCB** somam-se às competências no **MIMV**.
6. **Coorte 6.º Ano (apenas MIMV - 5.º ano no ano letivo anterior):** Identifica estudantes com `5th Year Logbook` ou `5th Year Specialization Logbook` no ano letivo anterior (`01/09/2025` a `31/07/2026`) e contabiliza o acumulado até `31/07/2026` + 7 dias (`07/08/2026`), incluindo `direct_attribution`.
        """
    )

tabs = st.tabs([
    "1. Report por UC",
    "2. Monitores em Atraso",
    "3. Professores em Atraso",
    "4. Competências por Aluno",
    "5. Gerencial (Abaixo do Mínimo)",
    "6. Parâmetros (UCs & Mínimos)",
])


# ===========================================================================
# TAB 1: REPORT PARA UNIDADES CURRICULARES
# ===========================================================================
with tabs[0]:
    st.subheader("1. Report por Unidade Curricular (Período, Espécies e Atividades)")
    if df_act_all.empty:
        st.info("Carregue pelo menos um ficheiro **clinical-activities** na barra lateral para gerar este report.")
    else:
        uc_df = load_uc_config()
        cursos_disp = sorted(df_act_all["Curso_Tag"].unique().tolist())
        curso_r1 = st.selectbox("Curso", cursos_disp, key="r1_curso")
        df_act_curso = df_act_all[df_act_all["Curso_Tag"] == curso_r1].copy()
        uc_curso = uc_df[uc_df["Curso"] == curso_r1].reset_index(drop=True)

        use_preset = st.checkbox("Selecionar configuração a partir da Tabela de UCs", value=not uc_curso.empty)
        all_activities_avail = sorted(df_act_curso["Atividade"].dropna().unique().tolist())
        all_subjects_avail = sorted(df_act_curso["Subject"].dropna().unique().tolist())

        if use_preset and not uc_curso.empty:
            uc_idx = st.selectbox(
                "UC de referência para o Report",
                options=range(len(uc_curso)),
                format_func=lambda i: f"{uc_curso.loc[i, 'UC / Disciplina']} ({uc_curso.loc[i, 'Data Início'].strftime('%d-%m-%Y')} a {uc_curso.loc[i, 'Data Fim'].strftime('%d-%m-%Y')})",
            )
            row_uc = uc_curso.loc[uc_idx]
            uc_name = str(row_uc["UC / Disciplina"])
            dt_ini_default = row_uc["Data Início"]
            dt_fim_default = row_uc["Data Fim"]
            sp_default = [s.strip() for s in str(row_uc["Espécies"]).split(",") if s.strip() in ALL_SPECIES]
            act_default = [a.strip() for a in str(row_uc["Atividades"]).split(",") if a.strip() in all_activities_avail]
            subj_default = [str(row_uc["Ano / Subject"]).strip()] if str(row_uc["Ano / Subject"]).strip() in all_subjects_avail else []
        else:
            uc_idx = "manual"
            uc_name = st.text_input("UC de referência para o Report", value="Unidade Curricular")
            dt_ini_default = date(2026, 2, 1)
            dt_fim_default = date.today()
            sp_default = list(ALL_SPECIES)
            act_default = all_activities_avail
            subj_default = []

        c_dt1, c_dt2 = st.columns(2)
        dt_ini = c_dt1.date_input("De (dd-mm-aaaa)", value=dt_ini_default, format="DD-MM-YYYY", key=f"r1_ini_{curso_r1}_{uc_idx}")
        dt_fim = c_dt2.date_input("Até (dd-mm-aaaa)", value=dt_fim_default, format="DD-MM-YYYY", key=f"r1_fim_{curso_r1}_{uc_idx}")

        col_f1, col_f2, col_f3 = st.columns(3)
        sel_subjects = col_f1.multiselect("Ano / Subject (opcional)", all_subjects_avail, default=subj_default, key="r1_subj")
        sel_species = col_f2.multiselect("Espécies a contabilizar", ALL_SPECIES, default=sp_default, key="r1_sp")
        sel_activities = col_f3.multiselect("Atividades a considerar", all_activities_avail, default=act_default, key="r1_act")

        col_exp1, col_exp2 = st.columns(2)
        want_pdf_1 = col_exp1.checkbox("Exportar PDF", value=True, key="r1_pdf")
        want_xlsx_1 = col_exp2.checkbox("Exportar Excel (.xlsx)", value=False, key="r1_xlsx")

        if st.button("Gerar Report 1 (UC)", type="primary"):
            res_uc, meta_uc = build_report_1_uc(
                df_act_curso,
                uc_name=uc_name,
                dt_start=dt_ini,
                dt_end=dt_fim,
                selected_species=sel_species,
                selected_activities=sel_activities,
                subject_filter=sel_subjects,
            )

            df_aw_sum, df_aw_cases, aw_meta = build_report_1_awaiting_subreport(
                df_act_await_meta=df_act_await_all,
                df_app_all=df_app_all,
                curso_tag=curso_r1,
                dt_start=dt_ini,
                dt_end=dt_fim,
                selected_species=sel_species,
                selected_activities=sel_activities,
                subject_filter=sel_subjects,
            )

            safe_uc = uc_name.replace(" ", "_")[:30]
            pdf_bytes = None
            if want_pdf_1:
                pdf_bytes = generate_pdf_report_1(
                    res_uc,
                    meta_uc,
                    curso_r1,
                    awaiting_summary_df=df_aw_sum if not df_aw_sum.empty else None,
                    awaiting_cases_df=df_aw_cases if not df_aw_cases.empty else None,
                    awaiting_meta=aw_meta,
                )

            xlsx_bytes = None
            if want_xlsx_1:
                sheets_r1 = {
                    "Report UC": (
                        res_uc,
                        f"RELATÓRIO DE ATIVIDADES CLÍNICAS POR UC — {meta_uc['curso_header']}",
                        f"UC de referência: {uc_name} | Período: {meta_uc['dt_start']} a {meta_uc['dt_end']} | Atividades: {meta_uc['activities']}",
                        meta_uc["source_note"],
                        "Nota: Casos com Origem da atribuição 'direct_attribution' não entram neste report.",
                    )
                }
                if not df_aw_sum.empty:
                    sheets_r1["AWAITING Resumo"] = (
                        df_aw_sum,
                        f"SUB-REPORT AWAITING_APPROVAL (RESUMO) — {meta_uc['curso_header']}",
                        f"Solicitado para Aprovação em: {meta_uc['dt_start']} a {meta_uc['dt_end']} | Atividades: {meta_uc['activities']}",
                        aw_meta.get("source_note", meta_uc["source_note"]),
                    )
                if not df_aw_cases.empty:
                    sheets_r1["AWAITING Casos"] = (
                        df_aw_cases,
                        f"SUB-REPORT AWAITING_APPROVAL (CASOS) — {meta_uc['curso_header']}",
                        f"Solicitado para Aprovação em: {meta_uc['dt_start']} a {meta_uc['dt_end']} | Atividades: {meta_uc['activities']}",
                        aw_meta.get("source_note", meta_uc["source_note"]),
                    )
                xlsx_bytes = to_excel_bytes(
                    sheets_r1,
                    col_color_map=get_report_1_col_colors(),
                )

            st.session_state["r1_result"] = {
                "res_uc": res_uc,
                "meta_uc": meta_uc,
                "df_aw_sum": df_aw_sum,
                "df_aw_cases": df_aw_cases,
                "aw_meta": aw_meta,
                "safe_uc": safe_uc,
                "curso_r1": curso_r1,
                "pdf_bytes": pdf_bytes,
                "xlsx_bytes": xlsx_bytes,
            }

        if "r1_result" in st.session_state and st.session_state["r1_result"]:
            r1_res = st.session_state["r1_result"]
            res_uc = r1_res["res_uc"]
            meta_uc = r1_res["meta_uc"]
            df_aw_sum = r1_res["df_aw_sum"]
            df_aw_cases = r1_res["df_aw_cases"]
            aw_meta = r1_res["aw_meta"]

            st.caption(meta_uc["source_note"])
            st.markdown(
                f"**Resumo da Extração:** `{meta_uc['logs_approved']}` logs *Approved* "
                f"(excluídos registos com Origem da atribuição `direct_attribution`)"
            )

            col_colors_r1 = get_report_1_col_colors()

            def _style_r1_preview(df_in):
                styles_df = pd.DataFrame("", index=df_in.index, columns=df_in.columns)
                for col_name, (_, cell_hex) in col_colors_r1.items():
                    if col_name in styles_df.columns:
                        styles_df[col_name] = f"background-color: #{cell_hex}; color: #111111;"
                if not styles_df.empty and str(df_in.iloc[-1]["Alunos"]) == "TOTAL GERAL":
                    styles_df.iloc[-1, :] = "background-color: #D9E2EC; color: #111111; font-weight: bold;"
                return styles_df

            st.dataframe(res_uc.style.apply(_style_r1_preview, axis=None), width="stretch", hide_index=True)
            st.caption("Nota: Casos com Origem da atribuição 'direct_attribution' não entram neste report.")

            st.markdown("---")
            st.markdown("### Sub-report: Casos em `AWAITING_APPROVAL` por Monitor e Professor")
            st.caption(
                f"Critério: `Estado do Log == AWAITING_APPROVAL`, **Solicitado para Aprovação em** entre "
                f"`{meta_uc['dt_start']}` e `{meta_uc['dt_end']}`, contagem por `Código do Log` único e filtros ativos do Report 1."
            )
            if not aw_meta.get("has_app_data", False):
                st.info("Carregue um ficheiro **approval-control** na barra lateral para listar os casos em `AWAITING_APPROVAL` por monitor e professor.")
            elif df_aw_sum.empty:
                st.info("Nenhum caso em `AWAITING_APPROVAL` encontrado para o intervalo de solicitação e filtros selecionados.")
            else:
                if aw_meta.get("source_note"):
                    st.caption(aw_meta["source_note"])
                st.markdown("**Quantidade de casos (`Código do Log` únicos) por Monitor / Professor:**")
                st.dataframe(df_aw_sum, width="stretch", hide_index=True)
                st.markdown("**Lista de casos em `AWAITING_APPROVAL`:**")
                st.dataframe(df_aw_cases, width="stretch", hide_index=True)

            st.caption("Report criado por Paulo H S Fernandes")

            if r1_res.get("pdf_bytes"):
                st.download_button(
                    "Baixar PDF - Report UC",
                    data=r1_res["pdf_bytes"],
                    file_name=f"Report_UC_{r1_res['curso_r1']}_{r1_res['safe_uc']}.pdf",
                    mime="application/pdf",
                    key="dl_r1_pdf",
                )
            if r1_res.get("xlsx_bytes"):
                st.download_button(
                    "Baixar Excel (.xlsx) - Report UC",
                    data=r1_res["xlsx_bytes"],
                    file_name=f"Report_UC_{r1_res['curso_r1']}_{r1_res['safe_uc']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_r1_xlsx",
                )


# ===========================================================================
# TAB 2: MONITORES DO HVUEM EM ATRASO
# ===========================================================================
with tabs[1]:
    st.subheader("2. Report de Monitores do HVUEM em Atraso (Todos os Cursos)")
    if df_app_all.empty:
        st.info("Carregue pelo menos um ficheiro **approval-control** na barra lateral.")
    else:
        ext_dates_2 = [d for d in df_app_all["Extraction_Date"].dropna().unique()]
        default_ref_2 = max(ext_dates_2) if ext_dates_2 else date.today()
        files_key_2 = "_".join(sorted(df_app_all["Source_File"].unique()))

        c1, c2 = st.columns(2)
        ref_dt_2 = c1.date_input(
            "Data de referência para contagem de atraso (padrão: data de extração do ficheiro)",
            value=default_ref_2,
            format="DD-MM-YYYY",
            key=f"r2_dt_{files_key_2}",
        )
        grace_2 = c2.number_input("Dias de carência", min_value=0, max_value=30, value=3, key="r2_grace")

        ce1, ce2 = st.columns(2)
        want_pdf_2 = ce1.checkbox("Exportar PDF", value=True, key="r2_pdf")
        want_xlsx_2 = ce2.checkbox("Exportar Excel (.xlsx)", value=False, key="r2_xlsx")

        if st.button("Gerar Report 2 (Monitores)", type="primary"):
            df_mon, src_note_2 = build_report_2_3_delays(
                df_app_all, perfil="MONITOR", ref_date=ref_dt_2, grace_days=int(grace_2)
            )
            st.caption(src_note_2)
            st.dataframe(df_mon, width="stretch", hide_index=True)
            st.caption("Report criado por Paulo H S Fernandes")

            if want_pdf_2:
                pdf_b2 = generate_pdf_report_2_3(
                    df_mon,
                    "REPORT DE MONITORES DO HVUEM EM ATRASO",
                    ref_dt_2,
                    int(grace_2),
                    source_note=src_note_2,
                )
                st.download_button(
                    "Baixar PDF - Monitores em Atraso",
                    data=pdf_b2,
                    file_name=f"Report_Monitores_Atraso_{ref_dt_2.strftime('%d-%m-%Y')}.pdf",
                    mime="application/pdf",
                )
            if want_xlsx_2:
                xlsx_b2 = to_excel_bytes({
                    "Monitores em Atraso": (
                        df_mon,
                        "REPORT DE MONITORES DO HVUEM EM ATRASO",
                        f"Data de referência: {ref_dt_2.strftime('%d/%m/%Y')} | Carência: {int(grace_2)} dias (Todos os cursos)",
                        src_note_2,
                    )
                })
                st.download_button(
                    "Baixar Excel (.xlsx) - Monitores em Atraso",
                    data=xlsx_b2,
                    file_name=f"Report_Monitores_Atraso_{ref_dt_2.strftime('%d-%m-%Y')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )


# ===========================================================================
# TAB 3: PROFESSORES EM ATRASO
# ===========================================================================
with tabs[2]:
    st.subheader("3. Report de Professores em Atraso (Todos os Cursos - Com e Sem Monitor Somados)")
    if df_app_all.empty:
        st.info("Carregue pelo menos um ficheiro **approval-control** na barra lateral.")
    else:
        ext_dates_3 = [d for d in df_app_all["Extraction_Date"].dropna().unique()]
        default_ref_3 = max(ext_dates_3) if ext_dates_3 else date.today()
        files_key_3 = "_".join(sorted(df_app_all["Source_File"].unique()))

        c1, c2 = st.columns(2)
        ref_dt_3 = c1.date_input(
            "Data de referência para contagem de atraso (padrão: data de extração do ficheiro)",
            value=default_ref_3,
            format="DD-MM-YYYY",
            key=f"r3_dt_{files_key_3}",
        )
        grace_3 = c2.number_input("Dias de carência", min_value=0, max_value=30, value=3, key="r3_grace")

        ce1, ce2 = st.columns(2)
        want_pdf_3 = ce1.checkbox("Exportar PDF", value=True, key="r3_pdf")
        want_xlsx_3 = ce2.checkbox("Exportar Excel (.xlsx)", value=False, key="r3_xlsx")

        if st.button("Gerar Report 3 (Professores)", type="primary"):
            df_prof, src_note_3 = build_report_2_3_delays(
                df_app_all, perfil="TEACHER", ref_date=ref_dt_3, grace_days=int(grace_3)
            )
            st.caption(src_note_3)
            st.dataframe(df_prof, width="stretch", hide_index=True)
            st.caption("Report criado por Paulo H S Fernandes")

            if want_pdf_3:
                pdf_b3 = generate_pdf_report_2_3(
                    df_prof,
                    "REPORT DE PROFESSORES EM ATRASO (LOGBOOK)",
                    ref_dt_3,
                    int(grace_3),
                    source_note=src_note_3,
                )
                st.download_button(
                    "Baixar PDF - Professores em Atraso",
                    data=pdf_b3,
                    file_name=f"Report_Professores_Atraso_{ref_dt_3.strftime('%d-%m-%Y')}.pdf",
                    mime="application/pdf",
                )
            if want_xlsx_3:
                xlsx_b3 = to_excel_bytes({
                    "Professores em Atraso": (
                        df_prof,
                        "REPORT DE PROFESSORES EM ATRASO (LOGBOOK)",
                        f"Data de referência: {ref_dt_3.strftime('%d/%m/%Y')} | Carência: {int(grace_3)} dias (Todos os cursos)",
                        src_note_3,
                    )
                })
                st.download_button(
                    "Baixar Excel (.xlsx) - Professores em Atraso",
                    data=xlsx_b3,
                    file_name=f"Report_Professores_Atraso_{ref_dt_3.strftime('%d-%m-%Y')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )


# ===========================================================================
# TAB 4: COMPETÊNCIAS ADQUIRIDAS POR ALUNO
# ===========================================================================
with tabs[3]:
    st.subheader("4. Número de Competências Adquiridas por Aluno (Curso / Ano)")
    if df_sub_all.empty:
        st.info("Carregue pelo menos um ficheiro **sub-competences-student-subject** na barra lateral.")
    else:
        rules_df = load_rules_config()
        cursos_4 = sorted(df_sub_all["Curso_Tag"].unique().tolist())

        c1, c2, c3 = st.columns(3)
        curso_4 = c1.selectbox("Curso", cursos_4, key="r4_curso")

        somar_lcb_4 = False
        qtd_transf_4 = 0
        inherited_students_4 = set()
        if curso_4 == "MIMV":
            somar_lcb_4 = st.checkbox(
                "Somar competências até o 3.º ano de LCB para alunos que transitaram para o MIMV (4.º ano em diante)",
                value=True,
                key="r4_somar_lcb",
            )
            if somar_lcb_4:
                df_sub_base_4, qtd_transf_4, inherited_students_4 = merge_lcb_to_mimv_subcompetences(df_sub_all)
                df_sub_c4 = df_sub_base_4[df_sub_base_4["Curso_Tag"] == "MIMV"]
                if qtd_transf_4 > 0:
                    st.caption(f"Transição LCB → MIMV ativa: {qtd_transf_4} registo(s) até o 3.º ano de LCB somados.")
            else:
                df_sub_c4 = df_sub_all[df_sub_all["Curso_Tag"] == curso_4]
        else:
            df_sub_c4 = df_sub_all[df_sub_all["Curso_Tag"] == curso_4]

        opcoes_criterio_4 = ["Ano / Subject (padrão)"]
        if curso_4 == "MIMV":
            opcoes_criterio_4.append("6.º Ano (5.º ano no ano letivo anterior - corte +7 dias)")
        criterio_4 = c2.radio(
            "Critério de seleção / recorte",
            options=opcoes_criterio_4,
            key=f"r4_criterio_{curso_4}",
        )

        origens_4 = sorted(df_sub_c4["Origem_Clean"].unique().tolist())
        sel_orig_4 = c3.multiselect("Origem da atribuição", origens_4, default=origens_4, key="r4_orig")

        sel_subj_4 = []
        extra_sub_4 = ""
        if curso_4 == "MIMV" and criterio_4.startswith("6.º Ano"):
            d_c4_1, d_c4_2, d_c4_3 = st.columns(3)
            dt_c4_ini = d_c4_1.date_input("Início 5.º ano (ano letivo anterior)", value=date(2025, 9, 1), format="DD-MM-YYYY", key="r4_c6_ini")
            dt_c4_fim = d_c4_2.date_input("Fim 5.º ano (ano letivo anterior)", value=date(2026, 7, 31), format="DD-MM-YYYY", key="r4_c6_fim")
            dt_c4_corte = d_c4_3.date_input("Corte acumulado (+7 dias)", value=date(2026, 7, 31) + timedelta(days=7), format="DD-MM-YYYY", key="r4_c6_corte")

            students_4, df_sub_6_4 = filter_sixth_year_cohort_subcompetences(
                df_sub_c4,
                cohort_start=dt_c4_ini,
                cohort_end=dt_c4_fim,
                cutoff_date=dt_c4_corte,
                cohort_subjects=["5th Year Logbook", "5th Year Specialization Logbook"],
            )
            df_sub_s4 = df_sub_6_4[df_sub_6_4["Origem_Clean"].isin(sel_orig_4)]
            sel_subj_4 = ["6th Year (Cohort 5th Year)"]
            extra_sub_4 = (
                f"Coorte 6.º Ano MIMV (5th Year Logbook / 5th Year Specialization Logbook em "
                f"{dt_c4_ini.strftime('%d/%m/%Y')}–{dt_c4_fim.strftime('%d/%m/%Y')}) | "
                f"Acumulado até {dt_c4_corte.strftime('%d/%m/%Y')} (+7 dias) + direct_attribution"
            )
            if somar_lcb_4 and qtd_transf_4 > 0:
                extra_sub_4 += " | + LCB (até 3.º ano)"
            st.caption(f"Critério ativo: {extra_sub_4} | Alunos na coorte: {len(students_4)}")
        else:
            subjects_4 = [
                s for s in sorted(df_sub_c4["Subject_Clean"].unique().tolist())
                if s and s.lower() != "nan"
            ]
            sel_subj_4 = st.multiselect(
                "Ano / Subject (opcional - vazio = acumulado geral)",
                subjects_4,
                default=[],
                key="r4_subj",
            )
            if sel_subj_4:
                cumul_4 = st.checkbox(
                    "Considerar histórico acumulado do estudante (inclui anos anteriores e atribuições diretas sem Subject)",
                    value=True,
                    key="r4_cumul",
                )
                students_4 = sorted([
                    n for n in df_sub_c4[df_sub_c4["Subject_Clean"].isin(sel_subj_4)]["Nome_Clean"].unique().tolist()
                    if n and n.lower() != "nan"
                ])
                if cumul_4:
                    df_sub_s4 = df_sub_c4[df_sub_c4["Origem_Clean"].isin(sel_orig_4)]
                else:
                    df_sub_s4 = df_sub_c4[
                        (df_sub_c4["Subject_Clean"].isin(sel_subj_4 + [""])) &
                        (df_sub_c4["Origem_Clean"].isin(sel_orig_4))
                    ]
            else:
                students_4 = sorted([
                    n for n in df_sub_c4["Nome_Clean"].unique().tolist()
                    if n and n.lower() != "nan"
                ])
                df_sub_s4 = df_sub_c4[df_sub_c4["Origem_Clean"].isin(sel_orig_4)]

        if curso_4 == "MIMV" and somar_lcb_4 and qtd_transf_4 > 0 and not extra_sub_4:
            extra_sub_4 = "Inclui competências até o 3.º ano de LCB para alunos no MIMV (4.º ano em diante)"

        src_note_4 = build_source_note(df_sub_c4)
        subj_tag_4 = "_".join(sel_subj_4).replace(" ", "_") if sel_subj_4 else "Acumulado"
        subj_disp_4 = extra_sub_4 if extra_sub_4 else format_subject_display(sel_subj_4)

        modo_4 = st.radio(
            "Conteúdo do relatório por aluno:",
            options=["Apenas competências que ainda NÃO atingiram o mínimo", "Todas as competências (obtidas e não obtidas)"],
            horizontal=True,
            key="r4_modo",
        )
        only_below_4 = modo_4.startswith("Apenas")

        sel_students_4 = st.multiselect(
            "Selecione os alunos (vazio = todos os alunos do filtro)",
            options=students_4,
            default=students_4[:1] if students_4 else [],
            key="r4_students",
        )
        target_students_4 = sel_students_4 if sel_students_4 else students_4

        ce1, ce2 = st.columns(2)
        want_pdf_4 = ce1.checkbox("Exportar PDF (ZIP se múltiplos alunos)", value=True, key="r4_pdf")
        want_xlsx_4 = ce2.checkbox("Exportar Excel (.xlsx - 1 aba por aluno)", value=False, key="r4_xlsx")

        if st.button("Gerar Report 4 (Por Aluno)", type="primary"):
            if not target_students_4:
                st.warning("Nenhum estudante encontrado para os filtros aplicados.")
            else:
                with st.spinner(f"A calcular competências de {len(target_students_4)} estudante(s)..."):
                    eval_dict = evaluate_student_competences(df_sub_s4, target_students_4, rules_df)
                    r4_payload = {
                        "eval_dict": eval_dict,
                        "target_students": list(target_students_4),
                        "inherited_students": set(inherited_students_4),
                        "curso": curso_4,
                        "sel_subj": list(sel_subj_4),
                        "subj_tag": subj_tag_4,
                        "subj_disp": subj_disp_4,
                        "extra_sub": extra_sub_4,
                        "only_below": only_below_4,
                        "modo": modo_4,
                        "src_note": src_note_4,
                        "pdf_bytes": None,
                        "pdf_filename": None,
                        "pdf_label": None,
                        "pdf_mime": None,
                        "xlsx_bytes": None,
                        "xlsx_filename": None,
                    }
                    if want_pdf_4:
                        if len(target_students_4) == 1:
                            st_single = target_students_4[0]
                            r4_payload["pdf_bytes"] = generate_pdf_report_4_student(
                                st_single, eval_dict[st_single], curso_4, sel_subj_4, only_below_4,
                                source_note=src_note_4, extra_subtitle=extra_sub_4,
                                inherited_from_lcb=(st_single in inherited_students_4),
                            )
                            r4_payload["pdf_filename"] = f"Competencias_{curso_4}_{st_single.replace(' ', '_')}.pdf"
                            r4_payload["pdf_label"] = f"Baixar PDF - {st_single}"
                            r4_payload["pdf_mime"] = "application/pdf"
                        else:
                            zip_buf = io.BytesIO()
                            prog_bar = st.progress(0, text=f"A gerar PDFs individuais (0/{len(target_students_4)})...")
                            total_st = len(target_students_4)
                            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                for idx_st, st_name in enumerate(target_students_4, 1):
                                    pdf_st = generate_pdf_report_4_student(
                                        st_name, eval_dict[st_name], curso_4, sel_subj_4, only_below_4,
                                        source_note=src_note_4, extra_subtitle=extra_sub_4,
                                        inherited_from_lcb=(st_name in inherited_students_4),
                                    )
                                    safe_st = st_name.replace(" ", "_").replace("/", "-")
                                    zf.writestr(f"{curso_4}_{subj_tag_4}_{safe_st}.pdf", pdf_st)
                                    if idx_st % 5 == 0 or idx_st == total_st:
                                        prog_bar.progress(
                                            idx_st / total_st,
                                            text=f"A gerar PDFs individuais ({idx_st}/{total_st})..."
                                        )
                            prog_bar.empty()
                            r4_payload["pdf_bytes"] = zip_buf.getvalue()
                            r4_payload["pdf_filename"] = f"Competencias_{curso_4}_{subj_tag_4}.zip"
                            r4_payload["pdf_label"] = f"Baixar ZIP com {total_st} PDFs Individuais"
                            r4_payload["pdf_mime"] = "application/zip"

                    if want_xlsx_4:
                        with st.spinner("A gerar ficheiro Excel (.xlsx)..."):
                            sheets = {}
                            for st_name in target_students_4:
                                df_s = eval_dict[st_name]
                                if only_below_4:
                                    df_s = df_s[df_s["Status"] == "Abaixo do Mínimo"]
                                is_inh = st_name in inherited_students_4
                                sheets[st_name] = (
                                    df_s,
                                    f"COMPETÊNCIAS INDIVIDUAIS ({format_course_year_label(curso_4, sel_subj_4)}) — {st_name}",
                                    f"Curso: {curso_4} | Ano / Subject: {subj_disp_4} | Filtro: {modo_4}",
                                    src_note_4,
                                    LCB_INHERITED_NOTE_EN if is_inh else "",
                                )
                            r4_payload["xlsx_bytes"] = to_excel_bytes(
                                sheets,
                                highlight_red_col="Status",
                                footer_note=f"{SPECIES_LEGEND_TEXT} | - = Espécie não aplicável à subcompetência. | Nota: A coluna Total Bruto soma todas as competências realizadas sem levar em consideração os mínimos por espécie, ou seja, inclui espécies não consideradas para contagem daquela competência.",
                            )
                            r4_payload["xlsx_filename"] = f"Competencias_Alunos_{curso_4}_{subj_tag_4}.xlsx"

                    st.session_state["r4_result"] = r4_payload

        if "r4_result" in st.session_state and st.session_state["r4_result"]:
            r4_res = st.session_state["r4_result"]
            dl_cols = st.columns(2)
            if r4_res.get("pdf_bytes"):
                dl_cols[0].download_button(
                    r4_res["pdf_label"],
                    data=r4_res["pdf_bytes"],
                    file_name=r4_res["pdf_filename"],
                    mime=r4_res["pdf_mime"],
                    key="dl_r4_pdf",
                )
            if r4_res.get("xlsx_bytes"):
                dl_cols[1].download_button(
                    "Baixar Excel (.xlsx) - Competências por Aluno",
                    data=r4_res["xlsx_bytes"],
                    file_name=r4_res["xlsx_filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_r4_xlsx",
                )

            eval_dict_view = r4_res["eval_dict"]
            students_view = r4_res["target_students"]
            inherited_view = r4_res.get("inherited_students", set())
            preview_st = st.selectbox(
                "Pré-visualizar estudante na grelha abaixo:",
                options=students_view,
                index=0,
                key="r4_preview_student",
            )
            df_preview = eval_dict_view[preview_st]
            if r4_res["only_below"]:
                df_preview = df_preview[df_preview["Status"] == "Abaixo do Mínimo"]
            st.caption(r4_res["src_note"])
            if r4_res.get("extra_sub"):
                st.caption(f"Critério: {r4_res['extra_sub']}")
            if preview_st in inherited_view:
                st.info(LCB_INHERITED_NOTE_EN)
            st.caption(f"Pré-visualização: **{preview_st}** ({len(df_preview)} linhas)")
            st.dataframe(df_preview, width="stretch", hide_index=True)
            if preview_st in inherited_view:
                st.caption(LCB_INHERITED_NOTE_EN)
            st.caption(f"{SPECIES_LEGEND_TEXT} | - = Espécie não aplicável à subcompetência. | Nota: A coluna Total Bruto soma todas as competências realizadas sem levar em consideração os mínimos por espécie, ou seja, inclui espécies não consideradas para contagem daquela competência.")
            st.caption("Report criado por Paulo H S Fernandes")


# ===========================================================================
# TAB 5: REPORT GERENCIAL (COMPETÊNCIAS ABAIXO DO MÍNIMO)
# ===========================================================================
with tabs[4]:
    st.subheader("5. Report Gerencial - Competências Abaixo do Mínimo por Curso / Ano")
    if df_sub_all.empty:
        st.info("Carregue pelo menos um ficheiro **sub-competences-student-subject** na barra lateral.")
    else:
        rules_df = load_rules_config()
        cursos_5 = sorted(df_sub_all["Curso_Tag"].unique().tolist())

        c1, c2 = st.columns(2)
        curso_5 = c1.selectbox("Curso", cursos_5, key="r5_curso")

        somar_lcb_5 = False
        qtd_transf_5 = 0
        if curso_5 == "MIMV":
            somar_lcb_5 = st.checkbox(
                "Somar competências até o 3.º ano de LCB para alunos que transitaram para o MIMV (4.º ano em diante)",
                value=True,
                key="r5_somar_lcb",
            )
            if somar_lcb_5:
                df_sub_base_5, qtd_transf_5, _ = merge_lcb_to_mimv_subcompetences(df_sub_all)
                df_sub_c5 = df_sub_base_5[df_sub_base_5["Curso_Tag"] == "MIMV"]
                if qtd_transf_5 > 0:
                    st.caption(f"Transição LCB → MIMV ativa: {qtd_transf_5} registo(s) até o 3.º ano de LCB somados.")
            else:
                df_sub_c5 = df_sub_all[df_sub_all["Curso_Tag"] == curso_5]
        else:
            df_sub_c5 = df_sub_all[df_sub_all["Curso_Tag"] == curso_5]

        opcoes_criterio_5 = ["Ano / Subject (padrão)"]
        if curso_5 == "MIMV":
            opcoes_criterio_5.append("6.º Ano (5.º ano no ano letivo anterior - corte +7 dias)")
        criterio_5 = c2.radio(
            "Critério de seleção / recorte",
            options=opcoes_criterio_5,
            key=f"r5_criterio_{curso_5}",
        )

        sel_subj_5 = []
        extra_sub_5 = ""
        students_5 = []
        df_sub_s5 = pd.DataFrame()
        if curso_5 == "MIMV" and criterio_5.startswith("6.º Ano"):
            d_c5_1, d_c5_2, d_c5_3 = st.columns(3)
            dt_c5_ini = d_c5_1.date_input("Início 5.º ano (ano letivo anterior)", value=date(2025, 9, 1), format="DD-MM-YYYY", key="r5_c6_ini")
            dt_c5_fim = d_c5_2.date_input("Fim 5.º ano (ano letivo anterior)", value=date(2026, 7, 31), format="DD-MM-YYYY", key="r5_c6_fim")
            dt_c5_corte = d_c5_3.date_input("Corte acumulado (+7 dias)", value=date(2026, 7, 31) + timedelta(days=7), format="DD-MM-YYYY", key="r5_c6_corte")

            students_5, df_sub_s5 = filter_sixth_year_cohort_subcompetences(
                df_sub_c5,
                cohort_start=dt_c5_ini,
                cohort_end=dt_c5_fim,
                cutoff_date=dt_c5_corte,
                cohort_subjects=["5th Year Logbook", "5th Year Specialization Logbook"],
            )
            sel_subj_5 = ["6th Year (Cohort 5th Year)"]
            extra_sub_5 = (
                f"Coorte 6.º Ano MIMV (5th Year Logbook / 5th Year Specialization Logbook em "
                f"{dt_c5_ini.strftime('%d/%m/%Y')}–{dt_c5_fim.strftime('%d/%m/%Y')}) | "
                f"Acumulado até {dt_c5_corte.strftime('%d/%m/%Y')} (+7 dias) + direct_attribution"
            )
            if somar_lcb_5 and qtd_transf_5 > 0:
                extra_sub_5 += " | + LCB (até 3.º ano)"
            st.caption(f"Critério ativo: {extra_sub_5} | Alunos na coorte: {len(students_5)}")
        else:
            subjects_5 = [
                s for s in sorted(df_sub_c5["Subject_Clean"].unique().tolist())
                if s and s.lower() != "nan"
            ]
            sel_subj_5 = st.multiselect(
                "Ano / Subject (opcional - vazio = acumulado geral)",
                subjects_5,
                default=[],
                key="r5_subj",
            )
            if sel_subj_5:
                cumul_5 = st.checkbox(
                    "Considerar histórico acumulado dos estudantes (inclui anos anteriores e atribuições diretas sem Subject)",
                    value=True,
                    key="r5_cumul",
                )
            else:
                cumul_5 = True

        if curso_5 == "MIMV" and somar_lcb_5 and qtd_transf_5 > 0 and not extra_sub_5:
            extra_sub_5 = "Inclui competências até o 3.º ano de LCB para alunos no MIMV (4.º ano em diante)"

        src_note_5 = build_source_note(df_sub_c5)
        subj_tag_5 = "_".join(sel_subj_5).replace(" ", "_") if sel_subj_5 else "Acumulado"
        subj_disp_5 = extra_sub_5 if extra_sub_5 else format_subject_display(sel_subj_5)

        ce1, ce2 = st.columns(2)
        want_pdf_5 = ce1.checkbox("Exportar PDF", value=True, key="r5_pdf")
        want_xlsx_5 = ce2.checkbox("Exportar Excel (.xlsx)", value=False, key="r5_xlsx")

        if st.button("Gerar Report 5 (Gerencial)", type="primary"):
            if not (curso_5 == "MIMV" and criterio_5.startswith("6.º Ano")):
                if sel_subj_5:
                    students_5 = sorted([
                        n for n in df_sub_c5[df_sub_c5["Subject_Clean"].isin(sel_subj_5)]["Nome_Clean"].unique().tolist()
                        if n and n.lower() != "nan"
                    ])
                    if cumul_5:
                        df_sub_s5 = df_sub_c5
                    else:
                        df_sub_s5 = df_sub_c5[df_sub_c5["Subject_Clean"].isin(sel_subj_5 + [""])]
                else:
                    students_5 = sorted([
                        n for n in df_sub_c5["Nome_Clean"].unique().tolist()
                        if n and n.lower() != "nan"
                    ])
                    df_sub_s5 = df_sub_c5

            eval_dict_5 = evaluate_student_competences(df_sub_s5, students_5, rules_df)
            df_ger = build_report_5_managerial(eval_dict_5, curso_5, sel_subj_5)

            st.caption(src_note_5)
            if extra_sub_5:
                st.caption(f"Critério: {extra_sub_5}")
            st.dataframe(df_ger, width="stretch", hide_index=True)
            st.caption("Report criado por Paulo H S Fernandes")

            if want_pdf_5 and not df_ger.empty:
                pdf_b5 = generate_pdf_report_5(
                    df_ger, curso_5, sel_subj_5, source_note=src_note_5, extra_subtitle=extra_sub_5
                )
                st.download_button(
                    "Baixar PDF - Report Gerencial",
                    data=pdf_b5,
                    file_name=f"Report_Gerencial_Competencias_{curso_5}_{subj_tag_5}.pdf",
                    mime="application/pdf",
                )
            if want_xlsx_5 and not df_ger.empty:
                xlsx_b5 = to_excel_bytes({
                    "Gerencial Abaixo Mínimo": (
                        df_ger,
                        f"RELATÓRIO GERENCIAL - COMPETÊNCIAS ABAIXO DO MÍNIMO ({format_course_year_label(curso_5, sel_subj_5)})",
                        f"Curso: {curso_5} | Ano / Subject: {subj_disp_5} | Total de alunos avaliados: {len(students_5)}",
                        src_note_5,
                    )
                })
                st.download_button(
                    "Baixar Excel (.xlsx) - Report Gerencial",
                    data=xlsx_b5,
                    file_name=f"Report_Gerencial_Competencias_{curso_5}_{subj_tag_5}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )


# ===========================================================================
# TAB 6: PARÂMETROS EDITÁVEIS (TABELA DE UCS E CATÁLOGO DE MÍNIMOS)
# ===========================================================================
with tabs[5]:
    st.subheader("6. Parametrização de Unidades Curriculares e Mínimos de Competências")

    st.markdown("### A. Tabela de Unidades Curriculares (Report 1)")
    st.caption(
        "Configure aqui as UCs com período de início/fim, espécies e atividades. "
        "Separe múltiplas espécies ou atividades por vírgula."
    )
    uc_current = load_uc_config()
    uc_edited = st.data_editor(
        uc_current,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "Curso": st.column_config.SelectboxColumn("Curso", options=["MIMV", "LEV", "LCB"], required=True),
            "Data Início": st.column_config.DateColumn("Data Início", format="DD/MM/YYYY"),
            "Data Fim": st.column_config.DateColumn("Data Fim", format="DD/MM/YYYY"),
        },
        key="editor_uc",
    )
    if st.button("Guardar Tabela de UCs"):
        save_uc_config(uc_edited)
        st.success("Configuração de UCs guardada com sucesso.")

    st.markdown("---")
    st.markdown("### B. Catálogo Oficial de Competências e Mínimos (Reports 4 e 5)")
    st.caption(
        "Use '/' para espécies alternativas (OU) e '+' para blocos cumulativos (E). "
        "Ex.: `D/C + R/ExB/ExRo/ExO/F` com mínimo `3+3`. "
        "Altere o Estado para `Ativa` quando definir o mínimo de `3-Su01`."
    )
    rules_current = load_rules_config()
    rules_edited = st.data_editor(
        rules_current,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "Estado": st.column_config.SelectboxColumn(
                "Estado",
                options=["Ativa", "Desconsiderada", "Sem mínimo definido"],
                required=True,
            ),
        },
        key="editor_rules",
    )
    c_r1, c_r2 = st.columns(2)
    if c_r1.button("Guardar Regras de Competências"):
        save_rules_config(rules_edited)
        st.success("Catálogo de competências atualizado.")
    if c_r2.button("Repor Catálogo Oficial (Competencias.pdf)"):
        default_df = pd.DataFrame(get_default_rules_list())
        save_rules_config(default_df)
        st.success("Catálogo oficial reposto.")

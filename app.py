from __future__ import annotations

import os
import base64
import re
import shutil
import subprocess
import tempfile
from copy import deepcopy
from datetime import date
from io import BytesIO
from pathlib import Path
from typing import Iterable

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

APP_DIR = Path(__file__).parent
TEMPLATE_CANDIDATES = [
    APP_DIR / 'template.docx',
    APP_DIR / 'Relatorio_Inspecao_TEMPLATE.docx',
]
DEFAULT_TEMPLATE_PATH = next((p for p in TEMPLATE_CANDIDATES if p.exists()), TEMPLATE_CANDIDATES[0])



def _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada=None):
    """Substitui texto em parágrafos mesmo quando o Word divide texto em runs."""
    if not paragraph.runs:
        return
    original = "".join(run.text for run in paragraph.runs)
    if not original:
        return

    new = original
    for old, val in replacements.items():
        new = new.replace(old, str(val))

    if n_contratada:
        new = re.sub(r"RI-MEC-\d{3}-\d{2}", str(n_contratada), new)

    if new != original:
        paragraph.runs[0].text = new
        for run in paragraph.runs[1:]:
            run.text = ""


def _replace_table_text_keep_style(table, replacements, n_contratada=None):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada)
            for nested_table in cell.tables:
                _replace_table_text_keep_style(nested_table, replacements, n_contratada)


def replace_everywhere_keep_template(doc, replacements, n_contratada=None):
    """Substitui no corpo, cabeçalho, rodapé e tabelas mantendo o template."""
    for paragraph in doc.paragraphs:
        _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada)
    for table in doc.tables:
        _replace_table_text_keep_style(table, replacements, n_contratada)

    for section in doc.sections:
        parts = [
            section.header, section.first_page_header, section.even_page_header,
            section.footer, section.first_page_footer, section.even_page_footer
        ]
        for part in parts:
            for paragraph in part.paragraphs:
                _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada)
            for table in part.tables:
                _replace_table_text_keep_style(table, replacements, n_contratada)


LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================
# Utilitários de preservação DOCX

LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================

def _copy_rpr_from_first_run(paragraph: Paragraph):
    for r in paragraph.runs:
        if r._r.rPr is not None:
            return deepcopy(r._r.rPr)
    return None


def _clear_paragraph_runs_keep_ppr(paragraph: Paragraph) -> None:
    p = paragraph._p
    for child in list(p):
        if child.tag != qn('w:pPr'):
            p.remove(child)


def set_paragraph_text_keep_format(paragraph: Paragraph, text: str, copy_run_format: bool = True) -> None:
    """Substitui o texto preservando pPr, estilo, recuos, outlineLvl e espaçamentos do template."""
    rpr = _copy_rpr_from_first_run(paragraph) if copy_run_format else None
    _clear_paragraph_runs_keep_ppr(paragraph)

    parts = str(text).split('\n')
    for i, part in enumerate(parts):
        if i > 0:
            br = paragraph.add_run()
            br.add_break()
        if part:
            run = paragraph.add_run(part)
            if rpr is not None:
                run._r.insert(0, deepcopy(rpr))


def set_cell_text_keep_format(cell, text: str) -> None:
    """Atualiza uma célula sem mexer na geometria/tabela do template."""
    paragraph = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    set_paragraph_text_keep_format(paragraph, text)
    # Remove parágrafos extras deixados por cell.text antigo, se houver.
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)


def iter_unique_cells(table):
    seen = set()
    for row in table.rows:
        for cell in row.cells:
            key = id(cell._tc)
            if key not in seen:
                seen.add(key)
                yield cell


def find_paragraph(doc: Document, contains: str) -> Paragraph | None:
    for p in doc.paragraphs:
        if contains in p.text:
            return p
    return None


def paragraph_after(paragraph: Paragraph, skip_empty: bool = False) -> Paragraph | None:
    el = paragraph._element.getnext()
    while el is not None:
        if el.tag == qn('w:p'):
            p = Paragraph(el, paragraph._parent)
            if not skip_empty or p.text.strip():
                return p
        el = el.getnext()
    return None


def insert_paragraph_after(paragraph: Paragraph, source_paragraph: Paragraph | None = None) -> Paragraph:
    new_p = OxmlElement('w:p')
    if source_paragraph is not None and source_paragraph._p.pPr is not None:
        new_p.append(deepcopy(source_paragraph._p.pPr))
    paragraph._p.addnext(new_p)
    return Paragraph(new_p, paragraph._parent)


def copy_paragraph_after(paragraph: Paragraph, source_paragraph: Paragraph) -> Paragraph:
    new_el = deepcopy(source_paragraph._p)
    paragraph._p.addnext(new_el)
    return Paragraph(new_el, paragraph._parent)


def make_field_update_on_open(doc: Document) -> None:
    settings = doc.settings._element
    update = settings.find(qn('w:updateFields'))
    if update is None:
        update = OxmlElement('w:updateFields')
        settings.append(update)
    update.set(qn('w:val'), 'true')


def format_date_br(d: date | str) -> str:
    if hasattr(d, 'strftime'):
        return d.strftime('%d/%m/%Y')
    return str(d)


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[^A-Za-z0-9._-]+', '_', name.strip())
    return name or 'relatorio_inspecao'



LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================
# Preenchimento do template

LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================

def fill_header(doc: Document, dados: dict) -> None:
    header = doc.sections[0].header
    for table in header.tables:
        for cell in iter_unique_cells(table):
            txt = cell.text
            if 'CLASSIFICAÇÃO' in txt:
                set_cell_text_keep_format(cell, f"CLASSIFICAÇÃO\n{dados['classificacao']}")
            elif 'Nº VALE' in txt:
                set_cell_text_keep_format(cell, f"Nº VALE\n{dados['n_vale'] or '-'}")
            elif 'Nº (CONTRATADA)' in txt:
                set_cell_text_keep_format(cell, f"Nº (CONTRATADA)\n{dados['n_contratada'] or '-'}")
            elif 'REV.' in txt:
                set_cell_text_keep_format(cell, f"REV.\n{dados['rev']}")
            elif 'RELÁTORI' in txt or 'RELATÓRIO INSPEÇÃO ENGENHARIA/QUALIDADE' in txt:
                linhas = [
                    dados['fase_projeto'],
                    dados['area_projeto'],
                    dados['sub_area'],
                    dados['nome_projeto'],
                ]
                if dados.get('pep_ls'):
                    linhas.append(dados['pep_ls'])
                linhas.append('RELATÓRIO INSPEÇÃO ENGENHARIA/QUALIDADE')
                set_cell_text_keep_format(cell, '\n'.join(linhas))
            elif 'EXTRATORES DE METAL - S11D' in txt or 'PROJETO E SE' in txt or 'EXTRATOR' in txt:
                # Célula do título superior direito.
                set_cell_text_keep_format(cell, dados['titulo_cabecalho'])


def fill_revision_table(doc: Document, dados: dict) -> None:
    if not doc.tables:
        return
    table = doc.tables[0]
    if len(table.rows) < 5:
        return
    row = table.rows[4]
    # Índices conforme a tabela original, mantendo mesclas do Word.
    values = {
        0: dados['rev'],
        1: dados['te'],
        2: dados['desc_rev'],
        5: dados['por'],
        6: dados['ver'],
        7: dados['apr'],
        8: dados['aut'],
        9: dados['data_rev'],
    }
    written = set()
    for idx, val in values.items():
        if idx < len(row.cells):
            cell = row.cells[idx]
            key = id(cell._tc)
            if key not in written:
                set_cell_text_keep_format(cell, val)
                written.add(key)


def add_photo_after(doc: Document, after_paragraph: Paragraph, image_bytes: bytes, caption: str, width_cm: float = 13.2) -> Paragraph:
    p_img = insert_paragraph_after(after_paragraph)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p_img.add_run()
    run.add_picture(BytesIO(image_bytes), width=Cm(width_cm))

    p_cap = insert_paragraph_after(p_img)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_cap.add_run(caption)
    r.italic = True
    return p_cap


def image_to_png_bytes(uploaded_file) -> bytes:
    img = Image.open(uploaded_file).convert('RGB')
    out = BytesIO()
    img.save(out, format='PNG')
    return out.getvalue()


def fill_body(doc: Document, dados: dict, situacoes: list[dict]) -> None:
    # 1. Identificação
    p_ident = find_paragraph(doc, 'Data:')
    if p_ident:
        set_paragraph_text_keep_format(
            p_ident,
            f"Data: {dados['data_inspecao']}\nTipo de Atividade: {dados['tipo_atividade']}\nÁrea: {dados['area_inspecao']}"
        )

    p_obj_h = find_paragraph(doc, '2. OBJETIVO')
    p_obj = paragraph_after(p_obj_h, skip_empty=True) if p_obj_h else None
    if p_obj:
        set_paragraph_text_keep_format(p_obj, dados['objetivo'])

    p_esc_h = find_paragraph(doc, '3. ESCOPO DA INSPEÇÃO')
    p_esc = paragraph_after(p_esc_h, skip_empty=True) if p_esc_h else None
    if p_esc:
        set_paragraph_text_keep_format(p_esc, dados['escopo'])

    # Situações: usa o par título e o par detalhe existentes como molde.
    p_nc_h = find_paragraph(doc, '4. REGISTRO DAS NÃO CONFORMIDADES')
    if not p_nc_h:
        return
    p_sit_template = paragraph_after(p_nc_h, skip_empty=True)
    p_det_template = paragraph_after(p_sit_template, skip_empty=True) if p_sit_template else None
    if not p_sit_template or not p_det_template:
        return

    current = p_det_template
    for i, sit in enumerate(situacoes, start=1):
        titulo = sit.get('titulo') or f'Situação {i:02d}'
        title_text = f" Situação {i:02d} – {titulo}"
        detail_text = (
            f"Descrição Técnica: {sit.get('descricao','')}\n"
            f"Impacto: {sit.get('impacto','')}\n"
            f"Recomendação: {sit.get('recomendacao','')}\n"
        )

        if i == 1:
            p_sit = p_sit_template
            p_det = p_det_template
            set_paragraph_text_keep_format(p_sit, title_text)
            set_paragraph_text_keep_format(p_det, detail_text)
            current = p_det
        else:
            p_sit = copy_paragraph_after(current, p_sit_template)
            set_paragraph_text_keep_format(p_sit, title_text)
            p_det = copy_paragraph_after(p_sit, p_det_template)
            set_paragraph_text_keep_format(p_det, detail_text)
            current = p_det

        fotos = sit.get('fotos') or []
        captions = sit.get('captions') or []
        if fotos:
            # Pequeno título de fotos usando a mesma base de parágrafo do template.
            p_foto_titulo = insert_paragraph_after(current, source_paragraph=p_sit_template)
            set_paragraph_text_keep_format(p_foto_titulo, f" Registros Fotográficos – Situação {i:02d}")
            current = p_foto_titulo
            for j, f in enumerate(fotos, start=1):
                caption = captions[j-1] if j-1 < len(captions) and captions[j-1].strip() else f"Foto {j} – Situação {i:02d}"
                try:
                    img_bytes = image_to_png_bytes(f)
                    current = add_photo_after(doc, current, img_bytes, caption)
                except Exception as e:
                    p_err = insert_paragraph_after(current)
                    set_paragraph_text_keep_format(p_err, f"[Falha ao inserir foto {j}: {e}]")
                    current = p_err

    p_ana_h = find_paragraph(doc, '5. ANÁLISE TÉCNICA GERAL')
    p_ana = paragraph_after(p_ana_h, skip_empty=True) if p_ana_h else None
    if p_ana:
        set_paragraph_text_keep_format(p_ana, dados['analise'])

    p_conc_h = find_paragraph(doc, '6. CONCLUSÃO')
    p_conc = paragraph_after(p_conc_h, skip_empty=True) if p_conc_h else None
    if p_conc:
        set_paragraph_text_keep_format(p_conc, dados['conclusao'])


def build_docx(template_path: Path, dados: dict, situacoes: list[dict], out_dir: Path) -> Path:
    doc = Document(str(template_path))
    fill_header(doc, dados)
    fill_revision_table(doc, dados)
    fill_body(doc, dados, situacoes)
    make_field_update_on_open(doc)
    filename = sanitize_filename(dados['n_contratada'] or 'relatorio_inspecao') + '.docx'
    out_path = out_dir / filename
    doc.save(out_path)
    return out_path



LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================
# Conversão PDF

LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================

def find_libreoffice() -> str | None:
    candidates = [
        shutil.which('libreoffice'),
        shutil.which('soffice'),
        '/usr/bin/libreoffice',
        '/usr/bin/soffice',
    ]
    for c in candidates:
        if c and Path(c).exists():
            return c
    return None


def convert_to_pdf(docx_path: Path, out_dir: Path) -> tuple[Path | None, str | None]:
    soffice = find_libreoffice()
    if not soffice:
        return None, 'LibreOffice não encontrado no ambiente. O DOCX foi gerado; para PDF, publique com packages.txt contendo libreoffice.'
    env = os.environ.copy()
    env['HOME'] = str(out_dir)
    profile = out_dir / 'lo-profile'
    cmd = [
        soffice,
        f'-env:UserInstallation=file://{profile}',
        '--headless',
        '--convert-to',
        'pdf',
        '--outdir',
        str(out_dir),
        str(docx_path),
    ]
    try:
        res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=120, env=env)
    except Exception as e:
        return None, f'Erro ao converter para PDF: {e}'
    pdf_path = out_dir / (docx_path.stem + '.pdf')
    if pdf_path.exists() and pdf_path.stat().st_size > 0:
        return pdf_path, None
    return None, f'Falha ao converter para PDF. Saída: {res.stdout} {res.stderr}'



LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================
# Interface Streamlit

LOGO_PATH = APP_DIR / "plangecon_logo.png"

def img_to_base64(path):
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")

def render_custom_css():
    st.markdown("""
    <style>
    .stApp {background: linear-gradient(180deg, #eef3f8 0%, #f7f9fb 100%);}
    .block-container{padding-top:1.2rem;padding-bottom:2rem;max-width:1200px;}
    .hero-wrap{background: linear-gradient(135deg, #0f2940 0%, #143c5e 55%, #184f77 100%);
        border-radius:18px;padding:26px 28px 22px 28px;margin-bottom:18px;
        box-shadow:0 10px 26px rgba(15,41,64,.18);border:1px solid rgba(255,255,255,.08);}
    .hero-top{display:flex;align-items:center;justify-content:space-between;gap:18px;flex-wrap:wrap;}
    .hero-title{color:#ffffff;font-weight:800;font-size:2rem;line-height:1.1;margin:0;}
    .hero-sub{color:rgba(255,255,255,.86);font-size:1rem;margin-top:8px;}
    .hero-chip-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:18px;}
    .hero-chip{background:rgba(255,255,255,.10);color:#ffffff;border:1px solid rgba(255,255,255,.12);
        border-radius:999px;padding:7px 12px;font-size:.86rem;font-weight:600;}
    .hero-logo{background:rgba(255,255,255,.96);border-radius:14px;padding:12px 14px;
        box-shadow:0 6px 18px rgba(0,0,0,.16);min-width:170px;text-align:center;}
    .section-card{background:#ffffff;border:1px solid #d9e2ec;border-radius:16px;padding:18px 18px 8px 18px;
        box-shadow:0 6px 20px rgba(15,41,64,.06);margin-bottom:14px;}
    .section-title{color:#143c5e;font-size:1.08rem;font-weight:800;margin-bottom:4px;}
    .section-sub{color:#5b7083;font-size:.92rem;margin-bottom:12px;}
    .mini-badge{display:inline-block;background:#eaf2f8;color:#143c5e;font-weight:700;font-size:.78rem;
        border-radius:999px;padding:4px 10px;margin-bottom:8px;border:1px solid #d6e3ef;}
    .status-panel{background: linear-gradient(180deg, #ffffff 0%, #f9fbfd 100%);border:1px solid #d9e2ec;
        border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(15,41,64,.05);}
    .status-grid{display:grid;grid-template-columns: repeat(3, minmax(0,1fr));gap:10px;margin-top:10px;}
    .status-item{background:#f4f8fb;border:1px solid #e1ebf3;border-radius:14px;padding:12px 14px;}
    .status-item-label{color:#6d7f8e;font-size:.78rem;font-weight:700;text-transform:uppercase;}
    .status-item-value{color:#143c5e;font-size:1.1rem;font-weight:800;margin-top:4px;}
    div[data-baseweb="tab-list"]{gap:8px;}
    button[data-baseweb="tab"]{background:#edf3f8 !important;border:1px solid #d9e2ec !important;border-radius:12px !important;padding:8px 14px !important;}
    button[data-baseweb="tab"][aria-selected="true"]{background:#143c5e !important;color:#fff !important;border-color:#143c5e !important;}
    div.stButton > button {border-radius: 12px;border: 1px solid #143c5e;font-weight: 700;padding: .65rem 1rem;}
    div.stDownloadButton > button {border-radius: 12px;font-weight: 700;padding: .65rem 1rem;}
    div[data-testid="stFileUploader"]{background:#f8fbfd;border:1px dashed #b8cad9;border-radius:14px;padding:8px;}
    .stAlert{border-radius:14px;}
    @media (max-width: 900px){.status-grid{grid-template-columns:1fr;}.hero-title{font-size:1.55rem;}.hero-top{align-items:flex-start;}}
    </style>
    """, unsafe_allow_html=True)

def render_hero():
    logo_b64 = img_to_base64(LOGO_PATH)
    logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="max-width:220px; width:100%; height:auto;">' if logo_b64 else '<div style="font-weight:800;color:#143c5e;">PLANGECON</div>'
    st.markdown(f"""
    <div class="hero-wrap">
      <div class="hero-top">
        <div>
          <div class="hero-title">Relatório de Inspeção<br>Engenharia / Qualidade</div>
          <div class="hero-sub">Aplicativo técnico com visual corporativo de engenharia, geração de PDF e inclusão de fotos por situação.</div>
          <div class="hero-chip-row">
            <div class="hero-chip">Template oficial preservado</div>
            <div class="hero-chip">Fotos por não conformidade</div>
            <div class="hero-chip">DOCX + PDF</div>
          </div>
        </div>
        <div class="hero-logo">{logo_html}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

def open_section(title, subtitle, badge=None):
    badge_html = f'<div class="mini-badge">{badge}</div>' if badge else ""
    st.markdown(
        f'<div class="section-card">{badge_html}<div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>',
        unsafe_allow_html=True
    )

def close_section():
    st.markdown("</div>", unsafe_allow_html=True)

# ==============================

st.set_page_config(page_title='Relatório de Inspeção', page_icon='📝', layout='wide')
st.title('📝 Relatório de Inspeção - Engenharia / Qualidade')
st.caption('Versão fiel ao template: o app preserva o DOCX original e altera apenas os campos preenchidos.')

with st.sidebar:
    st.header('Template')
    uploaded_template = st.file_uploader('Usar outro template .docx', type=['docx'], accept_multiple_files=False)
    st.caption('Opcional. Se não enviar outro, o app usa o template.docx que está no GitHub.')
    st.divider()
    st.info('Suba no GitHub: app.py, requirements.txt, packages.txt e template.docx na tela principal do repositório.')

# Salva template enviado temporariamente ou usa o padrão do repositório.
template_path = DEFAULT_TEMPLATE_PATH
if uploaded_template is not None:
    tmp_tpl_dir = Path(tempfile.mkdtemp())
    template_path = tmp_tpl_dir / 'template_usuario.docx'
    template_path.write_bytes(uploaded_template.getvalue())

if not Path(template_path).exists():
    st.error('Template não encontrado. Suba o arquivo template.docx na mesma tela onde está o app.py no GitHub.')
    st.stop()

aba1, aba2, aba3 = st.tabs(['1. Dados do relatório', '2. Situações e fotos', '3. Gerar'])

with aba1:
    st.subheader('Cabeçalho')
    c1, c2, c3 = st.columns(3)
    with c1:
        titulo_cabecalho = st.text_input('Título superior direito', value='EXTRATORES DE METAL - S11D')
        classificacao = st.selectbox('Classificação', ['INTERNO', 'CONFIDENCIAL', 'PÚBLICO'], index=0)
        n_vale = st.text_input('Nº Vale', value='-')
    with c2:
        n_contratada = st.text_input('Nº Contratada', value='RI-MEC-002-26')
        rev = st.text_input('Revisão', value='0')
        fase_projeto = st.text_input('Fase do projeto', value='PROJETO DETALHADO')
    with c3:
        area_projeto = st.text_input('Área', value='COMPLEXO S11D')
        sub_area = st.text_input('Sub-área', value='USINA DE BENEFICIMENTO - PATIO DE REGULARIZAÇÃO')
        nome_projeto = st.text_input('Projeto', value='EXTRATORES DE METAL - S11D - EX-2020KS-10 E 11')
    pep_ls = st.text_input('PEP / LS', value='PEP C020254 LS 27-2024')

    st.subheader('Revisões')
    r1, r2, r3, r4 = st.columns(4)
    with r1:
        te = st.text_input('TE', value='C')
        desc_rev = st.text_input('Descrição', value='PARA CONHECIMENTO')
    with r2:
        por = st.text_input('Por', value='JT')
        ver = st.text_input('Ver.', value='VM')
    with r3:
        apr = st.text_input('Apr.', value='TR')
        aut = st.text_input('Aut.', value='WC')
    with r4:
        data_rev = st.text_input('Data', value=date.today().strftime('%d/%m/%Y'))

    st.subheader('Conteúdo técnico')
    i1, i2, i3 = st.columns(3)
    with i1:
        data_inspecao = st.date_input('Data da inspeção', value=date.today())
    with i2:
        tipo_atividade = st.text_input('Tipo de Atividade', value='Inspeção Técnica de Montagem')
    with i3:
        area_inspecao = st.text_input('Área da inspeção', value='Estrutura / Fixação Mecânica')

    objetivo = st.text_area('2. Objetivo', value='Realizar verificação técnica dos elementos de fixação e condições de montagem da sobrebase e do conjunto do mancal do tambor, com foco na conformidade com o projeto e identificação de possíveis interferências construtivas.', height=100)
    escopo = st.text_area('3. Escopo da inspeção', value='Parafusos da sobrebase\nParafusos do mancal do tambor\nCondições de montagem\nConservação das superfícies', height=100)
    analise = st.text_area('5. Análise técnica geral', value='Foram identificadas inconsistências relevantes entre o material e o projeto, impactando a confiabilidade da montagem e exigindo validação da engenharia.', height=100)
    conclusao = st.text_area('6. Conclusão', value='O sistema apresenta não conformidades críticas, sendo necessária validação técnica antes da continuidade da montagem.', height=100)

with aba2:
    st.subheader('Situações / Não conformidades')
    qtd = int(st.number_input('Quantidade de situações', min_value=1, max_value=20, value=1, step=1))
    situacoes = []
    for i in range(1, qtd + 1):
        with st.expander(f'Situação {i:02d}', expanded=True):
            titulo = st.text_input(f'Título da situação {i:02d}', value='Incompatibilidade de Rosca Parcial (Sobrebase)' if i == 1 else '', key=f'titulo_{i}')
            descricao = st.text_area(f'Descrição técnica {i:02d}', value='', height=80, key=f'desc_{i}')
            impacto = st.text_area(f'Impacto {i:02d}', value='', height=80, key=f'impacto_{i}')
            recomendacao = st.text_area(f'Recomendação {i:02d}', value='', height=80, key=f'rec_{i}')
            fotos = st.file_uploader(f'Fotos da situação {i:02d}', type=['png', 'jpg', 'jpeg', 'webp'], accept_multiple_files=True, key=f'fotos_{i}')
            captions = []
            if fotos:
                for j, f in enumerate(fotos, start=1):
                    captions.append(st.text_input(f'Legenda da foto {j} - Situação {i:02d}', value=f'Foto {j} – Situação {i:02d}', key=f'cap_{i}_{j}'))
            situacoes.append({'titulo': titulo, 'descricao': descricao, 'impacto': impacto, 'recomendacao': recomendacao, 'fotos': fotos or [], 'captions': captions})

with aba3:
    st.subheader('Gerar relatório')
    dados = {
        'titulo_cabecalho': titulo_cabecalho,
        'classificacao': classificacao,
        'n_vale': n_vale,
        'n_contratada': n_contratada,
        'rev': rev,
        'fase_projeto': fase_projeto,
        'area_projeto': area_projeto,
        'sub_area': sub_area,
        'nome_projeto': nome_projeto,
        'pep_ls': pep_ls,
        'te': te,
        'desc_rev': desc_rev,
        'por': por,
        'ver': ver,
        'apr': apr,
        'aut': aut,
        'data_rev': data_rev,
        'data_inspecao': format_date_br(data_inspecao),
        'tipo_atividade': tipo_atividade,
        'area_inspecao': area_inspecao,
        'objetivo': objetivo,
        'escopo': escopo,
        'analise': analise,
        'conclusao': conclusao,
    }

    st.write('Esta versão copia o template original e substitui somente os campos, mantendo formatação, tabelas, margens, cabeçalho e estilos.')
    if st.button('🚀 Gerar relatório fiel ao template', type='primary'):
        with st.spinner('Gerando relatório...'):
            with tempfile.TemporaryDirectory() as tmp:
                out_dir = Path(tmp)
                try:
                    docx_path = build_docx(Path(template_path), dados, situacoes, out_dir)
                    pdf_path, pdf_err = convert_to_pdf(docx_path, out_dir)
                    st.success('DOCX gerado com sucesso.')
                    st.download_button(
                        '⬇️ Baixar DOCX',
                        data=docx_path.read_bytes(),
                        file_name=docx_path.name,
                        mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                    )
                    if pdf_path:
                        st.success('PDF gerado com sucesso.')
                        st.download_button('⬇️ Baixar PDF', data=pdf_path.read_bytes(), file_name=pdf_path.name, mime='application/pdf')
                    else:
                        st.warning(pdf_err)
                except Exception as e:
                    st.error(f'Erro ao gerar relatório: {e}')

import io
import os
import re
import shutil
import tempfile
import time
import zipfile
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from dotenv import load_dotenv
from google import genai
from google.genai import types
import numpy as np
from pdf2docx import Converter
import pypandoc
from pypdf import PdfReader, PdfWriter
import pypdfium2 as pdfium
import streamlit as st

# Charger le fichier .env s'il existe
load_dotenv()
env_api_key = os.getenv("GEMINI_API_KEY", "")

st.set_page_config(
    page_title="Gestionnaire & Convertisseur d'Examens Scientifiques",
    page_icon="🧪",
    layout="wide",
)

st.title(
    "🧪 Convertisseur Pro & Gestionnaire d'Examens (Physique-Chimie / SVT)"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HISTORY_DIR = os.path.join(BASE_DIR, "historique")
TEMPLATE_SERIE_PATH = os.path.join(BASE_DIR, "modele_serie.docx")
os.makedirs(HISTORY_DIR, exist_ok=True)

with st.sidebar:
    st.header("⚙️ Configuration API")
    if env_api_key:
        api_key = env_api_key
        st.success("✅ Clé API chargée automatiquement depuis .env")
    else:
        api_key = st.text_input(
            "Clé API Gemini :",
            type="password",
            help="Votre clé commence par AIza...",
        )
        st.caption("Astuce : Créez un fichier .env pour mémoriser votre clé.")

    st.divider()
    st.header("🎨 Style du document Word")
    style_choisi = st.radio(
        "Mise en page cible :",
        [
            "Style Examen (Standard)",
            "Série d'Exercices Moderne",
        ],
        index=1,
    )

    if style_choisi == "Série d'Exercices Moderne":
        if os.path.exists(TEMPLATE_SERIE_PATH):
            st.success("✅ Modèle `modele_serie.docx` détecté")
        else:
            st.info(
                "ℹ️ `modele_serie.docx` absent du dossier : style moderne intégré utilisé."
            )

    dpi_scale = st.slider(
        "Qualité des schémas (DPI)", min_value=150, max_value=300, value=250
    )

    st.divider()
    st.header("📚 Historique local")
    history_files = sorted(
        [f for f in os.listdir(HISTORY_DIR) if f.endswith(".docx")], reverse=True
    )
    if history_files:
        selected_history = st.selectbox(
            "Reprendre un ancien examen :", ["-- Sélectionner --"] + history_files
        )
        if selected_history != "-- Sélectionner --":
            hist_file_path = os.path.join(HISTORY_DIR, selected_history)
            with open(hist_file_path, "rb") as f_hist:
                st.download_button(
                    label=f"📥 Télécharger {selected_history}",
                    data=f_hist.read(),
                    file_name=selected_history,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
    else:
        st.caption("Aucun historique pour le moment.")

mode_choisi = st.radio(
    "Choisissez le mode de traitement :",
    [
        "✨ Mode 1 (Complet) : Style Word Pro + Vraies Équations Word + Schémas intégrés & ZIP",
        "📝 Mode 2 (Texte seul) : Style Word Pro + Vraies Équations Word SANS Schémas",
        "🎯 Mode 3 (Clone Brut pdf2docx) : Mise en page graphique exacte sans équations natives",
    ],
    index=0,
)

with st.expander("🛠️ Options avancées de sélection de pages", expanded=False):
    convert_range_option = st.radio(
        "Plage de pages à convertir :",
        ["Tout le document", "Plage personnalisée (ex: de la page X à Y)"],
        index=0,
    )
    col_p1, col_p2 = st.columns(2)
    with col_p1:
        start_page_input = st.number_input(
            "Page de début", min_value=1, value=1, step=1
        )
    with col_p2:
        end_page_input = st.number_input(
            "Page de fin", min_value=1, value=10, step=1
        )

if "docx_hybrid_bytes" not in st.session_state:
    st.session_state.docx_hybrid_bytes = None
    st.session_state.docx_text_only_bytes = None
    st.session_state.docx_layout_bytes = None
    st.session_state.zip_figures_bytes = None
    st.session_state.current_file = ""

SYSTEM_PROMPT_EXAMEN = """Tu es un expert en édition de sujets d'examen de Physique-Chimie (niveau Baccalauréat) vers Word via Pandoc.
Reproduis fidèlement la structure visuelle, TOUS les tableaux et les équations du PDF en respectant STRICTEMENT ces règles :

1. TABLEAU DE RÉPARTITION DES POINTS (PAGE 1) : Le tableau qui présente les parties et exercices avec leurs barèmes DOIT être transcrit sous forme d'un TABLEAU Markdown valide à 3 colonnes.
2. TABLEAUX DE QCM (PROPOSITIONS A, B, C, D) : Utilise TOUJOURS un tableau Markdown valide avec des séparateurs `|---|---|` pour présenter les QCM.
3. SAUTS DE LIGNE ENTRE QUESTIONS : Chaque numéro de question (`1-`, `1-1`, `2-1`, etc.) DOIT commencer sur un NOUVEAU PARAGRAPHE (laisse une ligne vide avant).
4. ESPACES ET ÉQUATIONS : Laisse toujours un espace en dehors des `$` entre un mot et une formule. Écris les formules `$formule$` sans espace après le premier `$` ni avant le second `$`.
5. DÉTECTION STRICTE DES SCHÉMAS ENCADRÉS :
Chaque schéma, circuit ou graphique est entouré d'un CADRE RECTANGULAIRE NOIR.
Pour chaque figure encadrée, insère sur une ligne seule :
[[FIGURE: page=N, box=[ymin, xmin, ymax, xmax], titre=Figure X]]
où :
- N est le numéro de la page DANS LE LOT ACTUEL (en commençant par 1).
- [ymin, xmin, ymax, xmax] sont les coordonnées exactes (de 0 à 1000) DU CADRE RECTANGULAIRE NOIR qui entoure la figure, SANS JAMAIS inclure le texte de l'énoncé situé au-dessus, en dessous ou à gauche du cadre.
6. Ignorer les filigranes sur les pages.
7. Renvoie UNIQUEMENT le Markdown pur sans ```markdown."""

SYSTEM_PROMPT_SERIE = """Tu es un expert en édition de séries d'exercices modernes de Physique-Chimie (lycée Maroc BIOF) vers Word via Pandoc.
Reproduis fidèlement le contenu, TOUS les tableaux et les équations du PDF en appliquant STRICTEMENT cette structure moderne :

1. OBJECTIFS (si présents au début) : Écris-les sur un paragraphe commençant exactement par `Objectifs de la série : `
2. TITRES D'EXERCICES : Chaque exercice DOIT commencer par un titre Markdown sur une ligne seule au format EXACT :
   `## EXERCICE N | Titre court de l'exercice | ★☆☆ • Classe`
   (Adapte le niveau : `★☆☆ • Classe` pour application directe, `★★☆ • Classe` pour exercice standard, `★★★ • Maison` pour synthèse/Bac).
3. DONNÉES : Si un exercice contient un bloc de données physiques/chimiques, écris-le sur un paragraphe seul commençant exactement par `Données : `
4. TABLEAUX : Transcris tous les tableaux de mesures ou QCM en tableaux Markdown valides (`|---|---|`).
5. SAUTS DE LIGNE ENTRE QUESTIONS : Chaque numéro de question (`1.`, `1.1.`, `2.`, etc.) DOIT commencer sur un NOUVEAU PARAGRAPHE (laisse une ligne vide avant).
6. ESPACES ET ÉQUATIONS : Laisse toujours un espace en dehors des `$` entre un mot et une formule. Écris les formules `$formule$` sans espace après le premier `$` ni avant le second `$`.
7. DÉTECTION STRICTE DES SCHÉMAS ENCADRÉS :
Pour chaque schéma, circuit ou graphique, insère sur une ligne seule :
[[FIGURE: page=N, box=[ymin, xmin, ymax, xmax], titre=Figure X]]
où :
- N est le numéro de la page DANS LE LOT ACTUEL (en commençant par 1).
- [ymin, xmin, ymax, xmax] sont les coordonnées exactes (de 0 à 1000) du schéma, SANS inclure le texte de l'énoncé autour.
8. Ignorer les filigranes sur les pages et ne pas utiliser d'italique pour les énoncés.
9. Renvoie UNIQUEMENT le Markdown pur sans ```markdown."""


def fix_markdown_spacing_and_lines(md_text):
    md_text = re.sub(r"^```(?:markdown|md)?\s*\n|\n```\s*$", "", md_text.strip())
    md_text = re.sub(r"[.…]{5,}", "", md_text)
    md_text = re.sub(r"(?i)scanné avec camscanner", "", md_text)

    def clean_single_math(match):
        inner = match.group(1).strip()
        return f" ${inner}$ "

    md_text = re.sub(r"(?<!\$)\$([^$\n]+?)\$(?!\$)", clean_single_math, md_text)
    md_text = re.sub(r" +([.,;:\)])", r"\1", md_text)
    md_text = re.sub(r"(\() +", r"\1", md_text)
    md_text = re.sub(r"[ \t]{2,}", " ", md_text)

    lines = md_text.split("\n")
    processed_lines = []
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("|") and stripped.endswith("|"):
            if (
                processed_lines
                and processed_lines[-1].strip() != ""
                and not processed_lines[-1].strip().startswith("|")
            ):
                processed_lines.append("")
            processed_lines.append(stripped)
        else:
            if (
                processed_lines
                and processed_lines[-1].strip().startswith("|")
                and stripped != ""
            ):
                processed_lines.append("")
            line = re.sub(
                r"(\*\*\(\d+[,.]?\d*\s*pts?\)\*\*)\s+(?=\d)", r"\1\n\n", line
            )
            line = re.sub(
                r"([.?!])\s+(\*{0,2}\d+(?:[.-]\d+)*\.?\*{0,2}\s+)", r"\1\n\n\2", line
            )
            processed_lines.append(line)

    return "\n".join(processed_lines)


def snap_crop_to_black_border(pil_img, left, top, right, bottom):
    """Ajuste le découpage pile sur le cadre rectangulaire noir et élimine le texte extérieur."""
    gray = np.array(pil_img.convert("L"))
    h, w = gray.shape

    pad_x, pad_y = int(w * 0.03), int(h * 0.025)
    s_left = max(0, left - pad_x)
    s_top = max(0, top - pad_y)
    s_right = min(w, right + pad_x)
    s_bottom = min(h, bottom + pad_y)

    roi = gray[s_top:s_bottom, s_left:s_right]
    rh, rw = roi.shape
    if rh < 20 or rw < 20:
        return left, top, right, bottom

    dark = roi < 150
    row_density = np.mean(dark, axis=1)
    col_density = np.mean(dark, axis=0)

    h_candidates = np.where(row_density > 0.45)[0]
    v_candidates = np.where(col_density > 0.45)[0]

    new_top = s_top + h_candidates[0] if len(h_candidates) > 0 else top
    new_bottom = s_top + h_candidates[-1] if len(h_candidates) > 0 else bottom
    new_left = s_left + v_candidates[0] if len(v_candidates) > 0 else left
    new_right = s_left + v_candidates[-1] if len(v_candidates) > 0 else right

    if (new_right - new_left) > 0.4 * (right - left) and (
        new_bottom - new_top
    ) > 0.4 * (bottom - top):
        return (
            max(0, new_left - 3),
            max(0, new_top - 3),
            min(w, new_right + 4),
            min(h, new_bottom + 4),
        )

    return left, top, right, bottom


def trim_white_margins(pil_crop, pad=6):
    """Rogne uniquement les marges blanches excessives sans toucher aux axes ni aux courbes."""
    gray = np.array(pil_crop.convert("L"))
    mask = gray < 245
    if not np.any(mask):
        return pil_crop
    coords = np.argwhere(mask)
    y0, x0 = coords.min(axis=0)
    y1, x1 = coords.max(axis=0) + 1
    h, w = gray.shape
    return pil_crop.crop((
        max(0, x0 - pad),
        max(0, y0 - pad),
        min(w, x1 + pad),
        min(h, y1 + pad),
    ))


def create_reference_docx(ref_path):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(1.27)
        section.bottom_margin = Cm(1.27)
        section.left_margin = Cm(1.27)
        section.right_margin = Cm(1.27)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(10.5)
    style_normal.paragraph_format.space_after = Pt(4)
    style_normal.paragraph_format.line_spacing = 1.1

    for level, size in [
        ("Heading 1", 13),
        ("Heading 2", 11.5),
        ("Heading 3", 11),
    ]:
        if level in doc.styles:
            h_style = doc.styles[level]
            h_style.font.name = "Calibri"
            h_style.font.size = Pt(size)
            h_style.font.bold = True
            h_style.font.color.rgb = RGBColor(15, 55, 100)
            h_style.paragraph_format.space_before = Pt(8)
            h_style.paragraph_format.space_after = Pt(4)

    doc.save(ref_path)


def add_borders_to_tables(docx_path):
    doc = Document(docx_path)
    for table in doc.tables:
        tblPr = table._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for b_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
            border = OxmlElement(f"w:{b_name}")
            border.set(qn("w:val"), "single")
            border.set(qn("w:sz"), "4")
            border.set(qn("w:space"), "0")
            border.set(qn("w:color"), "4A7ebb")
            borders.append(border)
        tblPr.append(borders)
    doc.save(docx_path)


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def apply_modern_serie_style(docx_path):
    """Transforme les titres d'exercices en bandeaux modernes et les blocs Objectifs/Données en encadrés."""
    doc = Document(docx_path)

    for p in list(doc.paragraphs):
        txt = p.text.strip()
        if not txt:
            continue

        for run in p.runs:
            if run.italic:
                run.italic = False

        if re.match(r"(?i)^EXERCICE\s+\d+", txt) and "|" in txt:
            parts = [part.strip() for part in txt.split("|")]
            left_text = f"{parts[0]}  |  {parts[1]}" if len(parts) >= 2 else parts[0]
            right_text = parts[2] if len(parts) >= 3 else ""

            tbl = doc.add_table(rows=1, cols=2)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False

            tblPr = tbl._tbl.tblPr
            borders = parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                f'  <w:top w:val="none"/>'
                f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="1B365D"/>'
                f'  <w:bottom w:val="none"/>'
                f'  <w:right w:val="none"/>'
                f'  <w:insideH w:val="none"/>'
                f'  <w:insideV w:val="none"/>'
                f'</w:tblBorders>'
            )
            tblPr.append(borders)

            c_left, c_right = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
            c_left.width = Cm(13.5)
            c_right.width = Cm(4.8)
            set_cell_shading(c_left, "EAF1FB")
            set_cell_shading(c_right, "EAF1FB")
            set_cell_margins(c_left, top=90, bottom=90, left=160, right=100)
            set_cell_margins(c_right, top=90, bottom=90, left=80, right=140)

            p_l = c_left.paragraphs[0]
            p_l.paragraph_format.space_before = Pt(0)
            p_l.paragraph_format.space_after = Pt(0)
            p_l.paragraph_format.keep_with_next = True
            r_l = p_l.add_run(left_text)
            r_l.bold = True
            r_l.font.name = "Calibri"
            r_l.font.size = Pt(11.5)
            r_l.font.color.rgb = RGBColor(27, 54, 93)

            p_r = c_right.paragraphs[0]
            p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_r.paragraph_format.space_before = Pt(0)
            p_r.paragraph_format.space_after = Pt(0)
            p_r.paragraph_format.keep_with_next = True
            r_r = p_r.add_run(right_text)
            r_r.bold = True
            r_r.font.name = "Calibri"
            r_r.font.size = Pt(10)
            r_r.font.color.rgb = RGBColor(74, 126, 187)

            p._p.addprevious(tbl._tbl)
            p._p.getparent().remove(p._p)
            continue

        if re.match(r"(?i)^(Objectifs\s+de\s+la\s+série|Données)\s*:", txt):
            pPr = p._p.get_or_add_pPr()
            fill_hex = "F4F7FA" if txt.lower().startswith("objectifs") else "F9F9F9"
            border_hex = "2B579A" if txt.lower().startswith("objectifs") else "7F8C8D"
            pBdr = parse_xml(
                f'<w:pBdr {nsdecls("w")}>'
                f'  <w:left w:val="single" w:sz="18" w:space="8" w:color="{border_hex}"/>'
                f'  <w:top w:val="single" w:sz="4" w:space="4" w:color="E0E6ED"/>'
                f'  <w:bottom w:val="single" w:sz="4" w:space="4" w:color="E0E6ED"/>'
                f'  <w:right w:val="single" w:sz="4" w:space="8" w:color="E0E6ED"/>'
                f'</w:pBdr>'
            )
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
            pPr.append(pBdr)
            pPr.append(shd)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)

    doc.save(docx_path)


def format_images_in_docx(docx_path, max_width_cm=9.0, max_height_cm=7.0):
    """Redimensionne les images proportionnellement (inline) et centre leur paragraphe."""
    doc = Document(docx_path)
    EMU_PER_CM = 360000
    max_w = int(max_width_cm * EMU_PER_CM)
    max_h = int(max_height_cm * EMU_PER_CM)

    for p in doc.paragraphs:
        inlines = p._element.xpath(".//wp:inline")
        if inlines:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for inline in inlines:
                extent = inline.find(qn("wp:extent"))
                if extent is not None:
                    cx = int(extent.get("cx"))
                    cy = int(extent.get("cy"))
                    ratio = min(max_w / cx, max_h / cy, 1.0)
                    new_cx = int(cx * ratio)
                    new_cy = int(cy * ratio)
                    extent.set("cx", str(new_cx))
                    extent.set("cy", str(new_cy))

                    xfrm_ext = inline.xpath(".//a:xfrm/a:ext")
                    if xfrm_ext:
                        xfrm_ext[0].set("cx", str(new_cx))
                        xfrm_ext[0].set("cy", str(new_cy))

    doc.save(docx_path)


def process_figures_in_markdown(
    pdf_bytes,
    md_text,
    temp_dir,
    scale=3.0,
    include_images=True,
    use_black_border_snap=True,
):
    pattern = r"\[\[FIGURE:\s*page=(\d+),\s*box=\[\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\],\s*titre=(.+?)\]\]"
    if not include_images:
        return re.sub(pattern, "", md_text), []

    pdf_doc = pdfium.PdfDocument(io.BytesIO(pdf_bytes))
    fig_counter = 0
    extracted_paths = []

    def replace_match(match):
        nonlocal fig_counter
        fig_counter += 1
        page_num = int(match.group(1))
        ymin, xmin, ymax, xmax = (
            int(match.group(2)),
            int(match.group(3)),
            int(match.group(4)),
            int(match.group(5)),
        )
        titre = match.group(6).strip()

        if 1 <= page_num <= len(pdf_doc):
            page = pdf_doc[page_num - 1]
            pil_img = page.render(scale=scale).to_pil()
            w, h = pil_img.size

            raw_left = max(0, int(xmin * w / 1000))
            raw_top = max(0, int(ymin * h / 1000))
            raw_right = min(w, int(xmax * w / 1000))
            raw_bottom = min(h, int(ymax * h / 1000))

            if use_black_border_snap:
                left, top, right, bottom = snap_crop_to_black_border(
                    pil_img, raw_left, raw_top, raw_right, raw_bottom
                )
            else:
                left, top, right, bottom = raw_left, raw_top, raw_right, raw_bottom

            if right > left and bottom > top:
                img_path = os.path.join(temp_dir, f"page{page_num}_fig{fig_counter}.png")
                cropped = pil_img.crop((left, top, right, bottom))
                if not use_black_border_snap:
                    cropped = trim_white_margins(cropped)
                cropped.save(img_path, format="PNG")
                extracted_paths.append((titre, img_path))
                pandoc_path = img_path.replace("\\", "/")
                return f"\n\n![{titre}]({pandoc_path})\n\n"
        return ""

    updated_md = re.sub(pattern, replace_match, md_text)
    return updated_md, extracted_paths


uploaded_file = st.file_uploader(
    "Sélectionnez votre devoir ou examen en PDF", type=["pdf"]
)

if uploaded_file is not None:
    if st.session_state.current_file != uploaded_file.name:
        st.session_state.docx_hybrid_bytes = None
        st.session_state.docx_text_only_bytes = None
        st.session_state.docx_layout_bytes = None
        st.session_state.zip_figures_bytes = None
        st.session_state.current_file = uploaded_file.name

    base_name = os.path.splitext(uploaded_file.name)[0]

    if mode_choisi.startswith("✨ Mode 1") or mode_choisi.startswith("📝 Mode 2"):
        want_schemas = mode_choisi.startswith("✨ Mode 1")
        is_modern_serie = style_choisi == "Série d'Exercices Moderne"
        active_prompt = SYSTEM_PROMPT_SERIE if is_modern_serie else SYSTEM_PROMPT_EXAMEN

        btn_label = (
            "🚀 Générer le Word Pro (AVEC Schémas + ZIP + Équations)"
            if want_schemas
            else "🚀 Générer le Word Pro (SANS Schémas — Texte & Équations seuls)"
        )

        if st.button(btn_label, type="primary"):
            if not api_key:
                st.warning(
                    "⚠️ Veuillez entrer votre clé API Gemini (ou vérifier le fichier .env)."
                )
            else:
                with st.spinner(
                    "Traitement page par page et mise en page automatique..."
                ):
                    try:
                        client = genai.Client(api_key=api_key.strip())
                        pdf_bytes = uploaded_file.getvalue()

                        reader = PdfReader(io.BytesIO(pdf_bytes))
                        total_pages = len(reader.pages)

                        if convert_range_option.startswith("Plage personnalisée"):
                            s_p = max(1, start_page_input)
                            e_p = min(total_pages, end_page_input)
                        else:
                            s_p, e_p = 1, total_pages

                        full_markdown_accumulated = ""
                        progress_bar = st.progress(0)
                        batch_size = 2

                        pages_to_process = list(range(s_p - 1, e_p))
                        total_batches = (
                            len(pages_to_process) + batch_size - 1
                        ) // batch_size
                        current_batch = 0

                        for i in range(0, len(pages_to_process), batch_size):
                            current_batch += 1
                            batch_indices = pages_to_process[i : i + batch_size]
                            page_offset = batch_indices[0]

                            writer = PdfWriter()
                            for idx in batch_indices:
                                writer.add_page(reader.pages[idx])

                            sub_io = io.BytesIO()
                            writer.write(sub_io)
                            sub_pdf_bytes = sub_io.getvalue()

                            response = None
                            max_tentatives = 3
                            for tentative in range(1, max_tentatives + 1):
                                try:
                                    response = client.models.generate_content(
                                        model="gemini-3.5-flash-lite",
                                        contents=[
                                            types.Part.from_bytes(
                                                data=sub_pdf_bytes,
                                                mime_type="application/pdf",
                                            ),
                                            (
                                                f"Transcris intégralement ces {len(batch_indices)} pages."
                                                " Pour chaque schéma, utilise ses bords exacts sans inclure"
                                                " de texte extérieur, avec page=1 pour la première page"
                                                " de ce lot et page=2 pour la seconde."
                                            ),
                                        ],
                                        config=types.GenerateContentConfig(
                                            system_instruction=active_prompt,
                                            temperature=0.1,
                                        ),
                                    )
                                    break
                                except Exception as api_err:
                                    err_msg = str(api_err)
                                    is_temp_error = any(
                                        code in err_msg
                                        for code in (
                                            "503",
                                            "UNAVAILABLE",
                                            "429",
                                            "RESOURCE_EXHAUSTED",
                                        )
                                    )
                                    if is_temp_error and tentative < max_tentatives:
                                        attente = 5 * tentative
                                        st.toast(
                                            f"⏳ Serveur Gemini occupé (lot {current_batch}/{total_batches}). "
                                            f"Nouvelle tentative {tentative + 1}/{max_tentatives} dans {attente}s..."
                                        )
                                        time.sleep(attente)
                                    else:
                                        raise api_err

                            def shift_page_num(m, offset=page_offset):
                                local_p = int(m.group(1))
                                real_p = local_p + offset
                                return f"[[FIGURE: page={real_p}, box=["

                            if not response or not response.text:
                                raison = "Inconnue"
                                if response and response.candidates:
                                    raison = response.candidates[0].finish_reason
                                pages_bloquees = [idx + 1 for idx in batch_indices]
                                st.warning(
                                    f"⚠️ Pages {pages_bloquees} ignorées (réponse vide de Gemini"
                                    f" — Raison : {raison})."
                                )
                                batch_md = (
                                    f"\n\n> **[Pages {pages_bloquees} non transcrites — Raison :"
                                    f" {raison}]**\n\n"
                                )
                            else:
                                batch_md = re.sub(
                                    r"\[\[FIGURE:\s*page=(\d+),\s*box=\[",
                                    shift_page_num,
                                    response.text,
                                )

                            full_markdown_accumulated += "\n\n" + batch_md
                            progress_bar.progress(current_batch / total_batches)

                        clean_md = fix_markdown_spacing_and_lines(full_markdown_accumulated)

                        with tempfile.TemporaryDirectory() as temp_dir:
                            if is_modern_serie and os.path.exists(TEMPLATE_SERIE_PATH):
                                ref_docx = TEMPLATE_SERIE_PATH
                            else:
                                ref_docx = os.path.join(temp_dir, "ref_style.docx")
                                create_reference_docx(ref_docx)

                            # 1. Version AVEC schémas + Création du ZIP des figures
                            md_with_imgs, extracted_paths = process_figures_in_markdown(
                                pdf_bytes,
                                clean_md,
                                temp_dir,
                                scale=dpi_scale / 72.0,
                                include_images=True,
                                use_black_border_snap=not is_modern_serie,
                            )
                            docx_with_path = os.path.join(temp_dir, "output_with_imgs.docx")
                            pypandoc.convert_text(
                                md_with_imgs,
                                "docx",
                                format="markdown-yaml_metadata_block+tex_math_dollars+pipe_tables+link_attributes",
                                outputfile=docx_with_path,
                                extra_args=[f"--reference-doc={ref_docx}"],
                            )
                            add_borders_to_tables(docx_with_path)
                            if is_modern_serie:
                                apply_modern_serie_style(docx_with_path)
                            format_images_in_docx(
                                docx_with_path,
                                max_width_cm=9.0,
                                max_height_cm=7.0,
                            )
                            with open(docx_with_path, "rb") as f_docx:
                                st.session_state.docx_hybrid_bytes = f_docx.read()

                            if extracted_paths:
                                zip_path = os.path.join(temp_dir, "figures_hd.zip")
                                with zipfile.ZipFile(zip_path, "w") as zipf:
                                    for t_fig, p_fig in extracted_paths:
                                        zipf.write(p_fig, arcname=os.path.basename(p_fig))
                                with open(zip_path, "rb") as f_zip:
                                    st.session_state.zip_figures_bytes = f_zip.read()

                            hist_save_path = os.path.join(
                                HISTORY_DIR, f"{base_name}_AVEC_Schemas.docx"
                            )
                            shutil.copy(docx_with_path, hist_save_path)

                            # 2. Version SANS schémas
                            md_no_imgs, _ = process_figures_in_markdown(
                                pdf_bytes, clean_md, temp_dir, include_images=False
                            )
                            docx_no_path = os.path.join(temp_dir, "output_no_imgs.docx")
                            pypandoc.convert_text(
                                md_no_imgs,
                                "docx",
                                format="markdown-yaml_metadata_block+tex_math_dollars+pipe_tables+link_attributes",
                                outputfile=docx_no_path,
                                extra_args=[f"--reference-doc={ref_docx}"],
                            )
                            add_borders_to_tables(docx_no_path)
                            if is_modern_serie:
                                apply_modern_serie_style(docx_no_path)
                            with open(docx_no_path, "rb") as f_docx_no:
                                st.session_state.docx_text_only_bytes = f_docx_no.read()

                    except Exception as e:
                        st.error(f"Erreur lors du traitement : {e}")

        if (
            st.session_state.docx_hybrid_bytes
            and st.session_state.docx_text_only_bytes
        ):
            st.success(
                "✅ Conversion réussie ! Mise en page appliquée et schémas formatés."
            )
            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button(
                    label="📘 Word AVEC Schémas (.docx)",
                    data=st.session_state.docx_hybrid_bytes,
                    file_name=f"{base_name}_AVEC_Schemas.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary" if want_schemas else "secondary",
                    use_container_width=True,
                )
            with col2:
                st.download_button(
                    label="📝 Word SANS Schémas (.docx)",
                    data=st.session_state.docx_text_only_bytes,
                    file_name=f"{base_name}_SANS_Schemas.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary" if not want_schemas else "secondary",
                    use_container_width=True,
                )
            with col3:
                if st.session_state.zip_figures_bytes:
                    st.download_button(
                        label="📦 Télécharger les figures en ZIP (HD)",
                        data=st.session_state.zip_figures_bytes,
                        file_name=f"{base_name}_figures_hd.zip",
                        mime="application/zip",
                        use_container_width=True,
                    )

    else:
        if st.button("🚀 Générer le Clone Brut (pdf2docx)", type="primary"):
            with st.spinner("Clonage visuel exact en cours..."):
                with tempfile.TemporaryDirectory() as temp_dir:
                    pdf_path = os.path.join(temp_dir, "input.pdf")
                    docx_path = os.path.join(temp_dir, "output_layout.docx")
                    with open(pdf_path, "wb") as f:
                        f.write(uploaded_file.getvalue())
                    cv = Converter(pdf_path)
                    cv.convert(docx_path)
                    cv.close()

                    hist_save_path = os.path.join(
                        HISTORY_DIR, f"{base_name}_clone_brut.docx"
                    )
                    shutil.copy(docx_path, hist_save_path)

                    with open(docx_path, "rb") as f_docx:
                        st.session_state.docx_layout_bytes = f_docx.read()

        if st.session_state.docx_layout_bytes:
            st.success("✅ Clone brut généré et archivé !")
            st.download_button(
                label="📘 Télécharger le Clone Brut (.docx)",
                data=st.session_state.docx_layout_bytes,
                file_name=f"{base_name}_clone_brut.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

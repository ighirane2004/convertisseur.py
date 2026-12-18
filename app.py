import io
import os
import re
import shutil
import tempfile
import time
import zipfile
from docx import Document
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

HISTORY_DIR = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "historique"
)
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
        "✨ Mode 1 (Complet) : Style Examen + Vraies Équations Word + Schémas intégrés & ZIP",
        "📝 Mode 2 (Texte seul) : Style Examen + Vraies Équations Word SANS Schémas",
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

SYSTEM_PROMPT = """Tu es un expert en édition de sujets d'examen de Physique-Chimie (niveau Baccalauréat) vers Word via Pandoc.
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


def detect_framed_boxes_on_page(pil_img):
    """Détecte géométriquement tous les cadres rectangulaires noirs fermés sur une page."""
    gray = np.array(pil_img.convert("L"))
    dark = gray < 160
    return dark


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


def format_images_in_docx(
    docx_path, max_width_cm=5.5, max_height_cm=4.5, align="right"
):
    """Redimensionne les images et passe l'habillage en 'Encadré' (Square) à droite/gauche."""
    doc = Document(docx_path)
    EMU_PER_CM = 360000
    max_w = int(max_width_cm * EMU_PER_CM)
    max_h = int(max_height_cm * EMU_PER_CM)

    for inline in doc._element.xpath(".//wp:inline"):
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

        anchor = parse_xml(
            f'<wp:anchor {nsdecls("wp")} distT="63500" distB="63500" distL="114300" distR="114300"'
            f' simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0"'
            f' layoutInCell="1" allowOverlap="0">'
            f'  <wp:simplePos x="0" y="0"/>'
            f'  <wp:positionH relativeFrom="margin"><wp:align>{align}</wp:align></wp:positionH>'
            f'  <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            f'</wp:anchor>'
        )

        # Ordre strict imposé par Word : extent -> effectExtent -> wrapSquare -> docPr -> cNvGraphicFramePr -> graphic
        for tag in ("wp:extent", "wp:effectExtent"):
            el = inline.find(qn(tag))
            if el is not None:
                anchor.append(el)

        anchor.append(
            parse_xml(f'<wp:wrapSquare {nsdecls("wp")} wrapText="bothSides"/>')
        )

        for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
            el = inline.find(qn(tag))
            if el is not None:
                anchor.append(el)

        inline.getparent().replace(inline, anchor)

    doc.save(docx_path)


def process_figures_in_markdown(
    pdf_bytes, md_text, temp_dir, scale=3.0, include_images=True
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

            left, top, right, bottom = snap_crop_to_black_border(
                pil_img, raw_left, raw_top, raw_right, raw_bottom
            )

            if right > left and bottom > top:
                img_path = os.path.join(temp_dir, f"page{page_num}_fig{fig_counter}.png")
                pil_img.crop((left, top, right, bottom)).save(img_path, format="PNG")
                extracted_paths.append((titre, img_path))
                pandoc_path = img_path.replace("\\", "/")
                return f"\n\n![{titre}]({pandoc_path}){{width=30%}}\n\n"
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
                    "Traitement page par page et détection géométrique des cadres..."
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
                                                " Pour chaque schéma encadré, utilise les bords"
                                                " exacts du cadre noir sans inclure aucun texte"
                                                " extérieur, avec page=1 pour la première page de ce"
                                                " lot et page=2 pour la seconde."
                                            ),
                                        ],
                                        config=types.GenerateContentConfig(
                                            system_instruction=SYSTEM_PROMPT,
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
                                print(
                                    f"[MOUCHARD] Lot bloqué sur les pages {pages_bloquees} |"
                                    f" Raison : {raison}"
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
                            ref_docx = os.path.join(temp_dir, "ref_style.docx")
                            create_reference_docx(ref_docx)

                            # 1. Version AVEC schémas + Création du ZIP des figures
                            md_with_imgs, extracted_paths = process_figures_in_markdown(
                                pdf_bytes,
                                clean_md,
                                temp_dir,
                                scale=dpi_scale / 72.0,
                                include_images=True,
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
                            format_images_in_docx(
                                docx_with_path,
                                max_width_cm=5.5,
                                max_height_cm=4.5,
                                align="right",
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
                            with open(docx_no_path, "rb") as f_docx_no:
                                st.session_state.docx_text_only_bytes = f_docx_no.read()

                    except Exception as e:
                        st.error(f"Erreur lors du traitement : {e}")

        if (
            st.session_state.docx_hybrid_bytes
            and st.session_state.docx_text_only_bytes
        ):
            st.success(
                "✅ Conversion réussie ! Numéros de pages recalés et cadres détectés."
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

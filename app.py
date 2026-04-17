"""
Générateur de Documents Juridiques — Streamlit Cloud
Auteur : Achraf Benyounes (via Claude)
Version : 2.0 — Bugs corrigés, prêt pour déploiement
"""

import io
import os
import re
import zipfile
import traceback
from copy import deepcopy
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG PAGE
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Générateur de Documents Juridiques",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# CSS PERSONNALISÉ
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* Palette */
    :root {
        --primary: #1F3864;
        --accent:  #2E75B6;
        --light:   #D6E4F0;
        --success: #1E7E34;
        --danger:  #B02A2A;
        --warn:    #856404;
    }

    body {
        background: #eef4fb;
    }
    [data-testid="stAppViewContainer"] > section > div {
        padding-top: 0.6rem !important;
        margin-top: 0 !important;
    }
    div.block-container {
        padding-top: 1rem !important;
        padding-bottom: 2rem !important;
    }

    .main-header {
        background: linear-gradient(135deg, var(--primary) 0%, var(--accent) 100%);
        padding: 1.2rem 1.5rem;
        border-radius: 16px;
        margin-bottom: 1.5rem;
        color: white;
        box-shadow: 0 18px 40px rgba(31, 56, 100, 0.14);
    }
    .main-header h1 { margin: 0; font-size: 1.9rem; }
    .main-header p  { margin: .5rem 0 0; opacity: .92; font-size: 1rem; line-height: 1.5; }
    .hero-badges { display:flex; flex-wrap:wrap; gap:0.5rem; margin-top:1rem; }
    .hero-badges .placeholder-chip { background: rgba(255,255,255,0.16); border-color: rgba(255,255,255,0.32); color: #fff; }

    .step-card {
        background: linear-gradient(180deg, #ffffff 0%, #f5f8fb 100%);
        border: 1px solid rgba(46, 117, 182, 0.16);
        box-shadow: 0 20px 45px rgba(31, 56, 100, 0.08);
        border-left: 5px solid var(--accent);
        border-radius: 18px;
        padding: 1.5rem 1.7rem;
        margin-bottom: 1.25rem;
    }
    .step-card h3 { color: var(--primary); margin: 0 0 .8rem; font-size: 1.05rem; }

    .guide-card,
    .option-card {
        background: #fff;
        border: 1px solid rgba(31, 56, 100, 0.12);
        box-shadow: 0 12px 28px rgba(31, 56, 100, 0.06);
        border-radius: 18px;
        padding: 1.4rem 1.6rem;
        margin-bottom: 1.5rem;
    }
    .guide-card h3,
    .option-card h3 { margin-top: 0; color: var(--primary); font-size: 1.1rem; }
    .guide-card p { margin: .4rem 0 1rem; color: #4b607f; }
    .guide-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
        gap: 1rem;
    }
    .guide-block {
        background: rgba(46, 117, 182, 0.08);
        border-radius: 14px;
        padding: 1rem;
        color: #1f3864;
        font-size: .95rem;
        line-height: 1.45;
    }
    .guide-block strong { display: block; margin-bottom: .5rem; color: var(--accent); }
    .option-card p,
    .option-card li { color: #4b607f; }
    .option-card ul { padding-left: 1.15rem; margin: .45rem 0 0; }

    section[data-testid="stSidebar"],
    [data-testid="stSidebarNav"],
    button[title="Show sidebar"] {
        display: none !important;
    }
    .css-18ni7ap { padding-top: .8rem !important; }
    .main .block-container { max-width: 1440px; padding-top: 1rem !important; padding-bottom: 1.5rem !important; }

    .dir-preview {
        background: #f5f8fb;
        padding: .75rem 1rem;
        border-radius: 12px;
        border: 1px solid rgba(46, 117, 182, 0.12);
        color: #2c3b5e;
        font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    }

    .placeholder-chip {
        display: inline-flex;
        align-items: center;
        gap: 0.35rem;
        background: rgba(46, 117, 182, 0.14);
        border: 1px solid rgba(46, 117, 182, 0.32);
        color: var(--primary);
        border-radius: 999px;
        padding: 0.45rem 0.85rem;
        margin: 0.2rem 0.2rem 0.2rem 0;
        font-size: 0.95rem;
        font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    }

    .output-path {
        border-radius: 12px !important;
        background: #eef6ff !important;
    }

    .stTextInput>div>div>input,
    .stTextArea>div>div>textarea {
        border-radius: 12px !important;
        border: 1px solid rgba(46, 117, 182, 0.25) !important;
        padding: 0.8rem !important;
        background: #fbfdff !important;
    }

    .badge-ok   { background:#d4edda; color:var(--success); padding:6px 12px; border-radius:999px; font-size:.85rem; font-weight:700; }
    .badge-err  { background:#f8d7da; color:var(--danger);  padding:3px 10px; border-radius:20px; font-size:.8rem; font-weight:600; }
    .badge-warn { background:#fff3cd; color:var(--warn);    padding:3px 10px; border-radius:20px; font-size:.8rem; font-weight:600; }

    .stat-box {
        background: var(--light);
        border-radius: 8px;
        padding: .8rem 1rem;
        text-align: center;
    }
    .stat-box .num  { font-size: 1.8rem; font-weight: 700; color: var(--primary); }
    .stat-box .lbl  { font-size: .75rem; color: #555; margin-top: 2px; }

    .log-ok   { color: var(--success); font-size: .85rem; }
    .log-err  { color: var(--danger);  font-size: .85rem; }
    .log-warn { color: var(--warn);    font-size: .85rem; }

    div[data-testid="stButton"] button {
        background: linear-gradient(135deg, var(--primary), var(--accent));
        color: white;
        border: none;
        border-radius: 8px;
        padding: .6rem 2rem;
        font-weight: 600;
        font-size: 1rem;
        transition: opacity .2s;
    }
    div[data-testid="stButton"] button:hover { opacity: .88; }
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# FONCTIONS MÉTIER
# ─────────────────────────────────────────────────────────────────────────────

PLACEHOLDER_RE = re.compile(r"\{([A-Za-zÀ-ÿ\s_\-]+)\}")


def detect_placeholders(doc: Document) -> set[str]:
    """Détecte tous les placeholders {xxx} dans paragraphes, tableaux, header, footer."""
    fields: set[str] = set()
    paragraphs = (
        list(doc.paragraphs)
        + [p for tbl in doc.tables for row in tbl.rows for cell in row.cells for p in cell.paragraphs]
        + [p for sec in doc.sections for p in sec.header.paragraphs]
        + [p for sec in doc.sections for p in sec.footer.paragraphs]
    )
    for para in paragraphs:
        fields.update(PLACEHOLDER_RE.findall(para.text))
    return fields


def format_value(field: str, raw) -> str:
    """
    Convertit une valeur brute en chaîne propre :
    - NaN / NaT → chaîne vide
    - Champ contenant 'date' → format JJ/MM/AAAA
    - Supprime les suffixes '00:00:00' laissés par pandas
    """
    if pd.isna(raw):
        return ""
    if "date" in field.strip().lower():
        try:
            return pd.to_datetime(raw).strftime("%d/%m/%Y")
        except Exception:
            pass
    return str(raw).replace("00:00:00", "").replace("   à", " à").strip()


def process_paragraph(para, replacements: dict[str, str]) -> None:
    """
    Remplace les placeholders dans un paragraphe en préservant le formatage.
    Gère les placeholders fragmentés sur plusieurs runs.
    """
    changed = True
    while changed:
        changed = False
        full = "".join(r.text for r in para.runs)

        for placeholder, value in sorted(replacements.items(), key=lambda x: -len(x[0])):
            tag = f"{{{placeholder}}}"
            if tag not in full:
                continue

            start = full.find(tag)
            while start != -1:
                end = start + len(tag)

                # Identifier les runs affectés
                pos, affected = 0, []
                for run in para.runs:
                    rlen = len(run.text)
                    if pos < end and (pos + rlen) > start:
                        affected.append(run)
                    pos += rlen

                if affected:
                    # Sauvegarder le style du premier run
                    style = {
                        "bold": affected[0].bold,
                        "italic": affected[0].italic,
                        "underline": affected[0].underline,
                        "font_name": affected[0].font.name,
                        "font_size": affected[0].font.size,
                        "color": affected[0].font.color.rgb if affected[0].font.color and affected[0].font.color.type else None,
                    }
                    # Fusionner les runs affectés, puis remplacer
                    merged = "".join(r.text for r in affected)
                    new_text = merged.replace(tag, value, 1)
                    affected[0].text = new_text
                    for run in affected[1:]:
                        run.text = ""
                    # Restaurer le style
                    affected[0].bold = style["bold"]
                    affected[0].italic = style["italic"]
                    affected[0].underline = style["underline"]
                    affected[0].font.name = style["font_name"]
                    affected[0].font.size = style["font_size"]
                    changed = True
                    break

                start = full.find(tag, end)
            if changed:
                break


def replace_all(doc: Document, replacements: dict[str, str]) -> None:
    """Parcourt tout le document et applique les remplacements."""
    paragraphs = (
        list(doc.paragraphs)
        + [p for tbl in doc.tables for row in tbl.rows for cell in row.cells for p in cell.paragraphs]
        + [p for sec in doc.sections for p in sec.header.paragraphs]
        + [p for sec in doc.sections for p in sec.footer.paragraphs]
    )
    for para in paragraphs:
        process_paragraph(para, replacements)


def sanitize_filename(name: str) -> str:
    """Supprime les caractères interdits dans les noms de fichiers."""
    return re.sub(r'[\\/*?:"<>|]', "_", str(name).strip())


def generate_documents(
    word_bytes: bytes,
    df: pd.DataFrame,
    fields: set[str],
) -> tuple[bytes, list[dict]]:
    """
    Génère tous les documents Word et les emballe dans un ZIP en mémoire.
    Retourne (zip_bytes, journal_d_erreurs).
    """
    column_map = {
        f: next(c for c in df.columns if c.lower() == f.lower())
        for f in fields
    }

    zip_buffer = io.BytesIO()
    log: list[dict] = []

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, row in df.iterrows():
            row_label = row.get("Nom Fichier", f"ligne_{idx + 2}")
            try:
                # ── Construire le dictionnaire de remplacement (1 seule boucle) ──
                replacements: dict[str, str] = {}
                for field in fields:
                    raw = row[column_map[field]]
                    replacements[field] = format_value(field, raw)

                # ── Appliquer sur une copie fraîche du template ──
                doc = Document(io.BytesIO(word_bytes))
                replace_all(doc, replacements)

                # ── Sauvegarder dans le ZIP ──
                out_buf = io.BytesIO()
                doc.save(out_buf)
                filename = f"{sanitize_filename(row_label)}.docx"
                zf.writestr(filename, out_buf.getvalue())

                log.append({"row": idx + 2, "fichier": filename, "status": "ok", "detail": ""})

            except Exception as exc:
                detail = traceback.format_exc()
                log.append({"row": idx + 2, "fichier": str(row_label), "status": "error", "detail": str(exc)})

    return zip_buffer.getvalue(), log


# ─────────────────────────────────────────────────────────────────────────────
# INTERFACE STREAMLIT
# ─────────────────────────────────────────────────────────────────────────────

# En-tête
st.markdown("""
<div class="main-header">
    <div>
        <h1>📄 Générateur de Documents Juridiques</h1>
        <p>Fusionnez un modèle Word avec vos données Excel en quelques secondes — prêt pour vos contrats, baux, actes et courriers.</p>
        <div class="hero-badges">
            <span class="placeholder-chip">Rapide</span>
            <span class="placeholder-chip">Simple</span>
            <span class="placeholder-chip">Fiable</span>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

# ─── GUIDE & PARAMÈTRES ───────────────────────────────────────────────────────
col_guide, col_opts = st.columns([2, 1], gap="large")
with col_guide:
    st.markdown("""
    <div class="guide-card">
        <h3>📖 Guide d'utilisation</h3>
        <p>Suivez ces étapes simples pour générer vos documents juridiques rapidement.</p>
        <div class="guide-grid">
            <div class="guide-block"><strong>1. Modèle Word</strong>Chargez un `.docx` contenant des placeholders comme <code>{NomColonne}</code>. Les champs avec "date" sont formatés en JJ/MM/AAAA.</div>
            <div class="guide-block"><strong>2. Fichier Excel</strong>Utilisez une colonne <strong>Nom Fichier</strong> et des en-têtes correspondant aux placeholders.</div>
            <div class="guide-block"><strong>3. Génération</strong>Appuyez sur le bouton et téléchargez le ZIP. Les cellules vides deviennent des chaînes vides.</div>
        </div>
    </div>
    """, unsafe_allow_html=True)
with col_opts:
    st.markdown("""
    <div class="option-card">
        <h3>⚙️ Paramètres</h3>
        <p>La génération enregistre un ZIP automatiquement dans votre dossier <strong>Téléchargements</strong>.</p>
        <ul>
            <li>Arrêt automatique en cas d’erreur ou poursuite.</li>
            <li>Nom de ZIP intelligent avec date et heure.</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)
    skip_errors = st.checkbox("Ignorer les lignes en erreur", value=True,
                              help="Si décoché, la génération s'arrête à la première erreur.")
    output_dir = str(Path.home() / "Downloads")
    st.markdown(f'<div class="dir-preview">Fichier ZIP enregistré automatiquement dans : <strong>Dossier téléchargement</strong></div>', unsafe_allow_html=True)

# ─── CONTENU PRINCIPAL ──────────────────────────────────────────────────────
col_left, col_right = st.columns([1, 1], gap="large")

# ── Étape 1 : Modèle Word ──────────────────────────────────────────────────
with col_left:
    st.markdown('<div class="step-card"><h3>📝 Étape 1 — Modèle Word (.docx)</h3>', unsafe_allow_html=True)
    word_file = st.file_uploader("Chargez votre modèle Word", type=["docx"], key="word_upload",
                                  label_visibility="collapsed")

    word_bytes, detected_fields = None, set()
    if word_file:
        try:
            word_bytes = word_file.read()
            doc_preview = Document(io.BytesIO(word_bytes))
            detected_fields = detect_placeholders(doc_preview)
            st.markdown(f'<span class="badge-ok">✓ Modèle chargé</span>', unsafe_allow_html=True)
            if detected_fields:
                st.markdown("**Placeholders détectés :**")
                placeholder_rows = []
                for f in sorted(detected_fields):
                    placeholder_rows.append(f'<span class="placeholder-chip">{{{f}}}</span>')
                st.markdown("""<div style='display:flex; flex-wrap:wrap; gap:0.4rem; margin-top:0.5rem;'>""" + "".join(placeholder_rows) + """</div>""", unsafe_allow_html=True)
            else:
                st.markdown('<span class="badge-warn">⚠ Aucun placeholder trouvé</span>', unsafe_allow_html=True)
        except Exception as e:
            st.markdown(f'<span class="badge-err">✗ Fichier invalide : {e}</span>', unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

# ── Étape 2 : Fichier Excel ────────────────────────────────────────────────
with col_right:
    st.markdown('<div class="step-card"><h3>📊 Étape 2 — Données Excel (.xlsx)</h3>', unsafe_allow_html=True)
    excel_file = st.file_uploader("Chargez votre fichier Excel", type=["xlsx", "xls"], key="excel_upload",
                                   label_visibility="collapsed")

    df_data = None
    if excel_file:
        try:
            df_data = pd.read_excel(excel_file, engine="openpyxl")
            df_data.columns = [c.strip() for c in df_data.columns]

            if "Nom Fichier" not in df_data.columns:
                st.markdown('<span class="badge-err">✗ Colonne "Nom Fichier" manquante</span>', unsafe_allow_html=True)
                df_data = None
            else:
                st.markdown(f'<span class="badge-ok">✓ {len(df_data)} ligne(s) chargée(s)</span>', unsafe_allow_html=True)

                # Vérifier la compatibilité avec le modèle Word
                if detected_fields:
                    missing = [f for f in detected_fields if not any(c.lower() == f.lower() for c in df_data.columns)]
                    if missing:
                        st.markdown(f'<span class="badge-err">✗ Colonnes manquantes : {", ".join(missing)}</span>', unsafe_allow_html=True)
                    else:
                        st.markdown('<span class="badge-ok">✓ Compatibilité Word ↔ Excel confirmée</span>', unsafe_allow_html=True)

                with st.expander("👁 Aperçu des données", expanded=False):
                    st.dataframe(df_data.head(5), use_container_width=True)

        except Exception as e:
            st.markdown(f'<span class="badge-err">✗ Erreur lecture Excel : {e}</span>', unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

st.divider()

# ── Étape 3 : Génération ──────────────────────────────────────────────────
ready = (word_bytes is not None) and (df_data is not None) and bool(detected_fields)

if not ready:
    missing_steps = []
    if word_bytes is None:       missing_steps.append("modèle Word")
    if df_data is None:          missing_steps.append("fichier Excel")
    if word_bytes and not detected_fields: missing_steps.append("placeholders dans le Word")
    st.info(f"⏳ En attente de : **{', '.join(missing_steps)}**")
else:
    # Statistiques avant génération
    n_docs = len(df_data)
    n_fields = len(detected_fields)
    st.markdown("#### 📊 Résumé avant génération")
    c1, c2, c3 = st.columns(3)
    c1.markdown(f'<div class="stat-box"><div class="num">{n_docs}</div><div class="lbl">Documents à générer</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="stat-box"><div class="num">{n_fields}</div><div class="lbl">Placeholders détectés</div></div>', unsafe_allow_html=True)
    c3.markdown(f'<div class="stat-box"><div class="num">ZIP</div><div class="lbl">Format de téléchargement</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    if st.button("🚀 Lancer la génération", use_container_width=True):
        progress_bar = st.progress(0, text="Initialisation...")
        status_area  = st.empty()
        log_area     = st.container()

        all_log: list[dict] = []
        zip_buffer = io.BytesIO()

        output_dir = str(Path.home() / "Downloads")
        timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M")
        zip_name = f"documents_juridiques_{timestamp}.zip"
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, (idx, row) in enumerate(df_data.iterrows()):
                row_label = row.get("Nom Fichier", f"ligne_{idx + 2}")
                pct = int((i + 1) / n_docs * 100)
                progress_bar.progress(pct, text=f"Génération ({i+1}/{n_docs}) — {row_label}")

                try:
                    replacements: dict[str, str] = {}
                    for field in detected_fields:
                        col_name = next(c for c in df_data.columns if c.lower() == field.lower())
                        replacements[field] = format_value(field, row[col_name])

                    doc = Document(io.BytesIO(word_bytes))
                    replace_all(doc, replacements)

                    out_buf = io.BytesIO()
                    doc.save(out_buf)
                    filename = f"{sanitize_filename(str(row_label))}.docx"
                    zf.writestr(filename, out_buf.getvalue())
                    all_log.append({"row": idx + 2, "fichier": filename, "status": "ok", "detail": ""})

                except Exception as exc:
                    detail = traceback.format_exc()
                    all_log.append({"row": idx + 2, "fichier": str(row_label), "status": "error", "detail": str(exc)})
                    if not skip_errors:
                        st.error(f"Arrêt à la ligne {idx + 2} : {exc}")
                        break

        progress_bar.progress(100, text="✅ Génération terminée !")

        # Sauvegarde automatique dans Téléchargements
        try:
            os.makedirs(output_dir, exist_ok=True)
            output_path = os.path.join(output_dir, zip_name)
            with open(output_path, "wb") as f:
                f.write(zip_buffer.getvalue())
            st.success(f"✅ ZIP enregistré dans le dossier téléchargement : {zip_name}")
        except Exception as exc:
            st.warning(f"⚠ Impossible d'écrire dans '{output_dir}' : {exc}")

        # Résultats
        ok_count  = sum(1 for l in all_log if l["status"] == "ok")
        err_count = sum(1 for l in all_log if l["status"] == "error")

        col_ok, col_err = st.columns(2)
        col_ok.markdown(f'<div class="stat-box"><div class="num" style="color:#1E7E34">{ok_count}</div><div class="lbl">Documents générés ✓</div></div>', unsafe_allow_html=True)
        col_err.markdown(f'<div class="stat-box"><div class="num" style="color:#B02A2A">{err_count}</div><div class="lbl">Erreurs ✗</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        if ok_count > 0:
            st.download_button(
                label=f"⬇️ Télécharger {ok_count} document(s) (.zip)",
                data=zip_buffer.getvalue(),
                file_name="documents_generes.zip",
                mime="application/zip",
                use_container_width=True,
            )

        # Journal détaillé
        with st.expander(f"📋 Journal de génération ({len(all_log)} entrées)", expanded=err_count > 0):
            log_df = pd.DataFrame(all_log)
            log_df["status"] = log_df["status"].map({"ok": "✅ OK", "error": "❌ Erreur"})
            st.dataframe(
                log_df[["row", "fichier", "status", "detail"]].rename(columns={
                    "row": "Ligne", "fichier": "Fichier", "status": "Statut", "detail": "Détail erreur"
                }),
                use_container_width=True,
                hide_index=True,
            )

# ─────────────────────────────────────────────────────────────────────────────
# FOOTER
# ─────────────────────────────────────────────────────────────────────────────
st.divider()
st.markdown("""
<div style="text-align:center; color:#888; font-size:.8rem; padding:.5rem">
    Générateur de Documents Juridiques v2.0 · Streamlit Cloud · 
    Développé avec ❤️ par <strong>Achraf Benyounes</strong> ·
    <a href="https://github.com/achrafbenyounes" target="_blank">GitHub</a>
</div>
""", unsafe_allow_html=True)
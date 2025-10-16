#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
scan_arborescence_streamlit.py
Scan récursif d'un dossier depuis Streamlit, export JSON/Excel/Word.
"""

import os
import json
from datetime import datetime
from pathlib import Path
import pandas as pd
from docx import Document
import streamlit as st

# ---------------------------
# Helpers
# ---------------------------
def format_timestamp(ts):
    if ts is None:
        return None
    try:
        return datetime.fromtimestamp(ts).isoformat(sep=' ', timespec='seconds')
    except Exception:
        return str(ts)

def safe_relpath(path, start):
    try:
        return os.path.relpath(path, start)
    except Exception:
        return path

def scan_folder(root_path, follow_symlinks=False, show_progress=True):
    """
    Parcourt root_path et renvoie une liste de dicts décrivant chaque fichier.
    """
    root_path = os.path.abspath(root_path)
    results = []

    for dirpath, dirnames, filenames in os.walk(root_path, followlinks=follow_symlinks):
        for fname in filenames:
            try:
                fp = os.path.join(dirpath, fname)
                st_file = os.stat(fp)
                file_ext = Path(fname).suffix.lower().lstrip('.')
                item = {
                    "title": fname,
                    "extension": file_ext if file_ext != "" else None,
                    "path": fp,
                    "relative_path": safe_relpath(fp, root_path),
                    "folder": dirpath,
                    "size_bytes": st_file.st_size if hasattr(st_file, "st_size") else None,
                    "created": format_timestamp(getattr(st_file, "st_ctime", None)),
                    "modified": format_timestamp(getattr(st_file, "st_mtime", None)),
                }
                results.append(item)
            except Exception as e:
                st.warning(f"Impossible de lire le fichier {fp}: {e}")
    return results

def export_json(results):
    return json.dumps(results, ensure_ascii=False, indent=2)

def export_excel(results):
    df = pd.DataFrame(results)
    return df

def export_word(results, max_rows=2000):
    doc = Document()
    doc.add_heading('Scan arborescence', level=1)
    doc.add_paragraph(f"Date: {datetime.now().isoformat(sep=' ', timespec='seconds')}")
    doc.add_paragraph(f"Nombre de fichiers: {len(results)}")

    headers = ["title", "extension", "relative_path", "folder", "size_bytes", "modified"]
    rows = results[:max_rows]

    table = doc.add_table(rows=1, cols=len(headers))
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h

    for r in rows:
        row_cells = table.add_row().cells
        for i, h in enumerate(headers):
            val = r.get(h, "")
            row_cells[i].text = "" if val is None else str(val)

    if len(results) > max_rows:
        doc.add_paragraph(f"... truncated: only first {max_rows} rows included in this .docx")
    
    return doc

# ---------------------------
# Streamlit App
# ---------------------------
st.title("Scan Arborescence")

folder_path = st.text_input("Chemin du dossier à scanner", value=os.getcwd())

follow_symlinks = st.checkbox("Suivre les liens symboliques", value=False)

if st.button("Scanner"):
    if not os.path.isdir(folder_path):
        st.error(f"Le chemin n'est pas un dossier valide: {folder_path}")
    else:
        with st.spinner("Scan en cours..."):
            results = scan_folder(folder_path, follow_symlinks=follow_symlinks, show_progress=False)
        st.success(f"Scan terminé ! {len(results)} fichiers trouvés.")

        # Aperçu des 50 premiers fichiers
        st.subheader("Aperçu")
        st.dataframe(results[:50])

        # Export JSON
        st.subheader("Exporter")
        json_data = export_json(results)
        st.download_button(
            label="Télécharger JSON",
            data=json_data,
            file_name=f"scan_{Path(folder_path).name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json",
            mime="application/json"
        )

        # Export Excel
        try:
            df = export_excel(results)
            st.download_button(
                label="Télécharger Excel",
                data=df.to_excel(index=False, engine='openpyxl'),
                file_name=f"scan_{Path(folder_path).name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            st.warning(f"Export Excel impossible: {e}")

        # Export Word
        try:
            doc = export_word(results)
            from io import BytesIO
            doc_stream = BytesIO()
            doc.save(doc_stream)
            doc_stream.seek(0)
            st.download_button(
                label="Télécharger Word",
                data=doc_stream,
                file_name=f"scan_{Path(folder_path).name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        except Exception as e:
            st.warning(f"Export Word impossible: {e}")

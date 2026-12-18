import os
import tempfile

import streamlit as st

from size_style_core import extract_from_path, summarize, to_dataframe, category_rank


def process_uploads(uploaded_files):
    """Process each file independently and merge all successful quantities."""
    entries = []
    file_summaries = []
    errors = []

    for uploaded_file in uploaded_files:
        tmp_path = None
        try:
            suffix = os.path.splitext(uploaded_file.name)[1].lower()
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                tmp_path = tmp.name
                tmp.write(uploaded_file.getvalue())
            result = extract_from_path(tmp_path)
            total = int(sum(result.agg.values()))
            entries.extend(result.agg.items())
            file_summaries.append({
                "File": uploaded_file.name,
                "Total items": total,
                "Unique combos": result.unique_count,
            })
        except Exception as exc:
            errors.append((uploaded_file.name, str(exc)))
        finally:
            if tmp_path is not None:
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    return summarize(entries), file_summaries, errors


def main():

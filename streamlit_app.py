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
    st.title("Style–Size Extractor")
    st.write("Bir veya birden fazla PDF/TXT dosyası yükle. Tüm sonuçları tek tabloda gör.")

    uploaded_files = st.file_uploader(
        "PDF veya TXT dosyalarını yükle",
        type=["pdf", "txt"],
        accept_multiple_files=True,
    )
    if not uploaded_files:
        return

    with st.spinner("Dosyalar işleniyor..."):
        result, file_summaries, errors = process_uploads(uploaded_files)

    if errors:
        st.warning(f"{len(errors)} dosya işlenemedi ve toplama dahil edilmedi.")
        with st.expander("Dosya hataları"):
            for filename, error in errors:
                st.text(f"{filename}: {error}")

    if not file_summaries:
        st.error("Hiçbir dosya işlenemedi.")
        return

    st.subheader("Dosya özeti")
    st.write(f"İşlenen dosya: {len(file_summaries)} / {len(uploaded_files)}")
    st.dataframe(file_summaries, use_container_width=True)
    empty_files = [row["File"] for row in file_summaries if row["Total items"] == 0]
    if empty_files:
        st.warning("Ürün bulunamayan dosyalar: " + ", ".join(empty_files))

    df = to_dataframe(result.agg)
    st.subheader("Birleşik özet")
    total_items = int(sum(result.agg.values()))
    sweatshirt_total = result.sweatshirt_nonhoodie_total
    hoodie_total = result.hoodie_total
    vneck_total = 0
    longsleeve_total = 0
    adult_tee_total = 0
    youth_total = 0
    toddler_total = 0
    onesie_total = 0
    apron_total = 0
    tote_total = 0

    for style, q in result.agg.items():
        cat = category_rank(style)
        s_lower = style.lower()
        if cat == 1:
            longsleeve_total += q
        elif cat == 3:
            adult_tee_total += q
        elif cat in (4, 5):
            youth_total += q
        elif cat in (6, 7):
            toddler_total += q
        elif cat == 8:
            onesie_total += q
        elif cat == 10:
            vneck_total += q
        if "apron" in s_lower:
            apron_total += q
        if "tote" in s_lower:
            tote_total += q

    st.markdown(
        f"""
**Total unique combos:** {result.unique_count}  
**Total items:** {total_items}  

**By Category**  
- Sweatshirts (non-hoodie): **{sweatshirt_total}**  
- Hoodies: **{hoodie_total}**  
- Adult Short Sleeve / Tees: **{adult_tee_total}**  
- V-Neck: **{vneck_total}**  
- Long Sleeve: **{longsleeve_total}**  
- Youth (all): **{youth_total}**  
- Toddler (all): **{toddler_total}**  
- Onesie / Baby Bodysuit: **{onesie_total}**  
- Apron: **{apron_total}**  
- Tote Bag: **{tote_total}**  
"""
    )

    st.subheader("Birleşik detaylı tablo (Style / Size)")
    st.dataframe(df)

    st.subheader("Dışa aktarım")
    csv_data = df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="CSV indir",
        data=csv_data,
        file_name="style_size_summary.csv",
        mime="text/csv",
    )


if __name__ == "__main__":
    main()

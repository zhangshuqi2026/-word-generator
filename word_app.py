import streamlit as st
import io
import zipfile
from openpyxl import load_workbook
from docx import Document

st.set_page_config(page_title="Batch Word Generator", page_icon="📄")
st.title("📄 Batch Word Generator")
st.write("Upload an Excel name list and a Word template (use `{{name}}` in the template). Generate hundreds of personalized Word files and download as a ZIP!")

uploaded_excel = st.file_uploader("1. Upload Excel name list (first column = names)", type=["xlsx"])
uploaded_word = st.file_uploader("2. Upload Word template (put {{name}} where the name should go)", type=["docx"])

def replace_in_paragraph(paragraph, old, new):
    if old not in paragraph.text:
        return
    for run in paragraph.runs:
        if old in run.text:
            run.text = run.text.replace(old, new)
            return
    paragraph.runs[0].text = paragraph.text.replace(old, new)
    for run in paragraph.runs[1:]:
        run.text = ""

if st.button("🚀 Generate Now"):
    if not uploaded_excel or not uploaded_word:
        st.warning("Please upload both the Excel name list and the Word template.")
    else:
        with st.spinner("Generating documents..."):
            try:
                wb = load_workbook(io.BytesIO(uploaded_excel.getvalue()), data_only=True)
                ws = wb.active
                names = [row[0] for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]

                if not names:
                    st.error("No names found in the first column (row 1 is treated as header).")
                else:
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                        for name in names:
                            doc = Document(io.BytesIO(uploaded_word.getvalue()))
                            for paragraph in doc.paragraphs:
                                for placeholder in ["{{name}}", "{{Name}}", "{{姓名}}"]:
                                    replace_in_paragraph(paragraph, placeholder, str(name))
                            doc_buffer = io.BytesIO()
                            doc.save(doc_buffer)
                            zip_file.writestr(f"Document_{name}.docx", doc_buffer.getvalue())

                    st.success(f"🎉 Done! Generated {len(names)} Word files.")
                    st.download_button(
                        label="📥 Download All (ZIP)",
                        data=zip_buffer.getvalue(),
                        file_name="generated_documents.zip",
                        mime="application/zip"
                    )
            except Exception as e:
                st.error(f"Error: {e}")

st.markdown("---")
st.caption("If this tool saves you time, please ⭐ the repo on GitHub.")

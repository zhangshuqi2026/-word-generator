import streamlit as st
import os
from pathlib import Path
import io
import zipfile
from openpyxl import load_workbook
from docx import Document

st.set_page_config(page_title="Word批量生成神器", page_icon="📄")
st.title("📄 批量生成 Word 文档神器")
st.write("上传 Excel 名单和 Word 模板（含 `{{姓名}}`），一键生成几百份专属文档并打包下载！")

# 上传两个文件
uploaded_excel = st.file_uploader("1. 上传你的 Excel 名单（第一列为姓名）", type=["xlsx"])
uploaded_word = st.file_uploader("2. 上传你的 Word 模板（里面写上 {{姓名}}）", type=["docx"])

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

if st.button("🚀 开始批量生成"):
    if not uploaded_excel or not uploaded_word:
        st.warning("请确保同时上传了 Excel 名单和 Word 模板！")
    else:
        with st.spinner("正在疯狂生成中，请稍候..."):
            try:
                # 1. 读取名单
                wb = load_workbook(io.BytesIO(uploaded_excel.getvalue()), data_only=True)
                ws = wb.active
                names = [row[0] for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]
                
                if not names:
                    st.error("Excel 里没读到名字，请检查第一列（跳过第一行表头）是否有数据。")
                else:
                    # 2. 准备打包成 ZIP
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                        
                        # 3. 循环生成 Word
                        for name in names:
                            doc = Document(io.BytesIO(uploaded_word.getvalue()))
                            for paragraph in doc.paragraphs:
                                replace_in_paragraph(paragraph, "{{姓名}}", str(name))
                            
                            # 保存到内存并写入 ZIP
                            doc_buffer = io.BytesIO()
                            doc.save(doc_buffer)
                            zip_file.writestr(f"专属_{name}.docx", doc_buffer.getvalue())
                    
                    st.success(f"🎉 搞定！成功生成了 {len(names)} 份 Word 文档。")
                    
                    # 4. 提供 ZIP 下载
                    st.download_button(
                        label="📥 点击下载全部 Word (ZIP压缩包)",
                        data=zip_buffer.getvalue(),
                        file_name="批量Word文档.zip",
                        mime="application/zip"
                    )
            except Exception as e:
                st.error(f"出错了：{e}")
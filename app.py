import io
import os
import re
import streamlit as st
from PyPDF2 import PdfReader
from docx import Document

# 1. 페이지 기본 설정 및 제목
st.set_page_config(page_title="PDF to DOCX Converter", layout="centered")
st.title("📄 PDF to DOCX 변환기")
st.write("PDF 파일을 업로드하시면 Word(.docx) 파일로 안전하게 변환해 드립니다.")

def clean_xml_text(text):
    """
    Remove characters that are illegal in XML/Word documents.
    Keeps normal text, tabs, newlines, and carriage returns.
    """
    if text is None:
        return ""
    return re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", text)

def pdf_to_docx_stream(pdf_file):
    """
    업로드된 PDF 파일 객체(Stream)를 읽어서 Word 파일 객체(BytesIO)로 반환합니다.
    """
    reader = PdfReader(pdf_file, strict=False)
    doc = Document()

    for i, page in enumerate(reader.pages):
        text = page.extract_text()

        if text:
            text = clean_xml_text(text)
            for line in text.splitlines():
                line = clean_xml_text(line)
                if line.strip():
                    doc.add_paragraph(line)
                else:
                    doc.add_paragraph()

        if i < len(reader.pages) - 1:
            doc.add_page_break()
            
    # 파일 시스템 대신 메모리 버퍼(Stream)에 저장하여 웹 다운로드에 적합하게 만듭니다.
    docx_buffer = io.BytesIO()
    doc.save(docx_buffer)
    docx_buffer.seek(0)
    return docx_buffer

# 2. 파일 업로드 컴포넌트
uploaded_file = st.file_uploader("PDF 파일을 선택하세요", type=["pdf"])

if uploaded_file is not None:
    # 원본 파일명 추출 및 저장할 docx 파일명 생성
    filename = os.path.splitext(uploaded_file.name)[0]
    docx_filename = f"{filename}.docx"
    
    # 변환 진행 상황 표시
    with st.spinner("변환 중입니다..."):
        try:
            # 변환 실행
            converted_docx = pdf_to_docx_stream(uploaded_file)
            st.success("완료!")
            
            # 3. 다운로드 버튼 제공
            st.download_button(
                label="📥 변환된 Word 파일 다운로드",
                data=converted_docx,
                file_name=docx_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        except Exception as e:
            st.error(f"오류가 발생했습니다: {e}")

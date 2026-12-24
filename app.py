
import streamlit as st
import fitz
import io
import re
import os
import hashlib
import unicodedata
import pandas as pd

from difflib import SequenceMatcher
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
)
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from datetime import datetime


# ==========================================
# 1. PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="DocuTrace",
    page_icon="📝",
    layout="wide"
)


# ==========================================
# 2. CUSTOM CSS
# ==========================================

st.markdown("""
<style>

.stApp {
    background-color: #FAFAFF;
}

.main-title {
    font-size: 42px;
    font-weight: 800;
    color: #5546A5;
}

.subtitle {
    color: #77748D;
    font-size: 16px;
}

.metric-card {
    background-color: white;
    padding: 20px;
    border-radius: 14px;
    border: 1px solid #E8E5F5;
    text-align: center;
}

.metric-number {
    font-size: 30px;
    font-weight: bold;
    color: #5546A5;
}

.metric-label {
    color: #77748D;
    font-size: 14px;
}

div.stButton > button {
    background-color: #6655C7;
    color: black;
    border-radius: 9px;
    border: none;
    padding: 10px;
    font-weight: bold;
}

div.stButton > button:hover {
    background-color: #5141A7;
    color: white;
}

</style>
""", unsafe_allow_html=True)


# ==========================================
# 3. HEADER
# ==========================================

st.markdown(
    '<div class="main-title">📝 DocuTrace</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitle">'
    'Document Integrity & Hidden Change Detection'
    '</div>',
    unsafe_allow_html=True
)

st.write("")

st.info(
    "Upload two documents to identify visible and hidden "
    "differences between them."
)


# ==========================================
# 4. INVISIBLE CHARACTER DATABASE
# ==========================================

INVISIBLE_CHARS = {
    "\u200b": "Zero Width Space",
    "\u200c": "Zero Width Non-Joiner",
    "\u200d": "Zero Width Joiner",
    "\ufeff": "Byte Order Mark",
    "\u00ad": "Soft Hyphen",
    "\u2060": "Word Joiner",
    "\u00a0": "Non-Breaking Space",
    "\u202f": "Narrow Non-Breaking Space",
    "\u2009": "Thin Space",
    "\u200a": "Hair Space",
    "\u2028": "Line Separator",
    "\u2029": "Paragraph Separator",
}


# ==========================================
# 5. LOOKALIKE CHARACTER DATABASE
# ==========================================

CONFUSABLE_CHARS = {

    "а": "a",
    "е": "e",
    "о": "o",
    "р": "p",
    "с": "c",
    "х": "x",
    "і": "i",

    "Α": "A",
    "Β": "B",
    "Ε": "E",
    "Ο": "O",

}


# ==========================================
# 6. FILE HASH
# ==========================================

def calculate_hash(data):

    return hashlib.sha256(data).hexdigest()


# ==========================================
# 7. DOCUMENT EXTRACTION
# ==========================================

def extract_document(uploaded_file):

    file_bytes = uploaded_file.getvalue()

    filename = uploaded_file.name.lower()

    text = ""
    formatting = []
    metadata = {}

    if filename.endswith(".pdf"):

        pdf = fitz.open(
            stream=file_bytes,
            filetype="pdf"
        )

        pages = []

        for page in pdf:

            pages.append(
                page.get_text("text")
            )

        text = "\n".join(pages)

        metadata = pdf.metadata or {}

        file_type = "PDF"

    elif filename.endswith(".docx"):

        document = Document(
            io.BytesIO(file_bytes)
        )

        paragraphs = []

        for p_index, paragraph in enumerate(
            document.paragraphs, start=1
        ):

            paragraphs.append(paragraph.text)

            for r_index, run in enumerate(
                paragraph.runs, start=1
            ):

                if run.text:

                    formatting.append({

                        "Paragraph": p_index,

                        "Run": r_index,

                        "Text": run.text,

                        "Font": run.font.name,

                        "Font Size": (
                            round(run.font.size.pt, 2)
                            if run.font.size else None
                        ),

                        "Bold": run.bold,

                        "Italic": run.italic,

                        "Underline": run.underline

                    })

        text = "\n".join(paragraphs)

        props = document.core_properties

        metadata = {

            "Author": props.author,

            "Title": props.title,

            "Subject": props.subject,

            "Created": str(props.created),

            "Modified": str(props.modified),

            "Last Modified By": props.last_modified_by

        }

        file_type = "DOCX"

    else:

        raise ValueError("Unsupported file format")

    return {

        "name": uploaded_file.name,

        "text": text,

        "formatting": formatting,

        "metadata": metadata,

        "type": file_type,

        "hash": calculate_hash(file_bytes)

    }


# ==========================================
# 8. TEXT COMPARISON
# ==========================================

def compare_text(text_a, text_b):

    matcher = SequenceMatcher(
        None,
        text_a,
        text_b,
        autojunk=False
    )

    differences = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():

        if tag != "equal":

            differences.append({

                "Change Type": tag.upper(),

                "Original Position": i1,

                "Modified Position": j1,

                "Original Text": repr(text_a[i1:i2]),

                "Modified Text": repr(text_b[j1:j2])

            })

    return differences


# ==========================================
# 9. INVISIBLE CHARACTER DETECTOR
# ==========================================

def detect_invisible(text, document_name):

    results = []

    for index, char in enumerate(text):

        if char in INVISIBLE_CHARS:

            results.append({

                "Document": document_name,

                "Position": index,

                "Character": repr(char),

                "Unicode": f"U+{ord(char):04X}",

                "Description": INVISIBLE_CHARS[char]

            })

        else:

            category = unicodedata.category(char)

            if category in ("Cc", "Cf") and char not in "\n\r\t":

                results.append({

                    "Document": document_name,

                    "Position": index,

                    "Character": repr(char),

                    "Unicode": f"U+{ord(char):04X}",

                    "Description": unicodedata.name(
                        char, "Unknown control character"
                    )

                })

    return results


# ==========================================
# 10. LOOKALIKE CHARACTER DETECTOR
# ==========================================

def detect_lookalikes(text, document_name):

    results = []

    for index, char in enumerate(text):

        if char in CONFUSABLE_CHARS:

            results.append({

                "Document": document_name,

                "Position": index,

                "Character": char,

                "Unicode": f"U+{ord(char):04X}",

                "Looks Like": CONFUSABLE_CHARS[char],

                "Unicode Name": unicodedata.name(
                    char, "Unknown"
                )

            })

    return results


# ==========================================
# 11. FORMATTING COMPARISON
# ==========================================

def compare_formatting(format_a, format_b):

    differences = []

    properties = [
        "Font",
        "Font Size",
        "Bold",
        "Italic",
        "Underline"
    ]

    max_length = max(
        len(format_a),
        len(format_b)
    )

    for index in range(max_length):

        a = (
            format_a[index]
            if index < len(format_a)
            else {}
        )

        b = (
            format_b[index]
            if index < len(format_b)
            else {}
        )

        for prop in properties:

            value_a = a.get(prop)

            value_b = b.get(prop)

            if value_a != value_b:

                differences.append({

                    "Run": index + 1,

                    "Property": prop,

                    "Document A": str(value_a),

                    "Document B": str(value_b),

                    "Text A": a.get("Text", ""),

                    "Text B": b.get("Text", "")

                })

    return differences


# ==========================================
# 12. METADATA COMPARISON
# ==========================================

def compare_metadata(metadata_a, metadata_b):

    results = []

    all_keys = set(metadata_a) | set(metadata_b)

    for key in sorted(all_keys):

        value_a = metadata_a.get(key)

        value_b = metadata_b.get(key)

        if value_a != value_b:

            results.append({

                "Property": key,

                "Document A": str(value_a),

                "Document B": str(value_b)

            })

    return results


# ==========================================
# 13. PDF REPORT GENERATOR
# ==========================================

def generate_report(summary, differences,
                    invisible, lookalikes, formatting):

    buffer = io.BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4
    )

    styles = getSampleStyleSheet()

    content = []

    content.append(
        Paragraph(
            "FontGhost - Analysis Report",
            styles["Title"]
        )
    )

    content.append(Spacer(1, 15))

    content.append(
        Paragraph(
            "Generated: " + datetime.now().strftime(
                "%d-%m-%Y %H:%M"
            ),
            styles["Normal"]
        )
    )

    content.append(Spacer(1, 20))

    table_data = [
        ["Analysis Category", "Count"]
    ]

    for key, value in summary.items():

        table_data.append([
            key,
            str(value)
        ])

    table = Table(
        table_data,
        colWidths=[300, 150]
    )

    table.setStyle(
        TableStyle([

            ("BACKGROUND", (0, 0), (-1, 0),
             colors.HexColor("#6655C7")),

            ("TEXTCOLOR", (0, 0), (-1, 0),
             colors.white),

            ("GRID", (0, 0), (-1, -1), 0.5,
             colors.grey),

            ("PADDING", (0, 0), (-1, -1), 8)

        ])
    )

    content.append(table)

    sections = [

        ("Text Differences", differences),

        ("Invisible Characters", invisible),

        ("Lookalike Characters", lookalikes),

        ("Formatting Differences", formatting)

    ]

    for title, rows in sections:

        content.append(Spacer(1, 18))

        content.append(
            Paragraph(title, styles["Heading2"])
        )

        if not rows:

            content.append(
                Paragraph(
                    "No findings detected.",
                    styles["Normal"]
                )
            )

        for row in rows[:100]:

            line = " | ".join(
                f"{key}: {str(value)[:100]}"
                for key, value in row.items()
            )

            content.append(
                Paragraph(
                    line.replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;"),
                    styles["BodyText"]
                )
            )

            content.append(Spacer(1, 6))

    content.append(Spacer(1, 20))

    content.append(
        Paragraph(
            "Note: Findings are indicators for review, "
            "not proof of document tampering. Results "
            "depend on the information extracted from "
            "each file format.",
            styles["Italic"]
        )
    )

    pdf.build(content)

    return buffer.getvalue()


# ==========================================
# 14. FILE UPLOAD SECTION
# ==========================================

st.markdown("---")

col1, col2 = st.columns(2)

with col1:

    st.subheader("📄 Original Document")

    file_a = st.file_uploader(
        "Upload Document A",
        type=["pdf", "docx"],
        key="original"
    )

with col2:

    st.subheader("📝 Modified Document")

    file_b = st.file_uploader(
        "Upload Document B",
        type=["pdf", "docx"],
        key="modified"
    )


# ==========================================
# 15. ANALYZE BUTTON
# ==========================================

if st.button(
    "🔍 Analyze Documents",
    use_container_width=True
):

    if file_a is None or file_b is None:

        st.warning(
            "Please upload both documents first."
        )

    else:

        try:

            with st.spinner(
                "Analyzing documents..."
            ):

                document_a = extract_document(file_a)

                document_b = extract_document(file_b)

                # Text comparison

                text_differences = compare_text(
                    document_a["text"],
                    document_b["text"]
                )

                # Invisible characters

                invisible = (
                    detect_invisible(
                        document_a["text"],
                        "Document A"
                    )
                    +
                    detect_invisible(
                        document_b["text"],
                        "Document B"
                    )
                )

                # Lookalike characters

                lookalikes = (
                    detect_lookalikes(
                        document_a["text"],
                        "Document A"
                    )
                    +
                    detect_lookalikes(
                        document_b["text"],
                        "Document B"
                    )
                )

                # Formatting comparison

                if (
                    document_a["type"] == "DOCX"
                    and document_b["type"] == "DOCX"
                ):

                    formatting = compare_formatting(
                        document_a["formatting"],
                        document_b["formatting"]
                    )

                else:

                    formatting = []

                # Metadata comparison

                metadata = compare_metadata(
                    document_a["metadata"],
                    document_b["metadata"]
                )

                # Summary

                summary = {

                    "Text Differences": len(
                        text_differences
                    ),

                    "Invisible Characters": len(
                        invisible
                    ),

                    "Lookalike Characters": len(
                        lookalikes
                    ),

                    "Formatting Differences": len(
                        formatting
                    ),

                    "Metadata Differences": len(
                        metadata
                    )

                }

                st.session_state["results"] = {

                    "a": document_a,

                    "b": document_b,

                    "differences": text_differences,

                    "invisible": invisible,

                    "lookalikes": lookalikes,

                    "formatting": formatting,

                    "metadata": metadata,

                    "summary": summary

                }

        except Exception as error:

            st.error(
                f"Error analyzing documents: {error}"
            )


# ==========================================
# 16. RESULTS DASHBOARD
# ==========================================

if "results" in st.session_state:

    result = st.session_state["results"]

    st.markdown("---")

    st.header("📊 Analysis Dashboard")

    st.caption(
        f"{result['a']['name']}  vs  "
        f"{result['b']['name']}"
    )

    # Metrics

    metric_cols = st.columns(5)

    for col, (label, value) in zip(
        metric_cols,
        result["summary"].items()
    ):

        with col:

            st.markdown(
                f"""
                <div class="metric-card">
                    <div class="metric-number">
                        {value}
                    </div>
                    <div class="metric-label">
                        {label}
                    </div>
                </div>
                """,
                unsafe_allow_html=True
            )

    st.write("")

    # Tabs

    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([

        "Text Differences",

        "Invisible Characters",

        "Lookalike Characters",

        "Formatting",

        "Metadata",

        "Document Preview"

    ])

    with tab1:

        st.subheader("Character-Level Comparison")

        if result["differences"]:

            st.dataframe(
                pd.DataFrame(
                    result["differences"]
                ),
                use_container_width=True,
                hide_index=True
            )

        else:

            st.success(
                "No text differences detected."
            )

    with tab2:

        st.subheader("Invisible Character Analysis")

        if result["invisible"]:

            st.dataframe(
                pd.DataFrame(
                    result["invisible"]
                ),
                use_container_width=True,
                hide_index=True
            )

        else:

            st.success(
                "No supported invisible characters detected."
            )

    with tab3:

        st.subheader("Suspicious Unicode Characters")

        if result["lookalikes"]:

            st.dataframe(
                pd.DataFrame(
                    result["lookalikes"]
                ),
                use_container_width=True,
                hide_index=True
            )

        else:

            st.success(
                "No characters from the prototype's "
                "confusable-character list were found."
            )

    with tab4:

        st.subheader("Formatting Analysis")

        if result["formatting"]:

            st.dataframe(
                pd.DataFrame(
                    result["formatting"]
                ),
                use_container_width=True,
                hide_index=True
            )

        else:

            st.info(
                "No supported formatting differences found. "
                "Formatting comparison currently supports "
                "DOCX files only."
            )

    with tab5:

        st.subheader("Document Metadata")

        if result["metadata"]:

            st.dataframe(
                pd.DataFrame(
                    result["metadata"]
                ),
                use_container_width=True,
                hide_index=True
            )

        else:

            st.success(
                "No metadata differences found."
            )

    with tab6:

        left, right = st.columns(2)

        with left:

            st.markdown("**Original Document**")

            st.text_area(
                "Document A text",
                result["a"]["text"],
                height=300,
                disabled=True,
                key="text_a"
            )

        with right:

            st.markdown("**Modified Document**")

            st.text_area(
                "Document B text",
                result["b"]["text"],
                height=300,
                disabled=True,
                key="text_b"
            )

    # Hash comparison

    st.markdown("---")

    st.subheader("🔐 Document Integrity")

    hash_col1, hash_col2 = st.columns(2)

    with hash_col1:

        st.write("Document A SHA-256")

        st.code(result["a"]["hash"])

    with hash_col2:

        st.write("Document B SHA-256")

        st.code(result["b"]["hash"])

    if result["a"]["hash"] == result["b"]["hash"]:

        st.success(
            "The uploaded files have identical SHA-256 hashes."
        )

    else:

        st.warning(
            "The uploaded files have different SHA-256 hashes."
        )

    # Report generation

    st.markdown("---")

    st.subheader("📥 Download Analysis Report")

    pdf_report = generate_report(

        result["summary"],

        result["differences"],

        result["invisible"],

        result["lookalikes"],

        result["formatting"]

    )

    st.download_button(

        label="Download PDF Report",

        data=pdf_report,

        file_name="FontGhost_Report.pdf",

        mime="application/pdf",

        use_container_width=True

    )

    with st.expander("Technical limitations"):

        st.write(
            "PDF extraction is text-based. Scanned PDFs "
            "require OCR, which is not included."
        )

        st.write(
            "DOCX formatting comparison uses paragraph "
            "run order. Complex tables, headers, footers, "
            "tracked changes and embedded objects are "
            "not fully analyzed."
        )

        st.write(
            "The lookalike character detector uses a "
            "small demonstration mapping, not a complete "
            "Unicode confusables database."
        )

        st.write(
            "Metadata differences do not prove tampering. "
            "PDF extraction may omit or normalize certain "
            "characters and formatting information."
        )


# ==========================================
# 17. FOOTER
# ==========================================

st.markdown("---")

st.markdown(
    "<center>FontGhost | Document Integrity "
    "& Hidden Change Detection</center>",
    unsafe_allow_html=True
)

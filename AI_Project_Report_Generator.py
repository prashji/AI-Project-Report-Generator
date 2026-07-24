
# ============================================================
# IMPORT LIBRARIES
# ============================================================

import os
import io
import time
import zipfile
import tempfile
from datetime import datetime

# Streamlit
import streamlit as st

# Environment Variables
from dotenv import load_dotenv

# Gemini AI
import google.generativeai as genai

# PDF Reader
import PyPDF2

# DOCX Reader & Writer
from docx import Document

# PDF Generator
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer
)
from reportlab.lib.styles import getSampleStyleSheet

# Images
from PIL import Image

# Data
import pandas as pd

# Markdown Support
import markdown

# ============================================================
# LOAD ENVIRONMENT VARIABLES
# ============================================================

load_dotenv()

# ============================================================
# GEMINI API CONFIGURATION
# ============================================================

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

if GEMINI_API_KEY:
    genai.configure(api_key=GEMINI_API_KEY)


# ============================================================
# STREAMLIT PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="AI Project Report Generator",
    page_icon="📘",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={
        "Get Help": None,
        "Report a bug": None,
        "About": """
# AI Project Report Generator

Premium AI-powered Project Report Generator

Features:
• AI Project Analysis
• Automatic Report Generation
• DOCX Export
• PDF Export
• AI Chat Assistant

Version: 1.0
"""
    }
)


# ============================================================
# SESSION STATE
# ============================================================

if "generated_report" not in st.session_state:
    st.session_state.generated_report = ""

if "project_text" not in st.session_state:
    st.session_state.project_text = ""

if "chat_history" not in st.session_state:
    st.session_state.chat_history = []

if "project_title" not in st.session_state:
    st.session_state.project_title = ""

if "analysis_complete" not in st.session_state:
    st.session_state.analysis_complete = False
if "analysis" not in st.session_state:
    st.session_state.analysis = ""

if "report_generated" not in st.session_state:
    st.session_state.report_generated = False



# ============================================================
# PREMIUM CSS
# ============================================================

st.markdown("""
<style>

/* Google Font */
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700&display=swap');

html, body, [class*="css"]{
    font-family: 'Poppins', sans-serif;
}

/* Main App */
.stApp{
    background: linear-gradient(135deg,#0f172a,#1e293b,#111827);
    color: white;
}

/* Main Container */
.block-container{
    padding-top:2rem;
    padding-left:2rem;
    padding-right:2rem;
    padding-bottom:2rem;
}

/* =========================
   SIDEBAR
========================= */

section[data-testid="stSidebar"]{
    background:#111827;
    border-right:1px solid rgba(255,255,255,0.08);
    width:320px !important;
}

section[data-testid="stSidebar"] *{
    color:white !important;
}

/* Glass Card */

.glass-card{
    background:rgba(255,255,255,.08);
    backdrop-filter:blur(15px);
    border-radius:18px;
    border:1px solid rgba(255,255,255,.12);
    padding:25px;
    margin-bottom:20px;
    box-shadow:0 8px 25px rgba(0,0,0,.30);
}

/* Headings */

h1,h2,h3,h4{
    color:white;
    font-weight:700;
}

p{
    color:#E5E7EB;
}

/* Buttons */

.stButton>button{
    width:100%;
    border-radius:12px;
    border:none;
    padding:12px;
    background:#2563EB;
    color:white;
    font-weight:bold;
}

.stButton>button:hover{
    background:#1D4ED8;
}

/* Inputs */

.stTextInput input,
.stTextArea textarea{
    border-radius:10px !important;
}

.stSelectbox div,
.stMultiSelect div{
    border-radius:10px;
}

/* File Uploader */

[data-testid="stFileUploader"]{
    border-radius:12px;
}

/* Metrics */

[data-testid="metric-container"]{
    background:rgba(255,255,255,.08);
    border-radius:15px;
    padding:15px;
}

/* Hide Streamlit Menu */

#MainMenu{
    visibility:hidden;
}

footer{
    visibility:hidden;
}

/* IMPORTANT:
   Header ko hide mat karo.
   Isse kuch versions me sidebar/toggle problem hoti hai.
*/

</style>
""", unsafe_allow_html=True)

# ============================================================
# CURRENT DATE & TIME
# ============================================================

current_datetime = datetime.now()
current_date = current_datetime.strftime("%d %B %Y")
current_time = current_datetime.strftime("%I:%M %p")

# ============================================================
# PREMIUM HEADER
# ============================================================

st.markdown("""
<div class="glass-card">

<h1 style="text-align:center;">
📘 AI Project Report Generator
</h1>

<p style="text-align:center;font-size:18px;">
Generate professional college project reports using Artificial Intelligence.
</p>

</div>
""", unsafe_allow_html=True)

col1, col2, col3 = st.columns(3)

with col1:
    st.metric("📅 Date", current_date)

with col2:
    st.metric("🕒 Time", current_time)

with col3:
    st.metric("🤖 AI Model", "Gemini")



# ============================================================
# PREMIUM SIDEBAR
# ============================================================

with st.sidebar:

    st.markdown("""
    <h2 style='text-align:center;color:#4CAF50;'>
        🤖 AI Report Generator
    </h2>
    """, unsafe_allow_html=True)

    st.markdown("---")

    # Navigation
    st.subheader("📂 Navigation")

    page = st.radio(
        "Go To",
        [
            "🏠 Home",
            "📤 Upload Project",
            "🤖 AI Analysis",
            "📝 Generate Report",
            "💬 AI Chat",
            "⬇️ Downloads"
        ]
    )

    st.markdown("---")

    # Project Information
    st.subheader("📋 Project Information")

    project_title = st.text_input(
        "Project Title",
        placeholder="Enter your project title..."
    )

    student_name = st.text_input(
        "Student Name",
        placeholder="Enter student name..."
    )

    college_name = st.text_input(
        "College Name",
        placeholder="Enter college name..."
    )

    guide_name = st.text_input(
        "Guide Name",
        placeholder="Enter guide name..."
    )

    academic_year = st.text_input(
        "Academic Year",
        value="2026-2027"
    )

    st.markdown("---")

    # AI Settings
    st.subheader("⚙ AI Settings")

    report_language = st.selectbox(
        "Language",
        [
            "English",
            "Hindi",
            "Gujarati"
        ]
    )

    report_length = st.select_slider(
        "Report Length",
        options=[
            "Short",
            "Medium",
            "Long"
        ],
        value="Long"
    )

    creativity = st.slider(
        "AI Creativity",
        0.0,
        1.0,
        0.7,
        0.1
    )

    st.markdown("---")

    # Status
    st.subheader("📊 Project Status")

    if GEMINI_API_KEY:
        st.success("✅ Gemini Connected")
    else:
        st.error("❌ Gemini API Missing")

    st.info(f"📅 {current_date}")
    st.info(f"🕒 {current_time}")

    st.markdown("---")

    st.subheader("👨‍💻 Developer")

    st.write("AI Project Report Generator")
    st.caption("Single File Premium Version")

    st.markdown("---")

    st.caption("© 2026 All Rights Reserved")


# ============================================================
# HOME PAGE
# ============================================================

if page == "🏠 Home":

    st.markdown("""
    <div class="glass-card">
        <h2 style="text-align:center;">🚀 Welcome to AI Project Report Generator</h2>
        <p style="text-align:center;font-size:18px;">
            Upload your project files and generate a complete professional
            college report using Artificial Intelligence.
        </p>
    </div>
    """, unsafe_allow_html=True)

    # --------------------------------------------------------

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.metric("📄 Reports", "Unlimited")

    with col2:
        st.metric("🤖 AI", "Gemini")

    with col3:
        st.metric("📤 Upload", "ZIP / PDF / DOCX / TXT")

    with col4:
        st.metric("📥 Export", "DOCX & PDF")

    st.markdown("---")

    # --------------------------------------------------------

    st.subheader("✨ Main Features")

    c1, c2 = st.columns(2)

    with c1:

        st.markdown("""
<div class="glass-card">

### 📤 Smart Project Upload

✔ ZIP Projects

✔ PDF Files

✔ DOCX Files

✔ TXT Files

</div>
""", unsafe_allow_html=True)

        st.markdown("""
<div class="glass-card">

### 🤖 AI Analysis

✔ Source Code Analysis

✔ Project Summary

✔ Technologies Detection

✔ AI Suggestions

</div>
""", unsafe_allow_html=True)

    with c2:

        st.markdown("""
<div class="glass-card">

### 📝 Report Generator

✔ Cover Page

✔ Certificate

✔ Abstract

✔ Literature Review

✔ Conclusion

</div>
""", unsafe_allow_html=True)

        st.markdown("""
<div class="glass-card">

### 📥 Export

✔ DOCX

✔ PDF

✔ AI Chat

✔ Professional Format

</div>
""", unsafe_allow_html=True)

    st.markdown("---")

    st.subheader("⚡ How It Works")

    st.info("""
1️⃣ Upload your project

2️⃣ AI reads your files

3️⃣ AI analyzes the project

4️⃣ Generate a complete report

5️⃣ Download DOCX & PDF
""")

    st.markdown("---")

    st.subheader("📊 Project Information")

    col1, col2 = st.columns(2)

    with col1:

        st.write("**Project Title:**", project_title if project_title else "-")

        st.write("**Student Name:**", student_name if student_name else "-")

        st.write("**Guide Name:**", guide_name if guide_name else "-")

    with col2:

        st.write("**College:**", college_name if college_name else "-")

        st.write("**Academic Year:**", academic_year)

        st.write("**Language:**", report_language)

    st.markdown("---")

    st.success("✅ System Ready. Go to 'Upload Project' to continue.")

    st.success("🏠 Home Page")



# ============================================================
# UPLOAD PROJECT
# ============================================================

elif page == "📤 Upload Project":

    st.subheader("📤 Upload Your Project")

    st.write(
        "Upload your project file. Supported formats: ZIP, PDF, DOCX and TXT."
    )

    uploaded_file = st.file_uploader(
        "Choose Project File",
        type=["zip", "pdf", "docx", "txt"],
        help="Upload your project for AI analysis."
    )

    if uploaded_file is not None:

        # ============================================================
        # FILE DETAILS
        # ============================================================

        file_name = uploaded_file.name
        file_size = uploaded_file.size / 1024
        file_type = file_name.split(".")[-1].upper()

        col1, col2, col3 = st.columns(3)

        with col1:
            st.metric("📄 File Name", file_name)

        with col2:
            st.metric("📦 Size", f"{file_size:.2f} KB")

        with col3:
            st.metric("📁 Type", file_type)

        st.success("✅ File Uploaded Successfully")

        st.markdown("---")

        # Save Uploaded File
        st.session_state["uploaded_file"] = uploaded_file

        # ============================================================
        # READ PROJECT FILE
        # ============================================================

        project_text = ""

        try:

            # ---------------- TXT ----------------

            if file_type == "TXT":

                uploaded_file.seek(0)

                project_text = uploaded_file.read().decode(
                    "utf-8",
                    errors="ignore"
                )

            # ---------------- PDF ----------------

            elif file_type == "PDF":

                uploaded_file.seek(0)

                pdf_reader = PyPDF2.PdfReader(uploaded_file)

                for page in pdf_reader.pages:

                    text = page.extract_text()

                    if text:

                        project_text += text + "\n"

            # ---------------- DOCX ----------------

            elif file_type == "DOCX":

                uploaded_file.seek(0)

                doc = Document(uploaded_file)

                for para in doc.paragraphs:

                    project_text += para.text + "\n"

            # ---------------- ZIP ----------------

            elif file_type == "ZIP":

                uploaded_file.seek(0)

                with zipfile.ZipFile(uploaded_file, "r") as zip_ref:

                    for file in zip_ref.namelist():

                        if file.endswith((
                            ".py",
                            ".txt",
                            ".md",
                            ".html",
                            ".css",
                            ".js",
                            ".json",
                            ".xml"
                        )):

                            try:

                                with zip_ref.open(file) as f:

                                    content = f.read().decode(
                                        "utf-8",
                                        errors="ignore"
                                    )

                                    project_text += (
                                        f"\n\n{'='*60}\n"
                                    )

                                    project_text += f"FILE : {file}\n"

                                    project_text += (
                                        f"{'='*60}\n\n"
                                    )

                                    project_text += content

                            except Exception:

                                pass

            # ============================================================
            # SAVE PROJECT TEXT
            # ============================================================

            st.session_state["project_text"] = project_text

            # ============================================================
            # PROJECT PREVIEW
            # ============================================================

            st.subheader("📋 Project Preview")

            st.text_area(
                "Extracted Content",
                project_text[:5000],
                height=350
            )

            col1, col2 = st.columns(2)

            with col1:
                st.success("✅ Project Read Successfully")

            with col2:
                st.info(
                    f"Characters : {len(project_text):,}"
                )

        except Exception as e:

            st.error(f"❌ Error while reading file:\n\n{e}")

    else:

        st.warning("⚠ Please upload a project file.")

# ============================================================
# AI ANALYSIS
# ============================================================

elif page == "🤖 AI Analysis":

    st.subheader("🤖 AI Project Analysis")

    # Check uploaded project

    if "project_text" not in st.session_state:

        st.warning("⚠ Please upload a project first.")

    elif not st.session_state["project_text"].strip():

        st.warning("⚠ No project content found.")

    else:

        st.success("✅ Project Loaded Successfully")

        st.info(
            f"Characters Available : {len(st.session_state['project_text']):,}"
        )

        st.markdown("---")

        if st.button(
            "🚀 Analyze Project",
            use_container_width=True
        ):

            with st.spinner("🤖 Gemini AI is analyzing your project..."):

                try:

                    model = genai.GenerativeModel(
                        "gemini-2.5-flash"
                    )

                    prompt = f"""
You are an expert Software Engineer.

Analyze the following project.

Generate the report in professional format.

Include:

1. Project Name

2. Project Overview

3. Problem Statement

4. Objectives

5. Technologies Used

6. Modules

7. Workflow

8. Advantages

9. Future Scope

10. Conclusion

11. Improvement Suggestions

Project:

{st.session_state["project_text"][:120000]}
"""

                    response = model.generate_content(prompt)

                    analysis = response.text

                    st.session_state["analysis"] = analysis

                    st.success("✅ AI Analysis Completed")

                    st.markdown("---")

                    st.subheader("📄 AI Analysis")

                    st.markdown(analysis)

                except Exception as e:

                    st.error(e)


# ============================================================
# GENERATE REPORT
# ============================================================

elif page == "📝 Generate Report":

    st.subheader("📝 AI Project Report Generator")

    if "analysis" not in st.session_state or not st.session_state["analysis"]:

        st.warning("⚠ Please complete AI Analysis first.")

    else:

        st.success("✅ AI Analysis Found")

        if st.button(
            "📘 Generate Complete Report",
            use_container_width=True
        ):

            with st.spinner("Generating Professional Report..."):

                report = f"""
# PROJECT REPORT

## Cover Page

Project Title:
{project_title}

Student Name:
{student_name}

Guide Name:
{guide_name}

College Name:
{college_name}

Academic Year:
{academic_year}

------------------------------------------------------------

# Certificate

This is to certify that the project titled
"{project_title}"
has been successfully completed by
{student_name}
under the guidance of
{guide_name}.

------------------------------------------------------------

# Acknowledgement

I sincerely thank my guide,
faculty members and my college
for their continuous support
during this project.

------------------------------------------------------------

# Abstract

{st.session_state["analysis"]}

------------------------------------------------------------

# Introduction

This project was developed to solve
real-world problems using modern
software technologies.

------------------------------------------------------------

# Objectives

• Learn practical implementation

• Develop real-world application

• Improve technical skills

• Create professional documentation

------------------------------------------------------------

# Methodology

1. Requirement Analysis

2. Planning

3. Development

4. Testing

5. Deployment

------------------------------------------------------------

# Technologies Used

(Generated by AI)

------------------------------------------------------------

{st.session_state["analysis"]}

------------------------------------------------------------

# Advantages

• Easy to use

• User Friendly

• AI Powered

• Professional Documentation

------------------------------------------------------------

# Future Scope

• Cloud Integration

• Database Support

• Mobile Application

• Advanced AI Features

------------------------------------------------------------

# Conclusion

The project was successfully completed
using Artificial Intelligence and
modern software development techniques.

------------------------------------------------------------

# References

• Python Documentation

• Streamlit Documentation

• Google Gemini API

• Official Libraries

------------------------------------------------------------

Generated by

AI Project Report Generator
"""

                st.session_state["generated_report"] = report

                st.success("✅ Report Generated Successfully")

        if st.session_state["generated_report"]:

            st.markdown("---")

            st.subheader("📄 Generated Report")

            st.text_area(

                "Report Preview",

                st.session_state["generated_report"],

                height=500

            )


# ============================================================
# AI CHAT ASSISTANT
# ============================================================

elif page == "💬 AI Chat":

    st.subheader("💬 AI Project Assistant")

    st.write(
        "Ask any question about your uploaded project."
    )

    # Check Project
    if not st.session_state["project_text"]:

        st.warning("⚠ Please upload a project first.")

    else:

        user_question = st.text_input(
            "Ask your question",
            placeholder="Example: Explain this project in simple words."
        )

        if st.button(
            "🤖 Ask AI",
            use_container_width=True
        ):

            if user_question.strip() == "":

                st.warning("Please enter your question.")

            else:

                with st.spinner("🤖 Gemini is thinking..."):

                    try:

                        model = genai.GenerativeModel(
                            "gemini-2.5-flash"
                        )

                        prompt = f"""
You are an expert software engineer.

Answer the user's question only using the uploaded project.

Project:

{st.session_state["project_text"][:120000]}

Question:

{user_question}
"""

                        response = model.generate_content(prompt)

                        answer = response.text

                        st.session_state.chat_history.append(
                            ("You", user_question)
                        )

                        st.session_state.chat_history.append(
                            ("AI", answer)
                        )

                    except Exception as e:

                        st.error(f"AI Error: {e}")

        # ========================================================
        # CHAT HISTORY
        # ========================================================

        st.markdown("---")

        st.subheader("💬 Chat History")

        if len(st.session_state.chat_history) == 0:

            st.info("No conversation yet.")

        else:

            for sender, message in st.session_state.chat_history:

                if sender == "You":

                    st.markdown(f"### 👤 {sender}")

                else:

                    st.markdown(f"### 🤖 {sender}")

                st.write(message)

                st.markdown("---")

        # ========================================================
        # CLEAR CHAT
        # ========================================================

        if st.button(
            "🗑 Clear Chat",
            use_container_width=True
        ):

            st.session_state.chat_history = []

            st.rerun()

# ============================================================
# DOWNLOAD CENTER
# ============================================================

elif page == "⬇️ Downloads":

    st.subheader("⬇️ Download Center")

    if not st.session_state["generated_report"]:

        st.warning("⚠ Please generate the report first.")

    else:

        report = st.session_state["generated_report"]

        # ============================================================
        # DOWNLOAD DASHBOARD
        # ============================================================
        
        st.markdown("""
            <div class="glass-card">

            <h3 style="text-align:center;">
            📥 Premium Download Center
            </h3>

            <p style="text-align:center;">
            Download your AI generated report in professional formats.
            </p>

            </div>
            """, unsafe_allow_html=True)

        col1, col2, col3, col4 = st.columns(4)

        with col1:

            st.metric(
                "📄 DOCX",
                "Ready"
                )

            with col2:

                st.metric(
                    "📕 PDF",
                    "Ready"
                )

                with col3:

                    if st.session_state["generated_report"]:

                        st.metric(
                            "📝 Characters",
                            f"{len(st.session_state['generated_report']):,}"
                        )

                    else:

                        st.metric(
                            "📝 Characters",
                            "0"
                        )

                        with col4:

                            st.metric(
                                "🤖 Generated By",
                                "Gemini"
                            )

                            st.markdown("---")

        # ============================================================
        # CREATE DOCX
        # ============================================================

        doc = Document()

        doc.add_heading("AI Project Report", level=1)

        for line in report.split("\n"):

            if line.strip() == "":
                continue

            if line.startswith("#"):

                heading = line.replace("#", "").strip()

                doc.add_heading(heading, level=2)

            else:

                doc.add_paragraph(line)

        temp_docx = tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".docx"
        )

        doc.save(temp_docx.name)

        # ============================================================
        # CREATE PDF
        # ============================================================

        temp_pdf = tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".pdf"
        )

        styles = getSampleStyleSheet()

        pdf = SimpleDocTemplate(temp_pdf.name)

        story = []

        story.append(
            Paragraph(
                "<b>AI Project Report</b>",
                styles["Title"]
            )
        )

        story.append(Spacer(1, 20))

        for line in report.split("\n"):

            if line.strip() == "":
                continue

            if line.startswith("#"):

                heading = line.replace("#", "").strip()

                story.append(
                    Paragraph(
                        f"<b>{heading}</b>",
                        styles["Heading2"]
                    )
                )

            else:

                story.append(
                    Paragraph(
                        line,
                        styles["BodyText"]
                    )
                )

            story.append(Spacer(1, 8))

        pdf.build(story)

        # ============================================================
        # SUCCESS MESSAGE
        # ============================================================

        st.success("✅ DOCX & PDF Created Successfully")

        col1, col2 = st.columns(2)

        # ============================================================
        # DOWNLOAD DOCX
        # ============================================================

        with col1:

            with open(temp_docx.name, "rb") as file:

                st.download_button(

                    "📄 Download DOCX",

                    data=file,

                    file_name="AI_Project_Report.docx",

                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",

                    use_container_width=True

                )

        # ============================================================
        # DOWNLOAD PDF
        # ============================================================

        with col2:

            with open(temp_pdf.name, "rb") as file:

                st.download_button(

                    "📕 Download PDF",

                    data=file,

                    file_name="AI_Project_Report.pdf",

                    mime="application/pdf",

                    use_container_width=True

                )

        st.info("✅ Report is ready for download.")

        st.markdown("---")

        st.subheader("📋 Report Information")

        col1, col2 = st.columns(2)

        with col1:

            st.write("**Project Title**")
            st.success(project_title if project_title else "-")

            st.write("**Student Name**")
            st.success(student_name if student_name else "-")

            st.write("**Guide Name**")
            st.success(guide_name if guide_name else "-")

        with col2:

            st.write("**College Name**")
            st.success(college_name if college_name else "-")

            st.write("**Academic Year**")
            st.success(academic_year)

            st.write("**Language**")
            st.success(report_language)

            st.markdown("---")

            st.success("🎉 Report Generated Successfully")

            st.info(
                "You can download the report in DOCX or PDF format."
                )

# ============================================================
# PREMIUM FOOTER
# ============================================================

st.markdown("---")

st.markdown(
    """
    <div style="
        text-align:center;
        padding:20px;
        border-radius:15px;
        background:rgba(255,255,255,0.08);
        margin-top:30px;
    ">

    <h3>📘 AI Project Report Generator</h3>

    <p>
    Generate Professional College Project Reports using Artificial Intelligence.
    </p>

    <br>

    <b>Features</b>

    <br><br>

    🤖 Gemini AI Analysis |
    📄 DOCX Export |
    📕 PDF Export |
    💬 AI Chat |
    📤 ZIP / PDF / DOCX / TXT Upload

    <br><br>

    Version 1.0

    <br>

    Developed using ❤️ Python + Streamlit + Gemini AI

    </div>
    """,
    unsafe_allow_html=True
)


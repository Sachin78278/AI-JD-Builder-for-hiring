import streamlit as st
import google.generativeai as genai
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
import re


# ==============================
# CONFIGURATION
# ==============================

# Store your API key in .streamlit/secrets.toml
# [google]
# api_key = "YOUR_API_KEY"

genai.configure(api_key=st.secrets["google"]["api_key"])
model = genai.GenerativeModel("gemini-2.5-flash")


# ==============================
# WORD FILE GENERATOR (MARKDOWN SAFE)
# ==============================

def generate_word_file(title, content):
    doc = Document()

    # Title
    title_para = doc.add_heading(title, level=1)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    lines = content.split("\n")

    for line in lines:
        line = line.strip()

        if not line:
            doc.add_paragraph("")
            continue

        # Section headings (1. About Edxso etc.)
        if re.match(r"^\d+\.", line):
            doc.add_heading(line, level=2)
            continue

        # Bullet points
        if line.startswith("- ") or line.startswith("•"):
            doc.add_paragraph(line.replace("- ", "").replace("•", ""), style="List Bullet")
            continue

        # Bold text detection (**bold**)
        paragraph = doc.add_paragraph()
        parts = re.split(r"(\*\*.*?\*\*)", line)

        for part in parts:
            if part.startswith("**") and part.endswith("**"):
                run = paragraph.add_run(part[2:-2])
                run.bold = True
            else:
                paragraph.add_run(part)

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# ==============================
# MAIN APP
# ==============================

def main():
    st.set_page_config(
        page_title="EDXSO HireAI Pro",
        page_icon="🎓",
        layout="wide"
    )

    # UI Styling
    st.markdown("""
        <style>
        .main { background-color: #f5f7f9; }
        .stButton>button {
            width: 100%;
            border-radius: 8px;
            height: 3.2em;
            background-color: #002e6e;
            color: white;
            font-weight: 600;
        }
        </style>
    """, unsafe_allow_html=True)

    st.title("🎓 EDXSO Strategic JD Designer")
    st.caption("Generate concise, production-oriented Job Descriptions with structured formatting.")

    # ==============================
    # INPUT SECTION
    # ==============================

    with st.container():
        col1, col2 = st.columns(2)

        with col1:
            post_name = st.text_input("Job Title", placeholder="e.g. AI Engineer Intern")
            job_type = st.radio("Work Mode", ["Remote", "In-Office", "Hybrid (Delhi)"], horizontal=True)
            level = st.selectbox("Seniority Level", ["Internship", "Entry Level", "Mid-Senior"])

        with col2:
            compensation = st.text_input(
                "Monthly Stipend / Base Salary",
                placeholder="e.g. ₹7,000 per month"
            )

            ppo_salary = None
            if level == "Internship":
                include_ppo = st.toggle("Include Pre-Placement Offer (PPO)?")
                if include_ppo:
                    ppo_salary = st.text_input(
                        "Projected Full-Time CTC",
                        placeholder="e.g. ₹8–12 LPA"
                    )

    # ==============================
    # GENERATE BUTTON
    # ==============================

    if st.button("Generate Professional JD"):

        if not post_name or not compensation:
            st.error("Please fill in both Job Title and Compensation.")
            return

        with st.spinner("Generating structured JD..."):

            ppo_text = (
                f"Include a clear Pre-Placement Offer section mentioning CTC of {ppo_salary}."
                if ppo_salary
                else "Do not mention any PPO."
            )

            # 🔥 Optimized Shorter Prompt (30% Reduced)
            jd_prompt = f"""
            Create a PROFESSIONAL and CONCISE Job Description for EDXSO.

            Keep the content approximately 30% shorter than a typical detailed JD.
            Avoid repetition. Keep language sharp and structured.Include all necessary skills required
            analyse the skills from other job descriptions from similar jobs available in india for the same role.

            Role: {post_name}
            Level: {level}
            Mode: {job_type}
            Compensation: {compensation}
            {ppo_text}

            Structure strictly as:
            1. About Edxso (concise, impactful)
            2. Position Overview (clear and practical)
            3. Key Responsibilities (bullet points)
            4. Required Skills (Required & Preferred sections)
            5. What You Will Gain
            6. Eligibility

            Tone: Professional, corporate, growth-oriented.
            """

            try:
                response = model.generate_content(jd_prompt)
                jd_output = response.text.strip()

                st.divider()
                st.subheader("📝 Professional Draft")
                st.markdown(jd_output)

                # Generate Word file
                word_file = generate_word_file(post_name, jd_output)

                st.download_button(
                    label="📥 Download as Word (.docx)",
                    data=word_file,
                    file_name=f"EDXSO_{post_name.replace(' ', '_')}_JD.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

            except Exception as e:
                st.error(f"AI Error: {e}")


# ==============================
# RUN APP
# ==============================

if __name__ == "__main__":
    main()
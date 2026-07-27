# 📄 Spectral AI Resume Tailor & ATS Optimizer

An intelligent, template-aware ATS Resume Tailor built with **Streamlit**, **Python-Docx**, and **Groq (Llama 3.3)**. 

This application automatically optimizes and aligns a master Word document (`.docx`) resume against target Job Descriptions (JDs) while maintaining strict structural integrity, company-isolated experience mappings, and visually highlighted keyword matching.

---

## 🌟 Key Features

* **Strict Company Isolation**: Guarantees experience bullets are tailored individually under their exact company blocks without content drift or cross-company mixing.
* **Smart Structure & Formatting Preservation**:
  * Detects and preserves underlined project sub-headings and job metadata.
  * Preserves exact font styles (`Spectral`, 10pt) and maintains native Word bullet formatting without double-rendering bullet icons.
* **Visual Keyword Highlighting**: Automatically identifies target JD keywords and highlights matched terms in red/bold text directly inside the generated `.docx` file.
* **Side-by-Side Structural Comparison**: Provides an interactive Streamlit UI comparing original vs. tailored text across Summaries, Technical Skills, and Work Experience.
* **One-Click Resume Generation**: Instantly builds and downloads the tailored `.docx` file formatted cleanly for direct submission.

---

## 📁 Repository Structure

```text
├── app.py                      # Main Streamlit application entry point
├── Siddharth_AILead_10Yr.docx  # Master Word document resume template
├── requirements.txt            # Python dependencies
└── README.md                   # Project documentation

import os
import io
import time
import streamlit as st
from dotenv import load_dotenv
import pypdf
import docx
from google import genai
from google.genai.errors import APIError, ClientError

# -----------------------------------
# Load Environment Variables
# -----------------------------------
load_dotenv()

# -----------------------------------
# Streamlit Page Configuration
# -----------------------------------
st.set_page_config(
    page_title="AI Document Summarizer",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)

# -----------------------------------
# Premium Pink UI Design
# -----------------------------------
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:ital,wght@0,400..900;1,400..900&family=Plus+Jakarta+Sans:ital,wght@0,200..800;1,200..800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
        color: #4a0e2e;
    }

    h1, h2, h3, h4, h5, h6 {
        font-family: 'Playfair Display', Georgia, serif !important;
        font-weight: 700;
    }

    /* Pink Gradient Background for the Entire App */
    .stApp {
        background: linear-gradient(135deg, #ff9a9e 0%, #fecfef 50%, #feada6 100%) !important;
        background-attachment: fixed !important;
        color: #4a0e2e;
    }

    /* Soft Pink/White Translucent Sidebar */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, rgba(255, 255, 255, 0.4) 0%, rgba(255, 255, 255, 0.2) 100%) !important;
        backdrop-filter: blur(12px) !important;
        -webkit-backdrop-filter: blur(12px) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.3) !important;
        box-shadow: 2px 0 12px rgba(255, 154, 158, 0.15);
    }
    
    section[data-testid="stSidebar"] * {
        color: #4a0e2e !important;
    }

    /* Main Container Padding */
    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 4rem;
        max-width: 1150px;
    }

    /* Hero Header Card - Glassmorphic Light Pink Glow */
    .decent-header {
        position: relative;
        background: rgba(255, 255, 255, 0.35) !important;
        backdrop-filter: blur(20px) saturate(190%) !important;
        -webkit-backdrop-filter: blur(20px) saturate(190%) !important;
        border: 1px solid rgba(255, 255, 255, 0.5) !important;
        border-radius: 20px;
        padding: 2.5rem 3rem;
        margin-bottom: 2.5rem;
        box-shadow: 0 15px 35px 0 rgba(255, 117, 140, 0.12), inset 0 1px 1px rgba(255, 255, 255, 0.3);
        overflow: hidden;
    }
    
    .decent-header::before {
        content: "";
        position: absolute;
        top: -50%;
        left: -50%;
        width: 200%;
        height: 200%;
        background: radial-gradient(circle, rgba(255, 182, 193, 0.25) 0%, rgba(255, 255, 255, 0) 70%);
        pointer-events: none;
    }

    .decent-header h1 {
        margin: 0;
        font-family: 'Playfair Display', Georgia, serif !important;
        font-size: 2.6rem;
        font-weight: 900;
        font-style: italic;
        color: #4a0e2e !important;
        display: flex;
        align-items: center;
        gap: 0.8rem;
    }

    .gradient-text {
        background: linear-gradient(135deg, #6b1d43 0%, #b81d6c 50%, #db2777 100%);
        -webkit-background-clip: text !important;
        -webkit-text-fill-color: transparent !important;
        background-clip: text !important;
    }

    .decent-header p {
        margin-top: 0.6rem;
        margin-bottom: 0;
        color: #7b1fa2 !important;
        font-size: 1.1rem;
        line-height: 1.6;
        font-family: 'Plus Jakarta Sans', sans-serif;
    }

    /* Metric Cards - Light Glass */
    .metric-card {
        background: rgba(255, 255, 255, 0.45) !important;
        backdrop-filter: blur(8px) !important;
        -webkit-backdrop-filter: blur(8px) !important;
        border: 1px solid rgba(255, 255, 255, 0.4) !important;
        border-radius: 12px;
        padding: 1rem;
        text-align: center;
        box-shadow: 0 4px 12px rgba(255, 154, 158, 0.1);
        transition: transform 0.2s ease, border-color 0.2s ease;
    }

    .metric-card:hover {
        transform: translateY(-2px);
        border-color: #ff758c;
    }

    .metric-card .val {
        font-size: 1.5rem;
        font-weight: 700;
        color: #ff4b72 !important;
    }

    .metric-card .lbl {
        font-size: 0.78rem;
        color: #8c2557 !important;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        font-weight: 600;
        margin-top: 0.2rem;
    }

    /* Light Glass Card for Output */
    .output-card {
        background: rgba(255, 255, 255, 0.45) !important;
        backdrop-filter: blur(8px) !important;
        -webkit-backdrop-filter: blur(8px) !important;
        border: 1px solid rgba(255, 255, 255, 0.4) !important;
        border-radius: 14px;
        padding: 2rem;
        box-shadow: 0 8px 24px rgba(255, 154, 158, 0.1);
        margin-top: 1rem;
        line-height: 1.7;
        color: #4a0e2e;
    }

    /* Primary & Standard Buttons */
    .stButton > button {
        background: linear-gradient(135deg, #ff758c 0%, #ff7eb3 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        padding: 0.7rem 1.6rem !important;
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        font-weight: 600 !important;
        font-size: 0.98rem !important;
        box-shadow: 0 4px 14px rgba(255, 117, 140, 0.4) !important;
        transition: all 0.2s ease !important;
    }
    
    .stButton > button:hover {
        background: linear-gradient(135deg, #ff4b72 0%, #ff758c 100%) !important;
        transform: translateY(-1px) !important;
        box-shadow: 0 6px 20px rgba(255, 117, 140, 0.6) !important;
    }

    /* Download Buttons */
    .stDownloadButton > button {
        background: rgba(255, 255, 255, 0.5) !important;
        color: #ff4b72 !important;
        border: 1px solid rgba(255, 154, 158, 0.4) !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
        transition: all 0.2s ease !important;
    }

    .stDownloadButton > button:hover {
        background: rgba(255, 255, 255, 0.7) !important;
        color: #ff335f !important;
        border-color: #ff758c !important;
    }

    /* Glassmorphic Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.5rem;
        background-color: rgba(255, 255, 255, 0.3) !important;
        padding: 0.35rem;
        border-radius: 12px;
        border: 1px solid rgba(255, 255, 255, 0.4) !important;
    }

    .stTabs [data-baseweb="tab"] {
        height: 44px;
        border-radius: 8px;
        color: #8c2557 !important;
        font-weight: 600;
        border: none;
        padding: 0 1.2rem;
    }

    .stTabs [aria-selected="true"] {
        background-color: rgba(255, 255, 255, 0.7) !important;
        color: #4a0e2e !important;
        box-shadow: 0 2px 10px rgba(255, 154, 158, 0.1) !important;
        border: 1px solid rgba(255, 117, 140, 0.3) !important;
    }

    /* Text Inputs, Text Areas, Select Boxes */
    .stTextInput input, .stTextArea textarea, .stSelectbox [data-baseweb="select"] {
        background-color: rgba(255, 255, 255, 0.6) !important;
        color: #4a0e2e !important;
        border: 1px solid rgba(255, 154, 158, 0.4) !important;
        border-radius: 8px !important;
    }

    .stTextInput input:focus, .stTextArea textarea:focus {
        border-color: #ff758c !important;
        background-color: rgba(255, 255, 255, 0.8) !important;
    }

    /* Badge Engine */
    .engine-badge {
        display: inline-block;
        background-color: rgba(255, 117, 140, 0.2);
        color: #ff4b72;
        border: 1px solid rgba(255, 117, 140, 0.4);
        border-radius: 20px;
        padding: 0.25rem 0.8rem;
        font-size: 0.8rem;
        font-weight: 600;
    }

    /* General Typography Fixes for Light Pink Mode */
    h1, h2, h3, h4, h5, h6, label, p, span, div {
        color: #4a0e2e;
    }
    
    .stMarkdown p {
        color: #4a0e2e;
    }

    /* Chat Messages styling */
    [data-testid="stChatMessage"] {
        background-color: rgba(255, 255, 255, 0.45) !important;
        border: 1px solid rgba(255, 154, 158, 0.3);
        border-radius: 12px;
    }
    </style>
""", unsafe_allow_html=True)

# Candidate models list with fallback priority
CANDIDATE_MODELS = [
    "gemini-flash-latest",
    "gemini-2.0-flash-lite",
    "gemini-2.0-flash",
    "gemini-2.5-flash-lite",
    "gemini-flash-lite-latest",
    "gemini-3.6-flash",
    "gemini-pro-latest"
]

SAMPLE_TEXT = """
Artificial Intelligence and Machine Learning in Modern Healthcare

Artificial Intelligence (AI) and Machine Learning (ML) are rapidly revolutionizing the healthcare industry. From automated medical imaging diagnostics to personalized precision medicine, AI systems enable clinical teams to analyze massive datasets with unprecedented accuracy. 

Key Applications:
1. Medical Diagnostics: Deep learning algorithms analyze radiological scans (X-rays, CTs, MRIs) to identify early-stage tumors, fractures, and neurological conditions faster than conventional manual reviews.
2. Drug Discovery: Generative AI models accelerate molecular compound testing, reducing pharmaceutical development timelines from decades to years.
3. Patient Care & Monitoring: Wearable devices powered by predictive analytics continuously track vital signs, alerting doctors to early indicators of cardiac anomalies or sepsis.

Challenges & Considerations:
Data Privacy: Patient records must strictly adhere to regulatory standards like HIPAA and GDPR.
Algorithmic Bias: Models trained on limited demographic samples risk biased clinical recommendations.
Human Oversight: AI is designed to assist, not replace, human physicians in diagnostic and therapeutic decision-making.
"""

# -----------------------------------
# Helper Functions
# -----------------------------------
def get_api_key():
    """Retrieves API Key from environment or Streamlit session."""
    return os.getenv("GEMINI_API_KEY") or st.session_state.get("custom_api_key", "")

def extract_text_from_file(uploaded_file) -> str:
    """Extracts text content from PDF, DOCX, or Plain text files."""
    filename = uploaded_file.name.lower()
    text = ""
    
    if filename.endswith(".pdf"):
        pdf_reader = pypdf.PdfReader(uploaded_file)
        pages_text = []
        for idx, page in enumerate(pdf_reader.pages):
            page_content = page.extract_text()
            if page_content:
                pages_text.append(f"[Page {idx + 1}]\n{page_content}")
        text = "\n\n".join(pages_text)
        
    elif filename.endswith(".docx") or filename.endswith(".doc"):
        doc = docx.Document(uploaded_file)
        text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        
    else: # txt, md, json, py, csv, etc.
        content = uploaded_file.read()
        try:
            text = content.decode("utf-8")
        except UnicodeDecodeError:
            text = content.decode("latin-1", errors="ignore")
            
    return text.strip()

def calculate_stats(text: str):
    """Calculates text statistics."""
    words = len(text.split())
    chars = len(text)
    reading_time = max(1, round(words / 200))
    est_tokens = round(words * 1.3)
    return {
        "words": words,
        "chars": chars,
        "reading_time": reading_time,
        "est_tokens": est_tokens
    }

def generate_with_gemini(prompt: str, system_instruction: str = None) -> tuple[str, str]:
    """Generates response using google.genai client with automatic model fallback."""
    api_key = get_api_key()
    if not api_key:
        raise ValueError("Gemini API key is missing. Please set GEMINI_API_KEY in .env or Sidebar.")

    client = genai.Client(api_key=api_key)
    last_exception = None

    for model_name in CANDIDATE_MODELS:
        try:
            config = {}
            if system_instruction:
                config["system_instruction"] = system_instruction
                
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=config if config else None
            )
            if response and response.text:
                return response.text.strip(), model_name
        except Exception as e:
            last_exception = e
            continue

    raise last_exception or RuntimeError("All candidate Gemini models failed to generate content.")

# -----------------------------------
# Sidebar - Simple & Decent Controls
# -----------------------------------
with st.sidebar:
    st.title("⚙️ App Settings")
    
    env_api_key = os.getenv("GEMINI_API_KEY")
    if env_api_key:
        st.success("✅ API Key active")
    else:
        custom_key = st.text_input("Enter Gemini API Key:", type="password", help="Get key from Google AI Studio")
        if custom_key:
            st.session_state["custom_api_key"] = custom_key
            st.success("Key saved!")
        else:
            st.warning("⚠️ API Key required")

    st.markdown("---")
    st.subheader("🎯 Summary Options")
    
    summary_type = st.selectbox(
        "Summary Format",
        [
            "Executive Summary",
            "Detailed Breakdown",
            "Key Takeaways & Bullet Points",
            "Action Items & Decisions",
            "Technical Overview",
            "Custom Focus"
        ],
        index=0
    )
    
    summary_length = st.select_slider(
        "Summary Length",
        options=["Short", "Medium", "Detailed"],
        value="Medium"
    )

    tone_style = st.selectbox(
        "Tone",
        ["Professional", "Simplified / Plain English", "Executive", "Technical"],
        index=0
    )

    custom_focus = ""
    if summary_type == "Custom Focus":
        custom_focus = st.text_area(
            "Custom Instructions:",
            placeholder="e.g. Focus on key challenges and diagnostic metrics..."
        )

    st.markdown("---")
    st.caption("AI Document Summarizer v2.0")

# -----------------------------------
# Main UI Layout
# -----------------------------------
st.markdown("""
<div class="decent-header">
    <h1>📄 <span class="gradient-text">AI Document Summarizer</span></h1>
    <p>Upload any PDF, Word document, or paste text to generate clear, structured summaries and ask interactive questions.</p>
</div>
""", unsafe_allow_html=True)

# Step 1: Input Options
st.markdown("### 1️⃣ Choose Document Input")

tab_upload, tab_paste, tab_sample = st.tabs(["📁 Upload File (PDF / DOCX / TXT)", "✍️ Paste Text", "⚡ Try Sample Document"])

doc_text = ""
doc_name = ""

with tab_upload:
    uploaded_file = st.file_uploader(
        "Upload a document",
        type=["pdf", "docx", "doc", "txt", "md", "json", "csv", "py"],
        help="Upload PDF, Word Documents, Plain Text, or Markdown files."
    )
    if uploaded_file is not None:
        doc_name = uploaded_file.name
        with st.spinner(f"Reading `{doc_name}`..."):
            try:
                doc_text = extract_text_from_file(uploaded_file)
                st.success(f"Loaded **{doc_name}** successfully!")
            except Exception as ex:
                st.error(f"Error reading file: {ex}")

with tab_paste:
    pasted_text = st.text_area(
        "Paste text content here:",
        height=180,
        placeholder="Paste articles, reports, or transcripts here..."
    )
    if pasted_text.strip():
        doc_text = pasted_text.strip()
        doc_name = "Pasted Text"

with tab_sample:
    st.info("Click the button below to instantly load a sample AI healthcare research article!")
    if st.button("⚡ Load Sample Document"):
        st.session_state["sample_loaded"] = True

    if st.session_state.get("sample_loaded"):
        doc_text = SAMPLE_TEXT
        doc_name = "Sample Article (AI in Healthcare)"
        st.success("Loaded **Sample Article (AI in Healthcare)**!")
        st.text_area("Sample Preview:", doc_text, height=140, disabled=True)

# Step 2: Document Statistics & Actions
if doc_text:
    stats = calculate_stats(doc_text)
    
    st.markdown("### 📊 Document Overview")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="metric-card"><div class="val">{stats["words"]:,}</div><div class="lbl">Words</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="metric-card"><div class="val">{stats["chars"]:,}</div><div class="lbl">Characters</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="metric-card"><div class="val">~{stats["reading_time"]} min</div><div class="lbl">Read Time</div></div>', unsafe_allow_html=True)
    with c4:
        st.markdown(f'<div class="metric-card"><div class="val">~{stats["est_tokens"]:,}</div><div class="lbl">Tokens</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Main Action Tabs
    t_summary, t_qa, t_insights = st.tabs(["📝 Generate Summary", "💬 Ask Document (Q&A)", "💡 Key Insights"])

    # -----------------------------------
    # TAB 1: GENERATE SUMMARY
    # -----------------------------------
    with t_summary:
        st.markdown("Click the button to generate a structured AI summary.")
        
        if st.button("🚀 Summarize Document", type="primary", use_container_width=True):
            if not get_api_key():
                st.error("Please enter a Gemini API Key in the sidebar.")
            else:
                with st.spinner("Generating summary..."):
                    try:
                        system_prompt = (
                            "You are an expert AI document summarizer. "
                            "Provide clean, accurate, and easy-to-read markdown summaries."
                        )
                        
                        prompt = f"""
                        Please provide a clean, clear summary of the following document.
                        
                        --- METADATA ---
                        Source: {doc_name}
                        Format: {summary_type}
                        Detail Level: {summary_length}
                        Tone: {tone_style}
                        {f'Custom Focus: {custom_focus}' if custom_focus else ''}
                        
                        --- INSTRUCTIONS ---
                        1. Start with a concise TL;DR section.
                        2. Organize the main points into clear section headers with bullet points.
                        3. Highlight key metrics or findings clearly.
                        
                        --- DOCUMENT ---
                        {doc_text}
                        """
                        
                        summary, model_used = generate_with_gemini(prompt, system_prompt)
                        st.session_state["generated_summary"] = summary
                        st.session_state["used_model"] = model_used
                        
                    except APIError as err:
                        st.error(f"API Error ({getattr(err, 'code', '429')}): {getattr(err, 'message', str(err))}")
                    except Exception as e:
                        st.error(f"Failed to generate summary: {e}")

        # Display Summary
        if "generated_summary" in st.session_state:
            st.markdown("---")
            st.markdown(f"### 📋 Summary Output &nbsp;&nbsp;<span class='engine-badge'>Model: {st.session_state['used_model']}</span>", unsafe_allow_html=True)
            
            summary_content = st.session_state["generated_summary"]
            
            st.markdown(f"""
            <div class="output-card">
            {summary_content}
            </div>
            """, unsafe_allow_html=True)
            
            # Downloads
            st.markdown("#### 📥 Save Options")
            col_d1, col_d2 = st.columns(2)
            with col_d1:
                st.download_button(
                    label="💾 Download as Markdown (.md)",
                    data=summary_content,
                    file_name=f"Summary_{doc_name}.md",
                    mime="text/markdown"
                )
            with col_d2:
                st.download_button(
                    label="📄 Download as Text (.txt)",
                    data=summary_content,
                    file_name=f"Summary_{doc_name}.txt",
                    mime="text/plain"
                )

    # -----------------------------------
    # TAB 2: ASK DOCUMENT (INTERACTIVE Q&A)
    # -----------------------------------
    with t_qa:
        st.subheader("💬 Ask Questions About This Document")
        st.write("Type any question to query the document content directly.")

        if "chat_history" not in st.session_state or st.session_state.get("chat_doc") != doc_name:
            st.session_state["chat_history"] = []
            st.session_state["chat_doc"] = doc_name

        # Display Chat History
        for q, a in st.session_state["chat_history"]:
            with st.chat_message("user"):
                st.write(q)
            with st.chat_message("assistant"):
                st.write(a)

        user_query = st.chat_input("Ask something about the document...")
        if user_query:
            with st.chat_message("user"):
                st.write(user_query)
                
            with st.spinner("Finding answer..."):
                try:
                    qa_prompt = f"""
                    You are a helpful document assistant. Answer the user's question accurately based on the document text.
                    
                    --- DOCUMENT CONTEXT ---
                    {doc_text[:80000]}
                    
                    --- QUESTION ---
                    {user_query}
                    """
                    answer, m_used = generate_with_gemini(qa_prompt)
                    
                    with st.chat_message("assistant"):
                        st.write(answer)
                        st.caption(f"Model used: `{m_used}`")
                        
                    st.session_state["chat_history"].append((user_query, answer))
                except Exception as ex:
                    st.error(f"Error answering question: {ex}")

    # -----------------------------------
    # TAB 3: KEY INSIGHTS & FLASHCARDS
    # -----------------------------------
    with t_insights:
        st.subheader("💡 Key Insights & Study Flashcards")
        
        c_ins1, c_ins2 = st.columns(2)
        
        with c_ins1:
            if st.button("📇 Generate Study Flashcards", use_container_width=True):
                with st.spinner("Creating flashcards..."):
                    try:
                        fc_prompt = f"""
                        Extract 5 key concepts from the document below and present them as interactive Q&A Flashcards.
                        Format as Markdown:
                        ### Flashcard 1: [Question/Concept]
                        **Answer:** [Explanation]
                        
                        --- DOCUMENT ---
                        {doc_text[:60000]}
                        """
                        flashcards, _ = generate_with_gemini(fc_prompt)
                        st.session_state["flashcards_output"] = flashcards
                    except Exception as e:
                        st.error(f"Error: {e}")
                        
        with c_ins2:
            if st.button("📌 Top 5 Key Takeaways", use_container_width=True):
                with st.spinner("Extracting takeaways..."):
                    try:
                        tk_prompt = f"""
                        Extract exactly 5 key takeaways from this document.
                        Format as a clear numbered list.
                        
                        --- DOCUMENT ---
                        {doc_text[:60000]}
                        """
                        takeaways, _ = generate_with_gemini(tk_prompt)
                        st.session_state["takeaways_output"] = takeaways
                    except Exception as e:
                        st.error(f"Error: {e}")

        if "flashcards_output" in st.session_state:
            st.markdown("---")
            st.markdown("### 📇 Study Flashcards")
            st.markdown(st.session_state["flashcards_output"])
            
        if "takeaways_output" in st.session_state:
            st.markdown("---")
            st.markdown("### 📌 Key Takeaways")
            st.markdown(st.session_state["takeaways_output"])

else:
    st.info("👈 Upload a document, paste text, or click **⚡ Try Sample Document** above to get started!")

# Footer
st.markdown("<br><hr>", unsafe_allow_html=True)
st.caption("AI Document Summarizer • Clean & Easy Interface • Powered by Google Gemini")
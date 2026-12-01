import os
import io
import time
import json
import base64
import tempfile
import datetime
import urllib.parse
import requests
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from google import genai
from google.genai import types

# =====================================================================
# 1. PAGE SETUP & THEME CONFIGURATION
# =====================================================================
st.set_page_config(
    page_title="తెలుగు మీడియా & పత్రికా ప్రకటన కన్సోల్ (AI Press Studio)",
    page_icon="📰",
    layout="wide",
    initial_sidebar_state="collapsed"
)

def get_base64_image(image_path):
    if os.path.exists(image_path):
        with open(image_path, "rb") as img_file:
            return base64.b64encode(img_file.read()).decode()
    return None

def render_copy_button(text_to_copy, button_label="📋 క్లిక్‌తో కాపీ చేయండి (Copy to Clipboard)", element_id="copy_btn"):
    safe_text = json.dumps(text_to_copy)
    html_code = f"""
    <div style="margin: 6px 0;">
        <button id="{element_id}" onclick="copyText_{element_id}()" 
            style="background: linear-gradient(90deg, #4c1d95 0%, #7e22ce 100%);
                   color: white; border: none; padding: 9px 18px; border-radius: 8px;
                   font-size: 14px; font-weight: 700; cursor: pointer; display: inline-flex; align-items: center; gap: 8px;">
            {button_label}
        </button>
        <span id="msg_{element_id}" style="color: #15803d; font-weight: bold; margin-left: 12px; display: none;">✅ కాపీ అయ్యింది!</span>
    </div>
    <script>
    function copyText_{element_id}() {{
        const text = {safe_text};
        navigator.clipboard.writeText(text).then(() => {{
            const msg = document.getElementById("msg_{element_id}");
            msg.style.display = "inline";
            setTimeout(() => {{ msg.style.display = "none"; }}, 2500);
        }}).catch(err => {{
            console.error('Clipboard copy error: ', err);
        }});
    }}
    </script>
    """
    components.html(html_code, height=48)

dev_image_base64 = get_base64_image("Sumanth.jpg") or get_base64_image("sumanth.jpg")

# Royal Imperial Violet Styling with Anek Telugu Font
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Anek+Telugu:wght@300;400;500;600;700;800&display=swap');
    
    .stApp {
        background: linear-gradient(135deg, #f8f6fc 0%, #ffffff 55%, #f3e8ff 100%);
        background-attachment: fixed;
    }
    
    html, body, p, div:not([data-testid="stIconMaterial"]), h1, h2, h3, h4, h5, h6, input, textarea, button {
        font-family: 'Anek Telugu', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    span[data-testid="stIconMaterial"], .material-symbols-rounded, .material-symbols-outlined {
        font-family: 'Material Symbols Rounded', 'Material Symbols Outlined' !important;
        font-size: 22px !important;
        line-height: 1 !important;
        white-space: nowrap !important;
    }

    section[data-testid="stSidebar"] {
        background-color: #f7effe !important;
        border-right: 1.5px solid #d8b4fe !important;
    }

    .header-card {
        background: linear-gradient(90deg, #3b0764 0%, #581c87 60%, #7e22ce 100%) !important;
        color: #ffffff !important;
        padding: 22px 28px;
        border-radius: 14px;
        box-shadow: 0 8px 24px rgba(59, 7, 100, 0.22);
        margin-bottom: 20px;
        border: 1px solid rgba(255, 255, 255, 0.2);
    }
    .header-card h1 {
        color: #ffffff !important;
        font-size: 25px !important;
        font-weight: 800 !important;
        margin: 0 !important;
        line-height: 1.3 !important;
    }
    .header-card p {
        color: #f3e8ff !important;
        font-size: 14px !important;
        margin: 6px 0 0 0 !important;
        font-weight: 500 !important;
    }

    .stTextInput>div>div>input, .stTextArea>div>div>textarea {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border: 1.5px solid #cbd5e1 !important;
        border-radius: 10px !important;
        font-size: 16px !important;
    }
    .stTextInput>div>div>input:focus, .stTextArea>div>div>textarea:focus {
        border-color: #7e22ce !important;
        box-shadow: 0 0 0 2px rgba(126, 34, 206, 0.18) !important;
    }

    div.stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #4c1d95 0%, #7e22ce 100%) !important;
        color: #ffffff !important;
        font-size: 16px !important;
        font-weight: 700 !important;
        border: none !important;
        border-radius: 10px !important;
        padding: 12px 24px !important;
        box-shadow: 0 4px 14px rgba(126, 34, 206, 0.35) !important;
        transition: all 0.2s ease !important;
    }
    div.stButton > button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 6px 18px rgba(126, 34, 206, 0.5) !important;
    }

    .letterhead-container {
        background-color: #ffffff;
        border: 1.5px solid #cbd5e1;
        border-radius: 8px;
        padding: 34px 44px;
        box-shadow: 0 8px 30px rgba(0,0,0,0.08);
        color: #111111;
        line-height: 1.9;
        font-size: 18px;
        max-width: 860px;
        margin: 0 auto;
        box-sizing: border-box;
    }

    .ethics-badge {
        background-color: #f3e8ff;
        border-left: 4px solid #7e22ce;
        padding: 10px 14px;
        border-radius: 6px;
        font-size: 13.5px;
        color: #3b0764;
        margin-bottom: 14px;
    }

    .dev-badge {
        display: flex;
        align-items: center;
        gap: 12px;
        background: #ffffff;
        border: 1.5px solid #e9d5ff;
        border-radius: 14px;
        padding: 10px 14px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.04);
        margin-top: 15px;
    }
    .dev-img {
        width: 50px;
        height: 50px;
        border-radius: 50%;
        object-fit: cover;
        border: 2px solid #7e22ce;
        flex-shrink: 0;
    }
    .dev-text {
        font-size: 13px;
        font-weight: 700;
        color: #1e293b;
        line-height: 1.25;
    }
    .dev-sub {
        font-size: 11px;
        color: #6b21a8;
        font-weight: 600;
        margin-top: 3px;
    }

    @media screen and (max-width: 768px) {
        .header-card { padding: 16px 18px !important; }
        .header-card h1 { font-size: 20px !important; }
        .letterhead-container { padding: 18px 16px !important; font-size: 16px !important; line-height: 1.75 !important; }
    }
</style>
""", unsafe_allow_html=True)

# =====================================================================
# 2. JOURNALISM PRINCIPLES & SYSTEM PROMPTS (MCJ502 + TELUGU PRESS)
# =====================================================================
TRANSCRIPTION_SYSTEM_INSTRUCTION = (
    "You are an expert Telugu & English Broadcast Media Transcriber.\n"
    "TASK: Transcribe the attached audio or video recording WORD-FOR-WORD (Verbatim) exactly as spoken.\n"
    "RULES:\n"
    "1. Do NOT summarize, paraphrase, skip, or alter the speaker's words.\n"
    "2. Preserve the exact spoken Telugu (or English/mixed Telugu-English) in clean Telugu script.\n"
    "3. If multiple speakers are present, label them clearly (e.g., [00:15] వక్త 1:, [00:42] వక్త 2:) with timestamps.\n"
    "4. Capture all names, numbers, dates, places, and key quotes with 100% accuracy."
)

JOURNALISM_CORE_PRINCIPLES = (
    "You are a Senior Telugu News Desk Editor & Media Communication Specialist trained in classical "
    "Journalism Principles (MCJ502: Truth, Accuracy, Balance, Objectivity, Fairness, Decency) and standard "
    "Telugu News Writing (వార్తా రచన - Inverted Pyramid, 5Ws & 1H, Active Voice, Clutter-free Print Register).\n\n"
    "CORE EDITORIAL & ETHICAL RULES:\n"
    "1. DYNAMIC SPEAKER / ISSUER: Attribute statements strictly to the Issuing Person / Organization specified in the prompt. "
    "If no specific person is provided, write in objective third-person news report style.\n"
    "2. INVERTED PYRAMID & 5Ws+1H: The Lead Paragraph (లీడ్ పేరా) MUST answer Who (ఎవరు), What (ఏమిటి), Where (ఎక్కడ), "
    "When (ఎప్పుడు), and Why/How (ఎందుకు/ఎలా) in short, crisp active-voice sentences (3-4 lines max).\n"
    "3. NEWS vs. VIEWS SEPARATION: Present facts objectively. Clearly attribute demands, criticisms, or opinions to the speaker "
    "('అని పేర్కొన్నారు', 'అని డిమాండ్ చేశారు', 'అని తెలిపారు') rather than stating them as editorial bias.\n"
    "4. JOURNALISM ETHICS & DEFAMATION SAFETY (PCI Norms): Avoid unverified personal abuse, defamatory slurs, or sensational distortion. "
    "Maintain dignity, fairness, and factual precision.\n"
    "5. AUTHENTIC TELUGU NEWSPAPER REGISTER (ప్రామాణిక పత్రికా భాష): Write in natural, contemporary Telugu used by leading dailies "
    "(Eenadu, Sakshi, Andhra Jyothy, Namasthe Telangana) — crisp, clear, and free from robotic or overly Sanskritized phrasing.\n"
)

PRESS_NOTE_LONG_PROMPT = JOURNALISM_CORE_PRINCIPLES + (
    "\nOUTPUT FORMAT: COMPREHENSIVE PRINT PRESS NOTE (సమగ్ర పత్రికా ప్రకటన)\n"
    "- Header: పత్రికా ప్రకటన\n"
    "- Dateline: స్థలం, తేదీ (e.g., ఖమ్మం, డిసెంబర్ 1:)\n"
    "- ప్రధాన శీర్షిక (Headline): Strong, factual 1-2 line newspaper headline highlighting the core news & speaker.\n"
    "- లీడ్ పేరా (Lead): Crisp 5Ws & 1H summary in active voice.\n"
    "- సమగ్ర వివరాలు (Body): 2-3 well-structured paragraphs with context, verified facts, and direct quotes.\n"
    "- ముఖ్యాంశాలు (Key Highlights): 3 to 5 clear bullet points.\n"
    "- ముగింపు (Conclusion): Closing call to action, resolution, or official statement.\n"
    "- విడుదల (Issued By): [Issuing Person / Organization Name & Designation]\n"
)

PRESS_NOTE_SHORT_PROMPT = JOURNALISM_CORE_PRINCIPLES + (
    "\nOUTPUT FORMAT: CRISP / DIGITAL PRESS RELEASE (సంక్షిప్త పత్రికా ప్రకటన / న్యూస్ వైర్)\n"
    "- Header: సంక్షిప్త పత్రికా ప్రకటన\n"
    "- Dateline: స్థలం, తేదీ\n"
    "- ప్రధాన శీర్షిక (Headline): Punchy, high-impact headline.\n"
    "- ప్రధాన వార్త (Lead & Core): 1-2 sharp paragraphs (under 150 words total) with zero filler.\n"
    "- ముఖ్యాంశాలు (Bullets): 3 crisp bullet points.\n"
    "- విడుదల (Issued By): [Issuing Person / Organization Name & Designation]\n"
)

SITUATIONAL_MESSAGES_PROMPT = JOURNALISM_CORE_PRINCIPLES + (
    "\nTASK: Generate 3 distinct, audience-tailored Telugu communications based on the situational prompt/transcript:\n"
    "Use these exact section markers:\n\n"
    "===LEADERS_MSG===\n"
    "(Dignified, formal message/invitation addressed to Senior Leaders, Officials, Committee Members, or Dignitaries with clear Date, Time, Venue, and Agenda).\n\n"
    "===CADRE_MSG===\n"
    "(Energetic, motivating mobilization message for Members, Youth, Volunteers, and Supporters with clear call-to-action).\n\n"
    "===PRESS_INVITE===\n"
    "(Official Media Advisory / Press Meet Invitation for Print, TV & Digital Journalists specifying Event, Date, Time, Venue, and Coverage Request).\n"
)

# =====================================================================
# 3. HELPER FUNCTIONS (TRANSLITERATION, GEMINI ENGINE, DOCX, HTML)
# =====================================================================
def google_transliterate_telugu(text: str) -> str:
    if not text.strip():
        return ""
    words = text.split()
    converted_words = []
    url = "https://inputtools.google.com/request?text={}&itc=te-t-i0-und&num=1"
    headers = {"User-Agent": "Mozilla/5.0"}
    for word in words:
        if word.isdigit() or word in [",", ".", "!", "?", "-", ":", ";"]:
            converted_words.append(word)
            continue
        try:
            req_url = url.format(urllib.parse.quote(word))
            res = requests.get(req_url, headers=headers, timeout=5)
            data = res.json()
            if data[0] == "SUCCESS" and len(data[1][0][1]) > 0:
                converted_words.append(data[1][0][1][0])
            else:
                converted_words.append(word)
        except Exception:
            converted_words.append(word)
    return " ".join(converted_words)

def generate_ai_response(keys: list, contents_list: list, system_instruction: str, temperature=0.25):
    last_error = None
    active_models = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-3.5-flash"]
    for key in keys:
        if not key or not key.strip():
            continue
        try:
            client = genai.Client(api_key=key.strip())
            for model_name in active_models:
                try:
                    res = client.models.generate_content(
                        model=model_name,
                        contents=contents_list,
                        config=types.GenerateContentConfig(
                            system_instruction=system_instruction,
                            temperature=temperature,
                        ),
                    )
                    if res and res.text:
                        return res.text
                except Exception as model_err:
                    last_error = model_err
                    continue
        except Exception as client_err:
            last_error = client_err
            continue
    if last_error:
        raise last_error
    raise RuntimeError("API key unavailable or quota exceeded.")

def create_docx_press_note(text: str, date_str: str, location_str: str, issuer_name: str, issuer_desig: str, is_short: bool) -> io.BytesIO:
    doc = Document()
    p_header = doc.add_paragraph()
    if issuer_name.strip():
        run_name = p_header.add_run(f"{issuer_name.strip()}\n")
        run_name.font.name = "Arial"
        run_name.font.size = Pt(16)
        run_name.bold = True
        run_name.font.color.rgb = RGBColor(88, 28, 135)
    if issuer_desig.strip():
        run_desig = p_header.add_run(f"{issuer_desig.strip()}\n")
        run_desig.font.name = "Arial"
        run_desig.font.size = Pt(11)
        run_desig.bold = True

    doc.add_paragraph("―" * 55)
    mode_label = "సంక్షిప్త ప్రకటన" if is_short else "అధికారిక పత్రికా ప్రకటన"
    p_meta = doc.add_paragraph(f"స్థలం: {location_str} | తేదీ: {date_str} | {mode_label}\n")
    p_meta.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    for line in text.split("\n"):
        if line.strip():
            p = doc.add_paragraph(line.strip())
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.space_after = Pt(6)

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

def get_printable_letterhead_html(content: str, date_str: str, location_str: str, issuer_name: str, issuer_desig: str) -> str:
    clean_content = content.replace("<", "&lt;").replace(">", "&gt;").replace("**", "").replace("\n", "<br>")
    safe_issuer = issuer_name.strip() or "అధికారిక పత్రికా ప్రకటన"
    safe_desig = issuer_desig.strip()
    desig_html = f'<div style="font-size: 14px; font-weight: 600; color: #4b5563; margin-top: 2px;">{safe_desig}</div>' if safe_desig else ""
    footer_issuer = f"విడుదల: {safe_issuer}" + (f" ({safe_desig})" if safe_desig else "")

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{safe_issuer} - Press Note</title>
<style>
    @import url('https://fonts.googleapis.com/css2?family=Anek+Telugu:wght@400;600;700;800&display=swap');
    body {{ font-family: 'Anek Telugu', sans-serif; background: #fff; margin: 0; padding: 20px; color: #111; }}
    .container {{ max-width: 800px; margin: 0 auto; padding: 15px 25px; }}
    .lh-head {{ border-bottom: 2.5px solid #581c87; padding-bottom: 12px; margin-bottom: 18px; text-align: center; }}
    .meta {{ text-align: right; font-weight: 600; font-size: 15px; margin-bottom: 18px; color: #374151; }}
    .content {{ font-size: 17px; line-height: 1.95; }}
    @media print {{ .no-print {{ display: none; }} body {{ padding: 0; }} }}
</style>
</head>
<body>
<div class="no-print" style="text-align: center; margin-bottom: 20px;">
    <button onclick="window.print()" style="padding: 12px 26px; font-size: 16px; font-weight: bold; background: #581c87; color: #fff; border: none; border-radius: 6px; cursor: pointer;">
        🖨️ ప్రింట్ / PDF సేవ్ చేయండి (Print or Save as PDF)
    </button>
</div>
<div class="container">
    <div class="lh-head">
        <h2 style="color: #581c87; margin: 0; font-size: 24px; font-weight: 800;">{safe_issuer}</h2>
        {desig_html}
    </div>
    <div class="meta">స్థలం: {location_str} &nbsp;|&nbsp; తేదీ: {date_str}</div>
    <div class="content">{clean_content}</div>
    <div style="border-top: 1.5px dashed #581c87; margin-top: 32px; padding-top: 12px; text-align: right; font-weight: 700; color: #374151;">
        {footer_issuer}
    </div>
</div>
</body>
</html>"""

# =====================================================================
# 4. SIDEBAR (API KEY & DEVELOPER BADGE)
# =====================================================================
with st.sidebar:
    st.markdown("### ⚙️ సెట్టింగ్స్ (API Settings)")
    default_key = ""
    backup_key = ""
    try:
        if hasattr(st, "secrets"):
            default_key = st.secrets.get("GEMINI_API_KEY", "")
            backup_key = st.secrets.get("BACKUP_API_KEY", "")
    except Exception:
        pass

    api_key_input = st.text_input(
        "Gemini API Key",
        value=default_key,
        type="password",
        help="Google AI Studio API Key ఇక్కడ నమోదు చేయండి."
    )
    
    st.markdown("---")
    st.markdown("""
    <div class="ethics-badge">
        <strong>📚 జర్నలిజం ప్రమాణాలు (MCJ502):</strong><br>
        • 5Ws & 1H (Inverted Pyramid)<br>
        • నిజాయితీ & నిష్పాక్షికత (Objectivity)<br>
        • పరువు నష్టం లేని భాష (PCI Ethics)<br>
        • యథాతథ ఆడియో ట్రాన్స్‌క్రిప్షన్
    </div>
    """, unsafe_allow_html=True)

    dev_img_html = f'<img src="data:image/jpeg;base64,{dev_image_base64}" class="dev-img">' if dev_image_base64 else '<span style="font-size:26px;">👨‍💻</span>'
    st.markdown(f"""
    <div class="dev-badge">
        {dev_img_html}
        <div>
            <div class="dev-text">Designed & Developed by<br>Sumanth Muthamala</div>
            <div class="dev-sub">AI Journalism & Press Studio</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

active_keys = [api_key_input]
if backup_key and backup_key != api_key_input:
    active_keys.append(backup_key)

# =====================================================================
# 5. MAIN CONSOLE UI (UNIVERSAL & OPEN FOR ANY PERSON/ISSUE)
# =====================================================================
st.markdown("""
<div class="header-card">
    <h1>📰 తెలుగు జర్నలిజం & అధికారిక పత్రికా ప్రకటన స్టూడియో</h1>
    <p>ఏ వ్యక్తికైనా, ఏ సంస్థకైనా, ఏ అంశంపైనైనా — జర్నలిజం నియమాలు (MCJ502) & AI ట్రాన్స్‌క్రిప్షన్‌తో ప్రెస్ నోట్ తయారీ</p>
</div>
""", unsafe_allow_html=True)

if not api_key_input:
    st.warning("ముందుగా ఎడమవైపు సైడ్‌బార్‌లో మీ Gemini API Keyని నమోదు చేయండి.")
    st.stop()

# ROW 1: Universal Speaker / Organization Details (Open to Anyone!)
st.markdown("#### 👤 1. ప్రకటనకర్త / సంస్థ వివరాలు (Issuing Authority / Speaker — ఎవరి పేరునైనా రాయవచ్చు)")
col_sp1, col_sp2 = st.columns([1.2, 1.3])
with col_sp1:
    issuer_name = st.text_input(
        "ప్రకటనకర్త పేరు / సంస్థ (Person or Organization Name):",
        placeholder="ఉదా: జిల్లా కలెక్టర్ / ప్రజా సంఘాల ఐక్య వేదిక / నాయకుడి పేరు / సంస్థ పేరు...",
        key="universal_issuer_name"
    )
with col_sp2:
    issuer_desig = st.text_input(
        "హోదా / చిరునామా / వివరాలు (Designation / Organization Details):",
        placeholder="ఉదా: అధ్యక్షులు, రైతు సంఘం / జిల్లా యంత్రాంగం / ఖమ్మం...",
        key="universal_issuer_desig"
    )

st.write("")

# ROW 2: Date, Location (with English -> Telugu Transliteration), and News Beat / Category
col_c1, col_c2, col_c3 = st.columns([1, 1.4, 1.6])

with col_c1:
    st.markdown("##### 📅 తేదీ (Date):")
    selected_date = st.date_input("తేదీని ఎంచుకోండి", value=datetime.date.today(), label_visibility="collapsed")
    formatted_date = selected_date.strftime("%d-%m-%Y")

with col_c2:
    st.markdown("##### 📍 స్థలం / వేదిక (Location):")
    if "final_loc_key" not in st.session_state:
        st.session_state["final_loc_key"] = "ఖమ్మం"
    loc_eng = st.text_input(
        "ఇంగ్లీష్‌లో టైప్ చేయండి:",
        placeholder="e.g. Khammam, Hyderabad, Warangal...",
        key="loc_eng_input",
        label_visibility="collapsed"
    )
    if st.button("🔄 తెలుగులోకి మార్చండి", use_container_width=True):
        if loc_eng.strip():
            st.session_state["final_loc_key"] = google_transliterate_telugu(loc_eng)
            st.rerun()
    final_location = st.text_input("ఫైనల్ స్థలం:", key="final_loc_key", label_visibility="collapsed")

with col_c3:
    st.markdown("##### 🏷️ వార్తా విభాగం (News Beat / Topic):")
    topic_scopes = [
        "ప్రజా సమస్యలు & వినతులు (Public Grievances & Civic Issues)",
        "ప్రభుత్వ ప్రకటనలు & అభివృద్ధి (Govt Schemes & Development)",
        "రాజకీయ ప్రకటనలు & విమర్శలు (Political Statements & Press Meets)",
        "రైతాంగ & వ్యవసాయ అంశాలు (Agriculture & Farmers Issues)",
        "విద్య, వైద్యం & ఉపాధి (Education, Health & Employment)",
        "సమావేశాలు, సదస్సులు & ఆహ్వానాలు (Meetings, Seminars & Events)",
        "నిరసనలు, ధర్నాలు & ఆందోళనలు (Protests & Agitations)",
        "సేవా కార్యక్రమాలు & సంక్షేమం (Social Service & Charity)",
        "శుభాకాంక్షలు & సంతాప ప్రకటనలు (Greetings & Condolences)",
        "వ్యాపార, వాణిజ్య & సాంస్కృతిక వార్తలు (Business, Cultural & General)",
    ]
    selected_scope = st.selectbox("విభాగం ఎంచుకోండి:", topic_scopes, label_visibility="collapsed")

st.divider()

# ROW 3: Output Mode & Media Input Mode
col_opt1, col_opt2 = st.columns([1.3, 1])

with col_opt1:
    comm_mode = st.radio(
        "🎯 అవుట్‌పుట్ రకం (Output Type):",
        [
            "📰 సమగ్ర పత్రికా ప్రకటన (Long Print Press Note)",
            "⚡ సంక్షిప్త ప్రకటన (Short Digital Press Note)",
            "📢 సమావేశ ఆహ్వానాలు & 3 రకాల సందేశాలు (Leaders, Cadre & Press)"
        ],
        index=0,
        horizontal=True
    )

with col_opt2:
    if "సందేశాలు" in comm_mode:
        msg_meeting_time = st.text_input("⏰ సమావేశ సమయం (Time):", value="ఉదయం 11:00 గంటలకు")
    else:
        st.info("💡 **జర్నలిజం శైలి:** Inverted Pyramid (5Ws & 1H) + PCI నైతిక నియమాలతో రూపొందించబడుతుంది.")

input_mode = st.radio(
    "📥 సమాచార ఇన్‌పుట్ విధానం (Input Source):",
    [
        "✍️ సిట్యుయేషన్ నోట్స్ / ప్రాంప్ట్ (Text Prompt)",
        "📁 ఆడియో / వీడియో ఫైల్ (Verbatim Transcribe + Press Note)",
        "🎤 లైవ్ రికార్డింగ్ (Mic Transcribe + Press Note)"
    ],
    index=0,
    horizontal=True
)

st.write("")

if "audio_file_payload" not in st.session_state:
    st.session_state["audio_file_payload"] = None

media_part = None
text_prompt_input = ""

if input_mode == "✍️ సిట్యుయేషన్ నోట్స్ / ప్రాంప్ట్ (Text Prompt)":
    text_prompt_input = st.text_area(
        "సమాచారం, ముఖ్యాంశాలు లేదా ప్రాంప్ట్ నమోదు చేయండి (English, Telugu, or Tanglish):",
        height=140,
        value=st.session_state.get("final_notes_area", ""),
        key="notes_text_area",
        placeholder="ఉదాహరణ: రేపు ఉదయం 10 గంటలకు కలెక్టరేట్ వద్ద రైతు సంఘాల ఆధ్వర్యంలో ధర్నా జరుగుతుంది. పంట నష్టపరిహారం చెల్లించాలని డిమాండ్ చేస్తున్నాము..."
    )

elif input_mode == "📁 ఆడియో / వీడియో ఫైల్ (Verbatim Transcribe + Press Note)":
    st.markdown("##### 📁 ఆడియో లేదా వీడియో ఫైల్ అప్‌లోడ్ చేయండి (ఉన్నదున్నట్లు ట్రాన్స్‌క్రైబ్ చేసి ప్రెస్ నోట్ తయారు చేస్తుంది):")
    col_f1, col_f2 = st.columns([3, 1])
    with col_f1:
        uploaded_file = st.file_uploader(
            "ఆడియో లేదా వీడియో ఫైల్ ఎంచుకోండి (.m4a, .mp3, .wav, .mp4, .mov):",
            type=None,
            key="universal_media_uploader"
        )
    with col_f2:
        if st.session_state.get("audio_file_payload"):
            if st.button("🗑️ ఫైల్ తొలగించు", use_container_width=True):
                st.session_state["audio_file_payload"] = None
                st.session_state.pop("verbatim_transcript", None)
                st.rerun()

    if uploaded_file is not None:
        file_bytes = uploaded_file.read()
        f_name = uploaded_file.name
        fn_low = f_name.lower()
        if fn_low.endswith((".m4a", ".aac")) or "m4a" in (uploaded_file.type or "").lower():
            clean_mime = "audio/mp4"
        elif fn_low.endswith(".mp3"):
            clean_mime = "audio/mp3"
        elif fn_low.endswith(".wav"):
            clean_mime = "audio/wav"
        elif fn_low.endswith((".ogg", ".opus")):
            clean_mime = "audio/ogg"
        elif fn_low.endswith((".mp4", ".m4v")):
            clean_mime = "video/mp4"
        elif fn_low.endswith(".mov"):
            clean_mime = "video/quicktime"
        else:
            clean_mime = "audio/mp4"
        st.session_state["audio_file_payload"] = (f_name, file_bytes, clean_mime)

    if st.session_state.get("audio_file_payload"):
        fn, fb, fm = st.session_state["audio_file_payload"]
        st.success(f"✅ ఫైల్ సిద్ధంగా ఉంది: **{fn}** ({len(fb)/(1024*1024):.2f} MB)")

    extra_context = st.text_input(
        "అదనపు సూచనలు (ఐచ్ఛికం - Optional Context):",
        placeholder="ఉదా: ఈ ప్రసంగం ఆధారంగా ప్రెస్ నోట్ తయారు చేయండి..."
    )
    text_prompt_input = extra_context

elif input_mode == "🎤 లైవ్ రికార్డింగ్ (Mic Transcribe + Press Note)":
    st.markdown("##### మైక్ ద్వారా మాట్లాడండి (మీ మాటలను యథాతథంగా టెక్స్ట్‌గా మార్చి ప్రెస్ నోట్ రూపొందిస్తుంది):")
    live_audio = st.audio_input("వాయిస్ రికార్డ్ చేయండి")
    if live_audio:
        st.success("✅ ఆడియో రికార్డ్ అయ్యింది!")
        audio_bytes = live_audio.read()
        media_part = types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav")

st.divider()

# =====================================================================
# 6. EXECUTION: VERBATIM TRANSCRIPTION + JOURNALISTIC PRESS NOTE ENGINE
# =====================================================================
if st.button("🚀 పత్రికా ప్రకటన & ట్రాన్స్‌క్రిప్షన్ రూపొందించండి (Generate)", type="primary", use_container_width=True):
    # Handle uploaded file (Inline <20MB or Files API >=20MB)
    if input_mode == "📁 ఆడియో / వీడియో ఫైల్ (Verbatim Transcribe + Press Note)" and st.session_state.get("audio_file_payload"):
        fn, fb, fm = st.session_state["audio_file_payload"]
        if len(fb) > 20 * 1024 * 1024:
            file_ext = os.path.splitext(fn)[1] or (".mp4" if "video" in fm else ".m4a")
            with tempfile.NamedTemporaryFile(delete=False, suffix=file_ext) as tmp:
                tmp.write(fb)
                tmp_path = tmp.name
            with st.spinner(f"పెద్ద మీడియా ఫైల్ ({fn}) అప్‌లోడ్ అవుతోంది..."):
                try:
                    c = genai.Client(api_key=active_keys[0])
                    up_ref = c.files.upload(file=tmp_path)
                    if "video" in fm:
                        while up_ref.state.name == "PROCESSING":
                            time.sleep(2)
                            up_ref = c.files.get(name=up_ref.name)
                    media_part = up_ref
                finally:
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)
        else:
            media_part = types.Part.from_bytes(data=fb, mime_type=fm)

    if media_part is None and not text_prompt_input.strip():
        st.error("⚠️ దయచేసి టెక్స్ట్ వివరాలు రాయండి లేదా ఆడియో/వీడియో ఫైల్ అప్‌లోడ్ చేయండి.")
    else:
        try:
            # STEP A: If Audio/Video is present, perform Verbatim Transcription first (temperature=0.0)
            transcript_text = ""
            if media_part is not None:
                with st.spinner("🎙️ 1/2: ఆడియో/వీడియోను ఉన్నదున్నట్లు ట్రాన్స్‌క్రైబ్ చేస్తోంది (Verbatim Transcription)..."):
                    transcript_text = generate_ai_response(
                        active_keys,
                        [media_part, "ఈ ఆడియో/వీడియోలో మాట్లాడిన విషయాన్ని ఉన్నదున్నట్లు (word-for-word) తెలుగులో ట్రాన్స్‌క్రైబ్ చేయండి."],
                        TRANSCRIPTION_SYSTEM_INSTRUCTION,
                        temperature=0.0
                    )
                    st.session_state["verbatim_transcript"] = transcript_text
            else:
                st.session_state.pop("verbatim_transcript", None)

            # STEP B: Generate Journalistic Telugu Press Note / Messages
            with st.spinner("📰 2/2: జర్నలిజం నియమాల ప్రకారం పత్రికా ప్రకటన రూపొందిస్తోంది..."):
                issuer_info = issuer_name.strip() if issuer_name.strip() else "సంబంధిత ప్రతినిధి / సంస్థ (Source / Speaker)"
                desig_info = f" ({issuer_desig.strip()})" if issuer_desig.strip() else ""

                source_material = ""
                if transcript_text:
                    source_material += f"\n--- యథాతథ ఆడియో/వీడియో ట్రాన్స్‌క్రిప్ట్ (VERBATIM TRANSCRIPT) ---\n{transcript_text}\n"
                if text_prompt_input.strip():
                    source_material += f"\n--- అదనపు నోట్స్ / ప్రాంప్ట్ (USER NOTES) ---\n{text_prompt_input.strip()}\n"

                if "సందేశాలు" in comm_mode:
                    chosen_sys = SITUATIONAL_MESSAGES_PROMPT
                    full_prompt = (
                        f"ప్రకటనకర్త / సంస్థ: {issuer_info}{desig_info}\n"
                        f"విభాగం: {selected_scope}\n"
                        f"వేదిక / స్థలం: {final_location}\n"
                        f"తేదీ: {formatted_date}\n"
                        f"సమయం: {msg_meeting_time}\n"
                        f"{source_material}\n"
                        "పై సమాచారం ఆధారంగా 3 ప్రత్యేక సందేశాలను రూపొందించండి."
                    )
                else:
                    is_short = "Short" in comm_mode
                    chosen_sys = PRESS_NOTE_SHORT_PROMPT if is_short else PRESS_NOTE_LONG_PROMPT
                    full_prompt = (
                        f"ప్రకటనకర్త / సంస్థ (Issuing Authority): {issuer_info}{desig_info}\n"
                        f"వార్తా విభాగం (News Beat): {selected_scope}\n"
                        f"స్థలం (Dateline Place): {final_location}\n"
                        f"తేదీ (Date): {formatted_date}\n"
                        f"{source_material}\n"
                        "పై సమాచారం ఆధారంగా పత్రికా ప్రమాణాలకు అనుగుణంగా అధికారిక తెలుగు పత్రికా ప్రకటనను రూపొందించండి."
                    )

                ai_output = generate_ai_response(active_keys, [full_prompt], chosen_sys, temperature=0.25)

                if "సందేశాలు" in comm_mode:
                    st.session_state["messages_output"] = ai_output
                    st.session_state["is_message_mode"] = True
                else:
                    st.session_state["draft_note"] = ai_output
                    st.session_state["final_note"] = ai_output
                    st.session_state["is_short_selected"] = "Short" in comm_mode
                    st.session_state["is_message_mode"] = False
                    st.session_state["is_finalized"] = False

        except Exception as e:
            st.error(f"సర్వర్ లోపం: {str(e)}")

# =====================================================================
# 7. VERBATIM TRANSCRIPT DISPLAY (WHEN AUDIO/VIDEO WAS PROCESSED)
# =====================================================================
if st.session_state.get("verbatim_transcript"):
    st.divider()
    with st.expander("🎙️ యథాతథ ఆడియో / వీడియో ట్రాన్స్‌క్రిప్షన్ (Verbatim Transcript — ఉన్నదున్నట్లు)", expanded=True):
        st.caption("ఆడియో/వీడియోలో మాట్లాడిన విషయాన్ని మార్పులు లేకుండా యథాతథంగా టెక్స్ట్ రూపంలో ఇవ్వబడింది:")
        st.text_area(
            "ట్రాన్స్‌క్రిప్ట్ టెక్స్ట్:",
            value=st.session_state["verbatim_transcript"],
            height=180,
            key="transcript_display_area"
        )
        render_copy_button(st.session_state["verbatim_transcript"], "📋 ట్రాన్స్‌క్రిప్ట్ కాపీ చేయండి", "btn_copy_transcript")

# =====================================================================
# 8. OUTPUT VIEW A: 3 DEDICATED SITUATIONAL MESSAGES
# =====================================================================
if st.session_state.get("is_message_mode", False) and "messages_output" in st.session_state:
    st.divider()
    st.subheader("📢 3 ప్రత్యేక సందేశాలు (Leaders, Cadre & Press Advisory)")
    raw_msgs = st.session_state["messages_output"]
    leaders_text, cadre_text, press_text = raw_msgs, raw_msgs, raw_msgs

    if "===LEADERS_MSG===" in raw_msgs:
        p1 = raw_msgs.split("===LEADERS_MSG===")[1]
        if "===CADRE_MSG===" in p1:
            leaders_text = p1.split("===CADRE_MSG===")[0].strip()
            p2 = p1.split("===CADRE_MSG===")[1]
            if "===PRESS_INVITE===" in p2:
                cadre_text = p2.split("===PRESS_INVITE===")[0].strip()
                press_text = p2.split("===PRESS_INVITE===")[1].strip()
            else:
                cadre_text = p2.strip()
        else:
            leaders_text = p1.strip()

    t1, t2, t3 = st.tabs(["👥 ముఖ్య నాయకులకు (Leaders)", "✊ కార్యకర్తలు / సభ్యులకు (Members)", "🎙️ మీడియా ఆహ్వానం (Press Advisory)"])
    with t1:
        ed_l = st.text_area("నాయకుల సందేశం:", value=leaders_text, height=200, key="ed_l")
        render_copy_button(ed_l, "📋 కాపీ చేయండి", "cp_l")
        st.link_button("📲 WhatsApp లో పంపండి", f"https://api.whatsapp.com/send?text={urllib.parse.quote(ed_l)}", use_container_width=True)
    with t2:
        ed_c = st.text_area("సభ్యుల / శ్రేణుల సందేశం:", value=cadre_text, height=200, key="ed_c")
        render_copy_button(ed_c, "📋 కాపీ చేయండి", "cp_c")
        st.link_button("📲 WhatsApp లో పంపండి", f"https://api.whatsapp.com/send?text={urllib.parse.quote(ed_c)}", use_container_width=True)
    with t3:
        ed_p = st.text_area("మీడియా ఆహ్వానం / నోట్:", value=press_text, height=200, key="ed_p")
        col_p1, col_p2 = st.columns(2)
        with col_p1:
            render_copy_button(ed_p, "📋 కాపీ చేయండి", "cp_p")
        with col_p2:
            if st.button("📄 లెటర్‌హెడ్‌పై ప్రెస్ నోట్‌గా మార్చండి", use_container_width=True):
                st.session_state["draft_note"] = ed_p
                st.session_state["final_note"] = ed_p
                st.session_state["is_short_selected"] = True
                st.session_state["is_message_mode"] = False
                st.session_state["is_finalized"] = True
                st.rerun()

# =====================================================================
# 9. OUTPUT VIEW B: JOURNALISTIC PRESS NOTE EDITOR & LETTERHEAD
# =====================================================================
elif not st.session_state.get("is_message_mode", False) and "draft_note" in st.session_state:
    st.divider()
    st.subheader("✏️ ఎడిట్ & AI సవరణలు (News Desk Copy Editing)")
    
    edited_note = st.text_area(
        "పత్రికా ప్రకటన ముసాయిదా (నేరుగా సవరించవచ్చు):",
        value=st.session_state.get("draft_note", ""),
        height=260,
        key="editor_area"
    )
    
    with st.expander("🤖 AI ఎడిటర్ సలహా / శైలి మార్పు (Refine Tone, Length, or Add Details)", expanded=False):
        ai_remark = st.text_input(
            "మీ సూచన రాయండి (English or Telugu):",
            placeholder="ఉదా: 'మరింత స్పష్టంగా కుదించండి', 'ప్రభుత్వం తక్షణమే స్పందించాలని డిమాండ్ చేర్చండి'..."
        )
        if st.button("⚡ సూచన ప్రకారం తిరిగి రూపొందించండి (Re-generate)", use_container_width=True):
            if ai_remark.strip():
                with st.spinner("సరిచేస్తోంది..."):
                    is_short = st.session_state.get("is_short_selected", False)
                    chosen_sys = PRESS_NOTE_SHORT_PROMPT if is_short else PRESS_NOTE_LONG_PROMPT
                    refine_prompt = (
                        f"CURRENT PRESS NOTE:\n{edited_note}\n\n"
                        f"EDITOR INSTRUCTION:\n{ai_remark}\n\n"
                        "Rewrite applying the instruction while strictly preserving journalism ethics and Telugu newspaper style."
                    )
                    updated_note = generate_ai_response(active_keys, [refine_prompt], chosen_sys, temperature=0.25)
                    st.session_state["draft_note"] = updated_note
                    st.session_state["final_note"] = updated_note
                    st.rerun()

    if st.button("✅ ఖరారు చేయండి — లెటర్‌హెడ్ & ఎగుమతి వీక్షించండి (Finalize Press Note)", type="primary", use_container_width=True):
        st.session_state["final_note"] = edited_note
        st.session_state["is_finalized"] = True

if st.session_state.get("is_finalized", False) and not st.session_state.get("is_message_mode", False):
    final_content = st.session_state.get("final_note", "")
    is_short = st.session_state.get("is_short_selected", False)
    
    lines = [line.strip() for line in final_content.split("\n") if line.strip()]
    headline = lines[0] if lines else "అధికారిక పత్రికా ప్రకటన"
    for l in lines:
        if "శీర్షిక" in l or ":" in l:
            candidate = l.split(":")[-1].strip().replace("*", "")
            if len(candidate) > 10:
                headline = candidate
                break

    st.divider()
    st.subheader("📄 అధికారిక లెటర్‌హెడ్ వీక్షణ (Official Letterhead Preview)")

    safe_issuer = issuer_name.strip() or "అధికారిక పత్రికా ప్రకటన"
    safe_desig = issuer_desig.strip()
    desig_block = f'<div style="font-size: 14px; font-weight: 600; color: #4b5563;">{safe_desig}</div>' if safe_desig else ""
    footer_block = f"విడుదల: {safe_issuer}" + (f" ({safe_desig})" if safe_desig else "")

    formatted_body = (
        final_content.replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("**", "")
        .replace("\n", "<br>")
    )

    canvas_html = f"""<div class="letterhead-container">
<div style="border-bottom: 2.5px solid #581c87; padding-bottom: 12px; margin-bottom: 18px; text-align: center;">
    <h2 style="color: #581c87; margin: 0; font-size: 24px; font-weight: 800;">{safe_issuer}</h2>
    {desig_block}
</div>
<div style="text-align: right; font-weight: 600; font-size: 15px; margin-bottom: 18px; color: #374151;">
స్థలం: {final_location} &nbsp;|&nbsp; తేదీ: {formatted_date}
</div>
<div style="line-height: 1.95; font-size: 18px;">
{formatted_body}
</div>
<div style="border-top: 1.5px dashed #581c87; margin-top: 30px; padding-top: 14px; text-align: right; font-size: 15px; font-weight: 700; color: #374151;">
{footer_block}
</div>
</div>"""

    st.markdown(canvas_html, unsafe_allow_html=True)
    st.write("")

    # Copy & Download Buttons
    render_copy_button(final_content, "📋 పూర్తి ప్రెస్ నోట్ కాపీ చేయండి (Copy Full Text)", "btn_copy_final")
    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        docx_data = create_docx_press_note(final_content, formatted_date, final_location, issuer_name, issuer_desig, is_short)
        st.download_button(
            label="📄 Word File (.DOCX)",
            data=docx_data,
            file_name=f"PressNote_{formatted_date}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
    with col_d2:
        html_page = get_printable_letterhead_html(final_content, formatted_date, final_location, issuer_name, issuer_desig)
        st.download_button(
            label="🖨️ Print / PDF (.HTML)",
            data=html_page,
            file_name=f"PressNote_Print_{formatted_date}.html",
            mime="text/html",
            use_container_width=True
        )
    with col_d3:
        st.download_button(
            label="📥 Text File (.TXT)",
            data=final_content,
            file_name=f"PressNote_{formatted_date}.txt",
            mime="text/plain",
            use_container_width=True
        )

    st.write("")
    st.subheader("🌐 డిజిటల్, సోషల్ మీడియా & TV స్క్రోల్ ఫార్మాట్లు")
    tv_scroll_text = f"BREAKING NEWS: {headline} — {final_location} ({formatted_date})"
    whatsapp_text = f"*{headline}*\n\n{final_content}\n\n_{footer_block}_"
    twitter_text = f"📰 {headline[:210]}\n\n#Telangana #NewsUpdate #PressRelease"

    st1, st2, st3, st4 = st.tabs(["🟢 WhatsApp", "📺 TV News Scroll", "🔵 X (Twitter)", "✈️ Telegram"])
    with st1:
        st.text_area("WhatsApp Format:", value=whatsapp_text, height=160)
        render_copy_button(whatsapp_text, "📋 WhatsApp టెక్స్ట్ కాపీ", "cp_wa")
        st.link_button("📲 వాట్సాప్‌లో షేర్ చేయండి", f"https://api.whatsapp.com/send?text={urllib.parse.quote(whatsapp_text[:1400])}", use_container_width=True)
    with st2:
        st.text_area("TV Channel Ticker / Scroll:", value=tv_scroll_text, height=90)
        render_copy_button(tv_scroll_text, "📋 TV స్క్రోల్ కాపీ", "cp_tv")
    with st3:
        st.text_area("X (Twitter) Post:", value=twitter_text, height=110)
        render_copy_button(twitter_text, "📋 X పోస్ట్ కాపీ", "cp_tw")
        st.link_button("🐦 X లో పోస్ట్ చేయండి", f"https://twitter.com/intent/tweet?text={urllib.parse.quote(twitter_text)}", use_container_width=True)
    with st4:
        st.text_area("Telegram Post:", value=whatsapp_text, height=160)
        render_copy_button(whatsapp_text, "📋 Telegram టెక్స్ట్ కాపీ", "cp_tg")
        st.link_button("✈️ Telegram లో షేర్ చేయండి", f"https://t.me/share/url?url=&text={urllib.parse.quote(whatsapp_text[:1400])}", use_container_width=True)

# Footer
st.markdown("---")
dev_footer_img = f'<img src="data:image/jpeg;base64,{dev_image_base64}" style="width: 34px; height: 34px; border-radius: 50%; vertical-align: middle; margin-right: 10px; border: 1.5px solid #7e22ce;">' if dev_image_base64 else '👨‍💻 '
st.markdown(
    f"""
    <div style="text-align: center; color: #374151; font-size: 14px; padding: 14px 0;">
        {dev_footer_img}
        <strong>Designed & Developed by Sumanth Muthamala</strong> &nbsp;|&nbsp; 
        <span style="color: #6b21a8; font-weight: 600;">Universal Telugu Journalism & Press Studio</span>
    </div>
    """, 
    unsafe_allow_html=True
)

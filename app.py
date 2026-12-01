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
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from google import genai
from google.genai import types

# =====================================================================
# 1. PAGE SETUP & ROYAL IMPERIAL VIOLET THEME
# =====================================================================
st.set_page_config(
    page_title="తెలుగు పత్రికా ప్రకటన & ఆడియో ట్రాన్స్‌క్రిప్షన్ స్టూడియో",
    page_icon="📰",
    layout="wide",
    initial_sidebar_state="collapsed"
)

def get_base64_image(image_path):
    if os.path.exists(image_path):
        with open(image_path, "rb") as img_file:
            return base64.b64encode(img_file.read()).decode()
    return None

def render_copy_button(text_to_copy, button_label="📋 కాపీ చేయండి (Copy)", element_id="copy_btn"):
    safe_text = json.dumps(text_to_copy)
    html_code = f"""
    <div style="margin: 6px 0;">
        <button id="{element_id}" onclick="copyText_{element_id}()" 
            style="background: linear-gradient(90deg, #4c1d95 0%, #7e22ce 100%);
                   color: white; border: none; padding: 10px 18px; border-radius: 8px;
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
        }}).catch(err => console.error('Copy error:', err));
    }}
    </script>
    """
    components.html(html_code, height=48)

dev_image_base64 = get_base64_image("Sumanth.jpg") or get_base64_image("sumanth.jpg")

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
        padding: 20px 26px;
        border-radius: 14px;
        box-shadow: 0 8px 24px rgba(59, 7, 100, 0.22);
        margin-bottom: 18px;
    }
    .header-card h1 {
        color: #ffffff !important;
        font-size: 24px !important;
        font-weight: 800 !important;
        margin: 0 !important;
        line-height: 1.3 !important;
    }
    .header-card p {
        color: #f3e8ff !important;
        font-size: 13.5px !important;
        margin: 5px 0 0 0 !important;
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
    }

    .letterhead-container {
        background-color: #ffffff;
        border: 1.5px solid #cbd5e1;
        border-radius: 8px;
        padding: 32px 42px;
        box-shadow: 0 8px 30px rgba(0,0,0,0.08);
        color: #111111;
        line-height: 1.9;
        font-size: 18px;
        max-width: 860px;
        margin: 0 auto;
        box-sizing: border-box;
    }

    .dev-badge {
        display: flex;
        align-items: center;
        gap: 12px;
        background: #ffffff;
        border: 1.5px solid #e9d5ff;
        border-radius: 14px;
        padding: 10px 14px;
        margin-top: 15px;
    }
    .dev-img {
        width: 48px;
        height: 48px;
        border-radius: 50%;
        object-fit: cover;
        border: 2px solid #7e22ce;
        flex-shrink: 0;
    }
    .dev-text { font-size: 13px; font-weight: 700; color: #1e293b; line-height: 1.25; }
    .dev-sub { font-size: 11px; color: #6b21a8; font-weight: 600; margin-top: 2px; }

    @media screen and (max-width: 768px) {
        .header-card { padding: 15px 16px !important; }
        .header-card h1 { font-size: 19px !important; }
        .letterhead-container { padding: 18px 14px !important; font-size: 16px !important; line-height: 1.75 !important; }
    }
</style>
""", unsafe_allow_html=True)

# =====================================================================
# 2. JOURNALISM PRINCIPLES & SYSTEM PROMPTS (MCJ502 + TELUGU PRESS)
# =====================================================================
TRANSCRIPTION_SYSTEM_INSTRUCTION = (
    "You are a verbatim Telugu & English Audio/Video Transcriber.\n"
    "TASK: Transcribe every spoken word in the attached audio/video recording EXACTLY as spoken.\n"
    "RULES:\n"
    "1. Do NOT summarize, paraphrase, skip, or edit the speaker's words.\n"
    "2. Output clean, accurate Telugu script (and English terms where spoken).\n"
    "3. If multiple speakers speak, separate them cleanly with timestamps (e.g., [00:12] వక్త 1:).\n"
    "4. Preserve all names, figures, places, and statements with 100% fidelity."
)

JOURNALISM_BASE = (
    "You are a Senior Telugu News Desk Editor trained in classical Journalism Principles "
    "(MCJ502: Truth, Accuracy, Balance, Objectivity, Fairness, Decency) and standard Telugu Newspaper Style "
    "(వార్తా రచన - Inverted Pyramid, 5Ws & 1H, Active Voice, Clutter-Free Print Register).\n\n"
    "EDITORIAL RULES:\n"
    "1. UNIVERSAL ATTRIBUTION: Attribute statements strictly to the Issuing Person / Organization provided. "
    "If none is provided, write in objective third-person news reporting style.\n"
    "2. INVERTED PYRAMID & 5Ws+1H: Open with a sharp Lead Paragraph (లీడ్ పేరా) answering Who (ఎవరు), What (ఏమిటి), "
    "Where (ఎక్కడ), When (ఎప్పుడు), and Why/How (ఎందుకు/ఎలా) in short, active-voice sentences.\n"
    "3. NEWS vs. VIEWS & PCI ETHICS: Separate verified facts from claims/demands using proper journalistic attribution "
    "('అని పేర్కొన్నారు', 'అని తెలిపారు', 'అని డిమాండ్ చేశారు'). Avoid defamatory slurs or unverified accusations.\n"
    "4. AUTHENTIC TELUGU NEWSPAPER REGISTER (ప్రామాణిక పత్రికా భాష): Write in crisp, natural, contemporary Telugu "
    "suitable for leading Telugu dailies (Eenadu, Sakshi, Andhra Jyothy, Namasthe Telangana).\n"
)

PRESS_NOTE_LONG_PROMPT = JOURNALISM_BASE + (
    "\nOUTPUT FORMAT: COMPREHENSIVE PRINT PRESS NOTE (సమగ్ర పత్రికా ప్రకటన)\n"
    "- Header: పత్రికా ప్రకటన\n"
    "- Dateline: స్థలం, తేదీ\n"
    "- ప్రధాన శీర్షిక (Headline): Impactful 1-2 line newspaper headline.\n"
    "- లీడ్ పేరా (Lead): Crisp 5Ws & 1H summary in active voice.\n"
    "- సమగ్ర వివరాలు (Body): 2-3 well-structured paragraphs with context, facts, and direct quotes.\n"
    "- ముఖ్యాంశాలు (Key Highlights): 3 to 5 clear bullet points.\n"
    "- ముగింపు (Conclusion): Closing statement or call to action.\n"
    "- విడుదల (Issued By): [Issuing Person / Organization Name & Designation]\n"
)

PRESS_NOTE_SHORT_PROMPT = JOURNALISM_BASE + (
    "\nOUTPUT FORMAT: CRISP / DIGITAL PRESS RELEASE (సంక్షిప్త పత్రికా ప్రకటన)\n"
    "- Header: సంక్షిప్త పత్రికా ప్రకటన\n"
    "- Dateline: స్థలం, తేదీ\n"
    "- ప్రధాన శీర్షిక (Headline): Punchy, high-impact headline.\n"
    "- ప్రధాన వార్త (Core News): 1-2 sharp paragraphs (under 150 words) with zero filler.\n"
    "- ముఖ్యాంశాలు (Bullets): 3 crisp bullet points.\n"
    "- విడుదల (Issued By): [Issuing Person / Organization Name & Designation]\n"
)

# =====================================================================
# 3. HELPER FUNCTIONS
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
# 4. SIDEBAR (API KEY ONLY)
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
    dev_img_html = f'<img src="data:image/jpeg;base64,{dev_image_base64}" class="dev-img">' if dev_image_base64 else '<span style="font-size:26px;">👨‍💻</span>'
    st.markdown(f"""
    <div class="dev-badge">
        {dev_img_html}
        <div>
            <div class="dev-text">Designed & Developed by<br>Sumanth Muthamala</div>
            <div class="dev-sub">AI Press & Transcription Studio</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

active_keys = [api_key_input]
if backup_key and backup_key != api_key_input:
    active_keys.append(backup_key)

# =====================================================================
# 5. MAIN STUDIO HEADER & 2 DEDICATED MODULES (TABS)
# =====================================================================
st.markdown("""
<div class="header-card">
    <h1>📰 తెలుగు ఆడియో ట్రాన్స్‌క్రిప్షన్ & పత్రికా ప్రకటన స్టూడియో</h1>
    <p>1. ఆడియో/వీడియోను ఉన్నదున్నట్లు టెక్స్ట్‌గా మార్చండి &nbsp;➔&nbsp; 2. ఏ వ్యక్తికైనా, ఏ అంశంపైనైనా పత్రికా ప్రకటన రూపొందించండి</p>
</div>
""", unsafe_allow_html=True)

if not api_key_input:
    st.warning("ముందుగా ఎడమవైపు సైడ్‌బార్‌లో మీ Gemini API Keyని నమోదు చేయండి.")
    st.stop()

if "shared_press_notes_input" not in st.session_state:
    st.session_state["shared_press_notes_input"] = ""

# Two Clean, Independent Modules
mod_transcribe, mod_pressnote = st.tabs([
    "🎙️ మాడ్యూల్ 1: ఆడియో / వీడియో ట్రాన్స్‌క్రిప్షన్ (Audio to Text)",
    "📰 మాడ్యూల్ 2: పత్రికా ప్రకటన తయారీ (Press Note Creator)"
])

# =====================================================================
# MODULE 1: DEDICATED AUDIO / VIDEO TRANSCRIBER (HASSLE-FREE MOBILE UPLOAD)
# =====================================================================
with mod_transcribe:
    st.subheader("🎙️ ఆడియో / వీడియో ఫైల్ లేదా మైక్ ద్వారా యథాతథ ట్రాన్స్‌క్రిప్షన్")
    st.caption("మొబైల్ లేదా కంప్యూటర్ నుండి ఏ ఆడియో/వీడియో ఫైల్ అయినా అప్‌లోడ్ చేయండి. ఉన్నదున్నట్లు తెలుగు టెక్స్ట్‌గా మారుస్తుంది.")

    # Top-level un-nested uploader so mobile browsers never drop the file stream
    uploaded_media = st.file_uploader(
        "📁 ఆడియో లేదా వీడియో ఫైల్ ఎంచుకోండి (.mp3, .m4a, .wav, .ogg, .mp4, .mov):",
        accept_multiple_files=False,
        key="dedicated_top_media_uploader"
    )

    st.markdown("**లేదా నేరుగా మైక్ ద్వారా మాట్లాడండి:**")
    recorded_mic = st.audio_input("🎤 వాయిస్ రికార్డ్ చేయండి (Mic)", key="dedicated_mic_recorder")

    if st.button("⚡ ఆడియోను టెక్స్ట్‌గా మార్చండి (Transcribe Audio Now)", type="primary", use_container_width=True):
        target_part = None

        if uploaded_media is not None:
            file_bytes = uploaded_media.getvalue()
            f_name = uploaded_media.name
            fn_low = f_name.lower()

            if fn_low.endswith((".m4a", ".aac")) or "m4a" in (uploaded_media.type or "").lower():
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
                clean_mime = uploaded_media.type or "audio/mp4"

            if len(file_bytes) > 20 * 1024 * 1024:
                file_ext = os.path.splitext(f_name)[1] or ".mp4"
                with tempfile.NamedTemporaryFile(delete=False, suffix=file_ext) as tmp:
                    tmp.write(file_bytes)
                    tmp_path = tmp.name
                with st.spinner(f"పెద్ద ఫైల్ ({f_name}) అప్‌లోడ్ అవుతోంది..."):
                    try:
                        c = genai.Client(api_key=active_keys[0])
                        up_ref = c.files.upload(file=tmp_path)
                        if "video" in clean_mime:
                            while up_ref.state.name == "PROCESSING":
                                time.sleep(2)
                                up_ref = c.files.get(name=up_ref.name)
                        target_part = up_ref
                    finally:
                        if os.path.exists(tmp_path):
                            os.remove(tmp_path)
            else:
                target_part = types.Part.from_bytes(data=file_bytes, mime_type=clean_mime)

        elif recorded_mic is not None:
            mic_bytes = recorded_mic.getvalue()
            target_part = types.Part.from_bytes(data=mic_bytes, mime_type="audio/wav")

        if target_part is None:
            st.error("⚠️ దయచేసి ముందుగా ఆడియో/వీడియో ఫైల్ ఎంచుకోండి లేదా మైక్‌లో రికార్డ్ చేయండి.")
        else:
            with st.spinner("🎙️ ఆడియోను ఉన్నదున్నట్లు తెలుగులోకి ట్రాన్స్‌క్రైబ్ చేస్తోంది..."):
                try:
                    transcript = generate_ai_response(
                        active_keys,
                        [target_part, "ఈ ఆడియో/వీడియోలో మాట్లాడిన విషయాన్ని మార్పులు లేకుండా ఉన్నదున్నట్లు (word-for-word) తెలుగులో ట్రాన్స్‌క్రైబ్ చేయండి."],
                        TRANSCRIPTION_SYSTEM_INSTRUCTION,
                        temperature=0.0
                    )
                    st.session_state["transcribed_result"] = transcript
                    st.success("✅ ట్రాన్స్‌క్రిప్షన్ పూర్తయింది!")
                except Exception as e:
                    st.error(f"ట్రాన్స్‌క్రిప్షన్ లోపం: {str(e)}")

    # Display Transcript & Direct Transfer Button to Module 2
    if st.session_state.get("transcribed_result"):
        st.divider()
        st.markdown("#### 📝 యథాతథ ట్రాన్స్‌క్రిప్ట్ (Verbatim Transcript — ఎడిట్ చేసుకోవచ్చు):")
        edited_transcript = st.text_area(
            "ట్రాన్స్‌క్రైబ్ అయిన టెక్స్ట్:",
            value=st.session_state["transcribed_result"],
            height=220,
            key="editable_transcript_box"
        )
        
        col_tr1, col_tr2 = st.columns(2)
        with col_tr1:
            render_copy_button(edited_transcript, "📋 ట్రాన్స్‌క్రిప్ట్ కాపీ చేయండి", "btn_copy_tr")
        with col_tr2:
            if st.button("➡️ ఈ టెక్స్ట్‌ను ప్రెస్ నోట్ మాడ్యూల్‌లోకి పంపండి (Use for Press Note)", type="primary", use_container_width=True):
                st.session_state["shared_press_notes_input"] = edited_transcript
                st.success("✅ టెక్స్ట్ ప్రెస్ నోట్ బాక్స్‌లోకి పంపబడింది! పైన ఉన్న '📰 మాడ్యూల్ 2: పత్రికా ప్రకటన తయారీ' ట్యాబ్‌పై క్లిక్ చేయండి.")

# =====================================================================
# MODULE 2: UNIVERSAL PRESS NOTE CREATOR (NO DROPDOWNS, CLEAN & FAST)
# =====================================================================
with mod_pressnote:
    st.subheader("📰 పత్రికా ప్రకటన తయారీ (ఏ వ్యక్తికైనా / ఏ అంశంపైనైనా)")

    # Row 1: Speaker / Organization (Optional - Works for anyone)
    col_s1, col_s2 = st.columns([1.2, 1.3])
    with col_s1:
        issuer_name = st.text_input(
            "👤 ప్రకటనకర్త పేరు / సంస్థ (Speaker / Organization Name):",
            placeholder="ఉదా: జిల్లా కలెక్టర్ / రైతు సంఘం / నాయకుడి పేరు...",
            key="pn_issuer_name"
        )
    with col_s2:
        issuer_desig = st.text_input(
            "🏷️ హోదా / చిరునామా (Designation / Details):",
            placeholder="ఉదా: అధ్యక్షులు / ఖమ్మం జిల్లా...",
            key="pn_issuer_desig"
        )

    # Row 2: Date, Location (English -> Telugu), and Format Length
    col_m1, col_m2, col_m3 = st.columns([1, 1.4, 1.3])
    with col_m1:
        st.markdown("##### 📅 తేదీ (Date):")
        selected_date = st.date_input("తేదీ", value=datetime.date.today(), label_visibility="collapsed")
        formatted_date = selected_date.strftime("%d-%m-%Y")

    with col_m2:
        st.markdown("##### 📍 స్థలం (Location):")
        if "final_loc_key" not in st.session_state:
            st.session_state["final_loc_key"] = "ఖమ్మం"
        loc_eng = st.text_input("ఇంగ్లీష్‌లో స్థలం:", placeholder="e.g. Khammam, Hyderabad...", key="loc_eng_in", label_visibility="collapsed")
        if st.button("🔄 తెలుగులోకి మార్చండి", use_container_width=True):
            if loc_eng.strip():
                st.session_state["final_loc_key"] = google_transliterate_telugu(loc_eng)
                st.rerun()
        final_location = st.text_input("ఫైనల్ స్థలం:", key="final_loc_key", label_visibility="collapsed")

    with col_m3:
        st.markdown("##### 📝 ప్రెస్ నోట్ రకం (Format):")
        press_format = st.radio(
            "రకం:",
            ["📰 సమగ్ర ప్రకటన (Long Print)", "⚡ సంక్షిప్త ప్రకటన (Short Digital)"],
            index=0,
            label_visibility="collapsed"
        )

    st.write("")

    # Main Content Box (Pre-filled if sent from Audio Transcriber, or type directly)
    st.markdown("##### ✍️ సమాచారం / ఆడియో ట్రాన్స్‌క్రిప్ట్ / సిట్యుయేషన్ వివరాలు:")
    press_source_text = st.text_area(
        "ఇక్కడ మీ సమాచారం రాయండి (English, Telugu, or Tanglish) — లేదా ఆడియో ట్రాన్స్‌క్రిప్ట్ ఇక్కడ కనిపిస్తుంది:",
        value=st.session_state.get("shared_press_notes_input", ""),
        height=170,
        key="main_press_input_area",
        placeholder="వివరాలు, ముఖ్యాంశాలు లేదా ఆడియో ట్రాన్స్‌క్రిప్ట్ ఇక్కడ నమోదు చేయండి..."
    )

    extra_instructions = st.text_input(
        "💡 అదనపు సూచనలు / సిట్యుయేషన్ (Optional Instructions — ఉదా: 'రైతుల ఆవేదనను హైలైట్ చేయండి', 'ప్రభుత్వం స్పందించాలని డిమాండ్ చేర్చండి'):",
        placeholder="ఏదైనా ప్రత్యేక సూచన ఉంటే ఇక్కడ రాయండి..."
    )

    if st.button("🚀 పత్రికా ప్రకటన రూపొందించండి (Generate Press Note)", type="primary", use_container_width=True):
        if not press_source_text.strip() and not extra_instructions.strip():
            st.error("⚠️ దయచేసి సమాచారం నమోదు చేయండి లేదా మాడ్యూల్ 1 నుండి ఆడియో ట్రాన్స్‌క్రిప్ట్ పంపండి.")
        else:
            is_short = "Short" in press_format
            chosen_sys = PRESS_NOTE_SHORT_PROMPT if is_short else PRESS_NOTE_LONG_PROMPT
            issuer_info = issuer_name.strip() if issuer_name.strip() else "సంబంధిత ప్రతినిధి / సంస్థ"
            desig_info = f" ({issuer_desig.strip()})" if issuer_desig.strip() else ""

            prompt_payload = (
                f"ప్రకటనకర్త / సంస్థ: {issuer_info}{desig_info}\n"
                f"స్థలం: {final_location}\n"
                f"తేదీ: {formatted_date}\n\n"
                f"--- సమాచారం / ట్రాన్స్‌క్రిప్ట్ ---\n{press_source_text.strip()}\n\n"
                f"--- అదనపు సూచనలు ---\n{extra_instructions.strip()}\n\n"
                "పై సమాచారం ఆధారంగా జర్నలిజం నియమాల ప్రకారం ప్రామాణిక తెలుగు పత్రికా ప్రకటనను రూపొందించండి."
            )

            with st.spinner("⚡ జర్నలిజం శైలిలో పత్రికా ప్రకటన రూపొందుతోంది..."):
                try:
                    generated_note = generate_ai_response(active_keys, [prompt_payload], chosen_sys, temperature=0.25)
                    st.session_state["draft_note"] = generated_note
                    st.session_state["final_note"] = generated_note
                    st.session_state["is_short_selected"] = is_short
                    st.session_state["is_finalized"] = False
                except Exception as e:
                    st.error(f"సర్వర్ లోపం: {str(e)}")

    # Edit & Finalize Section
    if "draft_note" in st.session_state:
        st.divider()
        st.subheader("✏️ ముసాయిదా పరిశీలన & సవరణ (Edit Draft)")
        edited_note = st.text_area(
            "ప్రెస్ నోట్‌ను ఇక్కడ నేరుగా సవరించవచ్చు:",
            value=st.session_state.get("draft_note", ""),
            height=250,
            key="editor_area"
        )

        if st.button("✅ ఖరారు చేయండి — లెటర్‌హెడ్ & ఎగుమతి వీక్షించండి (Finalize)", type="primary", use_container_width=True):
            st.session_state["final_note"] = edited_note
            st.session_state["is_finalized"] = True

    # Final Letterhead Preview & Export
    if st.session_state.get("is_finalized", False):
        final_content = st.session_state.get("final_note", "")
        is_short = st.session_state.get("is_short_selected", False)
        
        lines = [line.strip() for line in final_content.split("\n") if line.strip()]
        headline = lines[0] if lines else "అధికారిక పత్రికా ప్రకటన"
        for l in lines:
            if "శీర్షిక" in l or ":" in l:
                cand = l.split(":")[-1].strip().replace("*", "")
                if len(cand) > 10:
                    headline = cand
                    break

        st.divider()
        st.subheader("📄 అధికారిక లెటర్‌హెడ్ వీక్షణ (Official Letterhead View)")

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
        st.subheader("🌐 సోషల్ మీడియా & TV స్క్రోల్")
        tv_scroll_text = f"BREAKING NEWS: {headline} — {final_location} ({formatted_date})"
        whatsapp_text = f"*{headline}*\n\n{final_content}\n\n_{footer_block}_"
        twitter_text = f"📰 {headline[:210]}\n\n#Telangana #NewsUpdate #PressRelease"

        st1, st2, st3, st4 = st.tabs(["🟢 WhatsApp", "📺 TV Scroll", "🔵 X (Twitter)", "✈️ Telegram"])
        with st1:
            st.text_area("WhatsApp Format:", value=whatsapp_text, height=150)
            render_copy_button(whatsapp_text, "📋 WhatsApp కాపీ", "cp_wa")
            st.link_button("📲 WhatsApp లో షేర్ చేయండి", f"https://api.whatsapp.com/send?text={urllib.parse.quote(whatsapp_text[:1400])}", use_container_width=True)
        with st2:
            st.text_area("TV Channel Ticker / Scroll:", value=tv_scroll_text, height=85)
            render_copy_button(tv_scroll_text, "📋 TV స్క్రోల్ కాపీ", "cp_tv")
        with st3:
            st.text_area("X (Twitter) Post:", value=twitter_text, height=100)
            render_copy_button(twitter_text, "📋 X పోస్ట్ కాపీ", "cp_tw")
            st.link_button("🐦 X లో పోస్ట్ చేయండి", f"https://twitter.com/intent/tweet?text={urllib.parse.quote(twitter_text)}", use_container_width=True)
        with st4:
            st.text_area("Telegram Post:", value=whatsapp_text, height=150)
            render_copy_button(whatsapp_text, "📋 Telegram కాపీ", "cp_tg")
            st.link_button("✈️ Telegram లో షేర్ చేయండి", f"https://t.me/share/url?url=&text={urllib.parse.quote(whatsapp_text[:1400])}", use_container_width=True)

# Footer
st.markdown("---")
dev_footer_img = f'<img src="data:image/jpeg;base64,{dev_image_base64}" style="width: 34px; height: 34px; border-radius: 50%; vertical-align: middle; margin-right: 10px; border: 1.5px solid #7e22ce;">' if dev_image_base64 else '👨‍💻 '
st.markdown(
    f"""
    <div style="text-align: center; color: #374151; font-size: 14px; padding: 14px 0;">
        {dev_footer_img}
        <strong>Designed & Developed by Sumanth Muthamala</strong> &nbsp;|&nbsp; 
        <span style="color: #6b21a8; font-weight: 600;">Telugu Audio Transcription & Journalism Studio</span>
    </div>
    """, 
    unsafe_allow_html=True
)

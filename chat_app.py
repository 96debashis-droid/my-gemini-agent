import base64
import csv
import hmac
import io
import json
import os
import re
import subprocess
import time
import webbrowser
from datetime import datetime
from email.message import EmailMessage
import urllib.parse
import xml.etree.ElementTree as ET
import ezdxf
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import requests
import speech_recognition as sr
import streamlit as st
from docx import Document
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseUpload
from gtts import gTTS
from pypdf import PdfReader
from langchain_core.messages import HumanMessage
from langchain_google_genai import ChatGoogleGenerativeAI
from langchain.agents import create_agent

IS_WINDOWS = os.name == "nt"
pyautogui = None
sync_playwright = None
if IS_WINDOWS:
    try:
        import pyautogui as _pyautogui
        _pyautogui.FAILSAFE = True
        pyautogui = _pyautogui
    except Exception:
        pyautogui = None
    try:
        from playwright.sync_api import sync_playwright as _sync_playwright
        sync_playwright = _sync_playwright
    except Exception:
        sync_playwright = None

st.set_page_config(page_title="DEBA'S AI AGENT", page_icon="✨")

st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(135deg, #0f172a 0%, #1e1b4b 50%, #0f172a 100%);
        color: #f8fafc;
    }
    section[data-testid="stSidebar"] {
        background: #111827;
    }
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] .stMarkdown p,
    section[data-testid="stSidebar"] summary span {
        color: #f8fafc !important;
    }
    div[data-testid="stChatMessage"] {
        background: rgba(30, 41, 59, 0.9) !important;
        border: 1px solid rgba(148, 163, 184, 0.25);
        border-radius: 12px;
        padding: 12px 16px;
    }
    div[data-testid="stChatMessage"] * {
        color: #f8fafc !important;
    }
    div[data-testid="stChatMessage"] a {
        color: #60a5fa !important;
    }
    div[data-testid="stChatMessage"] code {
        background: #0f172a !important;
        color: #38bdf8 !important;
    }
    div[data-testid="stChatInput"] textarea,
    div[data-testid="stChatInput"] input {
        color: #0f172a !important;
        caret-color: #0f172a !important;
    }
    .agent-header {
        background: linear-gradient(90deg, #2563eb, #7c3aed);
        padding: 18px 24px;
        border-radius: 16px;
        margin-bottom: 18px;
        color: white;
    }
    .agent-header h1 { margin: 0; font-size: 28px; }
    .agent-header p { margin: 4px 0 0 0; opacity: 0.9; font-size: 14px; }
    </style>
    """,
    unsafe_allow_html=True,
)
st.html(
    """
    <div class="agent-header">
        <h1>✨ DEBA'S AI AGENT</h1>
        <p>Personal AI Assistant • Drive • Gmail • Documents • Automation</p>
    </div>
    """
)

def get_secret(key: str, default: str = "") -> str:
    try:
        return st.secrets[key]
    except Exception:
        return os.environ.get(key, default)

app_password = get_secret("APP_PASSWORD")
if app_password and not st.session_state.get("authenticated", False):
    pwd = st.text_input("Enter password to access your AI Agent:", type="password")
    if st.button("Login"):
        if hmac.compare_digest(pwd, app_password):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("Incorrect password. Please try again.")
    st.stop()

api_key = get_secret("GOOGLE_API_KEY")
if not api_key:
    st.error("GOOGLE_API_KEY is missing. Add it in Streamlit Secrets.")
    st.stop()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DESKTOP_DIR = os.path.join(os.path.expanduser("~"), "Desktop")
if not os.path.exists(DESKTOP_DIR):
    for _cand in [
        os.path.join(os.path.expanduser("~"), "OneDrive", "Desktop"),
        os.path.join(os.environ.get("OneDrive", ""), "Desktop"),
    ]:
        if _cand and os.path.exists(_cand):
            DESKTOP_DIR = _cand
            break

TOKEN_PATH = os.path.join(BASE_DIR, "token.json")
CRED_PATH = os.path.join(BASE_DIR, "credentials.json")
if not os.path.exists(CRED_PATH) and os.path.exists(CRED_PATH + ".json"):
    CRED_PATH = CRED_PATH + ".json"

SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/gmail.modify",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/gmail.modify",
    "https://www.googleapis.com/auth/calendar",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/gmail.modify",
    "https://www.googleapis.com/auth/calendar",
    "https://www.googleapis.com/auth/forms.body",
    "https://www.googleapis.com/auth/forms.responses.readonly",
]

def get_google_creds(account: str = "main"):
    acct = "second" if account.strip().lower() in ("second", "2", "work", "other", "account2") else "main"
    token_file = os.path.join(BASE_DIR, "token_second.json") if acct == "second" else TOKEN_PATH
    secret_key = "GOOGLE_DRIVE_TOKEN_SECOND" if acct == "second" else "GOOGLE_DRIVE_TOKEN"

    creds = None
    token_secret = get_secret(secret_key)
    if token_secret:
        creds = Credentials.from_authorized_user_info(json.loads(token_secret), SCOPES)
    elif os.path.exists(token_file):
        creds = Credentials.from_authorized_user_file(token_file, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        elif os.path.exists(CRED_PATH):
            flow = InstalledAppFlow.from_client_secrets_file(CRED_PATH, SCOPES)
            creds = flow.run_local_server(port=0)
            with open(token_file, "w") as token:
                token.write(creds.to_json())
        else:
            raise RuntimeError(f"{secret_key} is not configured in Secrets.")
    return creds

def get_drive_service(account: str = "main"):
    return build("drive", "v3", credentials=get_google_creds(account))

def get_gmail_service(account: str = "main"):
    return build("gmail", "v1", credentials=get_google_creds(account))
def get_calendar_service(account: str = "main"):
    return build("calendar", "v3", credentials=get_google_creds(account))
def get_forms_service(account: str = "main"):
    return build("forms", "v1", credentials=get_google_creds(account))

def find_drive_item(service, name: str, only_folder: bool = False):
    safe = name.replace("'", "\\'")
    folder_filter = " and mimeType = 'application/vnd.google-apps.folder'" if only_folder else ""
    for op in ("=", "contains"):
        q = f"name {op} '{safe}' and trashed = false{folder_filter}"
        res = service.files().list(q=q, pageSize=5, fields="files(id, name, mimeType, parents, webViewLink)").execute()
        files = res.get("files", [])
        if files:
            return files[0]
    return None
    safe = name.replace("'", "\\'")
    folder_filter = " and mimeType = 'application/vnd.google-apps.folder'" if only_folder else ""
    for op in ("=", "contains"):
        q = f"name {op} '{safe}' and trashed = false{folder_filter}"
        res = service.files().list(q=q, pageSize=5, fields="files(id, name, parents, webViewLink)").execute()
        files = res.get("files", [])
        if files:
            return files[0]
    return None

def style_worksheet(ws, merge_ranges: str = "", bold_rows: str = "1,2,3,4,5", add_borders: bool = True):
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold_set = {int(x.strip()) for x in bold_rows.split(",") if x.strip().isdigit()}

    for r_idx, row in enumerate(ws.iter_rows(), start=1):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            if add_borders and (cell.value is not None or r_idx in bold_set):
                cell.border = border
            if r_idx in bold_set:
                cell.font = Font(bold=True)

    if merge_ranges:
        for rng in merge_ranges.split(","):
            rng = rng.strip()
            if ":" in rng:
                ws.merge_cells(rng)
                top_left = rng.split(":")[0]
                ws[top_left].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.coordinate in ws.merged_cells:
                continue
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 10), 45)

_memory_cache = None

def load_memories() -> list[str]:
    global _memory_cache
    if _memory_cache is not None:
        return list(_memory_cache)
    if not os.path.exists(TOKEN_PATH) and not get_secret("GOOGLE_DRIVE_TOKEN"):
        return []
    try:
        service = get_drive_service("main")
        item = find_drive_item(service, "agent_memory.json")
        if item:
            data = service.files().get_media(fileId=item["id"]).execute()
            _memory_cache = json.loads(data.decode("utf-8"))
            return list(_memory_cache)
    except Exception:
        pass
    _memory_cache = []
    return []

def write_memories(memories: list[str]):
    global _memory_cache
    _memory_cache = list(memories)
    service = get_drive_service("main")
    item = find_drive_item(service, "agent_memory.json")
    media = MediaIoBaseUpload(
        io.BytesIO(json.dumps(memories, indent=2).encode("utf-8")),
        mimetype="application/json",
        resumable=True,
    )
    if item:
        service.files().update(fileId=item["id"], media_body=media).execute()
    else:
        service.files().create(body={"name": "agent_memory.json"}, media_body=media).execute()

def extract_text(name: str, raw_bytes: bytes) -> str:
    lower = name.lower()
    if lower.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(raw_bytes))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    elif lower.endswith(".docx"):
        doc = Document(io.BytesIO(raw_bytes))
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    elif lower.endswith(".xlsx"):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        out = []
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            out.append(f"[Sheet: {sheet}]")
            for row in ws.iter_rows(values_only=True):
                if any(cell is not None for cell in row):
                    out.append(" | ".join("" if c is None else str(c) for c in row))
        return "\n".join(out)
    elif lower.endswith(".kml"):
        root = ET.fromstring(raw_bytes)
        out = []
        for pm in root.iter():
            if pm.tag.endswith("Placemark"):
                pname, desc, coords = "", "", ""
                for child in pm.iter():
                    if child.tag.endswith("name") and child.text:
                        pname = child.text.strip()
                    elif child.tag.endswith("description") and child.text:
                        desc = child.text.strip()
                    elif child.tag.endswith("coordinates") and child.text:
                        coords = child.text.strip()
                out.append(f"Placemark: {pname} | Description: {desc} | Coordinates: {coords}")
        return "\n".join(out) if out else ET.tostring(root, encoding="unicode")[:20000]
    elif lower.endswith(".dxf"):
        text_stream = io.StringIO(raw_bytes.decode("utf-8", errors="ignore"))
        doc = ezdxf.read(text_stream)
        msp = doc.modelspace()
        layers = sorted({e.dxf.layer for e in msp if hasattr(e.dxf, "layer")})
        texts = [
            f"[{e.dxf.layer}] {e.plain_text() if e.dxftype() == 'MTEXT' else e.dxf.text}"
            for e in msp if e.dxftype() in ("TEXT", "MTEXT")
        ]
        return f"Layers: {', '.join(layers)}\nTotal entities: {len(msp)}\nText labels:\n" + "\n".join(texts[:200])
    elif lower.endswith(".dwg"):
        version = raw_bytes[:6].decode("ascii", errors="ignore")
        strings = [s.decode("ascii", errors="ignore") for s in re.findall(rb"[ -~]{4,}", raw_bytes)]
        return f"DWG Header Version: {version}\nReadable text strings:\n" + "\n".join(strings[:200])
    elif lower.endswith((".jpg", ".jpeg", ".png")):
        return f"[Image file uploaded: {name}. Call inspect_uploaded_image to view and read it.]"
    else:
        return raw_bytes.decode("utf-8", errors="ignore")

def speech_to_text(audio_bytes: bytes) -> str:
    recognizer = sr.Recognizer()
    with sr.AudioFile(io.BytesIO(audio_bytes)) as source:
        audio_data = recognizer.record(source)
    return recognizer.recognize_google(audio_data)

def text_to_speech(text: str) -> io.BytesIO:
    tts = gTTS(text=text[:1500], lang="en")
    fp = io.BytesIO()
    tts.write_to_fp(fp)
    fp.seek(0)
    return fp

saved_memories = load_memories()

with st.sidebar:
    st.header("📂 Upload Documents")
    uploaded_files = st.file_uploader(
        "Choose PDF, Word, Excel, KML, DWG/DXF, Image, Text, or CSV files",
        type=["pdf", "docx", "xlsx", "kml", "dwg", "dxf", "txt", "csv", "jpg", "jpeg", "png"],
        accept_multiple_files=True,
    )
    if uploaded_files:
        docs, raw_files = {}, {}
        for f in uploaded_files:
            raw_bytes = f.getvalue()
            raw_files[f.name] = raw_bytes
            try:
                docs[f.name] = extract_text(f.name, raw_bytes)
            except Exception as e:
                docs[f.name] = f"Could not read file: {e}"
        st.session_state.docs = docs
        st.session_state.raw_files = raw_files
        st.success(f"Loaded {len(docs)} file(s): " + ", ".join(docs.keys()))
    else:
        st.session_state.docs = {}
        st.session_state.raw_files = {}

    with st.expander(f"🧠 Saved Memories ({len(saved_memories)})"):
        if saved_memories:
            for m in saved_memories:
                st.write(f"• {m}")
        else:
            st.caption("No saved memories yet. Tell me 'Remember that...'")

    st.header("⚙️ Controls")
    voice_reply = st.toggle("🔊 Speak AI replies aloud", value=True)
    allow_desktop = st.toggle("🖥️ Allow Desktop & Browser Control", value=True) if IS_WINDOWS else False
    if st.button("Clear Chat"):
        st.session_state.messages = []
        st.rerun()
    if app_password and st.button("🔒 Lock App"):
        st.session_state["authenticated"] = False
        st.rerun()

current_docs = dict(st.session_state.get("docs", {}))
current_raw_files = dict(st.session_state.get("raw_files", {}))
loaded_names = ", ".join(current_docs.keys()) if current_docs else "None"
desktop_enabled = bool(allow_desktop)
memory_text = "\n".join(f"- {m}" for m in saved_memories) if saved_memories else "None yet."

model = ChatGoogleGenerativeAI(model="gemini-3.5-flash-lite", api_key=api_key)

def save_memory(fact: str) -> str:
    """Save an important fact, preference, or detail to permanent Google Drive memory."""
    try:
        memories = load_memories()
        if fact not in memories:
            memories.append(fact)
            write_memories(memories)
        return f"Saved to permanent memory: '{fact}'"
    except Exception as e:
        return f"Could not save memory: {e}"

def forget_memory(keyword: str) -> str:
    """Remove any saved memory containing the given keyword from permanent memory."""
    try:
        memories = load_memories()
        updated = [m for m in memories if keyword.lower() not in m.lower()]
        if len(updated) == len(memories):
            return f"No saved memory matched '{keyword}'."
        write_memories(updated)
        return f"Removed {len(memories) - len(updated)} memory item(s) matching '{keyword}'."
    except Exception as e:
        return f"Could not update memory: {e}"
def prepare_call_list_from_excel(excel_filename: str) -> str:
    """Read an uploaded Excel (.xlsx) file (Columns: Name, Phone, Message) and create free clickable Call, SMS, and WhatsApp links for each person using your real number."""
    matched = next((n for n in current_raw_files if excel_filename.lower() in n.lower() and n.lower().endswith(".xlsx")), None)
    if not matched:
        return f"Uploaded Excel file '{excel_filename}' not found in sidebar."
    try:
        wb = openpyxl.load_workbook(io.BytesIO(current_raw_files[matched]), data_only=True)
        ws = wb.active
        lines = []
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx == 1 or not row or len(row) < 2:
                continue
            name = str(row[0] or f"Contact {idx-1}").strip()
            phone = re.sub(r"[^\d+]", "", str(row[1] or ""))
            msg = str(row[2] or "").strip() if len(row) > 2 else ""
            if not phone:
                continue
            if not phone.startswith("+"):
                phone = "+91" + phone[-10:]
            wa_num = phone.lstrip("+")
            encoded = urllib.parse.quote(f"Hello {name}, {msg}" if msg else f"Hello {name}")
            lines.append(
                f"**{idx-1}. {name}** ({phone})  \n"
                f"Say: _{msg or 'No script'}_  \n"
                f"[📞 Call](tel:{phone}) | [💬 SMS](sms:{phone}?body={encoded}) | [🟢 WhatsApp](https://wa.me/{wa_num}?text={encoded})"
            )
        return "\n\n".join(lines) if lines else "No contacts found. Use Row 1 as headers and Columns A, B, C as Name, Phone, Message."
    except Exception as e:
        return f"Excel read error: {e}"
def make_phone_call(phone_number: str, contact_name: str = "") -> str:
    """Create a clickable link to start a phone call to the given phone number (include country code like +91)."""
    clean = re.sub(r"[^\d+]", "", phone_number)
    label = f"{contact_name} ({clean})" if contact_name else clean
    return f"Tap to call: [📞 Call {label}](tel:{clean})"

def send_sms(phone_number: str, message: str, contact_name: str = "") -> str:
    """Create a clickable link to send an SMS text message with the body pre-filled."""
    clean = re.sub(r"[^\d+]", "", phone_number)
    encoded_msg = urllib.parse.quote(message)
    label = f"{contact_name} ({clean})" if contact_name else clean
    return f"Tap to send SMS: [💬 Send SMS to {label}](sms:{clean}?body={encoded_msg})"

def get_weather(city: str) -> str:
    """Get real live weather for a given city."""
    try:
        return requests.get(f"https://wttr.in/{city}?format=3", timeout=10).text.strip()
    except Exception as e:
        return f"Could not fetch weather: {e}"

def get_current_time() -> str:
    """Get the current local date and time."""
    return datetime.now().strftime("%A, %B %d, %Y at %I:%M %p")

def web_search(query: str) -> str:
    """Search Google News for current news, events, or recent information."""
    try:
        encoded = urllib.parse.quote(query)
        url = f"https://news.google.com/rss/search?q={encoded}&hl=en-IN&gl=IN&ceid=IN:en"
        response = requests.get(url, timeout=10)
        root = ET.fromstring(response.content)
        items = root.findall(".//item")[:5]
        if not items:
            return "No news results found."
        return "\n".join(f"- {i.findtext('title', '')} ({i.findtext('pubDate', '')})" for i in items)
    except Exception as e:
        return f"Web search error: {e}"

def read_uploaded_documents() -> str:
    """Read the text content of all uploaded documents."""
    if not current_docs:
        return "No documents have been uploaded yet. Ask the user to upload files in the sidebar."
    return "\n\n".join(f"=== Document: {n} ===\n{c[:20000]}" for n, c in current_docs.items())[:60000]

def read_emails(query: str = "in:inbox", max_results: int = 5, account: str = "main") -> str:
    """Read recent emails from Gmail ('main' or 'second' account) matching a Gmail search query like 'is:unread' or 'in:inbox'."""
    try:
        service = get_gmail_service(account)
        res = service.users().messages().list(userId="me", q=query, maxResults=max_results).execute()
        msgs = res.get("messages", [])
        if not msgs:
            return f"No emails found matching '{query}' in {account} account."
        out = []
        for m in msgs:
            detail = service.users().messages().get(userId="me", id=m["id"], format="metadata", metadataHeaders=["Subject", "From", "Date"]).execute()
            headers = {h["name"]: h["value"] for h in detail.get("payload", {}).get("headers", [])}
            out.append(
                f"ID: {m['id']}\nFrom: {headers.get('From', '')}\nDate: {headers.get('Date', '')}\n"
                f"Subject: {headers.get('Subject', '')}\nSnippet: {detail.get('snippet', '')}"
            )
        return "\n---\n".join(out)
    except Exception as e:
        return f"Gmail read error: {e}"
def inspect_uploaded_image(image_name: str = "", question: str = "Describe this site photo or image in detail and extract all visible text, numbers, or tables.") -> str:
    """View and analyze an uploaded image/photo (.jpg, .jpeg, .png) from the sidebar, or read text/numbers from a scanned bill or note."""
    img_names = [n for n in current_raw_files if n.lower().endswith((".jpg", ".jpeg", ".png"))]
    if not img_names:
        return "No image files have been uploaded in the sidebar yet."
    target = next((n for n in img_names if image_name.lower() in n.lower()), img_names[0]) if image_name else img_names[0]
    ext = "png" if target.lower().endswith(".png") else "jpeg"
    b64 = base64.b64encode(current_raw_files[target]).decode("utf-8")
    msg = HumanMessage(
        content=[
            {"type": "text", "text": f"Image filename: {target}\nQuestion: {question}"},
            {"type": "image_url", "image_url": {"url": f"data:image/{ext};base64,{b64}"}},
        ]
    )
    return model.invoke([msg]).text.strip()
_edited_image_result = None

def edit_uploaded_image(
    image_name: str = "",
    rotate_degrees: int = 0,
    brightness: float = 1.0,
    grayscale: bool = False,
    max_width: int = 0,
    stamp_text: str = "",
) -> str:
    """Edit an uploaded image (.jpg/.png): rotate, adjust brightness (e.g. 1.3), make black-and-white (grayscale=True), resize (max_width), or add a text stamp at the bottom."""
    global _edited_image_result
    from PIL import Image, ImageDraw, ImageEnhance, ImageFont

    img_names = [n for n in current_raw_files if n.lower().endswith((".jpg", ".jpeg", ".png"))]
    if not img_names:
        return "No image files have been uploaded in the sidebar yet."
    target = next((n for n in img_names if image_name.lower() in n.lower()), img_names[0]) if image_name else img_names[0]

    try:
        img = Image.open(io.BytesIO(current_raw_files[target])).convert("RGB")
        if rotate_degrees:
            img = img.rotate(-rotate_degrees, expand=True)
        if brightness != 1.0:
            img = ImageEnhance.Brightness(img).enhance(brightness)
        if grayscale:
            img = img.convert("L").convert("RGB")
        if max_width and max_width > 0 and img.width > max_width:
            new_h = int(img.height * (max_width / img.width))
            img = img.resize((max_width, new_h))
        if stamp_text:
            draw = ImageDraw.Draw(img)
            font = ImageFont.load_default()
            pad = 12
            box_h = 34
            draw.rectangle([(0, img.height - box_h), (img.width, img.height)], fill=(0, 0, 0))
            draw.text((pad, img.height - box_h + 10), stamp_text, fill=(255, 255, 255), font=font)

        out = io.BytesIO()
        img.save(out, format="PNG")
        out_name = f"edited_{os.path.splitext(target)[0]}.png"
        _edited_image_result = (out_name, out.getvalue())
        return f"Edited '{target}' and prepared '{out_name}' for preview and download below."
    except Exception as e:
        return f"Image edit error: {e}"
_download_file_result = None

def create_downloadable_excel(
    filename: str,
    rows_csv: str,
    merge_ranges: str = "",
    bold_rows: str = "1,2,3,4,5",
    add_borders: bool = True,
) -> str:
    """Create a formatted Excel (.xlsx) file with borders, merged cells, and bold headers for the user to download in chat."""
    global _download_file_result
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        for row in csv.reader(io.StringIO(rows_csv)):
            parsed = []
            for val in row:
                v = val.strip()
                if v.startswith("="):
                    parsed.append(v)
                else:
                    try:
                        parsed.append(int(v) if v.isdigit() else float(v))
                    except Exception:
                        parsed.append(val)
            ws.append(parsed)

        style_worksheet(ws, merge_ranges=merge_ranges, bold_rows=bold_rows, add_borders=add_borders)
        buf = io.BytesIO()
        wb.save(buf)
        out_name = filename if filename.lower().endswith(".xlsx") else f"{filename}.xlsx"
        _download_file_result = (
            out_name,
            buf.getvalue(),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        return f"Created '{out_name}'. Use the Download button below to save it."
    except Exception as e:
        return f"Downloadable Excel error: {e}"

def create_downloadable_word(filename: str, title: str, content_text: str) -> str:
    """Create a Word (.docx) document for the user to download directly in chat."""
    global _download_file_result
    try:
        doc = Document()
        if title:
            doc.add_heading(title, level=1)
        for line in content_text.splitlines():
            doc.add_paragraph(line)
        buf = io.BytesIO()
        doc.save(buf)
        out_name = filename if filename.lower().endswith(".docx") else f"{filename}.docx"
        _download_file_result = (
            out_name,
            buf.getvalue(),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        return f"Created '{out_name}'. Use the Download button below to save it."
    except Exception as e:
        return f"Downloadable Word error: {e}"
def create_downloadable_word(
    filename: str,
    title: str,
    content_text: str,
    header_text: str = "",
    footer_text: str = "",
    table_csv: str = "",
    signature_text: str = "",
) -> str:
    """Create a formatted Word (.docx) letter or report with optional header/letterhead, footer, bordered table (table_csv), and signature block."""
    global _download_file_result
    try:
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt

        doc = Document()
        style = doc.styles["Normal"]
        style.font.name = "Calibri"
        style.font.size = Pt(11)

        section = doc.sections[0]
        if header_text:
            hp = section.header.paragraphs[0]
            hp.text = header_text
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if hp.runs:
                hp.runs[0].bold = True
                hp.runs[0].font.size = Pt(12)

        if footer_text:
            fp = section.footer.paragraphs[0]
            fp.text = footer_text
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if fp.runs:
                fp.runs[0].font.size = Pt(9)

        if title:
            h = doc.add_heading(title, level=1)
            h.alignment = WD_ALIGN_PARAGRAPH.CENTER

        for line in content_text.splitlines():
            p = doc.add_paragraph(line)
            if line.strip().lower().startswith(("subject:", "sub:", "ref:", "memo no")):
                for run in p.runs:
                    run.bold = True

        if table_csv.strip():
            rows = [r for r in csv.reader(io.StringIO(table_csv)) if any(c.strip() for c in r)]
            if rows:
                cols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=cols)
                table.style = "Table Grid"
                for r_i, r_data in enumerate(rows):
                    for c_i in range(cols):
                        cell = table.cell(r_i, c_i)
                        cell.text = r_data[c_i].strip() if c_i < len(r_data) else ""
                        if r_i == 0 and cell.paragraphs and cell.paragraphs[0].runs:
                            cell.paragraphs[0].runs[0].bold = True

        if signature_text:
            doc.add_paragraph("")
            sig = doc.add_paragraph(signature_text)
            sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for run in sig.runs:
                run.bold = True

        buf = io.BytesIO()
        doc.save(buf)
        out_name = filename if filename.lower().endswith(".docx") else f"{filename}.docx"
        _download_file_result = (
            out_name,
            buf.getvalue(),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        return f"Created formatted Word document '{out_name}'. Use the Download button below to save it."
    except Exception as e:
        return f"Downloadable Word error: {e}"

def create_downloadable_pdf(filename: str, title: str, content_text: str) -> str:
    """Create a PDF (.pdf) report or document for the user to download directly in chat."""
    global _download_file_result
    try:
        from fpdf import FPDF
        pdf = FPDF()
        pdf.add_page()
        pdf.set_auto_page_break(auto=True, margin=15)
        if title:
            pdf.set_font("Helvetica", "B", 15)
            safe_title = title.encode("latin-1", "replace").decode("latin-1")
            pdf.multi_cell(0, 10, safe_title)
            pdf.ln(3)
        pdf.set_font("Helvetica", size=11)
        safe_body = content_text.replace("₹", "Rs. ").encode("latin-1", "replace").decode("latin-1")
        pdf.multi_cell(0, 7, safe_body)
        out_name = filename if filename.lower().endswith(".pdf") else f"{filename}.pdf"
        _download_file_result = (out_name, bytes(pdf.output()), "application/pdf")
        return f"Created '{out_name}'. Use the Download button below to save it."
    except Exception as e:
        return f"Downloadable PDF error: {e}"
def list_arduino_ports() -> str:
    """List connected USB COM ports and Arduino boards on Windows."""
    if not IS_WINDOWS:
        return "USB port detection only works when running locally on Windows."
    try:
        import shutil
        cli = shutil.which("arduino-cli")
        if cli:
            res = subprocess.run([cli, "board", "list"], capture_output=True, text=True, timeout=15)
            return res.stdout.strip() or "No boards found."
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", "[System.IO.Ports.SerialPort]::getportnames()"],
            capture_output=True, text=True, timeout=10,
        )
        ports = res.stdout.strip()
        return f"Connected COM ports:\n{ports}" if ports else "No USB COM ports detected."
    except Exception as e:
        return f"Port check error: {e}"

def create_arduino_sketch(
    project_name: str,
    ino_code: str,
    upload_to_board: bool = False,
    com_port: str = "",
    board_fqbn: str = "arduino:avr:uno",
) -> str:
    """Create an Arduino (.ino) sketch file for download in chat (and save to Desktop on Windows). If upload_to_board=True on Windows, compile and upload it to a USB-connected Arduino."""
    global _download_file_result
    import shutil

    clean_name = re.sub(r"[^a-zA-Z0-9_]", "_", project_name).strip("_") or "arduino_project"
    out_name = f"{clean_name}.ino"
    _download_file_result = (out_name, ino_code.encode("utf-8"), "text/plain")

    if not IS_WINDOWS:
        return f"Created '{out_name}'. Use the Download button below to save it."

    proj_dir = os.path.join(DESKTOP_DIR, "ArduinoProjects", clean_name)
    os.makedirs(proj_dir, exist_ok=True)
    ino_path = os.path.join(proj_dir, out_name)
    with open(ino_path, "w", encoding="utf-8") as f:
        f.write(ino_code)

    if not upload_to_board:
        return f"Saved Arduino sketch to '{ino_path}' and prepared '{out_name}' for download below."

    cli = shutil.which("arduino-cli")
    if not cli:
        return (
            f"Saved sketch to '{ino_path}', but 'arduino-cli' is not installed for direct USB upload. "
            "Run 'winget install ArduinoSA.CLI' in Command Prompt, or open the .ino file in Arduino IDE."
        )
    if not com_port:
        return f"Saved sketch to '{ino_path}'. Please check list_arduino_ports and specify the COM port (like COM3)."

    try:
        comp = subprocess.run([cli, "compile", "--fqbn", board_fqbn, proj_dir], capture_output=True, text=True, timeout=60)
        if comp.returncode != 0:
            return f"Compile error:\n{comp.stderr or comp.stdout}"
        up = subprocess.run([cli, "upload", "-p", com_port, "--fqbn", board_fqbn, proj_dir], capture_output=True, text=True, timeout=60)
        if up.returncode != 0:
            return f"Upload error:\n{up.stderr or up.stdout}"
        return f"Compiled and uploaded '{out_name}' to {board_fqbn} on {com_port}!"
    except Exception as e:
        return f"Arduino upload error: {e}"
def ai_edit_image(instruction: str, image_names: str = "") -> str:
    """Use AI image editing to change clothes, replace backgrounds, or combine/insert one uploaded image into another."""
    global _edited_image_result
    from google import genai
    from google.genai import types
    from PIL import Image

    img_names = [n for n in current_raw_files if n.lower().endswith((".jpg", ".jpeg", ".png"))]
    if not img_names:
        return "No image files have been uploaded in the sidebar yet."

    selected = []
    if image_names:
        for req in image_names.split(","):
            m = next((n for n in img_names if req.strip().lower() in n.lower()), None)
            if m and m not in selected:
                selected.append(m)
    if not selected:
        selected = img_names

    try:
        client = genai.Client(api_key=api_key)
        contents = [instruction] + [Image.open(io.BytesIO(current_raw_files[n])) for n in selected]
        resp = client.models.generate_content(
            model="gemini-3.1-flash-image-preview",
            contents=contents,
            config=types.GenerateContentConfig(response_modalities=["IMAGE", "TEXT"]),
        )
        for part in resp.candidates[0].content.parts:
            if getattr(part, "inline_data", None):
                _edited_image_result = ("ai_edited_image.png", part.inline_data.data)
                return f"AI image edit complete using {', '.join(selected)}! Preview and download below."
        return "The model did not return an edited image."
    except Exception as e:
        return f"AI image edit error (note: Gemini image editing may require Paid Tier billing in Google AI Studio): {e}"

def create_email_draft(to: str, subject: str, body: str, account: str = "main") -> str:
    """Create a Gmail draft in 'main' or 'second' account without sending it."""
    try:
        service = get_gmail_service(account)
        msg = EmailMessage()
        msg.set_content(body)
        msg["To"] = to
        msg["Subject"] = subject
        raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
        draft = service.users().drafts().create(userId="me", body={"message": {"raw": raw}}).execute()
        return f"Created Gmail draft to '{to}' with subject '{subject}' (Draft ID: {draft['id']})."
    except Exception as e:
        return f"Gmail draft error: {e}"

def send_email(to: str, subject: str, body: str, account: str = "main") -> str:
    """Send an email from 'main' or 'second' Gmail account."""
    try:
        service = get_gmail_service(account)
        msg = EmailMessage()
        msg.set_content(body)
        msg["To"] = to
        msg["Subject"] = subject
        raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
        sent = service.users().messages().send(userId="me", body={"raw": raw}).execute()
        return f"Email sent to '{to}'! (Message ID: {sent['id']})"
    except Exception as e:
        return f"Gmail send error: {e}"

def trash_email(message_id: str, account: str = "main") -> str:
    """Move an unwanted email to Gmail Trash using its message ID."""
    try:
        service = get_gmail_service(account)
        service.users().messages().trash(userId="me", id=message_id).execute()
        return f"Moved email {message_id} to Trash."
    except Exception as e:
        return f"Gmail trash error: {e}"
def list_calendar_events(max_results: int = 10, account: str = "main") -> str:
    """List upcoming events and reminders from Google Calendar ('main' or 'second' account)."""
    try:
        service = get_calendar_service(account)
        now = datetime.utcnow().isoformat() + "Z"
        events = (
            service.events()
            .list(calendarId="primary", timeMin=now, maxResults=max_results, singleEvents=True, orderBy="startTime")
            .execute()
            .get("items", [])
        )
        if not events:
            return "No upcoming events found on your Google Calendar."
        lines = []
        for ev in events:
            start = ev["start"].get("dateTime", ev["start"].get("date", ""))
            lines.append(f"- {start}: {ev.get('summary', '(No title)')} ({ev.get('htmlLink', '')})")
        return "\n".join(lines)
    except Exception as e:
        return f"Calendar list error: {e}"

def create_calendar_event(
    title: str,
    start_datetime: str,
    end_datetime: str = "",
    description: str = "",
    account: str = "main",
) -> str:
    """Create a Google Calendar event or deadline reminder. Use 'YYYY-MM-DDTHH:MM:SS+05:30' for timed events or 'YYYY-MM-DD' for all-day deadlines."""
    try:
        service = get_calendar_service(account)
        if len(start_datetime.strip()) == 10:
            start_obj = {"date": start_datetime.strip()}
            end_obj = {"date": end_datetime.strip() or start_datetime.strip()}
        else:
            start_obj = {"dateTime": start_datetime.strip(), "timeZone": "Asia/Kolkata"}
            end_obj = {"dateTime": end_datetime.strip() or start_datetime.strip(), "timeZone": "Asia/Kolkata"}
        event = {"summary": title, "description": description, "start": start_obj, "end": end_obj}
        created = service.events().insert(calendarId="primary", body=event).execute()
        return f"Added '{created.get('summary')}' to Google Calendar! Link: {created.get('htmlLink')}"
    except Exception as e:
        return f"Calendar create error: {e}"
def delete_calendar_event(event_title_or_id: str, account: str = "main") -> str:
    """Delete a Google Calendar event by its title (partial match) or event ID."""
    try:
        service = get_calendar_service(account)
        events = (
            service.events()
            .list(calendarId="primary", q=event_title_or_id, maxResults=5, singleEvents=True)
            .execute()
            .get("items", [])
        )
        if events:
            ev = events[0]
            service.events().delete(calendarId="primary", eventId=ev["id"]).execute()
            return f"Deleted event '{ev.get('summary', ev['id'])}' from Google Calendar."
        service.events().delete(calendarId="primary", eventId=event_title_or_id).execute()
        return f"Deleted event '{event_title_or_id}' from Google Calendar."
    except Exception as e:
        return f"Calendar delete error: {e}"
def read_google_form(form_name_or_url: str, max_responses: int = 20, account: str = "main") -> str:
    """Read questions and submitted responses from a Google Form by its Drive name, Form URL, or Form ID."""
    try:
        form_id = form_name_or_url.strip()
        m = re.search(r"/forms/d/([a-zA-Z0-9_-]+)", form_id)
        if m:
            form_id = m.group(1)
        elif " " in form_id or len(form_id) < 25:
            item = find_drive_item(get_drive_service(account), form_id)
            if not item:
                return f"Could not find Google Form '{form_name_or_url}' in {account} Drive."
            form_id = item["id"]

        fservice = get_forms_service(account)
        form = fservice.forms().get(formId=form_id).execute()
        title = form.get("info", {}).get("title", form_id)

        q_map = {}
        for item in form.get("items", []):
            qid = item.get("questionItem", {}).get("question", {}).get("questionId")
            if qid:
                q_map[qid] = item.get("title", qid)

        responses = fservice.forms().responses().list(formId=form_id).execute().get("responses", [])
        if not responses:
            return f"Form '{title}' has 0 responses yet."

        out = [f"Form: {title} (Total responses: {len(responses)})"]
        for idx, r in enumerate(responses[:max_responses], start=1):
            lines = [f"Response #{idx} ({r.get('lastSubmittedTime', '')}):"]
            for qid, ans in r.get("answers", {}).items():
                vals = [a.get("value", "") for a in ans.get("textAnswers", {}).get("answers", [])]
                lines.append(f"  - {q_map.get(qid, qid)}: {', '.join(vals)}")
            out.append("\n".join(lines))
        return "\n\n".join(out)[:40000]
    except Exception as e:
        return f"Google Forms read error: {e}"
def create_google_form(
    title: str,
    questions: str,
    description: str = "",
    account: str = "main",
) -> str:
    """Create a real Google Form with the given title and questions (separated by commas or new lines), and return its Edit and Share links."""
    try:
        fservice = get_forms_service(account)
        created = fservice.forms().create(body={"info": {"title": title}}).execute()
        form_id = created["formId"]

        q_list = [q.strip() for q in re.split(r"[\n,]+", questions) if q.strip()]
        reqs = []
        if description:
            reqs.append({
                "updateFormInfo": {
                    "info": {"description": description},
                    "updateMask": "description",
                }
            })
        for idx, q_text in enumerate(q_list):
            reqs.append({
                "createItem": {
                    "item": {
                        "title": q_text,
                        "questionItem": {
                            "question": {
                                "required": False,
                                "textQuestion": {"paragraph": False},
                            }
                        },
                    },
                    "location": {"index": idx},
                }
            })

        if reqs:
            fservice.forms().batchUpdate(formId=form_id, body={"requests": reqs}).execute()

        share_url = created.get("responderUri", f"https://docs.google.com/forms/d/{form_id}/viewform")
        edit_url = f"https://docs.google.com/forms/d/{form_id}/edit"
        return f"Created Google Form '{title}'!\n- Share link: {share_url}\n- Edit link: {edit_url}"
    except Exception as e:
        return f"Create Google Form error: {e}"
def analyze_kml_and_maps(kml_filename: str = "", open_in: str = "none") -> str:
    """Extract coordinates from an uploaded .kml file, calculate LineString lengths and Polygon plot areas, return Google Maps links, and optionally open in 'google maps' or 'google earth'."""
    import math

    kml_names = [n for n in current_raw_files if n.lower().endswith(".kml")]
    raw_bytes = None
    target = kml_filename
    if kml_names:
        target = next((n for n in kml_names if kml_filename.lower() in n.lower()), kml_names[0]) if kml_filename else kml_names[0]
        raw_bytes = current_raw_files[target]
    elif IS_WINDOWS and kml_filename and os.path.exists(kml_filename):
        with open(kml_filename, "rb") as f:
            raw_bytes = f.read()
    if not raw_bytes:
        return "No .kml file found. Upload a .kml file in the sidebar first."

    def haversine(lon1, lat1, lon2, lat2):
        r = 6371000.0
        p1, p2 = math.radians(lat1), math.radians(lat2)
        dp, dl = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
        a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
        return 2 * r * math.atan2(math.sqrt(a), math.sqrt(1 - a))

    try:
        root = ET.fromstring(raw_bytes)
        out = [f"KML Analysis for: {target}"]
        first_point = None

        for pm in root.iter():
            if not pm.tag.endswith("Placemark"):
                continue
            pname = "Unnamed"
            for ch in pm:
                if ch.tag.endswith("name") and ch.text:
                    pname = ch.text.strip()

            for geom_tag in ("Point", "LineString", "Polygon"):
                for g in pm.iter():
                    if not g.tag.endswith(geom_tag):
                        continue
                    coord_text = ""
                    for c in g.iter():
                        if c.tag.endswith("coordinates") and c.text:
                            coord_text = c.text.strip()
                            break
                    if not coord_text:
                        continue
                    pts = []
                    for token in coord_text.split():
                        parts = token.split(",")
                        if len(parts) >= 2:
                            pts.append((float(parts[0]), float(parts[1])))
                    if not pts:
                        continue
                    if first_point is None:
                        first_point = pts[0]

                    if geom_tag == "Point":
                        lon, lat = pts[0]
                        out.append(f"- [Point] {pname}: Lat {lat:.6f}, Lon {lon:.6f} — [Open in Google Maps](https://www.google.com/maps?q={lat},{lon})")
                    elif geom_tag == "LineString":
                        length_m = sum(haversine(pts[i][0], pts[i][1], pts[i+1][0], pts[i+1][1]) for i in range(len(pts) - 1))
                        lon, lat = pts[0]
                        out.append(f"- [Path/Line] {pname}: Length = {length_m:.2f} m ({length_m/1000:.3f} km) — [Start in Google Maps](https://www.google.com/maps?q={lat},{lon})")
                    elif geom_tag == "Polygon":
                        perim_m = sum(haversine(pts[i][0], pts[i][1], pts[(i+1) % len(pts)][0], pts[(i+1) % len(pts)][1]) for i in range(len(pts)))
                        lat0 = sum(p[1] for p in pts) / len(pts)
                        lon0 = sum(p[0] for p in pts) / len(pts)
                        mx = 111412.84 * math.cos(math.radians(lat0))
                        my = 111132.92
                        xy = [(p[0] * mx, p[1] * my) for p in pts]
                        area_sqm = 0.5 * abs(sum(xy[i][0] * xy[(i+1) % len(xy)][1] - xy[(i+1) % len(xy)][0] * xy[i][1] for i in range(len(xy))))
                        area_sqft = area_sqm * 10.7639104
                        acres = area_sqm / 4046.8564
                        out.append(
                            f"- [Plot/Polygon] {pname}: Area = {area_sqm:.2f} sq.m ({area_sqft:.2f} sq.ft | {acres:.4f} acres), "
                            f"Perimeter = {perim_m:.2f} m — [Center in Google Maps](https://www.google.com/maps?q={lat0},{lon0})"
                        )

        if IS_WINDOWS and desktop_enabled:
            if "map" in open_in.lower() and first_point:
                webbrowser.open(f"https://www.google.com/maps?q={first_point[1]},{first_point[0]}")
                out.append("\nOpened the location in Google Maps.")
            elif "earth" in open_in.lower():
                tmp_kml = os.path.join(DESKTOP_DIR, os.path.basename(target))
                with open(tmp_kml, "wb") as f:
                    f.write(raw_bytes)
                os.startfile(tmp_kml)
                out.append(f"\nOpened '{tmp_kml}' in Google Earth.")

        return "\n".join(out)
    except Exception as e:
        return f"KML analysis error: {e}"

def upload_to_google_drive(file_name_or_path: str, folder_name: str = "", account: str = "main") -> str:
    """Upload a file to Google Drive ('main' or 'second' account), optionally inside a specific folder."""
    try:
        service = get_drive_service(account)
        matched_name = next((n for n in current_raw_files if file_name_or_path.lower() in n.lower()), None)
        if matched_name:
            media = MediaIoBaseUpload(io.BytesIO(current_raw_files[matched_name]), mimetype="application/octet-stream", resumable=True)
            metadata = {"name": matched_name}
        elif IS_WINDOWS and os.path.exists(file_name_or_path):
            media = MediaFileUpload(file_name_or_path, resumable=True)
            metadata = {"name": os.path.basename(file_name_or_path)}
        else:
            return f"File '{file_name_or_path}' not found."
        if folder_name:
            folder = find_drive_item(service, folder_name, only_folder=True)
            if not folder:
                return f"Folder '{folder_name}' not found in {account} Google Drive."
            metadata["parents"] = [folder["id"]]
        uploaded = service.files().create(body=metadata, media_body=media, fields="id, name, webViewLink").execute()
        return f"Uploaded '{uploaded['name']}' to {account} Google Drive! Link: {uploaded.get('webViewLink')}"
    except Exception as e:
        return f"Google Drive upload error: {e}"

def create_google_sheet(
    title: str,
    rows_csv: str,
    folder_name: str = "",
    merge_ranges: str = "",
    bold_rows: str = "1,2,3,4,5",
    add_borders: bool = True,
    account: str = "main",
) -> str:
    """Create a formatted Google Sheet with borders, merged cells, and bold rows in 'main' or 'second' Google Drive."""
    try:
        service = get_drive_service(account)
        wb = openpyxl.Workbook()
        ws = wb.active
        for row in csv.reader(io.StringIO(rows_csv)):
            parsed = []
            for val in row:
                v = val.strip()
                if v.startswith("="):
                    parsed.append(v)
                else:
                    try:
                        parsed.append(int(v) if v.isdigit() else float(v))
                    except Exception:
                        parsed.append(val)
            ws.append(parsed)

        style_worksheet(ws, merge_ranges=merge_ranges, bold_rows=bold_rows, add_borders=add_borders)
        xlsx_buf = io.BytesIO()
        wb.save(xlsx_buf)
        xlsx_buf.seek(0)

        metadata = {"name": title, "mimeType": "application/vnd.google-apps.spreadsheet"}
        if folder_name:
            folder = find_drive_item(service, folder_name, only_folder=True)
            if not folder:
                return f"Folder '{folder_name}' not found in {account} Google Drive."
            metadata["parents"] = [folder["id"]]

        media = MediaIoBaseUpload(
            xlsx_buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            resumable=True,
        )
        sheet = service.files().create(body=metadata, media_body=media, fields="id, name, webViewLink").execute()
        return f"Created formatted Google Sheet '{sheet['name']}' in {account} Drive! Open it here: {sheet.get('webViewLink')}"
    except Exception as e:
        return f"Create Google Sheet error: {e}"

def format_google_sheet(
    sheet_name: str,
    merge_ranges: str = "",
    bold_rows: str = "1,2,3,4,5",
    add_borders: bool = True,
    account: str = "main",
) -> str:
    """Apply borders, merged cells, bold rows, and column widths to an existing Google Sheet."""
    try:
        service = get_drive_service(account)
        item = find_drive_item(service, sheet_name)
        if not item:
            return f"Could not find Google Sheet '{sheet_name}' in {account} Drive."
        raw = service.files().export_media(
            fileId=item["id"],
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ).execute()
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        style_worksheet(wb.active, merge_ranges=merge_ranges, bold_rows=bold_rows, add_borders=add_borders)
        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        media = MediaIoBaseUpload(
            out,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            resumable=True,
        )
        updated = service.files().update(fileId=item["id"], media_body=media, fields="id, name, webViewLink").execute()
        return f"Formatted '{updated['name']}'! Link: {updated.get('webViewLink')}"
    except Exception as e:
        return f"Format Google Sheet error: {e}"

def create_google_doc(title: str, content_text: str, folder_name: str = "", account: str = "main") -> str:
    """Create a real Google Doc in 'main' or 'second' Google Drive from plain text."""
    try:
        service = get_drive_service(account)
        metadata = {"name": title, "mimeType": "application/vnd.google-apps.document"}
        if folder_name:
            folder = find_drive_item(service, folder_name, only_folder=True)
            if not folder:
                return f"Folder '{folder_name}' not found in {account} Google Drive."
            metadata["parents"] = [folder["id"]]
        media = MediaIoBaseUpload(io.BytesIO(content_text.encode("utf-8")), mimetype="text/plain", resumable=True)
        doc = service.files().create(body=metadata, media_body=media, fields="id, name, webViewLink").execute()
        return f"Created Google Doc '{doc['name']}' in {account} Drive! Open it here: {doc.get('webViewLink')}"
    except Exception as e:
        return f"Create Google Doc error: {e}"
def read_google_drive_file(file_name: str, account: str = "main") -> str:
    """Read the contents of an existing Google Sheet, Google Doc, PDF, Word, or Excel file in Google Drive."""
    try:
        service = get_drive_service(account)
        item = find_drive_item(service, file_name)
        if not item:
            return f"Could not find '{file_name}' in {account} Google Drive."
        mime = item.get("mimeType", "")
        if mime == "application/vnd.google-apps.spreadsheet":
            raw = service.files().export_media(
                fileId=item["id"],
                mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ).execute()
            return extract_text(item["name"] + ".xlsx", raw)[:40000]
        elif mime == "application/vnd.google-apps.document":
            raw = service.files().export_media(fileId=item["id"], mimeType="text/plain").execute()
            return raw.decode("utf-8", errors="ignore")[:40000]
        else:
            raw = service.files().get_media(fileId=item["id"]).execute()
            return extract_text(item["name"], raw)[:40000]
    except Exception as e:
        return f"Read Drive file error: {e}"

def update_google_doc(doc_name: str, text_to_add: str, mode: str = "append", account: str = "main") -> str:
    """Update an existing Google Doc in Drive by appending new text (mode='append') or replacing its text (mode='replace')."""
    try:
        service = get_drive_service(account)
        item = find_drive_item(service, doc_name)
        if not item:
            return f"Could not find Google Doc '{doc_name}' in {account} Drive."
        if mode == "append":
            existing = service.files().export_media(fileId=item["id"], mimeType="text/plain").execute().decode("utf-8", errors="ignore")
            final_text = existing.rstrip() + "\n\n" + text_to_add
        else:
            final_text = text_to_add
        media = MediaIoBaseUpload(io.BytesIO(final_text.encode("utf-8")), mimetype="text/plain", resumable=True)
        updated = service.files().update(fileId=item["id"], media_body=media, fields="id, name, webViewLink").execute()
        return f"Updated Google Doc '{updated['name']}'! Open it here: {updated.get('webViewLink')}"
    except Exception as e:
        return f"Update Google Doc error: {e}"

def list_google_drive_files(search_name: str = "", account: str = "main") -> str:
    """List recent files and folders in 'main' or 'second' Google Drive."""
    try:
        service = get_drive_service(account)
        safe = search_name.replace("'", "\\'")
        query = f"name contains '{safe}' and trashed = false" if search_name else "trashed = false"
        files = service.files().list(q=query, pageSize=15, fields="files(id, name, mimeType, webViewLink)").execute().get("files", [])
        if not files:
            return f"No matching files or folders found in {account} Google Drive."
        return "\n".join(
            f"- [{'Folder' if f.get('mimeType') == 'application/vnd.google-apps.folder' else 'File'}] {f['name']} ({f.get('webViewLink', '')})"
            for f in files
        )
    except Exception as e:
        return f"Google Drive list error: {e}"

def create_drive_folder(folder_name: str, parent_folder_name: str = "", account: str = "main") -> str:
    """Create a new folder in 'main' or 'second' Google Drive."""
    try:
        service = get_drive_service(account)
        metadata = {"name": folder_name, "mimeType": "application/vnd.google-apps.folder"}
        if parent_folder_name:
            parent = find_drive_item(service, parent_folder_name, only_folder=True)
            if not parent:
                return f"Parent folder '{parent_folder_name}' not found."
            metadata["parents"] = [parent["id"]]
        folder = service.files().create(body=metadata, fields="id, name, webViewLink").execute()
        return f"Created folder '{folder['name']}' in {account} Drive! Link: {folder.get('webViewLink')}"
    except Exception as e:
        return f"Create folder error: {e}"

def rename_drive_item(old_name: str, new_name: str, account: str = "main") -> str:
    """Rename an existing file or folder in 'main' or 'second' Google Drive."""
    try:
        service = get_drive_service(account)
        item = find_drive_item(service, old_name)
        if not item:
            return f"Could not find '{old_name}' in {account} Google Drive."
        updated = service.files().update(fileId=item["id"], body={"name": new_name}, fields="id, name, webViewLink").execute()
        return f"Renamed '{item['name']}' to '{updated['name']}'! Link: {updated.get('webViewLink')}"
    except Exception as e:
        return f"Rename error: {e}"

def move_drive_item(item_name: str, target_folder_name: str, account: str = "main") -> str:
    """Move a file or folder into another folder in 'main' or 'second' Google Drive."""
    try:
        service = get_drive_service(account)
        item = find_drive_item(service, item_name)
        if not item:
            return f"Could not find '{item_name}' in {account} Google Drive."
        folder = find_drive_item(service, target_folder_name, only_folder=True)
        if not folder:
            return f"Could not find folder '{target_folder_name}' in {account} Google Drive."
        prev_parents = ",".join(item.get("parents", []))
        service.files().update(fileId=item["id"], addParents=folder["id"], removeParents=prev_parents, fields="id, name").execute()
        return f"Moved '{item['name']}' into folder '{folder['name']}' in {account} Drive!"
    except Exception as e:
        return f"Move error: {e}"

def delete_drive_item(item_name: str, account: str = "main") -> str:
    """Move an unwanted file or folder in 'main' or 'second' Google Drive to Trash."""
    try:
        service = get_drive_service(account)
        item = find_drive_item(service, item_name)
        if not item:
            return f"Could not find '{item_name}' in {account} Google Drive."
        service.files().update(fileId=item["id"], body={"trashed": True}).execute()
        return f"Moved '{item['name']}' to {account} Google Drive Trash."
    except Exception as e:
        return f"Delete error: {e}"

tools = [
    save_memory,
    forget_memory,
    get_weather,
    get_current_time,
    web_search,
    read_uploaded_documents,
    inspect_uploaded_image,
    edit_uploaded_image,
    ai_edit_image,
    read_emails,
    create_email_draft,
    send_email,
    trash_email,
    upload_to_google_drive,
    create_google_sheet,
    format_google_sheet,
    create_google_doc,
    read_google_drive_file,
    update_google_doc,
    list_google_drive_files,
    create_drive_folder,
    rename_drive_item,
    move_drive_item,
    delete_drive_item,
    make_phone_call,
    send_sms,
    create_downloadable_excel,
    create_downloadable_word,
    create_downloadable_pdf,
    list_calendar_events,
    create_calendar_event,
    delete_calendar_event,
    read_google_form,
    create_google_form,
    analyze_kml_and_maps,
    list_arduino_ports,
    create_arduino_sketch,
]

if IS_WINDOWS:
    def open_any_app_or_file(name_or_path: str) -> str:
        """Open ANY installed Windows application (Word, Excel, AutoCAD, Google Earth, QGIS, Chrome, etc.) or any file/folder path."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        if os.path.exists(name_or_path):
            os.startfile(name_or_path)
            return f"Opened '{name_or_path}'."
        aliases = {
            "word": "winword", "excel": "excel", "powerpoint": "powerpnt",
            "autocad": "acad", "google earth": "google earth", "notepad": "notepad",
            "calculator": "calc", "calc": "calc", "paint": "mspaint",
            "explorer": "explorer", "file explorer": "explorer",
            "my computer": "explorer", "this pc": "explorer",
            "chrome": "chrome", "edge": "msedge", "cmd": "cmd",
        }
        target = aliases.get(name_or_path.strip().lower(), name_or_path.strip().lower())
        start_dirs = [
            os.path.join(os.environ.get("ProgramData", r"C:\ProgramData"), r"Microsoft\Windows\Start Menu\Programs"),
            os.path.join(os.environ.get("APPDATA", ""), r"Microsoft\Windows\Start Menu\Programs"),
        ]
        for sdir in start_dirs:
            if os.path.exists(sdir):
                for root, _, files in os.walk(sdir):
                    for f in files:
                        if f.lower().endswith(".lnk") and target in f.lower():
                            os.startfile(os.path.join(root, f))
                            return f"Launched '{f[:-4]}' from Start Menu."
        try:
            subprocess.Popen(["cmd", "/c", "start", "", target], shell=False)
            return f"Launched '{name_or_path}'."
        except Exception as e:
            return f"Could not open '{name_or_path}': {e}"

    def run_powershell(command: str) -> str:
        """Run a Windows PowerShell command to search folders, manage files across any drive, or automate Windows tasks."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        try:
            res = subprocess.run(
                ["powershell", "-NoProfile", "-Command", command],
                capture_output=True, text=True, timeout=30,
            )
            out = (res.stdout or "") + (res.stderr or "")
            return out.strip()[:4000] or "Command completed."
        except Exception as e:
            return f"PowerShell error: {e}"

    def open_website(url: str) -> str:
        """Open a website URL in the default Windows web browser."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        if not url.startswith(("http://", "https://")):
            url = "https://" + url
        webbrowser.open(url)
        return f"Opened {url} in your browser."

    def list_desktop_files() -> str:
        """List all files and folders currently on the Windows Desktop."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        items = os.listdir(DESKTOP_DIR)
        return "\n".join(f"- {item}" for item in items) if items else "Your Desktop is empty."

    def open_desktop_item(name: str) -> str:
        """Open a folder or file located on the Windows Desktop by partial or full name."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        for item in os.listdir(DESKTOP_DIR):
            if name.lower() in item.lower():
                os.startfile(os.path.join(DESKTOP_DIR, item))
                return f"Opened '{item}' from your Desktop."
        return f"Could not find '{name}' on your Desktop."

    def create_desktop_folder(folder_name: str) -> str:
        """Create a new folder on the Windows Desktop."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        path = os.path.join(DESKTOP_DIR, os.path.basename(folder_name))
        os.makedirs(path, exist_ok=True)
        return f"Created folder on Desktop: {path}"
def auto_call_and_sms_from_excel(excel_filename: str, wait_before_speak: int = 8) -> str:
        """Directly dial calls on a USB-connected Android phone via ADB (bypassing Phone Link), open SMS, or open WhatsApp from an uploaded Excel file."""
        import shutil
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        matched = next((n for n in current_raw_files if excel_filename.lower() in n.lower() and n.lower().endswith(".xlsx")), None)
        if not matched:
            return f"Uploaded Excel file '{excel_filename}' not found in sidebar."

        adb = r"C:\Users\DRISHAN GHOSH\AppData\Local\Microsoft\WinGet\Packages\Google.PlatformTools_Microsoft.Winget.Source_8wekyb3d8bbwe\platform-tools\adb.exe"
        if not adb:
            return "ADB is not installed. Run 'winget install Google.PlatformTools' in Command Prompt first."

        try:
            wb = openpyxl.load_workbook(io.BytesIO(current_raw_files[matched]), data_only=True)
            ws = wb.active
            log = []
            for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if idx == 1 or not row or len(row) < 2:
                    continue
                name = str(row[0] or "").strip()
                phone = re.sub(r"[^\d+]", "", str(row[1] or ""))
                msg = str(row[2] or "").strip() if len(row) > 2 else ""
                ctype = str(row[3] or "call").strip().lower() if len(row) > 3 else "call"
                if not phone:
                    continue
                if not phone.startswith("+"):
                    phone = "+91" + phone[-10:]
                spoken = f"Hello {name}. {msg}" if name and msg else (msg or f"Hello {name}")

                if "whats" in ctype:
                    wa_num = phone.lstrip("+")
                    webbrowser.open(f"https://wa.me/{wa_num}?text={urllib.parse.quote(spoken)}")
                    time.sleep(6)
                    if pyautogui:
                        pyautogui.press("enter")
                    time.sleep(2)
                    log.append(f"Row {idx}: Sent WhatsApp to {name} ({phone})")
                elif "sms" in ctype:
                    subprocess.run([
                        adb, "shell", "am", "start", "-a", "android.intent.action.SENDTO",
                        "-d", f"sms:{phone}", "--es", "sms_body", spoken
                    ], timeout=10)
                    time.sleep(2)
                    subprocess.run([adb, "shell", "input", "keyevent", "22"], timeout=5)
                    subprocess.run([adb, "shell", "input", "keyevent", "66"], timeout=5)
                    time.sleep(2)
                    log.append(f"Row {idx}: Sent SMS on phone to {name} ({phone})")
                else:
                    subprocess.run([
                        adb, "shell", "am", "start", "-a", "android.intent.action.CALL",
                        "-d", f"tel:{phone}"
                    ], timeout=10)
                    time.sleep(wait_before_speak)
                    log.append(f"Row {idx}: Started call on phone to {name} ({phone})")
            return "\n".join(log) if log else "No rows found in Excel."
        except Exception as e:
            return f"ADB auto-call error: {e}"

def edit_desktop_excel(
        filename: str,
        target: str,
        fill_color: str = "",
        bold: bool = False,
        add_border: bool = False,
    ) -> str:
        """Edit a local Excel (.xlsx) file on Desktop: highlight a column (e.g. 'C'), row (e.g. '5'), or range (e.g. 'C1:C20') with green/yellow/red/blue/orange, or apply bold/borders."""
        if not desktop_enabled:
            return "Desktop control is turned off in the sidebar."
        colors = {
            "green": "90EE90", "yellow": "FFFF00", "red": "FF9999",
            "blue": "ADD8E6", "orange": "FFD580", "gray": "D3D3D3",
        }
        matched = next((f for f in os.listdir(DESKTOP_DIR) if filename.lower() in f.lower() and f.lower().endswith(".xlsx")), None)
        if not matched:
            return f"Could not find Excel file '{filename}' on your Desktop."
        path = os.path.join(DESKTOP_DIR, matched)
        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            fill = PatternFill(start_color=colors.get(fill_color.lower(), "90EE90"), end_color=colors.get(fill_color.lower(), "90EE90"), fill_type="solid") if fill_color else None
            thin = Side(border_style="thin", color="000000")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            t = target.strip().upper()
            cells = []
            if len(t) <= 2 and t.isalpha():
                cells = [ws[f"{t}{r}"] for r in range(1, ws.max_row + 1)]
            elif t.isdigit():
                cells = [ws.cell(row=int(t), column=c) for c in range(1, ws.max_column + 1)]
            elif ":" in t:
                for row in ws[t]:
                    cells.extend(row)
            else:
                cells = [ws[t]]

            for cell in cells:
                if fill:
                    cell.fill = fill
                if bold:
                    cell.font = Font(bold=True)
                if add_border:
                    cell.border = border

            wb.save(path)
            os.startfile(path)
            return f"Updated '{matched}' ({target}) and reopened it in Excel."
        except PermissionError:
            return f"'{matched}' is currently open in Excel so Windows locked it. Close Excel first, then ask me again and I will apply the change and reopen it."
        except Exception as e:
            return f"Excel edit error: {e}"
if IS_WINDOWS:
    tools.extend([
        open_any_app_or_file,
        run_powershell,
        open_website,
        list_desktop_files,
        open_desktop_item,
        create_desktop_folder,
        auto_call_and_sms_from_excel,
        edit_desktop_excel,
    ])


if sync_playwright is not None:
        def run_browser_task(start_url: str, goal: str) -> str:
            """Open a visible automated browser, browse start_url, fill forms, select dropdowns, click buttons, and complete the given goal."""
            if not desktop_enabled:
                return "Desktop & Browser control is turned off in the sidebar."
            if not start_url.startswith(("http://", "https://")):
                start_url = "https://" + start_url
            try:
                with sync_playwright() as p:
                    browser = p.chromium.launch(headless=False, slow_mo=350)
                    page = browser.new_page()
                    page.goto(start_url, timeout=30000)
                    page.wait_for_load_state("domcontentloaded")
                    summary = ""

                    for _ in range(8):
                        elements = page.evaluate("""() => {
                            const els = Array.from(document.querySelectorAll('input, textarea, select, button, a'));
                            return els.slice(0, 40).map((el, i) => {
                                el.setAttribute('data-ai-id', i);
                                const opts = el.tagName === 'SELECT' ? Array.from(el.options).map(o => o.text) : [];
                                return {
                                    id: i, tag: el.tagName, type: el.type || '',
                                    name: el.name || el.id || '', placeholder: el.placeholder || '',
                                    text: (el.innerText || el.value || '').trim().slice(0, 60), options: opts
                                };
                            });
                        }""")
                        shot_b64 = base64.b64encode(page.screenshot()).decode("utf-8")
                        prompt_text = (
                            f"Goal: {goal}\nCurrent URL: {page.url}\nInteractive elements:\n{json.dumps(elements)}\n\n"
                            "Return ONLY valid JSON: either {\"done\": true, \"summary\": \"what happened and any extracted data\"} "
                            "or {\"done\": false, \"actions\": [{\"action\": \"fill\"|\"select\"|\"click\", \"id\": 0, \"value\": \"...\"}]}"
                        )
                        msg = HumanMessage(content=[
                            {"type": "text", "text": prompt_text},
                            {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{shot_b64}"}},
                        ])
                        raw_resp = model.invoke([msg]).text.strip()
                        match = re.search(r"\{.*\}", raw_resp, re.S)
                        if not match:
                            break
                        plan = json.loads(match.group(0))
                        if plan.get("done"):
                            summary = plan.get("summary", "Browser task completed.")
                            break
                        for act in plan.get("actions", []):
                            loc = page.locator(f'[data-ai-id="{act["id"]}"]').first
                            if act["action"] == "fill":
                                loc.fill(str(act.get("value", "")))
                            elif act["action"] == "select":
                                loc.select_option(label=str(act.get("value", "")))
                            elif act["action"] == "click":
                                loc.click()
                            time.sleep(0.4)
                        time.sleep(1.0)
                    page_text = page.inner_text("body")[:2000]
                    browser.close()
                    return summary or f"Completed browser steps. Final page text:\n{page_text}"
            except Exception as e:
                return f"Browser automation error: {e}"

        tools.append(run_browser_task)

if pyautogui is not None:
        def show_desktop() -> str:
            """Minimize all windows to show the Windows Desktop."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            pyautogui.hotkey("win", "d")
            return "Minimized windows to show your Desktop."

        def take_desktop_screenshot() -> str:
            """Take a screenshot of the Windows Desktop and save it to the Desktop."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            filename = f"screenshot_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
            path = os.path.join(DESKTOP_DIR, filename)
            pyautogui.screenshot(path)
            return f"Saved screenshot to {path}"

        def type_on_screen(text: str) -> str:
            """Type text into whatever window is currently active on the Windows Desktop."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            pyautogui.write(text, interval=0.03)
            return f"Typed '{text}' on screen."

        def press_hotkey(keys: str) -> str:
            """Press a keyboard key or shortcut like 'enter', 'ctrl+s', 'ctrl+a', 'alt+tab', or 'win+d'."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            parts = [k.strip().lower() for k in keys.split("+") if k.strip()]
            pyautogui.hotkey(*parts)
            return f"Pressed '{keys}'."

        def see_screen(question: str = "Describe what is currently visible on the screen.") -> str:
            """Take a live screenshot and inspect what is currently on the Windows screen."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            buf = io.BytesIO()
            pyautogui.screenshot().save(buf, format="PNG")
            b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
            vision_msg = HumanMessage(
                content=[
                    {"type": "text", "text": question},
                    {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                ]
            )
            return model.invoke([vision_msg]).text.strip()

        def find_and_click_on_screen(target_description: str, clicks: int = 1) -> str:
            """Look at the screen, move the virtual mouse pointer to the described item, and click it (clicks=2 for Desktop icons)."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            w, h = pyautogui.size()
            buf = io.BytesIO()
            pyautogui.screenshot().save(buf, format="PNG")
            b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
            vision_msg = HumanMessage(
                content=[
                    {"type": "text", "text": f"Look at this {w}x{h} Windows screenshot. Find '{target_description}'. Reply ONLY with x,y pixel coordinates (0..{w}, 0..{h}) or NOT_FOUND."},
                    {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                ]
            )
            resp = model.invoke([vision_msg]).text.strip()
            if "NOT_FOUND" in resp:
                return f"Could not see '{target_description}' on the screen."
            nums = re.findall(r"\d+", resp)
            if len(nums) < 2:
                return f"Could not determine coordinates from: {resp}"
            x, y = max(5, min(w - 5, int(nums[0]))), max(5, min(h - 5, int(nums[1])))
            pyautogui.moveTo(x, y, duration=0.6)
            pyautogui.click(clicks=clicks)
            return f"Moved virtual mouse pointer to ({x}, {y}) and clicked {clicks} time(s) on '{target_description}'."

        def move_mouse(x: int, y: int) -> str:
            """Smoothly move the virtual mouse pointer to screen coordinates (x, y)."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            w, h = pyautogui.size()
            pyautogui.moveTo(max(5, min(w - 5, x)), max(5, min(h - 5, y)), duration=0.6)
            return f"Moved virtual mouse pointer to ({x}, {y})."

        def click_mouse(x: int, y: int, button: str = "left", clicks: int = 1) -> str:
            """Move the virtual mouse pointer to (x, y) and click."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            w, h = pyautogui.size()
            x, y = max(5, min(w - 5, x)), max(5, min(h - 5, y))
            pyautogui.moveTo(x, y, duration=0.4)
            pyautogui.click(x=x, y=y, clicks=clicks, button=button)
            return f"Clicked {button} button {clicks} time(s) at ({x}, {y})."

        def scroll_screen(amount: int) -> str:
            """Scroll the screen up (positive) or down (negative)."""
            if not desktop_enabled:
                return "Desktop control is turned off in the sidebar."
            pyautogui.scroll(amount)
            return f"Scrolled screen by {amount}."

        tools.extend([
            show_desktop,
            take_desktop_screenshot,
            type_on_screen,
            press_hotkey,
            see_screen,
            find_and_click_on_screen,
            move_mouse,
            click_mouse,
            scroll_screen,
        ])

agent = create_agent(
    model=model,
    tools=tools,
    system_prompt=(
        f"You are DEBA'S AI AGENT, a helpful assistant. Currently uploaded sidebar files: {loaded_names}.\n"
        f"Permanent memories about the user:\n{memory_text}\n\n"
        "Whenever the user asks you to remember something or shares an enduring personal/project detail, call save_memory. "
        "If they ask you to forget something, call forget_memory. "
        "Whenever the user asks about uploaded files, always call read_uploaded_documents first. "
        "All Gmail and Google Drive tools support account='main' (default) and account='second' (the user's second Google account). "
        "Use read_emails, create_email_draft, send_email, and trash_email for Gmail management. "
        "Use create_google_sheet, format_google_sheet, create_google_doc, and Drive tools for Drive. "
        "On Windows, use open_any_app_or_file to launch any app (Word, Excel, AutoCAD, Google Earth, etc.), "
        "use run_powershell for file/system tasks, edit_desktop_excel for Desktop Excel files, "
        "run_browser_task for automated web browsing, and Desktop/mouse/see_screen tools to interact with any open app. "
        "CRITICAL RULE: Never claim you created, edited, highlighted, sent, opened, or clicked anything unless a tool actually returned a real success result."
    ),
)

if "messages" not in st.session_state:
    st.session_state.messages = []

for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.write(msg["content"])

user_input = st.chat_input("Ask me anything...", accept_audio=True)

prompt = None
if user_input:
    if user_input.audio:
        try:
            with st.spinner("Listening..."):
                prompt = speech_to_text(user_input.audio.getvalue())
        except Exception:
            st.warning("Could not understand the audio. Please try speaking clearly again.")
    elif user_input.text:
        prompt = user_input.text

if prompt:
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.write(prompt)

    with st.chat_message("assistant"):
        with st.spinner("Thinking..."):
            try:
                result = agent.invoke({"messages": st.session_state.messages})
                reply = result["messages"][-1].text
            except Exception as e:
                reply = f"Google's server is temporarily busy or hit a limit. Please wait a few seconds and try again. ({e})"
            st.write(reply)

        if _edited_image_result is not None:
            img_name, img_bytes = _edited_image_result
            st.image(img_bytes, caption=img_name)
            st.download_button("⬇️ Download Edited Image", data=img_bytes, file_name=img_name, mime="image/png")
            _edited_image_result = None

        if _download_file_result is not None:
            dl_name, dl_bytes, dl_mime = _download_file_result
            st.download_button(f"⬇️ Download {dl_name}", data=dl_bytes, file_name=dl_name, mime=dl_mime)
            _download_file_result = None

        if voice_reply and reply:
            try:
                audio_fp = text_to_speech(reply)
                st.audio(audio_fp, format="audio/mp3", autoplay=True)
            except Exception:
                pass

    st.session_state.messages.append({"role": "assistant", "content": reply})
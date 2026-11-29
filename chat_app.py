import io
import json
import os
import re
from datetime import datetime
import urllib.parse
import xml.etree.ElementTree as ET
import ezdxf
import openpyxl
import requests
import speech_recognition as sr
import streamlit as st
from docx import Document
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from gtts import gTTS
from pypdf import PdfReader
from langchain_google_genai import ChatGoogleGenerativeAI
from langchain.agents import create_agent

st.set_page_config(page_title="My Gemini AI Agent", page_icon="✨")
st.title("My Gemini AI Agent")

def get_secret(key: str, default: str = "") -> str:
    try:
        return st.secrets[key]
    except Exception:
        return os.environ.get(key, default)

api_key = get_secret("GOOGLE_API_KEY")
if not api_key:
    st.error("GOOGLE_API_KEY is missing. Add it in Streamlit Secrets.")
    st.stop()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TOKEN_PATH = os.path.join(BASE_DIR, "token.json")
CRED_PATH = os.path.join(BASE_DIR, "credentials.json")
if not os.path.exists(CRED_PATH) and os.path.exists(CRED_PATH + ".json"):
    CRED_PATH = CRED_PATH + ".json"
SCOPES = ["https://www.googleapis.com/auth/drive"]

def get_drive_service():
    creds = None
    token_secret = get_secret("GOOGLE_DRIVE_TOKEN")
    if token_secret:
        creds = Credentials.from_authorized_user_info(json.loads(token_secret), SCOPES)
    elif os.path.exists(TOKEN_PATH):
        creds = Credentials.from_authorized_user_file(TOKEN_PATH, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        elif os.path.exists(CRED_PATH):
            flow = InstalledAppFlow.from_client_secrets_file(CRED_PATH, SCOPES)
            creds = flow.run_local_server(port=0)
            with open(TOKEN_PATH, "w") as token:
                token.write(creds.to_json())
        else:
            raise RuntimeError("Google Drive token not configured in Secrets.")
    return build("drive", "v3", credentials=creds)

def find_drive_item(service, name: str, only_folder: bool = False):
    safe = name.replace("'", "\\'")
    folder_filter = " and mimeType = 'application/vnd.google-apps.folder'" if only_folder else ""
    for op in ("=", "contains"):
        q = f"name {op} '{safe}' and trashed = false{folder_filter}"
        res = service.files().list(q=q, pageSize=5, fields="files(id, name, parents, webViewLink)").execute()
        files = res.get("files", [])
        if files:
            return files[0]
    return None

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

with st.sidebar:
    st.header("📂 Upload Documents")
    uploaded_files = st.file_uploader(
        "Choose PDF, Word, Excel, KML, DWG/DXF, Text, or CSV files",
        type=["pdf", "docx", "xlsx", "kml", "dwg", "dxf", "txt", "csv"],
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

    st.header("🔊 Voice Settings")
    voice_reply = st.toggle("Speak AI replies aloud", value=True)
    if st.button("Clear Chat"):
        st.session_state.messages = []
        st.rerun()

current_docs = dict(st.session_state.get("docs", {}))
current_raw_files = dict(st.session_state.get("raw_files", {}))
loaded_names = ", ".join(current_docs.keys()) if current_docs else "None"

model = ChatGoogleGenerativeAI(model="gemini-3.5-flash-lite", api_key=api_key)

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

def upload_to_google_drive(file_name: str, folder_name: str = "") -> str:
    """Upload a sidebar-uploaded file to Google Drive, optionally inside a specific folder."""
    try:
        service = get_drive_service()
        matched_name = next((n for n in current_raw_files if file_name.lower() in n.lower()), None)
        if not matched_name:
            return f"File '{file_name}' not found in uploaded sidebar files."
        media = MediaIoBaseUpload(io.BytesIO(current_raw_files[matched_name]), mimetype="application/octet-stream", resumable=True)
        metadata = {"name": matched_name}
        if folder_name:
            folder = find_drive_item(service, folder_name, only_folder=True)
            if not folder:
                return f"Folder '{folder_name}' not found in Google Drive."
            metadata["parents"] = [folder["id"]]
        uploaded = service.files().create(body=metadata, media_body=media, fields="id, name, webViewLink").execute()
        return f"Uploaded '{uploaded['name']}' to Google Drive! Link: {uploaded.get('webViewLink')}"
    except Exception as e:
        return f"Google Drive upload error: {e}"

def create_google_sheet(title: str, rows_csv: str, folder_name: str = "") -> str:
    """Create a real Google Sheet in Google Drive from CSV-formatted rows, optionally inside a folder."""
    try:
        service = get_drive_service()
        metadata = {"name": title, "mimeType": "application/vnd.google-apps.spreadsheet"}
        if folder_name:
            folder = find_drive_item(service, folder_name, only_folder=True)
            if not folder:
                return f"Folder '{folder_name}' not found in Google Drive."
            metadata["parents"] = [folder["id"]]
        media = MediaIoBaseUpload(io.BytesIO(rows_csv.encode("utf-8")), mimetype="text/csv", resumable=True)
        sheet = service.files().create(body=metadata, media_body=media, fields="id, name, webViewLink").execute()
        return f"Created Google Sheet '{sheet['name']}'! Open it here: {sheet.get('webViewLink')}"
    except Exception as e:
        return f"Create Google Sheet error: {e}"

def create_google_doc(title: str, content_text: str, folder_name: str = "") -> str:
    """Create a real Google Doc in Google Drive from plain text, optionally inside a folder."""
    try:
        service = get_drive_service()
        metadata = {"name": title, "mimeType": "application/vnd.google-apps.document"}
        if folder_name:
            folder = find_drive_item(service, folder_name, only_folder=True)
            if not folder:
                return f"Folder '{folder_name}' not found in Google Drive."
            metadata["parents"] = [folder["id"]]
        media = MediaIoBaseUpload(io.BytesIO(content_text.encode("utf-8")), mimetype="text/plain", resumable=True)
        doc = service.files().create(body=metadata, media_body=media, fields="id, name, webViewLink").execute()
        return f"Created Google Doc '{doc['name']}'! Open it here: {doc.get('webViewLink')}"
    except Exception as e:
        return f"Create Google Doc error: {e}"

def list_google_drive_files(search_name: str = "") -> str:
    """List recent files and folders in Google Drive, optionally filtering by name."""
    try:
        service = get_drive_service()
        safe = search_name.replace("'", "\\'")
        query = f"name contains '{safe}' and trashed = false" if search_name else "trashed = false"
        files = service.files().list(q=query, pageSize=15, fields="files(id, name, mimeType, webViewLink)").execute().get("files", [])
        if not files:
            return "No matching files or folders found in Google Drive."
        return "\n".join(
            f"- [{'Folder' if f.get('mimeType') == 'application/vnd.google-apps.folder' else 'File'}] {f['name']} ({f.get('webViewLink', '')})"
            for f in files
        )
    except Exception as e:
        return f"Google Drive list error: {e}"

def create_drive_folder(folder_name: str, parent_folder_name: str = "") -> str:
    """Create a new folder in Google Drive, optionally inside an existing parent folder."""
    try:
        service = get_drive_service()
        metadata = {"name": folder_name, "mimeType": "application/vnd.google-apps.folder"}
        if parent_folder_name:
            parent = find_drive_item(service, parent_folder_name, only_folder=True)
            if not parent:
                return f"Parent folder '{parent_folder_name}' not found in Google Drive."
            metadata["parents"] = [parent["id"]]
        folder = service.files().create(body=metadata, fields="id, name, webViewLink").execute()
        return f"Created folder '{folder['name']}'! Link: {folder.get('webViewLink')}"
    except Exception as e:
        return f"Create folder error: {e}"

def rename_drive_item(old_name: str, new_name: str) -> str:
    """Rename an existing file or folder in Google Drive."""
    try:
        service = get_drive_service()
        item = find_drive_item(service, old_name)
        if not item:
            return f"Could not find '{old_name}' in Google Drive."
        updated = service.files().update(fileId=item["id"], body={"name": new_name}, fields="id, name, webViewLink").execute()
        return f"Renamed '{item['name']}' to '{updated['name']}'! Link: {updated.get('webViewLink')}"
    except Exception as e:
        return f"Rename error: {e}"

def move_drive_item(item_name: str, target_folder_name: str) -> str:
    """Move a file or folder into another folder in Google Drive."""
    try:
        service = get_drive_service()
        item = find_drive_item(service, item_name)
        if not item:
            return f"Could not find '{item_name}' in Google Drive."
        folder = find_drive_item(service, target_folder_name, only_folder=True)
        if not folder:
            return f"Could not find folder '{target_folder_name}' in Google Drive."
        prev_parents = ",".join(item.get("parents", []))
        service.files().update(fileId=item["id"], addParents=folder["id"], removeParents=prev_parents, fields="id, name").execute()
        return f"Moved '{item['name']}' into folder '{folder['name']}'!"
    except Exception as e:
        return f"Move error: {e}"

def delete_drive_item(item_name: str) -> str:
    """Move an unwanted file or folder in Google Drive to Trash."""
    try:
        service = get_drive_service()
        item = find_drive_item(service, item_name)
        if not item:
            return f"Could not find '{item_name}' in Google Drive."
        service.files().update(fileId=item["id"], body={"trashed": True}).execute()
        return f"Moved '{item['name']}' to Google Drive Trash."
    except Exception as e:
        return f"Delete error: {e}"

agent = create_agent(
    model=model,
    tools=[
        get_weather,
        get_current_time,
        web_search,
        read_uploaded_documents,
        upload_to_google_drive,
        create_google_sheet,
        create_google_doc,
        list_google_drive_files,
        create_drive_folder,
        rename_drive_item,
        move_drive_item,
        delete_drive_item,
    ],
    system_prompt=(
        f"You are a helpful assistant. Currently uploaded sidebar files: {loaded_names}. "
        "Whenever the user asks about uploaded files, always call read_uploaded_documents first. "
        "Use create_google_sheet, create_google_doc, and the Google Drive tools to manage Drive. "
        "Never claim you created, uploaded, or modified a file unless a tool actually returned a real result."
    ),
)

if "messages" not in st.session_state:
    st.session_state.messages = []
if "last_audio_id" not in st.session_state:
    st.session_state.last_audio_id = None

for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.write(msg["content"])

audio_input = st.audio_input("🎤 Speak your question")
text_prompt = st.chat_input("Or type your question here...")

prompt = None
if audio_input is not None:
    audio_bytes = audio_input.getvalue()
    audio_id = hash(audio_bytes)
    if audio_id != st.session_state.last_audio_id:
        st.session_state.last_audio_id = audio_id
        try:
            with st.spinner("Listening..."):
                prompt = speech_to_text(audio_bytes)
        except Exception:
            st.warning("Could not understand the audio. Please try speaking clearly again.")
elif text_prompt:
    prompt = text_prompt

if prompt:
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.write(prompt)

    with st.chat_message("assistant"):
        with st.spinner("Thinking..."):
            result = agent.invoke({"messages": st.session_state.messages})
            reply = result["messages"][-1].text
            st.write(reply)

        if voice_reply and reply:
            try:
                audio_fp = text_to_speech(reply)
                st.audio(audio_fp, format="audio/mp3", autoplay=True)
            except Exception:
                pass

    st.session_state.messages.append({"role": "assistant", "content": reply})
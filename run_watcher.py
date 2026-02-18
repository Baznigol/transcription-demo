
from __future__ import annotations
import json
import logging
from logging.handlers import RotatingFileHandler
import os
import shutil
import smtplib
import sqlite3
import ssl
import subprocess
import threading
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from typing import Dict, List, Optional, Set

import msal
import requests
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt
from openai import OpenAI
from tenacity import retry, retry_if_exception_type, stop_after_attempt, wait_exponential

# ------------------ Config ------------------


@dataclass
class Config:
    tenant_id: str
    client_id: str
    client_secret: str
    sharepoint_site_url: str
    library_name: str
    incoming_folder: str
    output_folder: str
    poll_seconds: int
    whisper_model_size: str
    whisper_device: str
    whisper_compute_type: str
    ffmpeg_path: str
    max_concurrent: int
    max_file_mb: int
    keep_temp_files: bool
    openai_api_key: str
    openai_model: str
    smtp_host: str
    smtp_port: int
    smtp_username: str
    smtp_password: str
    smtp_from: str

    @property
    def base_dir(self) -> Path:
        return Path(__file__).resolve().parent

    @property
    def temp_dir(self) -> Path:
        return self.base_dir / "temp"

    @property
    def db_path(self) -> Path:
        return self.base_dir / "data.sqlite3"

    @property
    def log_file(self) -> Path:
        return self.base_dir / "logs" / "app.log"


def _bool_env(value: Optional[str], default: bool) -> bool:
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "on", "y"}


def load_config() -> Config:
    load_dotenv()
    return Config(
        tenant_id=os.getenv("TENANT_ID", ""),
        client_id=os.getenv("CLIENT_ID", ""),
        client_secret=os.getenv("CLIENT_SECRET", ""),
        sharepoint_site_url=os.getenv("SHAREPOINT_SITE_URL", ""),
        library_name=os.getenv("LIBRARY_NAME", ""),
        incoming_folder=os.getenv("INCOMING_FOLDER_PATH", "Incoming Voice Memos"),
        output_folder=os.getenv("OUTPUT_FOLDER_PATH", "Transcription Conversions"),
        poll_seconds=int(os.getenv("POLL_SECONDS", "15")),
        whisper_model_size=os.getenv("WHISPER_MODEL_SIZE", "small"),
        whisper_device=os.getenv("WHISPER_DEVICE", "cpu"),
        whisper_compute_type=os.getenv("WHISPER_COMPUTE_TYPE", "int8"),
        ffmpeg_path=os.getenv("FFMPEG_PATH", "ffmpeg"),
        max_concurrent=int(os.getenv("MAX_CONCURRENT", "1")),
        max_file_mb=int(os.getenv("MAX_FILE_MB", "500")),
        keep_temp_files=_bool_env(os.getenv("KEEP_TEMP_FILES"), False),
        openai_api_key=os.getenv("OPENAI_API_KEY", ""),
        openai_model=os.getenv("OPENAI_MODEL", "gpt-3.5-turbo"),
        smtp_host=os.getenv("SMTP_HOST", "smtp.gmail.com"),
        smtp_port=int(os.getenv("SMTP_PORT", "587")),
        smtp_username=os.getenv("SMTP_USERNAME", ""),
        smtp_password=os.getenv("SMTP_PASSWORD", ""),
        smtp_from=os.getenv("SMTP_FROM", ""),
    )


# ------------------ Logging ------------------

LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s - %(message)s"


def setup_logging(log_file: Path) -> None:
    log_file.parent.mkdir(parents=True, exist_ok=True)
    root = logging.getLogger()
    if root.handlers:
        return
    root.setLevel(logging.INFO)
    formatter = logging.Formatter(LOG_FORMAT)

    console = logging.StreamHandler()
    console.setFormatter(formatter)
    root.addHandler(console)

    file_handler = RotatingFileHandler(log_file, maxBytes=2_000_000, backupCount=3)
    file_handler.setFormatter(formatter)
    root.addHandler(file_handler)


# ------------------ Database ------------------

STATUS_NEW = "NEW"
STATUS_PROCESSING = "PROCESSING"
STATUS_DONE = "DONE"
STATUS_FAILED = "FAILED"


@dataclass
class ItemRecord:
    item_id: str
    etag: str
    name: str
    last_modified: str
    size: int
    status: str
    output_name: Optional[str]
    output_item_id: Optional[str]
    error: Optional[str]
    processed_at: Optional[str]


class Database:
    def __init__(self, db_path: Path):
        self.db_path = db_path
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS items (
                    item_id TEXT PRIMARY KEY,
                    etag TEXT,
                    name TEXT,
                    last_modified TEXT,
                    size INTEGER,
                    status TEXT,
                    output_name TEXT,
                    output_item_id TEXT,
                    error TEXT,
                    processed_at TEXT
                )
                """
            )
            conn.commit()

    def get_item(self, item_id: str) -> Optional[ItemRecord]:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM items WHERE item_id=?", (item_id,)).fetchone()
            if not row:
                return None
            return ItemRecord(**dict(row))

    def upsert_metadata(self, *, item_id: str, etag: str, name: str, last_modified: str, size: int) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO items(item_id, etag, name, last_modified, size, status)
                VALUES(?,?,?,?,?,?)
                ON CONFLICT(item_id) DO UPDATE SET
                    etag=excluded.etag,
                    name=excluded.name,
                    last_modified=excluded.last_modified,
                    size=excluded.size
                """,
                (item_id, etag, name, last_modified, size, STATUS_NEW),
            )
            conn.commit()

    def mark_status(
        self,
        *,
        item_id: str,
        status: str,
        output_name: Optional[str] = None,
        output_item_id: Optional[str] = None,
        error: Optional[str] = None,
    ) -> None:
        processed_at = datetime.utcnow().isoformat()
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE items SET status=?, output_name=?, output_item_id=?, error=?, processed_at=?
                WHERE item_id=?
                """,
                (status, output_name, output_item_id, error, processed_at, item_id),
            )
            conn.commit()

    def set_processing(self, item_id: str) -> None:
        with self._connect() as conn:
            conn.execute("UPDATE items SET status=?, error=NULL WHERE item_id=?", (STATUS_PROCESSING, item_id))
            conn.commit()

    def all_output_names(self) -> Set[str]:
        with self._connect() as conn:
            rows = conn.execute("SELECT output_name FROM items WHERE output_name IS NOT NULL").fetchall()
            return {r[0] for r in rows if r[0]}


# ------------------ Normalization ------------------

MAX_NAME_LEN = 80


def normalize_base_name(name: str) -> str:
    base = name.rsplit(".", 1)[0].lower()
    base = base.replace(" ", "_")
    import re

    base = re.sub(r"[^a-z0-9_]+", "_", base)
    base = re.sub(r"_+", "_", base)
    base = base.strip("_")
    if len(base) > MAX_NAME_LEN:
        base = base[:MAX_NAME_LEN]
    return base or "file"


def unique_docx_name(base: str, item_id: str, existing: Set[str]) -> str:
    name = f"{base}.docx"
    if name not in existing:
        return name
    import hashlib

    suffix = hashlib.sha1(item_id.encode()).hexdigest()[:6]
    trim_len = MAX_NAME_LEN - len(suffix) - 1
    alt_base = base[:trim_len]
    return f"{alt_base}_{suffix}.docx"


# ------------------ Conversion ------------------


class ConversionError(Exception):
    pass


@dataclass
class ConversionResult:
    wav_path: Path
    duration: Optional[float]
    details: str


def convert_to_wav(input_path: Path, ffmpeg_path: str = "ffmpeg") -> ConversionResult:
    if not shutil.which(ffmpeg_path):
        raise ConversionError(f"ffmpeg not found at '{ffmpeg_path}'")
    output_path = input_path.with_suffix(".converted.wav")
    cmd = [ffmpeg_path, "-y", "-i", str(input_path), "-ac", "1", "-ar", "16000", "-vn", str(output_path)]
    logging.getLogger(__name__).info("Running ffmpeg: %s", " ".join(cmd))
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, check=True)
    except subprocess.CalledProcessError as exc:
        stderr = exc.stderr or "ffmpeg failed"
        logging.getLogger(__name__).error("ffmpeg failed: %s", stderr)
        raise ConversionError(stderr.strip()) from exc

    duration = _probe_duration(output_path)
    if result.stderr:
        logging.getLogger(__name__).debug("ffmpeg stderr: %s", result.stderr)
    return ConversionResult(wav_path=output_path, duration=duration, details=" ".join(cmd))


def _probe_duration(path: Path) -> Optional[float]:
    ffprobe = shutil.which("ffprobe")
    if not ffprobe:
        return None
    cmd = [ffprobe, "-v", "quiet", "-print_format", "json", "-show_format", str(path)]
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, check=True)
    except subprocess.CalledProcessError:
        return None
    try:
        data = json.loads(result.stdout)
        fmt = data.get("format", {})
        if "duration" in fmt:
            return float(fmt["duration"])
    except Exception:  # noqa: BLE001
        return None
    return None


# ------------------ Transcription ------------------


class TranscriptionError(Exception):
    pass


@dataclass
class Segment:
    start: float
    end: float
    text: str


@dataclass
class TranscriptionResult:
    text: str
    segments: List[Segment]
    model: str
    duration: Optional[float]


def transcribe_audio(
    wav_path: Path,
    *,
    model_size: str = "small",
    device: str = "cpu",
    compute_type: str = "int8",
) -> TranscriptionResult:
    try:
        return _transcribe_faster_whisper(wav_path, model_size, device, compute_type)
    except ImportError:
        logging.getLogger(__name__).info("faster-whisper missing; using openai-whisper")
    except Exception as exc:  # noqa: BLE001
        logging.getLogger(__name__).warning("faster-whisper failed (%s); falling back", exc)
    return _transcribe_openai_whisper(wav_path, model_size)


def _transcribe_faster_whisper(wav_path: Path, model_size: str, device: str, compute_type: str) -> TranscriptionResult:
    try:
        from faster_whisper import WhisperModel
    except Exception as exc:  # noqa: BLE001
        raise ImportError("faster-whisper unavailable") from exc

    logging.getLogger(__name__).info("Loading faster-whisper '%s' on %s (%s)", model_size, device, compute_type)
    model = WhisperModel(model_size, device=device, compute_type=compute_type)
    segments_iter, info = model.transcribe(str(wav_path), language="en", vad_filter=True)

    segments: List[Segment] = []
    texts: List[str] = []
    for seg in segments_iter:
        text = seg.text.strip()
        segments.append(Segment(start=float(seg.start), end=float(seg.end), text=text))
        texts.append(text)
    full_text = " ".join(texts).strip()
    duration = getattr(info, "duration", None)
    return TranscriptionResult(text=full_text, segments=segments, model=f"faster-whisper:{model_size}", duration=duration)


def _transcribe_openai_whisper(wav_path: Path, model_size: str) -> TranscriptionResult:
    try:
        import whisper  # type: ignore
    except Exception as exc:  # noqa: BLE001
        raise TranscriptionError("openai-whisper not installed") from exc

    logging.getLogger(__name__).info("Loading openai-whisper '%s'", model_size)
    model = whisper.load_model(model_size)
    result = model.transcribe(str(wav_path), language="en", fp16=False)

    segments: List[Segment] = []
    texts: List[str] = []
    for seg in result.get("segments", []):
        text = seg.get("text", "").strip()
        segments.append(Segment(start=float(seg.get("start", 0.0)), end=float(seg.get("end", 0.0)), text=text))
        texts.append(text)
    full_text = " ".join(texts).strip()
    duration = result.get("duration")
    return TranscriptionResult(text=full_text, segments=segments, model=f"openai-whisper:{model_size}", duration=duration)


# ------------------ AI summary ------------------


class SummaryError(Exception):
    pass


def generate_summary(text: str, api_key: str, model: str) -> List[str]:
    if not text.strip():
        raise SummaryError("No transcript text to summarize")
    client = OpenAI(api_key=api_key)
    prompt = (
        "Summarize the transcript into up to 6 concise bullet points focused on key takeaways, "
        "actions, and decisions. Keep each bullet short and avoid redundancy."
    )
    try:
        resp = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": "You are a concise meeting summarizer."},
                {"role": "user", "content": f"{prompt}\n\nTranscript:\n{text}"},
            ],
            temperature=0.3,
            max_tokens=300,
        )
    except Exception as exc:  # noqa: BLE001
        raise SummaryError(f"OpenAI call failed: {exc}") from exc

    content = resp.choices[0].message.content if resp and resp.choices else ""
    bullets = _parse_bullets(content)
    if not bullets:
        raise SummaryError("Summary returned no content")
    return bullets[:6]


def _parse_bullets(content: str) -> List[str]:
    bullets: List[str] = []
    for line in content.splitlines():
        line = line.strip()
        if not line:
            continue
        line = line.lstrip("-•*0123456789. ").strip()
        if line:
            bullets.append(line)
    return bullets


# ------------------ DOCX generation ------------------


def create_transcript_docx(
    output_path: Path,
    *,
    original_name: str,
    normalized_name: str,
    summary_bullets: Optional[List[str]],
    transcript: TranscriptionResult,
) -> None:
    doc = Document()
    title = doc.add_heading(level=0)
    run = title.add_run(f"Transcript for {original_name}")
    run.font.size = Pt(20)
    doc.add_paragraph(f"Normalized name: {normalized_name}.docx")

    doc.add_heading("Executive summary", level=1)
    if summary_bullets:
        for bullet in summary_bullets:
            para = doc.add_paragraph(bullet, style="List Bullet")
            para.alignment = None
    else:
        doc.add_paragraph("Summary unavailable (see transcript below).")

    doc.add_heading("Transcript", level=1)
    doc.add_paragraph(transcript.text or "(empty transcript)")

    if transcript.segments:
        doc.add_heading("Segments", level=2)
        seg_table = doc.add_table(rows=1, cols=3)
        hdr = seg_table.rows[0].cells
        hdr[0].text = "Start"
        hdr[1].text = "End"
        hdr[2].text = "Text"
        for seg in transcript.segments:
            row = seg_table.add_row().cells
            row[0].text = _format_ts(seg.start)
            row[1].text = _format_ts(seg.end)
            row[2].text = seg.text

    doc.add_paragraph(f"Generated at {datetime.utcnow().isoformat()} UTC")
    doc.save(output_path)


def _format_ts(seconds: float) -> str:
    mins, secs = divmod(float(seconds), 60.0)
    hours, mins = divmod(int(mins), 60)
    return f"{hours:02d}:{mins:02d}:{secs:06.3f}"


# ------------------ Email delivery ------------------


class EmailError(Exception):
    pass


@retry(reraise=True, retry=retry_if_exception_type(EmailError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(3))
def send_email_with_attachment(
    *,
    config: Config,
    to_email: str,
    subject: str,
    body: str,
    attachment_path: Path,
) -> None:
    if not to_email:
        raise EmailError("Missing recipient email")
    if not all([config.smtp_host, config.smtp_port, config.smtp_username, config.smtp_password]):
        raise EmailError("SMTP settings incomplete")

    from_addr = config.smtp_from or config.smtp_username
    msg = MIMEMultipart()
    msg["From"] = from_addr
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    with open(attachment_path, "rb") as f:
        part = MIMEBase("application", "vnd.openxmlformats-officedocument.wordprocessingml.document")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{attachment_path.name}"')
    msg.attach(part)

    context = ssl.create_default_context()
    try:
        with smtplib.SMTP(config.smtp_host, config.smtp_port) as server:
            server.starttls(context=context)
            server.login(config.smtp_username, config.smtp_password)
            server.sendmail(from_addr, [to_email], msg.as_string())
    except Exception as exc:  # noqa: BLE001
        raise EmailError(f"SMTP send failed: {exc}") from exc


# ------------------ Graph client ------------------

GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]


class GraphApiError(Exception):
    def __init__(self, message: str, status_code: Optional[int] = None):
        super().__init__(message)
        self.status_code = status_code


class RetryableGraphError(GraphApiError):
    pass


@dataclass
class DriveItem:
    id: str
    name: str
    etag: str
    size: int
    last_modified: str
    is_file: bool


class GraphClient:
    def __init__(self, tenant_id: str, client_id: str, client_secret: str) -> None:
        self.app = msal.ConfidentialClientApplication(
            client_id,
            authority=f"https://login.microsoftonline.com/{tenant_id}",
            client_credential=client_secret,
        )

    def _get_token(self) -> str:
        result = self.app.acquire_token_silent(GRAPH_SCOPE, account=None)
        if not result:
            result = self.app.acquire_token_for_client(scopes=GRAPH_SCOPE)
        if "access_token" not in result:
            raise GraphApiError(f"Token acquisition failed: {result}")
        return result["access_token"]

    def _headers(self) -> Dict[str, str]:
        return {"Authorization": f"Bearer {self._get_token()}"}

    def _request(self, method: str, url: str, **kwargs) -> requests.Response:
        headers = kwargs.pop("headers", {})
        merged = {**self._headers(), **headers}
        response = requests.request(method, url, headers=merged, **kwargs)
        if response.status_code in {429, 500, 502, 503, 504}:
            raise RetryableGraphError(f"Retryable status {response.status_code}: {response.text}", response.status_code)
        if not response.ok:
            raise GraphApiError(f"Graph error {response.status_code}: {response.text}", response.status_code)
        return response

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def resolve_site_id(self, site_url: str) -> str:
        parsed = urllib.parse.urlparse(site_url)
        hostname = parsed.hostname
        if not hostname:
            raise GraphApiError("Invalid SHAREPOINT_SITE_URL")
        site_path = parsed.path.rstrip("/")
        url = f"https://graph.microsoft.com/v1.0/sites/{hostname}:{site_path}"
        logging.getLogger(__name__).info("Resolving site id via %s", url)
        resp = self._request("GET", url)
        site_id = resp.json().get("id")
        if not site_id:
            raise GraphApiError("Could not resolve site id")
        return site_id

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def get_drive_id(self, site_id: str, library_name: str) -> str:
        url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
        resp = self._request("GET", url)
        for drive in resp.json().get("value", []):
            if drive.get("name", "").lower() == library_name.lower():
                return drive.get("id")
        raise GraphApiError(f"Drive '{library_name}' not found")

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def ensure_folder(self, drive_id: str, folder_path: str) -> str:
        parts = [p for p in folder_path.split("/") if p]
        parent_id = None
        current_path = ""
        for part in parts:
            current_path = f"{current_path}/{part}" if current_path else part
            url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{urllib.parse.quote(current_path)}"
            try:
                resp = self._request("GET", url)
                parent_id = resp.json().get("id")
                continue
            except GraphApiError:
                create_url = (
                    f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{parent_id}/children"
                    if parent_id
                    else f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root/children"
                )
                payload = {"name": part, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"}
                resp = self._request("POST", create_url, json=payload)
                parent_id = resp.json().get("id")
        if not parent_id:
            raise GraphApiError("Failed to ensure folder")
        return parent_id

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def list_children(self, drive_id: str, folder_path: str) -> List[DriveItem]:
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{urllib.parse.quote(folder_path)}:/children"
        resp = self._request("GET", url)
        items: List[DriveItem] = []
        for itm in resp.json().get("value", []):
            items.append(
                DriveItem(
                    id=itm.get("id"),
                    name=itm.get("name"),
                    etag=itm.get("eTag"),
                    size=int(itm.get("size", 0)),
                    last_modified=itm.get("lastModifiedDateTime", ""),
                    is_file="file" in itm,
                )
            )
        return items

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def download_file(self, drive_id: str, item_id: str, dest_path: Path) -> None:
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
        with self._request("GET", url, stream=True) as resp:
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            with open(dest_path, "wb") as f:
                for chunk in resp.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def upload_file(self, drive_id: str, dest_path: str, content_path: Path) -> str:
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{urllib.parse.quote(dest_path)}:/content"
        headers = {"Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
        with open(content_path, "rb") as f:
            resp = self._request("PUT", url, data=f, headers=headers)
        item_id = resp.json().get("id")
        if not item_id:
            raise GraphApiError(f"Upload failed: {resp.text}")
        return item_id

    @retry(reraise=True, retry=retry_if_exception_type(RetryableGraphError), wait=wait_exponential(min=1, max=30), stop=stop_after_attempt(5))
    def get_submitter_email(self, drive_id: str, item_id: str) -> Optional[str]:
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}?$select=createdBy,lastModifiedBy"
        resp = self._request("GET", url)
        data = resp.json()
        created = data.get("createdBy", {}).get("user", {}) or {}
        modified = data.get("lastModifiedBy", {}).get("user", {}) or {}
        return created.get("email") or modified.get("email")


# ------------------ Watcher ------------------


class Watcher:
    def __init__(self, config: Config):
        self.config = config
        self.db = Database(config.db_path)
        self.graph = GraphClient(config.tenant_id, config.client_id, config.client_secret)
        self.site_id = self.graph.resolve_site_id(config.sharepoint_site_url)
        self.drive_id = self.graph.get_drive_id(self.site_id, config.library_name)
        self.output_folder_id = self.graph.ensure_folder(self.drive_id, config.output_folder)
        self.output_names_lock = threading.Lock()
        self.logger = logging.getLogger(__name__)
        config.temp_dir.mkdir(parents=True, exist_ok=True)

    def run(self) -> None:
        self.logger.info("Starting watcher. Polling every %s seconds", self.config.poll_seconds)
        while True:
            try:
                self.poll_once()
            except Exception as exc:  # noqa: BLE001
                self.logger.error("Poll failed: %s", exc)
            time.sleep(self.config.poll_seconds)

    def poll_once(self) -> None:
        try:
            items = self.graph.list_children(self.drive_id, self.config.incoming_folder)
        except GraphApiError as exc:
            self.logger.error("Unable to list incoming folder '%s': %s", self.config.incoming_folder, exc)
            return
        try:
            output_existing = set(i.name for i in self.graph.list_children(self.drive_id, self.config.output_folder))
        except GraphApiError as exc:
            self.logger.error("Unable to list output folder '%s': %s", self.config.output_folder, exc)
            return
        output_existing |= self.db.all_output_names()

        to_process: List[DriveItem] = []
        for item in items:
            if not item.is_file:
                continue
            self.db.upsert_metadata(
                item_id=item.id,
                etag=item.etag,
                name=item.name,
                last_modified=item.last_modified,
                size=item.size,
            )
            record = self.db.get_item(item.id)
            if record and record.etag == item.etag and record.status in {STATUS_DONE, STATUS_FAILED}:
                continue
            to_process.append(item)

        if not to_process:
            self.logger.info("No new items to process")
            return

        max_workers = max(1, self.config.max_concurrent)
        if max_workers == 1:
            for itm in to_process:
                self._process_wrapper(itm, output_existing)
        else:
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = {executor.submit(self._process_wrapper, itm, output_existing): itm for itm in to_process}
                for fut in as_completed(futures):
                    try:
                        fut.result()
                    except Exception as exc:  # noqa: BLE001
                        self.logger.error("Processing error: %s", exc)

    def _process_wrapper(self, item: DriveItem, output_existing: Set[str]) -> None:
        self.db.set_processing(item.id)
        try:
            self.process_item(item, output_existing)
        except GraphApiError as exc:
            if exc.status_code in (404, 409):
                self.logger.warning("Item %s likely still uploading; will retry next poll", item.name)
                self.db.mark_status(item_id=item.id, status=STATUS_NEW, error=str(exc))
                return
            self.db.mark_status(item_id=item.id, status=STATUS_FAILED, error=str(exc))
            self.logger.error("Graph error for %s: %s", item.name, exc)
        except Exception as exc:  # noqa: BLE001
            self.db.mark_status(item_id=item.id, status=STATUS_FAILED, error=str(exc))
            self.logger.error("Failed processing %s: %s", item.name, exc)

    def process_item(self, item: DriveItem, output_existing: Set[str]) -> None:
        if item.size > self.config.max_file_mb * 1024 * 1024:
            msg = f"File too large: {item.size} bytes (limit {self.config.max_file_mb} MB)"
            self.logger.error(msg)
            self.db.mark_status(item_id=item.id, status=STATUS_FAILED, error=msg)
            return

        temp_dir = self.config.temp_dir / item.id
        temp_dir.mkdir(parents=True, exist_ok=True)
        download_path = temp_dir / item.name

        self.logger.info("Downloading %s", item.name)
        self.graph.download_file(self.drive_id, item.id, download_path)

        conv = convert_to_wav(download_path, self.config.ffmpeg_path)
        trans = transcribe_audio(
            conv.wav_path,
            model_size=self.config.whisper_model_size,
            device=self.config.whisper_device,
            compute_type=self.config.whisper_compute_type,
        )

        submitter_email: Optional[str] = None
        try:
            submitter_email = self.graph.get_submitter_email(self.drive_id, item.id)
        except Exception as exc:  # noqa: BLE001
            self.logger.warning("Could not resolve submitter email for %s: %s", item.name, exc)

        summary_bullets: Optional[List[str]] = None
        if self.config.openai_api_key:
            try:
                summary_bullets = generate_summary(trans.text, self.config.openai_api_key, self.config.openai_model)
            except SummaryError as exc:
                self.logger.warning("Summary generation failed for %s: %s", item.name, exc)
        else:
            self.logger.info("OPENAI_API_KEY not set; skipping summary generation")

        normalized = normalize_base_name(item.name)
        with self.output_names_lock:
            docx_name = unique_docx_name(normalized, item.id, output_existing)
            output_existing.add(docx_name)

        docx_path = temp_dir / docx_name
        create_transcript_docx(
            docx_path,
            original_name=item.name,
            normalized_name=normalized,
            summary_bullets=summary_bullets,
            transcript=trans,
        )

        dest_path = f"{self.config.output_folder}/{docx_name}"
        output_item_id = self.graph.upload_file(self.drive_id, dest_path, docx_path)
        self.db.mark_status(
            item_id=item.id,
            status=STATUS_DONE,
            output_name=docx_name,
            output_item_id=output_item_id,
            error=None,
        )
        self.logger.info("Finished %s -> %s", item.name, docx_name)

        if submitter_email:
            try:
                send_email_with_attachment(
                    config=self.config,
                    to_email=submitter_email,
                    subject=f"Transcript ready: {item.name}",
                    body="Your transcript is attached.",
                    attachment_path=docx_path,
                )
                self.logger.info("Emailed transcript to %s", submitter_email)
            except EmailError as exc:
                self.logger.error("Email send failed for %s: %s", item.name, exc)
        else:
            self.logger.warning("No recipient email found for %s; skipping email", item.name)

        if not self.config.keep_temp_files:
            shutil.rmtree(temp_dir, ignore_errors=True)


# ------------------ CLI ------------------


def main() -> None:
    config = load_config()
    setup_logging(config.log_file)
    required = [config.tenant_id, config.client_id, config.client_secret, config.sharepoint_site_url, config.library_name]
    if not all(required):
        raise SystemExit("Missing required environment variables. Check .env")

    watcher = Watcher(config)
    watcher.run()


if __name__ == "__main__":
    main()

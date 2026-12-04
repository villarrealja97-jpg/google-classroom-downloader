#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Google Classroom Downloader
===========================
Downloads attachments from course materials (courseWorkMaterials),
assignments (courseWork) and announcements, and organizes them into
folders by topic/title.

Resulting structure (example):
    ~/Downloads/Classroom/Mathematics/
        01 - Introduction/
            file1.pdf
            presentation.pptx
        02 - Topic 2/
            ...

If you select several courses at once, a subfolder is created per course.

Portfolio demo version
----------------------
- Folder configuration uses example values: edit it for your courses.
- It does NOT include credentials: `credentials.json` and `token.pickle`
  are NOT part of this repository. They are created on first sign-in
  (see README.md) and must be in .gitignore.
- It contains no real data: no accounts, no courses, no personal paths.

Requirements:
    pip install google-api-python-client google-auth-httplib2 \\
        google-auth-oauthlib
    Optional (PDF conversion on Windows): pip install pywin32
    Optional (cross-platform PDF conversion): LibreOffice
"""

import io
import json
import mimetypes
import os

# Google sometimes returns permissions with equivalent names different from
# the ones requested; without this, oauthlib treats it as an error
# ("Scope has changed").
os.environ["OAUTHLIB_RELAX_TOKEN_SCOPE"] = "1"

import pickle
import re
import shutil
import subprocess
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path

from google.auth.transport.requests import Request
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload

# ----------------------------------------------------------------------------
# CONFIGURATION
# ----------------------------------------------------------------------------
# Destination folder for EACH course. The text is searched (case-insensitive)
# inside the course name in Classroom; the first match wins.
# Edit the keys with words from YOUR courses and the paths with YOUR folders.
# The root can be changed without touching the code with the
# CLASSROOM_DOWNLOAD_ROOT environment variable.
DOWNLOAD_ROOT = Path(os.environ.get(
    "CLASSROOM_DOWNLOAD_ROOT", Path.home() / "Downloads" / "Classroom"))
COURSE_FOLDERS = {
    "MATHEMATICS": DOWNLOAD_ROOT / "Mathematics",
    "HISTORY": DOWNLOAD_ROOT / "History",
}
# Courses that match nothing above go into a subfolder here:
DEFAULT_ROOT = DOWNLOAD_ROOT / "Others"
# True: before downloading, move to "_to_delete" any files of a course that
# ended up by mistake in another course's folder (it deletes nothing).
CLEAN_MISPLACED = True

BASE_DIR = Path(DEFAULT_ROOT)  # reassigned per course in main()

SCRIPT_DIR = Path(__file__).resolve().parent
# OAuth client from Google Cloud Console ("Desktop app" type).
# NOT included in the repo: download it from Google Cloud Console and save
# it as credentials.json next to the script. Never upload it to GitHub.
CREDENTIALS_FILE = SCRIPT_DIR / "credentials.json"
# User access token. Created automatically on first sign-in.
# NEVER share it or upload it to GitHub: it gives access to your Google account.
TOKEN_FILE = SCRIPT_DIR / "token.pickle"
MANIFEST_FILE = BASE_DIR / ".downloaded.json"  # record of what was downloaded

OVERWRITE = False       # True: download again and replace same-name files
NUMBER_FOLDERS = True   # True: "01 - Topic", "02 - Topic"... folders in chronological order
CONVERT_TO_PDF = True   # True: next to each downloaded PPTX/DOCX, also generate its PDF
INCLUDE_ANNOUNCEMENTS = True   # also download announcement attachments
NO_TOPIC_ANNOUNCEMENTS_FOLDER = "Announcements"
MAX_NAME_LEN = 80              # max length of folder/file names

SCOPES = [
    "https://www.googleapis.com/auth/classroom.courses.readonly",
    "https://www.googleapis.com/auth/classroom.topics.readonly",
    "https://www.googleapis.com/auth/classroom.courseworkmaterials.readonly",
    "https://www.googleapis.com/auth/classroom.coursework.me.readonly",
    "https://www.googleapis.com/auth/classroom.coursework.students.readonly",
    "https://www.googleapis.com/auth/classroom.announcements.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

# Export of native Google files
EXPORT_MAP = {
    "application/vnd.google-apps.document": (
        "application/pdf", ".pdf"),
    "application/vnd.google-apps.presentation": (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ".pptx"),
    "application/vnd.google-apps.spreadsheet": (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xlsx"),
    "application/vnd.google-apps.drawing": ("application/pdf", ".pdf"),
}

# Extensions that are downloaded directly when they come as links
DIRECT_EXTS = {
    ".pdf", ".pptx", ".ppt", ".docx", ".doc", ".xlsx", ".xls", ".png", ".jpg",
    ".jpeg", ".gif", ".webp", ".mp3", ".mp4", ".m4a", ".wav", ".zip", ".txt",
}

RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)),
            *(f"LPT{i}" for i in range(1, 10))}

# ----------------------------------------------------------------------------
# UTILITIES
# ----------------------------------------------------------------------------
stats = {"downloaded": 0, "skipped": 0, "links": 0, "errors": 0, "pdf": 0}
failures = []  # list of files that could not be downloaded


def add_failure(folder, name, reason, link=""):
    failures.append({
        "folder": getattr(folder, "name", str(folder)),
        "file": name, "reason": reason, "link": link,
    })


def log(msg):
    print(msg, flush=True)


def sanitize(name, default="Untitled", max_len=MAX_NAME_LEN):
    """Turns text into a valid Windows file/folder name."""
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", (name or "").strip())
    name = re.sub(r"\s+", " ", name).strip(" .")
    if not name:
        name = default
    if name.split(".")[0].upper() in RESERVED:
        name = "_" + name
    if len(name) > max_len:
        stem, ext = os.path.splitext(name)
        if 0 < len(ext) <= 8:
            name = stem[: max_len - len(ext)].rstrip(" .") + ext
        else:
            name = name[:max_len].rstrip(" .")
    return name or default


def execute(request, retries=4):
    """Runs an API request with retries on temporary errors."""
    for attempt in range(retries):
        try:
            return request.execute()
        except HttpError as e:
            status = getattr(e.resp, "status", 0)
            if status in (429, 500, 502, 503, 504) and attempt < retries - 1:
                time.sleep(2 ** attempt)
                continue
            raise


MIME_EXT = {
    "video/mp4": ".mp4", "video/quicktime": ".mov", "video/webm": ".webm",
    "video/x-matroska": ".mkv", "audio/mpeg": ".mp3", "audio/mp4": ".m4a",
    "audio/x-m4a": ".m4a", "audio/wav": ".wav", "application/pdf": ".pdf",
    "image/jpeg": ".jpg", "image/png": ".png", "image/gif": ".gif",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/zip": ".zip", "text/plain": ".txt",
}


def ensure_extension(name, mime):
    """Adds the extension for the file type if the name does not have it."""
    ext = MIME_EXT.get(mime) or mimetypes.guess_extension(mime or "") or ""
    if ext and not name.lower().endswith(ext):
        cur = os.path.splitext(name)[1]
        if not cur or len(cur) > 6 or " " in cur:
            return name + ext
    return name


def fix_missing_extensions(manifest):
    """Renames already downloaded files that ended up without extension (videos)."""
    fixed = 0
    for dp, dn, fn in os.walk(BASE_DIR):
        dn[:] = [d for d in dn if d != "_to_delete"]
        for f in fn:
            p = Path(dp) / f
            if p.suffix or f.startswith("."):
                continue
            try:
                with open(p, "rb") as fh:
                    h = fh.read(16)
            except OSError:
                continue
            ext = ""
            if h[4:8] == b"ftyp":
                brand = h[8:12]
                ext = (".m4a" if brand in (b"M4A ", b"M4B ")
                       else ".mov" if brand == b"qt  " else ".mp4")
            elif h[:4] == b"\x1aE\xdf\xa3":
                ext = ".webm"
            elif h[:4] == b"%PDF":
                ext = ".pdf"
            elif h[:3] == b"ID3":
                ext = ".mp3"
            if not ext:
                continue
            new = p.with_name(p.name + ext)
            if new.exists():
                continue
            try:
                p.rename(new)
            except OSError as e:
                log(f"  ! Could not rename '{p.name}': {e}")
                continue
            for k, v in list(manifest.items()):
                if (BASE_DIR / v) == p:
                    manifest[k] = str(new.relative_to(BASE_DIR))
            fixed += 1
            log(f"  > Renamed: {p.name}  ->  {new.name}")
    if fixed:
        log(f"  Fixed the extension of {fixed} file(s).")


def http_reason(e):
    """Technical reason returned by Google (e.g. cannotDownloadFile)."""
    try:
        data = json.loads(e.content.decode("utf-8"))
        errs = data.get("error", {}).get("errors", [])
        if errs:
            return errs[0].get("reason", "")
    except Exception:
        pass
    return ""


def paginate(method, key, **kwargs):
    """Iterates all pages of an API list() method."""
    token = None
    while True:
        resp = execute(method(pageToken=token, **kwargs))
        for item in resp.get(key, []):
            yield item
        token = resp.get("nextPageToken")
        if not token:
            break


def load_manifest():
    if OVERWRITE:
        return {}  # start from scratch: everything downloads again
    try:
        return json.loads(MANIFEST_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_manifest(manifest):
    try:
        MANIFEST_FILE.parent.mkdir(parents=True, exist_ok=True)
        MANIFEST_FILE.write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as e:
        log(f"  ! Could not save the registry: {e}")


# ----------------------------------------------------------------------------
# AUTHENTICATION
# ----------------------------------------------------------------------------
def authenticate():
    creds = None
    if TOKEN_FILE.exists():
        try:
            with open(TOKEN_FILE, "rb") as f:
                creds = pickle.load(f)
        except Exception:
            creds = None

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except Exception:
                creds = None
        if not creds or not creds.valid:
            if not CREDENTIALS_FILE.exists():
                sys.exit(f"Could not find {CREDENTIALS_FILE}. "
                         "Download it from Google Cloud Console.")
            flow = InstalledAppFlow.from_client_secrets_file(
                str(CREDENTIALS_FILE), SCOPES)
            creds = flow.run_local_server(port=0)
        with open(TOKEN_FILE, "wb") as f:
            pickle.dump(creds, f)
    return creds


# ----------------------------------------------------------------------------
# FILE DOWNLOAD
# ----------------------------------------------------------------------------
def unique_target(folder, filename, source_id, manifest):
    """
    Returns (path, already_downloaded).
    - If the same file (by ID) already exists -> already_downloaded=True.
    - If the name collides with a DIFFERENT file, appends a suffix with the ID.
    """
    key = source_id
    known = manifest.get(key)
    if known:
        p = BASE_DIR / known
        if p.exists() and p.stat().st_size > 0:
            return p, True

    target = folder / filename
    if target.exists() and target.stat().st_size > 0:
        owner = next((k for k, v in manifest.items()
                      if (BASE_DIR / v) == target), None)
        if owner == key:
            return target, True
        if owner is None:
            # Exists on disk with no record: replaced if OVERWRITE, else skipped
            return target, (not OVERWRITE)
        # The name belongs to ANOTHER file from this run: suffix with the ID
        stem, ext = os.path.splitext(filename)
        target = folder / f"{stem} ({sanitize(source_id, max_len=8)}){ext}"
        if target.exists() and target.stat().st_size > 0:
            return target, (not OVERWRITE)
    return target, False


def record(manifest, key, path):
    manifest[key] = str(path.relative_to(BASE_DIR))


# ----------------------------------------------------------------------------
# PDF CONVERSION (installed PowerPoint/Word, or LibreOffice as an alternative)
# ----------------------------------------------------------------------------
_office = {}
_warned = {"pdf": False}
PPT_EXT = (".pptx", ".pptm", ".ppt", ".ppsx")
OFFICE_EXT = PPT_EXT + (".docx", ".doc")


def _convert_com(path, pdf):
    """Converts with Microsoft PowerPoint/Word (requires: pip install pywin32)."""
    try:
        import win32com.client
    except ImportError:
        if not _warned.get("pywin32"):
            _warned["pywin32"] = True
            log("  ! pywin32 not installed (pip install pywin32); will try LibreOffice.")
        return False
    try:
        if path.suffix.lower() in PPT_EXT:
            app = _office.get("ppt") or win32com.client.Dispatch("PowerPoint.Application")
            _office["ppt"] = app
            pres = app.Presentations.Open(str(path), True, False, False)
            try:
                pres.SaveAs(str(pdf), 32)  # 32 = PDF
            finally:
                pres.Close()
        else:
            app = _office.get("word") or win32com.client.Dispatch("Word.Application")
            _office["word"] = app
            app.Visible = False
            app.DisplayAlerts = 0
            doc = app.Documents.Open(str(path), ReadOnly=True)
            try:
                doc.SaveAs(str(pdf), FileFormat=17)  # 17 = PDF
            finally:
                doc.Close(False)
        return pdf.exists() and pdf.stat().st_size > 0
    except Exception as e:
        log(f"    (PowerPoint/Word failed on '{path.name}': {e})")
        return False


def _convert_libreoffice(path, pdf):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.exists(c):
                exe = c
                break
    if not exe:
        return False
    try:
        subprocess.run([exe, "--headless", "--convert-to", "pdf",
                        "--outdir", str(path.parent), str(path)],
                       capture_output=True, timeout=240)
    except Exception:
        return False
    return pdf.exists() and pdf.stat().st_size > 0


def maybe_convert(path, manifest):
    """Generates a PDF next to the PPTX/DOCX. Never stops the script."""
    try:
        if not CONVERT_TO_PDF or path.suffix.lower() not in OFFICE_EXT:
            return
        if path.name.startswith("~$"):
            return
        pdf = path.with_suffix(".pdf")
        if any((BASE_DIR / v) == pdf for v in manifest.values()):
            log(f"  . PDF skipped (a real PDF with that name already exists): {pdf.name}")
            return
        if pdf.exists() and pdf.stat().st_size > 0 and not OVERWRITE:
            return
        if _convert_com(path, pdf) or _convert_libreoffice(path, pdf):
            stats["pdf"] += 1
            log(f"  + PDF generated: {pdf.name}")
        else:
            stats["errors"] += 1
            log(f"  ! Could not convert to PDF: {path.name}")
            if not _warned["pdf"]:
                _warned["pdf"] = True
                log("    Install PowerPoint/Word + 'pip install pywin32', or LibreOffice.")
    except Exception as e:
        log(f"  ! Error converting to PDF: {e}")


def convert_pending(root, manifest):
    """Final sweep: generates the PDF of every PPTX/DOCX in the folder that lacks one."""
    if not CONVERT_TO_PDF:
        return
    log("\n-- Checking pending PDFs --")
    for dp, dn, fn in os.walk(root):
        dn[:] = [d for d in dn if d != "_to_delete"]
        for f in sorted(fn):
            p = Path(dp) / f
            if p.suffix.lower() in OFFICE_EXT:
                maybe_convert(p, manifest)


def close_office():
    for app in _office.values():
        try:
            app.Quit()
        except Exception:
            pass


def download_drive_file(drive, file_id, fallback_title, folder, manifest):
    try:
        meta = execute(drive.files().get(
            fileId=file_id,
            fields="id,name,mimeType,size,shortcutDetails",
            supportsAllDrives=True))
    except HttpError as e:
        status = getattr(e.resp, "status", "?")
        log(f"  ! No access to '{fallback_title}' (HTTP {status}); skipping.")
        stats["errors"] += 1
        add_failure(folder, fallback_title, f"no access (HTTP {status})")
        return False

    mime = meta.get("mimeType", "")

    # Drive shortcuts
    if mime == "application/vnd.google-apps.shortcut":
        target_id = meta.get("shortcutDetails", {}).get("targetId")
        if target_id:
            return download_drive_file(drive, target_id, fallback_title,
                                       folder, manifest)

    if mime == "application/vnd.google-apps.folder":
        log(f"  - '{meta.get('name')}' is a Drive folder; skipping.")
        return

    name = sanitize(meta.get("name") or fallback_title)
    export = EXPORT_MAP.get(mime)

    if export:
        export_mime, ext = export
        if not name.lower().endswith(ext):
            name += ext
    elif mime.startswith("application/vnd.google-apps."):
        log(f"  - '{name}' ({mime}) cannot be exported; skipping.")
        stats["errors"] += 1
        add_failure(folder, name, f"not exportable ({mime})")
        return False

    if not export:
        name = ensure_extension(name, mime)  # e.g. "... Recording" -> ".mp4"

    folder.mkdir(parents=True, exist_ok=True)
    target, exists = unique_target(folder, name, file_id, manifest)
    if exists:
        stats["skipped"] += 1
        log(f"  = Already exists: {target.name}")
        record(manifest, file_id, target)
        maybe_convert(target, manifest)
        return True

    part = target.with_suffix(target.suffix + ".part")
    try:
        if export:
            request = drive.files().export_media(fileId=file_id,
                                                 mimeType=export_mime)
        else:
            request = drive.files().get_media(fileId=file_id,
                                              supportsAllDrives=True)
        with open(part, "wb") as fh:
            downloader = MediaIoBaseDownload(fh, request,
                                             chunksize=5 * 1024 * 1024)
            done = False
            while not done:
                _, done = downloader.next_chunk(num_retries=3)
        os.replace(part, target)
        record(manifest, file_id, target)
        stats["downloaded"] += 1
        log(f"  + Downloaded: {target.name}")
        maybe_convert(target, manifest)
        return True
    except HttpError as e:
        status = getattr(e.resp, "status", "?")
        gr = http_reason(e)
        known = {
            "cannotDownloadFile": "the owner blocked downloading",
            "insufficientFilePermissions": "no permission",
            "fileNotFound": "no access or no longer exists",
            "downloadQuotaExceeded": "Google download limit; retry later",
        }
        if status in (403, 404):
            reason = known.get(gr, "no permission") + (f" [{gr}]" if gr else "")
        else:
            reason = f"HTTP {status}" + (f" [{gr}]" if gr else "")
        log(f"  ! Failed '{name}' ({reason}); skipping.")
        stats["errors"] += 1
        add_failure(folder, name, reason)
        return False
    except Exception as e:
        log(f"  ! Failed '{name}': {e}")
        stats["errors"] += 1
        add_failure(folder, name, f"error: {e}")
        return False
    finally:
        if part.exists():
            try:
                part.unlink()
            except OSError:
                pass


def save_url_shortcut(folder, title, url, manifest):
    """Saves a link as a .url shortcut (opens in the browser)."""
    folder.mkdir(parents=True, exist_ok=True)
    name = sanitize(title or url, default="Link") + ".url"
    key = "url:" + url
    target, exists = unique_target(folder, name, key, manifest)
    if exists:
        stats["skipped"] += 1
        return
    try:
        target.write_text(f"[InternetShortcut]\nURL={url}\n", encoding="utf-8")
        record(manifest, key, target)
        stats["links"] += 1
        log(f"  + Link saved: {target.name}")
    except Exception as e:
        log(f"  ! Could not save the link '{title}': {e}")
        stats["errors"] += 1
        add_failure(folder, title, f"could not save the link: {e}", url)


def download_direct_link(url, title, folder, manifest):
    """Downloads a direct link to a file. Returns True on success."""
    key = "url:" + url
    path = urllib.parse.urlparse(url).path
    ext = os.path.splitext(path)[1].lower()
    filename = sanitize(urllib.parse.unquote(os.path.basename(path)) or title)
    folder.mkdir(parents=True, exist_ok=True)
    target, exists = unique_target(folder, filename, key, manifest)
    if exists:
        stats["skipped"] += 1
        log(f"  = Already exists: {target.name}")
        record(manifest, key, target)
        return True
    part = target.with_suffix(target.suffix + ".part")
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=60) as resp, open(part, "wb") as fh:
            ctype = resp.headers.get_content_type()
            if ctype == "text/html" and ext != ".html":
                raise ValueError("the URL returned a web page, not a file")
            while True:
                chunk = resp.read(1024 * 256)
                if not chunk:
                    break
                fh.write(chunk)
        os.replace(part, target)
        record(manifest, key, target)
        stats["downloaded"] += 1
        log(f"  + Downloaded (link): {target.name}")
        return True
    except Exception as e:
        log(f"  ! Could not download the direct link '{title}': {e}")
        return False
    finally:
        if part.exists():
            try:
                part.unlink()
            except OSError:
                pass


DRIVE_URL_RE = re.compile(
    r"drive\.google\.com/(?:file/d/|open\?id=|uc\?(?:export=download&)?id=)"
    r"([A-Za-z0-9_-]{10,})")
DOCS_URL_RE = re.compile(
    r"docs\.google\.com/(?:document|presentation|spreadsheets)/d/"
    r"([A-Za-z0-9_-]{10,})")


def process_materials(drive, materials, folder, manifest):
    for m in materials or []:
        try:
            if "driveFile" in m:
                df = m["driveFile"].get("driveFile", {})
                if df.get("id"):
                    # If it cannot be downloaded (e.g. a recording without
                    # permission), just skip it; do not save a link.
                    ok = download_drive_file(drive, df["id"],
                                             df.get("title", df["id"]),
                                             folder, manifest)
                    if ok is False and failures:
                        failures[-1]["link"] = df.get("alternateLink", "")
            elif "link" in m:
                link = m["link"]
                url = link.get("url", "")
                title = link.get("title") or url
                match = DRIVE_URL_RE.search(url) or DOCS_URL_RE.search(url)
                ext = os.path.splitext(urllib.parse.urlparse(url).path)[1].lower()
                if match:
                    download_drive_file(drive, match.group(1), title,
                                        folder, manifest)
                elif ext in DIRECT_EXTS:
                    if not download_direct_link(url, title, folder, manifest):
                        save_url_shortcut(folder, title, url, manifest)
                else:
                    save_url_shortcut(folder, title, url, manifest)
            elif "youtubeVideo" in m:
                v = m["youtubeVideo"]
                save_url_shortcut(folder, "YouTube - " + (v.get("title") or v.get("id", "")),
                                  v.get("alternateLink", ""), manifest)
            elif "form" in m:
                f = m["form"]
                save_url_shortcut(folder, "Form - " + (f.get("title") or "form"),
                                  f.get("formUrl", ""), manifest)
        except Exception as e:  # never stop the script because of one attachment
            log(f"  ! Unexpected error on an attachment: {e}")
            stats["errors"] += 1
            add_failure(folder, "(attachment)", f"unexpected error: {e}")


# ----------------------------------------------------------------------------
# MAIN FLOW
# ----------------------------------------------------------------------------
def choose_courses(classroom):
    courses = list(paginate(classroom.courses().list, "courses",
                            courseStates=["ACTIVE"], pageSize=100))
    if not courses:
        sys.exit("No active courses found.")
    log("\nAvailable courses:")
    for i, c in enumerate(courses, 1):
        log(f"  {i}. {c.get('name')}"
            f"{' - ' + c['section'] if c.get('section') else ''}")
    ans = input("\nNumber(s) separated by commas, or Enter for ALL: ").strip()
    if not ans:
        return courses, True
    try:
        idx = [int(x) for x in ans.split(",") if x.strip()]
        chosen = [courses[i - 1] for i in idx]
    except (ValueError, IndexError):
        sys.exit("Invalid selection.")
    return chosen, len(chosen) > 1


def name_from_materials(post_text, materials):
    """
    Folder name for a post without a topic, based on its files:
    1) the first PPTX (without extension), e.g. "Topic 1 Lesson 1"
    2) if there is no PPTX: the post text if it is short and there are
       several files, or the first file that is not a recording
    3) if there are only recordings: the recording name (it carries the date)
    4) if there are no files: the post text
    """
    titles = []
    for m in materials or []:
        df = (m.get("driveFile") or {}).get("driveFile") or {}
        if df.get("title"):
            titles.append(df["title"])

    def is_recording(t):
        tl = t.lower()
        return "recording" in tl or tl.endswith((".mp4", ".mov", ".m4a", ".mp3"))

    stem = lambda t: os.path.splitext(t)[0]
    files = [t for t in titles if not is_recording(t)]
    recs = [t for t in titles if is_recording(t)]
    text = (post_text or "").strip()

    for t in files:
        if t.lower().endswith((".pptx", ".ppt")):
            return stem(t)
    if len(files) >= 2 and 0 < len(text) <= 50:
        return text
    if files:
        return stem(files[0])
    if recs:
        return stem(recs[0])
    return text or "Post"


def process_course(classroom, drive, course, course_root, manifest):
    cid = course["id"]
    log(f"\n=== Course: {course.get('name')} ===")

    # Topic map: topicId -> name
    topics = {}
    try:
        for t in paginate(classroom.courses().topics().list, "topic",
                          courseId=cid, pageSize=100):
            topics[t["topicId"]] = t.get("name", "")
    except HttpError as e:
        log(f"  ! Could not read topics: {e}")

    # 1) Gather every post with attachments
    entries = []

    def collect(label, method, key, default):
        log(f"\n-- Reading {label} --")
        try:
            for item in paginate(method, key, courseId=cid, pageSize=100):
                if not item.get("materials"):
                    continue
                if label == "announcements":
                    text = (item.get("text") or "").strip().splitlines()
                    title = text[0] if text else item.get("id", "announcement")
                else:
                    title = item.get("title") or default
                tid = item.get("topicId")
                sub = None
                if tid in topics:
                    gkey, gname = tid, (topics[tid] or title)
                elif label == "announcements":
                    # Each announcement without a topic = one folder, named after its PPTX
                    gkey = "post:" + str(item.get("id", title))
                    gname = name_from_materials(title, item["materials"])
                else:
                    # Assignment/material without a topic: one folder per post,
                    # named after its PPTX (or PDF); if there are no files, the title
                    gkey = "post:" + str(item.get("id", title))
                    gname = name_from_materials(title, item["materials"])
                entries.append({
                    "time": item.get("creationTime", ""),
                    "gkey": gkey, "gname": gname, "sub": sub,
                    "title": title, "materials": item["materials"],
                })
        except HttpError as e:
            log(f"  ! Could not read {label}: {e}")
            stats["errors"] += 1

    collect("materials", classroom.courses().courseWorkMaterials().list,
            "courseWorkMaterial", "Material")
    collect("assignments", classroom.courses().courseWork().list,
            "courseWork", "Assignment")
    if INCLUDE_ANNOUNCEMENTS:
        collect("announcements", classroom.courses().announcements().list,
                "announcements", "Announcement")

    # 2) Chronological order: the topic with the oldest post goes first
    first_time = {}
    for e in entries:
        first_time[e["gkey"]] = min(first_time.get(e["gkey"], e["time"]), e["time"])
    ordered = sorted(first_time, key=lambda k: first_time[k])
    folder_names = {}
    for i, k in enumerate(ordered, 1):
        base = next(e["gname"] for e in entries if e["gkey"] == k)
        base = sanitize(base, default="Topic")
        folder_names[k] = f"{i:02d} - {base}" if NUMBER_FOLDERS else base

    # 3) Download
    log("\n-- Downloading --")
    used = set()
    for e in sorted(entries, key=lambda x: x["time"]):
        folder = course_root / folder_names[e["gkey"]]
        if e["sub"]:
            folder = folder / e["sub"]
        used.add(folder)
        log(f"[{folder.name}]")
        process_materials(drive, e["materials"], folder, manifest)
        save_manifest(manifest)

    # Remove folders that ended up empty
    for f in used:
        try:
            f.rmdir()  # only works if it is empty
        except OSError:
            pass


def root_for_course(course):
    name = (course.get("name") or "").upper()
    for key, folder in COURSE_FOLDERS.items():
        if key.upper() in name:
            return Path(folder)
    return Path(DEFAULT_ROOT) / sanitize(course.get("name"), default="Course")


def set_base(root):
    global BASE_DIR, MANIFEST_FILE
    BASE_DIR = root
    MANIFEST_FILE = BASE_DIR / ".downloaded.json"


def course_file_ids(classroom, cid):
    """Drive IDs of every attachment of a course."""
    ids = set()

    def add(mats):
        for m in mats or []:
            df = (m.get("driveFile") or {}).get("driveFile") or {}
            if df.get("id"):
                ids.add(df["id"])
            u = (m.get("link") or {}).get("url", "")
            mt = DRIVE_URL_RE.search(u) or DOCS_URL_RE.search(u)
            if mt:
                ids.add(mt.group(1))

    for method, key in (
            (classroom.courses().courseWorkMaterials().list, "courseWorkMaterial"),
            (classroom.courses().courseWork().list, "courseWork"),
            (classroom.courses().announcements().list, "announcements")):
        try:
            for it in paginate(method, key, courseId=cid, pageSize=100):
                add(it.get("materials"))
        except HttpError:
            pass
    return ids


def course_signature(classroom, course):
    """
    (folder names, file titles) of a course, in lowercase.
    Used to recognize which files/folders belong to each course.
    """
    cid = course["id"]
    topics = {}
    try:
        for t in paginate(classroom.courses().topics().list, "topic",
                          courseId=cid, pageSize=100):
            topics[t["topicId"]] = t.get("name", "")
    except HttpError:
        pass
    folders, titles = set(), set()
    sources = (
        ("materials", classroom.courses().courseWorkMaterials().list,
         "courseWorkMaterial", "Material"),
        ("assignments", classroom.courses().courseWork().list,
         "courseWork", "Assignment"),
        ("announcements", classroom.courses().announcements().list,
         "announcements", "Announcement"),
    )
    for label, method, key, default in sources:
        try:
            for item in paginate(method, key, courseId=cid, pageSize=100):
                mats = item.get("materials")
                if not mats:
                    continue
                if label == "announcements":
                    text = (item.get("text") or "").strip().splitlines()
                    title = text[0] if text else item.get("id", "announcement")
                else:
                    title = item.get("title") or default
                tid = item.get("topicId")
                if tid in topics:
                    g = topics[tid] or title
                else:
                    g = name_from_materials(title, mats)
                folders.add(sanitize(g, default="Topic").lower())
                for m in mats:
                    df = (m.get("driveFile") or {}).get("driveFile") or {}
                    if df.get("title"):
                        titles.add(sanitize(df["title"]).lower())
        except HttpError:
            pass
    return folders, titles


def _move_to_trash(path, root, trash):
    try:
        dest = trash / path.relative_to(root)
    except ValueError:
        dest = trash / path.name
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        dest = dest.with_name(dest.stem + "_dup" + dest.suffix)
    shutil.move(str(path), str(dest))


def cleanup_misplaced(classroom, course, all_courses, ids_cache):
    """
    Moves to '<other folder>\\_to_delete' whatever belongs to `course` but
    ended up in another course's folder. It never deletes: you remove
    _to_delete yourself once you confirm.
    """
    my_root = root_for_course(course)
    ids_cache.setdefault(course["id"], course_file_ids(classroom, course["id"]))
    my_ids = ids_cache[course["id"]]
    total = 0

    def sig(c):
        k = ("sig", c["id"])
        if k not in ids_cache:
            ids_cache[k] = course_signature(classroom, c)
        return ids_cache[k]

    for other in all_courses:
        if other["id"] == course["id"]:
            continue
        other_root = root_for_course(other)
        if other_root == my_root or not other_root.exists():
            continue
        ids_cache.setdefault(other["id"], course_file_ids(classroom, other["id"]))
        other_ids = ids_cache[other["id"]]
        trash = other_root / "_to_delete"

        # 1) Subfolder with this course's name (previous run with "ALL")
        sub = other_root / sanitize(course.get("name"), default="Course")
        if sub.is_dir():
            try:
                _move_to_trash(sub, other_root, trash)
                log(f"  > Moved whole folder '{sub.name}' to _to_delete "
                    f"(in {other_root.name})")
                total += 1
            except Exception as e:
                log(f"  ! Could not move '{sub}': {e}")

        # 1b) By NAME (does not depend on the registry): folders and files
        #     that exist in this course but NOT in the other course.
        my_f, my_t = sig(course)
        ot_f, ot_t = sig(other)
        only_f = my_f - ot_f
        only_t = my_t - ot_t
        companions = {os.path.splitext(t)[0] + ".pdf" for t in only_t
                      if t.endswith((".pptx", ".ppt", ".docx", ".doc"))} - ot_t
        strip_num = lambda n: re.sub(r"^\d+\s*-\s*", "", n).strip().lower()

        for d in sorted(x for x in other_root.iterdir()
                        if x.is_dir() and x.name != "_to_delete"):
            if strip_num(d.name) in only_f:
                try:
                    _move_to_trash(d, other_root, trash)
                    total += 1
                    log(f"  > Folder moved to _to_delete: {d.name} "
                        f"(in {other_root.name})")
                except Exception as e:
                    log(f"  ! Could not move '{d.name}': {e}")

        for dp, dn, fn in os.walk(other_root):
            dn[:] = [x for x in dn if x != "_to_delete"]
            for f in fn:
                if f.startswith(".") or f == "errors.txt":
                    continue
                fl = f.lower()
                if fl in companions or any(fl == t or fl.startswith(t + ".")
                                           for t in only_t):
                    p = Path(dp) / f
                    try:
                        _move_to_trash(p, other_root, trash)
                        total += 1
                        log(f"  > Moved to _to_delete: "
                            f"{p.relative_to(other_root)}")
                    except Exception as e:
                        log(f"  ! Could not move '{f}': {e}")

        # 2) Files of this course registered in the other course's folder
        mf = other_root / ".downloaded.json"
        try:
            reg = json.loads(mf.read_text(encoding="utf-8"))
        except Exception:
            reg = {}
        values = set(reg.values())
        moved_ids = []
        for fid, rel in list(reg.items()):
            if fid.startswith("url:") or fid not in my_ids or fid in other_ids:
                continue
            p = other_root / rel
            try:
                if p.exists():
                    _move_to_trash(p, other_root, trash)
                    total += 1
                    log(f"  > Moved to _to_delete: {rel}")
                    pdf = p.with_suffix(".pdf")
                    if (p.suffix.lower() in (".pptx", ".ppt", ".docx", ".doc")
                            and pdf.exists()
                            and str(pdf.relative_to(other_root)) not in values):
                        _move_to_trash(pdf, other_root, trash)
                moved_ids.append(fid)
            except Exception as e:
                log(f"  ! Could not move '{rel}': {e}")
        for fid in moved_ids:
            reg.pop(fid, None)
        if moved_ids:
            try:
                mf.write_text(json.dumps(reg, ensure_ascii=False, indent=2),
                              encoding="utf-8")
            except Exception:
                pass
        # Remove folders that ended up empty (except _to_delete)
        for dp, _dn, _fn in os.walk(other_root, topdown=False):
            p = Path(dp)
            if p == other_root or p == trash or trash in p.parents:
                continue
            try:
                p.rmdir()
            except OSError:
                pass

    if total:
        log(f"  Cleanup: {total} item(s) moved to '_to_delete'.")
    return total


def report_failures():
    """Error summary at the end and full list in errors.txt."""
    if not failures:
        return
    recs = [f for f in failures if "recording" in f["file"].lower()]
    others = [f for f in failures if f not in recs]
    log(f"\nErrors: {len(failures)} -> recordings: {len(recs)} | others: {len(others)}")
    if others:
        log("\nOther files that could NOT be downloaded (open them manually):")
        for f in others:
            log(f"  [{f['folder']}] {f['file']}  ->  {f['reason']}")
            if f["link"]:
                log(f"      {f['link']}")
    try:
        lines = []
        for f in failures:
            lines.append(f"[{f['folder']}] {f['file']}\n"
                         f"    Reason: {f['reason']}\n"
                         f"    Link: {f['link'] or '(no link)'}\n")
        path = BASE_DIR / "errors.txt"
        path.write_text("\n".join(lines), encoding="utf-8")
        log(f"\nFull list at: {path}")
    except Exception as e:
        log(f"  ! Could not write errors.txt: {e}")


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")  # names with non-ASCII characters
    except Exception:
        pass

    creds = authenticate()
    classroom = build("classroom", "v1", credentials=creds,
                      cache_discovery=False)
    drive = build("drive", "v3", credentials=creds, cache_discovery=False)

    courses, _ = choose_courses(classroom)
    all_courses = list(paginate(classroom.courses().list, "courses",
                                courseStates=["ACTIVE"], pageSize=100))
    ids_cache = {}
    roots_used = []

    for course in courses:
        root = root_for_course(course)
        root.mkdir(parents=True, exist_ok=True)
        roots_used.append(root)
        log(f"\n>>> '{course.get('name')}' will be saved in: {root}")

        if CLEAN_MISPLACED:
            try:
                cleanup_misplaced(classroom, course, all_courses, ids_cache)
            except Exception as e:
                log(f"  ! Cleanup failed (continuing): {e}")

        set_base(root)
        manifest = load_manifest()
        try:
            fix_missing_extensions(manifest)
        except Exception as e:
            log(f"  ! Could not fix extensions: {e}")
        try:
            process_course(classroom, drive, course, root, manifest)
        except Exception as e:
            log(f"  ! Error in course '{course.get('name')}': {e}")
            stats["errors"] += 1
        try:
            convert_pending(root, manifest)
        except Exception as e:
            log(f"  ! PDF sweep failed: {e}")
        save_manifest(manifest)
        report_failures()
        failures.clear()

    close_office()
    log("\n" + "=" * 50)
    log(f"Downloaded: {stats['downloaded']} | Already existed: {stats['skipped']} | "
        f"Links: {stats['links']} | PDFs generated: {stats['pdf']} | "
        f"Errors: {stats['errors']}")
    for r in roots_used:
        log(f"Folder: {r}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log("\nInterrupted by the user.")

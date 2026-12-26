import os
import re
import io
import json
import logging
from concurrent.futures import ThreadPoolExecutor
import azure.functions as func
from azure.storage.blob import BlobServiceClient
from docx import Document
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

TAMIL_CHARS = re.compile(r'[\u0B80-\u0BFF]')
LATIN_CHARS = re.compile(r'[A-Za-z]')

def get_drive_service():
    creds_info = json.loads(os.environ["GDRIVE_SERVICE_ACCOUNT_JSON"])
    drive_scope = "".join(["https", "://", "www.", "googleapis", ".com/auth/drive.readonly"])
    creds = service_account.Credentials.from_service_account_info(
        creds_info, scopes=[drive_scope]
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def main(req: func.HttpRequest) -> func.HttpResponse:
    """
    Optimized endpoint called once per Chapter by Azure Logic Apps:
    {
      "book": "John",
      "chapter": 11,
      "chapterFolderId": "1abcXYZ...",
      "overwrite": false
    }
    """
    try:
        data = req.get_json()
        book = data.get("book", "").strip()
        chapter = int(data.get("chapter", 0))
        chapter_folder_id = data.get("chapterFolderId", "").strip()
        overwrite = bool(data.get("overwrite", False))

        if not book or not chapter or not chapter_folder_id:
            return func.HttpResponse(
                json.dumps({"error": "Missing book, chapter, or chapterFolderId"}),
                status_code=400,
                mimetype="application/json"
            )

        conn_str = os.environ["TARGET_STORAGE_CONNECTION"]
        blob_service = BlobServiceClient.from_connection_string(conn_str)
        container_client = blob_service.get_container_client("app-uploads")

        drive = get_drive_service()

        # 1. Verify the chapter folder is accessible to the Service Account
        try:
            folder_meta = drive.files().get(
                fileId=chapter_folder_id,
                fields="id, name, mimeType",
                supportsAllDrives=True
            ).execute()
            logging.info(f"Accessed chapter folder: {folder_meta.get('name')} ({chapter_folder_id})")
        except Exception as auth_err:
            logging.error(f"Cannot access chapterFolderId '{chapter_folder_id}': {auth_err}")
            return func.HttpResponse(
                json.dumps({
                    "error": f"Service Account cannot access folder '{chapter_folder_id}'. Ensure the folder is shared with the service account email.",
                    "details": str(auth_err)
                }),
                status_code=403,
                mimetype="application/json"
            )

        # 2. List all items inside the chapter folder (supports Shared Drives & Shortcuts)
        q_folders = f"'{chapter_folder_id}' in parents and trashed = false"
        raw_items = drive.files().list(
            q=q_folders,
            fields="files(id, name, mimeType, shortcutDetails)",
            pageSize=250,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True
        ).execute().get("files", [])

        logging.info(f"Raw items found in '{folder_meta.get('name')}': {[i['name'] for i in raw_items]}")

        verse_folders = []
        for item in raw_items:
            mime = item.get("mimeType", "")
            if mime == "application/vnd.google-apps.folder":
                verse_folders.append({"id": item["id"], "name": item["name"]})
            elif mime == "application/vnd.google-apps.shortcut":
                target = item.get("shortcutDetails", {})
                if target.get("targetMimeType") == "application/vnd.google-apps.folder":
                    verse_folders.append({"id": target["targetId"], "name": item["name"]})

        chapter_str = f"{book} Chapter {chapter:02d}"
        base_prefix = f"reference/{book}/{chapter_str}"
        summary = {
            "book": book,
            "chapter": chapter,
            "verse_folders_found": len(verse_folders),
            "uploaded": [],
            "skipped": [],
            "needs_review": []
        }

        # 3. Process verse folders concurrently (4 workers)
        with ThreadPoolExecutor(max_workers=4) as executor:
            futures = [
                executor.submit(
                    process_single_verse_folder,
                    vf, book, chapter, base_prefix, container_client, overwrite
                )
                for vf in verse_folders
            ]
            for fut in futures:
                res = fut.result()
                summary["uploaded"].extend(res["uploaded"])
                summary["skipped"].extend(res["skipped"])
                summary["needs_review"].extend(res["needs_review"])

        return func.HttpResponse(
            json.dumps({"status": "success", **summary}),
            status_code=200,
            mimetype="application/json"
        )


    except Exception as e:
        logging.exception("Chapter processing failed")
        return func.HttpResponse(
            json.dumps({"error": str(e)}),
            status_code=500,
            mimetype="application/json"
        )

def is_verse_image(filename: str) -> bool:
    """Returns True for standard verse images (including '_V' suffixes) and False for zapp/whatsapp variants."""
    lower = filename.lower()
    if any(bad in lower for bad in ("zapp", "whatsapp", "status", "story")):
        return False
    return (
            ("verse" in lower)
            or bool(re.search(r'(?:^|[_-])0*\d+\s*v(?:erse)?s?(?:[_.-]|$)', lower))
            or bool(re.search(r'(?:^|[_-])v(?:erse)?s?(?:[_.-]|$)', lower))
    )

def extract_verse_from_filename(filename: str, book: str, chapter: int, valid_verses: list[int]) -> int | None:
    """
    Extracts the specific verse number without confusing the chapter number (e.g., John 11)
    for verse 11:
    - 'John 11-10.mp3'         -> 10
    - 'John11_10.mp3'          -> 10
    - '10_John11.mp3'          -> 10
    - '14verses_John11_14.jpg' -> 14
    - '36v_John03_36.jpg'      -> 36
    """
    stem = os.path.splitext(filename)[0]

    # 1. Leading verse number before 'v', 'verse', or separator (e.g., '36v_...', '10verses_...', '10_John11')
    lead_v = re.match(r'^0*(\d+)(?:\s*v(?:erse)?s?\b|\s*[-_])', stem, re.IGNORECASE)
    if lead_v:
        v = int(lead_v.group(1))
        if v in valid_verses:
            return v

    # 2. Explicit Chapter-Verse separator (e.g., '11-10', '11_10', '11.10', '11:10')
    ch_v = re.search(rf'(?<!\d){chapter}\s*[-_.:]\s*0*(\d+)(?!\d)', stem)
    if ch_v:
        v = int(ch_v.group(1))
        if v in valid_verses:
            return v

    # 3. Strip Book + Chapter prefix/suffix so chapter number (e.g., 11) is never mistaken for verse 11
    cleaned = re.sub(rf'(?i)\b{re.escape(book)}\s*0*{chapter}\b', ' ', stem)
    cleaned = re.sub(rf'(?i)\b0*{chapter}\s*{re.escape(book)}\b', ' ', cleaned)
    cleaned = re.sub(rf'(?i)\bchapter\s*0*{chapter}\b', ' ', cleaned)

    remaining_nums = [int(n) for n in re.findall(r'\d+', cleaned)]
    matching = [n for n in remaining_nums if n in valid_verses]
    if matching:
        return matching[-1]

    return None


def pick_files_by_verse(files: list[dict], book: str, chapter: int, verses: list[int]) -> dict:
    """
    Maps each verse in `verses` to its exact matching mp3, image, and notes document,
    preferring images with 'verse' or '<num>v' in the filename over 'zapp' or other variants.
    """
    per_verse = {v: {"mp3": None, "img": None, "doc": None} for v in verses}
    fallback_mp3 = None
    fallback_img = None
    fallback_doc = None

    for f in files:
        name = f["name"]
        lower = name.lower()
        mime = f.get("mimeType", "")
        size = int(f.get("size", 0))
        v_num = extract_verse_from_filename(name, book, chapter, verses)

        # 1. Audio (.mp3)
        if lower.endswith(".mp3") or mime == "audio/mpeg":
            if not fallback_mp3 or size > int(fallback_mp3.get("size", 0)):
                fallback_mp3 = f
            if v_num in per_verse:
                curr = per_verse[v_num]["mp3"]
                if not curr or size > int(curr.get("size", 0)):
                    per_verse[v_num]["mp3"] = f

        # 2. Images (.jpg/.png/etc.) - strictly prefer filenames containing 'verse' or '<num>v'
        elif mime.startswith("image/") or lower.endswith((".jpg", ".jpeg", ".png", ".webp")):
            has_verse_tag = is_verse_image(name)

            if not fallback_img:
                fallback_img = f
            else:
                fb_has_verse = is_verse_image(fallback_img["name"])
                if (has_verse_tag and not fb_has_verse) or (has_verse_tag == fb_has_verse and size > int(fallback_img.get("size", 0))):
                    fallback_img = f

            if v_num in per_verse:
                curr = per_verse[v_num]["img"]
                if not curr:
                    per_verse[v_num]["img"] = f
                else:
                    curr_has_verse = is_verse_image(curr["name"])
                    if (has_verse_tag and not curr_has_verse) or (has_verse_tag == curr_has_verse and size > int(curr.get("size", 0))):
                        per_verse[v_num]["img"] = f

        # 3. Notes document (.docx / .txt / Google Doc)
        elif mime == "application/vnd.google-apps.document" or lower.endswith((".docx", ".txt")):
            if not fallback_doc or size > int(fallback_doc.get("size", 0)):
                fallback_doc = f
            if v_num in per_verse:
                curr = per_verse[v_num]["doc"]
                if not curr or size > int(curr.get("size", 0)):
                    per_verse[v_num]["doc"] = f

    # Only apply fallback if there is exactly 1 distinct file across the folder
    all_mp3_ids = {f["id"] for f in files if f["name"].lower().endswith(".mp3") or f.get("mimeType") == "audio/mpeg"}
    all_img_ids = {f["id"] for f in files if f.get("mimeType", "").startswith("image/") or f["name"].lower().endswith((".jpg", ".jpeg", ".png", ".webp"))}
    all_doc_ids = {f["id"] for f in files if f.get("mimeType") == "application/vnd.google-apps.document" or f["name"].lower().endswith((".docx", ".txt"))}

    for v in verses:
        if not per_verse[v]["mp3"] and len(all_mp3_ids) == 1:
            per_verse[v]["mp3"] = fallback_mp3
        if not per_verse[v]["img"] and len(all_img_ids) == 1:
            per_verse[v]["img"] = fallback_img
        if not per_verse[v]["doc"] and len(all_doc_ids) == 1:
            per_verse[v]["doc"] = fallback_doc

    return per_verse


def process_single_verse_folder(vf, book, chapter, base_prefix, container_client, overwrite):
    res = {"uploaded": [], "skipped": [], "needs_review": []}
    verses = expand_verse_range(vf["name"])
    if not verses:
        return res

    if not overwrite and all_verses_exist(container_client, base_prefix, verses):
        for v in verses:
            res["skipped"].append(f"{base_prefix}/{v:02d}/all")
        return res

    drive = get_drive_service()
    q_files = f"'{vf['id']}' in parents and trashed = false"
    raw_files = drive.files().list(
        q=q_files,
        fields="files(id, name, mimeType, size, shortcutDetails)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute().get("files", [])

    logging.info(f"Inside '{vf['name']}': {[f['name'] for f in raw_files]}")

    all_items = list(raw_files)
    for item in raw_files:
        if item.get("mimeType") == "application/vnd.google-apps.folder":
            sub_q = f"'{item['id']}' in parents and trashed = false"
            sub_items = drive.files().list(
                q=sub_q,
                fields="files(id, name, mimeType, size, shortcutDetails)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True
            ).execute().get("files", [])
            logging.info(f"Inside '{vf['name']}/{item['name']}': {[f['name'] for f in sub_items]}")
            all_items.extend(sub_items)

    files = []
    for f in all_items:
        if f.get("mimeType") == "application/vnd.google-apps.shortcut":
            target = f.get("shortcutDetails", {})
            files.append({
                "id": target.get("targetId", f["id"]),
                "name": f["name"],
                "mimeType": target.get("targetMimeType", ""),
                "size": f.get("size", 0)
            })
        else:
            files.append(f)

    per_verse = pick_files_by_verse(files, book, chapter, verses)
    logging.info(f"Selected images for '{vf['name']}': { {v: (per_verse[v]['img']['name'] if per_verse[v]['img'] else None) for v in verses} }")

    download_cache = {}
    doc_cache = {}

    def get_bytes(file_meta):
        if not file_meta:
            return None
        fid = file_meta["id"]
        if fid not in download_cache:
            download_cache[fid] = download_drive_file(drive, file_meta)
        return download_cache[fid]

    def get_parsed_doc(file_meta):
        if not file_meta:
            return (None, None, False)
        fid = file_meta["id"]
        if fid not in doc_cache:
            doc_name, doc_bytes = download_drive_doc(drive, file_meta)
            doc_cache[fid] = parse_any_text_file(doc_name, doc_bytes)
        return doc_cache[fid]

    for v in verses:
        v_str = f"{v:02d}"
        v_prefix = f"{base_prefix}/{v_str}"

        v_mp3 = per_verse[v]["mp3"]
        v_img = per_verse[v]["img"]
        v_doc = per_verse[v]["doc"]

        mp3_bytes = get_bytes(v_mp3)
        img_bytes = get_bytes(v_img)
        eng_bytes, tam_bytes, review_flag = get_parsed_doc(v_doc)

        meta = {"needs_review": "true"} if review_flag else None
        if review_flag:
            res["needs_review"].append(v_prefix)

        if mp3_bytes:
            upload_blob(container_client, f"{v_prefix}/{book} {chapter}-{v}.mp3", mp3_bytes, overwrite, res)
        if img_bytes:
            ext = os.path.splitext(v_img["name"])[1].lower() or ".jpg"
            upload_blob(container_client, f"{v_prefix}/{v_str}{ext}", img_bytes, overwrite, res)
        if eng_bytes:
            upload_blob(container_client, f"{v_prefix}/english.docx", eng_bytes, overwrite, res, meta)
        if tam_bytes:
            upload_blob(container_client, f"{v_prefix}/tamil.docx", tam_bytes, overwrite, res, meta)

    return res



def all_verses_exist(container_client, base_prefix: str, verses: list[int]) -> bool:
    for v in verses:
        v_prefix = f"{base_prefix}/{v:02d}/"
        blobs = list(container_client.list_blobs(name_starts_with=v_prefix))
        names = {os.path.basename(b.name) for b in blobs}
        if not {"english.docx", "tamil.docx"}.issubset(names):
            return False
    return True


def download_drive_file(drive, file_meta: dict) -> bytes:
    request = drive.files().get_media(fileId=file_meta["id"], supportsAllDrives=True)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buf.getvalue()


def download_drive_doc(drive, file_meta: dict) -> tuple[str, bytes]:
    if file_meta.get("mimeType") == "application/vnd.google-apps.document":
        request = drive.files().export_media(
            fileId=file_meta["id"],
            mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        buf = io.BytesIO()
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return f"{file_meta['name']}.docx", buf.getvalue()
    return file_meta["name"], download_drive_file(drive, file_meta)


def expand_verse_range(folder_name: str) -> list[int]:
    match = re.search(r'(\d+)\s*[-\u2013to]+\s*(\d+)', folder_name, re.IGNORECASE)
    if match:
        start, end = int(match.group(1)), int(match.group(2))
        return list(range(start, end + 1))
    nums = re.findall(r'\d+', folder_name)
    return [int(nums[0])] if nums else []


def parse_any_text_file(file_name: str, raw_bytes: bytes) -> tuple[bytes, bytes, bool]:
    ext = os.path.splitext(file_name)[1].lower()
    lines = []

    if ext == ".txt":
        for enc in ("utf-8-sig", "utf-8", "utf-16"):
            try:
                text = raw_bytes.decode(enc)
                lines = [line.strip() for line in text.splitlines() if line.strip()]
                break
            except UnicodeDecodeError:
                continue
    elif ext == ".docx":
        src_doc = Document(io.BytesIO(raw_bytes))
        lines = [p.text.strip() for p in src_doc.paragraphs if p.text.strip()]

    eng_lines, tam_lines = [], []

    for line in lines:
        if "WCF DD" in line or "World Christian Fellowship" in line:
            eng_lines.append(line)
            tam_lines.append(line)
            continue

        tamil_count = len(TAMIL_CHARS.findall(line))
        latin_count = len(LATIN_CHARS.findall(line))
        total_alpha = tamil_count + latin_count

        if total_alpha == 0:
            continue

        if (tamil_count / total_alpha) > 0.30:
            tam_lines.append(line)
        else:
            eng_lines.append(line)

    needs_review = (len(eng_lines) == 0 or len(tam_lines) == 0)
    return build_clean_docx(eng_lines), build_clean_docx(tam_lines), needs_review


def build_clean_docx(lines: list[str]) -> bytes:
    doc = Document()
    for line in lines:
        para = doc.add_paragraph()
        parts = re.split(r'(\*[^*]+\*|_[^_]+_)', line)
        for part in parts:
            if not part:
                continue
            if part.startswith('*') and part.endswith('*') and len(part) > 2:
                run = para.add_run(part.strip('*_'))
                run.bold = True
            elif part.startswith('_') and part.endswith('_') and len(part) > 2:
                run = para.add_run(part.strip('_'))
                run.italic = True
            else:
                para.add_run(part)

    stream = io.BytesIO()
    doc.save(stream)
    return stream.getvalue()


def upload_blob(container_client, blob_path: str, data: bytes, overwrite: bool, res: dict, metadata: dict = None):
    blob_client = container_client.get_blob_client(blob_path)
    if not overwrite and blob_client.exists():
        res["skipped"].append(blob_path)
        return
    blob_client.upload_blob(data, overwrite=True, metadata=metadata)
    res["uploaded"].append(blob_path)

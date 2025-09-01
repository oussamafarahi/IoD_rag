# drive_sync.py — Sync Google Drive -> dossier local (robuste)
# - --all (Mon Drive + Drives d'équipe) / --folder <ID|URL> / --shared-with-me
# - Incrémental via manifest JSON
# - Anti-MAX_PATH Windows (raccourci + hash)
# - Ignore dossiers bruyants (.terraform, node_modules, .git, ...)
# - Gros Google Sheets : export CSV par onglet (Sheets API) ou placeholder (--skip-big-sheets)
# - Réseau : retries exponentiels sur erreurs (DNS, disconnect, timeout), chunksize réduit

import os, io, json, argparse, re, hashlib, csv, time, socket
from pathlib import Path
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from googleapiclient.errors import HttpError
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
import http.client  # Add this import for IncompleteRead

# ---- Config ----
SCOPES = [
    "https://www.googleapis.com/auth/drive.readonly",
    "https://www.googleapis.com/auth/spreadsheets.readonly",
]
MANIFEST = "drive_manifest.json"     # état incrémental (id -> {stamp, path})
LONG_PATH_LIMIT = 240                # marge sûre sous Windows
SKIP_DIRS = {'.terraform','node_modules','.git','__pycache__','.venv','.idea','.vscode'}  # case-insensitive
CHUNK_SIZE = 8 * 1024 * 1024         # 8MB (par défaut Google est bcp plus gros)

EXPORTS = {
    "application/vnd.google-apps.document":     ("application/pdf", ".pdf"),
    "application/vnd.google-apps.spreadsheet":  ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"),
    "application/vnd.google-apps.presentation": ("application/pdf", ".pdf"),
    "application/vnd.google-apps.drawing":      ("application/pdf", ".pdf"),
}

INVALID = re.compile(r'[<>:"/\\|?*\x00-\x1F]')

def sanitize(name: str) -> str:
    n = INVALID.sub("_", name).rstrip(" .")
    return n or "_"

def sha10(s: str) -> str:
    return hashlib.sha1(s.encode("utf-8")).hexdigest()[:10]

def split_parts(path_str: str):
    return [p for p in Path(path_str).parts if p not in (os.sep, "", "/")]

def join_parts(parts):
    p = Path(parts[0]) if parts else Path()
    for seg in parts[1:]:
        p = p / seg
    return p

def shorten_relpath(base_out: Path, relpath: Path, is_file: bool) -> Path:
    full = (base_out / relpath)
    if len(str(full)) <= LONG_PATH_LIMIT:
        return relpath
    parts = split_parts(str(relpath))
    if not parts:
        return relpath
    if is_file:
        *dirs, fname = parts
    else:
        dirs, fname = parts, None
    if len(dirs) > 3:
        first, middle, last = dirs[0], dirs[1:-1], dirs[-1]
        tag = "_h_" + sha10("/".join(dirs))
        dirs_short = [first, tag, last]
    else:
        dirs_short = dirs[:]
    rel2 = join_parts(dirs_short + ([fname] if fname else []))
    if len(str(base_out / rel2)) <= LONG_PATH_LIMIT:
        return rel2
    if fname:
        stem, ext = fname, ""
        if "." in fname:
            i = fname.rfind("."); stem, ext = fname[:i], fname[i:]
        stem_short = (stem[:50] + "_" + sha10(fname)) if len(stem) > 50 else (stem + "_" + sha10(fname))
        fname2 = stem_short + ext
        rel3 = join_parts(dirs_short + [fname2])
        if len(str(base_out / rel3)) <= LONG_PATH_LIMIT:
            return rel3
        fname3 = sha10(str(relpath)) + ext
        rel4 = join_parts(dirs_short + [fname3])
        if len(str(base_out / rel4)) <= LONG_PATH_LIMIT:
            return rel4
    tag2 = "_H_" + sha10(str(relpath))
    rel5 = join_parts([dirs_short[0], tag2] + ([fname] if fname else []))
    return rel5

def safe_out_path(base_out: Path, subpath: str, name: str | None) -> Path:
    segs = [sanitize(s) for s in split_parts(subpath)]
    rel = join_parts(segs) if segs else Path()
    is_file = name is not None
    target_rel = (rel / sanitize(name)) if is_file else rel
    return base_out / shorten_relpath(base_out, target_rel, is_file=is_file)

def auth_services():
    creds = None
    if Path("token.json").exists():
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)
        Path("token.json").write_text(creds.to_json(), encoding="utf-8")
    drive = build("drive", "v3", credentials=creds)
    sheets = build("sheets", "v4", credentials=creds)
    return drive, sheets

def load_manifest():
    return json.load(open(MANIFEST, "r", encoding="utf-8")) if Path(MANIFEST).exists() else {}

def save_manifest(m):
    Path(MANIFEST).write_text(json.dumps(m, indent=2, ensure_ascii=False), encoding="utf-8")

def list_children(drive_svc, folder_id, *, shared=False, drive_id=None):
    q = f"'{folder_id}' in parents and trashed=false"
    params = {
        "q": q,
        "fields": "nextPageToken, files(id,name,mimeType,modifiedTime,md5Checksum)",
        "pageSize": 1000,
    }
    if shared:
        params.update({
            "supportsAllDrives": True,
            "includeItemsFromAllDrives": True,
            "corpora": "drive",
            "driveId": drive_id,
        })
    while True:
        resp = drive_svc.files().list(**params).execute()
        for f in resp.get("files", []):
            yield f
        if not resp.get("nextPageToken"):
            break
        params["pageToken"] = resp["nextPageToken"]

def export_sheet_to_csvs(sheets_svc, file_id: str, out_dir: Path, base_name: str):
    out_dir.mkdir(parents=True, exist_ok=True)
    meta = sheets_svc.spreadsheets().get(spreadsheetId=file_id).execute()
    for sh in meta.get("sheets", []):
        title = sh["properties"]["title"]
        rng = f"'{title}'"
        vals = sheets_svc.spreadsheets().values().get(
            spreadsheetId=file_id, range=rng, valueRenderOption="UNFORMATTED_VALUE"
        ).execute().get("values", [])
        safe_title = sanitize(title)
        csv_path = out_dir / f"{base_name}__{safe_title}.csv"
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f); w.writerows(vals)

def write_placeholder(path: Path, reason: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    txt = path.with_suffix(path.suffix + ".SKIPPED.txt")
    txt.write_text(f"Skipped: {reason}\nOriginal target: {path.name}\n", encoding="utf-8")

def _download_with_retries(req, target_path: Path, max_retries: int):
    target_path.parent.mkdir(parents=True, exist_ok=True)
    attempt = 0
    while True:
        try:
            with io.FileIO(target_path, "wb") as fh:
                downloader = MediaIoBaseDownload(fh, req, chunksize=CHUNK_SIZE)
                done = False
                while not done:
                    # num_retries ici = petites relances internes
                    _, done = downloader.next_chunk(num_retries=2)
            return
        except (HttpError, ConnectionResetError, TimeoutError, socket.gaierror, 
                http.client.IncompleteRead, OSError, Exception) as e:
            attempt += 1
            print(f"Download attempt {attempt} failed: {type(e).__name__}: {e}")
            if attempt > max_retries:
                print(f"Failed after {max_retries} attempts, giving up on {target_path.name}")
                raise
            # backoff exponentiel
            wait_time = min(2 ** attempt, 30)
            print(f"Retrying in {wait_time} seconds...")
            time.sleep(wait_time)

def download_file(drive_svc, file, target_path: Path, export_mime: str | None, sheets_svc=None, skip_big_sheets=False, max_retries=5):
    try:
        if export_mime:
            req = drive_svc.files().export_media(fileId=file["id"], mimeType=export_mime)
        else:
            req = drive_svc.files().get_media(fileId=file["id"])
        _download_with_retries(req, target_path, max_retries=max_retries)
        return str(target_path)
    except HttpError as e:
        msg = str(e)
        
        # Si c'est un fichier Google Apps qui ne peut pas être téléchargé directement
        if "fileNotDownloadable" in msg and "Use Export with Docs Editors files" in msg:
            mime = file.get("mimeType", "")
            if mime in EXPORTS:
                # Retry avec export au lieu de download
                export_mime_type, ext = EXPORTS[mime]
                new_target = target_path.with_suffix(ext)
                try:
                    req = drive_svc.files().export_media(fileId=file["id"], mimeType=export_mime_type)
                    _download_with_retries(req, new_target, max_retries=max_retries)
                    return str(new_target)
                except Exception as e2:
                    write_placeholder(target_path, f"Export failed for Google Apps file: {e2}")
                    return str(target_path.parent)
            else:
                write_placeholder(target_path, f"Unsupported Google Apps file type: {mime}")
                return str(target_path.parent)
        
        # Gros Google Sheet -> fallback CSV par onglet
        if ("exportSizeLimitExceeded" in msg and
            file.get("mimeType") == "application/vnd.google-apps.spreadsheet"):
            if skip_big_sheets or sheets_svc is None:
                write_placeholder(target_path, "Google Sheet trop gros (export). Active Sheets API ou relance sans --skip-big-sheets.")
                return str(target_path.parent)
            try:
                out_dir = target_path.parent
                base_name = target_path.stem
                export_sheet_to_csvs(sheets_svc, file["id"], out_dir, base_name)
                return str(out_dir)
            except HttpError as e2:
                if "SERVICE_DISABLED" in str(e2):
                    if skip_big_sheets:
                        write_placeholder(target_path, "Sheets API désactivée et fichier trop gros -> ignoré.")
                        return str(target_path.parent)
                raise
        raise
    except (ConnectionResetError, TimeoutError, socket.gaierror, http.client.IncompleteRead, 
            OSError, Exception) as e:
        # Tous types d'erreurs réseau -> placeholder et on continue
        print(f"Network/IO error for {file.get('name', 'unknown')}: {type(e).__name__}: {e}")
        write_placeholder(target_path, f"Network/IO error: {type(e).__name__}: {e}")
        return str(target_path.parent)

def sync_folder(drive_svc, sheets_svc, folder_id, out_root, manifest, *, subpath="", shared=False, drive_id=None, skip_big_sheets=False, max_retries=5):
    base_out = Path(out_root)
    out_dir = safe_out_path(base_out, subpath, None)
    out_dir.mkdir(parents=True, exist_ok=True)

    for f in list_children(drive_svc, folder_id, shared=shared, drive_id=drive_id):
        fid   = f["id"]
        fname = sanitize(f["name"])
        mime  = f["mimeType"]

        if mime == "application/vnd.google-apps.folder":
            if fname.lower() in SKIP_DIRS:
                continue
            child_sub = os.path.join(subpath, fname) if subpath else fname
            sync_folder(drive_svc, sheets_svc, fid, out_root, manifest,
                        subpath=child_sub, shared=shared, drive_id=drive_id,
                        skip_big_sheets=skip_big_sheets, max_retries=max_retries)
            continue

        # Ignorer les types non supportés
        if (mime.startswith("application/vnd.google-apps.") and 
            mime not in EXPORTS):
            print(f"Skipping unsupported Google Apps file: {fname} ({mime})")
            continue

        md5 = f.get("md5Checksum"); mtime = f.get("modifiedTime")
        stamp = md5 or mtime
        prev = manifest.get(fid)
        if prev and prev.get("stamp") == stamp:
            continue

        export_mime, ext = (EXPORTS[mime] if mime in EXPORTS else (None, ""))
        file_name = fname + ext if ext else fname
        target_path = safe_out_path(base_out, subpath, file_name)

        print(f"Downloading: {fname} ({mime})")
        try:
            path = download_file(drive_svc, f, target_path, export_mime=export_mime,
                                 sheets_svc=sheets_svc, skip_big_sheets=skip_big_sheets,
                                 max_retries=max_retries)
            manifest[fid] = {"stamp": stamp, "path": path}
        except Exception as e:
            print(f"Failed to download {fname}: {type(e).__name__}: {e}")
            # Continue avec les autres fichiers
            continue

def sync_my_drive(drive_svc, sheets_svc, out_root, manifest, **kw):
    sync_folder(drive_svc, sheets_svc, "root", out_root, manifest, shared=False, **kw)

def sync_shared_drives(drive_svc, sheets_svc, out_root, manifest, **kw):
    page_token = None
    while True:
        resp = drive_svc.drives().list(pageSize=100, pageToken=page_token).execute()
        for d in resp.get("drives", []):
            dname = sanitize(d["name"])
            drive_id = d["id"]
            base = os.path.join(out_root, f"_Drives/{dname}")
            sync_folder(drive_svc, sheets_svc, drive_id, base, manifest, shared=True, drive_id=drive_id, **kw)
        page_token = resp.get("nextPageToken")
        if not page_token:
            break

def sync_shared_with_me(drive_svc, sheets_svc, out_root, manifest, **kw):
    params = {
        "q": "sharedWithMe=true and trashed=false",
        "fields": "nextPageToken, files(id,name,mimeType,modifiedTime,md5Checksum)",
        "pageSize": 1000,
        "supportsAllDrives": True,
        "includeItemsFromAllDrives": True,
        "corpora": "user"
    }
    out_dir = safe_out_path(Path(out_root), "_SharedWithMe", None)
    out_dir.mkdir(parents=True, exist_ok=True)
    while True:
        resp = drive_svc.files().list(**params).execute()
        for f in resp.get("files", []):
            fid, mime = f["id"], f["mimeType"]
            md5 = f.get("md5Checksum"); mtime = f.get("modifiedTime")
            stamp = md5 or mtime
            prev = manifest.get(fid)
            if prev and prev.get("stamp") == stamp:
                continue
            target_path = safe_out_path(Path(out_root), "_SharedWithMe", sanitize(f["name"]))
            path = download_file(drive_svc, f, target_path,
                                 export_mime=(EXPORTS[mime][0] if mime in EXPORTS else None),
                                 sheets_svc=sheets_svc, skip_big_sheets=kw.get("skip_big_sheets", False),
                                 max_retries=kw.get("max_retries", 5))
            manifest[fid] = {"stamp": stamp, "path": path}
        if not resp.get("nextPageToken"):
            break
        params["pageToken"] = resp["nextPageToken"]

def normalize_folder_arg(s):
    m = re.search(r"/folders/([A-Za-z0-9_-]+)", s)
    return m.group(1) if m else s

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True, help="Dossier local cible (ex: C:\\R\\D)")
    ap.add_argument("--folder", help="ID de dossier à synchroniser (ou URL /folders/...) ou 'root'")
    ap.add_argument("--all", action="store_true", help="Synchroniser tout: Mon Drive + Drives d'équipe")
    ap.add_argument("--shared-with-me", action="store_true", help="Inclure 'Shared with me'")
    ap.add_argument("--skip-big-sheets", action="store_true", help="Ignorer les très gros Google Sheets (si Sheets API désactivée ou export impossible)")
    ap.add_argument("--max-retries", type=int, default=5, help="Nombre de tentatives par fichier en cas d'erreur réseau")
    args = ap.parse_args()

    if args.folder:
        args.folder = normalize_folder_arg(args.folder)

    drive_svc, sheets_svc = auth_services()
    manifest = load_manifest()

    kw = dict(skip_big_sheets=args.skip_big_sheets, max_retries=args.max_retries)

    if args.all:
        sync_my_drive(drive_svc, sheets_svc, args.out, manifest, **kw)
        sync_shared_drives(drive_svc, sheets_svc, args.out, manifest, **kw)
    elif args.folder:
        try:
            sync_folder(drive_svc, sheets_svc, args.folder, args.out, manifest, shared=False, **kw)
        except Exception:
            sync_folder(drive_svc, sheets_svc, args.folder, args.out, manifest, shared=True, drive_id=args.folder, **kw)
    else:
        raise SystemExit("Choisis --all ou --folder <ID/URL>")

    if args.shared_with_me:
        sync_shared_with_me(drive_svc, sheets_svc, args.out, manifest, **kw)

    save_manifest(manifest)
    print("✅ Sync OK →", args.out)

if __name__ == "__main__":
    main()
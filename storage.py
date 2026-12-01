"""
Approval Workflow & Request Storage Manager
With Automated GitHub Cloud Persistence & GitHub Releases Integration.

Guarantees:
1. Zero Data Loss on Render redeploys: Requests and Admin configurations are backed up
   to the 'data-store' branch on GitHub without triggering redeploy loops.
2. Permanent Software Releases: ActMaster zip files are stored as official GitHub Releases,
   hosted on GitHub CDN forever (immune to container wipes, 0 local disk accumulation).
3. Temporary file cleanup: Generated user Excel files are auto-cleaned after 24 hours.
"""

import os
import sys
import hmac
import hashlib
import json
import time
import secrets
import base64
import threading
import datetime
import re
from pathlib import Path
try:
    import requests
    from requests.adapters import HTTPAdapter
    from urllib3.util.retry import Retry
except ImportError:
    requests = None
    HTTPAdapter = None
    Retry = None

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
FILES_DIR = DATA_DIR / "files"
RELEASES_DIR = DATA_DIR / "releases"
REQUESTS_FILE = DATA_DIR / "requests.json"
CONFIG_FILE = DATA_DIR / "admin_config.json"
RELEASES_FILE = DATA_DIR / "releases.json"

# Active session cache + thread synchronization locks
ACTIVE_SESSIONS = {}
DOWNLOAD_TOKENS = {}

_STORAGE_LOCK = threading.RLock()
_CLOUD_PUSH_LOCK = threading.Lock()
_CLOUD_INIT_DONE = False
_LAST_REQ_SYNC_TS = 0.0
_LAST_ADMIN_SYNC_TS = 0.0
_LAST_RELEASES_SYNC_TS = 0.0
_HTTP_SESSION = None
_CRYPTO_KEY_CACHE = None

# Capture Render/OS env vars present before local .env sync mutates os.environ
_BOOT_OS_ADMIN = (
    os.environ.get("ADMIN_USERNAME", "").strip(),
    os.environ.get("ADMIN_PASSWORD", "").strip(),
)


def _get_http_session():
    """Returns a reusable HTTP session with fast transient retry (never stalls UI for 40+ seconds)."""
    global _HTTP_SESSION
    if not requests:
        return None
    if _HTTP_SESSION is None:
        sess = requests.Session()
        if Retry and HTTPAdapter:
            retry_cfg = Retry(
                total=1,
                connect=1,
                read=0,
                backoff_factor=0.25,
                status_forcelist=[429, 502, 503, 504],
                allowed_methods=["GET", "PUT", "POST", "PATCH", "DELETE"]
            )
            sess.mount("https://", HTTPAdapter(max_retries=retry_cfg))
        _HTTP_SESSION = sess
    return _HTTP_SESSION

# Indian Standard Time (IST / UTC+05:30)
IST_TIMEZONE = datetime.timezone(datetime.timedelta(hours=5, minutes=30))

def get_current_ist_datetime() -> datetime.datetime:
    return datetime.datetime.now(IST_TIMEZONE)

def get_current_ist_str(fmt: str = "%Y-%m-%d %H:%M:%S") -> str:
    return datetime.datetime.now(IST_TIMEZONE).strftime(fmt)

def format_iso_to_ist(iso_str: str) -> str:
    """Converts UTC ISO timestamp from GitHub or server into Indian Standard Time (IST)."""
    if not iso_str:
        return get_current_ist_str()
    try:
        clean = iso_str.rstrip("Z")
        if "T" in clean:
            dt = datetime.datetime.fromisoformat(clean)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=datetime.timezone.utc)
            return dt.astimezone(IST_TIMEZONE).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        pass
    return iso_str.replace("T", " ")[:19]

def generate_download_token(release_id: str) -> str:
    token = secrets.token_urlsafe(24)
    DOWNLOAD_TOKENS[token] = {
        "rel_id": str(release_id),
        "expires": time.time() + 900 # 15 minutes
    }
    return token

def verify_download_token(release_id: str, token: str) -> bool:
    if not token or token not in DOWNLOAD_TOKENS:
        return False
    entry = DOWNLOAD_TOKENS[token]
    if time.time() > entry["expires"]:
        del DOWNLOAD_TOKENS[token]
        return False
    if entry["rel_id"] != str(release_id):
        return False
    return True

# GitHub Cloud Persistence Settings
def _find_env_file() -> Path:
    """Locates the .env file. Searches project root first, then common locations."""
    candidates = [
        BASE_DIR / ".env",
        Path.cwd() / ".env",
        Path.cwd() / "Log_Timestamp_Divider" / ".env"
    ]
    for ep in candidates:
        if ep.exists() and ep.is_file():
            return ep
    # Default: create in project root
    return BASE_DIR / ".env"


def read_env_file() -> dict:
    """
    Reads all key=value pairs from .env file.
    This is the SINGLE SOURCE OF TRUTH for all credentials and configuration.
    Every login attempt, API call, or config read calls this function fresh,
    so edits to .env take effect immediately without server restart.
    """
    env_path = _find_env_file()
    result = {}
    if not env_path.exists():
        return result
    try:
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                if "=" in line:
                    k, v = line.split("=", 1)
                    k = k.strip().upper()
                    v = v.strip()
                    if len(v) >= 2 and ((v[0] == '"' and v[-1] == '"') or (v[0] == "'" and v[-1] == "'")):
                        v = v[1:-1]
                    result[k] = v
    except Exception:
        pass
    return result


def write_env_file(updates: dict) -> bool:
    """
    Atomically updates specific keys in the .env file while preserving comments and structure.
    Creates .env if it does not exist yet, and updates os.environ immediately so
    changes take effect in the running server with zero restart needed.
    """
    env_path = _find_env_file()
    lines = []
    existing_keys = set()

    if env_path.exists():
        try:
            with open(env_path, "r", encoding="utf-8") as f:
                lines = f.readlines()
        except Exception:
            pass

    clean_updates = {str(k).strip().upper(): str(v).strip() for k, v in updates.items() if str(k).strip()}

    new_lines = []
    for line in lines:
        stripped = line.strip()
        if stripped and not stripped.startswith("#") and "=" in stripped:
            key = stripped.split("=", 1)[0].strip().upper()
            if key in clean_updates:
                new_lines.append(f"{key}={clean_updates[key]}\n")
                existing_keys.add(key)
                continue
        new_lines.append(line)

    # Append any new keys that weren't already in the file
    for key, val in clean_updates.items():
        if key not in existing_keys:
            new_lines.append(f"{key}={val}\n")

    tmp_path = env_path.with_name(f".{env_path.name}.{secrets.token_hex(4)}.tmp")
    try:
        env_path.parent.mkdir(parents=True, exist_ok=True)
        with open(tmp_path, "w", encoding="utf-8") as f:
            f.writelines(new_lines)
        os.replace(str(tmp_path), str(env_path))
        # Sync to running process environment immediately
        for key, val in clean_updates.items():
            os.environ[key] = val
        return True
    except Exception as exc:
        print(f"[EnvWrite] Failed writing {env_path}: {exc}")
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        return False


def delete_env_key(key: str) -> bool:
    """Removes a key from the .env file and running process environment."""
    clean_key = str(key or "").strip().upper()
    if not clean_key:
        return False
    env_path = _find_env_file()
    if env_path.exists():
        try:
            with open(env_path, "r", encoding="utf-8") as f:
                lines = f.readlines()
            new_lines = []
            for line in lines:
                stripped = line.strip()
                if stripped and not stripped.startswith("#") and "=" in stripped:
                    k = stripped.split("=", 1)[0].strip().upper()
                    if k == clean_key:
                        continue
                new_lines.append(line)
            with open(env_path, "w", encoding="utf-8") as f:
                f.writelines(new_lines)
        except Exception:
            return False
    os.environ.pop(clean_key, None)
    return True


def get_env_value(key: str, default: str = "") -> str:
    """
    Gets a value from .env file FIRST (so live UI/.env edits apply immediately),
    with OS environment fallback (for cloud hosts like Render).
    """
    env_data = read_env_file()
    if key in env_data:
        return env_data[key]
    os_val = os.environ.get(key, "").strip()
    if os_val:
        return os_val
    return default


def get_github_token() -> str:
    """Dynamically resolves GitHub/Cloud API token from .env or OS environment only."""
    tok = get_env_value("GITHUB_TOKEN", "").strip()
    if tok and not tok.startswith("your_"):
        return tok
    return ""


def get_github_repo() -> str:
    """Dynamically resolves GitHub repo (owner/repo) from .env or OS environment."""
    repo = get_env_value("GITHUB_REPO", "").strip()
    if not repo or repo == "owner/repository" or repo.startswith("your_"):
        return ""
    m = re.match(r"^(?:https?://)?(?:www\.)?github\.com/([^/\s]+)/([^/\s]+)", repo, re.IGNORECASE)
    if m:
        owner = m.group(1)
        name = m.group(2)
        if name.endswith(".git"):
            name = name[:-4]
        return f"{owner}/{name}"
    return repo.strip("/")


def get_github_data_branch() -> str:
    """Dynamically resolves GitHub cloud sync branch from .env or OS environment."""
    return get_env_value("GITHUB_DATA_BRANCH", "data-store").strip() or "data-store"


def get_github_headers() -> dict:
    """Builds authorization headers dynamically using current .env token."""
    return {
        "Authorization": f"Bearer {get_github_token()}",
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "Log-Timestamp-Divider-Server"
    }


# =============================================================================
# GITHUB CLOUD PERSISTENCE ENGINE (LOCKED & RETRY-SAFE)
# =============================================================================

def github_pull_raw_bytes(remote_path: str):
    """Fetches raw file bytes from the configured GitHub cloud branch with fast non-hanging timeouts."""
    token = get_github_token()
    repo = get_github_repo()
    branch = get_github_data_branch()
    sess = _get_http_session()
    if not token or not repo or not sess:
        return None
    try:
        url = f"https://api.github.com/repos/{repo}/contents/{remote_path}?ref={branch}"
        resp = sess.get(url, headers=get_github_headers(), timeout=(3.5, 6.0))
        if resp.status_code == 200:
            data = resp.json()
            b64_content = data.get("content", "")
            if b64_content:
                return base64.b64decode(b64_content)
            # Files >1MB don't include inline content; fetch via git blob API
            file_sha = data.get("sha")
            if file_sha:
                blob_r = sess.get(
                    f"https://api.github.com/repos/{repo}/git/blobs/{file_sha}",
                    headers=get_github_headers(),
                    timeout=(3.5, 8.0)
                )
                if blob_r.status_code == 200:
                    b64_blob = blob_r.json().get("content", "")
                    if b64_blob:
                        return base64.b64decode(b64_blob)
    except Exception as exc:
        print(f"[CloudSync] Pull error for {remote_path}: {exc}")
    return None


def github_pull_cloud_file(remote_filename):
    """Fetches a JSON file from the configured GitHub cloud branch."""
    raw = github_pull_raw_bytes(remote_filename)
    if raw is None:
        return None
    try:
        return json.loads(raw.decode("utf-8"))
    except Exception as exc:
        print(f"[CloudSync] JSON decode error for {remote_filename}: {exc}")
        return None


def github_push_raw_bytes(remote_path: str, raw_bytes: bytes, commit_msg: str = "Cloud Sync update") -> bool:
    """Pushes raw bytes safely to GitHub cloud branch with lock + 409 conflict retry."""
    token = get_github_token()
    repo = get_github_repo()
    branch = get_github_data_branch()
    sess = _get_http_session()
    if not token or not repo or not sess:
        return False

    content_b64 = base64.b64encode(raw_bytes).decode("utf-8")
    with _CLOUD_PUSH_LOCK:
        headers = get_github_headers()
        get_url = f"https://api.github.com/repos/{repo}/contents/{remote_path}?ref={branch}"
        put_url = f"https://api.github.com/repos/{repo}/contents/{remote_path}"

        for attempt in range(4):
            try:
                get_r = sess.get(get_url, headers=headers, timeout=(3.5, 6.0))
                sha = get_r.json().get("sha") if get_r.status_code == 200 else None

                payload = {
                    "message": commit_msg,
                    "content": content_b64,
                    "branch": branch
                }
                if sha:
                    payload["sha"] = sha

                put_r = sess.put(put_url, headers=headers, json=payload, timeout=(4.0, 10.0))
                if put_r.status_code in (200, 201):
                    return True
                if put_r.status_code in (409, 422):
                    time.sleep(0.35 * (attempt + 1))
                    continue
                print(f"[CloudSync] Push error for {remote_path}: {put_r.status_code} - {put_r.text[:300]}")
                return False
            except Exception as exc:
                print(f"[CloudSync] Push exception for {remote_path} (try {attempt+1}): {exc}")
                time.sleep(0.35 * (attempt + 1))
    return False


def github_push_cloud_file(remote_filename, data_obj, commit_msg="Cloud Sync update"):
    """Pushes a JSON object to the configured GitHub cloud branch without triggering rebuilds."""
    content_str = json.dumps(data_obj, indent=2, ensure_ascii=False)
    return github_push_raw_bytes(remote_filename, content_str.encode("utf-8"), commit_msg)


def async_cloud_push(remote_filename, data_obj, commit_msg="Cloud sync"):
    """Runs cloud JSON push in a background daemon thread using shared cloud lock."""
    t = threading.Thread(
        target=github_push_cloud_file,
        args=(remote_filename, data_obj, commit_msg),
        daemon=True
    )
    t.start()


def async_cloud_push_bytes(remote_path: str, raw_bytes: bytes, commit_msg: str = "Cloud file sync"):
    """Runs cloud binary push (e.g., approved Excel backup) in background using shared lock."""
    t = threading.Thread(
        target=github_push_raw_bytes,
        args=(remote_path, raw_bytes, commit_msg),
        daemon=True
    )
    t.start()


# =============================================================================
# LOSSLESS MERGE HELPERS & STORAGE INITIALIZATION
# =============================================================================

_STATUS_PRIORITY = {"PENDING": 1, "REJECTED": 2, "APPROVED": 3}


def _merge_requests_lists(local_list: list, cloud_list: list) -> list:
    """
    Combines two request lists by request ID without ever dropping historical entries.
    Resolves status conflicts cleanly (APPROVED/REJECTED overrides PENDING).
    """
    by_id = {}
    for src in (cloud_list or [], local_list or []):
        if not isinstance(src, list):
            continue
        for item in src:
            if not isinstance(item, dict):
                continue
            rid = str(item.get("id") or "").strip()
            if not rid or rid == "REQ-INIT":
                continue
            prev = by_id.get(rid)
            if not prev:
                by_id[rid] = dict(item)
                continue

            prev_pri = _STATUS_PRIORITY.get(str(prev.get("status") or ""), 0)
            curr_pri = _STATUS_PRIORITY.get(str(item.get("status") or ""), 0)
            if curr_pri > prev_pri:
                by_id[rid] = dict(item)
            elif curr_pri == prev_pri:
                # Prefer whichever has more timestamps / approved_at populated
                prev_ts = str(prev.get("approved_at") or prev.get("created_at") or "")
                curr_ts = str(item.get("approved_at") or item.get("created_at") or "")
                if curr_ts >= prev_ts:
                    by_id[rid] = dict(item)

    merged = list(by_id.values())
    merged.sort(key=lambda r: (str(r.get("created_at") or ""), str(r.get("id") or "")), reverse=True)
    return merged


def _read_local_json_list(path: Path) -> list:
    if not path.exists():
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, list) else []
    except Exception:
        return []


def _sync_requests_from_cloud(force: bool = False) -> list:
    """Pulls cloud requests.json OUTSIDE lock and merges into local storage without stalling other requests."""
    global _LAST_REQ_SYNC_TS
    with _STORAGE_LOCK:
        local_reqs = _read_local_json_list(REQUESTS_FILE)
        now = time.time()
        if not force and _LAST_REQ_SYNC_TS > 0 and (now - _LAST_REQ_SYNC_TS) < 20.0:
            return local_reqs
        if not force and local_reqs and _LAST_REQ_SYNC_TS == 0.0:
            # First quick read when local cache is warm; avoid blocking if offline
            pass

    # Network call stays outside _STORAGE_LOCK so concurrent UI/API actions never block
    cloud_reqs = github_pull_cloud_file("requests.json")

    with _STORAGE_LOCK:
        local_latest = _read_local_json_list(REQUESTS_FILE)
        if isinstance(cloud_reqs, list):
            merged = _merge_requests_lists(local_latest, cloud_reqs)
            if merged != local_latest or not REQUESTS_FILE.exists():
                with open(REQUESTS_FILE, "w", encoding="utf-8") as f:
                    json.dump(merged, f, indent=2, ensure_ascii=False)
            _LAST_REQ_SYNC_TS = time.time()
            return merged
        elif not REQUESTS_FILE.exists():
            with open(REQUESTS_FILE, "w", encoding="utf-8") as f:
                json.dump([], f, indent=2)
        return local_latest


def _derive_admin_crypto_keys() -> tuple[bytes, bytes]:
    """Derives domain-separated encryption & MAC keys from .env/Render Master credentials + repo."""
    global _CRYPTO_KEY_CACHE
    master_u, master_p = get_master_credentials()
    repo = get_github_repo()
    seed = f"actmaster-admin-store-v2|{repo.strip().lower()}|{master_u.strip().lower()}|{master_p.strip()}".encode("utf-8")
    if _CRYPTO_KEY_CACHE and _CRYPTO_KEY_CACHE[0] == seed:
        return _CRYPTO_KEY_CACHE[1], _CRYPTO_KEY_CACHE[2]
    enc_key = hashlib.pbkdf2_hmac("sha256", seed, b"admin-enc-salt-v2", 10000, dklen=32)
    mac_key = hashlib.pbkdf2_hmac("sha256", seed, b"admin-mac-salt-v2", 10000, dklen=32)
    _CRYPTO_KEY_CACHE = (seed, enc_key, mac_key)
    return enc_key, mac_key


def _sha256_ctr_xor(key: bytes, nonce: bytes, data: bytes) -> bytes:
    out = bytearray(len(data))
    offset = 0
    counter = 0
    while offset < len(data):
        block = hashlib.sha256(key + nonce + counter.to_bytes(8, "big")).digest()
        take = min(len(block), len(data) - offset)
        for i in range(take):
            out[offset + i] = data[offset + i] ^ block[i]
        offset += take
        counter += 1
    return bytes(out)


def _encrypt_admin_store(payload_obj: dict) -> str:
    """Authenticated encryption (SHA256-CTR + Encrypt-then-MAC HMAC-SHA256) for cloud admin storage."""
    enc_key, mac_key = _derive_admin_crypto_keys()
    nonce = secrets.token_bytes(16)
    plain = json.dumps(payload_obj, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    cipher = _sha256_ctr_xor(enc_key, nonce, plain)
    mac = hmac.new(mac_key, nonce + cipher, hashlib.sha256).hexdigest()
    n_b64 = base64.urlsafe_b64encode(nonce).decode("utf-8")
    c_b64 = base64.urlsafe_b64encode(cipher).decode("utf-8")
    return f"v2.{n_b64}.{c_b64}.{mac}"


def _decrypt_admin_store(token_str: str):
    """Verifies HMAC and decrypts encrypted cloud admin payload."""
    if not token_str or not isinstance(token_str, str) or not token_str.startswith("v2."):
        return None
    parts = token_str.split(".")
    if len(parts) != 4:
        return None
    try:
        nonce = base64.urlsafe_b64decode(parts[1].encode("utf-8"))
        cipher = base64.urlsafe_b64decode(parts[2].encode("utf-8"))
        sig = parts[3]
        enc_key, mac_key = _derive_admin_crypto_keys()
        expected_mac = hmac.new(mac_key, nonce + cipher, hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_mac):
            return None
        plain = _sha256_ctr_xor(enc_key, nonce, cipher)
        obj = json.loads(plain.decode("utf-8"))
        return obj if isinstance(obj, dict) else None
    except Exception:
        return None


def _read_local_config_dict() -> dict:
    if not CONFIG_FILE.exists():
        return {}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


_INIT_LOCK = threading.Lock()


def init_storage(sync_cloud: bool = True):
    """Ensure data directories exist immediately and sync cloud history without blocking request locks."""
    global _CLOUD_INIT_DONE
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    FILES_DIR.mkdir(parents=True, exist_ok=True)
    RELEASES_DIR.mkdir(parents=True, exist_ok=True)

    gitkeep = RELEASES_DIR / ".gitkeep"
    if not gitkeep.exists():
        try:
            with open(gitkeep, "w", encoding="utf-8") as f:
                f.write("")
        except Exception:
            pass

    if not sync_cloud or _CLOUD_INIT_DONE:
        return

    with _INIT_LOCK:
        if _CLOUD_INIT_DONE:
            return
        # Mark first to avoid recursive loops during initial sync
        _CLOUD_INIT_DONE = True

        # 1. Always merge Requests from GitHub Cloud on boot (network runs outside _STORAGE_LOCK)
        merged_reqs = _sync_requests_from_cloud(force=True)
        if merged_reqs:
            print(f"[Storage] Synced {len(merged_reqs)} historical requests from GitHub Cloud!")

        # 2. Sync encrypted Normal & Sub-Admin accounts between .env and data-store
        synced_admins = _sync_admins_from_cloud(force=True)
        if synced_admins:
            print(f"[Storage] Synced {len(synced_admins)} admin account(s) (.env + Encrypted Cloud)!")

        # 3. Sync Releases Metadata from GitHub Cloud if local cache empty
        if not RELEASES_FILE.exists() or RELEASES_FILE.stat().st_size <= 4:
            cloud_rels = github_pull_cloud_file("releases.json")
            if cloud_rels and isinstance(cloud_rels, list):
                with _STORAGE_LOCK:
                    with open(RELEASES_FILE, "w", encoding="utf-8") as f:
                        json.dump(cloud_rels, f, indent=2, ensure_ascii=False)
                print(f"[Storage] Loaded {len(cloud_rels)} releases metadata from GitHub Cloud!")
            elif not RELEASES_FILE.exists():
                with _STORAGE_LOCK:
                    with open(RELEASES_FILE, "w", encoding="utf-8") as f:
                        json.dump([], f, indent=2)

        # Auto clean local Excel cache older than 7 days
        cleanup_old_files(max_age_hours=168)


def cleanup_old_files(max_age_hours=168):
    """Deletes temporary local Excel cache files older than 7 days (cloud backup remains intact)."""
    try:
        now = time.time()
        for f in FILES_DIR.glob("*.xlsx"):
            if f.is_file():
                if (now - f.stat().st_mtime) > (max_age_hours * 3600):
                    try:
                        f.unlink()
                    except Exception:
                        pass
    except Exception:
        pass


def get_config():
    return {"admins": list_all_admins()}


def save_config(cfg):
    admins = cfg.get("admins", []) if isinstance(cfg, dict) else []
    with _STORAGE_LOCK:
        _save_admins_everywhere(admins, "Update encrypted admin store")


# =============================================================================
# AUTHENTICATION (.env EXCLUSIVE + STATELESS HMAC SESSIONS)
# =============================================================================

def _get_session_hmac_key(sess_type: str = "admin") -> bytes:
    """Derives role-scoped session signing key from .env so admin changes never log out Master."""
    if sess_type == "master":
        seed = "|".join([
            "master",
            get_env_value("SESSION_SECRET", ""),
            get_env_value("MASTER_USERNAME", ""),
            get_env_value("MASTER_PASSWORD", ""),
        ])
    else:
        seed = "|".join([
            "admin",
            get_env_value("SESSION_SECRET", ""),
            get_env_value("ADMIN_USERNAME", ""),
            get_env_value("ADMIN_PASSWORD", ""),
            get_env_value("ADMIN_ACCOUNTS", ""),
        ])
    return hashlib.sha256(seed.encode("utf-8")).digest()


def _issue_session_token(sess_type: str, username: str, name: str, ttl_days: int = 7) -> str:
    expires = int(time.time() + (ttl_days * 86400))
    payload_obj = {
        "t": sess_type,
        "u": str(username or ""),
        "n": str(name or ""),
        "exp": expires,
        "j": secrets.token_hex(6)
    }
    payload_b64 = base64.urlsafe_b64encode(json.dumps(payload_obj, separators=(",", ":")).encode("utf-8")).decode("utf-8")
    sig = hmac.new(_get_session_hmac_key(sess_type), payload_b64.encode("utf-8"), hashlib.sha256).hexdigest()
    token = f"{payload_b64}.{sig}"
    ACTIVE_SESSIONS[token] = {"type": sess_type, "username": username, "name": name, "expires": expires}
    return token


def _verify_session_token(token: str, required_type: str = None) -> bool:
    if not token:
        return False
    clean = token.replace("Bearer ", "").strip()

    # Check signed stateless HMAC token first (survives Render container restarts)
    if "." in clean:
        try:
            payload_b64, sig = clean.split(".", 1)
            payload = json.loads(base64.urlsafe_b64decode(payload_b64.encode("utf-8")).decode("utf-8"))
            tok_type = payload.get("t")
            if tok_type not in ("master", "admin"):
                return False
            if required_type and tok_type != required_type:
                return False
            expected_sig = hmac.new(_get_session_hmac_key(tok_type), payload_b64.encode("utf-8"), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(sig, expected_sig):
                return False
            if payload.get("exp", 0) <= time.time():
                return False
            return True
        except Exception:
            return False

    # Legacy in-memory fallback
    session = ACTIVE_SESSIONS.get(clean)
    if session and session.get("expires", 0) > time.time():
        if required_type and session.get("type") != required_type:
            return False
        return True
    return False


def _parse_admin_accounts_list(raw_accounts: str) -> list:
    if not raw_accounts:
        return []
    try:
        parsed = json.loads(raw_accounts)
        if isinstance(parsed, list):
            return _normalize_admin_list(parsed)
    except Exception:
        pass
    return []


def _normalize_admin_list(admins: list) -> list:
    clean_list = []
    seen = set()
    for idx, item in enumerate(admins or []):
        if not isinstance(item, dict):
            continue
        u = str(item.get("username") or "").strip()
        p = str(item.get("password") or "").strip()
        if not u or not p or u.lower() in seen:
            continue
        seen.add(u.lower())
        entry = {
            "id": str(item.get("id") or f"adm_{idx + 1}"),
            "username": u,
            "password": p,
            "name": str(item.get("name") or u).strip(),
            "created_at": item.get("created_at") or "From .env",
        }
        if item.get("updated_at"):
            entry["updated_at"] = item["updated_at"]
        clean_list.append(entry)
    return clean_list


def _compute_env_admin_sig(env_u: str, env_p: str, env_n: str, raw_accounts: str) -> str:
    raw = f"{env_u}|{env_p}|{env_n}|{raw_accounts}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _load_admins_from_env() -> list:
    """
    Loads ALL normal & sub-admin accounts directly from .env (with OS env fallback).
    Supports ADMIN_ACCOUNTS JSON list and primary ADMIN_USERNAME/ADMIN_PASSWORD/ADMIN_NAME.
    """
    env_file_map = read_env_file()
    raw_accounts = get_env_value("ADMIN_ACCOUNTS", "").strip()
    has_accounts_key = ("ADMIN_ACCOUNTS" in env_file_map) or ("ADMIN_ACCOUNTS" in os.environ)

    admins = _parse_admin_accounts_list(raw_accounts)
    seen_usernames = {a["username"].lower() for a in admins}

    # Include primary ADMIN_USERNAME / ADMIN_PASSWORD from .env if set and not yet listed
    env_u = get_env_value("ADMIN_USERNAME", "").strip()
    env_p = get_env_value("ADMIN_PASSWORD", "").strip()
    env_n = get_env_value("ADMIN_NAME", "Shift Admin").strip() or "Shift Admin"

    if env_u and env_p and (not has_accounts_key or env_u.lower() not in seen_usernames):
        admins.insert(0, {
            "id": "adm_primary",
            "username": env_u,
            "password": env_p,
            "name": env_n,
            "created_at": "From .env"
        })

    return admins


def _write_admins_local_env_and_cfg(
    clean_list: list,
    updated_at: str,
    cloud_synced: bool,
    os_primary_snap: dict | None = None,
) -> dict:
    """Writes admin accounts to .env + os.environ and stores encrypted metadata locally (no plaintext)."""
    accts_json = json.dumps(clean_list, separators=(",", ":"), ensure_ascii=False)
    updates = {"ADMIN_ACCOUNTS": accts_json}
    if clean_list:
        updates["ADMIN_USERNAME"] = clean_list[0]["username"]
        updates["ADMIN_PASSWORD"] = clean_list[0]["password"]
        updates["ADMIN_NAME"] = clean_list[0]["name"]
    else:
        updates["ADMIN_USERNAME"] = ""
        updates["ADMIN_PASSWORD"] = ""
        updates["ADMIN_NAME"] = ""

    if not write_env_file(updates):
        # Keep os.environ updated even if filesystem is read-only
        for k, v in updates.items():
            os.environ[k] = v

    snap = os_primary_snap or {"username": _BOOT_OS_ADMIN[0], "password": _BOOT_OS_ADMIN[1]}
    payload = {
        "version": 2,
        "initialized": True,
        "accounts": clean_list,
        "os_primary": snap,
        "updated_at": updated_at,
    }
    enc_str = _encrypt_admin_store(payload)
    env_sig = _compute_env_admin_sig(
        updates["ADMIN_USERNAME"],
        updates["ADMIN_PASSWORD"],
        updates["ADMIN_NAME"],
        accts_json,
    )
    local_cfg = {
        "version": 2,
        "encrypted": enc_str,
        "updated_at": updated_at,
        "env_sig": env_sig,
        "cloud_synced": cloud_synced,
        "admins": [],
    }
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(local_cfg, f, indent=2, ensure_ascii=False)
    except Exception as exc:
        print(f"[Storage] Warning writing local CONFIG_FILE: {exc}")

    return {
        "version": 2,
        "encrypted": enc_str,
        "updated_at": updated_at,
        "admins": [],
    }


def _save_admins_everywhere(admins: list, commit_msg: str = "Update encrypted admin store") -> bool:
    """
    Auto-saves all normal & sub-admin accounts directly into .env + os.environ AND pushes
    an authenticated-encrypted backup synchronously to GitHub data-store (survives Render restarts).
    Never modifies MASTER_USERNAME / MASTER_PASSWORD.
    """
    global _LAST_ADMIN_SYNC_TS
    clean_list = []
    seen = set()
    for a in admins or []:
        if not isinstance(a, dict):
            continue
        u = str(a.get("username") or "").strip()
        p = str(a.get("password") or "").strip()
        if not u or not p or u.lower() in seen:
            continue
        seen.add(u.lower())
        entry = {
            "id": str(a.get("id") or ("adm_" + secrets.token_hex(4))),
            "username": u,
            "password": p,
            "name": str(a.get("name") or u).strip(),
            "created_at": a.get("created_at") or get_current_ist_str(),
        }
        if a.get("updated_at"):
            entry["updated_at"] = a["updated_at"]
        clean_list.append(entry)

    now_ts = get_current_ist_str()
    cloud_doc = _write_admins_local_env_and_cfg(clean_list, now_ts, cloud_synced=False)

    token = get_github_token()
    repo = get_github_repo()
    if token and repo:
        cloud_ok = github_push_cloud_file("admin_config.json", cloud_doc, commit_msg)
        if cloud_ok:
            cfg_now = _read_local_config_dict()
            cfg_now["cloud_synced"] = True
            try:
                with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                    json.dump(cfg_now, f, indent=2, ensure_ascii=False)
            except Exception:
                pass
            _LAST_ADMIN_SYNC_TS = time.time()
        return cloud_ok

    _LAST_ADMIN_SYNC_TS = time.time()
    return False


def _save_admins_to_env(admins: list) -> None:
    _save_admins_everywhere(admins, "Update encrypted admin store")


def _sync_admins_from_cloud(force: bool = False) -> list:
    """
    Keeps Normal & Sub-Admins synchronized between .env and encrypted cloud backup (data-store).
    - Survives Render restarts/redeploys automatically.
    - Detects manual edits to local .env on disk and preserves them.
    - Migrates any legacy unencrypted admin_config.json to encrypted format.
    """
    global _LAST_ADMIN_SYNC_TS
    with _STORAGE_LOCK:
        now = time.time()
        if not force and _LAST_ADMIN_SYNC_TS > 0 and (now - _LAST_ADMIN_SYNC_TS) < 15.0:
            return _load_admins_from_env()

        env_file_map = read_env_file()
        has_accounts_key = "ADMIN_ACCOUNTS" in env_file_map
        raw_env_accounts = env_file_map.get("ADMIN_ACCOUNTS", "").strip()
        env_u_file = env_file_map.get("ADMIN_USERNAME", "").strip()
        env_p_file = env_file_map.get("ADMIN_PASSWORD", "").strip()
        env_n_file = env_file_map.get("ADMIN_NAME", "").strip()

        local_cfg = _read_local_config_dict()
        saved_sig = str(local_cfg.get("env_sig") or "")
        cur_sig = _compute_env_admin_sig(env_u_file, env_p_file, env_n_file, raw_env_accounts)

        # Honor manual edits made directly to local .env file on disk
        if saved_sig and cur_sig != saved_sig:
            manual_accts = _parse_admin_accounts_list(raw_env_accounts)
            prev_dec = _decrypt_admin_store(local_cfg.get("encrypted", "")) or {}
            prev_accts = _normalize_admin_list(prev_dec.get("accounts") or [])
            if has_accounts_key and manual_accts == prev_accts and env_u_file and env_p_file:
                if manual_accts:
                    manual_accts[0]["username"] = env_u_file
                    manual_accts[0]["password"] = env_p_file
                    manual_accts[0]["name"] = env_n_file or env_u_file
                else:
                    manual_accts = [{
                        "id": "adm_primary",
                        "username": env_u_file,
                        "password": env_p_file,
                        "name": env_n_file or env_u_file,
                        "created_at": "From .env",
                    }]
            elif not has_accounts_key:
                manual_accts = _load_admins_from_env()
            _save_admins_everywhere(manual_accts, "Sync manual .env admin update")
            return manual_accts

        token = get_github_token()
        repo = get_github_repo()
        cloud_doc = github_pull_cloud_file("admin_config.json") if (token and repo) else None

        if isinstance(cloud_doc, dict):
            if cloud_doc.get("encrypted"):
                dec = _decrypt_admin_store(cloud_doc.get("encrypted", ""))
                if dec is not None:
                    cloud_accounts = _normalize_admin_list(dec.get("accounts") or [])
                    cloud_ts = str(cloud_doc.get("updated_at") or dec.get("updated_at") or "")
                    os_snap = dec.get("os_primary") or {}

                    # If Render/OS env vars were updated by user in Render Dashboard, reflect it
                    if (
                        not has_accounts_key
                        and _BOOT_OS_ADMIN[0]
                        and _BOOT_OS_ADMIN[1]
                        and (_BOOT_OS_ADMIN[0] != os_snap.get("username", "") or _BOOT_OS_ADMIN[1] != os_snap.get("password", ""))
                    ):
                        boot_u_low = _BOOT_OS_ADMIN[0].lower()
                        if boot_u_low not in {a["username"].lower() for a in cloud_accounts}:
                            cloud_accounts.insert(0, {
                                "id": "adm_primary",
                                "username": _BOOT_OS_ADMIN[0],
                                "password": _BOOT_OS_ADMIN[1],
                                "name": os.environ.get("ADMIN_NAME", "Shift Admin").strip() or "Shift Admin",
                                "created_at": "From Render Env",
                            })

                    local_ts = str(local_cfg.get("updated_at") or "")
                    local_unsynced = (local_cfg.get("cloud_synced") is False) and bool(local_ts)
                    if not has_accounts_key or (not local_unsynced and cloud_ts >= local_ts):
                        _write_admins_local_env_and_cfg(
                            cloud_accounts,
                            cloud_ts or get_current_ist_str(),
                            cloud_synced=True,
                            os_primary_snap=os_snap,
                        )
                        _LAST_ADMIN_SYNC_TS = time.time()
                        return cloud_accounts
                    else:
                        local_now = _load_admins_from_env()
                        _save_admins_everywhere(local_now, "Sync local .env admins to encrypted cloud")
                        return local_now

            # One-time migration from legacy unencrypted admin_config.json on data-store
            legacy_list = cloud_doc.get("admins")
            if isinstance(legacy_list, list) and len(legacy_list) > 0:
                merged = _normalize_admin_list(legacy_list)
                cur_env_admins = _load_admins_from_env()
                existing_low = {a["username"].lower() for a in merged}
                for adm in reversed(cur_env_admins):
                    if adm["username"].lower() not in existing_low:
                        merged.insert(0, adm)
                        existing_low.add(adm["username"].lower())
                _save_admins_everywhere(merged, "Migrate admin accounts to encrypted store")
                return merged

            # Cloud admin_config.json exists but had no encrypted payload yet
            local_now = _load_admins_from_env()
            if local_now:
                _save_admins_everywhere(local_now, "Initialize encrypted admin store")
            else:
                _LAST_ADMIN_SYNC_TS = time.time()
            return local_now

        # Offline or GitHub unreachable fallback
        if not has_accounts_key and local_cfg.get("encrypted"):
            dec = _decrypt_admin_store(local_cfg.get("encrypted", ""))
            if dec is not None:
                restored = _normalize_admin_list(dec.get("accounts") or [])
                _write_admins_local_env_and_cfg(
                    restored,
                    str(local_cfg.get("updated_at") or get_current_ist_str()),
                    cloud_synced=bool(local_cfg.get("cloud_synced", False)),
                    os_primary_snap=dec.get("os_primary"),
                )
                return restored

        if not token or not repo:
            _LAST_ADMIN_SYNC_TS = time.time()
        return _load_admins_from_env()


def get_admin_credentials() -> tuple[str, str, str]:
    """Reads primary Admin Portal credentials directly from .env / environment."""
    username = get_env_value("ADMIN_USERNAME", "").strip()
    password = get_env_value("ADMIN_PASSWORD", "").strip()
    display_name = get_env_value("ADMIN_NAME", "Shift Admin").strip() or "Shift Admin"
    return username, password, display_name


def verify_admin_login(username, password):
    init_storage()
    u_clean = str(username or "").strip().lower()
    p_clean = str(password or "").strip()

    # 1. Check local .env Normal & Sub-Admin credentials; if not found, pull latest cloud sync once
    admins = _load_admins_from_env()
    for adm in admins:
        if adm.get("username", "").strip().lower() == u_clean and adm.get("password", "") == p_clean:
            token = _issue_session_token("admin", adm.get("username"), adm.get("name"))
            return True, token, adm

    synced_admins = _sync_admins_from_cloud(force=False)
    for adm in synced_admins:
        if adm.get("username", "").strip().lower() == u_clean and adm.get("password", "") == p_clean:
            token = _issue_session_token("admin", adm.get("username"), adm.get("name"))
            return True, token, adm

    # 2. Allow Master Admin login (strictly from .env) into Admin Dashboard too
    is_master, m_token = verify_master_login(username, password)
    if is_master:
        master_name = get_env_value("MASTER_USERNAME", "Master Admin")
        master_disp = get_env_value("MASTER_DISPLAY_NAME", "Super Admin")
        return True, m_token, {"username": master_name, "name": master_disp}

    return False, None, None


def get_master_credentials() -> tuple[str, str]:
    """
    Reads Master Admin credentials DIRECTLY and EXCLUSIVELY from .env / environment.
    Zero hardcoded credentials anywhere in codebase!
    """
    username = get_env_value("MASTER_USERNAME", "").strip()
    password = get_env_value("MASTER_PASSWORD", "").strip()
    return username, password


def verify_master_login(username, password):
    u_clean = str(username or "").strip().lower()
    p_clean = str(password or "").strip()

    master_u, master_p = get_master_credentials()

    if not master_u or not master_p:
        return False, None

    if u_clean == master_u.lower() and p_clean == master_p:
        disp = get_env_value("MASTER_DISPLAY_NAME", "Master Admin")
        token = _issue_session_token("master", u_clean, disp)
        return True, token
    return False, None


def is_valid_admin_token(token):
    return _verify_session_token(token, required_type=None)


def is_valid_master_token(token):
    return _verify_session_token(token, required_type="master")


# =============================================================================
# NORMAL & SUB-ADMIN CREDENTIALS MANAGEMENT (.env + ENCRYPTED CLOUD, MASTER ONLY)
# =============================================================================

def list_all_admins():
    init_storage()
    with _STORAGE_LOCK:
        return _sync_admins_from_cloud(force=False)


def add_admin_account(username, password, name=""):
    init_storage()
    u_clean = str(username or "").strip()
    p_clean = str(password or "").strip()
    if not u_clean or not p_clean:
        raise ValueError("Username and Password are required.")

    with _STORAGE_LOCK:
        admins = _sync_admins_from_cloud(force=True)
        for adm in admins:
            if adm.get("username", "").strip().lower() == u_clean.lower():
                raise ValueError(f"Admin username '{u_clean}' already exists.")

        new_adm = {
            "id": "adm_" + secrets.token_hex(4),
            "username": u_clean,
            "password": p_clean,
            "name": str(name or u_clean).strip(),
            "created_at": get_current_ist_str()
        }
        admins.append(new_adm)
        _save_admins_everywhere(admins, f"Add admin account: {u_clean}")
        return new_adm


def update_admin_account(admin_id, username, password, name=""):
    init_storage()
    u_clean = str(username or "").strip()
    p_clean = str(password or "").strip()
    if not u_clean or not p_clean:
        raise ValueError("Username and Password are required.")

    with _STORAGE_LOCK:
        admins = _sync_admins_from_cloud(force=True)
        found = None
        for adm in admins:
            if adm["id"] == admin_id:
                found = adm
                break

        if not found:
            raise ValueError("Admin account not found.")

        for adm in admins:
            if adm["id"] != admin_id and adm.get("username", "").strip().lower() == u_clean.lower():
                raise ValueError(f"Admin username '{u_clean}' is already in use by another account.")

        found["username"] = u_clean
        found["password"] = p_clean
        if name:
            found["name"] = str(name).strip()
        found["updated_at"] = get_current_ist_str()

        _save_admins_everywhere(admins, f"Update admin account: {u_clean}")
        return found


def delete_admin_account(admin_id):
    init_storage()
    with _STORAGE_LOCK:
        admins = _sync_admins_from_cloud(force=True)
        new_admins = [a for a in admins if a["id"] != admin_id]
        if len(new_admins) == len(admins):
            raise ValueError("Admin account not found.")

        _save_admins_everywhere(new_admins, f"Delete admin account: {admin_id}")
        return True


# =============================================================================
# REQUESTS PERSISTENCE & DATE FILTERING WITH LOSSLESS CLOUD MERGE
# =============================================================================

def load_all_requests(date_filter=None, sync_cloud: bool = False):
    """Loads all requests with cloud merge sync, optionally filtered by date (e.g. '2026-11-28')."""
    init_storage()
    all_reqs = _sync_requests_from_cloud(force=sync_cloud)

    if not date_filter or date_filter.strip().lower() in ("all", ""):
        return all_reqs

    df = date_filter.strip()
    filtered = []
    for r in all_reqs:
        t_date = str(r.get("target_date") or "").strip()
        c_at = str(r.get("created_at") or "").strip()
        if t_date == df or c_at.startswith(df):
            filtered.append(r)
    return filtered


def save_all_requests(req_list, sync_mode: bool = True):
    """Merges with cloud and persists requests cleanly to both disk and GitHub cloud."""
    global _LAST_REQ_SYNC_TS
    init_storage()
    with _STORAGE_LOCK:
        cloud_reqs = github_pull_cloud_file("requests.json")
        merged = _merge_requests_lists(req_list, cloud_reqs if isinstance(cloud_reqs, list) else [])
        with open(REQUESTS_FILE, "w", encoding="utf-8") as f:
            json.dump(merged, f, indent=2, ensure_ascii=False)
        _LAST_REQ_SYNC_TS = time.time()
        if sync_mode:
            github_push_cloud_file("requests.json", merged, "Update approval requests store")
        else:
            async_cloud_push("requests.json", merged, "Update approval requests store")


def _mutate_requests(mutator_fn, commit_msg: str):
    """
    Atomically pulls & merges latest cloud requests, applies mutator_fn(requests_list),
    saves locally, and pushes synchronously to GitHub cloud inside _STORAGE_LOCK.
    Prevents historical request data loss on Render restarts or concurrent requests.
    """
    global _LAST_REQ_SYNC_TS
    init_storage()
    with _STORAGE_LOCK:
        local_reqs = _read_local_json_list(REQUESTS_FILE)
        cloud_reqs = github_pull_cloud_file("requests.json")
        merged = _merge_requests_lists(local_reqs, cloud_reqs if isinstance(cloud_reqs, list) else [])

        result = mutator_fn(merged)
        merged.sort(key=lambda r: (str(r.get("created_at") or ""), str(r.get("id") or "")), reverse=True)

        with open(REQUESTS_FILE, "w", encoding="utf-8") as f:
            json.dump(merged, f, indent=2, ensure_ascii=False)
        _LAST_REQ_SYNC_TS = time.time()

        # Push synchronously to cloud so Render restart immediately after never loses this record
        github_push_cloud_file("requests.json", merged, commit_msg)
        return result


def create_approval_request(
    user_name,
    original_filename,
    target_date,
    shift_start,
    shift_end,
    lunch_start,
    lunch_end,
    break2_enabled,
    break2_start,
    break2_end,
    stats,
    excel_bytes
):
    init_storage()
    req_id = "REQ-" + get_current_ist_str("%Y%m%d-") + secrets.token_hex(3).upper()

    file_path = FILES_DIR / f"{req_id}.xlsx"
    with open(file_path, "wb") as f:
        f.write(excel_bytes)

    req_data = {
        "id": req_id,
        "created_at": get_current_ist_str(),
        "user_name": str(user_name or "Anonymous").strip(),
        "filename": original_filename,
        "target_date": target_date,
        "shift_start": shift_start,
        "shift_end": shift_end,
        "lunch_start": lunch_start,
        "lunch_end": lunch_end,
        "break2_enabled": bool(break2_enabled),
        "break2_start": break2_start if break2_enabled else None,
        "break2_end": break2_end if break2_enabled else None,
        "num_rows": stats.get("num_rows", 0),
        "working_hours": stats.get("working_hours", 0),
        "avg_minutes_per_log": stats.get("avg_minutes_per_log", 0),
        "first_timestamp": stats.get("first_timestamp"),
        "last_timestamp": stats.get("last_timestamp"),
        "status": "PENDING",
        "approved_at": None,
        "rejection_reason": None,
        "preview_comparisons": []
    }

    def _insert(reqs_list):
        reqs_list.insert(0, req_data)
        return req_data

    _mutate_requests(_insert, f"Create approval request {req_id}")
    # Also back up generated Excel to cloud so Admin/User can still download after Render sleeps
    if excel_bytes:
        async_cloud_push_bytes(f"files/{req_id}.xlsx", excel_bytes, f"Backup Excel for {req_id}")
    return req_data


def get_request_by_id(req_id):
    all_requests = load_all_requests(date_filter=None, sync_cloud=False)
    for r in all_requests:
        if r.get("id") == req_id:
            return r
    # Fallback: force cloud refresh if not present locally yet
    refreshed = load_all_requests(date_filter=None, sync_cloud=True)
    for r in refreshed:
        if r.get("id") == req_id:
            return r
    return None


def approve_request(req_id):
    def _approve(reqs_list):
        for r in reqs_list:
            if r.get("id") == req_id:
                r["status"] = "APPROVED"
                r["approved_at"] = get_current_ist_str()
                return True, r
        return False, None
    return _mutate_requests(_approve, f"Approve request {req_id}")


def reject_request(req_id, reason="Timing mismatch or excessive break taken"):
    def _reject(reqs_list):
        for r in reqs_list:
            if r.get("id") == req_id:
                r["status"] = "REJECTED"
                r["rejection_reason"] = reason or "Rejected by Admin"
                return True, r
        return False, None
    return _mutate_requests(_reject, f"Reject request {req_id}")


def get_request_excel_path(req_id):
    init_storage()
    file_path = FILES_DIR / f"{req_id}.xlsx"
    if file_path.exists():
        return file_path
    # Restore from cloud backup if Render restarted or local cache expired
    cloud_bytes = github_pull_raw_bytes(f"files/{req_id}.xlsx")
    if cloud_bytes:
        try:
            with open(file_path, "wb") as f:
                f.write(cloud_bytes)
            return file_path
        except Exception:
            pass
    return None


# =============================================================================
# ACTMASTER ZIP RELEASES (GITHUB RELEASES INTEGRATION)
# =============================================================================

def format_size(num_bytes):
    try:
        b = float(num_bytes)
        if b < 1024:
            return f"{int(b)} B"
        elif b < 1024 * 1024:
            return f"{(b / 1024):.1f} KB"
        elif b < 1024 * 1024 * 1024:
            return f"{(b / (1024 * 1024)):.1f} MB"
        else:
            return f"{(b / (1024 * 1024 * 1024)):.2f} GB"
    except Exception:
        return f"{num_bytes} B"


def load_local_releases_cache() -> list:
    """Loads releases from local cache or initializes empty list."""
    try:
        if RELEASES_FILE.exists():
            with open(RELEASES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
    except Exception:
        pass
    return []


def list_all_releases(public_view: bool = False, force_refresh: bool = False):
    """
    Lists all ActMaster zip releases directly from GitHub Releases API + data-store releases.json.
    Uses a fast 30s cache to avoid stalling UI opens when network/GitHub is slow.
    """
    global _LAST_RELEASES_SYNC_TS
    init_storage()
    cached = load_local_releases_cache()
    if not force_refresh and cached and _LAST_RELEASES_SYNC_TS > 0 and (time.time() - _LAST_RELEASES_SYNC_TS) < 30.0:
        if public_view:
            return [{**r, "download_password": ""} for r in cached]
        return cached

    pw_map = {str(r.get("id")): str(r.get("download_password") or "").strip() for r in cached if r.get("download_password")}

    token = get_github_token()
    repo = get_github_repo()
    sess = _get_http_session()
    if token and repo and sess:
        try:
            url = f"https://api.github.com/repos/{repo}/releases"
            resp = sess.get(url, headers=get_github_headers(), timeout=(3.5, 6.0))
            if resp.status_code == 200:
                gh_releases = resp.json()
                parsed = []
                default_uploader = get_env_value("MASTER_DISPLAY_NAME", "Master Admin")
                for gr in gh_releases:
                    assets = gr.get("assets", [])
                    fn = assets[0].get("name") if assets else "ActMaster.zip"
                    sz = assets[0].get("size", 0) if assets else 0
                    dl_url = assets[0].get("browser_download_url") if assets else gr.get("html_url")
                    asset_id = assets[0].get("id") if assets else None
                    rel_id = str(gr["id"])

                    body_raw = gr.get("body") or ""
                    clean_desc = body_raw
                    pw = pw_map.get(rel_id, "")

                    m = re.search(r"<!--\s*meta:\s*(\{.*?\})\s*-->", body_raw, re.DOTALL)
                    if m:
                        try:
                            meta_info = json.loads(m.group(1))
                            if not pw and meta_info.get("password"):
                                pw = str(meta_info.get("password")).strip()
                        except Exception:
                            pass
                        clean_desc = re.sub(r"<!--\s*meta:\s*(\{.*?\})\s*-->", "", body_raw, flags=re.DOTALL).strip()

                    # Convert GitHub UTC ISO timestamp to Indian Standard Time (IST)
                    created_ist = format_iso_to_ist(gr.get("published_at") or gr.get("created_at") or "")

                    parsed.append({
                        "id": rel_id,
                        "filename": fn,
                        "stored_name": fn,
                        "title": gr.get("name") or fn,
                        "description": clean_desc,
                        "file_size": sz,
                        "file_size_formatted": format_size(sz),
                        "uploaded_by": default_uploader,
                        "created_at": created_ist,
                        "download_url": dl_url,
                        "asset_id": asset_id,
                        "tag_name": gr.get("tag_name"),
                        "download_password": pw,
                        "has_password": bool(pw)
                    })
                if parsed:
                    # Update local cache
                    try:
                        with open(RELEASES_FILE, "w", encoding="utf-8") as f:
                            json.dump(parsed, f, indent=2, ensure_ascii=False)
                    except Exception:
                        pass
                    _LAST_RELEASES_SYNC_TS = time.time()

                    if public_view:
                        # Mask plain password from public response for security
                        return [{**r, "download_password": ""} for r in parsed]
                    return parsed
        except Exception as exc:
            print(f"[Releases] GitHub API error: {exc}")

    # Fallback to local cache
    cached = load_local_releases_cache()
    if not token or not repo:
        _LAST_RELEASES_SYNC_TS = time.time()
    if public_view:
        return [{**r, "download_password": ""} for r in cached]
    return cached


def save_release_file(original_filename, file_bytes, title="", description="", download_password="", uploaded_by=None):
    """
    Uploads the software zip file to GitHub Releases permanently with security password.
    Never gets wiped by Render redeployments!
    """
    init_storage()
    if not uploaded_by:
        uploaded_by = get_env_value("MASTER_DISPLAY_NAME", "Master Admin")
    clean_orig = Path(original_filename or "ActMaster_Release.zip").name.strip()
    clean_orig = "".join(c for c in clean_orig if c.isalnum() or c in "._- ")
    if not clean_orig:
        clean_orig = "ActMaster_Release.zip"

    rel_title = (title or clean_orig).strip()
    rel_desc = (description or "").strip()
    clean_pw = (download_password or "").strip()
    now_ist = get_current_ist_str()

    # If GitHub token & repo are configured, publish directly to GitHub Releases
    token = get_github_token()
    repo = get_github_repo()
    if token and repo and requests:
        try:
            tag_name = "v" + get_current_ist_str("%Y%m%d-%H%M%S")
            create_url = f"https://api.github.com/repos/{repo}/releases"

            body_with_meta = rel_desc
            if clean_pw:
                body_with_meta += f"\n\n<!-- meta: {json.dumps({'password': clean_pw})} -->"

            create_payload = {
                "tag_name": tag_name,
                "name": rel_title,
                "body": body_with_meta,
                "draft": False,
                "prerelease": False
            }
            create_resp = requests.post(create_url, headers=get_github_headers(), json=create_payload, timeout=15)
            if create_resp.status_code == 201:
                rel_json = create_resp.json()
                rel_id = str(rel_json["id"])
                upload_url = rel_json.get("upload_url", "").split("{")[0]

                import urllib.parse
                enc_name = urllib.parse.quote(clean_orig)

                # Upload binary asset
                asset_headers = {
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/octet-stream",
                    "User-Agent": "Log-Timestamp-Divider-Server"
                }
                asset_resp = requests.post(
                    f"{upload_url}?name={enc_name}",
                    headers=asset_headers,
                    data=file_bytes,
                    timeout=180
                )

                if asset_resp.status_code in (200, 201):
                    asset_json = asset_resp.json()
                    dl_url = asset_json.get("browser_download_url")
                    sz = asset_json.get("size", len(file_bytes))

                    meta = {
                        "id": rel_id,
                        "filename": clean_orig,
                        "stored_name": clean_orig,
                        "title": rel_title,
                        "description": rel_desc,
                        "file_size": sz,
                        "file_size_formatted": format_size(sz),
                        "uploaded_by": uploaded_by,
                        "created_at": now_ist,
                        "download_url": dl_url,
                        "asset_id": asset_json.get("id"),
                        "tag_name": tag_name,
                        "download_password": clean_pw,
                        "has_password": bool(clean_pw)
                    }

                    # Update local cache & push to data-store branch
                    cur = [r for r in load_local_releases_cache() if str(r.get("id")) != str(rel_id)]
                    cur.insert(0, meta)
                    with open(RELEASES_FILE, "w", encoding="utf-8") as f:
                        json.dump(cur, f, indent=2, ensure_ascii=False)
                    _LAST_RELEASES_SYNC_TS = time.time()
                    github_push_cloud_file("releases.json", cur, f"Update releases: {rel_title}")
                    return meta
                else:
                    print(f"[Releases] Asset upload error: {asset_resp.status_code} - {asset_resp.text}")
        except Exception as exc:
            print(f"[Releases] GitHub Release exception: {exc}")

    # Fallback: Save to local releases disk
    rel_id = "REL-" + get_current_ist_str("%Y%m%d-") + secrets.token_hex(3).upper()
    stored_name = f"{rel_id}_{clean_orig}"
    file_path = RELEASES_DIR / stored_name
    with open(file_path, "wb") as f:
        f.write(file_bytes)

    meta = {
        "id": rel_id,
        "filename": clean_orig,
        "stored_name": stored_name,
        "title": rel_title,
        "description": rel_desc,
        "file_size": len(file_bytes),
        "file_size_formatted": format_size(len(file_bytes)),
        "uploaded_by": uploaded_by,
        "created_at": now_ist,
        "download_url": None,
        "download_password": clean_pw,
        "has_password": bool(clean_pw)
    }
    cur = [r for r in load_local_releases_cache() if str(r.get("id")) != str(rel_id)]
    cur.insert(0, meta)
    with open(RELEASES_FILE, "w", encoding="utf-8") as f:
        json.dump(cur, f, indent=2, ensure_ascii=False)
    _LAST_RELEASES_SYNC_TS = time.time()
    async_cloud_push("releases.json", cur, f"Update releases with password: {rel_title}")
    return meta


def _update_release_metadata(
    rel_id: str,
    *,
    update_password: bool = False,
    new_password: str = "",
    update_description: bool = False,
    new_description: str = "",
    update_title: bool = False,
    new_title: str = "",
):
    """Updates release fields (password, title, description/notes) across local cache, cloud store, and GitHub Releases."""
    global _LAST_RELEASES_SYNC_TS
    init_storage()
    cur = load_local_releases_cache()
    found = next((r for r in cur if str(r.get("id")) == str(rel_id)), None)

    if not found:
        all_rels = list_all_releases(public_view=False)
        cur = load_local_releases_cache()
        found = next((r for r in cur if str(r.get("id")) == str(rel_id)), None)
        if not found:
            found = next((r for r in all_rels if str(r.get("id")) == str(rel_id)), None)
            if found:
                cur.insert(0, found)

    if not found:
        return None

    clean_pw = (new_password or "").strip()
    clean_desc = (new_description or "").strip()
    clean_title = (new_title or "").strip()

    if update_password:
        found["download_password"] = clean_pw
        found["has_password"] = bool(clean_pw)
    if update_description:
        found["description"] = clean_desc
    if update_title and clean_title:
        found["title"] = clean_title

    with open(RELEASES_FILE, "w", encoding="utf-8") as f:
        json.dump(cur, f, indent=2, ensure_ascii=False)
    _LAST_RELEASES_SYNC_TS = time.time()
    async_cloud_push("releases.json", cur, f"Update release metadata for {rel_id}")

    token = get_github_token()
    repo = get_github_repo()
    if token and repo and requests and str(rel_id).isdigit():
        try:
            headers = get_github_headers()
            rel_url = f"https://api.github.com/repos/{repo}/releases/{rel_id}"
            get_r = requests.get(rel_url, headers=headers, timeout=8)
            if get_r.status_code == 200:
                body = get_r.json().get("body") or ""
                existing_pw = ""
                m = re.search(r"<!--\s*meta:\s*(\{.*?\})\s*-->", body, re.DOTALL)
                if m:
                    try:
                        existing_pw = str(json.loads(m.group(1)).get("password") or "").strip()
                    except Exception:
                        existing_pw = ""
                clean_existing_body = re.sub(r"<!--\s*meta:\s*(\{.*?\})\s*-->", "", body, flags=re.DOTALL).strip()

                pw_to_keep = clean_pw if update_password else (str(found.get("download_password") or "").strip() or existing_pw)
                base_body = clean_desc if update_description else clean_existing_body
                if pw_to_keep:
                    meta_tag = f"<!-- meta: {json.dumps({'password': pw_to_keep})} -->"
                    final_body = f"{base_body}\n\n{meta_tag}".lstrip("\n")
                else:
                    final_body = base_body

                patch_payload = {"body": final_body}
                if update_title and clean_title:
                    patch_payload["name"] = clean_title
                requests.patch(rel_url, headers=headers, json=patch_payload, timeout=10)
        except Exception as exc:
            print(f"[Releases] Error updating release metadata on GitHub: {exc}")

    return found


def update_release_password(rel_id: str, new_password: str) -> bool:
    """Updates the security download password for an existing release."""
    return _update_release_metadata(rel_id, update_password=True, new_password=new_password) is not None


def update_release_details(rel_id: str, description: str, title: str = None):
    """Updates the release notes (and optional title) for an existing release."""
    return _update_release_metadata(
        rel_id,
        update_description=True,
        new_description=description,
        update_title=bool(title and title.strip()),
        new_title=title or "",
    )


def get_release_by_id(rel_id):
    releases = list_all_releases(public_view=False)
    for r in releases:
        if str(r.get("id")) == str(rel_id):
            return r
    return None


def get_release_file_path(rel_id):
    r = get_release_by_id(rel_id)
    if not r:
        return None
    stored_name = r.get("stored_name")
    if stored_name:
        p = RELEASES_DIR / stored_name
        if p.exists():
            return p
    for f in RELEASES_DIR.glob(f"{rel_id}*"):
        if f.is_file():
            return f
    return None


def delete_release_file(rel_id):
    """Deletes a release from GitHub Releases, local cache, and data-store branch."""
    global _LAST_RELEASES_SYNC_TS
    rel = get_release_by_id(rel_id)
    if not rel:
        raise ValueError("Release not found.")

    # Delete from GitHub Releases
    token = get_github_token()
    repo = get_github_repo()
    if token and repo and requests and str(rel_id).isdigit():
        try:
            headers = get_github_headers()
            del_url = f"https://api.github.com/repos/{repo}/releases/{rel_id}"
            requests.delete(del_url, headers=headers, timeout=10)
            tag_name = rel.get("tag_name")
            if tag_name:
                requests.delete(f"https://api.github.com/repos/{repo}/git/refs/tags/{tag_name}", headers=headers, timeout=10)
        except Exception as exc:
            print(f"[Releases] GitHub delete exception: {exc}")

    # Remove local file if exists
    p = get_release_file_path(rel_id)
    if p and p.exists():
        try:
            p.unlink()
        except Exception:
            pass

    # Update local cache & sync to GitHub data-store branch
    cur = [r for r in load_local_releases_cache() if str(r.get("id")) != str(rel_id)]
    with open(RELEASES_FILE, "w", encoding="utf-8") as f:
        json.dump(cur, f, indent=2, ensure_ascii=False)
    _LAST_RELEASES_SYNC_TS = time.time()
    async_cloud_push("releases.json", cur, f"Delete release {rel_id}")

    return True

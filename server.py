#!/usr/bin/env python3
"""
Log Timestamp Divider - Web Server with Approval Workflow & Multi-Admin Management
Features:
1. Public preview (strictly limited to 50 rows).
2. User / Team Member approval submission with Requester Name.
3. Locked download (users CANNOT download until Admin approves).
4. Protected Admin Dashboard with Date-wise filter & live status management.
5. Master Admin Portal to manage Admin accounts, Releases, and .env configuration.
"""

import os
import sys
import json
import base64
import argparse
import webbrowser
import threading
from pathlib import Path
from fastapi import FastAPI, File, UploadFile, Form, Header, HTTPException, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse, FileResponse, RedirectResponse
from fastapi.middleware.cors import CORSMiddleware
import uvicorn
import io

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

# Import core engine & storage
from engine import detect_excel_info, distribute_excel_timestamps
from storage import (
    init_storage,
    verify_admin_login,
    verify_master_login,
    is_valid_admin_token,
    is_valid_master_token,
    list_all_admins,
    add_admin_account,
    update_admin_account,
    delete_admin_account,
    create_approval_request,
    get_request_by_id,
    load_all_requests,
    approve_request,
    reject_request,
    get_request_excel_path,
    list_all_releases,
    save_release_file,
    update_release_password,
    update_release_details,
    generate_download_token,
    verify_download_token,
    get_release_by_id,
    get_release_file_path,
    delete_release_file,
    get_env_value
)

TEMPLATES_DIR = BASE_DIR / "templates"
INDEX_HTML = TEMPLATES_DIR / "index.html"

# Ensure logs flush immediately in cloud environments like Render
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(line_buffering=True)
    except Exception:
        pass

app = FastAPI(title="Log Timestamp Divider with Admin Approval & Master Control", version="2.5.0")

# Prepare directories immediately & warm-sync cloud data in background so server binds port instantly
init_storage(sync_cloud=False)
threading.Thread(target=init_storage, kwargs={"sync_cloud": True}, daemon=True).start()
print("[Server] FastAPI initialized; background cloud warm-sync started.", flush=True)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/health")
def health_check():
    """Fast non-blocking health endpoint for Render checks & instant status probing."""
    return JSONResponse({"ok": True, "status": "healthy"})


@app.get("/", response_class=HTMLResponse)
def serve_index():
    """Serve the primary application page."""
    if not INDEX_HTML.exists():
        return HTMLResponse("<h2>Error: index.html not found!</h2>", status_code=500)
    with open(INDEX_HTML, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read())


@app.post("/api/inspect")
async def inspect_excel(file: UploadFile = File(...), sheet_name: str = Form(None)):
    """Inspects the uploaded Excel file to extract metadata, headers, and row count."""
    try:
        content = await file.read()
        info = await run_in_threadpool(detect_excel_info, content, sheet_name=sheet_name)
        info["filename"] = file.filename
        print(f"[Inspect] {file.filename}: {info.get('total_rows', 0)} rows", flush=True)
        return JSONResponse({"success": True, "data": info})
    except Exception as exc:
        print(f"[Inspect Error] {file.filename}: {exc}", flush=True)
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


@app.post("/api/preview")
async def preview_distribution(
    file: UploadFile = File(...),
    target_date: str = Form(...),
    shift_start: str = Form(...),
    shift_end: str = Form(...),
    lunch_start: str = Form("13:00"),
    lunch_end: str = Form("14:00"),
    break2_enabled: str = Form("false"),
    break2_start: str = Form("16:30"),
    break2_end: str = Form("16:45"),
    sheet_name: str = Form(None),
    timestamp_col: str = Form(None),
    mode: str = Form("natural"),
    start_buffer: int = Form(8),
    end_buffer: int = Form(8),
    apply_theme: str = Form("false"),
    user_name: str = Form("")
):
    """Calculates fast read-only timestamp preview (no workbook rebuild/save) capped at 50 rows."""
    try:
        content = await file.read()
        breaks = [(lunch_start, lunch_end)]
        if break2_enabled.lower() == "true":
            breaks.append((break2_start, break2_end))

        stats, _ = await run_in_threadpool(
            distribute_excel_timestamps,
            file_bytes_or_path=content,
            target_date_str=target_date,
            shift_start_str=shift_start,
            shift_end_str=shift_end,
            breaks_list=breaks,
            sheet_name=sheet_name or None,
            timestamp_col=timestamp_col or None,
            mode=mode,
            start_buffer_minutes=start_buffer,
            end_buffer_minutes=end_buffer,
            apply_light_blue_theme=(apply_theme.lower() == "true"),
            user_name=user_name.strip(),
            preview_only=True
        )

        # Strictly cap preview comparisons to 50 rows max
        stats["preview_comparisons"] = stats.get("preview_comparisons", [])[:50]
        print(f"[Preview] {file.filename}: {stats.get('num_rows', 0)} rows", flush=True)

        return JSONResponse({"success": True, "stats": stats})
    except Exception as exc:
        print(f"[Preview Error] {file.filename}: {exc}", flush=True)
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


@app.post("/api/request-approval")
async def submit_approval_request(
    file: UploadFile = File(...),
    user_name: str = Form(...),
    target_date: str = Form(...),
    shift_start: str = Form(...),
    shift_end: str = Form(...),
    lunch_start: str = Form("13:00"),
    lunch_end: str = Form("14:00"),
    break2_enabled: str = Form("false"),
    break2_start: str = Form("16:30"),
    break2_end: str = Form("16:45"),
    sheet_name: str = Form(None),
    timestamp_col: str = Form(None),
    mode: str = Form("natural"),
    start_buffer: int = Form(8),
    end_buffer: int = Form(8),
    apply_theme: str = Form("false")
):
    """
    User submits their Excel log and shift configuration for Admin approval.
    The file is divided and saved on the server in PENDING state.
    Download is strictly LOCKED until Admin approves.
    """
    clean_user = str(user_name or "").strip()
    if not clean_user:
        return JSONResponse({"success": False, "error": "Please provide your Name."}, status_code=400)

    try:
        content = await file.read()
        breaks = [(lunch_start, lunch_end)]
        has_break2 = (break2_enabled.lower() == "true")
        if has_break2:
            breaks.append((break2_start, break2_end))

        stats, out_bytes = await run_in_threadpool(
            distribute_excel_timestamps,
            file_bytes_or_path=content,
            target_date_str=target_date,
            shift_start_str=shift_start,
            shift_end_str=shift_end,
            breaks_list=breaks,
            sheet_name=sheet_name or None,
            timestamp_col=timestamp_col or None,
            mode=mode,
            start_buffer_minutes=start_buffer,
            end_buffer_minutes=end_buffer,
            apply_light_blue_theme=(apply_theme.lower() == "true"),
            user_name=clean_user
        )

        req_data = await run_in_threadpool(
            create_approval_request,
            user_name=clean_user,
            original_filename=file.filename,
            target_date=target_date,
            shift_start=shift_start,
            shift_end=shift_end,
            lunch_start=lunch_start,
            lunch_end=lunch_end,
            break2_enabled=has_break2,
            break2_start=break2_start,
            break2_end=break2_end,
            stats=stats,
            excel_bytes=out_bytes
        )
        print(f"[Submit] {req_data.get('id')} user={clean_user} rows={stats.get('num_rows', 0)}", flush=True)

        return JSONResponse({"success": True, "request": req_data})
    except Exception as exc:
        print(f"[Submit Error] user={clean_user} file={file.filename}: {exc}", flush=True)
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


@app.get("/api/request-status/{request_id}")
def check_request_status(request_id: str):
    """Returns the current approval status for a given Request ID."""
    req = get_request_by_id(request_id)
    if not req:
        return JSONResponse({"success": False, "error": "Request ID not found."}, status_code=404)
    return JSONResponse({
        "success": True,
        "id": req["id"],
        "status": req["status"],
        "user_name": req["user_name"],
        "approved_at": req.get("approved_at"),
        "rejection_reason": req.get("rejection_reason"),
        "can_download": (req["status"] == "APPROVED")
    })


@app.get("/api/download-approved/{request_id}")
def download_approved_file(request_id: str):
    """
    Downloads the modified Excel file ONLY IF status is APPROVED.
    Strictly blocked if status is PENDING or REJECTED.
    """
    req = get_request_by_id(request_id)
    if not req:
        raise HTTPException(status_code=404, detail="Request not found.")

    if req["status"] != "APPROVED":
        raise HTTPException(
            status_code=403,
            detail="Download Locked! This request is not approved by Admin. Please contact Admin for approval."
        )

    file_path = get_request_excel_path(request_id)
    if not file_path or not file_path.exists():
        raise HTTPException(status_code=404, detail="Generated Excel file not found on server.")

    orig_stem = Path(req.get("filename", "log")).stem
    target_date = req.get("target_date", "divided")
    download_name = f"{orig_stem}_approved_{target_date}.xlsx"

    return FileResponse(
        path=str(file_path),
        filename=download_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# =============================================================================
# ADMIN DASHBOARD API
# =============================================================================

@app.post("/api/admin/login")
def admin_login(username: str = Form(...), password: str = Form(...)):
    """Verifies admin credentials and returns session token."""
    ok, token, adm_info = verify_admin_login(username.strip(), password.strip())
    if not ok:
        return JSONResponse({"success": False, "error": "Invalid Admin Username or Password."}, status_code=401)
    return JSONResponse({"success": True, "token": token, "admin": adm_info})


@app.get("/api/admin/requests")
def admin_get_requests(
    date: str = None,
    refresh: int = 0,
    authorization: str = Header(None),
    x_admin_token: str = Header(None)
):
    """Returns compact requests for Admin inspection (fast cached local/TTL sync unless refresh=1)."""
    token = x_admin_token or authorization
    if not is_valid_admin_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Please login as Admin."}, status_code=401)
    reqs = load_all_requests(date_filter=date, sync_cloud=bool(refresh))
    compact_reqs = [{k: v for k, v in r.items() if k != "preview_comparisons"} for r in reqs]
    return JSONResponse({"success": True, "requests": compact_reqs})


@app.post("/api/admin/approve/{request_id}")
def admin_approve_request(request_id: str, authorization: str = Header(None), x_admin_token: str = Header(None)):
    """Admin approves a request."""
    token = x_admin_token or authorization
    if not is_valid_admin_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized."}, status_code=401)
    ok, updated = approve_request(request_id)
    if not ok:
        return JSONResponse({"success": False, "error": "Request not found."}, status_code=404)
    return JSONResponse({"success": True, "request": updated})


@app.post("/api/admin/reject/{request_id}")
def admin_reject_request(
    request_id: str,
    reason: str = Form("Timing mismatch or excessive break taken"),
    authorization: str = Header(None),
    x_admin_token: str = Header(None)
):
    """Admin rejects a request."""
    token = x_admin_token or authorization
    if not is_valid_admin_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized."}, status_code=401)
    ok, updated = reject_request(request_id, reason=reason)
    if not ok:
        return JSONResponse({"success": False, "error": "Request not found."}, status_code=404)
    return JSONResponse({"success": True, "request": updated})


@app.get("/api/admin/download/{request_id}")
def admin_direct_download(request_id: str, token: str = None, authorization: str = Header(None), x_admin_token: str = Header(None)):
    """Admin can download any file directly."""
    auth_token = token or x_admin_token or authorization
    if not is_valid_admin_token(auth_token):
        raise HTTPException(status_code=401, detail="Unauthorized.")
    file_path = get_request_excel_path(request_id)
    if not file_path or not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found.")
    req = get_request_by_id(request_id)
    orig_stem = Path(req.get("filename", "log")).stem if req else "log"
    return FileResponse(
        path=str(file_path),
        filename=f"{orig_stem}_admin_{request_id}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# =============================================================================
# MASTER ADMIN API
# =============================================================================

@app.post("/api/master/login")
def master_login(username: str = Form(...), password: str = Form(...)):
    """Verifies Master Admin credentials from .env."""
    ok, token = verify_master_login(username.strip(), password.strip())
    if not ok:
        return JSONResponse({"success": False, "error": "Invalid Master Username or Password."}, status_code=401)
    return JSONResponse({"success": True, "token": token})


@app.get("/api/master/admins")
def master_get_admins(authorization: str = Header(None), x_master_token: str = Header(None)):
    """Master Admin views all configured admin accounts."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    admins = list_all_admins()
    return JSONResponse({"success": True, "admins": admins})


@app.post("/api/master/admins/add")
def master_add_admin(
    username: str = Form(...),
    password: str = Form(...),
    name: str = Form(""),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin adds a new admin user."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    try:
        new_adm = add_admin_account(username, password, name)
        return JSONResponse({"success": True, "admin": new_adm})
    except Exception as exc:
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


@app.post("/api/master/admins/update")
def master_update_admin(
    admin_id: str = Form(...),
    username: str = Form(...),
    password: str = Form(...),
    name: str = Form(""),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin updates an admin user."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    try:
        upd = update_admin_account(admin_id, username, password, name)
        return JSONResponse({"success": True, "admin": upd})
    except Exception as exc:
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


@app.post("/api/master/admins/delete")
def master_delete_admin(
    admin_id: str = Form(...),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin deletes an admin user."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    try:
        delete_admin_account(admin_id)
        return JSONResponse({"success": True})
    except Exception as exc:
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


# =============================================================================
# ACTMASTER ZIP RELEASES & UPDATES API
# =============================================================================

@app.get("/api/releases")
def get_public_releases(refresh: int = 0):
    """Public endpoint to list all available ActMaster zip releases & updates (passwords hidden)."""
    releases = list_all_releases(public_view=True, force_refresh=bool(refresh))
    return JSONResponse({"success": True, "releases": releases})


@app.get("/api/master/releases")
def get_master_releases(refresh: int = 0, authorization: str = Header(None), x_master_token: str = Header(None)):
    """Master Admin endpoint to list all releases with visible passwords for management."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    releases = list_all_releases(public_view=False, force_refresh=bool(refresh))
    return JSONResponse({"success": True, "releases": releases})


@app.post("/api/releases/verify-password")
def verify_release_password(
    release_id: str = Form(...),
    password: str = Form("")
):
    """Verifies user-submitted security password before downloading a zip release."""
    rel = get_release_by_id(release_id)
    if not rel:
        return JSONResponse({"success": False, "error": "Release package not found."}, status_code=404)
    
    expected_pw = str(rel.get("download_password") or "").strip()
    if not expected_pw:
        # No password required
        return JSONResponse({
            "success": True, 
            "download_url": f"/api/releases/download/{release_id}"
        })
    
    if password.strip() != expected_pw:
        return JSONResponse({
            "success": False, 
            "error": "Incorrect security password! Please contact Master Admin for the download password."
        }, status_code=403)
    
    # Generate single-use secure download token (valid for 15 mins)
    dl_token = generate_download_token(release_id)
    return JSONResponse({
        "success": True, 
        "download_url": f"/api/releases/download/{release_id}?dl_token={dl_token}"
    })


@app.get("/api/releases/check-lock/{release_id}")
def check_release_lock(release_id: str):
    """Checks whether a release package is password-protected before attempting download."""
    rel = get_release_by_id(release_id)
    if not rel:
        return JSONResponse({"success": False, "error": "Release not found"}, status_code=404)
    expected_pw = str(rel.get("download_password") or "").strip()
    return JSONResponse({
        "success": True,
        "release_id": release_id,
        "locked": bool(expected_pw),
        "title": rel.get("title") or rel.get("filename"),
        "filename": rel.get("filename")
    })


@app.get("/api/releases/download/{release_id}")
def download_release_file(
    release_id: str,
    dl_token: str = None,
    password: str = None,
    master_token: str = None,
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Public endpoint to download an ActMaster zip release package with security password verification."""
    rel = get_release_by_id(release_id)
    if not rel:
        raise HTTPException(status_code=404, detail="Release package not found.")
    
    expected_pw = str(rel.get("download_password") or "").strip()
    if expected_pw:
        authorized = False
        m_tok = master_token or x_master_token or authorization
        if m_tok and is_valid_master_token(m_tok):
            authorized = True
        elif dl_token and verify_download_token(release_id, dl_token):
            authorized = True
        elif password and password.strip() == expected_pw:
            authorized = True
        
        if not authorized:
            raise HTTPException(
                status_code=403, 
                detail="Download Locked! Security password required to download this ActMaster release."
            )

    # If GitHub Release CDN URL is present, redirect directly for fast cloud download with 0 server memory/disk load
    if rel.get("download_url"):
        return RedirectResponse(url=rel["download_url"], status_code=302)

    file_path = get_release_file_path(release_id)
    if not file_path or not file_path.exists():
        raise HTTPException(status_code=404, detail="Release file not found on disk.")
    
    orig_filename = rel.get("filename") or "ActMaster_Update.zip"
    return FileResponse(
        path=str(file_path),
        filename=orig_filename,
        media_type="application/octet-stream"
    )


@app.post("/api/master/releases/upload")
async def master_upload_release(
    file: UploadFile = File(...),
    title: str = Form(""),
    description: str = Form(""),
    download_password: str = Form(""),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin uploads a new ActMaster zip release or update with optional download password."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    
    try:
        content = await file.read()
        if not content:
            return JSONResponse({"success": False, "error": "Cannot upload an empty file."}, status_code=400)
        
        rel_meta = await run_in_threadpool(
            save_release_file,
            original_filename=file.filename,
            file_bytes=content,
            title=title,
            description=description,
            download_password=download_password,
            uploaded_by=get_env_value("MASTER_DISPLAY_NAME", "Master Admin")
        )
        return JSONResponse({"success": True, "release": rel_meta})
    except Exception as exc:
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


@app.post("/api/master/releases/update-password")
def master_update_release_password(
    release_id: str = Form(...),
    password: str = Form(""),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin updates or sets a security password for an existing release."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    
    ok = update_release_password(release_id, password.strip())
    if not ok:
        return JSONResponse({"success": False, "error": "Release package not found."}, status_code=404)
    return JSONResponse({"success": True, "password": password.strip()})


@app.post("/api/master/releases/update-note")
def master_update_release_note(
    release_id: str = Form(...),
    description: str = Form(""),
    title: str = Form(""),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin edits release notes (and optional title) for an existing release."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)

    updated = update_release_details(release_id, description, title=title)
    if not updated:
        return JSONResponse({"success": False, "error": "Release package not found."}, status_code=404)
    return JSONResponse({"success": True, "release": updated})


@app.post("/api/master/releases/delete")
def master_delete_release(
    release_id: str = Form(...),
    authorization: str = Header(None),
    x_master_token: str = Header(None)
):
    """Master Admin deletes an outdated release package."""
    token = x_master_token or authorization
    if not is_valid_master_token(token):
        return JSONResponse({"success": False, "error": "Unauthorized. Master Admin access required."}, status_code=401)
    
    try:
        delete_release_file(release_id)
        return JSONResponse({"success": True})
    except Exception as exc:
        return JSONResponse({"success": False, "error": str(exc)}, status_code=400)


def open_browser_delayed(url, delay=1.2):
    def _open():
        import time
        time.sleep(delay)
        webbrowser.open(url)
    t = threading.Thread(target=_open, daemon=True)
    t.start()


if __name__ == "__main__":
    default_port = int(get_env_value("PORT", "8000") or 8000)
    default_host = get_env_value("HOST", "127.0.0.1") or "127.0.0.1"

    parser = argparse.ArgumentParser(description="Log Timestamp Divider Web Server with Admin Approval")
    parser.add_argument("--port", type=int, default=default_port, help="Port to listen on (from .env PORT)")
    parser.add_argument("--host", type=str, default=default_host, help="Host interface (from .env HOST)")
    parser.add_argument("--no-browser", action="store_true", help="Do not auto-open browser")
    args = parser.parse_args()

    cloud_env_port = os.environ.get("PORT")
    is_cloud = cloud_env_port is not None
    port = int(cloud_env_port) if is_cloud else args.port
    host = "0.0.0.0" if is_cloud else args.host

    url = f"http://{host}:{port}/"
    print(f"\n========================================================")
    print(f"  Log Timestamp Divider with Multi-Admin & Master Control")
    print(f"  Running at: {url} (Cloud Mode: {is_cloud})")
    print(f"  Credentials & API Keys: Loaded securely from .env")
    print(f"========================================================\n")

    if not args.no_browser and not is_cloud:
        open_browser_delayed(url)

    uvicorn.run(app, host=host, port=port, log_level="info" if is_cloud else "warning")

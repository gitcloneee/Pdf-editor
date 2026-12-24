proot-distro login ubuntu -- bash -c 'mkdir -p /root/pdf_bot/static && cat << '\''EOF'\'' > /root/pdf_bot/web_app.py
import asyncio
import os
import shutil
import sys
import time
import uuid
from typing import Optional

import pymupdf as fitz
from PIL import Image
from fastapi import BackgroundTasks, Depends, FastAPI, File, Form, Header, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from pydantic import BaseModel

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import pdf_editor_bot as engine

STATIC_DIR = os.path.join(BASE_DIR, "static")
SESSIONS_DIR = os.path.join(BASE_DIR, "temp_web_sessions")
os.makedirs(SESSIONS_DIR, exist_ok=True)

WEB_ACCESS_PIN = os.environ.get("WEB_ACCESS_PIN", "").strip()
SESSION_TTL_SECONDS = 7200  # Auto-delete idle sessions after 2 hours

app = FastAPI(title="Local PDF Studio")

SESSIONS: dict[str, dict] = {}


# ---------------------------------------------------------------------------
# Auth & Session Lifecycle Helpers
# ---------------------------------------------------------------------------


def verify_pin(
    x_access_pin: Optional[str] = Header(default=None),
    pin: Optional[str] = Query(default=None),
) -> None:
    if not WEB_ACCESS_PIN:
        return
    supplied = (x_access_pin or pin or "").strip()
    if supplied != WEB_ACCESS_PIN:
        raise HTTPException(status_code=401, detail="Invalid or missing access PIN.")


def cleanup_expired_sessions() -> None:
    now = time.time()
    expired = [
        sid
        for sid, data in list(SESSIONS.items())
        if now - data.get("last_used", 0) > SESSION_TTL_SECONDS
    ]
    for sid in expired:
        info = SESSIONS.pop(sid, None)
        if info and os.path.isdir(info["dir"]):
            shutil.rmtree(info["dir"], ignore_errors=True)


def get_session(sid: str) -> dict:
    cleanup_expired_sessions()
    sess = SESSIONS.get(sid)
    if not sess:
        raise HTTPException(status_code=404, detail="Session expired or not found. Please upload your file again.")
    sess["last_used"] = time.time()
    return sess


def next_revision_path(sess: dict) -> str:
    sess["step"] += 1
    return os.path.join(sess["dir"], f"rev_{sess['step']}.pdf")


def push_revision(sess: dict, path: str, summary: str, modified_pages: list[int]) -> dict:
    sess["history"].append(
        {"path": path, "summary": summary, "modified_pages": modified_pages}
    )
    sess["working_path"] = path
    sess["total_pages"] = engine.get_pdf_page_count(path)
    return session_state_payload(sess, summary=summary, modified_pages=modified_pages)


def session_state_payload(
    sess: dict, summary: str = "", modified_pages: list[int] | None = None
) -> dict:
    return {
        "session_id": sess["id"],
        "mode": sess["mode"],
        "status": sess["status"],
        "filename": sess["filename"],
        "total_pages": sess.get("total_pages", 0),
        "is_scanned": sess.get("is_scanned", False),
        "can_undo": len(sess.get("history", [])) > 1,
        "history_count": max(0, len(sess.get("history", [])) - 1),
        "zip_files": [name for name, _ in sess.get("zip_entries", [])],
        "summary": summary,
        "modified_pages": modified_pages or [],
    }


def remove_file_safe(path: str) -> None:
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


# ---------------------------------------------------------------------------
# Web-Exclusive Helpers (Full Table Grid + Tap-to-Place Signature)
# ---------------------------------------------------------------------------


def scan_tables_full(pdf_path: str) -> dict[str, list[dict]]:
    doc = fitz.open(pdf_path)
    output: dict[str, list[dict]] = {}
    try:
        for page_num, page in enumerate(doc, start=1):
            tf = page.find_tables()
            tables = engine.deduplicate_tables(tf.tables if tf else [])
            if not tables:
                continue
            items = []
            for idx, tbl in enumerate(tables, start=1):
                extracted = tbl.extract()
                clean_rows = [
                    [(cell or "").replace("\n", " ").strip() for cell in row]
                    for row in extracted
                ]
                items.append(
                    {
                        "index": idx,
                        "rows": tbl.row_count,
                        "cols": tbl.col_count,
                        "data": clean_rows,
                    }
                )
            output[str(page_num)] = items
    finally:
        doc.close()
    return output


def place_signature_at_coords(
    input_path: str,
    output_path: str,
    sig_png_path: str,
    page_num: int,
    x_pct: float,
    y_pct: float,
    width_pct: float = 0.22,
) -> tuple[int, str]:
    doc = fitz.open(input_path)
    try:
        safe_page = max(1, min(page_num, len(doc)))
        page = doc[safe_page - 1]

        sig_img = Image.open(sig_png_path)
        aspect = sig_img.height / max(sig_img.width, 1)
        sig_img.close()

        sig_w = max(50.0, min(page.rect.width * width_pct, page.rect.width * 0.5))
        sig_h = min(max(sig_w * aspect, 24.0), page.rect.height * 0.3)

        cx = max(0.0, min(1.0, x_pct)) * page.rect.width
        cy = max(0.0, min(1.0, y_pct)) * page.rect.height

        x0 = max(8.0, min(page.rect.width - sig_w - 8.0, cx - sig_w / 2.0))
        y0 = max(8.0, min(page.rect.height - sig_h - 8.0, cy - sig_h / 2.0))
        rect = fitz.Rect(x0, y0, x0 + sig_w, y0 + sig_h)

        page.insert_image(rect, filename=sig_png_path, keep_proportion=True)
        doc.save(output_path, garbage=4, deflate=True)
        return safe_page, f"Page {safe_page} ({int(x_pct * 100)}%, {int(y_pct * 100)}%)"
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Request Models
# ---------------------------------------------------------------------------


class UnlockReq(BaseModel):
    password: str


class OcrReq(BaseModel):
    language: str = "eng"


class FindReq(BaseModel):
    text: str


class ReplaceReq(BaseModel):
    old_text: str
    new_text: str = ""
    target_page: Optional[int] = None


class TableCellReq(BaseModel):
    page_num: int
    table_index: int
    row_num: int
    col_num: int
    new_value: str = ""


class RedactReq(BaseModel):
    mode: str  # exact | phones | emails
    target_text: str = ""


class OrganizeRotateReq(BaseModel):
    pages: str
    angle: int


class OrganizePagesReq(BaseModel):
    pages: str


class EncryptDownloadReq(BaseModel):
    password: str


# ---------------------------------------------------------------------------
# Routes: UI & Auth
# ---------------------------------------------------------------------------


@app.get("/", response_class=HTMLResponse)
async def serve_ui():
    index_path = os.path.join(STATIC_DIR, "index.html")
    with open(index_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.get("/api/auth-status")
async def auth_status():
    return {"pin_required": bool(WEB_ACCESS_PIN)}


# ---------------------------------------------------------------------------
# Routes: Upload, Unlock & OCR
# ---------------------------------------------------------------------------


@app.post("/api/upload", dependencies=[Depends(verify_pin)])
async def upload_files(files: list[UploadFile] = File(...)):
    cleanup_expired_sessions()
    if not files:
        raise HTTPException(status_code=400, detail="No files uploaded.")

    sid = uuid.uuid4().hex
    sdir = os.path.join(SESSIONS_DIR, sid)
    os.makedirs(sdir, exist_ok=True)

    saved_paths = []
    for idx, uf in enumerate(files):
        orig = os.path.basename(uf.filename or f"file_{idx}")
        ext = os.path.splitext(orig)[1].lower()
        dest = os.path.join(sdir, f"upload_{idx}{ext}")
        content = await uf.read()
        with open(dest, "wb") as out:
            out.write(content)
        saved_paths.append((orig, ext, dest))

    # Case 1: ZIP batch archive
    if len(saved_paths) == 1 and saved_paths[0][1] == ".zip":
        orig_name, _, zip_path = saved_paths[0]
        try:
            entries = await asyncio.to_thread(engine.extract_pdfs_from_zip, zip_path, sdir)
        except Exception as e:
            shutil.rmtree(sdir, ignore_errors=True)
            raise HTTPException(status_code=400, detail=f"Invalid ZIP archive: {e}")
        if not entries:
            shutil.rmtree(sdir, ignore_errors=True)
            raise HTTPException(status_code=400, detail="No PDF files found inside that ZIP archive.")

        sess = {
            "id": sid,
            "dir": sdir,
            "mode": "zip",
            "status": "ready",
            "filename": orig_name,
            "zip_entries": entries,
            "last_used": time.time(),
            "step": 0,
            "history": [],
        }
        SESSIONS[sid] = sess
        return session_state_payload(sess, summary=f"Loaded {len(entries)} PDFs from ZIP.")

    # Case 2: Images -> Merged PDF (needs OCR)
    img_exts = {".jpg", ".jpeg", ".png", ".webp"}
    if all(ext in img_exts for _, ext, _ in saved_paths):
        merged_path = os.path.join(sdir, "raw.pdf")
        try:
            await asyncio.to_thread(
                engine.convert_images_to_pdf, [p for _, _, p in saved_paths], merged_path
            )
        except Exception as e:
            shutil.rmtree(sdir, ignore_errors=True)
            raise HTTPException(status_code=400, detail=f"Image merge failed: {e}")

        total_pages = engine.get_pdf_page_count(merged_path)
        sess = {
            "id": sid,
            "dir": sdir,
            "mode": "pdf",
            "status": "needs_ocr",
            "filename": "merged_photos.pdf",
            "raw_path": merged_path,
            "working_path": merged_path,
            "total_pages": total_pages,
            "is_scanned": True,
            "step": 0,
            "history": [{"path": merged_path, "summary": "Merged Photos", "modified_pages": []}],
            "last_used": time.time(),
        }
        SESSIONS[sid] = sess
        return session_state_payload(sess, summary=f"Merged {total_pages} image(s). Choose OCR language or edit directly.")

    # Case 3: Single PDF
    if len(saved_paths) == 1 and saved_paths[0][1] == ".pdf":
        orig_name, _, pdf_path = saved_paths[0]
        status, msg = await asyncio.to_thread(engine.inspect_pdf, pdf_path)
        if status == "error":
            shutil.rmtree(sdir, ignore_errors=True)
            raise HTTPException(status_code=400, detail=msg)

        if status == "encrypted":
            sess = {
                "id": sid,
                "dir": sdir,
                "mode": "pdf",
                "status": "locked",
                "filename": orig_name,
                "raw_path": pdf_path,
                "working_path": None,
                "total_pages": 0,
                "is_scanned": False,
                "step": 0,
                "history": [],
                "last_used": time.time(),
            }
            SESSIONS[sid] = sess
            return session_state_payload(sess, summary="PDF is password-protected.")

        total_pages = engine.get_pdf_page_count(pdf_path)
        sess_status = "ready" if status == "native" else "needs_ocr"
        sess = {
            "id": sid,
            "dir": sdir,
            "mode": "pdf",
            "status": sess_status,
            "filename": orig_name,
            "raw_path": pdf_path,
            "working_path": pdf_path,
            "total_pages": total_pages,
            "is_scanned": (status == "scanned"),
            "step": 0,
            "history": [{"path": pdf_path, "summary": "Original PDF", "modified_pages": []}],
            "last_used": time.time(),
        }
        SESSIONS[sid] = sess
        return session_state_payload(sess, summary=msg)

    shutil.rmtree(sdir, ignore_errors=True)
    raise HTTPException(
        status_code=400,
        detail="Upload a single PDF, one or more JPG/PNG/WEBP images, or a .ZIP archive of PDFs.",
    )


@app.post("/api/unlock/{sid}", dependencies=[Depends(verify_pin)])
async def unlock_pdf(sid: str, body: UnlockReq):
    sess = get_session(sid)
    unlocked_path = os.path.join(sess["dir"], "unlocked.pdf")
    ok, msg = await asyncio.to_thread(
        engine.unlock_pdf_file, sess["raw_path"], unlocked_path, body.password
    )
    if not ok:
        raise HTTPException(status_code=400, detail=msg)

    status, inspect_msg = await asyncio.to_thread(engine.inspect_pdf, unlocked_path)
    total_pages = engine.get_pdf_page_count(unlocked_path)
    sess["raw_path"] = unlocked_path
    sess["working_path"] = unlocked_path
    sess["total_pages"] = total_pages
    sess["is_scanned"] = (status == "scanned")
    sess["status"] = "ready" if status == "native" else "needs_ocr"
    sess["history"] = [{"path": unlocked_path, "summary": "Unlocked PDF", "modified_pages": []}]
    return session_state_payload(sess, summary=f"Unlocked ({inspect_msg}).")


@app.post("/api/ocr/{sid}", dependencies=[Depends(verify_pin)])
async def run_ocr(sid: str, body: OcrReq):
    sess = get_session(sid)
    if body.language == "skip":
        sess["status"] = "ready"
        return session_state_payload(sess, summary="Skipped OCR (image-only mode).")

    if body.language not in ("eng", "hin", "eng+hin"):
        raise HTTPException(status_code=400, detail="Unsupported OCR language.")

    ocr_path = os.path.join(sess["dir"], f"ocr_{body.language}.pdf")
    try:
        ok = await asyncio.to_thread(
            engine.run_ocr_on_pdf, sess["raw_path"], ocr_path, body.language
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"OCR failed: {e}")

    if not ok:
        raise HTTPException(status_code=400, detail="Tesseract OCR could not detect readable text.")

    sess["working_path"] = ocr_path
    sess["is_scanned"] = True
    sess["status"] = "ready"
    sess["total_pages"] = engine.get_pdf_page_count(ocr_path)
    sess["history"] = [{"path": ocr_path, "summary": f"OCR ({body.language})", "modified_pages": []}]
    return session_state_payload(sess, summary=f"OCR completed ({body.language}).")


# ---------------------------------------------------------------------------
# Routes: Core Editing Features
# ---------------------------------------------------------------------------


@app.post("/api/find/{sid}", dependencies=[Depends(verify_pin)])
async def find_text(sid: str, body: FindReq):
    sess = get_session(sid)
    if not body.text:
        raise HTTPException(status_code=400, detail="Enter text to search.")
    total_pages, matches = await asyncio.to_thread(
        engine.find_matches_by_page, sess["working_path"], body.text
    )
    return {
        "total_pages": total_pages,
        "matches": {str(k): v for k, v in matches.items()},
        "total_matches": sum(matches.values()),
    }


@app.post("/api/replace/{sid}", dependencies=[Depends(verify_pin)])
async def replace_text(sid: str, body: ReplaceReq):
    sess = get_session(sid)
    if not body.old_text:
        raise HTTPException(status_code=400, detail="Find text cannot be empty.")

    out_path = next_revision_path(sess)
    count, mod_pages, styles, wrapped, bottom_warn = await asyncio.to_thread(
        engine.replace_text_in_pdf,
        sess["working_path"],
        out_path,
        body.old_text,
        body.new_text,
        sess["is_scanned"],
        body.target_page,
    )
    if count == 0:
        remove_file_safe(out_path)
        sess["step"] -= 1
        raise HTTPException(status_code=404, detail=f"'{body.old_text}' not found on target page(s).")

    desc = (
        f"Deleted '{body.old_text}' ({count}×)"
        if body.new_text == ""
        else f"Replaced '{body.old_text}' → '{body.new_text}' ({count}×)"
    )
    payload = push_revision(sess, out_path, desc, mod_pages)
    payload["styles"] = styles
    payload["wrapped_lines"] = wrapped
    payload["bottom_warning"] = bottom_warn
    return payload


@app.get("/api/tables/{sid}", dependencies=[Depends(verify_pin)])
async def get_tables(sid: str):
    sess = get_session(sid)
    tables = await asyncio.to_thread(scan_tables_full, sess["working_path"])
    return {"tables_by_page": tables}


@app.post("/api/table-cell/{sid}", dependencies=[Depends(verify_pin)])
async def update_table_cell(sid: str, body: TableCellReq):
    sess = get_session(sid)
    out_path = next_revision_path(sess)
    try:
        await asyncio.to_thread(
            engine.edit_table_cell_in_pdf,
            sess["working_path"],
            out_path,
            body.page_num,
            body.table_index,
            body.row_num,
            body.col_num,
            body.new_value,
            sess["is_scanned"],
        )
    except Exception as e:
        remove_file_safe(out_path)
        sess["step"] -= 1
        raise HTTPException(status_code=400, detail=str(e))

    desc = f"Table {body.table_index} [R{body.row_num}, C{body.col_num}] → '{body.new_value}'"
    return push_revision(sess, out_path, desc, [body.page_num])


@app.get("/api/bulk-template", dependencies=[Depends(verify_pin)])
async def download_bulk_template(background_tasks: BackgroundTasks):
    tmp_path = os.path.join(SESSIONS_DIR, f"Bulk_Template_{uuid.uuid4().hex[:6]}.xlsx")
    await asyncio.to_thread(engine.generate_bulk_replace_template, tmp_path)
    background_tasks.add_task(remove_file_safe, tmp_path)
    return FileResponse(
        tmp_path,
        filename="Bulk_Replace_Template.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/api/bulk-excel/{sid}", dependencies=[Depends(verify_pin)])
async def apply_bulk_excel(sid: str, file: UploadFile = File(...)):
    sess = get_session(sid)
    xlsx_path = os.path.join(sess["dir"], f"bulk_{uuid.uuid4().hex[:6]}.xlsx")
    with open(xlsx_path, "wb") as f:
        f.write(await file.read())

    try:
        rules = await asyncio.to_thread(engine.parse_bulk_replace_excel, xlsx_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not parse Excel: {e}")
    finally:
        remove_file_safe(xlsx_path)

    if not rules:
        raise HTTPException(status_code=400, detail="No replacement rules found in the Excel file.")

    out_path = next_revision_path(sess)
    matched, reps, mod_pages = await asyncio.to_thread(
        engine.apply_bulk_rules_to_pdf,
        sess["working_path"],
        out_path,
        rules,
        sess["is_scanned"],
    )
    if reps == 0:
        remove_file_safe(out_path)
        sess["step"] -= 1
        raise HTTPException(status_code=404, detail="None of the terms in the Excel sheet matched this PDF.")

    return push_revision(
        sess, out_path, f"Bulk Excel: {matched}/{len(rules)} rules, {reps} edits", mod_pages
    )


@app.post("/api/redact/{sid}", dependencies=[Depends(verify_pin)])
async def redact_pdf(sid: str, body: RedactReq):
    sess = get_session(sid)
    if body.mode == "exact" and not body.target_text.strip():
        raise HTTPException(status_code=400, detail="Enter exact text to permanently black out.")

    out_path = next_revision_path(sess)
    count, mod_pages = await asyncio.to_thread(
        engine.permanent_redact_in_pdf,
        sess["working_path"],
        out_path,
        body.mode,
        body.target_text,
    )
    if count == 0:
        remove_file_safe(out_path)
        sess["step"] -= 1
        raise HTTPException(status_code=404, detail="No matching items found to black out.")

    return push_revision(
        sess, out_path, f"Permanently blacked out {count} item(s) ({body.mode})", mod_pages
    )


@app.post("/api/signature/{sid}", dependencies=[Depends(verify_pin)])
async def place_signature(
    sid: str,
    image: UploadFile = File(...),
    placement_mode: str = Form("br_last"),
    anchor_text: str = Form(""),
    page_num: int = Form(1),
    x_pct: Optional[float] = Form(None),
    y_pct: Optional[float] = Form(None),
    width_pct: float = Form(0.22),
):
    sess = get_session(sid)
    ext = os.path.splitext(image.filename or "")[1].lower() or ".png"
    raw_sig = os.path.join(sess["dir"], f"sig_raw_{uuid.uuid4().hex[:6]}{ext}")
    clean_sig = os.path.join(sess["dir"], f"sig_clean_{uuid.uuid4().hex[:6]}.png")

    with open(raw_sig, "wb") as f:
        f.write(await image.read())

    out_path = next_revision_path(sess)
    try:
        await asyncio.to_thread(engine.make_transparent_signature_png, raw_sig, clean_sig)
        if placement_mode == "coords" and x_pct is not None and y_pct is not None:
            p_num, desc = await asyncio.to_thread(
                place_signature_at_coords,
                sess["working_path"],
                out_path,
                clean_sig,
                page_num,
                x_pct,
                y_pct,
                width_pct,
            )
        else:
            ok, p_num, desc = await asyncio.to_thread(
                engine.place_signature_on_pdf,
                sess["working_path"],
                out_path,
                clean_sig,
                placement_mode,
                anchor_text,
            )
            if not ok:
                remove_file_safe(out_path)
                sess["step"] -= 1
                raise HTTPException(status_code=404, detail=desc)
    except HTTPException:
        raise
    except Exception as e:
        remove_file_safe(out_path)
        sess["step"] -= 1
        raise HTTPException(status_code=400, detail=f"Signature failed: {e}")
    finally:
        remove_file_safe(raw_sig)
        remove_file_safe(clean_sig)

    return push_revision(sess, out_path, f"Signature placed at {desc}", [p_num])


# ---------------------------------------------------------------------------
# Routes: Page Organizer
# ---------------------------------------------------------------------------


@app.post("/api/organize/{sid}/rotate", dependencies=[Depends(verify_pin)])
async def organize_rotate(sid: str, body: OrganizeRotateReq):
    sess = get_session(sid)
    if body.angle not in (90, 180, 270):
        raise HTTPException(status_code=400, detail="Angle must be 90, 180, or 270.")
    try:
        pages = engine.parse_page_spec(body.pages, sess["total_pages"])
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))

    out_path = next_revision_path(sess)
    await asyncio.to_thread(engine.rotate_pages_in_pdf, sess["working_path"], out_path, pages, body.angle)
    return push_revision(sess, out_path, f"Rotated page(s) {pages} by {body.angle}°", pages)


@app.post("/api/organize/{sid}/delete", dependencies=[Depends(verify_pin)])
async def organize_delete(sid: str, body: OrganizePagesReq):
    sess = get_session(sid)
    try:
        pages = engine.parse_page_spec(body.pages, sess["total_pages"])
        out_path = next_revision_path(sess)
        remaining = await asyncio.to_thread(engine.delete_pages_in_pdf, sess["working_path"], out_path, pages)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    return push_revision(sess, out_path, f"Deleted page(s) {pages} ({remaining} remaining)", [1])


@app.post("/api/organize/{sid}/extract", dependencies=[Depends(verify_pin)])
async def organize_extract(sid: str, body: OrganizePagesReq):
    sess = get_session(sid)
    try:
        pages = engine.parse_page_spec(body.pages, sess["total_pages"])
        out_path = next_revision_path(sess)
        remaining = await asyncio.to_thread(engine.extract_pages_in_pdf, sess["working_path"], out_path, pages)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    return push_revision(sess, out_path, f"Kept page(s) {pages} ({remaining} total)", [1])


@app.post("/api/organize/{sid}/merge", dependencies=[Depends(verify_pin)])
async def organize_merge(
    sid: str,
    file: UploadFile = File(...),
    password: str = Form(""),
):
    sess = get_session(sid)
    second_raw = os.path.join(sess["dir"], f"merge_{uuid.uuid4().hex[:6]}.pdf")
    dec_second = f"{second_raw}_dec.pdf"
    with open(second_raw, "wb") as f:
        f.write(await file.read())

    src_to_merge = second_raw
    try:
        status, msg = await asyncio.to_thread(engine.inspect_pdf, second_raw)
        if status == "error":
            raise HTTPException(status_code=400, detail=msg)
        if status == "encrypted":
            if not password:
                raise HTTPException(status_code=400, detail="Second PDF is password-protected. Enter its password.")
            ok, umsg = await asyncio.to_thread(engine.unlock_pdf_file, second_raw, dec_second, password)
            if not ok:
                raise HTTPException(status_code=400, detail=umsg)
            src_to_merge = dec_second

        out_path = next_revision_path(sess)
        total = await asyncio.to_thread(engine.merge_two_pdfs, sess["working_path"], src_to_merge, out_path)
    finally:
        remove_file_safe(second_raw)
        remove_file_safe(dec_second)

    return push_revision(sess, out_path, f"Merged '{file.filename}' ({total} pages total)", [total])


# ---------------------------------------------------------------------------
# Routes: Preview, Undo, ZIP Batch & Exports
# ---------------------------------------------------------------------------


@app.get("/api/preview/{sid}/{page_num}", dependencies=[Depends(verify_pin)])
async def get_preview(sid: str, page_num: int, background_tasks: BackgroundTasks):
    sess = get_session(sid)
    if not sess.get("working_path"):
        raise HTTPException(status_code=400, detail="Document not ready for preview.")

    png_path = os.path.join(sess["dir"], f"prev_p{page_num}_{uuid.uuid4().hex[:6]}.png")
    await asyncio.to_thread(engine.render_page_preview_png, sess["working_path"], page_num, png_path)
    background_tasks.add_task(remove_file_safe, png_path)
    return FileResponse(png_path, media_type="image/png")


@app.post("/api/undo/{sid}", dependencies=[Depends(verify_pin)])
async def undo_edit(sid: str):
    sess = get_session(sid)
    history = sess.get("history", [])
    if len(history) <= 1:
        raise HTTPException(status_code=400, detail="Nothing to undo.")

    undone = history.pop()
    remove_file_safe(undone["path"])
    current = history[-1]
    sess["working_path"] = current["path"]
    sess["total_pages"] = engine.get_pdf_page_count(current["path"])
    return session_state_payload(
        sess,
        summary=f"Reverted: {undone['summary']}",
        modified_pages=current.get("modified_pages", [1]),
    )


@app.post("/api/zip/{sid}/run", dependencies=[Depends(verify_pin)])
async def run_zip_batch(
    sid: str,
    background_tasks: BackgroundTasks,
    old_text: str = Form(""),
    new_text: str = Form(""),
    excel: Optional[UploadFile] = File(None),
):
    sess = get_session(sid)
    if sess["mode"] != "zip":
        raise HTTPException(status_code=400, detail="Current session is not a ZIP batch.")

    rules: list[tuple[str, str, Optional[int]]] = []
    if excel is not None:
        xlsx_path = os.path.join(sess["dir"], f"zip_rules_{uuid.uuid4().hex[:6]}.xlsx")
        with open(xlsx_path, "wb") as f:
            f.write(await excel.read())
        try:
            rules = await asyncio.to_thread(engine.parse_bulk_replace_excel, xlsx_path)
        finally:
            remove_file_safe(xlsx_path)
    elif old_text:
        rules = [(old_text, new_text, None)]

    if not rules:
        raise HTTPException(status_code=400, detail="Provide a Find text rule or upload a Bulk Excel file.")

    base = os.path.splitext(sess["filename"])[0]
    out_zip = os.path.join(sess["dir"], f"edited_{base}_{uuid.uuid4().hex[:6]}.zip")
    await asyncio.to_thread(engine.process_zip_batch, sess["zip_entries"], rules, out_zip)
    background_tasks.add_task(remove_file_safe, out_zip)
    return FileResponse(out_zip, filename=f"edited_{base}.zip", media_type="application/zip")


@app.get("/api/export/{sid}/{fmt}", dependencies=[Depends(verify_pin)])
async def export_document(sid: str, fmt: str, background_tasks: BackgroundTasks):
    sess = get_session(sid)
    base = os.path.splitext(sess["filename"])[0]
    working = sess["working_path"]

    if fmt == "pdf":
        return FileResponse(working, filename=f"edited_{base}.pdf", media_type="application/pdf")

    if fmt == "docx":
        out = os.path.join(sess["dir"], f"{base}_{uuid.uuid4().hex[:6]}.docx")
        await asyncio.to_thread(engine.convert_pdf_to_word, working, out, sess["is_scanned"])
        background_tasks.add_task(remove_file_safe, out)
        return FileResponse(
            out,
            filename=f"{base}.docx",
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

    if fmt == "xlsx":
        out = os.path.join(sess["dir"], f"{base}_{uuid.uuid4().hex[:6]}.xlsx")
        await asyncio.to_thread(engine.convert_pdf_to_excel, working, out)
        background_tasks.add_task(remove_file_safe, out)
        return FileResponse(
            out,
            filename=f"{base}.xlsx",
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    raise HTTPException(status_code=400, detail="Unsupported export format.")


@app.post("/api/export/{sid}/pdf-encrypted", dependencies=[Depends(verify_pin)])
async def export_encrypted_pdf(
    sid: str, body: EncryptDownloadReq, background_tasks: BackgroundTasks
):
    sess = get_session(sid)
    if len(body.password.strip()) < 3:
        raise HTTPException(status_code=400, detail="Password must be at least 3 characters.")
    base = os.path.splitext(sess["filename"])[0]
    out = os.path.join(sess["dir"], f"protected_{base}_{uuid.uuid4().hex[:6]}.pdf")
    await asyncio.to_thread(engine.encrypt_pdf_file, sess["working_path"], out, body.password.strip())
    background_tasks.add_task(remove_file_safe, out)
    return FileResponse(out, filename=f"protected_{base}.pdf", media_type="application/pdf")
EOF'

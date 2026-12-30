"""
Universal Document Converter — FastAPI Backend.
Run: uvicorn app:app --host 0.0.0.0 --port 8080
"""

from __future__ import annotations

import asyncio
import io
import os
import tempfile
import time
import uuid
import zipfile
from collections import OrderedDict
from contextlib import asynccontextmanager
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from converters import (
    SUPPORTED_OUTPUTS,
    combine_images_to_pdf,
    combine_images_to_pptx,
    convert_document,
    merge_pdfs,
    split_pdf,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")

@asynccontextmanager
async def lifespan(_: FastAPI):
    task = asyncio.create_task(_cleanup_loop())
    yield
    task.cancel()


app = FastAPI(title="MorphDoc — Universal Document Converter", version="1.0.0", lifespan=lifespan)
# Lets the static site (a different URL) call this API
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])
if os.path.isdir(STATIC_DIR):
    app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

# Converted files are kept on disk (not in RAM); only small metadata stays in memory
MAX_CACHE = 10
MAX_UPLOAD_MB = 15
FILE_TTL_SECONDS = 30 * 60  # converted files are deleted after 30 minutes
CACHE_DIR = tempfile.mkdtemp(prefix="morphdoc_")
_RESULT_CACHE: "OrderedDict[str, Dict[str, Any]]" = OrderedDict()


def _purge_expired() -> None:
    now = time.time()
    for job_id, item in list(_RESULT_CACHE.items()):
        if now - item["created"] >= FILE_TTL_SECONDS:
            _RESULT_CACHE.pop(job_id, None)
            if os.path.exists(item["path"]):
                os.remove(item["path"])


async def _cleanup_loop() -> None:
    while True:
        await asyncio.sleep(60)
        _purge_expired()


def _store_result(result: Dict[str, Any], source_name: str, target_fmt: str, elapsed_ms: int) -> Dict[str, Any]:
    job_id = uuid.uuid4().hex[:12]
    path = os.path.join(CACHE_DIR, job_id)
    with open(path, "wb") as f:
        f.write(result["bytes"])
    _RESULT_CACHE[job_id] = {"path": path, "filename": result["filename"], "mime": result["mime"], "created": time.time()}
    while len(_RESULT_CACHE) > MAX_CACHE:
        _, old = _RESULT_CACHE.popitem(last=False)
        if os.path.exists(old["path"]):
            os.remove(old["path"])
    return {
        "job_id": job_id,
        "filename": result["filename"],
        "ext": result["ext"],
        "size": len(result["bytes"]),
        "meta": result["meta"],
        "source": source_name,
        "target": target_fmt.upper(),
        "elapsed_ms": elapsed_ms,
        "download_url": f"/api/download/{job_id}",
    }


# One conversion at a time (saves memory), in a background thread so the site stays responsive
_convert_lock = asyncio.Lock()


async def _run(fn, *args, **kwargs):
    async with _convert_lock:
        return await run_in_threadpool(fn, *args, **kwargs)


def _check_size(files: List[UploadFile]) -> None:
    if sum(f.size or 0 for f in files) > MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(status_code=413, detail=f"Max total upload is {MAX_UPLOAD_MB} MB.")


@app.get("/", response_class=HTMLResponse)
async def home():
    index_path = os.path.join(STATIC_DIR, "index.html")
    if not os.path.exists(index_path):
        return HTMLResponse("<h1>Static UI not found.</h1>", status_code=404)
    with open(index_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.get("/google20753dbadc0d8010.html", response_class=HTMLResponse)
async def google_verify():
    return "google-site-verification: google20753dbadc0d8010.html"


@app.get("/health")
@app.get("/api/health")
async def health():
    return {"status": "ok", "formats": len(SUPPORTED_OUTPUTS)}


@app.get("/api/formats")
async def get_formats():
    return {"outputs": SUPPORTED_OUTPUTS}


@app.post("/api/convert")
async def api_convert(
    files: List[UploadFile] = File(...),
    target: str = Form(...),
    theme: str = Form("slate"),
    orientation: str = Form("portrait"),
    page_range: str = Form(""),
    dpi: int = Form(150),
    combine_images: bool = Form(True),
):
    if not files:
        raise HTTPException(status_code=400, detail="Please upload at least one file.")
    _check_size(files)

    tgt = target.strip().lower().lstrip(".")
    options = {
        "theme": theme,
        "orientation": orientation,
        "page_range": page_range.strip() or None,
        "dpi": max(72, min(150, dpi)),
    }

    t0 = time.perf_counter()
    try:
        loaded = []
        for f in files:
            content = await f.read()
            if not content:
                continue
            loaded.append((f.filename or "file", content))
        if not loaded:
            raise HTTPException(status_code=400, detail="Uploaded file(s) are empty.")

        exts = [os.path.splitext(n)[1].lower().lstrip(".") for n, _ in loaded]
        all_images = all(e in ("png", "jpg", "jpeg", "webp") for e in exts)

        if len(loaded) > 1 and all_images and combine_images and tgt == "pdf":
            result = await _run(combine_images_to_pdf, loaded, orientation=orientation if orientation != "portrait" else "auto")
            elapsed = int((time.perf_counter() - t0) * 1000)
            return JSONResponse(_store_result(result, f"{len(loaded)} images", tgt, elapsed))

        if len(loaded) > 1 and all_images and combine_images and tgt == "pptx":
            result = await _run(combine_images_to_pptx, loaded, theme=theme)
            elapsed = int((time.perf_counter() - t0) * 1000)
            return JSONResponse(_store_result(result, f"{len(loaded)} images", tgt, elapsed))

        if len(loaded) == 1:
            name, data = loaded[0]
            result = await _run(convert_document, data, name, tgt, options)
            elapsed = int((time.perf_counter() - t0) * 1000)
            return JSONResponse(_store_result(result, name, tgt, elapsed))

        # Batch conversion -> zip all results
        zbuf = io.BytesIO()
        used_names = set()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, data in loaded:
                res = await _run(convert_document, data, name, tgt, options)
                out_name = res["filename"]
                if out_name in used_names:
                    stem, ext = os.path.splitext(out_name)
                    i = 2
                    while f"{stem}_{i}{ext}" in used_names:
                        i += 1
                    out_name = f"{stem}_{i}{ext}"
                used_names.add(out_name)
                zf.writestr(out_name, res["bytes"])
        zip_res = {
            "bytes": zbuf.getvalue(),
            "filename": f"converted_{tgt}_batch.zip",
            "ext": "zip",
            "mime": "application/zip",
            "meta": f"Batch converted {len(loaded)} files → {tgt.upper()}",
        }
        elapsed = int((time.perf_counter() - t0) * 1000)
        return JSONResponse(_store_result(zip_res, f"{len(loaded)} files", tgt, elapsed))

    except HTTPException:
        raise
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Conversion failed: {e}")


@app.post("/api/pdf/merge")
async def api_pdf_merge(files: List[UploadFile] = File(...)):
    if len(files) < 2:
        raise HTTPException(status_code=400, detail="Upload at least 2 PDF files to merge.")
    _check_size(files)
    t0 = time.perf_counter()
    try:
        loaded = []
        for f in files:
            data = await f.read()
            if data:
                loaded.append((f.filename or "doc.pdf", data))
        if len(loaded) < 2:
            raise HTTPException(status_code=400, detail="Need at least 2 non-empty PDFs.")
        result = await _run(merge_pdfs, loaded)
        elapsed = int((time.perf_counter() - t0) * 1000)
        return JSONResponse(_store_result(result, f"{len(loaded)} PDFs", "MERGED PDF", elapsed))
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Merge failed: {e}")


@app.post("/api/pdf/split")
async def api_pdf_split(
    file: UploadFile = File(...),
    page_range: str = Form(""),
    mode: str = Form("single"),
):
    _check_size([file])
    t0 = time.perf_counter()
    try:
        data = await file.read()
        if not data:
            raise HTTPException(status_code=400, detail="Uploaded PDF is empty.")
        result = await _run(split_pdf, data, file.filename or "document.pdf", page_range=page_range.strip() or None, mode=mode)
        elapsed = int((time.perf_counter() - t0) * 1000)
        return JSONResponse(_store_result(result, file.filename or "document.pdf", "SPLIT PDF", elapsed))
    except HTTPException:
        raise
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Split failed: {e}")


@app.get("/api/download/{job_id}")
async def api_download(job_id: str):
    _purge_expired()
    item = _RESULT_CACHE.get(job_id)
    if not item:
        raise HTTPException(status_code=404, detail="File expired or not found. Please convert again.")
    return FileResponse(item["path"], media_type=item["mime"], filename=item["filename"])


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8080)
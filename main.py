import asyncio
import io
import os
import re
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Tuple

import httpx
import pypdf
from fastapi import FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from engine import (
    calibrate_docx_grid_spacing,
    inject_orphan_footer_page_header,
    inspect_docx_layout_markers,
    render_docx_template,
    render_xlsx_template,
    scan_docx_variables,
    scan_xlsx_variables,
    trim_docx_trailing_empty_rows,
)

BASE_DIR = Path(__file__).resolve().parent
SAMPLES_DIR = BASE_DIR / "samples"
STORAGE_DIR = BASE_DIR / "storage"
GENERATED_DIR = BASE_DIR / "generated"
STATIC_DIR = BASE_DIR / "static"

for d in (SAMPLES_DIR, STORAGE_DIR, GENERATED_DIR, STATIC_DIR):
    d.mkdir(parents=True, exist_ok=True)

ONLYOFFICE_PUBLIC_URL = os.getenv("ONLYOFFICE_PUBLIC_URL", "http://localhost:8088")
# ONLYOFFICE 容器内部访问宿主机 FastAPI 的地址
BACKEND_INTERNAL_URL = os.getenv("BACKEND_INTERNAL_URL", "http://host.docker.internal:8000")

app = FastAPI(title="Contract Studio (Python + ONLYOFFICE)")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

templates_db: Dict[str, Dict[str, Any]] = {}
generated_db: Dict[str, Dict[str, Any]] = {}
save_events: Dict[str, asyncio.Event] = {}


async def _forcesave_onlyoffice(meta: Dict[str, Any]) -> bool:
    """
    主动通知 ONLYOFFICE CommandService 立即 forcesave 当前正在编辑的文档，
    并等待 callback 将最新修改落盘，用户无需手动按 Ctrl/Cmd+S。
    """
    doc_key = f"{meta['id']}_{meta['version']}"
    ev = asyncio.Event()
    save_events[meta["id"]] = ev
    try:
        async with httpx.AsyncClient(timeout=5.0) as client:
            resp = await client.post(
                f"{ONLYOFFICE_PUBLIC_URL}/coauthoring/CommandService.ashx",
                json={"c": "forcesave", "key": doc_key},
            )
            data = resp.json()
            # error=0 表示 ONLYOFFICE 已受理并即将触发 callback(status=6)
            # error=4 表示无未保存修改，直接放行
            if data.get("error") == 0:
                try:
                    await asyncio.wait_for(ev.wait(), timeout=3.5)
                    return True
                except asyncio.TimeoutError:
                    return False
    except Exception as exc:
        print(f"[ONLYOFFICE forcesave warn] {exc}")
    finally:
        if save_events.get(meta["id"]) is ev:
            save_events.pop(meta["id"], None)
    return False


def _scan_file(file_path: Path, doc_type: str) -> Tuple[List[Dict[str, Any]], List[str], Dict[str, List[str]]]:
    if doc_type == "docx":
        return scan_docx_variables(str(file_path))
    return scan_xlsx_variables(str(file_path))


def _register_template(filename: str, content: bytes, calibrate_grid: bool = True) -> Dict[str, Any]:
    ext = Path(filename).suffix.lower()
    if ext not in (".docx", ".xlsx"):
        raise HTTPException(status_code=400, detail="仅支持 .docx 或 .xlsx 文件")

    tpl_id = str(uuid.uuid4())
    file_path = STORAGE_DIR / f"{tpl_id}{ext}"
    file_path.write_bytes(content)

    doc_type = "docx" if ext == ".docx" else "xlsx"
    calibration = {"calibrated": False}
    if doc_type == "docx" and calibrate_grid:
        calibration = calibrate_docx_grid_spacing(str(file_path))

    variables, list_keys, list_fields = _scan_file(file_path, doc_type)

    meta = {
        "id": tpl_id,
        "name": filename,
        "type": doc_type,
        "ext": ext,
        "file_path": str(file_path),
        "version": int(time.time() * 1000),
        "variables": variables,
        "listKeys": list_keys,
        "listFields": list_fields,
        "calibration": calibration,
    }
    templates_db[tpl_id] = meta
    return _public_meta(meta)


def _public_meta(meta: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "id": meta["id"],
        "name": meta["name"],
        "type": meta["type"],
        "ext": meta["ext"],
        "version": meta["version"],
        "variables": meta["variables"],
        "listKeys": meta["listKeys"],
        "listFields": meta.get("listFields", {}),
        "calibration": meta.get("calibration", {"calibrated": False}),
    }


def _build_onlyoffice_config(
    doc_id: str,
    title: str,
    ext: str,
    version: int,
    file_url: str,
    mode: str = "edit",
    callback_url: str | None = None,
) -> Dict[str, Any]:
    file_type = ext.lstrip(".")
    doc_type = "word" if file_type == "docx" else "cell"
    config: Dict[str, Any] = {
        "documentType": doc_type,
        "type": "desktop",
        "width": "100%",
        "height": "100%",
        "document": {
            "fileType": file_type,
            "key": f"{doc_id}_{version}",
            "title": title,
            "url": file_url,
            "permissions": {
                "edit": mode == "edit",
                "download": True,
                "print": True,
                "review": False,
            },
        },
        "editorConfig": {
            "mode": mode,
            "lang": "zh-CN",
            "user": {"id": "user-1", "name": "合同管理员"},
            "customization": {
                "autosave": True,
                "forcesave": True,
                "compactHeader": True,
                "compactToolbar": False,
                "hideRightMenu": True,
                "plugins": True,
                "features": {
                    "spellcheck": {
                        "mode": False,
                        "change": False,
                    }
                },
            },
        },
    }
    if callback_url and mode == "edit":
        config["editorConfig"]["callbackUrl"] = callback_url
    return config


@app.get("/api/health")
async def health():
    oo_ready = False
    try:
        async with httpx.AsyncClient(timeout=2.0) as client:
            r = await client.get(f"{ONLYOFFICE_PUBLIC_URL}/healthcheck")
            oo_ready = r.status_code == 200 and r.text.strip().lower() == "true"
    except Exception:
        oo_ready = False
    return {
        "status": "ok",
        "onlyofficeUrl": ONLYOFFICE_PUBLIC_URL,
        "onlyofficeReady": oo_ready,
    }


@app.get("/api/samples")
async def list_samples():
    files = sorted(
        f.name for f in SAMPLES_DIR.iterdir() if f.suffix.lower() in (".docx", ".xlsx")
    )
    return {"samples": [{"name": n, "type": Path(n).suffix.lstrip(".")} for n in files]}


class LoadSampleReq(BaseModel):
    name: str


@app.post("/api/templates/load-sample")
async def load_sample(req: LoadSampleReq):
    safe_name = Path(req.name).name
    sample_path = SAMPLES_DIR / safe_name
    if not sample_path.exists():
        raise HTTPException(status_code=404, detail="示例模板不存在")
    return _register_template(safe_name, sample_path.read_bytes())


@app.post("/api/templates/upload")
async def upload_template(
    file: UploadFile = File(...),
    calibrate_grid: bool = Query(default=True),
):
    content = await file.read()
    return _register_template(file.filename or "untitled.docx", content, calibrate_grid=calibrate_grid)


@app.get("/api/templates/{tpl_id}")
async def get_template(tpl_id: str, sync: int = 1):
    meta = templates_db.get(tpl_id)
    if not meta:
        raise HTTPException(status_code=404, detail="模板不存在")
    if sync:
        await _forcesave_onlyoffice(meta)
    # 重新扫描一次，确保 ONLYOFFICE 刚保存的变量变化立刻可见
    variables, list_keys, list_fields = _scan_file(Path(meta["file_path"]), meta["type"])
    meta["variables"] = variables
    meta["listKeys"] = list_keys
    meta["listFields"] = list_fields
    return _public_meta(meta)


@app.get("/api/templates/{tpl_id}/file")
async def download_template(tpl_id: str, download: int = 0):
    meta = templates_db.get(tpl_id)
    if not meta or not os.path.exists(meta["file_path"]):
        raise HTTPException(status_code=404, detail="模板文件不存在")
    media_type = (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        if meta["type"] == "docx"
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    return FileResponse(
        meta["file_path"],
        media_type=media_type,
        filename=meta["name"] if download else None,
    )


@app.get("/api/templates/{tpl_id}/onlyoffice-config")
async def get_template_onlyoffice_config(tpl_id: str):
    meta = templates_db.get(tpl_id)
    if not meta:
        raise HTTPException(status_code=404, detail="模板不存在")
    file_url = f"{BACKEND_INTERNAL_URL}/api/templates/{tpl_id}/file?v={meta['version']}"
    callback_url = f"{BACKEND_INTERNAL_URL}/api/onlyoffice/callback/{tpl_id}"
    return {
        "onlyofficeUrl": ONLYOFFICE_PUBLIC_URL,
        "config": _build_onlyoffice_config(
            doc_id=tpl_id,
            title=meta["name"],
            ext=meta["ext"],
            version=meta["version"],
            file_url=file_url,
            mode="edit",
            callback_url=callback_url,
        ),
    }


@app.post("/api/onlyoffice/callback/{tpl_id}")
async def onlyoffice_callback(tpl_id: str, request: Request):
    """ONLYOFFICE 保存回调：status=2(文档关闭保存) 或 status=6(强制保存) 时拉取最新文档覆盖原模板。"""
    body = await request.json()
    status = body.get("status")
    meta = templates_db.get(tpl_id)

    if meta and status in (2, 6) and body.get("url"):
        download_url = body["url"]
        try:
            async with httpx.AsyncClient(timeout=30.0) as client:
                resp = await client.get(download_url)
                resp.raise_for_status()
                Path(meta["file_path"]).write_bytes(resp.content)
            # 仅在文档关闭(status=2)时更新 version；forcesave(status=6) 保持当前编辑会话 key 不变
            if status == 2:
                meta["version"] = int(time.time() * 1000)
            variables, list_keys, list_fields = _scan_file(Path(meta["file_path"]), meta["type"])
            meta["variables"] = variables
            meta["listKeys"] = list_keys
            meta["listFields"] = list_fields
            ev = save_events.get(tpl_id)
            if ev:
                ev.set()
        except Exception as exc:
            print(f"[ONLYOFFICE callback error] {exc}")
            return JSONResponse({"error": 1})

    return JSONResponse({"error": 0})


class RenderReq(BaseModel):
    data: Dict[str, Any] = {}
    keepUnmatched: bool = False
    absorbEmptyRows: bool = True
    repeatTableHeader: bool = True
    keepFooterTogether: bool = True


@app.post("/api/templates/{tpl_id}/render")
async def render_template(tpl_id: str, req: RenderReq):
    meta = templates_db.get(tpl_id)
    if not meta or not os.path.exists(meta["file_path"]):
        raise HTTPException(status_code=404, detail="模板不存在")

    # 渲染前自动触发一次 ONLYOFFICE forcesave，确保刚在网页里插入的变量立刻生效
    await _forcesave_onlyoffice(meta)

    gen_id = str(uuid.uuid4())
    ext = meta["ext"]
    out_path = GENERATED_DIR / f"{gen_id}{ext}"

    try:
        if meta["type"] == "docx":
            render_docx_template(
                meta["file_path"],
                str(out_path),
                req.data,
                keep_unmatched=req.keepUnmatched,
                absorb_empty_rows=req.absorbEmptyRows,
                repeat_table_header=req.repeatTableHeader,
                keep_footer_together=req.keepFooterTogether,
            )
        else:
            render_xlsx_template(meta["file_path"], str(out_path), req.data, req.keepUnmatched)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"动态生成失败：{exc}")

    base_name = Path(meta["name"]).stem.replace("-模板", "")
    client_suffix = f"-{str(req.data.get('client_name', ''))[:12]}" if req.data.get("client_name") else ""
    out_name = f"{base_name}{client_suffix}-已生成{ext}"

    gen_meta = {
        "id": gen_id,
        "name": out_name,
        "type": meta["type"],
        "ext": ext,
        "file_path": str(out_path),
        "version": int(time.time() * 1000),
    }
    generated_db[gen_id] = gen_meta

    # 对 Word 文档做真实分页闭环校验：
    # 1) 若仍有空行且空行把落款顶到了第 2 页，自动裁剪多余空行确保保持在 1 页；
    # 2) 若真实数据刚好填满前页，导致落款单独落在末页（无表头无数据），自动在末页顶部补上标题表头。
    if meta["type"] == "docx" and (req.absorbEmptyRows or (req.repeatTableHeader and req.keepFooterTogether)):
        await _polish_docx_pagination_with_onlyoffice(gen_meta, req)

    file_url = f"{BACKEND_INTERNAL_URL}/api/generated/{gen_id}?v={gen_meta['version']}"
    return {
        "generatedId": gen_id,
        "name": out_name,
        "type": meta["type"],
        "downloadUrl": f"/api/generated/{gen_id}?download=1",
        "pdfUrl": f"/api/generated/{gen_id}/pdf",
        "onlyofficeUrl": ONLYOFFICE_PUBLIC_URL,
        "onlyofficeConfig": _build_onlyoffice_config(
            doc_id=f"gen_{gen_id}",
            title=out_name,
            ext=ext,
            version=gen_meta["version"],
            file_url=file_url,
            mode="view",
        ),
    }


async def _polish_docx_pagination_with_onlyoffice(gen_meta: Dict[str, Any], req: RenderReq) -> None:
    out_path = gen_meta["file_path"]
    markers = inspect_docx_layout_markers(out_path)
    if not markers.get("hasMainTable") or not markers.get("hasBottomFooter"):
        return

    gen_id = gen_meta["id"]
    try:
        pdf_bytes = await _convert_to_pdf_via_onlyoffice(
            file_url=f"{BACKEND_INTERNAL_URL}/api/generated/{gen_id}?v={gen_meta['version']}",
            ext=gen_meta["ext"],
            title=gen_meta["name"],
            key=f"chk1_{gen_id}_{gen_meta['version']}",
        )
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))

        # 情况 1：数据未填满（表格末尾还有空白行），但空行导致落款溢出了第 1 页 -> 裁剪尾部空行保持 1 页
        if req.absorbEmptyRows and markers.get("trailingEmptyRows", 0) > 0 and len(reader.pages) >= 2:
            removed = trim_docx_trailing_empty_rows(out_path)
            if removed > 0:
                gen_meta["version"] = int(time.time() * 1000) + 1
                pdf_bytes = await _convert_to_pdf_via_onlyoffice(
                    file_url=f"{BACKEND_INTERNAL_URL}/api/generated/{gen_id}?v={gen_meta['version']}",
                    ext=gen_meta["ext"],
                    title=gen_meta["name"],
                    key=f"chk2_{gen_id}_{gen_meta['version']}",
                )
                reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))

        # 情况 2：真实数据填满前页，落款单独掉到最后一页（该页无任何表格数据和表头）-> 在末页顶部补齐表头
        if req.repeatTableHeader and req.keepFooterTogether and len(reader.pages) >= 2:
            last_text = re.sub(r"\s+", "", reader.pages[-1].extract_text() or "")
            h_mark = re.sub(r"\s+", "", markers.get("headerMarker", ""))
            f_mark = re.sub(r"\s+", "", markers.get("footerMarker", ""))
            if (not f_mark or f_mark in last_text) and h_mark and h_mark not in last_text:
                if inject_orphan_footer_page_header(out_path):
                    gen_meta["version"] = int(time.time() * 1000) + 2
    except Exception as exc:
        print(f"[Pagination polish warn] {exc}")


async def _convert_to_pdf_via_onlyoffice(file_url: str, ext: str, title: str, key: str) -> bytes:
    """调用 ONLYOFFICE 内置 Conversion API 导出所见即所得 PDF。"""
    payload = {
        "async": False,
        "filetype": ext.lstrip("."),
        "key": key,
        "outputtype": "pdf",
        "title": title,
        "url": file_url,
    }
    async with httpx.AsyncClient(timeout=60.0) as client:
        resp = await client.post(
            f"{ONLYOFFICE_PUBLIC_URL}/ConvertService.ashx",
            json=payload,
            headers={"Accept": "application/json"},
        )
        resp.raise_for_status()
        data = resp.json()
        if data.get("error"):
            raise HTTPException(status_code=500, detail=f"ONLYOFFICE 转 PDF 失败，错误码：{data['error']}")
        pdf_download_url = data.get("fileUrl")
        if not pdf_download_url:
            raise HTTPException(status_code=500, detail="ONLYOFFICE 未返回 PDF 下载地址")
        pdf_resp = await client.get(pdf_download_url)
        pdf_resp.raise_for_status()
        return pdf_resp.content


@app.get("/api/templates/{tpl_id}/pdf")
async def export_template_pdf(tpl_id: str):
    meta = templates_db.get(tpl_id)
    if not meta or not os.path.exists(meta["file_path"]):
        raise HTTPException(status_code=404, detail="模板文件不存在")
    file_url = f"{BACKEND_INTERNAL_URL}/api/templates/{tpl_id}/file?v={meta['version']}"
    pdf_bytes = await _convert_to_pdf_via_onlyoffice(
        file_url=file_url,
        ext=meta["ext"],
        title=meta["name"],
        key=f"tpl_pdf_{tpl_id}_{meta['version']}_{int(time.time())}",
    )
    pdf_name = f"{Path(meta['name']).stem}.pdf"
    from urllib.parse import quote
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(pdf_name)}"},
    )


@app.get("/api/generated/{gen_id}/pdf")
async def export_generated_pdf(gen_id: str):
    item = generated_db.get(gen_id)
    if not item or not os.path.exists(item["file_path"]):
        raise HTTPException(status_code=404, detail="生成文件不存在")
    file_url = f"{BACKEND_INTERNAL_URL}/api/generated/{gen_id}"
    pdf_bytes = await _convert_to_pdf_via_onlyoffice(
        file_url=file_url,
        ext=item["ext"],
        title=item["name"],
        key=f"pdf_{gen_id}_{int(time.time())}",
    )
    pdf_name = f"{Path(item['name']).stem}.pdf"
    from urllib.parse import quote
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(pdf_name)}"},
    )


@app.get("/api/generated/{gen_id}")
async def get_generated_file(gen_id: str, download: int = 0):
    item = generated_db.get(gen_id)
    if not item or not os.path.exists(item["file_path"]):
        raise HTTPException(status_code=404, detail="生成文件不存在")
    media_type = (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        if item["type"] == "docx"
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    return FileResponse(
        item["file_path"],
        media_type=media_type,
        filename=item["name"] if download else None,
    )


app.mount("/", StaticFiles(directory=str(STATIC_DIR), html=True), name="static")

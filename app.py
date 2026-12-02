import io
import json
import os
import urllib.parse
import uuid
from pathlib import Path
from typing import Dict, List, Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from pptx_engine import (
    generate_pptx_from_parsed,
    list_compatible_sheets,
    paginate_rows,
    parse_sheet,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

LOCAL_TEMPLATE_PATH = BASE_DIR / "templates" / "Template cat giam.pptx"
DEFAULT_TEMPLATE_PATH = (
    Path(r"d:\Haint28\CONG VIEC\20260824 QHĐC Thi truong\Template cat giam.pptx")
    if Path(r"d:\Haint28\CONG VIEC\20260824 QHĐC Thi truong\Template cat giam.pptx").exists()
    else LOCAL_TEMPLATE_PATH
)
DEFAULT_SAMPLE_EXCEL = Path(r"c:\Users\Hntna\Downloads\Tong hop dau tu v2026.11.30.16.45_upd VTZ.xlsx")

app = FastAPI(title="Slide Cắt Giảm Generator — Viettel Networks")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

# Lightweight in-memory session store (max 10 recent uploads)
EXCEL_SESSIONS: Dict[str, Dict] = {}
TEMPLATE_SESSIONS: Dict[str, Dict] = {}


def _trim_cache(cache: Dict, max_items: int = 10):
    while len(cache) > max_items:
        oldest = next(iter(cache))
        cache.pop(oldest, None)


@app.get("/")
def index():
    return FileResponse(
        str(STATIC_DIR / "index.html"),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate"},
    )


@app.get("/api/defaults")
def get_defaults():
    return {
        "template_exists": DEFAULT_TEMPLATE_PATH.exists(),
        "template_name": DEFAULT_TEMPLATE_PATH.name,
        "template_path": str(DEFAULT_TEMPLATE_PATH),
        "sample_excel_exists": DEFAULT_SAMPLE_EXCEL.exists(),
        "sample_excel_name": DEFAULT_SAMPLE_EXCEL.name,
    }


@app.post("/api/upload-excel")
async def upload_excel(
    file: Optional[UploadFile] = File(None),
    use_sample: bool = Form(False),
):
    if use_sample:
        if not DEFAULT_SAMPLE_EXCEL.exists():
            raise HTTPException(status_code=404, detail="Không tìm thấy file Excel mẫu trên máy.")
        excel_bytes = DEFAULT_SAMPLE_EXCEL.read_bytes()
        filename = DEFAULT_SAMPLE_EXCEL.name
    elif file is not None:
        excel_bytes = await file.read()
        filename = file.filename or "input.xlsx"
    else:
        raise HTTPException(status_code=400, detail="Vui lòng chọn file Excel đầu vào.")

    try:
        sheets = list_compatible_sheets(excel_bytes)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Lỗi đọc file Excel: {e}")

    if not sheets:
        raise HTTPException(
            status_code=400,
            detail="Không tìm thấy sheet nào đúng cấu trúc mẫu STL (hàng 2-3 có STT / Nội dung / VT / Tổng).",
        )

    session_id = str(uuid.uuid4())
    EXCEL_SESSIONS[session_id] = {"bytes": excel_bytes, "filename": filename, "sheets": sheets}
    _trim_cache(EXCEL_SESSIONS)

    # Default sheet preference: STL if available, else first compatible sheet
    default_sheet = next((s for s in sheets if "stl" in s.lower()), sheets[0])
    parsed = parse_sheet(excel_bytes, default_sheet)

    return {
        "session_id": session_id,
        "filename": filename,
        "sheets": sheets,
        "selected_sheet": default_sheet,
        "parsed": parsed,
    }


@app.post("/api/upload-template")
async def upload_template(file: UploadFile = File(...)):
    tpl_bytes = await file.read()
    if not (file.filename or "").lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="Vui lòng chọn file PowerPoint (.pptx).")
    tpl_id = str(uuid.uuid4())
    TEMPLATE_SESSIONS[tpl_id] = {"bytes": tpl_bytes, "filename": file.filename}
    _trim_cache(TEMPLATE_SESSIONS)
    return {"template_id": tpl_id, "filename": file.filename}


@app.get("/api/sheet/{session_id}")
def get_sheet_data(
    session_id: str,
    sheet_name: str,
    font_size: float = 7.5,
    line_spacing: float = 1.0,
    hide_zeros: bool = True,
    hide_uncut_in_diff: bool = True,
):
    sess = EXCEL_SESSIONS.get(session_id)
    if not sess:
        raise HTTPException(status_code=404, detail="Phiên làm việc đã hết hạn, vui lòng tải lại file Excel.")
    try:
        parsed = parse_sheet(sess["bytes"], sheet_name)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))

    # Also compute preview pagination counts for each mode
    pagination = {}
    for mode in ("pa1", "pa2", "diff"):
        pages = paginate_rows(
            parsed["rows"],
            mode=mode,
            font_size=font_size,
            hide_zeros=hide_zeros,
            hide_uncut_in_diff=hide_uncut_in_diff,
            line_spacing=line_spacing,
        )
        pagination[mode] = [[r["row_idx"] for r in pg] for pg in pages]

    return {"parsed": parsed, "pagination": pagination}


@app.post("/api/paginate")
async def compute_pagination(payload: dict):
    session_id = payload.get("session_id")
    sheet_name = payload.get("sheet_name")
    font_size = float(payload.get("font_size", 7.5))
    line_spacing = float(payload.get("line_spacing", 1.0))
    hide_zeros = bool(payload.get("hide_zeros", True))
    hide_uncut_in_diff = bool(payload.get("hide_uncut_in_diff", True))
    overrides = payload.get("text_overrides") or {}

    sess = EXCEL_SESSIONS.get(session_id)
    if not sess:
        raise HTTPException(status_code=404, detail="Phiên làm việc đã hết hạn.")

    parsed = parse_sheet(sess["bytes"], sheet_name)
    rows = parsed["rows"]
    for row in rows:
        for m in ("pa1", "pa2", "diff"):
            k = f"{sheet_name}::{row['row_idx']}::{m}"
            if k in overrides:
                if "t1" in overrides[k]:
                    row[m]["t1"] = overrides[k]["t1"]
                if "t2" in overrides[k]:
                    row[m]["t2"] = overrides[k]["t2"]

    pagination = {}
    for mode in ("pa1", "pa2", "diff"):
        pages = paginate_rows(
            rows,
            mode=mode,
            font_size=font_size,
            hide_zeros=hide_zeros,
            hide_uncut_in_diff=hide_uncut_in_diff,
            line_spacing=line_spacing,
        )
        pagination[mode] = [[r["row_idx"] for r in pg] for pg in pages]

    return {"pagination": pagination}


@app.post("/api/generate")
async def generate_pptx(payload: dict):
    session_id = payload.get("session_id")
    template_id = payload.get("template_id")
    sheet_names: List[str] = payload.get("sheet_names") or []
    sections: List[str] = payload.get("sections") or ["pa2", "diff"]
    year: str = str(payload.get("year") or "2027")
    font_size: float = float(payload.get("font_size", 7.5))
    line_spacing: float = float(payload.get("line_spacing", 1.0))
    hide_zeros: bool = bool(payload.get("hide_zeros", True))
    hide_uncut_in_diff: bool = bool(payload.get("hide_uncut_in_diff", True))
    highlight_cuts: bool = bool(payload.get("highlight_cuts", True))
    include_market_in_title: bool = bool(payload.get("include_market_in_title", True))
    text_overrides: Dict = payload.get("text_overrides") or {}

    sess = EXCEL_SESSIONS.get(session_id)
    if not sess:
        raise HTTPException(status_code=404, detail="Phiên làm việc đã hết hạn, vui lòng tải lại file Excel.")

    if not sheet_names:
        raise HTTPException(status_code=400, detail="Vui lòng chọn ít nhất 1 sheet.")
    if not sections:
        raise HTTPException(status_code=400, detail="Vui lòng chọn ít nhất 1 bảng nội dung để xuất.")

    if template_id and template_id in TEMPLATE_SESSIONS:
        tpl_bytes = TEMPLATE_SESSIONS[template_id]["bytes"]
    else:
        if not DEFAULT_TEMPLATE_PATH.exists():
            raise HTTPException(status_code=404, detail="Không tìm thấy file Template cat giam.pptx mặc định.")
        tpl_bytes = DEFAULT_TEMPLATE_PATH.read_bytes()

    parsed_sheets = [parse_sheet(sess["bytes"], sn) for sn in sheet_names]

    try:
        pptx_bytes, slide_count = generate_pptx_from_parsed(
            template_bytes=tpl_bytes,
            parsed_sheets=parsed_sheets,
            sections=sections,
            year=year,
            font_size=font_size,
            hide_zeros=hide_zeros,
            hide_uncut_in_diff=hide_uncut_in_diff,
            highlight_cuts=highlight_cuts,
            include_market_in_title=include_market_in_title,
            text_overrides=text_overrides,
            line_spacing=line_spacing,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Lỗi xuất PPTX: {e}")

    tag = "_".join(s["market_name"] for s in parsed_sheets[:3])
    if len(parsed_sheets) > 3:
        tag += f"_+{len(parsed_sheets)-3}"
    out_name = f"Bao_cao_Cat_giam_{tag}_{year}.pptx"
    encoded_name = urllib.parse.quote(out_name)

    return StreamingResponse(
        io.BytesIO(pptx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{encoded_name}",
            "X-Slide-Count": str(slide_count),
        },
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="127.0.0.1", port=8080, reload=False)

# -*- coding: utf-8 -*-
"""FastAPI 后端：拖拽上传 .xlsx -> 列映射 -> Claude 改写 -> 下载结果。

输出打包成 zip：
  - 已改好的 .xlsx（未提到的列原样保留）
  - AI 推断补充清单.xlsx
"""
import io
import json
import os
import zipfile
from typing import Optional

import anthropic
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from openpyxl import load_workbook

try:  # 本地 .env 便利加载，部署平台直接用环境变量
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass

from default_rules import DEFAULT_RULES
import excel_processor as xp
from claude_processor import process_row

app = FastAPI(title="角色卡任务表格规范化工具")

INDEX_HTML_PATH = os.path.join(os.path.dirname(__file__), "static", "index.html")


@app.get("/", response_class=HTMLResponse)
def index():
    with open(INDEX_HTML_PATH, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.get("/default-rules")
def get_default_rules():
    return JSONResponse({"rules": DEFAULT_RULES})


@app.post("/detect-columns")
async def detect_columns(file: UploadFile = File(...)):
    """读取表头，返回表头列表与自动推断的列映射，供前端确认/调整。"""
    data = await file.read()
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True)
        ws = wb.active
        headers = []
        for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            headers = [("" if c is None else str(c)) for c in row]
            break
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"无法读取 Excel：{e}")

    mapping = xp.detect_columns(headers)
    return JSONResponse({"headers": headers, "mapping": mapping})


@app.post("/process")
async def process(
    file: UploadFile = File(...),
    rules: str = Form(...),
    mapping: str = Form(...),
    api_key: Optional[str] = Form(None),
):
    """主处理流程：返回包含两份 xlsx 的 zip。"""
    key = (api_key or "").strip() or os.environ.get("ANTHROPIC_API_KEY", "").strip()
    if not key:
        raise HTTPException(status_code=400, detail="缺少 Anthropic API Key（请在页面填写或设置环境变量 ANTHROPIC_API_KEY）。")

    try:
        col_map = json.loads(mapping)
    except json.JSONDecodeError:
        raise HTTPException(status_code=400, detail="列映射格式错误。")

    data = await file.read()
    try:
        wb, ws, rows = xp.read_rows(data, col_map)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"读取 Excel 失败：{e}")

    if not rows:
        raise HTTPException(status_code=400, detail="表格里没有可处理的数据行。")

    report = xp.ProcessReport()

    # 机械检查：先做重名修正与空字段检测
    xp.dedup_names(rows, report)
    xp.detect_empty_fields(rows, col_map, report)

    client = anthropic.Anthropic(api_key=key)

    for row in rows:
        try:
            result = process_row(client, rules, row)
            xp.write_back(ws, col_map, row, result, report)
        except Exception as e:
            report.errors.append({"row": row.get("_row"), "error": str(e)})

    fixed_bytes = xp.workbook_to_bytes(wb)
    report_bytes = xp.build_inference_workbook(report)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("已规范化_任务表.xlsx", fixed_bytes)
        zf.writestr("AI推断补充清单.xlsx", report_bytes)
    zip_buf.seek(0)

    headers = {"Content-Disposition": 'attachment; filename="result.zip"'}
    return StreamingResponse(zip_buf, media_type="application/zip", headers=headers)


@app.get("/health")
def health():
    return {"status": "ok"}

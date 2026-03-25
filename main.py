"""
docx-export 服务：接收 AI 文本 / HTML / Markdown，返回格式化好的 .docx 文件。

启动方式：
    uvicorn main:app --host 0.0.0.0 --port 8900 --reload

接口：
    POST /export/docx   →  下载 .docx
"""

from fastapi import FastAPI, HTTPException
from fastapi.responses import Response
from pydantic import BaseModel, Field
from typing import Optional

from docx_builder import build_docx

app = FastAPI(title="Docx Export Service", version="1.0.0")


class ExportRequest(BaseModel):
    content: str = Field(..., min_length=1, description="AI 生成的内容（HTML / Markdown / 纯文本）")
    title: Optional[str] = Field(None, description="文档标题（可选，显示在首页）")
    filename: Optional[str] = Field(None, description="下载文件名（可选，不含 .docx 后缀）")


@app.post("/export/docx", summary="将 AI 内容导出为格式化 Word 文档")
async def export_docx(req: ExportRequest):
    try:
        docx_bytes = build_docx(req.content, title=req.title)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"生成文档失败: {e}")

    fname = (req.filename or req.title or "export").strip()
    if not fname.endswith(".docx"):
        fname += ".docx"

    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@app.get("/health")
async def health():
    return {"status": "ok"}

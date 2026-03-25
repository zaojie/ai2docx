# ai2docx

> AI Content → Formatted Word Document

将 AI 生成的文案（HTML / Markdown / 纯文本）一键转为**格式统一的 Word 文档（.docx）**，下载即用，无需手动调样式。

**适用场景：** ChatGPT / 豆包 / HiAgent 等大模型输出的内容，直接转成排版规范的公文或推文 Word 文档。

## 快速启动

```bash
pip install -r requirements.txt
uvicorn main:app --host 0.0.0.0 --port 8900 --reload
```

## 接口

### POST /export/docx

**请求体（JSON）：**

```json
{
  "content": "<h2>济南趵突泉</h2><p>天下第一泉……</p>",
  "title": "文旅推文",
  "filename": "趵突泉推文"
}
```

| 字段 | 类型 | 必填 | 说明 |
|------|------|------|------|
| content | string | 是 | AI 输出内容，支持 HTML / Markdown / 纯文本 |
| title | string | 否 | 文档首页大标题 |
| filename | string | 否 | 下载文件名（不含 .docx 后缀） |

**响应：** 直接返回 `.docx` 文件流，浏览器自动弹出下载。

## 排版规范

| 项目 | 设置 |
|------|------|
| 页面 | A4（21cm × 29.7cm） |
| 页边距 | 上下 2.54cm，左右 3.17cm |
| 正文字体 | 中文仿宋 / 英文 Times New Roman，四号（14pt） |
| 标题字体 | 中文黑体，一级 22pt → 四级 14pt |
| 行距 | 固定值 28pt |
| 首行缩进 | 2 字符（0.74cm） |
| 表格 | 表头蓝底白字，正文居中 |

## 与 Culture 项目集成

在 Culture 的前端或后端调用本服务即可。例如在生成文案后自动请求：

```python
import httpx

resp = await httpx.AsyncClient().post(
    "http://localhost:8900/export/docx",
    json={"content": ai_content, "title": "文旅推文"},
)
with open("output.docx", "wb") as f:
    f.write(resp.content)
```

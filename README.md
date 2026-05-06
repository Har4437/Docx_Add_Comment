# Word 文档批注 Web 服务设计

## 概述

基于 FastAPI 的 Web 服务，为上传的 DOCX 文档添加批注。批注直接写入文档，支持基于关键词的词组/句子批注，即使关键词被 XML 标签拆分也能正确处理。

## 核心功能

- **上传 DOCX 文档** — POST 上传文件，返回文档

## 依赖库

- `fastapi` — Web 框架
- `uvicorn` — ASGI 服务器
- `python-docx` — DOCX 文件操作
- `python-multipart` — 文件上传支持
- `pytest` — 测试框架

## 部署

- 目标环境：Windows 服务器
- 启动命令：`uvicorn main:app --host 0.0.0.0 --port 8000`


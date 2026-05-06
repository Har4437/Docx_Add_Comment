from io import BytesIO
import json
from urllib.parse import quote
from typing import Annotated

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import StreamingResponse
from pydantic import BaseModel, Field, ValidationError
import uvicorn

from service.annotator import DocxAnnotationError, DocxAnnotator, InvalidDocxError


# DOCX 下载响应使用的标准媒体类型。
DOCX_MEDIA_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)


def build_content_disposition(filename: str) -> str:
    """Build an ASCII-only Content-Disposition value for Starlette headers."""
    fallback = "".join(char if 32 <= ord(char) <= 126 else "_" for char in filename)
    fallback = fallback.replace("\\", "_").replace('"', "_")
    if not fallback or fallback == ".docx":
        fallback = "annotated.docx"

    encoded_filename = quote(filename, safe="")
    return f'attachment; filename="{fallback}"; filename*=UTF-8\'\'{encoded_filename}'

# FastAPI 应用入口。
app = FastAPI(title="DOCX Comment Annotator")


class CommentText(BaseModel):
    """单条批注文本，不能为空。"""

    text: str = Field(min_length=1)


class CommentInstruction(BaseModel):
    """一次关键词匹配及其对应的批注列表。"""

    target: str = Field(min_length=1)
    comments: list[CommentText] = Field(min_length=1)


@app.post("/annotate")
async def annotate_docx(
    file: Annotated[UploadFile, File()],
    comments: Annotated[str, Form()],
) -> StreamingResponse:
    """接收 DOCX 和 JSON 批注指令，返回添加批注后的 DOCX。"""
    print(comments)
    try:
        # comments 以表单字符串传入，这里先解析并交给 Pydantic 校验结构。
        instructions = [
            CommentInstruction(**item)
            for item in json.loads(comments)
        ]
    except (json.JSONDecodeError, TypeError, ValidationError) as exc:
        raise HTTPException(status_code=400, detail="Invalid comment instructions") from exc

    content = await file.read()
    annotator = DocxAnnotator()

    try:
        # API 层只负责输入输出转换，具体 DOCX 修改交给 DocxAnnotator。
        result = annotator.annotate(
            content,
            [
                {
                    "target": instruction.target,
                    "comments": [comment.text for comment in instruction.comments],
                }
                for instruction in instructions
            ],
        )
    except InvalidDocxError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except DocxAnnotationError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc

    output_name = file.filename or "annotated.docx"
    if not output_name.lower().endswith(".docx"):
        output_name = f"{output_name}.docx"

    # 使用流式响应返回二进制 DOCX，并设置下载文件名。
    return StreamingResponse(
        BytesIO(result),
        media_type=DOCX_MEDIA_TYPE,
        headers={
            "Content-Disposition": build_content_disposition(output_name),
        },
    )


def main() -> None:
    """直接启动本地开发服务。"""
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)


if __name__ == "__main__":
    main()

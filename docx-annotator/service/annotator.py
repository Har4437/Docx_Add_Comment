from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime, timezone
from io import BytesIO
import zipfile

# lxml 提供完整的 XPath 和父节点访问能力，是处理 DOCX XML 的核心依赖。
try:
    from lxml import etree
except ImportError as exc:
    raise RuntimeError(
        "缺少 lxml 依赖，请在 docx-annotator 目录执行：pip install -r requirements.txt"
    ) from exc


# WordprocessingML、关系文件和内容类型文件使用到的命名空间。
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

W_NS = NS["w"]
R_NS = NS["r"]
CT_NS = NS["ct"]
REL_NS = NS["rel"]

COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)
DOCX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
)


def qn(namespace: str, name: str) -> str:
    """生成 lxml 可识别的带命名空间标签名。"""
    return f"{{{namespace}}}{name}"


class DocxAnnotationError(Exception):
    pass


class InvalidDocxError(DocxAnnotationError):
    pass


@dataclass(frozen=True)
class TextChar:
    """记录段落中单个字符及其原始 run 样式。"""

    value: str
    run_props: etree._Element | None


@dataclass(frozen=True)
class PlannedComment:
    """记录待插入批注在扁平文本中的字符范围。"""

    comment_id: int
    start: int
    end: int
    text: str

    @property
    def length(self) -> int:
        return self.end - self.start


class DocxAnnotator:
    def annotate(self, docx_bytes: bytes, instructions: list[dict]) -> bytes:
        """根据关键词批注指令修改 DOCX 并返回新的文件字节。"""
        files = self._read_package(docx_bytes)
        document_root = self._parse_xml(files, "word/document.xml")
        comments_root = self._load_comments(files.get("word/comments.xml"))
        next_comment_id = self._next_comment_id(comments_root)

        added_comments: list[PlannedComment] = []
        for paragraph in self._body_paragraphs(document_root):
            paragraph_comments, next_comment_id = self._plan_paragraph_comments(
                paragraph,
                instructions,
                next_comment_id,
            )
            if paragraph_comments:
                self._rewrite_paragraph(paragraph, paragraph_comments)
                added_comments.extend(paragraph_comments)

        for planned in added_comments:
            self._append_comment(comments_root, planned)

        files["word/document.xml"] = self._serialize_xml(document_root)
        if added_comments:
            files["word/comments.xml"] = self._serialize_xml(comments_root)
            files["word/_rels/document.xml.rels"] = self._ensure_comments_relationship(
                files.get("word/_rels/document.xml.rels")
            )
            files["[Content_Types].xml"] = self._ensure_comments_content_type(
                files.get("[Content_Types].xml")
            )

        return self._write_package(files)

    def _read_package(self, docx_bytes: bytes) -> dict[str, bytes]:
        """读取 DOCX ZIP 包，并校验最小必需文件是否存在。"""
        try:
            with zipfile.ZipFile(BytesIO(docx_bytes), "r") as archive:
                files = {name: archive.read(name) for name in archive.namelist()}
        except zipfile.BadZipFile as exc:
            raise InvalidDocxError("Invalid DOCX package") from exc

        if "word/document.xml" not in files:
            raise InvalidDocxError("DOCX package is missing word/document.xml")
        if "[Content_Types].xml" not in files:
            raise InvalidDocxError("DOCX package is missing [Content_Types].xml")
        return files

    def _parse_xml(self, files: dict[str, bytes], name: str) -> etree._Element:
        """解析指定包内 XML，格式错误时转换为业务异常。"""
        try:
            return etree.fromstring(files[name])
        except (KeyError, etree.XMLSyntaxError) as exc:
            raise InvalidDocxError(f"DOCX package contains invalid {name}") from exc

    def _load_comments(self, comments_xml: bytes | None) -> etree._Element:
        """读取现有 comments.xml；没有批注文件时创建空批注根节点。"""
        if comments_xml:
            try:
                return etree.fromstring(comments_xml)
            except etree.XMLSyntaxError as exc:
                raise InvalidDocxError("DOCX package contains invalid word/comments.xml") from exc

        return etree.Element(qn(W_NS, "comments"), nsmap={"w": W_NS})

    def _next_comment_id(self, comments_root: etree._Element) -> int:
        """计算下一个可用的 Word 批注 ID。"""
        ids = []
        for comment in comments_root.findall("w:comment", namespaces=NS):
            value = comment.get(qn(W_NS, "id"))
            if value is not None and value.isdigit():
                ids.append(int(value))
        return max(ids, default=-1) + 1

    def _body_paragraphs(self, document_root: etree._Element) -> list[etree._Element]:
        """返回正文中的所有段落节点。"""
        body = document_root.find("w:body", namespaces=NS)
        if body is None:
            return []
        return body.xpath(".//w:p", namespaces=NS)

    def _plan_paragraph_comments(
        self,
        paragraph: etree._Element,
        instructions: list[dict],
        next_comment_id: int,
    ) -> tuple[list[PlannedComment], int]:
        """在段落扁平文本中查找目标词，并生成批注插入计划。"""
        text, _ = self._flatten_paragraph(paragraph)
        if not text:
            return [], next_comment_id

        planned: list[PlannedComment] = []
        for instruction in instructions:
            target = instruction.get("target", "")
            comments = instruction.get("comments", [])
            if not target or not comments:
                continue

            start = 0
            while True:
                index = text.find(target, start)
                if index == -1:
                    break

                for comment_text in comments:
                    planned.append(
                        PlannedComment(
                            comment_id=next_comment_id,
                            start=index,
                            end=index + len(target),
                            text=str(comment_text),
                        )
                    )
                    next_comment_id += 1

                start = index + 1

        return planned, next_comment_id

    def _flatten_paragraph(
        self,
        paragraph: etree._Element,
    ) -> tuple[str, list[TextChar]]:
        """把段落内分散的 w:t 文本合并为连续字符串。"""
        chars: list[TextChar] = []
        for text_node in paragraph.xpath(".//w:t", namespaces=NS):
            run = self._ancestor_run(text_node)
            run_props = None
            if run is not None:
                props = run.find("w:rPr", namespaces=NS)
                if props is not None:
                    run_props = deepcopy(props)

            for char in text_node.text or "":
                chars.append(TextChar(char, run_props))

        return "".join(char.value for char in chars), chars

    def _ancestor_run(self, node: etree._Element) -> etree._Element | None:
        """向上查找文本节点所属的 w:r 运行节点。"""
        parent = node.getparent()
        while parent is not None:
            if parent.tag == qn(W_NS, "r"):
                return parent
            parent = parent.getparent()
        return None

    def _rewrite_paragraph(
        self,
        paragraph: etree._Element,
        planned_comments: list[PlannedComment],
    ) -> None:
        """按字符边界重建段落，并在对应位置插入批注标记。"""
        _, chars = self._flatten_paragraph(paragraph)
        preserved_prefix = [
            deepcopy(child)
            for child in paragraph
            if child.tag == qn(W_NS, "pPr")
        ]

        for child in list(paragraph):
            paragraph.remove(child)
        for child in preserved_prefix:
            paragraph.append(child)

        # 先按字符边界插入批注事件，再重建文本 run，避免修改 XML 后位置漂移。
        for offset in range(len(chars) + 1):
            for comment in self._ending_comments(planned_comments, offset):
                paragraph.append(self._comment_range_end(comment.comment_id))
                paragraph.append(self._comment_reference_run(comment.comment_id))

            for comment in self._starting_comments(planned_comments, offset):
                paragraph.append(self._comment_range_start(comment.comment_id))

            if offset < len(chars):
                paragraph.append(self._text_run(chars[offset]))

    def _starting_comments(
        self,
        comments: list[PlannedComment],
        offset: int,
    ) -> list[PlannedComment]:
        """返回在当前字符偏移处开始的批注，长范围优先开始。"""
        return sorted(
            [comment for comment in comments if comment.start == offset],
            key=lambda comment: (-comment.length, comment.comment_id),
        )

    def _ending_comments(
        self,
        comments: list[PlannedComment],
        offset: int,
    ) -> list[PlannedComment]:
        """返回在当前字符偏移处结束的批注，短范围优先结束。"""
        return sorted(
            [comment for comment in comments if comment.end == offset],
            key=lambda comment: (comment.length, comment.comment_id),
        )

    def _text_run(self, char: TextChar) -> etree._Element:
        """使用原始样式创建单字符文本 run。"""
        run = etree.Element(qn(W_NS, "r"))
        if char.run_props is not None:
            run.append(deepcopy(char.run_props))
        text = etree.SubElement(run, qn(W_NS, "t"))
        text.text = char.value
        if char.value.isspace():
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return run

    def _comment_range_start(self, comment_id: int) -> etree._Element:
        """创建 Word 批注范围开始标记。"""
        element = etree.Element(qn(W_NS, "commentRangeStart"))
        element.set(qn(W_NS, "id"), str(comment_id))
        return element

    def _comment_range_end(self, comment_id: int) -> etree._Element:
        """创建 Word 批注范围结束标记。"""
        element = etree.Element(qn(W_NS, "commentRangeEnd"))
        element.set(qn(W_NS, "id"), str(comment_id))
        return element

    def _comment_reference_run(self, comment_id: int) -> etree._Element:
        """创建正文中可见的批注引用标记。"""
        run = etree.Element(qn(W_NS, "r"))
        ref = etree.SubElement(run, qn(W_NS, "commentReference"))
        ref.set(qn(W_NS, "id"), str(comment_id))
        return run

    def _append_comment(
        self,
        comments_root: etree._Element,
        planned: PlannedComment,
    ) -> None:
        """把批注正文追加到 word/comments.xml。"""
        comment = etree.SubElement(comments_root, qn(W_NS, "comment"))
        comment.set(qn(W_NS, "id"), str(planned.comment_id))
        comment.set(qn(W_NS, "author"), "Docx Annotator")
        comment.set(qn(W_NS, "initials"), "DA")
        comment.set(qn(W_NS, "date"), datetime.now(timezone.utc).isoformat())

        paragraph = etree.SubElement(comment, qn(W_NS, "p"))
        run = etree.SubElement(paragraph, qn(W_NS, "r"))
        text = etree.SubElement(run, qn(W_NS, "t"))
        text.text = planned.text
        text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def _ensure_comments_relationship(self, rels_xml: bytes | None) -> bytes:
        """确保 document.xml.rels 中存在 comments.xml 关系。"""
        if rels_xml:
            try:
                root = etree.fromstring(rels_xml)
            except etree.XMLSyntaxError as exc:
                raise InvalidDocxError("DOCX package contains invalid document.xml.rels") from exc
        else:
            root = etree.Element(qn(REL_NS, "Relationships"), nsmap={None: REL_NS})

        for relationship in root.findall(f"{{{REL_NS}}}Relationship"):
            if relationship.get("Type") == COMMENTS_REL_TYPE:
                return self._serialize_xml(root)

        used_ids = {
            relationship.get("Id")
            for relationship in root.findall(f"{{{REL_NS}}}Relationship")
        }
        rel_id = self._next_relationship_id(used_ids)
        relationship = etree.SubElement(root, qn(REL_NS, "Relationship"))
        relationship.set("Id", rel_id)
        relationship.set("Type", COMMENTS_REL_TYPE)
        relationship.set("Target", "comments.xml")
        return self._serialize_xml(root)

    def _next_relationship_id(self, used_ids: set[str | None]) -> str:
        """生成未被占用的 rId。"""
        number = 1
        while f"rId{number}" in used_ids:
            number += 1
        return f"rId{number}"

    def _ensure_comments_content_type(self, content_types_xml: bytes | None) -> bytes:
        """确保 [Content_Types].xml 声明 comments.xml 内容类型。"""
        if not content_types_xml:
            raise InvalidDocxError("DOCX package is missing [Content_Types].xml")

        try:
            root = etree.fromstring(content_types_xml)
        except etree.XMLSyntaxError as exc:
            raise InvalidDocxError("DOCX package contains invalid [Content_Types].xml") from exc

        for override in root.findall(f"{{{CT_NS}}}Override"):
            if override.get("PartName") == "/word/comments.xml":
                return self._serialize_xml(root)

        override = etree.SubElement(root, qn(CT_NS, "Override"))
        override.set("PartName", "/word/comments.xml")
        override.set("ContentType", COMMENTS_CONTENT_TYPE)
        return self._serialize_xml(root)

    def _serialize_xml(self, root: etree._Element) -> bytes:
        """按 Word 可接受的 XML 声明格式序列化节点。"""
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    def _write_package(self, files: dict[str, bytes]) -> bytes:
        """把修改后的包内文件重新写回 DOCX ZIP 字节流。"""
        output = BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, content in files.items():
                archive.writestr(name, content)
        return output.getvalue()

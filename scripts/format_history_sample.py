from __future__ import annotations

import copy
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
ET.register_namespace("w", W_NS)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
ET.register_namespace("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
ET.register_namespace("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture")
ET.register_namespace("m", "http://schemas.openxmlformats.org/officeDocument/2006/math")
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml")
ET.register_namespace("w15", "http://schemas.microsoft.com/office/word/2012/wordml")

Q_RE = re.compile(r"^\s*(\d+)[\.．、]\s*(.*)")
SECTION_RE = re.compile(r"^\s*[一二三四五六七八九十]+、")
DETAIL_RE = re.compile(r"^\s*(【详解】|【解析】|解析[:：]|详解[:：])")


def qname(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def element_text(el: ET.Element) -> str:
    return "".join(t.text or "" for t in el.findall(".//w:t", NS))


def is_paragraph(el: ET.Element) -> bool:
    return el.tag == qname("p")


def is_question_start(el: ET.Element) -> bool:
    if not is_paragraph(el):
        return False
    return bool(Q_RE.match(element_text(el).strip()))


def question_number(el: ET.Element) -> str | None:
    if not is_paragraph(el):
        return None
    match = Q_RE.match(element_text(el).strip())
    return match.group(1) if match else None


def is_section_heading(el: ET.Element) -> bool:
    if not is_paragraph(el):
        return False
    return bool(SECTION_RE.match(element_text(el).strip()))


def clone(el: ET.Element) -> ET.Element:
    return copy.deepcopy(el)


def make_text_paragraph(text: str) -> ET.Element:
    p = ET.Element(qname("p"))
    r = ET.SubElement(p, qname("r"))
    t = ET.SubElement(r, qname("t"))
    t.text = text
    return p


def replace_first_text(paragraph: ET.Element, replacer) -> bool:
    for text_node in paragraph.findall(".//w:t", NS):
        old = text_node.text or ""
        new = replacer(old)
        if new != old:
            text_node.text = new
            return True
    return False


def prefix_answer_paragraph(paragraph: ET.Element) -> ET.Element:
    new_para = clone(paragraph)

    def repl(text: str) -> str:
        return Q_RE.sub(r"答案：\2", text, count=1)

    if not replace_first_text(new_para, repl):
        return make_text_paragraph("答案：")
    if not element_text(new_para).strip().startswith("答案："):
        return make_text_paragraph("答案：" + element_text(new_para).strip())
    return new_para


def prefix_analysis_paragraph(paragraph: ET.Element) -> ET.Element:
    new_para = clone(paragraph)
    text_nodes = new_para.findall(".//w:t", NS)
    if text_nodes:
        text_nodes[0].text = "解析：" + (text_nodes[0].text or "")
        return new_para
    return make_text_paragraph("解析：")


def find_answer_heading(children: list[ET.Element]) -> int:
    for index, child in enumerate(children):
        text = element_text(child).strip()
        if text in {"参考答案", "答案", "答案与解析", "参考答案与解析"}:
            return index
    raise RuntimeError("未找到参考答案区。")


def parse_answer_blocks(answer_children: list[ET.Element]) -> tuple[dict[str, list[ET.Element]], list[ET.Element]]:
    starts: list[tuple[str, int]] = []
    for index, child in enumerate(answer_children):
        number = question_number(child)
        if number:
            starts.append((number, index))

    blocks: dict[str, list[ET.Element]] = {}
    preface = answer_children[: starts[0][1]] if starts else answer_children
    for pos, (number, start) in enumerate(starts):
        end = starts[pos + 1][1] if pos + 1 < len(starts) else len(answer_children)
        blocks[number] = answer_children[start:end]
    return blocks, preface


def split_answer_and_analysis(block: list[ET.Element]) -> tuple[list[ET.Element], list[ET.Element]]:
    detail_index = None
    for index, child in enumerate(block):
        if is_paragraph(child) and DETAIL_RE.match(element_text(child).strip()):
            detail_index = index
            break

    if detail_index is None:
        return block[:1], block[1:]
    return block[:detail_index], block[detail_index:]


def inserted_nodes_for(block: list[ET.Element] | None) -> tuple[list[ET.Element], str]:
    if not block:
        return [make_text_paragraph("答案："), make_text_paragraph("解析：")], "missing_answer_block"

    answer_nodes, analysis_nodes = split_answer_and_analysis(block)
    inserted: list[ET.Element] = []

    if answer_nodes:
        inserted.append(prefix_answer_paragraph(answer_nodes[0]))
        inserted.extend(clone(node) for node in answer_nodes[1:])
    else:
        inserted.append(make_text_paragraph("答案："))

    if analysis_nodes:
        inserted.append(prefix_analysis_paragraph(analysis_nodes[0]))
        inserted.extend(clone(node) for node in analysis_nodes[1:])
    else:
        inserted.append(make_text_paragraph("解析："))

    return inserted, "ok"


def format_docx(source: Path, output: Path, report_path: Path) -> None:
    with zipfile.ZipFile(source) as zin:
        document_xml = zin.read("word/document.xml")

    root = ET.fromstring(document_xml)
    body = root.find("w:body", NS)
    if body is None:
        raise RuntimeError("word/document.xml 中未找到 w:body。")

    children = list(body)
    answer_heading_index = find_answer_heading(children)
    before_answer = children[:answer_heading_index]
    answer_tail = [
        child
        for child in children[answer_heading_index + 1 :]
        if child.tag != qname("sectPr")
    ]
    sect_pr = next((child for child in children if child.tag == qname("sectPr")), None)

    answer_blocks, answer_preface = parse_answer_blocks(answer_tail)

    question_starts: list[tuple[str, int]] = []
    for index, child in enumerate(before_answer):
        number = question_number(child)
        if number:
            question_starts.append((number, index))

    insert_before: dict[int, list[ET.Element]] = {}
    question_report = []

    for pos, (number, start) in enumerate(question_starts):
        next_question = question_starts[pos + 1][1] if pos + 1 < len(question_starts) else len(before_answer)
        boundary = next_question
        for index in range(start + 1, next_question):
            if is_section_heading(before_answer[index]):
                boundary = index
                break

        nodes, status = inserted_nodes_for(answer_blocks.get(number))
        insert_before.setdefault(boundary, []).extend(nodes)
        question_report.append(
            {
                "question": number,
                "insert_before_body_index": boundary,
                "answer_block_status": status,
                "answer_block_elements": len(answer_blocks.get(number, [])),
            }
        )

    new_children: list[ET.Element] = []
    for index, child in enumerate(before_answer):
        if index in insert_before:
            new_children.extend(insert_before[index])
        new_children.append(child)
    if len(before_answer) in insert_before:
        new_children.extend(insert_before[len(before_answer)])
    if sect_pr is not None:
        new_children.append(sect_pr)

    body.clear()
    body.extend(new_children)

    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir) / output.name
        shutil.copy2(source, tmp_path)
        with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                else:
                    data = zin.read(item.filename)
                zout.writestr(item, data)
        shutil.move(str(tmp_path), output)

    report = {
        "source": str(source),
        "output": str(output),
        "answer_heading_body_index": answer_heading_index,
        "question_count": len(question_starts),
        "answer_block_count": len(answer_blocks),
        "answer_preface_elements": [
            {
                "type": child.tag.rsplit("}", 1)[-1],
                "text": element_text(child),
            }
            for child in answer_preface
            if element_text(child).strip()
        ],
        "questions": question_report,
        "unmatched_answer_blocks": sorted(set(answer_blocks) - {number for number, _ in question_starts}, key=int),
    }
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> int:
    root = Path(__file__).resolve().parents[1]
    source_dir = root / "历史" / "历史"
    output_dir = root / "历史" / "历史处理"
    matches = sorted(source_dir.glob("第1课*中华文明*.docx"))
    if not matches:
        raise RuntimeError("未找到样本文档：第1课*中华文明*.docx")

    source = matches[0]
    output = output_dir / f"{source.stem}_formatted_sample.docx"
    report = output_dir / f"{source.stem}_formatted_sample_report.json"
    format_docx(source, output, report)
    print(f"source={source}")
    print(f"output={output}")
    print(f"report={report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

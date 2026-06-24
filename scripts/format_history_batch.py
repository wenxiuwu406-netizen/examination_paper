from __future__ import annotations

import copy
import json
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS, "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}

ET.register_namespace("w", W_NS)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
ET.register_namespace("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
ET.register_namespace("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture")
ET.register_namespace("m", "http://schemas.openxmlformats.org/officeDocument/2006/math")
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml")
ET.register_namespace("w15", "http://schemas.microsoft.com/office/word/2012/wordml")

ANSWER_LABEL = "\u7b54\u6848\uff1a"
ANALYSIS_LABEL = "\u89e3\u6790\uff1a"

Q_RE = re.compile(r"^\s*(\d+)[\.\uff0e\u3001]\s*(.*)")
SECTION_RE = re.compile(r"^\s*[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+[\u3001\uff0e\.]")
DETAIL_RE = re.compile(
    r"^\s*(\u3010\u8be6\u89e3\u3011|\u3010\u89e3\u6790\u3011|\u89e3\u6790[:\uff1a]|\u8be6\u89e3[:\uff1a])"
)
DETAIL_MARKER_RE = re.compile(r"^\s*\u3010\u8be6\u89e3\u3011\s*")
COMPACT_ANSWER_RE = re.compile(r"(\d+)[\.\uff0e\u3001]\s*(?:\u7b54\u6848[:\uff1a])?\s*([A-Z]+)")
EXPLICIT_ANSWER_RE = re.compile(r"^\s*\u7b54\u6848[:\uff1a]")
CHOOSE_ANSWER_RE = re.compile(r"^\s*(?:\u3010\u89e3\u6790\u3011)?\s*\u9009\s*([A-Z])")
ANSWER_HEADINGS = {
    "\u53c2\u8003\u7b54\u6848",
    "\u7b54\u6848",
    "\u7b54\u6848\u4e0e\u89e3\u6790",
    "\u53c2\u8003\u7b54\u6848\u4e0e\u89e3\u6790",
}


def qname(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def element_text(el: ET.Element) -> str:
    return "".join(t.text or "" for t in el.findall(".//w:t", NS))


def clone(el: ET.Element) -> ET.Element:
    return copy.deepcopy(el)


def is_paragraph(el: ET.Element) -> bool:
    return el.tag == qname("p")


def is_section_properties(el: ET.Element) -> bool:
    return el.tag == qname("sectPr")


def question_number(el: ET.Element) -> str | None:
    if not is_paragraph(el):
        return None
    match = Q_RE.match(element_text(el).strip())
    return match.group(1) if match else None


def is_section_heading(el: ET.Element) -> bool:
    if not is_paragraph(el):
        return False
    return bool(SECTION_RE.match(element_text(el).strip()))


def make_text_paragraph(text: str) -> ET.Element:
    p = ET.Element(qname("p"))
    r = ET.SubElement(p, qname("r"))
    t = ET.SubElement(r, qname("t"))
    t.text = text
    return p


def make_empty_paragraph() -> ET.Element:
    return ET.Element(qname("p"))


def is_empty_element(el: ET.Element) -> bool:
    return not element_text(el).strip()


def replace_first_text(paragraph: ET.Element, replacer) -> bool:
    for text_node in paragraph.findall(".//w:t", NS):
        old = text_node.text or ""
        new = replacer(old)
        if new != old:
            text_node.text = new
            return True
    return False


def prefix_answer_paragraph(paragraph: ET.Element) -> ET.Element:
    text = element_text(paragraph).strip()
    explicit = EXPLICIT_ANSWER_RE.match(text)
    if explicit:
        return make_text_paragraph(ANSWER_LABEL + text[explicit.end() :].strip())

    match = Q_RE.match(text)
    if match:
        return make_text_paragraph(ANSWER_LABEL + match.group(2).strip())

    return make_text_paragraph(ANSWER_LABEL + text)


def prefix_analysis_paragraph(paragraph: ET.Element) -> ET.Element:
    new_para = clone(paragraph)
    text_nodes = new_para.findall(".//w:t", NS)
    if text_nodes:
        text_nodes[0].text = DETAIL_MARKER_RE.sub("", text_nodes[0].text or "", count=1)
        text_nodes[0].text = ANALYSIS_LABEL + (text_nodes[0].text or "")
        return new_para
    return make_text_paragraph(ANALYSIS_LABEL)


def find_answer_heading(children: list[ET.Element]) -> int:
    for index, child in enumerate(children):
        text = element_text(child).strip()
        if text in ANSWER_HEADINGS:
            return index
    raise RuntimeError("answer heading not found")


def compact_answer_pairs(text: str) -> list[tuple[str, str]]:
    pairs = [(match.group(1), match.group(2)) for match in COMPACT_ANSWER_RE.finditer(text)]
    return pairs if len(pairs) >= 2 else []


def parse_answer_blocks(
    answer_children: list[ET.Element],
) -> tuple[dict[str, list[ET.Element]], list[ET.Element], list[list[ET.Element]]]:
    blocks: dict[str, list[ET.Element]] = {}
    preface: list[ET.Element] = []
    unnumbered_blocks: list[list[ET.Element]] = []
    current_number: str | None = None
    current_nodes: list[ET.Element] = []
    current_unnumbered: list[ET.Element] = []

    def flush_numbered() -> None:
        nonlocal current_number, current_nodes
        if current_number is not None:
            blocks[current_number] = current_nodes
        current_number = None
        current_nodes = []

    def flush_unnumbered() -> None:
        nonlocal current_unnumbered
        useful = [node for node in current_unnumbered if not is_empty_element(node)]
        if useful:
            unnumbered_blocks.append(useful)
        current_unnumbered = []

    for child in answer_children:
        if is_section_properties(child) or is_empty_element(child):
            continue

        text = element_text(child).strip()
        compact_pairs = compact_answer_pairs(text)
        if compact_pairs:
            flush_numbered()
            flush_unnumbered()
            for number, answer in compact_pairs:
                blocks[number] = [make_text_paragraph(f"{number}\uff0e{answer}")]
            continue

        number = question_number(child)
        if number:
            flush_numbered()
            flush_unnumbered()
            current_number = number
            current_nodes = [child]
            continue

        if is_section_heading(child):
            flush_numbered()
            flush_unnumbered()
            continue

        if current_number is not None:
            current_nodes.append(child)
        elif blocks:
            current_unnumbered.append(child)
        else:
            preface.append(child)

    flush_numbered()
    flush_unnumbered()
    return blocks, preface, unnumbered_blocks


def split_answer_and_analysis(block: list[ET.Element]) -> tuple[list[ET.Element], list[ET.Element]]:
    for index, child in enumerate(block):
        if is_paragraph(child) and EXPLICIT_ANSWER_RE.match(element_text(child).strip()):
            leading_analysis = []
            for node in block[:index]:
                if not is_paragraph(node):
                    leading_analysis.append(node)
                    continue
                match = Q_RE.match(element_text(node).strip())
                if match and not match.group(2).strip():
                    continue
                leading_analysis.append(node)
            answer_nodes = [child] + block[index + 1 :]
            return answer_nodes, leading_analysis

    if block and is_paragraph(block[0]):
        match = Q_RE.match(element_text(block[0]).strip())
        if match and not match.group(2).strip() and len(block) > 1:
            choose_match = CHOOSE_ANSWER_RE.match(element_text(block[1]).strip())
            if choose_match:
                answer = make_text_paragraph(f"{match.group(1)}\uff0e{choose_match.group(1)}")
                return [answer], []
            detail_index = None
            for index, child in enumerate(block[1:], start=1):
                if is_paragraph(child) and DETAIL_RE.match(element_text(child).strip()):
                    detail_index = index
                    break
            if detail_index is None:
                return block[1:], []
            return block[1:detail_index], block[detail_index:]

    detail_index = None
    for index, child in enumerate(block):
        if is_paragraph(child) and DETAIL_RE.match(element_text(child).strip()):
            detail_index = index
            break
    if detail_index is None:
        return block[:1], block[1:]
    return block[:detail_index], block[detail_index:]


def inserted_nodes_for(block: list[ET.Element] | None, add_blank_after: bool) -> tuple[list[ET.Element], str]:
    if not block:
        nodes = [make_text_paragraph(ANSWER_LABEL), make_text_paragraph(ANALYSIS_LABEL)]
        if add_blank_after:
            nodes.append(make_empty_paragraph())
        return nodes, "missing_answer_block"

    answer_nodes, analysis_nodes = split_answer_and_analysis(block)
    inserted: list[ET.Element] = []

    if answer_nodes:
        inserted.append(prefix_answer_paragraph(answer_nodes[0]))
        inserted.extend(clone(node) for node in answer_nodes[1:])
    else:
        inserted.append(make_text_paragraph(ANSWER_LABEL))

    if analysis_nodes:
        inserted.append(prefix_analysis_paragraph(analysis_nodes[0]))
        inserted.extend(clone(node) for node in analysis_nodes[1:])
    else:
        inserted.append(make_text_paragraph(ANALYSIS_LABEL))

    if add_blank_after:
        inserted.append(make_empty_paragraph())
    return inserted, "ok"


def document_counts(root: ET.Element) -> dict[str, int]:
    return {
        "paragraphs": len(root.findall(".//w:body/w:p", NS)),
        "tables": len(root.findall(".//w:tbl", NS)),
        "drawings": len(root.findall(".//w:drawing", NS)),
        "pict": len(root.findall(".//w:pict", NS)),
        "omath": len(root.findall(".//m:oMath", NS)),
        "omath_para": len(root.findall(".//m:oMathPara", NS)),
    }


def format_docx(source: Path, output: Path, report_path: Path) -> dict:
    with zipfile.ZipFile(source) as zin:
        document_xml = zin.read("word/document.xml")

    root = ET.fromstring(document_xml)
    source_counts = document_counts(root)
    body = root.find("w:body", NS)
    if body is None:
        raise RuntimeError("w:body not found")

    children = list(body)
    answer_heading_index = find_answer_heading(children)
    before_answer = children[:answer_heading_index]
    answer_tail = [child for child in children[answer_heading_index + 1 :] if not is_section_properties(child)]
    sect_pr = next((child for child in children if is_section_properties(child)), None)

    answer_blocks, answer_preface, unnumbered_answer_blocks = parse_answer_blocks(answer_tail)
    original_unnumbered_answer_block_count = len(unnumbered_answer_blocks)
    question_starts: list[tuple[str, int]] = []
    for index, child in enumerate(before_answer):
        number = question_number(child)
        if number:
            question_starts.append((number, index))

    if not question_starts:
        raise RuntimeError("question starts not found before answer area")

    answer_assignments: dict[int, tuple[list[ET.Element] | None, str, str | None]] = {}
    used_answer_numbers: set[str] = set()
    last_question_pos_by_number = {number: pos for pos, (number, _) in enumerate(question_starts)}

    for pos, (number, _) in enumerate(question_starts):
        if last_question_pos_by_number[number] != pos:
            answer_assignments[pos] = (None, "duplicate_question_number_not_assigned", None)
        elif number in answer_blocks:
            answer_assignments[pos] = (answer_blocks[number], "ok", number)
            used_answer_numbers.add(number)

    missing_positions = [pos for pos in range(len(question_starts)) if pos not in answer_assignments]
    unmatched_numbers = [number for number in answer_blocks if number not in used_answer_numbers]

    while missing_positions and unnumbered_answer_blocks:
        pos = missing_positions.pop(0)
        answer_assignments[pos] = (unnumbered_answer_blocks.pop(0), "fallback_unnumbered_answer_section", None)

    if len(missing_positions) == len(unmatched_numbers):
        for pos, source_number in zip(missing_positions, unmatched_numbers):
            answer_assignments[pos] = (answer_blocks[source_number], f"fallback_number_mismatch_from_{source_number}", source_number)
            used_answer_numbers.add(source_number)
        missing_positions = []

    remaining_unmatched_numbers = sorted(set(answer_blocks) - used_answer_numbers, key=int)
    insert_before: dict[int, list[ET.Element]] = {}
    question_report = []

    for pos, (number, start) in enumerate(question_starts):
        next_question = question_starts[pos + 1][1] if pos + 1 < len(question_starts) else len(before_answer)
        boundary = next_question
        for index in range(start + 1, next_question):
            if is_section_heading(before_answer[index]):
                boundary = index
                break

        block, status, assigned_answer_number = answer_assignments.get(pos, (None, "missing_answer_block", None))
        nodes, insert_status = inserted_nodes_for(block, add_blank_after=pos + 1 < len(question_starts))
        if status == "ok":
            status = insert_status
        insert_before.setdefault(boundary, []).extend(nodes)
        question_report.append(
            {
                "question": number,
                "insert_before_body_index": boundary,
                "answer_block_status": status,
                "assigned_answer_number": assigned_answer_number,
                "answer_block_elements": len(block or []),
            }
        )

    new_children: list[ET.Element] = []
    for index, child in enumerate(before_answer):
        if index in insert_before:
            new_children.extend(insert_before[index])
        new_children.append(child)
    if len(before_answer) in insert_before:
        new_children.extend(insert_before[len(before_answer)])
    if remaining_unmatched_numbers:
        new_children.append(make_text_paragraph("\u672a\u5339\u914d\u7b54\u6848\u89e3\u6790\uff08\u9700\u4eba\u5de5\u786e\u8ba4\uff09"))
        for number in remaining_unmatched_numbers:
            new_children.extend(clone(node) for node in answer_blocks[number])
    if sect_pr is not None:
        new_children.append(sect_pr)

    body.clear()
    body.extend(new_children)
    output_counts = document_counts(root)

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
        "unnumbered_answer_block_count": original_unnumbered_answer_block_count,
        "source_counts": source_counts,
        "output_counts": output_counts,
        "answer_preface_elements": [
            {"type": child.tag.rsplit("}", 1)[-1], "text": element_text(child)}
            for child in answer_preface
            if element_text(child).strip()
        ],
        "questions": question_report,
        "unmatched_answer_blocks": remaining_unmatched_numbers,
        "unmatched_answer_blocks_preserved_at_end": bool(remaining_unmatched_numbers),
    }
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def main() -> int:
    root = Path(__file__).resolve().parents[1]
    source_dir = root / "\u5386\u53f2" / "\u5386\u53f2"
    output_dir = root / "\u5386\u53f2" / "\u5386\u53f2\u5904\u7406"
    reports_dir = output_dir / "_reports"
    output_dir.mkdir(parents=True, exist_ok=True)
    reports_dir.mkdir(parents=True, exist_ok=True)

    files = sorted(source_dir.glob("*.docx"))
    summary = {
        "source_dir": str(source_dir),
        "output_dir": str(output_dir),
        "total_files": len(files),
        "processed": 0,
        "failed": 0,
        "files": [],
    }

    for source in files:
        output = output_dir / f"{source.stem}_formatted.docx"
        report_path = reports_dir / f"{source.stem}_formatted_report.json"
        try:
            report = format_docx(source, output, report_path)
            summary["processed"] += 1
            summary["files"].append(
                {
                    "file": source.name,
                    "status": "ok",
                    "output": str(output),
                    "report": str(report_path),
                    "question_count": report["question_count"],
                    "answer_block_count": report["answer_block_count"],
                    "unmatched_answer_blocks": report["unmatched_answer_blocks"],
                    "answer_preface_count": len(report["answer_preface_elements"]),
                    "source_counts": report["source_counts"],
                    "output_counts": report["output_counts"],
                }
            )
            print(f"OK {source.name} questions={report['question_count']} answers={report['answer_block_count']}")
        except Exception as exc:
            summary["failed"] += 1
            summary["files"].append({"file": source.name, "status": "failed", "error": str(exc)})
            print(f"FAIL {source.name}: {exc}")

    summary_path = reports_dir / "history_batch_summary.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"SUMMARY {summary_path}")
    print(f"processed={summary['processed']} failed={summary['failed']} total={summary['total_files']}")
    return 0 if summary["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())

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
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"w": W_NS, "m": M_NS}

ET.register_namespace("w", W_NS)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
ET.register_namespace("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
ET.register_namespace("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture")
ET.register_namespace("m", M_NS)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml")
ET.register_namespace("w15", "http://schemas.microsoft.com/office/word/2012/wordml")

ANSWER_LABEL = "\u7b54\u6848\uff1a"
ANALYSIS_LABEL = "\u89e3\u6790\uff1a"

Q_RE = re.compile(r"^\s*(\d+)(?:[\uff0e\u3001]|\.(?!\d))\s*(.*)")
SECTION_RE = re.compile(r"^\s*[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+[\u3001\uff0e\.]")
ANSWER_MARKER_RE = re.compile(r"^\s*(?:\d+[\.\uff0e\u3001]\s*)?(?:\u3010\u7b54\u6848\u3011|\u7b54\u6848[:\uff1a])\s*")
DETAIL_RE = re.compile(
    r"^\s*(?:\d+[\.\uff0e\u3001]\s*)?(\u3010\u8be6\u89e3\u3011|\u3010\u89e3\u6790\u3011|\u3010\u5206\u6790\u3011|\u89e3\u6790\u3011|\u89e3\u6790[:\uff1a]|\u8be6\u89e3[:\uff1a]|\u3010\u89e3\u3011|\u3010\u8bc1\u660e\u3011)"
)
DETAIL_MARKER_RE = re.compile(r"^\s*\u3010\u8be6\u89e3\u3011\s*")
CHOOSE_ANSWER_RE = re.compile(r"^\s*(?:\u3010\u89e3\u6790\u3011)?\s*\u9009\s*([A-Z])")
COMPACT_ANSWER_RE = re.compile(r"(\d+)(?:[\uff0e\u3001]|\.(?!\d))\s*(?:\u3010\u7b54\u6848\u3011|\u7b54\u6848[:\uff1a])?\s*([A-Z]+)")
OPTION_DETAIL_RE = re.compile(r"^\s*(\d+)(?:[\uff0e\u3001]|\.(?!\d))\s*([A-Z]+)(?=\s*(?:\u3010?\u89e3\u6790|\u89e3\u6790\u3011))")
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


def is_empty_element(el: ET.Element) -> bool:
    return (
        not element_text(el).strip()
        and len(el.findall(".//m:oMath", NS)) == 0
        and len(el.findall(".//w:drawing", NS)) == 0
        and len(el.findall(".//w:pict", NS)) == 0
    )


def question_number(el: ET.Element) -> str | None:
    if not is_paragraph(el):
        return None
    match = Q_RE.match(element_text(el).strip())
    return match.group(1) if match else None


def is_section_heading(el: ET.Element) -> bool:
    if not is_paragraph(el):
        return False
    return bool(SECTION_RE.match(element_text(el).strip()))


def is_material_heading(el: ET.Element) -> bool:
    if not is_paragraph(el):
        return False
    text = element_text(el).strip()
    return text.startswith("\u9605\u8bfb\u4e0b\u9762")


def make_text_paragraph(text: str) -> ET.Element:
    p = ET.Element(qname("p"))
    r = ET.SubElement(p, qname("r"))
    t = ET.SubElement(r, qname("t"))
    t.text = text
    return p


def make_empty_paragraph() -> ET.Element:
    return ET.Element(qname("p"))


def paragraph_text_nodes(paragraph: ET.Element) -> list[ET.Element]:
    return paragraph.findall(".//w:t", NS)


def remove_text_prefix(paragraph: ET.Element, char_count: int) -> None:
    remaining = char_count
    for text_node in paragraph_text_nodes(paragraph):
        if remaining <= 0:
            break
        text = text_node.text or ""
        if remaining >= len(text):
            text_node.text = ""
            remaining -= len(text)
        else:
            text_node.text = text[remaining:]
            remaining = 0


def prepend_label(paragraph: ET.Element, label: str) -> ET.Element:
    new_run = ET.Element(qname("r"))
    text_node = ET.SubElement(new_run, qname("t"))
    text_node.text = label
    paragraph.insert(0, new_run)
    return paragraph


def prefix_answer_paragraph(paragraph: ET.Element) -> ET.Element:
    text = element_text(paragraph).strip()
    answer_match = ANSWER_MARKER_RE.match(text)
    q_match = Q_RE.match(text)

    new_para = clone(paragraph)
    if answer_match:
        remove_text_prefix(new_para, answer_match.end())
        return prepend_label(new_para, ANSWER_LABEL)
    if q_match:
        remove_text_prefix(new_para, q_match.end(1) + 1)
        rest = element_text(new_para).strip()
        marker = ANSWER_MARKER_RE.match(rest)
        if marker:
            remove_text_prefix(new_para, marker.end())
        return prepend_label(new_para, ANSWER_LABEL)
    return prepend_label(new_para, ANSWER_LABEL)


def prefix_analysis_paragraph(paragraph: ET.Element) -> ET.Element:
    return prepend_label(clean_analysis_node(paragraph), ANALYSIS_LABEL)


def clean_analysis_node(node: ET.Element) -> ET.Element:
    new_node = clone(node)
    if is_paragraph(new_node):
        text = element_text(new_node).strip()
        marker = DETAIL_RE.match(text)
        if marker:
            remove_text_prefix(new_node, marker.end())
    return new_node


def find_answer_heading(children: list[ET.Element]) -> int:
    for index, child in enumerate(children):
        text = element_text(child).strip()
        normalized = text.rstrip(":\uff1a")
        if normalized in ANSWER_HEADINGS:
            return index
    fallback_indexes: list[int] = []
    for index, child in enumerate(children):
        text = element_text(child).strip()
        if index > len(children) // 2 and text.startswith("\u8bfe\u65f6\u4f5c\u4e1a"):
            fallback_indexes.append(index)
    if fallback_indexes:
        return fallback_indexes[-1]
    for index, child in enumerate(children):
        text = element_text(child).strip()
        if index <= len(children) // 2:
            continue
        if "\u7b2c" not in text or ("\u8bfe" not in text and "\u5355\u5143" not in text):
            continue
        next_text = ""
        for next_child in children[index + 1 :]:
            next_text = element_text(next_child).strip()
            if next_text:
                break
        if next_text.startswith("\u4e00\u3001\u9009\u62e9\u9898"):
            return index
    raise RuntimeError("answer heading not found")


def compact_answer_pairs(text: str) -> list[tuple[str, str]]:
    matches = list(COMPACT_ANSWER_RE.finditer(text))
    pairs = [(match.group(1), match.group(2)) for match in matches]
    if len(pairs) < 2:
        return []

    remainder_parts: list[str] = []
    last_end = 0
    for match in matches:
        remainder_parts.append(text[last_end : match.start()])
        last_end = match.end()
    remainder_parts.append(text[last_end:])
    remainder = "".join(remainder_parts)
    remainder = re.sub(r"[\s,，;；、:：()\[\]（）【】\.。]+", "", remainder)
    if remainder:
        return []
    return pairs


def is_answer_block_start(child: ET.Element) -> str | None:
    if not is_paragraph(child):
        return None
    text = element_text(child).strip()
    match = Q_RE.match(text)
    if not match:
        return None
    rest = match.group(2).strip()
    if ANSWER_MARKER_RE.match(text):
        return match.group(1)
    if DETAIL_RE.match(text):
        return match.group(1)
    if OPTION_DETAIL_RE.match(text):
        return match.group(1)
    if not rest:
        return match.group(1)
    if re.fullmatch(r"[A-Z]+", rest):
        return match.group(1)
    if rest[0].isdigit() or rest[0] in {"(", "\uff08", "[", "\u3010", "+", "-", "\u2212", "\u00b1"}:
        return match.group(1)
    return None


def paragraph_has_nontext_content(paragraph: ET.Element) -> bool:
    return (
        len(paragraph.findall(".//m:oMath", NS)) > 0
        or len(paragraph.findall(".//w:drawing", NS)) > 0
        or len(paragraph.findall(".//w:pict", NS)) > 0
    )


def answer_marker_has_content(paragraph: ET.Element) -> bool:
    text = element_text(paragraph).strip()
    match = ANSWER_MARKER_RE.match(text)
    if not match:
        return bool(text) or paragraph_has_nontext_content(paragraph)
    return bool(text[match.end() :].strip()) or paragraph_has_nontext_content(paragraph)


def parse_answer_block_sequence(answer_children: list[ET.Element]) -> tuple[list[tuple[str, list[ET.Element]]], list[ET.Element], list[list[ET.Element]]]:
    grouped_blocks = parse_grouped_marker_blocks(answer_children)
    if grouped_blocks is not None:
        return grouped_blocks

    block_sequence: list[tuple[str, list[ET.Element]]] = []
    preface: list[ET.Element] = []
    unnumbered_blocks: list[list[ET.Element]] = []
    current_number: str | None = None
    current_nodes: list[ET.Element] = []
    current_unnumbered: list[ET.Element] = []
    current_marker: str | None = None

    def flush_numbered() -> None:
        nonlocal current_number, current_nodes, current_marker
        if current_number is not None:
            block_sequence.append((current_number, current_nodes))
        current_number = None
        current_nodes = []
        current_marker = None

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
        grouped_marker_match = GROUPED_MARKER_RE.match(text) if is_paragraph(child) else None
        if grouped_marker_match and not paragraph_has_nontext_content(child):
            marker = grouped_marker_match.group(1)
            grouped_chunks = split_inline_numbered_text(grouped_marker_match.group(2))
            if grouped_chunks:
                flush_numbered()
                flush_unnumbered()
                grouped_nodes = [
                    (number, make_text_paragraph(f"{number}\uff0e{marker}{content}"))
                    for number, content in grouped_chunks
                ]
                if len(grouped_nodes) == 1:
                    current_number = grouped_nodes[0][0]
                    current_nodes = [grouped_nodes[0][1]]
                    current_marker = marker
                else:
                    for number, node in grouped_nodes:
                        block_sequence.append((number, [node]))
                    current_marker = None
                continue

        compact_pairs = compact_answer_pairs(text) if is_paragraph(child) else []
        if compact_pairs:
            flush_numbered()
            flush_unnumbered()
            for number, answer in compact_pairs:
                block_sequence.append((number, [make_text_paragraph(f"{number}\uff0e\u3010\u7b54\u6848\u3011{answer}")]))
            continue

        number = is_answer_block_start(child)
        if number:
            flush_numbered()
            flush_unnumbered()
            current_number = number
            current_nodes = [child]
            current_marker = None
            continue

        if is_section_heading(child):
            flush_numbered()
            flush_unnumbered()
            continue

        if current_number is not None:
            q_match = Q_RE.match(text) if is_paragraph(child) else None
            if current_marker and current_marker != "\u3010\u7b54\u6848\u3011" and q_match:
                marker = current_marker
                flush_numbered()
                flush_unnumbered()
                current_number = q_match.group(1)
                current_marker = marker
                current_nodes = [make_text_paragraph(f"{current_number}\uff0e{marker}{q_match.group(2).strip()}")]
                continue

            if (
                current_marker == "\u3010\u7b54\u6848\u3011"
                and is_paragraph(child)
                and not paragraph_has_nontext_content(child)
            ):
                prefix, later_chunks = split_later_numbered_text(text, current_number)
                if later_chunks:
                    if prefix:
                        current_nodes.append(make_text_paragraph(prefix))
                    flush_numbered()
                    flush_unnumbered()
                    for later_number, content in later_chunks:
                        block_sequence.append(
                            (
                                later_number,
                                [make_text_paragraph(f"{later_number}\uff0e\u3010\u7b54\u6848\u3011{content}")],
                            )
                        )
                    continue
            current_nodes.append(child)
        elif block_sequence:
            current_unnumbered.append(child)
        else:
            preface.append(child)

    flush_numbered()
    flush_unnumbered()
    return block_sequence, preface, unnumbered_blocks


def parse_answer_blocks(answer_children: list[ET.Element]) -> tuple[dict[str, list[ET.Element]], list[ET.Element], list[list[ET.Element]]]:
    block_sequence, preface, unnumbered_blocks = parse_answer_block_sequence(answer_children)
    blocks: dict[str, list[ET.Element]] = {}
    for number, nodes in block_sequence:
        blocks[number] = nodes
    return blocks, preface, unnumbered_blocks


def has_concentrated_answer_block(block_sequence: list[tuple[str, list[ET.Element]]]) -> bool:
    for _, block in block_sequence:
        seen_detail = False
        q_paragraphs_before_detail = 0
        for node in block:
            if not is_paragraph(node):
                continue
            text = element_text(node).strip()
            if DETAIL_RE.match(text):
                seen_detail = True
            if not seen_detail and Q_RE.match(text):
                q_paragraphs_before_detail += 1
        if q_paragraphs_before_detail >= 2:
            return True
    return False


def normalize_concentrated_answer_blocks(
    block_sequence: list[tuple[str, list[ET.Element]]],
) -> list[tuple[str, list[ET.Element]]]:
    seen_numbers: set[str] = set()
    has_duplicate_number = False
    for number, _ in block_sequence:
        if number in seen_numbers:
            has_duplicate_number = True
            break
        seen_numbers.add(number)

    if not has_concentrated_answer_block(block_sequence) and not has_duplicate_number:
        return block_sequence

    blocks: dict[str, list[ET.Element]] = {}
    order: list[str] = []
    current_number: str | None = None

    def append_node(number: str, node: ET.Element) -> None:
        nonlocal current_number
        if number not in blocks:
            blocks[number] = []
            order.append(number)
        blocks[number].append(node)
        current_number = number

    for fallback_number, block in block_sequence:
        for node in block:
            target_number: str | None = None
            if is_paragraph(node):
                text = element_text(node).strip()
                q_match = Q_RE.match(text)
                if q_match:
                    target_number = q_match.group(1)
            if target_number is None:
                target_number = current_number or fallback_number
            append_node(target_number, node)

    rebalance_unmarked_analysis_to_next_question(blocks, order)
    return [(number, blocks[number]) for number in order]


def has_explicit_analysis_marker(block: list[ET.Element]) -> bool:
    return any(
        is_paragraph(node) and DETAIL_RE.match(element_text(node).strip())
        for node in block
    )


def unmarked_next_analysis_split_index(block: list[ET.Element]) -> int | None:
    seen_explicit_analysis = False
    for index, node in enumerate(block):
        if not is_paragraph(node):
            continue
        text = element_text(node).strip()
        if DETAIL_RE.match(text):
            seen_explicit_analysis = True
            continue
        if not seen_explicit_analysis:
            continue
        if Q_RE.match(text) or ANSWER_MARKER_RE.match(text):
            continue
        if text.startswith("\u672c\u9898\u8003\u67e5"):
            return index
    return None


def rebalance_unmarked_analysis_to_next_question(
    blocks: dict[str, list[ET.Element]], order: list[str]
) -> None:
    for index, number in enumerate(order[:-1]):
        next_number = order[index + 1]
        if not number.isdigit() or not next_number.isdigit():
            continue
        if int(next_number) != int(number) + 1:
            continue
        if not has_explicit_analysis_marker(blocks[number]):
            continue
        if has_explicit_analysis_marker(blocks[next_number]):
            continue

        split_index = unmarked_next_analysis_split_index(blocks[number])
        if split_index is None:
            continue
        moving_nodes = blocks[number][split_index:]
        blocks[number] = blocks[number][:split_index]
        blocks[next_number].extend(moving_nodes)


def split_numbered_groups(items: list[tuple[str, int]]) -> list[list[tuple[str, int]]]:
    groups: list[list[tuple[str, int]]] = []
    current: list[tuple[str, int]] = []
    previous_number: int | None = None
    for number, index in items:
        current_number = int(number)
        if current and previous_number is not None and current_number <= previous_number:
            groups.append(current)
            current = []
        current.append((number, index))
        previous_number = current_number
    if current:
        groups.append(current)
    return groups


def split_answer_groups(block_sequence: list[tuple[str, list[ET.Element]]]) -> list[list[tuple[str, list[ET.Element]]]]:
    groups: list[list[tuple[str, list[ET.Element]]]] = []
    current: list[tuple[str, list[ET.Element]]] = []
    previous_number: int | None = None
    for number, block in block_sequence:
        current_number = int(number)
        if current and previous_number is not None and current_number <= previous_number:
            groups.append(current)
            current = []
        current.append((number, block))
        previous_number = current_number
    if current:
        groups.append(current)
    return groups


GROUPED_MARKER_RE = re.compile(r"^\s*(\u3010\u7b54\u6848\u3011|\u3010\u8be6\u89e3\u3011|\u3010\u89e3\u6790\u3011|\u3010\u5206\u6790\u3011)\s*(.*)")
INLINE_NUMBER_RE = re.compile(r"(\d+)(?:[\uff0e\u3001]|\.(?!\d))")


def split_inline_numbered_text(text: str) -> list[tuple[str, str]]:
    matches = list(INLINE_NUMBER_RE.finditer(text))
    if not matches:
        return []
    chunks: list[tuple[str, str]] = []
    for index, match in enumerate(matches):
        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        content = text[start:end].strip()
        if content:
            chunks.append((match.group(1), content))
    return chunks


def split_later_numbered_text(text: str, current_number: str) -> tuple[str, list[tuple[str, str]]]:
    if not current_number.isdigit():
        return text, []
    matches = [
        match
        for match in INLINE_NUMBER_RE.finditer(text)
        if match.group(1).isdigit() and int(match.group(1)) > int(current_number)
    ]
    if not matches:
        return text, []
    prefix = text[: matches[0].start()].strip()
    chunks: list[tuple[str, str]] = []
    for index, match in enumerate(matches):
        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        content = text[start:end].strip()
        if content:
            chunks.append((match.group(1), content))
    return prefix, chunks


def parse_grouped_marker_blocks(answer_children: list[ET.Element]) -> tuple[list[tuple[str, list[ET.Element]]], list[ET.Element], list[list[ET.Element]]] | None:
    blocks: dict[str, list[ET.Element]] = {}
    order: list[str] = []
    preface: list[ET.Element] = []
    current_number: str | None = None
    current_marker: str | None = None
    saw_grouped_marker = False

    def append_node(number: str, node: ET.Element) -> None:
        if number not in blocks:
            blocks[number] = []
            order.append(number)
        blocks[number].append(node)

    for child in answer_children:
        if is_section_properties(child) or is_empty_element(child):
            continue
        if not is_paragraph(child):
            if current_number is not None:
                append_node(current_number, child)
            else:
                preface.append(child)
            continue

        text = element_text(child).strip()
        if not saw_grouped_marker and is_answer_block_start(child):
            return None
        marker_match = GROUPED_MARKER_RE.match(text)
        if marker_match and not paragraph_has_nontext_content(child):
            marker = marker_match.group(1)
            chunks = split_inline_numbered_text(marker_match.group(2))
            if chunks:
                saw_grouped_marker = True
                current_marker = marker
                for number, content in chunks:
                    current_number = number
                    append_node(number, make_text_paragraph(f"{number}\uff0e{marker}{content}"))
                continue

        q_match = Q_RE.match(text)
        if saw_grouped_marker and q_match and current_marker in {"\u3010\u8be6\u89e3\u3011", "\u3010\u89e3\u6790\u3011"}:
            number = q_match.group(1)
            current_number = number
            content = q_match.group(2).strip()
            append_node(number, make_text_paragraph(f"{number}\uff0e{current_marker}{content}"))
            continue

        if current_number is not None:
            append_node(current_number, child)
        else:
            preface.append(child)

    if not saw_grouped_marker:
        return None
    return [(number, blocks[number]) for number in order], preface, []


def split_answer_and_analysis(block: list[ET.Element]) -> tuple[list[ET.Element], list[ET.Element]]:
    if block and is_paragraph(block[0]):
        first_text = element_text(block[0]).strip()
        embedded_answer_index = first_text.find("\u3010\u7b54\u6848\u3011")
        if embedded_answer_index > 0:
            detail_index = None
            for inner_index, inner_child in enumerate(block[1:], start=1):
                if is_paragraph(inner_child) and DETAIL_RE.match(element_text(inner_child).strip()):
                    detail_index = inner_index
                    break
            if detail_index is None:
                answer_nodes = [block[0]]
                analysis_nodes = block[1:]
            else:
                answer_nodes = block[:detail_index]
                analysis_nodes = block[detail_index:]
            answer_first = clone(answer_nodes[0])
            remove_text_prefix(answer_first, embedded_answer_index + len("\u3010\u7b54\u6848\u3011"))
            return [answer_first, *answer_nodes[1:]], analysis_nodes

    if block and is_paragraph(block[0]):
        option_detail_match = OPTION_DETAIL_RE.match(element_text(block[0]).strip())
        if option_detail_match:
            analysis_first = clone(block[0])
            remove_text_prefix(analysis_first, option_detail_match.end(2))
            answer = make_text_paragraph(f"{option_detail_match.group(1)}\uff0e\u3010\u7b54\u6848\u3011{option_detail_match.group(2)}")
            return [answer], [analysis_first, *block[1:]]

    for index, child in enumerate(block):
        if is_paragraph(child) and ANSWER_MARKER_RE.match(element_text(child).strip()):
            if index > 0:
                return block[index:], block[:index]
            detail_index = None
            for inner_index, inner_child in enumerate(block[index + 1 :], start=index + 1):
                if is_paragraph(inner_child) and DETAIL_RE.match(element_text(inner_child).strip()):
                    detail_index = inner_index
                    break
            if answer_marker_has_content(child):
                if detail_index is None:
                    answer_nodes = [child]
                    analysis_nodes = block[index + 1 :]
                else:
                    answer_nodes = block[index:detail_index]
                    analysis_nodes = block[detail_index:]
            else:
                if detail_index is None:
                    answer_nodes = block[index + 1 :]
                    analysis_nodes = []
                else:
                    answer_nodes = block[index + 1 : detail_index]
                    analysis_nodes = block[detail_index:]
            return answer_nodes, analysis_nodes

    if block and is_paragraph(block[0]):
        match = Q_RE.match(element_text(block[0]).strip())
        if match and not match.group(2).strip() and len(block) > 1:
            choose_match = CHOOSE_ANSWER_RE.match(element_text(block[1]).strip())
            if choose_match:
                answer = make_text_paragraph(f"{match.group(1)}\uff0e\u3010\u7b54\u6848\u3011{choose_match.group(1)}")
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
        inserted.extend(clean_analysis_node(node) for node in analysis_nodes[1:])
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


def has_protected_or_table_content(node: ET.Element) -> bool:
    return (
        node.tag == qname("tbl")
        or len(node.findall(".//w:drawing", NS)) > 0
        or len(node.findall(".//w:pict", NS)) > 0
        or len(node.findall(".//m:oMath", NS)) > 0
        or len(node.findall(".//m:oMathPara", NS)) > 0
    )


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

    answer_block_sequence, answer_preface, unnumbered_answer_blocks = parse_answer_block_sequence(answer_tail)
    answer_block_sequence = normalize_concentrated_answer_blocks(answer_block_sequence)
    answer_blocks: dict[str, list[ET.Element]] = {}
    duplicate_answer_numbers: set[str] = set()
    for number, block in answer_block_sequence:
        if number in answer_blocks:
            duplicate_answer_numbers.add(number)
        answer_blocks[number] = block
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
    used_answer_blocks: set[int] = set()
    grouped_assignment_used = False

    question_groups = split_numbered_groups(question_starts)
    answer_groups = split_answer_groups(answer_block_sequence)
    if duplicate_answer_numbers and len(answer_groups) > 1 and len(question_groups) > 1:
        grouped_assignment_used = True
        if len(answer_groups) <= len(question_groups):
            group_pairs = zip(
                range(len(question_groups) - len(answer_groups), len(question_groups)),
                range(len(answer_groups)),
            )
        else:
            group_pairs = zip(range(len(question_groups)), range(len(answer_groups)))

        question_group_start_pos = 0
        group_start_positions: list[int] = []
        for group in question_groups:
            group_start_positions.append(question_group_start_pos)
            question_group_start_pos += len(group)

        answer_block_index = 0
        answer_group_start_indexes: list[int] = []
        for group in answer_groups:
            answer_group_start_indexes.append(answer_block_index)
            answer_block_index += len(group)

        for question_group_index, answer_group_index in group_pairs:
            q_group = question_groups[question_group_index]
            a_group = answer_groups[answer_group_index]
            a_by_number = {number: (block, answer_group_start_indexes[answer_group_index] + offset) for offset, (number, block) in enumerate(a_group)}
            q_start_pos = group_start_positions[question_group_index]
            for offset, (number, _) in enumerate(q_group):
                if number in a_by_number:
                    block, block_index = a_by_number[number]
                    answer_assignments[q_start_pos + offset] = (block, "ok", number)
                    used_answer_numbers.add(number)
                    used_answer_blocks.add(block_index)

    if not grouped_assignment_used:
        last_question_pos_by_number = {number: pos for pos, (number, _) in enumerate(question_starts)}

        for pos, (number, _) in enumerate(question_starts):
            if last_question_pos_by_number[number] != pos:
                answer_assignments[pos] = (None, "duplicate_question_number_not_assigned", None)
            elif number in answer_blocks:
                answer_assignments[pos] = (answer_blocks[number], "ok", number)
                used_answer_numbers.add(number)
                for index, (answer_number, block) in enumerate(answer_block_sequence):
                    if answer_number == number and block is answer_blocks[number]:
                        used_answer_blocks.add(index)
                        break

    missing_positions = [pos for pos in range(len(question_starts)) if pos not in answer_assignments]
    unmatched_blocks = [
        (index, number, block)
        for index, (number, block) in enumerate(answer_block_sequence)
        if index not in used_answer_blocks
    ]
    unmatched_numbers = [number for _, number, _ in unmatched_blocks]

    while missing_positions and unnumbered_answer_blocks:
        pos = missing_positions.pop(0)
        answer_assignments[pos] = (unnumbered_answer_blocks.pop(0), "fallback_unnumbered_answer_section", None)

    if len(missing_positions) == len(unmatched_numbers):
        for pos, (block_index, source_number, block) in zip(missing_positions, unmatched_blocks):
            answer_assignments[pos] = (block, f"fallback_number_mismatch_from_{source_number}", source_number)
            used_answer_numbers.add(source_number)
            used_answer_blocks.add(block_index)
        missing_positions = []

    remaining_unmatched_blocks = [
        (index, number, block)
        for index, (number, block) in enumerate(answer_block_sequence)
        if index not in used_answer_blocks
    ]
    remaining_unmatched_labels = [f"{number}#{index + 1}" for index, number, _ in remaining_unmatched_blocks]
    insert_before: dict[int, list[ET.Element]] = {}
    question_report = []

    for pos, (number, start) in enumerate(question_starts):
        next_question = question_starts[pos + 1][1] if pos + 1 < len(question_starts) else len(before_answer)
        boundary = next_question
        for index in range(start + 1, next_question):
            if is_section_heading(before_answer[index]) or is_material_heading(before_answer[index]):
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
    if remaining_unmatched_blocks:
        new_children.append(make_text_paragraph("\u672a\u5339\u914d\u7b54\u6848\u89e3\u6790\uff08\u9700\u4eba\u5de5\u786e\u8ba4\uff09"))
        for _, _, block in remaining_unmatched_blocks:
            new_children.extend(clone(node) for node in block)
    preserved_answer_preface = [
        node for node in answer_preface if not is_empty_element(node) and has_protected_or_table_content(node)
    ]
    if preserved_answer_preface:
        new_children.append(make_text_paragraph("\u7b54\u6848\u533a\u539f\u59cb\u8868\u683c\u6216\u56fe\u6587\uff08\u4fdd\u7559\uff09"))
        new_children.extend(clone(node) for node in preserved_answer_preface)
    if sect_pr is not None:
        new_children.append(sect_pr)

    body.clear()
    body.extend(new_children)
    output_counts = document_counts(root)
    protected_keys = ("drawings", "pict", "omath", "omath_para", "tables")
    decreased = {
        key: {"source": source_counts[key], "output": output_counts[key]}
        for key in protected_keys
        if output_counts[key] < source_counts[key]
    }
    if decreased:
        raise RuntimeError(f"protected Word content decreased: {decreased}")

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
        "answer_block_count": len(answer_block_sequence),
        "unnumbered_answer_block_count": original_unnumbered_answer_block_count,
        "source_counts": source_counts,
        "output_counts": output_counts,
        "answer_preface_elements": [
            {"type": child.tag.rsplit("}", 1)[-1], "text": element_text(child)}
            for child in answer_preface
            if element_text(child).strip()
        ],
        "questions": question_report,
        "unmatched_answer_blocks": remaining_unmatched_labels,
        "unmatched_answer_blocks_preserved_at_end": bool(remaining_unmatched_blocks),
        "answer_preface_protected_preserved_at_end": len(preserved_answer_preface),
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def main() -> int:
    root = Path(__file__).resolve().parents[1]
    source_dir = root / "\u6570\u5b66" / "\u6570\u5b66"
    output_dir = root / "\u6570\u5b66" / "\u6570\u5b66\u5904\u7406"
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

    summary_path = reports_dir / "math_batch_summary.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"SUMMARY {summary_path}")
    print(f"processed={summary['processed']} failed={summary['failed']} total={summary['total_files']}")
    return 0 if summary["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())

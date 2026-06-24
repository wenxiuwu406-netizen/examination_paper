from __future__ import annotations

import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import format_math_batch as base


SOURCE_DIR = Path("英语") / "英语"
OUTPUT_DIR = Path("英语") / "英语处理"
REPORT_DIR = OUTPUT_DIR / "_reports"
SAMPLE_PATTERN = "Unit 1*Assessing Your Progress*必修第二册*.docx"

SECTION_RE = re.compile(r"^[一二三四五六七八九十]+[、\.．](.+)")
ANSWER_SECTION_RE = re.compile(r"^(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|[一二三四五六七八九十]+)[\.．、](.+)")
QUESTION_RE = re.compile(r"^\s*(?:[（(]\s*[　 ]*[）)]\s*)?(\d+|[lI])[\.\uff0e]\s*(.+)")
ANSWER_HEADING_RE = re.compile(r"^【(.+)】$")
READING_PART_RE = re.compile(r"^[A-Z][:：]?$")
COMBINED_ANSWER_RE = re.compile(r"^\s*(\d+)[\.\uff0e]\s*答案与解析[:：]\s*(.+)")
NUMBERED_OPTION_ANALYSIS_RE = re.compile(r"^\s*\d+[\.\uff0e]\s*(?:答案[:：]?)?\s*([A-Z])[\s　]+(.+)")
NUMBERED_TEXT_ANALYSIS_RE = re.compile(r"^\s*\d+[\.\uff0e]\s*(?:答案[:：]?)?\s*(\S+?)[\s　]+(.+)")
INLINE_NUMBER_ANSWER_RE = re.compile(r"(\d+)[\.\uff0e]\s*([^0-9]+?)(?=(?:\s*\d+[\.\uff0e])|$)")
ANSWER_RANGE_RE = re.compile(r"(\d+)\s*[-－—~～]\s*(\d+)\s*([A-Z]+)")
DETAIL_HEADING_RE = re.compile(r"^【?(\d+)题详解】?$")
WRITING_PART_RE = re.compile(r"^(第[一二三四五六七八九十]+节)")
NUMBERED_ANSWER_PREFIX_RE = re.compile(r"^\s*\d+[\.\uff0e]\s*(?:答案[:：]?|【答案】)\s*")
ROMAN_ANSWER_PREFIX_RE = re.compile(r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+[\.．、]\s*(.+)")

DIRECT_SECTIONS = {
    "单词拼写",
    "选词填空",
    "单句语法填空",
    "单词语法填空",
    "完成句子",
    "翻译句子",
    "用定语从句合并句子",
}

WRITING_SECTION_KEYWORDS = ("读后续写", "写作", "应用文")
ANSWER_MARKER_NAMES = {"答案", "解析", "详解", "分析", "导语", "语篇解读"}
ANSWER_PLAIN_SECTIONS = {
    "单词拼写",
    "选词填空",
    "单句语法填空",
    "单词语法填空",
    "单句填空",
    "完成句子",
    "翻译句子",
    "词汇运用",
    "词形变化填空",
    "用动词的适当形式填空",
    "用附加疑问句完成句子",
    "分析下列句子的句子结构并标出句子成分",
    "把下列句子改写成含有定语从句的主从复合句",
    "用适当的“介词＋关系代词”或关系副词填空",
    "用方框内所给短语的适当形式填空",
    "阅读",
    "阅读理解",
    "完形填空",
    "七选五",
    "短文七选五",
    "任务型阅读",
    "语法填空",
    "课文语法填空",
    "语篇填空",
    "语篇语法填空",
    "应用文",
    "应用文写作",
    "写作",
    "读后续写",
    "One possible version",
}


def paragraph_text(node: ET.Element) -> str:
    return base.element_text(node).strip().replace("\n", "")


def is_table(node: ET.Element) -> bool:
    return node.tag == base.qname("tbl")


def table_answer_items(node: ET.Element) -> list[str]:
    if not is_table(node):
        return []
    rows: list[list[str]] = []
    for row in node.findall("w:tr", base.NS):
        cells = [
            base.element_text(cell).strip().replace("\n", "")
            for cell in row.findall("w:tc", base.NS)
        ]
        rows.append(cells)

    items: list[tuple[int, str]] = []
    for index in range(0, len(rows) - 1, 2):
        number_row = rows[index]
        answer_row = rows[index + 1]
        for number_text, answer_text in zip(number_row, answer_row):
            number_text = number_text.strip()
            answer_text = answer_text.strip()
            if number_text.isdigit() and answer_text:
                items.append((int(number_text), answer_text))
    return [answer for _, answer in sorted(items, key=lambda item: item[0])]


def is_answer_heading(node: ET.Element) -> bool:
    text = paragraph_text(node).rstrip(":：")
    return text in {"参考答案", "答案"} or text.startswith("参考答案")


def section_name(text: str) -> str | None:
    match = SECTION_RE.match(text)
    if not match:
        return None
    return match.group(1).strip()


def normalized_section_name(text: str) -> str | None:
    name = section_name(text)
    if name:
        return clean_section_name(name)
    match = ANSWER_SECTION_RE.match(text)
    if match:
        return clean_section_name(match.group(1))
    plain = clean_section_name(text)
    if plain in ANSWER_PLAIN_SECTIONS:
        return plain
    return None


def clean_section_name(name: str) -> str:
    name = name.strip()
    name = re.sub(r"^第[一二三四五六七八九十]+部分\s*", "", name)
    name = re.sub(r"^第[一二三四五六七八九十]+节\s*", "", name)
    name = re.sub(r"（.*?）", "", name)
    name = re.sub(r"\(.*?\)", "", name)
    name = re.sub(r"，.*$", "", name)
    name = re.sub(r",.*$", "", name)
    if "：" in name:
        name = name.split("：", 1)[0]
    if ":" in name:
        name = name.split(":", 1)[0]
    return name.strip(" ：:")


def infer_answer_section(text: str, current: str | None) -> str | None:
    raw = text.strip()
    clean = clean_section_name(raw)
    if clean in ANSWER_PLAIN_SECTIONS:
        return clean
    if "阅读" in raw and "第" in raw and "部分" in raw:
        return "__major_reading__"
    if "语言运用" in raw:
        return "__major_language__"
    if "写作" in raw and "第" in raw and "部分" in raw:
        return "__major_writing__"
    if current == "__major_reading__" and "第一节" in raw:
        return "阅读理解"
    if current == "__major_reading__" and "第二节" in raw:
        return "七选五"
    if current == "__major_language__" and "第一节" in raw:
        return "完形填空"
    if current == "__major_language__" and "第二节" in raw:
        return "语篇填空"
    if current == "完形填空" and "第二节" in raw:
        return "语篇填空"
    if is_reading_key(current) and "第二节" in raw:
        return "七选五"
    if current == "__major_writing__" and "第一节" in raw:
        return "写作:第一节"
    if current == "__major_writing__" and "第二节" in raw:
        return "写作:第二节"
    if "阅读" in raw:
        return "阅读理解"
    if "七选五" in raw or ("第二节" in raw and "小题" in raw and "阅读" not in raw and current != "完形填空"):
        return "七选五"
    if "完形" in raw:
        return "完形填空"
    if "语言运用" in raw:
        return None
    if "语法填空" in raw or "语篇填空" in raw:
        return "语篇填空"
    if "写作" in raw:
        return "写作"
    if "第一节" in raw and current == "写作":
        return "写作:第一节"
    if "第二节" in raw and current == "写作":
        return "写作:第二节"
    return None


def is_score_heading(text: str) -> bool:
    return bool(re.match(r"^第[一二三四五六七八九十]+节[（(].*(?:小题|满分|分)", text.strip()))


def is_direct_key(key: str | None) -> bool:
    if not key:
        return False
    direct_keywords = (
        "单词拼写",
        "选词填空",
        "单句语法填空",
        "单词语法填空",
        "单句填空",
        "完成句子",
        "翻译",
        "词汇运用",
        "词形变化填空",
        "用动词的适当形式填空",
        "用附加疑问句完成句子",
        "标出下列句子",
        "分析下列句子",
        "句子结构",
        "改写",
        "定语从句",
        "关系代词",
        "关系副词",
        "介词",
        "方框",
        "短语",
    )
    return key in DIRECT_SECTIONS or any(keyword in key for keyword in direct_keywords)


def is_grouped_key(key: str | None) -> bool:
    if not key:
        return False
    if "单句" in key or "单词" in key:
        return False
    return any(keyword in key for keyword in ("七选五", "语法填空", "课文语法填空", "语篇填空", "语篇语法填空"))


def is_reading_key(key: str | None) -> bool:
    return bool(key and any(keyword in key for keyword in ("阅读", "完形填空", "任务型阅读")))


def is_writing_key(key: str | None) -> bool:
    return bool(key and any(keyword in key for keyword in WRITING_SECTION_KEYWORDS))


def is_dialogue_key(key: str | None) -> bool:
    return bool(key and "情景交际" in key)


def writing_part_name(text: str) -> str | None:
    match = WRITING_PART_RE.match(text.strip())
    return match.group(1) if match else None


def inferred_body_section(text: str) -> str | None:
    if "短文后的选项" in text or "选项中有两项为多余选项" in text:
        return "七选五"
    if "空白处填入" in text and ("适当的单词" in text or "括号内单词" in text):
        return "语篇填空"
    return None


def is_analysis_node(node: ET.Element) -> bool:
    return paragraph_text(node).startswith(base.ANALYSIS_LABEL)


def pool_answer_texts(pool: list[ET.Element]) -> list[str]:
    return [paragraph_text(node) for node in pool if not is_analysis_node(node)]


def pool_has_analysis(pool: list[ET.Element]) -> bool:
    return any(is_analysis_node(node) for node in pool)


def is_single_letter_answer(text: str) -> bool:
    return bool(re.fullmatch(r"[A-G]", text.strip()))


def direct_pool_score(key: str, section_text: str, pool: list[ET.Element]) -> int:
    answers = pool_answer_texts(pool)
    joined_answers = " ".join(answers).lower()
    joined_section = section_text.lower()
    score = 0
    if "语法" in key or "单句" in key or "单词" in key:
        if any(re.search(r"\b(?:to\s+\w+|\w+ed|\w+ing|is|are|was|were|has|have)\b", answer.lower()) for answer in answers):
            score += 2
    if "定语从句" in key or "关系代词" in key or "关系副词" in key or "改写" in key or any(
        token in joined_section for token in ("this is", "those", "student", "factory", "building", "pen")
    ):
        relative_markers = ("that", "which", "who", "whom", "whose", "where", "when")
        marker_count = sum(1 for marker in relative_markers if re.search(rf"\b{marker}\b", joined_answers))
        if marker_count:
            score += 10 + marker_count
    return score


def is_section_heading(node: ET.Element) -> bool:
    return normalized_section_name(paragraph_text(node)) is not None


def is_question_in_section(text: str, section: str | None) -> bool:
    match = QUESTION_RE.match(text)
    if not match:
        return False
    if is_direct_key(section):
        return True
    if section and "阅读" in section:
        rest = match.group(2).strip()
        return (
            "?" in text
            or "？" in text
            or "________" in text
            or re.match(
                r"^(What|When|Where|Why|How|Who|Which|According|The underlined|This text)",
                rest,
                re.IGNORECASE,
            )
            is not None
        )
    if is_reading_key(section):
        return True
    return False


def is_question_boundary(node: ET.Element, section: str | None) -> bool:
    text = paragraph_text(node)
    if not text:
        return False
    return is_section_heading(node) or READING_PART_RE.match(text) is not None or is_question_in_section(text, section)


def find_answer_heading(children: list[ET.Element]) -> int:
    for index, child in enumerate(children):
        if is_answer_heading(child):
            return index
    raise RuntimeError("English answer heading not found")


def parse_answer_sections(answer_tail: list[ET.Element]) -> dict[str, list[ET.Element]]:
    sections: dict[str, list[ET.Element]] = {}
    current: str | None = None
    reading_part: str | None = None
    ordinal_index = 0

    def next_nonempty_text(start_index: int) -> str:
        for next_node in answer_tail[start_index + 1 :]:
            if base.is_section_properties(next_node) or base.is_empty_element(next_node):
                continue
            next_text = paragraph_text(next_node)
            if next_text:
                return next_text
        return ""

    for node_index, node in enumerate(answer_tail):
        if base.is_section_properties(node) or base.is_empty_element(node):
            continue
        if is_table(node):
            if current is not None:
                key = f"{current}:{reading_part}" if (is_reading_key(current) or is_dialogue_key(current) or is_writing_key(current)) and reading_part else current
                sections.setdefault(key, []).append(node)
            continue
        text = paragraph_text(node)
        clean_text = clean_section_name(text)
        numbered_answer_section = ANSWER_SECTION_RE.match(text)
        if numbered_answer_section:
            rest = numbered_answer_section.group(1).strip()
            if QUESTION_RE.match(rest) or INLINE_NUMBER_ANSWER_RE.search(rest):
                ordinal_index += 1
                current = f"__ordinal_{ordinal_index}"
                reading_part = None
                sections.setdefault(current, []).append(make_plain_paragraph(rest))
                continue
        roman_answer = ROMAN_ANSWER_PREFIX_RE.match(text)
        if roman_answer:
            rest = roman_answer.group(1).strip()
            if QUESTION_RE.match(rest) or rest.startswith("【语篇解读】") or rest.startswith("【导语】"):
                ordinal_index += 1
                current = f"__ordinal_{ordinal_index}"
                reading_part = None
                sections.setdefault(current, []).append(make_plain_paragraph(rest))
                continue
        if clean_text == "One possible version" and current is not None:
            key = f"{current}:{reading_part}" if is_writing_key(current) and reading_part else current
            sections.setdefault(key, []).append(node)
            continue
        heading_match = ANSWER_HEADING_RE.match(text)
        if heading_match:
            heading = clean_section_name(heading_match.group(1))
            if heading == "One possible version" and current is not None:
                key = f"{current}:{reading_part}" if is_writing_key(current) and reading_part else current
                sections.setdefault(key, []).append(node)
                continue
            if heading in ANSWER_MARKER_NAMES or DETAIL_HEADING_RE.match(text):
                if current is not None:
                    key = f"{current}:{reading_part}" if is_reading_key(current) and reading_part else current
                    sections.setdefault(key, []).append(node)
                continue
            current = heading
            reading_part = None
            sections.setdefault(current, [])
            continue
        plain_heading = normalized_section_name(text)
        if plain_heading:
            current = plain_heading
            reading_part = None
            sections.setdefault(current, [])
            continue
        inferred_heading = infer_answer_section(text, current)
        if inferred_heading:
            if inferred_heading.startswith("__major_"):
                current = inferred_heading
                reading_part = None
                continue
            if ":" in inferred_heading:
                current, reading_part = inferred_heading.split(":", 1)
            else:
                current = inferred_heading
                reading_part = None
            sections.setdefault(f"{current}:{reading_part}" if reading_part else current, [])
            continue
        if is_score_heading(text):
            continue
        part_name = writing_part_name(text)
        if current and is_writing_key(current) and part_name:
            reading_part = part_name
            sections.setdefault(f"{current}:{reading_part}", [])
            continue
        if clean_text in ANSWER_PLAIN_SECTIONS:
            current = clean_text
            reading_part = None
            sections.setdefault(current, [])
            continue
        if current is None:
            if NUMBERED_ANSWER_PREFIX_RE.match(text) or QUESTION_RE.match(text):
                current = "__leading__"
                sections.setdefault(current, [])
            else:
                continue
        if (is_reading_key(current) or is_dialogue_key(current)) and READING_PART_RE.match(text):
            current_key = f"{current}:{reading_part}" if reading_part else current
            current_has_content = bool(sections.get(current_key))
            next_text = next_nonempty_text(node_index)
            looks_like_part_heading = (
                text.endswith((":","："))
                or reading_part is None
                or not current_has_content
                or next_text.startswith(("【语篇解读】", "【导语】"))
                or DETAIL_HEADING_RE.match(next_text)
                or NUMBERED_OPTION_ANALYSIS_RE.match(next_text)
                or COMBINED_ANSWER_RE.match(next_text)
            )
            if looks_like_part_heading:
                reading_part = text.rstrip(":：")
                sections.setdefault(f"{current}:{reading_part}", [])
                continue
        key = f"{current}:{reading_part}" if (is_reading_key(current) or is_dialogue_key(current) or is_writing_key(current)) and reading_part else current
        sections.setdefault(key, []).append(node)
    return sections


def consume_one(pool: list[ET.Element], label: str) -> list[ET.Element]:
    if not pool:
        return [base.make_text_paragraph("")]
    return [pool.pop(0)]


def split_compact_letters(node: ET.Element) -> list[ET.Element]:
    text = paragraph_text(node).replace(" ", "")
    if re.fullmatch(r"[A-Z]+", text) and len(text) > 1:
        return [base.make_text_paragraph(letter) for letter in text]
    return [node]


def split_inline_number_answers(node: ET.Element) -> list[ET.Element]:
    text = paragraph_text(node)
    matches = list(INLINE_NUMBER_ANSWER_RE.finditer(text))
    if len(matches) <= 1:
        return [node]
    return [make_plain_paragraph(match.group(2).strip()) for match in matches]


def strip_answer_marker(text: str) -> str:
    text = NUMBERED_ANSWER_PREFIX_RE.sub("", text).strip()
    match = QUESTION_RE.match(text)
    if match:
        rest = match.group(2).strip()
        if rest.startswith("答案") or rest.startswith("【答案】"):
            text = rest
    text = re.sub(r"^【答案】", "", text).strip()
    text = re.sub(r"^答案[:：]?", "", text).strip()
    text = re.sub(r"^与解析[:：]?", "", text).strip()
    return text


def split_answer_items(text: str) -> list[str]:
    text = strip_answer_marker(text)
    if not text or text in {"【解析】", "【详解】"} or text.startswith("【导语】"):
        return []

    compact_numbered = split_compact_numbered_answers(text)
    if compact_numbered:
        return compact_numbered

    items: list[tuple[int, str]] = []
    consumed_spans: list[tuple[int, int]] = []
    for match in ANSWER_RANGE_RE.finditer(text):
        start = int(match.group(1))
        end = int(match.group(2))
        letters = match.group(3).strip()
        if end >= start and len(letters) == end - start + 1:
            for offset, letter in enumerate(letters):
                items.append((start + offset, letter))
            consumed_spans.append(match.span())

    compact_source = text
    for span_start, span_end in reversed(consumed_spans):
        compact_source = compact_source[:span_start] + " " + compact_source[span_end:]

    numbered = list(INLINE_NUMBER_ANSWER_RE.finditer(compact_source))
    for match in numbered:
        items.append((int(match.group(1)), match.group(2).strip(" 　；;，,")))

    if items:
        return [value for _, value in sorted(items, key=lambda item: item[0])]

    compact = text.replace(" ", "").replace("　", "")
    if re.fullmatch(r"[A-Z]+", compact) and len(compact) > 1:
        return list(compact)
    return [text.strip(" 　；;，,")]


def split_compact_numbered_answers(text: str) -> list[str]:
    matches = list(re.finditer(r"\d+[\.．]?", text))
    if not matches:
        return []
    if len(matches) == 1:
        match = matches[0]
        if match.start() == 0 and not match.group(0).endswith((".", "．")):
            rest = text[match.end() :].strip(" 　；;，,")
            return [rest] if rest else []
        return []

    numbers = [int(re.sub(r"[\.．]", "", match.group(0))) for match in matches]
    sequential_runs: list[tuple[int, int]] = []
    run_start = 0
    for index in range(1, len(numbers)):
        if numbers[index] != numbers[index - 1] + 1:
            if index - run_start >= 2:
                sequential_runs.append((run_start, index))
            run_start = index
    if len(numbers) - run_start >= 2:
        sequential_runs.append((run_start, len(numbers)))
    if not sequential_runs:
        return []

    # Use the longest sequential run; compact answer summaries often omit spaces
    # between items, e.g. "2.plates3.youth" or "10focus11plates".
    start, end = max(sequential_runs, key=lambda item: item[1] - item[0])
    run_matches = matches[start:end]
    items: list[str] = []
    for index, match in enumerate(run_matches):
        next_start = run_matches[index + 1].start() if index + 1 < len(run_matches) else len(text)
        value = text[match.end() : next_start].strip(" 　；;，,")
        if value:
            items.append(value)
    return items


def split_answer_item_nodes(node: ET.Element) -> list[ET.Element]:
    table_items = table_answer_items(node)
    if table_items:
        return [make_plain_paragraph(item) for item in table_items]
    text = paragraph_text(node)
    items = split_answer_items(text)
    if len(items) > 1 or (items and items[0] != strip_answer_marker(text)):
        return [make_plain_paragraph(item) for item in items]
    split_nodes = split_inline_number_answers(node)
    if len(split_nodes) > 1:
        return split_nodes
    return split_compact_letters(node)


def answer_analysis_pool(nodes: list[ET.Element]) -> list[ET.Element]:
    answers: list[str] = []
    analyses: dict[int, list[str]] = {}
    preface_parts: list[str] = []
    current_detail: int | None = None

    for node in nodes:
        table_items = table_answer_items(node)
        if table_items:
            answers.extend(table_items)
            current_detail = None
            continue
        text = paragraph_text(node)
        option_analysis = NUMBERED_OPTION_ANALYSIS_RE.match(text)
        if option_analysis and not re.match(r"^\d+[\.\uff0e]", option_analysis.group(2).strip()):
            answer = strip_answer_marker(option_analysis.group(1).strip())
            analysis = option_analysis.group(2).strip()
            if preface_parts:
                analysis = " ".join([*preface_parts, analysis]).strip()
                preface_parts = []
            answers.append(answer)
            analyses.setdefault(len(answers), []).append(analysis)
            current_detail = None
            continue
        text_analysis = NUMBERED_TEXT_ANALYSIS_RE.match(text)
        if text_analysis and any(marker in text_analysis.group(2) for marker in ("考查", "根据", "结合句意", "分析句子", "由", "故填")):
            answer = strip_answer_marker(text_analysis.group(1).strip())
            analysis = text_analysis.group(2).strip()
            if preface_parts:
                analysis = " ".join([*preface_parts, analysis]).strip()
                preface_parts = []
            answers.append(answer)
            analyses.setdefault(len(answers), []).append(analysis)
            current_detail = None
            continue
        combined = split_combined_answer_and_analysis(node)
        if combined:
            answer, analysis = combined
            answers.append(strip_answer_marker(answer))
            index = len(answers)
            if preface_parts:
                analysis = " ".join([*preface_parts, analysis]).strip()
                preface_parts = []
            if analysis:
                analyses.setdefault(index, []).append(analysis)
            current_detail = None
            continue

        detail_match = DETAIL_HEADING_RE.match(text)
        if detail_match:
            current_detail = int(detail_match.group(1))
            analyses.setdefault(current_detail, [])
            continue

        if text.startswith("【解析】") or text.startswith("【详解】"):
            analysis = re.sub(r"^【(?:解析|详解)】", "", text).strip()
            if analysis and answers:
                analyses.setdefault(len(answers), []).append(analysis)
            current_detail = None
            continue
        if text.startswith("【导语】") or text.startswith("【语篇解读】"):
            preface_parts.append(text)
            current_detail = None
            continue
        if text.startswith("【答案】") or text.startswith("答案"):
            answers.extend(split_answer_items(text))
            current_detail = None
            continue
        if current_detail is not None:
            analyses.setdefault(current_detail, []).append(text)
            continue

        answers.extend(split_answer_items(text))

    pool: list[ET.Element] = []
    for index, answer in enumerate(answers, start=1):
        pool.append(make_plain_paragraph(answer))
        analysis = " ".join(analyses.get(index, [])).strip()
        if index == 1 and preface_parts:
            analysis = " ".join([*preface_parts, analysis]).strip()
        if analysis:
            pool.append(make_plain_paragraph(f"{base.ANALYSIS_LABEL}{analysis}"))
    return pool


def split_combined_answer_and_analysis(node: ET.Element) -> tuple[str, str] | None:
    text = paragraph_text(node)
    match = COMBINED_ANSWER_RE.match(text)
    if not match:
        return None
    content = match.group(2).strip()
    parts = re.split(r"\u3000+|\s{2,}", content, maxsplit=1)
    answer = strip_answer_marker(parts[0].strip())
    analysis = parts[1].strip() if len(parts) > 1 else ""
    return answer, analysis


def combined_answer_nodes(nodes: list[ET.Element]) -> list[ET.Element]:
    split_nodes: list[ET.Element] = []
    preface_parts: list[str] = []
    for node in nodes:
        combined = split_combined_answer_and_analysis(node)
        if combined:
            answer, analysis = combined
            if preface_parts:
                analysis = " ".join([*preface_parts, analysis]).strip()
                preface_parts = []
            split_nodes.append(make_plain_paragraph(answer))
            split_nodes.append(make_plain_paragraph(f"{base.ANALYSIS_LABEL}{analysis}"))
            continue

        text = paragraph_text(node)
        if text.startswith("【语篇解读】"):
            preface_parts.append(text)
        else:
            split_nodes.extend(split_compact_letters(node))
    return split_nodes


def build_answer_pools(sections: dict[str, list[ET.Element]]) -> dict[str, list[ET.Element]]:
    pools: dict[str, list[ET.Element]] = {}
    for key, nodes in sections.items():
        if key == "__leading__":
            pools[key] = answer_analysis_pool(nodes)
        elif key.startswith("__ordinal_"):
            if any(
                paragraph_text(node).startswith(("【语篇解读】", "【导语】"))
                or NUMBERED_OPTION_ANALYSIS_RE.match(paragraph_text(node))
                for node in nodes
            ):
                pools[key] = answer_analysis_pool(nodes)
            else:
                split_nodes = []
                for node in nodes:
                    split_nodes.extend(split_answer_item_nodes(node))
                pools[key] = split_nodes
        elif is_reading_key(key):
            pools[key] = answer_analysis_pool(nodes)
        elif is_grouped_key(key):
            pools[key] = answer_analysis_pool(nodes)
        elif is_dialogue_key(key):
            pools[key] = answer_analysis_pool(nodes)
        elif is_writing_key(key) or key == "One possible version":
            if any(
                NUMBERED_OPTION_ANALYSIS_RE.match(paragraph_text(node))
                or COMBINED_ANSWER_RE.match(paragraph_text(node))
                or re.fullmatch(r"[A-G]", paragraph_text(node))
                for node in nodes
            ):
                pools[key] = answer_analysis_pool(nodes)
            else:
                pools[key] = [base.clone(node) for node in nodes]
        else:
            split_nodes = []
            for node in nodes:
                split_nodes.extend(split_answer_item_nodes(node))
            pools[key] = split_nodes
    return pools


def make_plain_paragraph(text: str) -> ET.Element:
    paragraph = ET.Element(base.qname("p"))
    p_pr = ET.SubElement(paragraph, base.qname("pPr"))
    jc = ET.SubElement(p_pr, base.qname("jc"))
    jc.set(base.qname("val"), "left")
    run = ET.SubElement(paragraph, base.qname("r"))
    text_node = ET.SubElement(run, base.qname("t"))
    text_node.text = text
    return paragraph


def strip_answer_number_prefix(node: ET.Element) -> ET.Element:
    new_node = base.clone(node)
    if not base.is_paragraph(new_node):
        return new_node
    text = paragraph_text(new_node)
    match = QUESTION_RE.match(text)
    if match:
        base.remove_text_prefix(new_node, match.start(2))
        rest = paragraph_text(new_node)
        marker = re.match(r"^(?:答案[:：]?|【答案】)\s*", rest)
        if marker:
            base.remove_text_prefix(new_node, marker.end())
    return new_node


def remove_paragraph_numbering(node: ET.Element) -> ET.Element:
    if not base.is_paragraph(node):
        return node
    p_pr = node.find("w:pPr", base.NS)
    if p_pr is not None:
        num_pr = p_pr.find("w:numPr", base.NS)
        if num_pr is not None:
            p_pr.remove(num_pr)
    return node


def has_nontext_or_table_content(node: ET.Element) -> bool:
    return node.tag == base.qname("tbl") or (
        base.is_paragraph(node) and base.paragraph_has_nontext_content(node)
    )


def has_underline(node: ET.Element) -> bool:
    return bool(node.findall(".//w:u", base.NS))


def is_blank_answer_placeholder(node: ET.Element) -> bool:
    return (
        base.is_paragraph(node)
        and not paragraph_text(node).strip()
        and has_underline(node)
        and not base.paragraph_has_nontext_content(node)
    )


def plain_or_preserved_node(node: ET.Element) -> ET.Element:
    clean_node = remove_paragraph_numbering(strip_answer_number_prefix(node))
    if has_nontext_or_table_content(clean_node):
        return clean_node
    text = paragraph_text(clean_node)
    return make_plain_paragraph(text)


def labeled_plain_or_preserved_node(node: ET.Element, label: str) -> ET.Element:
    clean_node = remove_paragraph_numbering(strip_answer_number_prefix(node))
    if has_nontext_or_table_content(clean_node):
        return prepend_label_without_numbering(clean_node, label)
    text = paragraph_text(clean_node)
    return make_plain_paragraph(f"{label}{text}")


def prepend_label_without_numbering(paragraph: ET.Element, label: str) -> ET.Element:
    remove_paragraph_numbering(paragraph)
    new_run = ET.Element(base.qname("r"))
    text_node = ET.SubElement(new_run, base.qname("t"))
    text_node.text = label
    insert_index = 1 if len(paragraph) and paragraph[0].tag == base.qname("pPr") else 0
    paragraph.insert(insert_index, new_run)
    return paragraph


def prefixed_nodes(answer_nodes: list[ET.Element], analysis_nodes: list[ET.Element] | None = None) -> list[ET.Element]:
    nodes: list[ET.Element] = [base.make_empty_paragraph()]
    if answer_nodes:
        nodes.append(labeled_plain_or_preserved_node(answer_nodes[0], base.ANSWER_LABEL))
        nodes.extend(plain_or_preserved_node(node) for node in answer_nodes[1:])
    else:
        nodes.append(base.make_text_paragraph(base.ANSWER_LABEL))

    analysis_nodes = analysis_nodes or []
    if analysis_nodes:
        nodes.append(labeled_plain_or_preserved_node(base.clean_analysis_node(analysis_nodes[0]), base.ANALYSIS_LABEL))
        nodes.extend(plain_or_preserved_node(base.clean_analysis_node(node)) for node in analysis_nodes[1:])
    else:
        nodes.append(base.make_text_paragraph(base.ANALYSIS_LABEL))
    nodes.append(base.make_empty_paragraph())
    return nodes


def prefixed_nodes_from_pool(pool: list[ET.Element], grouped: bool) -> list[ET.Element]:
    if grouped:
        answers: list[str] = []
        analyses: list[str] = []
        index = 1
        while pool:
            answer_node = pool.pop(0)
            answer_text = paragraph_text(answer_node)
            analysis_text = ""
            if pool and paragraph_text(pool[0]).startswith(base.ANALYSIS_LABEL):
                analysis_text = paragraph_text(pool.pop(0))[len(base.ANALYSIS_LABEL) :].strip()
            answers.append(f"{index}.{answer_text}")
            if analysis_text:
                analyses.append(f"{index}.{analysis_text}")
            index += 1
        nodes = [
            base.make_empty_paragraph(),
            make_plain_paragraph(f"{base.ANSWER_LABEL}{' '.join(answers)}"),
        ]
        if analyses:
            nodes.append(make_plain_paragraph(f"{base.ANALYSIS_LABEL}{' '.join(analyses)}"))
        else:
            nodes.append(make_plain_paragraph(base.ANALYSIS_LABEL))
        nodes.append(base.make_empty_paragraph())
        return nodes

    answer_nodes = consume_one(pool, "")
    analysis_nodes: list[ET.Element] = []
    if pool and paragraph_text(pool[0]).startswith(base.ANALYSIS_LABEL):
        analysis_text = paragraph_text(pool.pop(0))[len(base.ANALYSIS_LABEL) :].strip()
        analysis_nodes = [make_plain_paragraph(analysis_text)]
    return prefixed_nodes(answer_nodes, analysis_nodes)


def collect_question_ranges(before_answer: list[ET.Element]) -> list[dict]:
    ranges: list[dict] = []
    current_section: str | None = None
    current_reading_part: str | None = None
    pending: dict | None = None
    last_writing_prompt: int | None = None
    waiting_for_writing_starter = False
    section_start_index: int | None = None

    def close_pending(end_index: int) -> None:
        nonlocal pending
        if pending is not None:
            pending["end"] = end_index
            ranges.append(pending)
            pending = None

    def close_section_level(end_index: int) -> None:
        if current_section and section_start_index is not None and end_index >= section_start_index:
            if is_grouped_key(current_section) or (is_writing_key(current_section) and current_reading_part is None):
                ranges.append({"start": section_start_index, "end": end_index, "key": current_section, "text": current_section})

    for index, node in enumerate(before_answer):
        text = paragraph_text(node)
        sec = normalized_section_name(text)
        if sec:
            close_pending(index - 1)
            if is_writing_key(current_section) and current_reading_part and section_start_index is not None:
                ranges.append({
                    "start": section_start_index,
                    "end": index - 1,
                    "key": f"{current_section}:{current_reading_part}",
                    "text": f"{current_section}:{current_reading_part}",
                })
            close_section_level(index - 1)
            current_section = sec
            section_start_index = index
            current_reading_part = None
            if re.search(r"[:：]\s*1[\.\uff0e]", text) and (is_direct_key(current_section) or is_reading_key(current_section)):
                pending = {"start": index, "end": index, "key": current_section, "text": text}
            continue
        inferred_sec = inferred_body_section(text)
        if inferred_sec:
            if current_section == inferred_sec:
                continue
            close_pending(index - 1)
            close_section_level(index - 1)
            current_section = inferred_sec
            section_start_index = index
            current_reading_part = None
            continue
        if current_section and (is_reading_key(current_section) or is_dialogue_key(current_section)) and READING_PART_RE.match(text):
            close_pending(index - 1)
            if is_dialogue_key(current_section) and current_reading_part and section_start_index is not None:
                ranges.append({
                    "start": section_start_index,
                    "end": index - 1,
                    "key": f"{current_section}:{current_reading_part}",
                    "text": f"{current_section}:{current_reading_part}",
                })
            current_reading_part = text.rstrip(":：")
            if is_dialogue_key(current_section):
                section_start_index = index
            continue

        part_name = writing_part_name(text)
        if is_writing_key(current_section) and part_name:
            close_pending(index - 1)
            if current_reading_part and section_start_index is not None:
                ranges.append({
                    "start": section_start_index,
                    "end": index - 1,
                    "key": f"{current_section}:{current_reading_part}",
                    "text": f"{current_section}:{current_reading_part}",
                })
            current_reading_part = part_name
            section_start_index = index
            waiting_for_writing_starter = False
            continue

        if is_writing_key(current_section) and current_reading_part is None and text.startswith("Paragraph "):
            waiting_for_writing_starter = True
            continue

        if is_writing_key(current_section) and current_reading_part is None and waiting_for_writing_starter:
            last_writing_prompt = index
            waiting_for_writing_starter = False

        if is_question_in_section(text, current_section):
            close_pending(index - 1)
            key = current_section or ""
            if current_section and "阅读" in current_section and current_reading_part:
                key = f"{current_section}:{current_reading_part}"
            pending = {"start": index, "end": index, "key": key, "text": text}

    close_pending(len(before_answer) - 1)
    if is_dialogue_key(current_section) and current_reading_part and section_start_index is not None:
        ranges.append({
            "start": section_start_index,
            "end": len(before_answer) - 1,
            "key": f"{current_section}:{current_reading_part}",
            "text": f"{current_section}:{current_reading_part}",
        })
    if is_writing_key(current_section) and current_reading_part and section_start_index is not None:
        ranges.append({
            "start": section_start_index,
            "end": len(before_answer) - 1,
            "key": f"{current_section}:{current_reading_part}",
            "text": f"{current_section}:{current_reading_part}",
        })
    close_section_level(len(before_answer) - 1)
    if last_writing_prompt is not None:
        ranges.append({"start": last_writing_prompt, "end": last_writing_prompt, "key": "读后续写", "text": "写作题"})
    return ranges


def make_assignments(ranges: list[dict], pools: dict[str, list[ET.Element]]) -> dict[int, list[ET.Element]]:
    assignments: dict[int, list[ET.Element]] = {}
    resolved_keys: dict[str, str] = {}
    expected_counts: dict[str, int] = {}
    section_texts: dict[str, list[str]] = {}
    for item in ranges:
        key = item["key"]
        if is_direct_key(key) or is_reading_key(key):
            expected_counts[key] = expected_counts.get(key, 0) + 1
        section_texts.setdefault(key, []).append(item.get("text", ""))

    def ordinal_candidates() -> list[tuple[str, list[ET.Element]]]:
        return [
            (name, values)
            for name, values in pools.items()
            if values and name.startswith("__ordinal_")
        ]

    def find_ordinal_for_key(key: str) -> str | None:
        expected = expected_counts.get(key, 0)
        section_text = " ".join(section_texts.get(key, []))
        candidates = ordinal_candidates()
        if not candidates:
            return None

        if is_direct_key(key):
            direct_candidates = [
                (name, values)
                for name, values in candidates
                if not pool_has_analysis(values)
                and not all(is_single_letter_answer(text) for text in pool_answer_texts(values))
                and (not expected or len(pool_answer_texts(values)) >= expected)
            ]
            if not direct_candidates:
                return None
            scored = [
                (direct_pool_score(key, section_text, values), index, name)
                for index, (name, values) in enumerate(direct_candidates)
            ]
            best_score, _, best_name = max(scored, key=lambda item: (item[0], -item[1]))
            if best_score > 0:
                return best_name
            return direct_candidates[0][0]

        if is_grouped_key(key):
            grouped_candidates = []
            for name, values in candidates:
                answers = pool_answer_texts(values)
                if "七选五" in key:
                    if answers and all(is_single_letter_answer(text) for text in answers) and len(answers) <= 7:
                        grouped_candidates.append((name, values))
                elif "语法填空" in key or "语篇填空" in key:
                    if answers and not all(is_single_letter_answer(text) for text in answers):
                        grouped_candidates.append((name, values))
            if not grouped_candidates:
                return None
            grouped_candidates.sort(key=lambda item: (not pool_has_analysis(item[1]), item[0]))
            return grouped_candidates[0][0]

        if is_reading_key(key):
            reading_candidates = []
            for name, values in candidates:
                answers = pool_answer_texts(values)
                if (
                    answers
                    and all(is_single_letter_answer(text) for text in answers)
                    and pool_has_analysis(values)
                    and (not expected or len(answers) >= expected)
                ):
                    reading_candidates.append((abs(len(answers) - expected), name))
            if reading_candidates:
                reading_candidates.sort()
                return reading_candidates[0][1]
        return None

    def resolve_pool_key(key: str) -> str:
        if key in pools and pools[key]:
            return key
        base_key = key.split(":", 1)[0]
        part_key = key.split(":", 1)[1] if ":" in key else None
        if part_key:
            for candidate, values in pools.items():
                if values and candidate.endswith(f":{part_key}"):
                    return candidate
        if base_key in pools and pools[base_key]:
            return base_key
        if is_direct_key(key):
            direct_candidate = next(
                (
                    name
                    for name, values in pools.items()
                    if values and is_direct_key(name) and not name.startswith("__ordinal_")
                ),
                None,
            )
            if direct_candidate:
                return direct_candidate
            ordinal_candidate = find_ordinal_for_key(key)
            if ordinal_candidate:
                return ordinal_candidate
        if is_grouped_key(key):
            if "七选五" in key:
                grouped_candidate = next(
                    (
                        name
                        for name, values in pools.items()
                        if values and "七选五" in name and not name.startswith("__ordinal_")
                    ),
                    None,
                )
            else:
                grouped_candidate = next(
                    (
                        name
                        for name, values in pools.items()
                        if values
                        and is_grouped_key(name)
                        and "七选五" not in name
                        and not name.startswith("__ordinal_")
                    ),
                    None,
                )
            if grouped_candidate:
                return grouped_candidate
            ordinal_candidate = find_ordinal_for_key(key)
            if ordinal_candidate:
                return ordinal_candidate
            if "七选五" in key:
                reading_candidate = next(
                    (
                        name
                        for name, values in pools.items()
                        if values
                        and is_reading_key(name)
                        and all(is_single_letter_answer(text) for text in pool_answer_texts(values))
                        and len(pool_answer_texts(values)) <= 7
                    ),
                    None,
                )
                if reading_candidate:
                    return reading_candidate
            elif "语法填空" in key or "语篇填空" in key:
                reading_candidate = next(
                    (
                        name
                        for name, values in pools.items()
                        if values
                        and is_reading_key(name)
                        and not all(is_single_letter_answer(text) for text in pool_answer_texts(values))
                    ),
                    None,
                )
                if reading_candidate:
                    return reading_candidate
        if is_reading_key(key):
            reading_candidate = next(
                (
                    name
                    for name, values in pools.items()
                    if values and is_reading_key(name) and not name.startswith("__ordinal_")
                ),
                None,
            )
            if reading_candidate:
                return reading_candidate
            ordinal_candidate = find_ordinal_for_key(key)
            if ordinal_candidate:
                return ordinal_candidate
            writing_candidate = next(
                (
                    name
                    for name, values in pools.items()
                    if values
                    and is_writing_key(name)
                    and all(is_single_letter_answer(text) for text in pool_answer_texts(values))
                ),
                None,
            )
            if writing_candidate:
                return writing_candidate
        for candidate, values in pools.items():
            if not values or candidate.startswith("__ordinal_"):
                continue
            candidate_base = candidate.split(":", 1)[0]
            if candidate_base and (candidate_base in key or base_key in candidate_base):
                return candidate
        if is_writing_key(key):
            writing_candidate = next((name for name, values in pools.items() if values and is_writing_key(name)), None)
            if writing_candidate:
                return writing_candidate
            if pools.get("One possible version"):
                return "One possible version"
        if pools.get("__leading__"):
            return "__leading__"
        return key

    for item in ranges:
        key = item["key"]
        pool_key = resolved_keys.get(key)
        if not pool_key or not pools.get(pool_key):
            pool_key = resolve_pool_key(key)
            if pool_key in pools:
                resolved_keys[key] = pool_key
        if is_direct_key(key) or is_reading_key(key):
            assignments[item["end"]] = prefixed_nodes_from_pool(pools.setdefault(pool_key, []), grouped=False)
        elif is_grouped_key(key) or is_dialogue_key(key):
            assignments[item["end"]] = prefixed_nodes_from_pool(pools.setdefault(pool_key, []), grouped=True)
        elif is_writing_key(key):
            assignments[item["end"]] = prefixed_nodes(pools.get(pool_key, []))
            pools[pool_key] = []
    return assignments


def format_docx(source: Path, output: Path, report_path: Path) -> dict:
    with zipfile.ZipFile(source) as zin:
        document_xml = zin.read("word/document.xml")

    root = ET.fromstring(document_xml)
    source_counts = base.document_counts(root)
    body = root.find("w:body", base.NS)
    if body is None:
        raise RuntimeError("w:body not found")

    children = list(body)
    answer_index = find_answer_heading(children)
    before_answer = children[:answer_index]
    answer_tail = [child for child in children[answer_index + 1 :] if not base.is_section_properties(child)]
    sect_pr = next((child for child in children if base.is_section_properties(child)), None)

    answer_sections = parse_answer_sections(answer_tail)
    pools = build_answer_pools(answer_sections)
    ranges = collect_question_ranges(before_answer)
    assignments = make_assignments(ranges, pools)

    new_children: list[ET.Element] = []
    for index, child in enumerate(before_answer):
        new_children.append(base.clone(child))
        if index in assignments:
            new_children.extend(assignments[index])
    remaining_pool_nodes: list[ET.Element] = []
    for key, values in pools.items():
        if not values:
            continue
        remaining_pool_nodes.append(base.make_text_paragraph(f"未匹配答案区（{key}，待人工确认）："))
        remaining_pool_nodes.extend(base.clone(node) for node in values)
    preserved_answer_tail_nodes = [
        base.clone(child)
        for child in answer_tail
        if base.has_protected_or_table_content(child)
    ]
    if remaining_pool_nodes:
        new_children.append(base.make_empty_paragraph())
        new_children.extend(remaining_pool_nodes)
    if preserved_answer_tail_nodes:
        new_children.append(base.make_text_paragraph("答案区原始图文（保留）："))
        new_children.extend(preserved_answer_tail_nodes)
    if sect_pr is not None:
        new_children.append(base.clone(sect_pr))

    body[:] = new_children
    output_counts = base.document_counts(root)
    protected_decrease = {
        key: (source_counts[key], output_counts[key])
        for key in ("tables", "drawings", "pict", "omath", "omath_para")
        if output_counts[key] < source_counts[key]
    }
    if protected_decrease:
        raise RuntimeError(f"protected content decreased: {protected_decrease}")

    report = {
        "source": str(source),
        "output": str(output),
        "question_ranges": ranges,
        "assigned_count": len(assignments),
        "remaining_answers": {key: len(value) for key, value in pools.items() if value},
        "preserved_remaining_answer_nodes": len(remaining_pool_nodes),
        "preserved_answer_tail_nodes": len(preserved_answer_tail_nodes),
        "source_counts": source_counts,
        "output_counts": output_counts,
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        with zipfile.ZipFile(source) as zin:
            zin.extractall(tmp)
        (tmp / "word" / "document.xml").write_bytes(
            ET.tostring(root, encoding="utf-8", xml_declaration=True)
        )
        output.parent.mkdir(parents=True, exist_ok=True)
        if output.exists():
            output.unlink()
        shutil.make_archive(str(output.with_suffix("")), "zip", tmp)
        output.with_suffix(".zip").replace(output)
    return report


def main() -> None:
    pattern = sys.argv[1] if len(sys.argv) > 1 else SAMPLE_PATTERN
    matches = list(SOURCE_DIR.glob(pattern))
    if not matches:
        raise RuntimeError(f"sample not found: {pattern}")
    source = matches[0]
    output = OUTPUT_DIR / f"{source.stem}_formatted.docx"
    report = REPORT_DIR / f"{source.stem}_formatted_report.json"
    result = format_docx(source, output, report)
    print(f"OK {source.name}")
    print(f"assigned={result['assigned_count']} output={output}")
    print(f"report={report}")


if __name__ == "__main__":
    main()

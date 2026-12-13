from __future__ import annotations

import copy
import re
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
DOCX_IN = ROOT / "data/working/source_from_main.docx"
DOCX_OUT = ROOT / "data/working/administrative_police_answers_1-149_draft_60_reviewed.docx"
EDIT_FILES = [
    ROOT / "data/working/batch1/edited_batch1.md",
    ROOT / "data/working/batch2/part1.md",
    ROOT / "data/working/batch2/part2.md",
    ROOT / "data/working/batch2/part3.md",
    ROOT / "data/working/batch3/part1.md",
    ROOT / "data/working/batch3/part2.md",
    ROOT / "data/working/batch3/part3.md",
    ROOT / "data/working/batch4/part1.md",
]

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W}
QN = lambda local: f"{{{W}}}{local}"
WORD_RE = re.compile(r"[\wА-Яа-яЁё]+(?:[-‐‑–—'][\wА-Яа-яЁё]+)*", re.UNICODE)
HEADER_RE = re.compile(r"^Вопрос\s+(\d+)\.")
MD_SECTION_RE = re.compile(r"^##\s*(?:Вопрос\s+|Q)(\d+)\b.*$", re.M)
SOURCE_LIST_RE = re.compile(r"^###\s*Парный список источников\s*$", re.M)
INLINE_RE = re.compile(r"\*\*(.+?)\*\*|(?<!\*)\*([^*]+)\*(?!\*)|`([^`]+)`")


def word_count(text: str) -> int:
    return len(WORD_RE.findall(text))


def markdown_sections(path: Path) -> dict[int, str]:
    text = path.read_text(encoding="utf-8")
    matches = list(MD_SECTION_RE.finditer(text))
    if not matches:
        raise ValueError(f"No answer sections found in {path}")
    result: dict[int, str] = {}
    is_batch1_summary = "batch1/edited_batch1.md" in path.as_posix()
    for i, match in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        body = text[match.end():end].strip()
        # Paired source IDs were a review aid, not part of the requested final answers.
        body = SOURCE_LIST_RE.split(body, maxsplit=1)[0].strip()
        q = int(match.group(1))
        if q in result:
            raise ValueError(f"Duplicate Q{q} in {path}")
        result[q] = body
    return result


def register_xml_namespaces(xml_bytes: bytes) -> None:
    head = xml_bytes[:10000].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns(?::([\w.-]+))?="([^"]+)"', head):
        if prefix:
            ET.register_namespace(prefix, uri)
        else:
            ET.register_namespace("", uri)


def p_text(p: ET.Element) -> str:
    return "".join(t.text or "" for t in p.iter(QN("t")))


def q_header_num(node: ET.Element) -> int | None:
    if node.tag != QN("p"):
        return None
    match = HEADER_RE.match(p_text(node))
    return int(match.group(1)) if match else None


def make_run(p: ET.Element, text: str, *, bold: bool = False, italic: bool = False,
             color: str | None = None) -> None:
    if not text:
        return
    run = ET.SubElement(p, QN("r"))
    if bold or italic or color:
        rpr = ET.SubElement(run, QN("rPr"))
        if bold:
            ET.SubElement(rpr, QN("b"))
        if italic:
            ET.SubElement(rpr, QN("i"))
        if color:
            color_el = ET.SubElement(rpr, QN("color"))
            color_el.set(QN("val"), color)
    t = ET.SubElement(run, QN("t"))
    t.set(f"{{{XML}}}space", "preserve")
    t.text = text


def add_inline_markdown(p: ET.Element, text: str) -> None:
    pos = 0
    for match in INLINE_RE.finditer(text):
        if match.start() > pos:
            make_run(p, text[pos:match.start()])
        if match.group(1) is not None:
            make_run(p, match.group(1), bold=True)
        elif match.group(2) is not None:
            make_run(p, match.group(2), italic=True)
        else:
            make_run(p, match.group(3))
        pos = match.end()
    if pos < len(text):
        make_run(p, text[pos:])


def new_body_p(ppr_template: ET.Element, text: str) -> ET.Element:
    p = ET.Element(QN("p"))
    p.append(copy.deepcopy(ppr_template))
    # Markdown list items use plain dash markers in the source text; render them as typographic bullets.
    if text.startswith("- "):
        text = "– " + text[2:]
    add_inline_markdown(p, text)
    return p


def new_heading_p(ppr_template: ET.Element, text: str) -> ET.Element:
    p = ET.Element(QN("p"))
    p.append(copy.deepcopy(ppr_template))
    numeric = re.match(r"^(\d+\.\s+)(.*)$", text)
    if numeric:
        make_run(p, numeric.group(1), color="2F75B5")
        make_run(p, numeric.group(2), color="17365D")
    else:
        make_run(p, text, color="17365D")
    return p


def edited_paragraphs(markdown_body: str, body_ppr: ET.Element,
                      heading_ppr: ET.Element) -> list[ET.Element]:
    paras: list[ET.Element] = []
    for raw in markdown_body.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("## "):
            # The question-level title is retained from the original DOCX paragraph.
            continue
        if line.startswith("### "):
            heading = line[4:].strip()
            if heading:
                paras.append(new_heading_p(heading_ppr, heading))
            continue
        if line.startswith("#### "):
            # The edited answers use no deeper headings, but preserve them as styled subheads if added.
            paras.append(new_heading_p(heading_ppr, line[5:].strip()))
            continue
        paras.append(new_body_p(body_ppr, line))
    return paras


def main() -> None:
    edited: dict[int, str] = {}
    for path in EDIT_FILES:
        for q, body in markdown_sections(path).items():
            if q in edited:
                raise ValueError(f"Duplicate edited answer Q{q}")
            edited[q] = body
    if len(edited) != 60:
        raise ValueError(f"Expected 60 edited answers, found {len(edited)}")

    with zipfile.ZipFile(DOCX_IN, "r") as zin:
        document_xml = zin.read("word/document.xml")
        register_xml_namespaces(document_xml)
        root = ET.fromstring(document_xml)
        body = root.find("w:body", NS)
        if body is None:
            raise ValueError("DOCX has no w:body")
        children = list(body)
        headings = [(i, q_header_num(node)) for i, node in enumerate(children)
                    if q_header_num(node) is not None]
        if len(headings) != 149 or {q for _, q in headings} != set(range(1, 150)):
            raise ValueError(f"Expected 149 unique question headings; got {len(headings)}")

        # Copy paragraph properties from the existing answer layout so replacements retain
        # the source DOCX's typography, spacing, and blue subsection-heading treatment.
        body_ppr = heading_ppr = None
        for node in body.findall("w:p", NS):
            text = p_text(node)
            ppr = node.find("w:pPr", NS)
            if ppr is None:
                continue
            style = ppr.find("w:pStyle", NS)
            style_id = style.get(QN("val")) if style is not None else None
            if style_id == "21" and heading_ppr is None:
                heading_ppr = ppr
            if style_id is None and body_ppr is None and text and not HEADER_RE.match(text):
                body_ppr = ppr
            if body_ppr is not None and heading_ppr is not None:
                break
        if body_ppr is None or heading_ppr is None:
            raise ValueError("Could not find body and subsection paragraph styles in source DOCX")

        rebuilt: list[ET.Element] = []
        i = 0
        replacement_counts: dict[int, int] = {}
        while i < len(children):
            node = children[i]
            q = q_header_num(node)
            if q is None or q not in edited:
                rebuilt.append(node)
                i += 1
                continue
            # Keep the original question header and its TOC bookmark, replace only its answer body.
            rebuilt.append(node)
            j = i + 1
            while j < len(children) and q_header_num(children[j]) is None:
                j += 1
            additions = edited_paragraphs(edited[q], body_ppr, heading_ppr)
            if not additions:
                raise ValueError(f"Edited Q{q} is empty")
            rebuilt.extend(additions)
            replacement_counts[q] = len(additions)
            i = j
        if set(replacement_counts) != set(edited):
            missing = sorted(set(edited) - set(replacement_counts))
            raise ValueError(f"Edited Qs not found in source DOCX: {missing}")

        body[:] = rebuilt
        out_xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True,
                              short_empty_elements=True)
        tmp = DOCX_OUT.with_suffix(".tmp.docx")
        with zipfile.ZipFile(tmp, "w") as zout:
            zout.comment = zin.comment
            for info in zin.infolist():
                payload = out_xml if info.filename == "word/document.xml" else zin.read(info.filename)
                zout.writestr(info, payload)

    tmp.replace(DOCX_OUT)

    # Re-open and validate the actual deliverable, including question coverage and word limit.
    with zipfile.ZipFile(DOCX_OUT, "r") as z:
        bad = z.testzip()
        if bad:
            raise ValueError(f"ZIP CRC check failed for {bad}")
        check = ET.fromstring(z.read("word/document.xml"))
    check_body = check.find("w:body", NS)
    final_paras = [p_text(p) for p in check_body.findall("w:p", NS) if p_text(p).strip()]
    final_heads = [int(m.group(1)) for text in final_paras
                   if (m := HEADER_RE.match(text))]
    if len(final_heads) != 149 or set(final_heads) != set(range(1, 150)):
        raise ValueError(f"Final DOCX question coverage invalid: {len(final_heads)} headings")
    if any("Парный список источников" in text or "## Q" in text for text in final_paras):
        raise ValueError("Review-only Markdown/source labels leaked into the final DOCX")
    count = word_count("\n".join(final_paras))
    if count > 210_000:
        raise ValueError(f"Final word count exceeds limit: {count}")
    print(f"Created: {DOCX_OUT}")
    print(f"Questions: {len(final_heads)} unique (1–149)")
    print(f"Word count (separate bibliography excluded; no bibliography is included, TOC included): {count:,}")
    print(f"Replaced answers: {len(replacement_counts)}")
    print(f"Final size: {DOCX_OUT.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()

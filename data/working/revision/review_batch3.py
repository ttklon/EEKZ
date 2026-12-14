from __future__ import annotations

import sys
import zipfile
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as ET

sys.path.insert(0, "data/working")
import build_final_docx as docx

SOURCE = Path("data/working/source_from_main.docx")
WORKING = Path("data/working/administrative_police_answers_1-149_original_format_working.docx")
W = docx.W
QN = docx.QN
NS = docx.NS

# These are manually reviewed, clearly duplicative paragraphs in Q31–45.
# Q31–45 are first verified paragraph-for-paragraph against the restored source DOCX.
TARGETS = {
    31: [("Для запоминания основания удобно объединить", 25)],
    34: [
        ("–Закон определяет круг лиц.", 18),
        ("–Цель ограничивает объём.", 27),
        ("–Право знать.", 31),
        ("–Срок хранения не бесконечен.", 17),
        ("–Контроль.", 16),
    ],
    39: [
        ("Наблюдения, облегчающие запоминание:", 3),
        ("–«набор патрульного»", 26),
        ("–наручники не названы", 22),
        ("–для доставления и конвоирования", 12),
        ("–остановка транспорта (", 8),
        ("–«тяжёлые» средства", 11),
    ],
    43: [("На что обратить внимание.", 32)],
    45: [
        ("Коротко: контроль — проверка", 24),
        ("–От вида деятельности зависят последствия.", 16),
    ],
}
EXPECTED_ORDER_31_45 = [39, 40, 41, 44, 34, 38, 42, 35, 37, 31, 43, 32, 36, 33, 45]
EXPECTED_REMOVAL_WORDS = 288
EXPECTED_REMOVAL_PARAGRAPHS = 15


def read_doc(path: Path):
    z = zipfile.ZipFile(path, "r")
    xml = z.read("word/document.xml")
    docx.register_xml_namespaces(xml)
    root = ET.fromstring(xml)
    body = root.find("w:body", NS)
    if body is None:
        z.close()
        raise ValueError(f"{path}: missing w:body")
    return z, root, body, list(body)


def style_id(p: ET.Element) -> str | None:
    ppr = p.find("w:pPr", NS)
    style = ppr.find("w:pStyle", NS) if ppr is not None else None
    return style.get(QN("val")) if style is not None else None


def q_paragraphs(children: list[ET.Element]) -> tuple[dict[int, list[ET.Element]], list[int]]:
    result: dict[int, list[ET.Element]] = {}
    order: list[int] = []
    q: int | None = None
    for node in children:
        if node.tag != QN("p"):
            continue
        heading = docx.q_header_num(node)
        if heading is not None:
            q = heading
            order.append(q)
            result.setdefault(q, [])
        if q is not None:
            result.setdefault(q, []).append(node)
    return result, order


def signature(p: ET.Element) -> bytes:
    return ET.tostring(p, encoding="utf-8", short_empty_elements=True)


def word_total(by_q: dict[int, list[ET.Element]]) -> int:
    return sum(docx.word_count(docx.p_text(p)) for paras in by_q.values() for p in paras)


def main() -> None:
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Restore the source DOCX before reviewing this batch: {SOURCE}")

    source_zip, _source_root, _source_body, source_children = read_doc(SOURCE)
    working_zip, root, body, children = read_doc(WORKING)
    try:
        source_by_q, source_order = q_paragraphs(source_children)
        before_by_q, before_order = q_paragraphs(children)
        if len(source_order) != 149 or set(source_order) != set(range(1, 150)):
            raise ValueError("Source DOCX must contain all 149 question headings")
        if before_order != source_order:
            raise ValueError("Working copy question order differs from the source")
        actual_batch_order = [q for q in before_order if 31 <= q <= 45]
        if actual_batch_order != EXPECTED_ORDER_31_45:
            raise ValueError(f"Unexpected Q31–45 order: {actual_batch_order}")

        for q in range(31, 46):
            if [signature(p) for p in before_by_q[q]] != [signature(p) for p in source_by_q[q]]:
                raise ValueError(f"Q{q} does not match the source before this revision")

        remove_ids: set[int] = set()
        removed_by_q: Counter[int] = Counter()
        removed_words_by_q: Counter[int] = Counter()
        removed_signatures_by_q: dict[int, Counter[bytes]] = {q: Counter() for q in TARGETS}
        matched: set[tuple[int, str]] = set()
        q: int | None = None
        for node in children:
            if node.tag != QN("p"):
                continue
            heading = docx.q_header_num(node)
            if heading is not None:
                q = heading
            if q not in TARGETS:
                continue
            text = docx.p_text(node)
            for prefix, expected_words in TARGETS[q]:
                if text.startswith(prefix):
                    key = (q, prefix)
                    if key in matched:
                        raise ValueError(f"Duplicate target in Q{q}: {prefix!r}")
                    actual_words = docx.word_count(text)
                    if actual_words != expected_words:
                        raise ValueError(
                            f"Q{q} word-count mismatch for {prefix!r}: "
                            f"{actual_words} != {expected_words}"
                        )
                    if style_id(node) == "21":
                        raise ValueError(f"Refusing to remove a numbered section heading in Q{q}")
                    matched.add(key)
                    remove_ids.add(id(node))
                    removed_signatures_by_q[q][signature(node)] += 1
                    removed_by_q[q] += 1
                    removed_words_by_q[q] += expected_words

        expected = {(q, prefix) for q, rows in TARGETS.items() for prefix, _ in rows}
        if matched != expected:
            raise ValueError(f"Reviewed target(s) missing or ambiguous: {sorted(expected - matched)}")
        removed_total = sum(removed_words_by_q.values())
        removed_paragraphs = sum(removed_by_q.values())
        if removed_total != EXPECTED_REMOVAL_WORDS or removed_paragraphs != EXPECTED_REMOVAL_PARAGRAPHS:
            raise ValueError(f"Unexpected removal total: {removed_total} words / {removed_paragraphs} paragraphs")

        after_children = [node for node in children if id(node) not in remove_ids]
        body[:] = after_children
        output_xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True,
                                 short_empty_elements=True)
        temp_path = WORKING.with_name(WORKING.stem + ".q31-45.tmp.docx")
        with zipfile.ZipFile(temp_path, "w") as out_zip:
            out_zip.comment = working_zip.comment
            for info in working_zip.infolist():
                payload = output_xml if info.filename == "word/document.xml" else working_zip.read(info.filename)
                out_zip.writestr(info, payload)
    finally:
        source_zip.close()
        working_zip.close()

    # Validate the full candidate before replacing the working copy.
    with zipfile.ZipFile(temp_path, "r") as check_zip:
        bad = check_zip.testzip()
        if bad:
            temp_path.unlink(missing_ok=True)
            raise ValueError(f"ZIP CRC failure: {bad}")
        xml = check_zip.read("word/document.xml")
        docx.register_xml_namespaces(xml)
        check_root = ET.fromstring(xml)
        check_body = check_root.find("w:body", NS)
        if check_body is None:
            raise ValueError("Candidate has no w:body")
        after_by_q, after_order = q_paragraphs(list(check_body))
        if after_order != before_order:
            raise ValueError("Question titles were lost or reordered")

        for q in range(1, 150):
            expected_paras = [p for p in before_by_q[q] if id(p) not in remove_ids]
            if [signature(p) for p in after_by_q[q]] != [signature(p) for p in expected_paras]:
                raise ValueError(f"Unexpected paragraph/run change in Q{q}")
        for q in range(31, 46):
            remaining_to_remove = removed_signatures_by_q.get(q, Counter()).copy()
            expected_source_paras = []
            for p in source_by_q[q]:
                sig = signature(p)
                if remaining_to_remove[sig]:
                    remaining_to_remove[sig] -= 1
                else:
                    expected_source_paras.append(p)
            if any(remaining_to_remove.values()):
                raise ValueError(f"Reviewed deletion signatures are not present in source Q{q}")
            if [signature(p) for p in after_by_q[q]] != [signature(p) for p in expected_source_paras]:
                raise ValueError(f"Retained content in Q{q} no longer matches the source")

        before_style21 = sum(style_id(p) == "21" for paras in before_by_q.values() for p in paras)
        after_style21 = sum(style_id(p) == "21" for paras in after_by_q.values() for p in paras)
        if before_style21 != after_style21:
            raise ValueError("A numbered section heading changed")
        for q in range(31, 46):
            if any(style_id(p) == "21" and not docx.p_text(p).strip() for p in after_by_q[q]):
                raise ValueError(f"Empty numbered section heading in Q{q}")

        before_total = word_total(before_by_q)
        after_total = word_total(after_by_q)
        if before_total - after_total != removed_total:
            raise ValueError("Overall word-count delta does not match reviewed deletions")
        if before_total != 258397:
            raise ValueError(f"Unexpected starting document word count: {before_total}")

    temp_path.replace(WORKING)
    print(f"Removed paragraphs: {removed_paragraphs}; words: {removed_total}")
    for q in sorted(removed_by_q):
        print(f"Q{q}: {removed_by_q[q]} paragraphs / {removed_words_by_q[q]} words")
    print(f"All answers: {before_total} -> {after_total} words")
    print("Source match for all Q31–45 verified before editing; the 149 question headings and order, numbered headings, retained paragraphs/runs, ZIP CRC, and XML parse verified.")
    print("Only reviewed content in Q31–45 changed; all other questions remain untouched.")


if __name__ == "__main__":
    main()

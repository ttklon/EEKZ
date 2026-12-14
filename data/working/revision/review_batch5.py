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
QN = docx.QN
NS = docx.NS

# Only clearly repeated or editorial paragraphs, confirmed against source.
# The script refuses to run unless Q61–75 match the restored source DOCX exactly.
TARGETS = {
    62: [("Практический смысл. Одного определения", 22)],
    64: [("Зачем это нужно. Постановление, вынесенное на месте", 19)],
    70: [("Вывод. В этих актах видны все основные формы:", 21)],
    73: [
        ("Чтобы не ошибиться на экзамене", 8),
        ("Формула для запоминания:", 3),
        ("–Росгвардия разрешает и контролирует;", 4),
        ("–полиция выявляет, пресекает, изымает, участвует в проверках и сообщает.", 9),
    ],
}
EXPECTED_ORDER_61_75 = [68, 74, 63, 67, 62, 72, 66, 69, 65, 71, 75, 61, 70, 73, 64]
EXPECTED_REMOVAL_WORDS = 86
EXPECTED_REMOVAL_PARAGRAPHS = 7
EXPECTED_START_WORDS = 258016
EXPECTED_END_WORDS = 257930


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
        actual_batch_order = [q for q in before_order if 61 <= q <= 75]
        if actual_batch_order != EXPECTED_ORDER_61_75:
            raise ValueError(f"Unexpected Q61–75 order: {actual_batch_order}")

        for q in range(61, 76):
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

        body[:] = [node for node in children if id(node) not in remove_ids]
        output_xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True,
                                 short_empty_elements=True)
        temp_path = WORKING.with_name(WORKING.stem + ".q61-75.tmp.docx")
        with zipfile.ZipFile(temp_path, "w") as out_zip:
            out_zip.comment = working_zip.comment
            for info in working_zip.infolist():
                payload = output_xml if info.filename == "word/document.xml" else working_zip.read(info.filename)
                out_zip.writestr(info, payload)
    finally:
        source_zip.close()
        working_zip.close()

    # Validate before replacing the working copy.
    with zipfile.ZipFile(temp_path, "r") as check_zip:
        bad = check_zip.testzip()
        if bad:
            temp_path.unlink(missing_ok=True)
            raise ValueError(f"ZIP CRC failure: {bad}")
        for name in check_zip.namelist():
            if name.endswith((".xml", ".rels")):
                ET.fromstring(check_zip.read(name))
        xml = check_zip.read("word/document.xml")
        docx.register_xml_namespaces(xml)
        check_root = ET.fromstring(xml)
        check_body = check_root.find("w:body", NS)
        if check_body is None:
            raise ValueError("Candidate has no w:body")
        after_children = list(check_body)
        after_by_q, after_order = q_paragraphs(after_children)
        if after_order != before_order:
            raise ValueError("Question headings were lost or reordered")

        for q in range(1, 150):
            expected_paras = [p for p in before_by_q[q] if id(p) not in remove_ids]
            if [signature(p) for p in after_by_q[q]] != [signature(p) for p in expected_paras]:
                raise ValueError(f"Unexpected paragraph/run change in Q{q}")
        for q in range(61, 76):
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

        before_style21 = sum(style_id(p) == "21" for p in children if p.tag == QN("p"))
        after_style21 = sum(style_id(p) == "21" for p in after_children if p.tag == QN("p"))
        if before_style21 != after_style21 or after_style21 != 1700:
            raise ValueError("A numbered section heading changed")
        for q in range(61, 76):
            if any(style_id(p) == "21" and not docx.p_text(p).strip() for p in after_by_q[q]):
                raise ValueError(f"Empty numbered section heading in Q{q}")

        before_total = word_total(before_by_q)
        after_total = word_total(after_by_q)
        if before_total - after_total != removed_total:
            raise ValueError("Overall word-count delta does not match reviewed deletions")
        if before_total != EXPECTED_START_WORDS or after_total != EXPECTED_END_WORDS:
            raise ValueError(f"Unexpected document word count: {before_total} -> {after_total}")

    temp_path.replace(WORKING)
    print(f"Removed paragraphs: {removed_paragraphs}; words: {removed_total}")
    for q in sorted(removed_by_q):
        print(f"Q{q}: {removed_by_q[q]} paragraphs / {removed_words_by_q[q]} words")
    print(f"All answers: {before_total} -> {after_total} words")
    print("Source match for all Q61–75 verified before editing; all 149 question headings and order, all 1,700 numbered headings, retained paragraphs/runs, ZIP CRC, and every XML/relationship part verified.")
    print("Only reviewed content in Q61–75 changed; all other questions remain untouched.")


if __name__ == "__main__":
    main()

from __future__ import annotations

import copy
import hashlib
import re
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import build_final_docx as d

ROOT = Path(__file__).resolve().parents[3]
SOURCE = ROOT / "data/working/source_from_main.docx"
DOCX = ROOT / "data/working/administrative_police_answers_1-149_original_format_working.docx"
REPORT = ROOT / "data/working/revision/removed_review_batch6.md"
PROGRESS = ROOT / "data/working/revision_progress_q76-90.md"
EXPECTED_DOCX_SHA256 = "0e157c3eefec98d66a74311e749204ce15ea9563281baadefbceba43ddd7c2c7"
ORDER = [87, 79, 78, 84, 80, 81, 82, 77, 85, 88, 86, 89, 76, 90, 83]

from review_batch6_text import ANSWERS


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def get_blocks(path: Path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    d.register_xml_namespaces(xml)
    root = ET.fromstring(xml)
    body = root.find("w:body", d.NS)
    children = list(body)
    starts = []
    for i, node in enumerate(children):
        q = d.q_header_num(node)
        if q is not None:
            starts.append((i, q))
    blocks = {}
    order = []
    for j, (start, q) in enumerate(starts):
        end = starts[j + 1][0] if j + 1 < len(starts) else len(children)
        blocks[q] = children[start:end]
        order.append(q)
    return root, body, children, blocks, order, xml


def xml_run(text: str, *, bold: bool = False, color: str | None = None) -> ET.Element:
    run = ET.Element(d.QN("r"))
    if bold or color:
        rpr = ET.SubElement(run, d.QN("rPr"))
        if bold:
            ET.SubElement(rpr, d.QN("b"))
        if color:
            c = ET.SubElement(rpr, d.QN("color"))
            c.set(d.QN("val"), color)
    t = ET.SubElement(run, d.QN("t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return run


def make_paragraph(text: str, kind: str, templates):
    p = ET.Element(d.QN("p"))
    template = templates["heading"] if kind == "heading" else (templates["bullet"] if text.startswith("–") else templates["body"])
    if template is not None:
        p.append(copy.deepcopy(template))
    if kind == "heading":
        m = re.match(r"^(\d+\.\s+)(.*)$", text)
        if m:
            p.append(xml_run(m.group(1), color="2F75B5"))
            p.append(xml_run(m.group(2), color="17365D"))
        else:
            p.append(xml_run(text, color="17365D"))
    elif text.startswith("–"):
        p.append(xml_run("–", bold=True, color="2F75B5"))
        p.append(xml_run(text[1:]))
    else:
        p.append(xml_run(text))
    return p


def source_markdown_to_paragraphs(markdown: str, templates):
    out = []
    for raw in markdown.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("### "):
            out.append(make_paragraph(line[4:].strip(), "heading", templates))
        else:
            out.append(make_paragraph(line, "body", templates))
    if not out or not any(p.find("w:pPr/w:pStyle", d.NS) is not None for p in out):
        raise ValueError("Replacement text must contain styled subsection headings")
    return out


def extract_templates(body):
    templates = {"heading": None, "body": None, "bullet": None}
    for p in body.findall("w:p", d.NS):
        text = d.p_text(p).strip()
        if not text:
            continue
        ppr = p.find("w:pPr", d.NS)
        style = ppr.find("w:pStyle", d.NS) if ppr is not None else None
        style_id = style.get(d.QN("val")) if style is not None else None
        if style_id == "21" and templates["heading"] is None:
            templates["heading"] = ppr
        elif style_id is None and not d.HEADER_RE.match(text):
            if text.startswith("–") and templates["bullet"] is None:
                templates["bullet"] = ppr
            elif not text.startswith("–") and templates["body"] is None:
                templates["body"] = ppr
        if all(value is not None for value in templates.values()):
            break
    if templates["heading"] is None or templates["body"] is None or templates["bullet"] is None:
        raise ValueError(f"Could not identify DOCX paragraph templates: {templates}")
    return templates


def paragraph_texts(block):
    return [d.p_text(node) for node in block if node.tag == d.QN("p") and d.p_text(node).strip()]


def main():
    if sha256(DOCX) != EXPECTED_DOCX_SHA256:
        raise ValueError("Working DOCX no longer matches the reviewed pre-edit baseline; refusing to run.")
    if set(ANSWERS) != set(ORDER):
        raise ValueError("Replacement answers and declared order differ")
    source_root, source_body, _, source_blocks, source_order, _ = get_blocks(SOURCE)
    root, body, children, blocks, order, _ = get_blocks(DOCX)
    if source_order != order or len(order) != 149:
        raise ValueError("Source and working DOCX question sequence differs")

    # Match earlier progress reports: count the 149 question blocks and their titles,
    # not preliminary front matter or the contents table.
    before_count = sum(d.word_count("\n".join(paragraph_texts(blocks[q]))) for q in blocks)
    original_counts = {}
    for q in ORDER:
        src_texts = paragraph_texts(source_blocks[q])
        cur_texts = paragraph_texts(blocks[q])
        if src_texts != cur_texts:
            raise ValueError(f"Q{q} does not match the source DOCX; refusing replacement")
        original_counts[q] = d.word_count("\n".join(cur_texts))

    templates = extract_templates(body)
    replacements = {q: source_markdown_to_paragraphs(ANSWERS[q], templates) for q in ORDER}
    title_texts = {q: paragraph_texts(blocks[q])[0] for q in ORDER}
    old_non_target = {q: paragraph_texts(blocks[q]) for q in blocks if q not in ANSWERS}

    # Rebuild only selected answer bodies, preserving every original question title and all other nodes.
    new_children = []
    i = 0
    while i < len(children):
        node = children[i]
        q = d.q_header_num(node)
        if q not in ANSWERS:
            new_children.append(node)
            i += 1
            continue
        new_children.append(node)
        j = i + 1
        while j < len(children) and d.q_header_num(children[j]) is None and children[j].tag == d.QN("p"):
            j += 1
        new_children.extend(replacements[q])
        i = j
    body[:] = new_children

    out_xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True, short_empty_elements=True)
    temp = DOCX.with_suffix(".batch6.tmp.docx")
    with zipfile.ZipFile(DOCX, "r") as zin, zipfile.ZipFile(temp, "w") as zout:
        zout.comment = zin.comment
        for info in zin.infolist():
            payload = out_xml if info.filename == "word/document.xml" else zin.read(info.filename)
            zout.writestr(info, payload)
    temp.replace(DOCX)

    # Validate the saved DOCX independently, including preservation of every non-target question.
    with zipfile.ZipFile(DOCX) as z:
        bad = z.testzip()
        if bad:
            raise ValueError(f"ZIP CRC failure: {bad}")
        for name in z.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(z.read(name))
    _, check_body, _, check_blocks, check_order, _ = get_blocks(DOCX)
    if check_order != source_order or len(check_order) != 149 or set(check_order) != set(range(1, 150)):
        raise ValueError("Question headings or original sequence changed")
    for q, expected in old_non_target.items():
        if paragraph_texts(check_blocks[q]) != expected:
            raise ValueError(f"Untouched Q{q} changed")
    for q in ORDER:
        actual = paragraph_texts(check_blocks[q])
        expected_body = [d.p_text(p) for p in replacements[q]]
        if actual[0] != title_texts[q] or actual[1:] != expected_body:
            raise ValueError(f"Saved Q{q} differs from approved replacement")

    after_count = sum(d.word_count("\n".join(paragraph_texts(check_blocks[q]))) for q in check_blocks)
    final_counts = {q: d.word_count("\n".join(paragraph_texts(check_blocks[q]))) for q in ORDER}
    removed = before_count - after_count
    if removed <= 0:
        raise ValueError("The batch did not reduce word count")

    report = [
        "# Редакторский аудит Q76–90 (партия 6)", "",
        "Источник сверки: `data/working/source_from_main.docx`; до правки текст и абзацы всех 15 целевых ответов в рабочем DOCX совпали с источником. Архивные части в рабочем дереве недоступны; первичные тексты актов независимо не сверялись. Содержательные ссылки и факты проверены против доступного исходного DOCX.", "",
        "Порядок обработки сохранён по исходнику: " + ", ".join(map(str, ORDER)) + ".", "",
        "| Вопрос | Было, слов | Стало, слов | Удалено | Сокращение |", "|---:|---:|---:|---:|---:|",
    ]
    for q in ORDER:
        cut = original_counts[q] - final_counts[q]
        pct = cut / original_counts[q] * 100
        report.append(f"| Q{q} | {original_counts[q]:,} | {final_counts[q]:,} | {cut:,} | {pct:.1f}% |")
    report += [
        "", f"**Партия:** {sum(original_counts.values()):,} → {sum(final_counts.values()):,} слов; сокращено {sum(original_counts.values())-sum(final_counts.values()):,} слов ({(sum(original_counts.values())-sum(final_counts.values()))/sum(original_counts.values())*100:.1f}%).",
        "", "## Оценка материала и редакторские решения", "",
        "- **Основное сохранено:** формальные задачи и виды участия; разграничение компетенции федерального, регионального и районного уровней; последовательность планирования, приёма и регистрации сообщений; сроки, основания и процессуальные гарантии задержания; пределы прав гражданских помощников и дружинников; надзор за участковыми и ППС.",
        "- **Второстепенное сжато:** полные перечни ведомственных функций, повторные описания одних обязанностей в нескольких разделах, подробные перечни оперативных примеров, вторичные формы взаимодействия, внутренние требования к экипировке и учёту.",
        "- **Чрезмерно второстепенное удалено:** дублирующие ситуации и учебные примеры, детальные списки техники и специальных условий несения службы, развернутые списки однотипных пунктов и сведения, повторяющиеся в соседних ответах. Сохранены примеры, иллюстрирующие ключевую правовую разницу или порядок действий.",
        "- **Юридически значимые различия оставлены:** задачи участкового и мероприятия, в которых он только участвует; член дружины и внештатный сотрудник; доставление, административное задержание и задержание по Закону о полиции; региональное методическое руководство и непосредственное районное управление; обязательная регистрация обращения и дальнейшее разрешение по разным процедурам.",
        "", "## Техническая проверка", "",
        "Сохранены исходные заголовки вопросов и общий порядок всех 149 ответов. Изменены только тела Q76–90; остальные ответы и их абзацы оставлены без изменений. Проверены сохранённый DOCX/ZIP CRC, XML и relationships, количество и уникальность заголовков и фактический текст каждой замены.",
        "",
        f"Общий счёт 149 ответов с заголовками (без вводных страниц и оглавления): {before_count:,} → {after_count:,} слов; в партии удалено {removed:,} слов. SHA-256 рабочего DOCX после проверки: `{sha256(DOCX)}`.",
    ]
    REPORT.write_text("\n".join(report) + "\n", encoding="utf-8")

    progress = [
        "# Прогресс редакторского прохода Q76–90", "",
        "Редактирование выполнено в исходном DOCX с сохранением заголовков и структуры документа. Все ответы Q76–90 до правки поблочно сверены с `source_from_main.docx`; точное совпадение подтверждено.", "",
        "- Порядок: 87, 79, 78, 84, 80, 81, 82, 77, 85, 88, 86, 89, 76, 90, 83.",
        f"- Объём рабочей копии до партии: {before_count:,} слов.",
        f"- Удалено в партии: {removed:,} слов.",
        f"- Объём после партии: {after_count:,} слов.",
        "- Ориентир пользователя — около 162 000 слов; сокращение на 30–35% от исходных 261 855 слов соответствует примерно 170 206–183 299 словам. Это разные ориентиры.",
        "- Архивные части источника в рабочем дереве отсутствуют; в отчёте не утверждается, что они проверены.",
        "- Следующий первый проход: Q91–105 в порядке исходника; после завершения Q1–149 — более глубокий повторный проход по всему документу.",
        "",
        "См. `data/working/revision/removed_review_batch6.md` для объёмов по каждому ответу и решений по содержанию.",
    ]
    PROGRESS.write_text("\n".join(progress) + "\n", encoding="utf-8")

    print(f"Questions preserved: {len(check_order)}; edited: {len(ORDER)}")
    print(f"Words: {before_count:,} -> {after_count:,}; removed: {removed:,}")
    for q in ORDER:
        print(f"Q{q}: {original_counts[q]:,} -> {final_counts[q]:,}; removed {original_counts[q]-final_counts[q]:,}")
    print(f"DOCX SHA-256: {sha256(DOCX)}")
    print(f"Audit: {REPORT}")
    print(f"Progress: {PROGRESS}")


if __name__ == "__main__":
    main()

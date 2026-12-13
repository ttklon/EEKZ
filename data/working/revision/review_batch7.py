from __future__ import annotations

import copy
import hashlib
import re
import subprocess
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET
import sys

ROOT = Path(__file__).resolve().parents[3]
REVISION = ROOT / "data/working/revision"
sys.path.insert(0, str(ROOT / "data/working"))
sys.path.insert(0, str(REVISION))
import build_final_docx as d
from review_batch7_part1 import ANSWERS1
from review_batch7_part2 import ANSWERS2
from review_batch7_part3 import ANSWERS3
from review_batch7_expansions import EXPANSIONS

DOCX = ROOT / "data/working/administrative_police_answers_1-149_original_format_working.docx"
SOURCE = ROOT / "data/working/source_from_main.docx"
REPORT = REVISION / "removed_review_batch7.md"
PROGRESS = ROOT / "data/working/revision_progress_q91-105.md"
EXPECTED_DOCX_SHA256 = "653e03f4f54e4efb3e672512a90f1a6a012995f4e85db28fad2068cc7fbdae11"
ORDER = [94, 100, 96, 99, 91, 101, 104, 93, 105, 98, 95, 102, 103, 92, 97]
ANSWERS = {**ANSWERS1, **ANSWERS2, **ANSWERS3}
if set(ANSWERS) != set(ORDER) or set(EXPANSIONS) != set(ORDER):
    raise ValueError("Replacement answers, expansions, and declared order differ")
for q in ORDER:
    ANSWERS[q] = ANSWERS[q].rstrip() + "\n\n" + EXPANSIONS[q].strip()

DECISIONS = {
    94: "Сохранены исчерпывающие категории помещения, разграничение судебного решения и первичного срока до 48 часов, пределы 30 + 15 суток, цели центра и права ребёнка.",
    100: "Сгруппированы система, обязанности и меры Госавтоинспекции; отдельно оставлены федеральный контроль и дорожный надзор, вертикаль управления и обжалование.",
    96: "Разведены функции комиссии, полиции, опеки, школы, социальной защиты и медицины; сохранены маршрутизация сведений, сроки и пределы компетенции.",
    99: "Сохранены цель службы, организация и учебная классификация видов/способов конвоя, раздельное размещение, основания применения силы и права конвоируемых.",
    91: "Сохранены состав системы, координирующая роль комиссии, компетенции ведомств, категории индивидуальной профилактики и отличия социальных учреждений, закрытых учреждений и ЦВСНП.",
    101: "Оставлены определения, цели, все четыре принципа, распределение ответственности, требования к дороге/транспорту/участникам и роль надзора.",
    104: "Сгруппированы актуальная система миграционной службы, уровни регулирования, основные функции и гарантии; сохранена оговорка о неполной неофициальной копии приказа № 214.",
    93: "Сохранены задачи ПДН, индивидуальная работа и учёт, доставление до трёх часов, пределы полномочий, гарантии и запрет посторонних служебных поручений.",
    105: "Сохранены категории и основания содержания иностранцев, сроки, судебное продление, процедуры приёма/досмотра, условия и права содержащихся.",
    98: "Сохранены цели режима, раздельное размещение и его специальные категории, площадь, права, обязанности, взыскания, порядок силы и контроль.",
    95: "Различены профилактика, доставление, административное задержание и помещение в ЦВСНП; сохранены возраст, компетенция комиссии, взрослые составы и гарантии.",
    102: "Оставлены основания остановки, порядок общения и оформления, организация нарядов, фиксация, пресечение и возможность обжалования.",
    103: "Сохранена иерархия актов, разграничены законы, указы, постановления и регламенты, перечислены основные процедуры и оговорена неполнота приказа № 214.",
    92: "Сохранены возраст 16 лет, компетенция комиссии, исключение для дел, передаваемых судье, запрет ареста, правила штрафа и самостоятельная ответственность родителей.",
    97: "Сохранены основания ИВС, пределы 48 часов и временного перевода, приём/размещение, права, санитарные гарантии, обязательное освобождение и контроль.",
}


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
    if body is None:
        raise ValueError(f"{path} has no w:body")
    children = list(body)
    starts = [(i, d.q_header_num(node)) for i, node in enumerate(children)
              if d.q_header_num(node) is not None]
    blocks, order = {}, []
    for j, (start, q) in enumerate(starts):
        end = starts[j + 1][0] if j + 1 < len(starts) else len(children)
        if q in blocks:
            raise ValueError(f"Duplicate question header Q{q} in {path}")
        blocks[q] = children[start:end]
        order.append(q)
    return root, body, children, blocks, order, xml


def paragraph_texts(block):
    return [d.p_text(node) for node in block
            if node.tag == d.QN("p") and d.p_text(node).strip()]


def style21_by_question(blob: bytes):
    if blob[:2] == b"PK":
        with zipfile.ZipFile(__import__("io").BytesIO(blob)) as z:
            xml = z.read("word/document.xml")
    else:
        xml = blob
    d.register_xml_namespaces(xml)
    root = ET.fromstring(xml)
    body = root.find("w:body", d.NS)
    q = None
    result = {n: [] for n in range(1, 150)}
    before_questions = []
    for p in body.findall("w:p", d.NS):
        n = d.q_header_num(p)
        if n is not None:
            q = n
        style = p.find("w:pPr/w:pStyle", d.NS)
        style_id = style.get(d.QN("val")) if style is not None else None
        if style_id == "21":
            if q is None:
                before_questions.append(d.p_text(p))
            else:
                result[q].append(d.p_text(p))
    return result, before_questions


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
    if kind == "heading":
        template = templates["heading"]
    elif text.startswith("–"):
        template = templates["bullet"]
    else:
        template = templates["body"]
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


def text_to_paragraphs(markdown: str, templates):
    out = []
    for raw in markdown.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("### "):
            heading = line[4:].strip()
            if heading:
                out.append(make_paragraph(heading, "heading", templates))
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
    if any(value is None for value in templates.values()):
        raise ValueError(f"Could not identify DOCX paragraph templates: {templates}")
    return templates


def fmt(n: int) -> str:
    return f"{n:,}"


def main():
    if sha256(DOCX) != EXPECTED_DOCX_SHA256:
        raise ValueError("Working DOCX no longer matches the reviewed pre-edit baseline; refusing to run.")

    source_root, source_body, _, source_blocks, source_order, source_xml = get_blocks(SOURCE)
    root, body, children, blocks, order, _ = get_blocks(DOCX)
    if source_order != order or len(order) != 149 or set(order) != set(range(1, 150)):
        raise ValueError("Source and working DOCX question sequence differs or is incomplete")

    # The target block must still match the supplied source exactly before editing.
    for q in ORDER:
        if paragraph_texts(source_blocks[q]) != paragraph_texts(blocks[q]):
            raise ValueError(f"Q{q} does not match source_from_main.docx; refusing replacement")
        if any(node.tag != d.QN("p") for node in blocks[q]):
            raise ValueError(f"Q{q} contains non-paragraph content; refusing replacement")

    # Diagnose the earlier style-21 discrepancy against the source and pre-batch-6 Git version.
    pre_batch_blob = subprocess.check_output([
        "git", "show",
        "HEAD^:data/working/administrative_police_answers_1-149_original_format_working.docx",
    ], cwd=ROOT)
    source_h, source_front = style21_by_question(source_xml)
    before_h, before_front = style21_by_question(DOCX.read_bytes())
    pre_h, pre_front = style21_by_question(pre_batch_blob)
    prior = range(76, 91)
    if len(source_front) + sum(map(len, source_h.values())) != 1700:
        raise ValueError("Unexpected source style-21 count; investigate before editing")
    if len(before_front) + sum(map(len, before_h.values())) != 1597:
        raise ValueError("Unexpected current style-21 count; investigate before editing")
    if len(pre_front) + sum(map(len, pre_h.values())) != 1700:
        raise ValueError("Unexpected pre-batch-6 style-21 count")
    if any(source_h[q] != pre_h[q] for q in range(1, 150)):
        raise ValueError("Source and pre-batch-6 style-21 headings differ")
    if any(source_h[q] != before_h[q] for q in range(1, 150) if q not in prior):
        raise ValueError("Style-21 changes exist outside Q76-90")
    if (sum(map(len, (source_h[q] for q in prior))) != 185
            or sum(map(len, (before_h[q] for q in prior))) != 82):
        raise ValueError("Unexpected Q76-90 style-21 subtotal")

    before_count = sum(d.word_count("\n".join(paragraph_texts(blocks[q]))) for q in blocks)
    original_counts = {q: d.word_count("\n".join(paragraph_texts(blocks[q]))) for q in ORDER}
    templates = extract_templates(body)
    replacements = {q: text_to_paragraphs(ANSWERS[q], templates) for q in ORDER}
    title_texts = {q: paragraph_texts(blocks[q])[0] for q in ORDER}
    untouched = {q: paragraph_texts(blocks[q]) for q in blocks if q not in ANSWERS}

    # Rebuild only target answer bodies; preserve all 149 original question-title paragraphs
    # and keep every non-target question block byte-for-text unchanged.
    rebuilt = []
    i = 0
    while i < len(children):
        node = children[i]
        q = d.q_header_num(node)
        if q not in ANSWERS:
            rebuilt.append(node)
            i += 1
            continue
        rebuilt.append(node)
        j = i + 1
        while j < len(children) and d.q_header_num(children[j]) is None:
            j += 1
        rebuilt.extend(replacements[q])
        i = j
    body[:] = rebuilt

    out_xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True, short_empty_elements=True)
    temp = DOCX.with_suffix(".batch7.tmp.docx")
    with zipfile.ZipFile(DOCX, "r") as zin, zipfile.ZipFile(temp, "w") as zout:
        zout.comment = zin.comment
        for info in zin.infolist():
            payload = out_xml if info.filename == "word/document.xml" else zin.read(info.filename)
            zout.writestr(info, payload)
    temp.replace(DOCX)

    # Independent post-write validation.
    with zipfile.ZipFile(DOCX) as z:
        bad = z.testzip()
        if bad:
            raise ValueError(f"ZIP CRC failure: {bad}")
        for name in z.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(z.read(name))
    _, _, _, check_blocks, check_order, check_xml = get_blocks(DOCX)
    if check_order != source_order or len(check_order) != 149 or set(check_order) != set(range(1, 150)):
        raise ValueError("Question headings or original sequence changed")
    for q, expected in untouched.items():
        if paragraph_texts(check_blocks[q]) != expected:
            raise ValueError(f"Untouched Q{q} changed")
    for q in ORDER:
        actual = paragraph_texts(check_blocks[q])
        expected = [title_texts[q]] + [d.p_text(p) for p in replacements[q]]
        if actual != expected:
            raise ValueError(f"Saved Q{q} differs from approved replacement")

    after_count = sum(d.word_count("\n".join(paragraph_texts(check_blocks[q]))) for q in check_blocks)
    final_counts = {q: d.word_count("\n".join(paragraph_texts(check_blocks[q]))) for q in ORDER}
    removed = before_count - after_count
    if removed <= 0:
        raise ValueError("The batch did not reduce word count")
    after_h, after_front = style21_by_question(check_xml)
    if any(after_h[q] != before_h[q] for q in range(1, 150) if q not in ANSWERS):
        raise ValueError("Style-21 headings outside target questions changed")
    style_after_total = len(after_front) + sum(map(len, after_h.values()))
    style_before_target = sum(map(len, (before_h[q] for q in ORDER)))
    style_after_target = sum(map(len, (after_h[q] for q in ORDER)))

    batch_before = sum(original_counts.values())
    batch_after = sum(final_counts.values())
    cumulative_before = 261855 - before_count
    cumulative_after = 261855 - after_count
    reading_before = before_count / 100
    reading_after = after_count / 100
    sha = sha256(DOCX)

    report = [
        "# Редакторский аудит Q91–105 (партия 7)", "",
        "Источник сверки: `data/working/source_from_main.docx`. До редактирования абзацы всех 15 целевых ответов совпали с источником. Архивные части отсутствуют; первичные правовые акты независимо не сверялись, редакторские решения основаны на доступном DOCX.", "",
        "Порядок обработки по исходнику: **" + ", ".join(map(str, ORDER)) + "**.", "",
        "## Проверка структуры стиля 21 перед редактированием", "",
        "В исходном DOCX и в версии Git до Q76–90 было 1,700 абзацев стиля `21`; в рабочем документе после Q76–90 — 1,597. Разница в 103 абзаца полностью относится к подзаголовкам Q76–90: там их количество сократилось с 185 до 82. Все абзацы стиля `21` в остальных вопросах совпадают с источником; вне Q76–90 изменений этого стиля нет. Сверка текста показала, что это редакторское объединение и переименование подразделов в Q76–90, а не потеря заголовков вопросов или случайная перестройка документа. Порядок и 149 заголовков вопросов сохранены.",
        f"После редактирования Q91–105 в документе {fmt(style_after_total)} абзаца стиля `21`; в целевых ответах их количество изменилось с {style_before_target} до {style_after_target} вместе с новой структурой.", "",
        "## Объём", "",
        "| Вопрос | Было, слов | Стало, слов | Удалено | Сокращение |", "|---:|---:|---:|---:|---:|",
    ]
    for q in ORDER:
        cut = original_counts[q] - final_counts[q]
        report.append(f"| Q{q} | {fmt(original_counts[q])} | {fmt(final_counts[q])} | {fmt(cut)} | {cut/original_counts[q]*100:.1f}% |")
    report += [
        "", f"**Партия:** {fmt(batch_before)} → {fmt(batch_after)} слов; сокращено {fmt(batch_before-batch_after)} ({(batch_before-batch_after)/batch_before*100:.1f}%).",
        f"**Весь документ по 149 ответам:** {fmt(before_count)} → {fmt(after_count)} слов; совокупно от исходных 261,855 удалено {fmt(cumulative_after)} ({cumulative_after/261855*100:.1f}%). Оценка чтения при 100 словах/мин: {reading_after:,.0f} минут / {reading_after/60:.1f} часа; партия экономит около {removed/100:,.0f} минут. До ориентира 162,000 слов остаётся {fmt(after_count-162000)} слов.",
        "", "## Решения по содержанию", "",
    ]
    for q in ORDER:
        report.append(f"- **Q{q}.** {DECISIONS[q]}")
    report += [
        "", "## Техническая проверка", "",
        "Сохранены исходный формат DOCX и все заголовки/порядок 149 вопросов. Изменены только ответы Q91–105; остальные блоки сверены с версией до редактирования. Для каждого целевого ответа проверены фактический сохранённый текст и соответствие утверждённой замене; проверены ZIP CRC, XML и relationships. Абзацы подзаголовков стиля `21` в Q91–105 перестроены вместе с новой структурой ответов; в других вопросах их последовательности не изменялись.",
        f"SHA-256 рабочего DOCX: `{sha}`.",
    ]
    REPORT.write_text("\n".join(report) + "\n", encoding="utf-8")

    next_order = [109, 116, 113, 119, 108, 110, 117, 111, 114, 115, 107, 118, 112, 120, 106]
    progress = [
        "# Прогресс редакторского прохода Q91–105", "",
        "Первый проход по ответам Q91–105 завершён. До правки все целевые блоки поблочно совпали с `source_from_main.docx`; изменения и решения описаны в `data/working/revision/removed_review_batch7.md`.", "",
        "- Порядок обработки: **" + ", ".join(map(str, ORDER)) + "**.",
        f"- Объём по 149 ответам до партии: {fmt(before_count)} слов.",
        f"- В партии: {fmt(batch_before)} → {fmt(batch_after)} слов; удалено {fmt(batch_before-batch_after)}.",
        f"- Объём по 149 ответам после партии: {fmt(after_count)} слов; совокупно от исходных 261,855 удалено {fmt(cumulative_after)} ({cumulative_after/261855*100:.1f}%).",
        f"- При темпе 100 слов/мин чтение занимает около {reading_after:,.0f} минут / {reading_after/60:.1f} часа; до ориентира 162,000 слов остаётся удалить {fmt(after_count-162000)}.",
        "- Разница в количестве абзацев стиля `21` расследована: 1,700 в исходнике и до Q76–90 против 1,597 после; все 103 недостающих абзаца — сокращённые подзаголовки Q76–90 (185 → 82), прочая последовательность совпадает.",
        f"- После Q91–105 всего {fmt(style_after_total)} абзаца стиля `21`; в целевых ответах подзаголовки перестроены с {style_before_target} до {style_after_target}.",
        "- Архивные части источника отсутствуют; первичные правовые акты независимо не сверялись.",
        "- Следующий первый проход: Q106–120 в исходном порядке **" + ", ".join(map(str, next_order)) + "**. После Q1–149 планируется более глубокий повторный проход по всему документу.",
        "",
        f"SHA-256 рабочего DOCX: `{sha}`.",
    ]
    PROGRESS.write_text("\n".join(progress) + "\n", encoding="utf-8")
    print(f"Q91-105: {fmt(batch_before)} -> {fmt(batch_after)} words; removed {fmt(batch_before-batch_after)} ({(batch_before-batch_after)/batch_before*100:.1f}%).")
    print(f"All 149 answers: {fmt(before_count)} -> {fmt(after_count)}; cumulative removed {fmt(cumulative_after)}.")
    print(f"Style 21: pre-edit {len(before_front)+sum(map(len,before_h.values()))}; after {len(after_front)+sum(map(len,after_h.values()))}.")
    print(f"SHA-256: {sha}")


if __name__ == "__main__":
    main()

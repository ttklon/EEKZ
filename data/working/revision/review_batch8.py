from __future__ import annotations

import copy
import hashlib
import re
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET
import sys

ROOT = Path(__file__).resolve().parents[3]
REVISION = ROOT / "data/working/revision"
sys.path.insert(0, str(ROOT / "data/working"))
sys.path.insert(0, str(REVISION))
import build_final_docx as d
from review_batch8_part1 import ANSWERS1
from review_batch8_part2 import ANSWERS2
from review_batch8_part3 import ANSWERS3

DOCX = ROOT / "data/working/administrative_police_answers_1-149_original_format_working.docx"
SOURCE = ROOT / "data/working/source_from_main.docx"
REPORT = REVISION / "removed_review_batch8.md"
PROGRESS = ROOT / "data/working/revision_progress_q106-120.md"
EXPECTED_DOCX_SHA256 = "31234686b9ee08b8bcd543ec87cc60c8f977dcce3b67a8b8ca1f38009745b404"
EXPECTED_SOURCE_SHA256 = "4d766d68ed8ae9ad01a2ed1ae5f780cc3dbf190161362a37c132e7f52a6a38a4"
EXPECTED_WORDS_BEFORE = 232493
INITIAL_WORDS = 261855
TARGET_WORDS = 162000
ORDER = [109, 116, 113, 119, 108, 110, 117, 111, 114, 115, 107, 118, 112, 120, 106]
ANSWERS = {**ANSWERS1, **ANSWERS2, **ANSWERS3}
if set(ANSWERS) != set(ORDER):
    raise ValueError("Replacement answers and declared order differ")

DECISIONS = {
    109: "Сведены в систему линейная структура и двойное оперативное взаимодействие; сохранены отличие полиции метро, задачи ГУТ/линейного отдела, транспортные составы, служебные силы и процессуальные гарантии.",
    116: "Сохранены группы главы 5, элементы состава, субъекты и наказания; отдельно оставлены права детей, собрания, религия, выборы, прокурорское возбуждение, подведомственность и границы с преступлениями.",
    113: "Сохранены роли полиции, оператора, перевозчика, командира воздушного судна и капитана; сгруппированы воздушные/водные составы, взаимодействие, силы службы и гарантии.",
    119: "Объединены определения и правовая база; сохранены полномочия полиции, составы граждан и организаций, пороги разграничения, изъятие и исследование вещества, освидетельствование, подведомственность, лечение и гарантии.",
    108: "Сохранены цели и уведомительный принцип учёта, категории, основания и сроки регистрации/снятия, работа подразделений, взаимодействие, ответственность принимающей стороны и иностранца, обжалование.",
    110: "Сокращены повторные примеры; сохранены линейные границы, планирование сопровождения, численность наряда, подготовка, способы и основания оставления поезда, обязанности бригад, контроль и разграничение досмотра.",
    117: "Сохранены группы главы 6, элементы составов, санкции и примеры разграничения; сгруппированы наркотические, санитарные, нравственные и связанные с детьми нормы, а также компетенция органов.",
    111: "Сохранено распределение обязанностей между владельцами, перевозчиками, подразделениями транспортной безопасности, ведомственной охраной, экипажами и органами власти; уточнены пределы досмотра и полиции.",
    114: "Сведены режим аэропорта и полномочия полиции; сохранены досмотр, полномочия командира, оформление действий на борту, типовые задачи, реагирование на угрозы, международный аэропорт и гарантии.",
    115: "Сохранены участники и распределение ответственности на воздушном и водном транспорте, полномочия командира/капитана, формы координации, подведомственность и права граждан.",
    107: "Сохранены уведомительный характер, сроки 7 дней и 90 дней, исключения, порядок подачи, регистрация детей, решение КС о нежилых помещениях, снятие с учёта, обязанности собственников и гарантии.",
    118: "Сохранены все три части ст. 5.35, семейно-правовые обязанности, субъект, вина, разграничение с КоАП/УК, доказательства, компетенция комиссии и меры непосредственной защиты ребёнка.",
    112: "Сохранены двойная подчинённость и границы обслуживания, обязательный приём заявления, передача по территориальности, взаимодействие дежурных/нарядов/служб, особенности метро и гарантии.",
    120: "Сохранены общие критерии разграничения и ключевые составы по рубке, охоте, рыболовству, пожарам, отходам, загрязнению и ООПТ; оставлены пороги ущерба, смежные нормы, алгоритм и компетенция полиции.",
    106: "Сохранены правила паспорта и регистрации, круг контролируемых лиц, поводы, полномочия и сроки передачи материалов, административные/уголовные составы, алгоритм проверки и гарантии.",
}

BIBLIOGRAPHY_RE = re.compile(
    r"(?:список\s+(?:использованной\s+)?литератур|"
    r"использованн.{0,20}(?:литератур|источник)|библиограф|литература\s+и\s+источники)",
    re.IGNORECASE,
)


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


def validate_docx(path: Path):
    with zipfile.ZipFile(path) as z:
        bad = z.testzip()
        if bad:
            raise ValueError(f"ZIP CRC failure: {bad}")
        for name in z.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(z.read(name))


def main():
    if sha256(DOCX) != EXPECTED_DOCX_SHA256:
        raise ValueError("Working DOCX no longer matches the reviewed pre-edit baseline; refusing to run.")
    if sha256(SOURCE) != EXPECTED_SOURCE_SHA256:
        raise ValueError("source_from_main.docx differs from the reviewed source; refusing to run.")

    _, _, _, source_blocks, source_order, source_xml = get_blocks(SOURCE)
    root, body, children, blocks, order, _ = get_blocks(DOCX)
    if source_order != order or len(order) != 149 or set(order) != set(range(1, 150)):
        raise ValueError("Source and working DOCX question sequence differs or is incomplete")

    # Confirm every target still matches the supplied source before editing.
    for q in ORDER:
        if paragraph_texts(source_blocks[q]) != paragraph_texts(blocks[q]):
            raise ValueError(f"Q{q} does not match source_from_main.docx; refusing replacement")
        if any(node.tag != d.QN("p") for node in blocks[q]):
            raise ValueError(f"Q{q} contains non-paragraph content; refusing replacement")

    before_count = sum(d.word_count("\n".join(paragraph_texts(blocks[q]))) for q in blocks)
    if before_count != EXPECTED_WORDS_BEFORE:
        raise ValueError(f"Expected {EXPECTED_WORDS_BEFORE} words before edit, found {before_count}")
    original_counts = {q: d.word_count("\n".join(paragraph_texts(blocks[q]))) for q in ORDER}
    title_texts = {q: paragraph_texts(blocks[q])[0] for q in ORDER}
    untouched = {q: paragraph_texts(blocks[q]) for q in blocks if q not in ANSWERS}
    templates = extract_templates(body)
    replacements = {q: text_to_paragraphs(ANSWERS[q], templates) for q in ORDER}

    # Check answer endings for ordinary bibliography/list headings before rewriting.
    bibliography_hits = []
    for q in ORDER:
        for text in paragraph_texts(source_blocks[q])[-6:]:
            if BIBLIOGRAPHY_RE.search(text):
                bibliography_hits.append((q, text))
    if bibliography_hits:
        raise ValueError(f"Potential bibliography heading found in batch endings: {bibliography_hits}")

    # Rebuild only target answer bodies. Keep each original question title and all
    # non-target question blocks text-identical.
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
    temp = DOCX.with_suffix(".batch8.tmp.docx")
    with zipfile.ZipFile(DOCX, "r") as zin, zipfile.ZipFile(temp, "w") as zout:
        zout.comment = zin.comment
        for info in zin.infolist():
            payload = out_xml if info.filename == "word/document.xml" else zin.read(info.filename)
            zout.writestr(info, payload)

    # Validate the candidate fully before replacing the working copy.
    validate_docx(temp)
    _, _, _, check_blocks, check_order, check_xml = get_blocks(temp)
    if check_order != source_order or len(check_order) != 149 or set(check_order) != set(range(1, 150)):
        temp.unlink(missing_ok=True)
        raise ValueError("Question headings or original sequence changed")
    for q, expected in untouched.items():
        if paragraph_texts(check_blocks[q]) != expected:
            temp.unlink(missing_ok=True)
            raise ValueError(f"Untouched Q{q} changed")
    for q in ORDER:
        actual = paragraph_texts(check_blocks[q])
        expected = [title_texts[q]] + [d.p_text(p) for p in replacements[q]]
        if actual != expected:
            temp.unlink(missing_ok=True)
            raise ValueError(f"Saved Q{q} differs from approved replacement")

    after_count = sum(d.word_count("\n".join(paragraph_texts(check_blocks[q]))) for q in check_blocks)
    final_counts = {q: d.word_count("\n".join(paragraph_texts(check_blocks[q]))) for q in ORDER}
    removed = before_count - after_count
    if removed <= 0:
        temp.unlink(missing_ok=True)
        raise ValueError("The batch did not reduce word count")
    after_h, after_front = style21_by_question(check_xml)
    before_h, before_front = style21_by_question(DOCX.read_bytes())
    if any(after_h[q] != before_h[q] for q in range(1, 150) if q not in ANSWERS):
        temp.unlink(missing_ok=True)
        raise ValueError("Style-21 headings outside target questions changed")
    style_after_total = len(after_front) + sum(map(len, after_h.values()))
    style_before_total = len(before_front) + sum(map(len, before_h.values()))
    style_before_target = sum(map(len, (before_h[q] for q in ORDER)))
    style_after_target = sum(map(len, (after_h[q] for q in ORDER)))

    batch_before = sum(original_counts.values())
    batch_after = sum(final_counts.values())
    cumulative_before = INITIAL_WORDS - before_count
    cumulative_after = INITIAL_WORDS - after_count
    reading_after = after_count / 100
    sha_temp = sha256(temp)

    report = [
        "# Редакторский аудит Q106–120 (партия 8)", "",
        "Источник сверки: `data/working/source_from_main.docx`. До редактирования абзацы всех 15 целевых ответов совпали с источником. Концовки ответов проверены на типовые заголовки отдельной библиографии/списка источников: совпадений нет; содержательные разделы, ссылки и тезисы на основе учебной литературы сохранены. Архивные части отсутствуют; первичные правовые акты независимо не сверялись.", "",
        "Порядок обработки по исходнику: **" + ", ".join(map(str, ORDER)) + "**.", "",
        "## Объём", "",
        "| Вопрос | Было, слов | Стало, слов | Удалено | Сокращение |",
        "|---:|---:|---:|---:|---:|",
    ]
    for q in ORDER:
        cut = original_counts[q] - final_counts[q]
        report.append(f"| Q{q} | {fmt(original_counts[q])} | {fmt(final_counts[q])} | {fmt(cut)} | {cut/original_counts[q]*100:.1f}% |")
    report += [
        "", f"**Партия:** {fmt(batch_before)} → {fmt(batch_after)} слов; сокращено {fmt(batch_before-batch_after)} ({(batch_before-batch_after)/batch_before*100:.1f}%).",
        f"**Весь документ по 149 ответам:** {fmt(before_count)} → {fmt(after_count)} слов; совокупно от исходных {fmt(INITIAL_WORDS)} удалено {fmt(cumulative_after)} ({cumulative_after/INITIAL_WORDS*100:.1f}%). Оценка чтения при 100 словах/мин: {reading_after:,.0f} минут / {reading_after/60:.1f} часа; партия экономит около {removed/100:,.0f} минут. До ориентира {fmt(TARGET_WORDS)} слов остаётся {fmt(after_count-TARGET_WORDS)} слов.",
        "", "## Что сокращено и сохранено", "",
        "Повторы одних полномочий, длинные серии однотипных бытовых примеров, дублирующие описания взаимодействия и второстепенные организационные детали объединены или удалены. Сохранены нормативные основания и ссылки, юридически значимые различия, составы и условия ответственности, подведомственность, сроки и процедуры, права и гарантии, а также важные тезисы, отмеченные в ответах как основанные на учебной литературе. Отдельных конечных списков использованной литературы/источников в этой партии не обнаружено, поэтому библиографические списки не удалялись.",
        "", "## Решения по каждому ответу", "",
    ]
    for q in ORDER:
        report.append(f"- **Q{q}.** {DECISIONS[q]}")
    report += [
        "", "## Техническая проверка", "",
        "Сохранены формат DOCX, 149 заголовков вопросов и исходный порядок. Изменены только тела Q106–120; остальные ответы текстово сверены с предредакционной версией. Проверены соответствие замены утверждённому тексту, ZIP CRC, XML и relationships. Абзацы стиля `21` в целевых ответах перестроены по новой структуре; вне целевых вопросов их последовательности не изменены.",
        f"Абзацы стиля `21`: всего {style_before_total} → {style_after_total}; в Q106–120 {style_before_target} → {style_after_target}.",
        f"SHA-256 рабочего DOCX после проверки: `{sha_temp}`.",
    ]

    next_batch = list(range(121, 136))
    progress = [
        "# Прогресс редакторского прохода Q106–120", "",
        "Первый проход по ответам Q106–120 завершён. До правки все целевые блоки поблочно совпали с `source_from_main.docx`; решения и объёмы зафиксированы в `data/working/revision/removed_review_batch8.md`.", "",
        "- Порядок обработки: **" + ", ".join(map(str, ORDER)) + "**.",
        f"- Объём по 149 ответам до партии: {fmt(before_count)} слов.",
        f"- В партии: {fmt(batch_before)} → {fmt(batch_after)} слов; удалено {fmt(batch_before-batch_after)}.",
        f"- Объём по 149 ответам после партии: {fmt(after_count)} слов; совокупно от исходных {fmt(INITIAL_WORDS)} удалено {fmt(cumulative_after)} ({cumulative_after/INITIAL_WORDS*100:.1f}%).",
        f"- При темпе 100 слов/мин чтение занимает около {reading_after:,.0f} минут / {reading_after/60:.1f} часа; до ориентира {fmt(TARGET_WORDS)} остаётся удалить {fmt(after_count-TARGET_WORDS)} слов.",
        f"- Абзацы стиля `21`: {style_before_total} → {style_after_total} всего; в целевой партии {style_before_target} → {style_after_target}.",
        "- Отдельные конечные списки использованной литературы/источников в этой партии не обнаружены; содержательные литературные тезисы сохранены.",
        "- Архивные части источника отсутствуют; первичные правовые акты независимо не сверялись.",
        "- Следующий первый проход: Q121–135; порядок обработки будет определён после сверки ответов с исходником. После Q1–149 запланирован углублённый повторный проход.",
        "",
        f"SHA-256 рабочего DOCX: `{sha_temp}`.",
    ]

    # Only after all validations succeed, replace the working file and write audit files.
    temp.replace(DOCX)
    REPORT.write_text("\n".join(report) + "\n", encoding="utf-8")
    PROGRESS.write_text("\n".join(progress) + "\n", encoding="utf-8")
    print(f"Q106-120: {fmt(batch_before)} -> {fmt(batch_after)} words; removed {fmt(batch_before-batch_after)} ({(batch_before-batch_after)/batch_before*100:.1f}%).")
    print(f"All 149 answers: {fmt(before_count)} -> {fmt(after_count)}; cumulative removed {fmt(cumulative_after)}.")
    print(f"Style 21: {style_before_total} -> {style_after_total}; target {style_before_target} -> {style_after_target}.")
    print(f"SHA-256: {sha_temp}")


if __name__ == "__main__":
    main()

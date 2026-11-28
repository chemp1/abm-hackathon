"""Проверка цитат и ссылок в документе, который написал ИИ (или юрист).

  python citecheck.py <документ.md|.docx|.txt> <папка или файл с исходными текстами> [--out отчёт.md]

1. Цитаты в «ёлочках» и "кавычках" длиной от 3 слов ищутся в исходных текстах:
   ДОСЛОВНО — найдена (регистр, пробелы и ё/е не важны); БЛИЗКО — похожий фрагмент (≥78%: другой падеж, пропущенное слово),
   цитату надо поправить по оригиналу; НЕ НАЙДЕНА — выдумана или из другого источника.
2. Ссылки на нормы, постановления Пленумов, КС, номера дел собираются в список
   для сверки с первоисточником (поиск делает Claude — скрипт только извлекает).
Исходные тексты: .md/.txt/.docx/.pdf; по умолчанию берутся обезличенные materials/*.md.
"""
import os, re, sys, glob, argparse
from difflib import SequenceMatcher

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def read_any(p):
    ext = os.path.splitext(p)[1].lower()
    if ext == ".docx":
        import docx
        d = docx.Document(p)
        parts = [x.text for x in d.paragraphs]
        for t in d.tables:
            for r in t.rows:
                parts += [c.text for c in r.cells]
        return "\n".join(parts)
    if ext == ".pdf":
        import pymupdf
        return "\n".join(pg.get_text() for pg in pymupdf.open(p))
    return open(p, encoding="utf-8", errors="replace").read()


def norm(s):
    s = s.lower().replace("ё", "е").replace("\xa0", " ").replace("\xad", "")
    s = re.sub(r"[«»\"“”„'`’]", "", s)
    s = re.sub(r"[^\w\s%№.,:;()/-]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


QUOTE = re.compile(r"«([^«»]{12,600})»|\"([^\"\n]{12,600})\"|“([^”]{12,600})”")
REFS = [
    # «ст. 708 ГК», «п. 5 ст. 28 ЗоЗПП», а также перечни «ст. 443, 452 ГК РФ», «ст. ст. 389.15–389.16 УПК»
    ("норма", r"(?:ч\.\s*\d+(?:\.\d+)?\s*)?(?:пп?\.\s*\d+(?:\.\d+)?\s*)?(?:ч\.\s*\d+\s*)?ст(?:\.\s*ст)?(?:\.|атья|атьи|атьей|атье|атьями)\s*\d+(?:\.\d+)*"
              r"(?:\s*(?:,|и|–|-)\s*\d+(?:\.\d+)*)*(?:\s*(?:ч\.|п\.)\s*\d+)*\s*"
              r"(?:ГК|ГПК|АПК|КАС|УПК|УК|ТК|НК|КоАП|СК|ЖК|ЗК|БК|ЛК|ВК|ЗоЗПП|Закона о защите прав потребителей)\s*(?:РФ)?"),
    ("закон", r"(?:пп?\.\s*\d+\s*)?ст(?:\.|атья|атьи)\s*\d+(?:\.\d+)?\s+(?:Федерального\s+)?[Зз]акона\s+(?:РФ\s+)?(?:«[^»]{3,80}»|о\s+[а-яё ]{5,60}[а-яё])"),
    ("закон", r"(?:Федеральн\w+ закон\w*|ФЗ)\s*(?:от\s*\d{2}\.\d{2}\.\d{4}\s*)?№\s*\d+-ФЗ|№\s*\d+-ФЗ|\b\d{1,4}-ФЗ\b"),
    # «Пленума ВС РФ от 28.06.2012 № 17», «ПП ВС № 17», «ППВС № 55»
    ("Пленум", r"(?:постановлени\w+\s+)?Пленума?\s+(?:Верховного\s+Суда|ВС|ВАС)[^;\n]{0,50}?№\s*\d+(?:\s*от\s*\d{2}\.\d{2}\.\d{4})?"
               r"|ПП\s?ВС\s*(?:РФ\s*)?(?:от\s*\d{2}\.\d{2}\.\d{4}\s*)?№\s*\d+"),
    ("КС", r"(?:постановлени\w+|определени\w+)\s+(?:Конституционного\s+Суда|КС)\s*(?:РФ)?[^;\n]{0,40}?№\s*\d+-[ПО]\w*"),
    # А40-12345/2025, № 2-1234/2025, 5-КГ22-120-К2, 18-УД23-7
    ("дело", r"\b[АA]\d{2}-\d+/\d{2,4}\b|\bдел[оау]?\s*№\s*[\d\-]+[\w/\-]*\d|\b\d{1,2}-\d{2,6}/\d{4}\b"
             r"|\b\d{1,3}-[А-Я]{2,4}\d{2}-\d+(?:-[А-Я]\d{1,2})?\b"),
    ("обзор", r"Обзор\w*\s+судебной\s+практики[^.;\n]{0,80}?\d{4}"),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("doc")
    ap.add_argument("sources")
    ap.add_argument("--out")
    a = ap.parse_args()

    doc = read_any(a.doc)
    if os.path.isdir(a.sources):
        anon = os.path.join(a.sources, "_anonim")
        pat = os.path.join(anon, "*.anon.md") if os.path.isdir(anon) else os.path.join(a.sources, "*")
        files = [f for f in glob.glob(pat) if os.path.splitext(f)[1].lower() in {".md", ".txt", ".docx", ".pdf"}
                 and os.path.basename(f) != "00_index.md"]
        # папка дела сервиса бюро: рядом с каждым NN_….md лежит очищенный .pdf/.docx — текст берётся из .md
        stems_md = {os.path.splitext(f)[0] for f in files if f.endswith(".md")}
        files = [f for f in files if f.endswith((".md", ".txt")) or os.path.splitext(f)[0] not in stems_md]
    else:
        files = [a.sources]
    # инструкция дела — тоже источник (устные договорённости, позиция доверителя)
    case = os.path.join(os.path.dirname(os.path.abspath(a.sources.rstrip("/\\"))), "CASE.md")
    if os.path.isdir(a.sources) and os.path.exists(case):
        files.append(case)
    corpus = {os.path.basename(f): norm(read_any(f)) for f in files}
    if not corpus:
        raise SystemExit("Нет исходных текстов для сверки")

    rows, stat = [], {"ДОСЛОВНО": 0, "БЛИЗКО": 0, "НЕ НАЙДЕНА": 0}
    seen = set()
    for m in QUOTE.finditer(doc):
        q = next(g for g in m.groups() if g)
        nq = norm(q)
        if len(nq.split()) < 3 or nq in seen:
            continue
        seen.add(nq)
        status, where, best = "НЕ НАЙДЕНА", "", ""
        for name, txt in corpus.items():
            if nq in txt:
                status, where = "ДОСЛОВНО", name
                break
        if status != "ДОСЛОВНО":
            score, bname, bfrag = 0.0, "", ""
            L = len(nq)
            # опорные слова ищем по основе (без окончания), окно выравниваем по их месту в цитате
            words = [(mm.start(), mm.group(0)) for mm in re.finditer(r"\w+", nq)]
            anchors = sorted((w for w in words if len(w[1]) > 4), key=lambda w: -len(w[1]))[:4] or words[:2]
            for name, txt in corpus.items():
                starts = set()
                for pos, w in anchors:
                    stem = w[:max(4, len(w) - 3)]
                    starts |= {mm.start() - pos for mm in re.finditer(re.escape(stem), txt)}
                for s in sorted(starts)[:600]:
                    for shift in (-8, 0, 8):
                        a0 = max(0, s + shift)
                        frag = txt[a0: a0 + L + 10]
                        r = SequenceMatcher(None, nq, frag[:L + 4]).ratio()
                        if r > score:
                            score, bname, bfrag = r, name, frag
            if score >= 0.78:
                status, where, best = "БЛИЗКО", f"{bname} ({score:.0%})", bfrag
        stat[status] += 1
        rows.append((status, q, where, best))

    refs = []
    for kind, pat in REFS:
        for m in re.finditer(pat, doc, flags=re.I):
            r = re.sub(r"\s+", " ", m.group(0)).strip()
            if (kind, r.lower()) not in {(k, x.lower()) for k, x in refs}:
                refs.append((kind, r))
    in_corpus = lambda r: any(norm(r) in t for t in corpus.values())

    out = [f"# Сверка цитат и ссылок: {os.path.basename(a.doc)}\n",
           f"Источники: {', '.join(corpus)}\n",
           f"Цитат: {sum(stat.values())} — дословно {stat['ДОСЛОВНО']}, близко {stat['БЛИЗКО']}, "
           f"**не найдено {stat['НЕ НАЙДЕНА']}**.\n",
           "## Цитаты\n", "| Статус | Цитата | Где найдена | Как в оригинале |", "|---|---|---|---|"]
    order = {"НЕ НАЙДЕНА": 0, "БЛИЗКО": 1, "ДОСЛОВНО": 2}
    for st, q, where, best in sorted(rows, key=lambda r: order[r[0]]):
        out.append(f"| {st} | {q[:160].replace('|', '/')} | {where} | {best[:160].replace('|', '/')} |")
    out += ["\n## Ссылки для сверки с первоисточником\n",
            "Статус проставляет Claude после поиска: ПОДТВЕРЖДЕНО (URL) / НЕ ТА РЕДАКЦИЯ / НЕ НАЙДЕНО. "
            "«Есть в материалах» — ссылка встречается в документах дела (значит, взята оттуда, а не придумана).\n",
            "| Тип | Ссылка | Есть в материалах | Статус |", "|---|---|---|---|"]
    for kind, r in refs:
        out.append(f"| {kind} | {r} | {'да' if in_corpus(r) else 'нет'} | |")
    report = "\n".join(out) + "\n"
    dst = a.out or os.path.splitext(a.doc)[0] + ".sverka.md"
    open(dst, "w", encoding="utf-8").write(report)
    print(f"✓ цитат {sum(stat.values())}: дословно {stat['ДОСЛОВНО']}, близко {stat['БЛИЗКО']}, не найдено {stat['НЕ НАЙДЕНА']}; "
          f"ссылок на нормы и практику: {len(refs)} → {os.path.basename(dst)}")
    sys.exit(2 if stat["НЕ НАЙДЕНА"] else 0)


if __name__ == "__main__":
    main()

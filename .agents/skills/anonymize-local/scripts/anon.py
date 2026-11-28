#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Локальное обезличивание .txt / .docx. Текст НЕ уходит ни в какую модель.

Запуск (Windows):
  py scripts\\anon.py --input "data\\work\\договор.docx" --parties "data\\work\\стороны.txt" --out out

Список сторон (по строке на человека, кодировка UTF-8):
  Иванов Иван Иванович = Истец
  Петрова Мария Сергеевна = Свидетель
  ООО «Ромашка» = Ответчик        (для организаций - точное совпадение, без падежей)

Создаёт:
  out\\<имя>_обезличено.<расширение>      очищенная копия
  out\\_ключ_замен\\<имя>_ключ.csv         таблица «метка;значение» - ТОЛЬКО локально, не открывать моделью
  out\\<имя>_отчёт.txt                    только счётчики, без значений
"""
import argparse, collections, csv, os, re, sys, zipfile

ENDS = r"(?:ого|ему|ому|ыми|ами|ями|ою|ею|ом|ем|ём|ым|им|ой|ей|ую|юю|ая|яя|ие|ые|ий|ый|й|ь|я|а|у|ю|е|ы|и)?"
WB_L, WB_R = r"(?<![А-Яа-яЁё])", r"(?![А-Яа-яЁё])"

# (тип, regex, группа со значением, флаги). Порядок важен: длинные и контекстные сначала.
PATTERNS = [
    ("СЧЁТ", r"(?<!\d)\d{20}(?!\d)", 0),
    ("КАРТА", r"(?<!\d)\d{4}[ -]\d{4}[ -]\d{4}[ -]\d{4}(?!\d)", 0),
    ("СНИЛС", r"(?<!\d)\d{3}-\d{3}-\d{3}[ -]\d{2}(?!\d)", 0),
    ("ПАСПОРТ", r"(?i:серия)\s*\d{2}\s?\d{2}\s*(?:№|N|номер)?\s*\d{6}", 0),
    ("ПАСПОРТ", r"(?<!\d)\d{4}\s\d{6}(?!\d)", 0),
    ("ОГРН", r"(?i:ОГРН(?:ИП)?)\s*:?\s*№?\s*(\d{15}|\d{13})(?!\d)", 1),
    ("ИНН", r"(?i:ИНН)\s*:?\s*№?\s*(\d{12}|\d{10})(?!\d)", 1),
    ("КПП", r"(?i:КПП)\s*:?\s*(\d{9})(?!\d)", 1),
    ("БИК", r"(?i:БИК)\s*:?\s*(\d{9})(?!\d)", 1),
    ("EMAIL", r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", 0),
    ("ТЕЛЕФОН", r"(?<!\d)(?:\+7|8)[\s(-]*\d{3}[\s)-]*\d{3}[\s-]*\d{2}[\s-]*\d{2}(?!\d)", 0),
    ("ДЕЛО", r"(?<![\w-])(?:[АA]\d{2}|\d{1,2})-\d{1,6}/\d{2,4}(?:\s*~\s*[МM]-\d+/\d{2,4})?(?![\w/])", 0),
]
COMPILED = [(t, re.compile(p), g) for t, p, g in PATTERNS]


def read_text(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            pass
    sys.exit("Не удалось определить кодировку .txt. Сохраните файл как UTF-8.")


def stem2(w):
    # снимаем одну последнюю гласную/й/ь: Мария -> Мари, Сергей -> Серге, Ольга -> Ольг, Иванов -> Иванов
    return re.sub(r"[аяьйыи]$", "", w) if len(w) > 3 else w


def word_re(w):
    return re.escape(stem2(w)) + ENDS


def person_patterns(fio):
    """Список (regex, вид) от самых длинных форм к коротким."""
    w = fio.split()
    out = []
    if len(w) >= 3:
        s, n, p = w[0], w[1], w[2]
        out.append((rf"{WB_L}{word_re(s)}\s+{word_re(n)}\s+{word_re(p)}{WB_R}", "ФИО"))
        out.append((rf"{WB_L}{word_re(s)}\s+{n[0]}\.\s?{p[0]}\.", "Фамилия И.О."))
        out.append((rf"{WB_L}{n[0]}\.\s?{p[0]}\.\s*{word_re(s)}{WB_R}", "И.О. Фамилия"))
        out.append((rf"{WB_L}{word_re(n)}\s+{word_re(p)}{WB_R}", "Имя Отчество"))
        out.append((rf"{WB_L}{word_re(s)}\s+{word_re(n)}{WB_R}", "Фамилия Имя"))
        out.append((rf"{WB_L}{word_re(s)}{WB_R}", "Фамилия"))
    elif len(w) == 2:
        out.append((rf"{WB_L}{word_re(w[0])}\s+{word_re(w[1])}{WB_R}", "ФИО"))
        out.append((rf"{WB_L}{word_re(w[0])}{WB_R}", "Фамилия"))
    return [(re.compile(p, re.I), k) for p, k in out]


def load_parties(path):
    res = []
    text, _ = read_text(path)
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        sep = "=" if "=" in line else (";" if ";" in line else None)
        if not sep:
            sys.exit("Строка списка сторон без «=»: нужно «ФИО = Роль».")
        name, role = [x.strip() for x in line.split(sep, 1)]
        res.append((name, role))
    return res


class Anonymizer:
    def __init__(self, parties):
        self.map = {}                      # (тип, нормализованное значение) -> метка
        self.key = []                      # (метка, значение, тип)
        self.counts = collections.Counter()
        self.role_n = collections.Counter()
        self.type_n = collections.Counter()
        self.persons = []                  # (patterns, marker)
        self.orgs = []                     # (regex, marker)
        for name, role in parties:
            r = re.sub(r"\W+", "_", role.upper()).strip("_") or "СТОРОНА"
            self.role_n[r] += 1
            marker = "[%s]" % r if self.role_n[r] == 1 else "[%s_%d]" % (r, self.role_n[r])
            self.key.append((marker, name, "сторона"))
            if re.search(r"[«»\"]|ООО|АО|ПАО|ИП|ОАО|ЗАО", name):
                self.orgs.append((re.compile(re.escape(name), re.I), marker))
            else:
                self.persons.append((person_patterns(name), marker))

    def marker(self, typ, value):
        k = (typ, re.sub(r"\s+", "", value).lower())
        if k not in self.map:
            self.type_n[typ] += 1
            self.map[k] = "[%s_%d]" % (typ, self.type_n[typ])
            self.key.append((self.map[k], value, typ))
        return self.map[k]

    def text(self, s):
        for rx, m in self.orgs:
            s, n = rx.subn(m, s)
            self.counts[("сторона", m)] += n
        for pats, m in self.persons:
            for rx, kind in pats:
                s, n = rx.subn(m, s)
                self.counts[("сторона", m)] += n
        for typ, rx, g in COMPILED:
            def rep(mo, typ=typ, g=g):
                self.counts[(typ, "")] += 1
                val = mo.group(g)
                if g == 0:
                    return self.marker(typ, val)
                return mo.group(0).replace(val, self.marker(typ, val))
            s = rx.sub(rep, s)
        return s


def leftovers(s):
    """Только счётчики подозрительного, без значений."""
    names = len(re.findall(r"(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+(?:ович|евич|ич|овна|евна|ична|инична)(?![а-яё])", s))
    digits = len(re.findall(r"(?<![\d\[])\d{8,}(?![\d\]])", s))
    addr = len(re.findall(r"(?i)\b(?:г\.|ул\.|улица|пр-т|проспект|д\.|кв\.)\s*[А-ЯЁA-Z0-9]", s))
    return names, digits, addr


def do_txt(a, src, dst):
    text, enc = read_text(src)
    new = a.text(text)
    with open(dst, "w", encoding="utf-8", newline="") as f:
        f.write(new)
    return new, {}


def iter_paragraphs(doc):
    def from_container(c):
        for p in c.paragraphs:
            yield p
        for t in getattr(c, "tables", []):
            for row in t.rows:
                for cell in row.cells:
                    yield from from_container(cell)
    yield from from_container(doc)
    for sec in doc.sections:
        for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            yield from from_container(part)


def do_docx(a, src, dst):
    try:
        import docx
    except ImportError:
        sys.exit("Для .docx нужна библиотека python-docx: py -m pip install --user python-docx")
    doc = docx.Document(src)
    seen, parts = set(), []
    for p in iter_paragraphs(doc):
        if id(p._p) in seen:
            continue
        seen.add(id(p._p))
        old = p.text
        if not old.strip():
            continue
        new = a.text(old)
        if new != old and p.runs:           # форматирование берём у первого фрагмента абзаца
            p.runs[0].text = new
            for r in p.runs[1:]:
                r.text = ""
        parts.append(new)
    cp = doc.core_properties                 # метаданные: автор, организация, комментарии
    for f in ("author", "last_modified_by", "title", "subject", "keywords", "comments", "category"):
        setattr(cp, f, "")
    doc.save(dst)
    notes = {}
    with zipfile.ZipFile(src) as z:
        for part, label in (("word/footnotes.xml", "сноски"), ("word/endnotes.xml", "концевые сноски"),
                            ("word/comments.xml", "комментарии")):
            if part in z.namelist():
                notes[label] = True
        if any(n.startswith("word/media/") for n in z.namelist()):
            notes["картинки внутри документа"] = True
        if b"<w:txbxContent" in z.read("word/document.xml"):
            notes["текстовые рамки"] = True
        if b"<w:ins " in z.read("word/document.xml") or b"<w:del " in z.read("word/document.xml"):
            notes["правки в режиме рецензирования"] = True
    return "\n".join(parts), notes


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", required=True)
    ap.add_argument("--parties")
    ap.add_argument("--out", default="out")
    ar = ap.parse_args()
    ext = os.path.splitext(ar.input)[1].lower()
    if ext not in (".txt", ".docx"):
        sys.exit("Поддерживаются .txt и .docx. PDF и сканы - отдельным локальным шагом (OCR), не здесь.")
    base = os.path.splitext(os.path.basename(ar.input))[0]
    os.makedirs(os.path.join(ar.out, "_ключ_замен"), exist_ok=True)
    dst = os.path.join(ar.out, base + "_обезличено" + ext)
    a = Anonymizer(load_parties(ar.parties) if ar.parties else [])
    new, notes = (do_txt if ext == ".txt" else do_docx)(a, ar.input, dst)

    keyp = os.path.join(ar.out, "_ключ_замен", base + "_ключ.csv")
    with open(keyp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["метка", "значение", "тип"])
        w.writerows(a.key)
    names, digits, addr = leftovers(new)
    lines = ["ОТЧЁТ ОБЕЗЛИЧИВАНИЯ (только счётчики; значений здесь нет)", "Файл: " + os.path.basename(ar.input), ""]
    lines.append("Замены по типам:")
    by_type = collections.Counter()
    for (t, m), n in a.counts.items():
        by_type[t] += n
    for t, n in sorted(by_type.items()):
        if t != "сторона":
            lines.append("  %-9s %d" % (t, n))
    lines.append("Замены сторон по меткам:")
    for (t, m), n in sorted(a.counts.items()):
        if t == "сторона":
            lines.append("  %-16s %d%s" % (m, n, "   <- 0: этой стороны в тексте не найдено" if n == 0 else ""))
    for m, _, t in a.key:
        if t == "сторона" and ("сторона", m) not in a.counts:
            lines.append("  %-16s 0   <- 0: этой стороны в тексте не найдено" % m)
    lines += ["", "Проверить вручную (счётчики подозрительного в очищенном тексте):",
              "  похоже на ФИО с отчеством, не из списка сторон: %d" % names,
              "  длинные числа (8+ цифр) без метки:              %d" % digits,
              "  фрагменты, похожие на адрес:                    %d" % addr]
    if notes:
        lines.append("В файле есть части, которые скрипт не чистит: " + ", ".join(sorted(notes)) + ".")
    lines += ["", "Скрипт не заменяет: адреса, даты, суммы, названия организаций вне списка сторон, имена без фамилии.",
              "Перед отправкой куда-либо юрист просматривает очищенную копию глазами."]
    rp = os.path.join(ar.out, base + "_отчёт.txt")
    open(rp, "w", encoding="utf-8").write("\n".join(lines) + "\n")
    print("\n".join(lines))
    print("\nГотово:\n  копия: %s\n  отчёт: %s\n  ключ (не показывать ИИ): %s" % (dst, rp, keyp))


if __name__ == "__main__":
    main()

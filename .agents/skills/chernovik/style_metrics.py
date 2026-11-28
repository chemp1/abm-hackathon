"""Количественные метрики стиля по корпусу своих документов — для карточки стиля.

  python style_metrics.py <папка с 5–8 документами .docx/.txt/.md> [--out metrics.md]

Считает кодом то, что модель без кода только «оценивает на глаз»: длину предложений и
абзацев, долю пассива и возвратных форм, категоричные и осторожные маркеры, формат ссылок на
нормы и листы дела, частые леммы, повторяющиеся «фирменные формулы» (n-граммы из ≥2 документов),
типовые заголовки. Лучше давать обезличенные образцы (материалы из папки дела).
"""
import os, re, sys, glob, argparse, statistics, warnings
from collections import Counter

warnings.filterwarnings("ignore")
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

STOP = set("""и в во не что он на я с со как а то все она так его но да ты к у же вы за бы по только ее мне было вот от меня еще
нет о из ему теперь когда даже ну вдруг ли если уже или ни быть был него до вас нибудь опять уж вам ведь там потом себя ничего
ей может они тут где есть надо ней для мы тебя их чем была сам чтоб без будто чего раз тоже себе под будет ж тогда кто этот
того потому этого какой совсем ним здесь этом один почти мой тем чтобы нее сейчас были куда зачем всех никогда можно при
наконец два об другой хоть после над больше тот через эти нас про всего них какая много разве три эту моя впрочем хорошо
свою этой перед иногда лучше чуть том нельзя такой им более всегда конечно всю между это также который которая которые
которого которой котором данный данного данной указанный указанного также является являются""".split())
CATEG = r"\b(очевидно|бесспорно|безусловно|явно|несомненно|неопровержимо|однозначно|заведомо|грубо|полностью опровергается)\w*"
HEDGE = r"\b(полагаем|полагает|представляется|по мнению|вероятно|возможно|может свидетельствовать|не исключ\w+|по-видимому)\b"
PASSIVE = r"\b(был[аио]?|были|будет|будут)\s+[а-яё]+(?:ан|ен|ён|ят|ит|ут|от)[аоыйяе]?\b|\b[а-яё]+(?:ан|ен|ён|т)[аоы]?\s+(?:судом|следователем|экспертом|истцом|ответчиком)\b"
REFL = r"\b[а-яё]{4,}(?:ся|сь)\b"
CITE = {
    "«ст. N ГК РФ» (сокращённо)": r"\bст\.\s*\d+(?:\.\d+)?\s*(?:ч\.\s*\d+\s*)?[А-Я]{2,4}\s*РФ",
    "«статья N … кодекса» (полностью)": r"\bстать[ьяиюей]+\s+\d+(?:\.\d+)?[^.\n]{0,40}кодекса",
    "«ч. N ст. M» (часть перед статьёй)": r"\bч\.\s*\d+\s*ст\.\s*\d+",
    "«(т. N, л.д. M)»": r"\(?\s*т\.\s*\d+\s*,?\s*л\.\s*д\.\s*\d+",
    "«л.д. M» без тома": r"(?<!т\.\s\d,\s)\bл\.\s*д\.\s*\d+",
    "Пленум": r"\bПленум\w*",
    "номера дел «№ …/…»": r"№\s*[\dА-Я][\w\-]*/\d{2,4}",
}


def read_any(p):
    if p.lower().endswith(".docx"):
        import docx
        return "\n".join(x.text for x in docx.Document(p).paragraphs)
    return open(p, encoding="utf-8", errors="replace").read()


def sentences(t):
    t = re.sub(r"\b(ст|ч|п|пп|г|гг|т|л\.д|им|руб|коп|см|др|т\.е|т\.к|и т\.д|РФ)\.", lambda m: m.group(0).replace(".", "§"), t)
    return [s.replace("§", ".").strip() for s in re.split(r"(?<=[.!?…])\s+(?=[А-ЯЁ«\d])", t) if len(s.split()) >= 3]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("--out")
    a = ap.parse_args()
    files = sorted(f for f in glob.glob(os.path.join(a.folder, "*"))
                   if os.path.splitext(f)[1].lower() in {".docx", ".txt", ".md"} and not os.path.basename(f).startswith("~$"))
    if len(files) < 2:
        raise SystemExit("Нужно хотя бы 2 документа (лучше 5–8 одного типа и процесса).")
    from natasha import MorphVocab
    mv = MorphVocab()
    docs = {os.path.basename(f): read_any(f) for f in files}

    sl_all, par_all, words_total = [], [], 0
    lemma_c, cat_n, hedge_n, pas_n, refl_n = Counter(), 0, 0, 0, 0
    cite_c = Counter()
    heads = Counter()
    ngram_docs = Counter()
    per_doc = []
    for name, t in docs.items():
        sents = sentences(t)
        sl = [len(s.split()) for s in sents]
        pars = [len(p.split()) for p in t.split("\n") if len(p.split()) >= 5]
        words = re.findall(r"[а-яёА-ЯЁ]+", t)
        words_total += len(words)
        sl_all += sl
        par_all += pars
        low = t.lower()
        cat_n += len(re.findall(CATEG, low))
        hedge_n += len(re.findall(HEDGE, low))
        pas_n += len(re.findall(PASSIVE, low))
        refl_n += len(re.findall(REFL, low))
        for k, pat in CITE.items():
            cite_c[k] += len(re.findall(pat, t))
        for line in t.split("\n"):
            ls = line.strip()
            if 2 <= len(ls.split()) <= 8 and (ls.isupper() or re.match(r"^(\d+\.|[IVX]+\.)\s+[А-ЯЁ]", ls)):
                heads[re.sub(r"^(\d+\.|[IVX]+\.)\s*", "", ls).lower()] += 1
        for w in words:
            wl = w.lower()
            if wl not in STOP and len(wl) > 2:
                ps = mv.parse(wl)
                lemma_c[ps[0].normal_form if ps else wl] += 1
        toks = [w.lower() for w in words]
        seen = set()
        for n in (4, 5, 6):
            for i in range(len(toks) - n + 1):
                g = " ".join(toks[i:i + n])
                if sum(w in STOP for w in toks[i:i + n]) <= n // 2 and g not in seen:
                    seen.add(g)
                    ngram_docs[g] += 1
        per_doc.append((name, len(words), len(sents), round(statistics.mean(sl), 1) if sl else 0))

    per_k = lambda x: round(x * 1000 / max(words_total, 1), 1)
    formulas = [(g, c) for g, c in ngram_docs.most_common(400) if c >= 2]
    # убираем вложенные n-граммы
    kept = []
    for g, c in formulas:
        if not any(g in k and g != k for k, _ in kept):
            kept.append((g, c))
    out = ["# Метрики стиля (посчитано кодом)\n",
           f"Корпус: {len(docs)} док., {words_total} слов. Файлы: " + ", ".join(docs) + "\n",
           "## Синтаксис", "| Метрика | Значение |", "|---|---|",
           f"| Средняя длина предложения, слов | {statistics.mean(sl_all):.1f} |",
           f"| Медиана / 90-й перцентиль | {statistics.median(sl_all):.0f} / {sorted(sl_all)[int(len(sl_all) * .9) - 1]} |",
           f"| Доля длинных предложений (>40 слов) | {sum(x > 40 for x in sl_all) / len(sl_all):.0%} |",
           f"| Средняя длина абзаца, слов | {statistics.mean(par_all):.0f} |" if par_all else "| Абзацы | — |",
           f"| Пассивные конструкции на 1000 слов | {per_k(pas_n)} |",
           f"| Возвратные формы (-ся/-сь) на 1000 слов | {per_k(refl_n)} |",
           "\n## Тон", "| Маркер | на 1000 слов |", "|---|---|",
           f"| Категоричные («очевидно», «бесспорно», «явно»…) | {per_k(cat_n)} |",
           f"| Осторожные («полагаем», «представляется»…) | {per_k(hedge_n)} |",
           "\n## Ссылки", "| Формат | Сколько раз |", "|---|---|"]
    out += [f"| {k} | {v} |" for k, v in cite_c.most_common()]
    out += ["\n## Частые леммы (на 1000 слов)", ", ".join(f"{w} {per_k(c)}" for w, c in lemma_c.most_common(25))]
    out += ["\n## Повторяющиеся формулы (есть в ≥2 документах)"] + [f"- «{g}» — в {c} док." for g, c in kept[:25]]
    out += ["\n## Типовые заголовки"] + [f"- {h} ({c})" for h, c in heads.most_common(15) if c >= 2]
    out += ["\n## По документам", "| Файл | Слов | Предложений | Ср. длина предл. |", "|---|---|---|---|"]
    out += [f"| {n} | {w} | {s} | {m} |" for n, w, s, m in per_doc]
    dst = a.out or os.path.join(a.folder, "style_metrics.md")
    open(dst, "w", encoding="utf-8").write("\n".join(out) + "\n")
    print(f"✓ метрики по {len(docs)} док. → {dst}")


if __name__ == "__main__":
    main()

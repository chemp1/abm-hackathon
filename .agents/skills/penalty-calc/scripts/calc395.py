#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Расчёт процентов по ст. 395 ГК РФ / неустойки по ставке: таблица по периодам смены ставки.

Только стандартная библиотека. Запуск (Windows): py scripts\\calc395.py ...

Ставки:
  --rates файл.csv   колонки: дата_с;ставка_%  (разделитель ; или ,  десятичная , или .)
                     ставка действует с указанной даты до следующей строки
  --fetch-cbr        загрузить ключевую ставку с cbr.ru (нужен интернет); при неудаче скрипт
                     честно скажет и остановится - ставки тогда вводит человек
  --fixed 0.1        вместо ключевой: фиксированная ставка в % (за ГОД) для всего периода
  --daily 0.1        вместо ключевой: процент ЗА ДЕНЬ (договорная неустойка 0,1% в день), база 1 день

Период: --from и --to ВКЛЮЧИТЕЛЬНО, формат ДД.ММ.ГГГГ. Сумма: --sum 100000.
Знаменатель года: 365 или 366 по каждому дню (високосный год считается отдельно).
Необязательно: --out out\\расчёт.csv  сохранить таблицу.
"""
import argparse, csv, datetime as dt, re, sys, urllib.request

CBR_URL = "https://www.cbr.ru/hd_base/KeyRate/?UniDbQuery.Posted=True&UniDbQuery.From={f}&UniDbQuery.To={t}"


def pdate(s):
    return dt.datetime.strptime(s.strip(), "%d.%m.%Y").date()


def fdate(d):
    return d.strftime("%d.%m.%Y")


def pnum(s):
    return float(s.strip().replace(" ", "").replace(" ", "").replace(",", ".").replace("%", ""))


def read_rates(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        text = f.read()
    delim = ";" if ";" in text.splitlines()[0] else ","
    rows = []
    for r in csv.reader(text.splitlines(), delimiter=delim):
        if len(r) < 2:
            continue
        try:
            rows.append((pdate(r[0]), pnum(r[1])))
        except ValueError:
            continue  # шапка
    if not rows:
        raise ValueError("в файле ставок нет ни одной строки «дата;ставка»")
    return sorted(rows)


def fetch_cbr(d_from, d_to):
    url = CBR_URL.format(f=fdate(d_from - dt.timedelta(days=45)), t=fdate(d_to))
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    html = urllib.request.urlopen(req, timeout=20).read().decode("utf-8", "replace")
    pairs = re.findall(r"<td>(\d{2}\.\d{2}\.\d{4})</td>\s*<td>([\d.,]+)</td>", html)
    if not pairs:
        raise ValueError("на странице cbr.ru не нашлось таблицы ставок (сайт изменился или недоступен)")
    daily = sorted((pdate(a), pnum(b)) for a, b in pairs)
    out = []
    for d, r in daily:  # схлопываем повторы: оставляем только даты смены
        if not out or out[-1][1] != r:
            out.append((d, r))
    return out, url


def rate_on(rates, d):
    cur = None
    for s, r in rates:
        if s <= d:
            cur = r
        else:
            break
    return cur


def year_days(y):
    return 366 if (y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)) else 365


def segments(d_from, d_to, rates):
    """Сегменты с одинаковой ставкой и одним годом. Возвращает [(с, по, ставка, дней_в_году)]."""
    segs = []
    d = d_from
    while d <= d_to:
        r = rate_on(rates, d)
        if r is None:
            raise ValueError("нет ставки на дату %s: добавьте строку ставки, действующей на начало периода" % fdate(d))
        key = (r, d.year)
        if segs and segs[-1][2] == key:
            segs[-1][1] = d
        else:
            segs.append([d, d, key])
        d += dt.timedelta(days=1)
    return [(a, b, k[0], year_days(k[1])) for a, b, k in segs]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sum", required=True, dest="amount")
    ap.add_argument("--from", required=True, dest="d_from")
    ap.add_argument("--to", required=True, dest="d_to")
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--rates")
    g.add_argument("--fetch-cbr", action="store_true")
    g.add_argument("--fixed")
    g.add_argument("--daily")
    ap.add_argument("--out")
    a = ap.parse_args()

    amount, d1, d2 = pnum(a.amount), pdate(a.d_from), pdate(a.d_to)
    if d2 < d1:
        sys.exit("Дата конца раньше даты начала.")
    source = ""
    if a.daily:
        pct = pnum(a.daily)
        days = (d2 - d1).days + 1
        rows = [(d1, d2, pct, days, amount * pct / 100 * days)]
        total = rows[0][4]
        print("Договорная неустойка %s%% в день, %d дн." % (a.daily, days))
        print("Итого: %.2f" % total)
        source = "ставка из договора"
        if a.out:
            with open(a.out, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["с", "по", "% в день", "дней", "сумма"])
                w.writerow([fdate(d1), fdate(d2), pct, days, "%.2f" % total])
        return
    if a.fixed:
        rates = [(d1, pnum(a.fixed))]
        source = "фиксированная ставка %s%% годовых, введена пользователем" % a.fixed
    elif a.rates:
        rates = read_rates(a.rates)
        source = "файл ставок %s (введено пользователем)" % a.rates
    else:
        try:
            rates, url = fetch_cbr(d1, d2)
            source = "ключевая ставка ЦБ РФ, загружено %s: %s" % (dt.date.today().strftime("%d.%m.%Y"), url)
        except Exception as e:
            sys.exit("НЕ УДАЛОСЬ загрузить ставки с cbr.ru (%s). Расчёт не сделан. "
                     "Введите ставки вручную в файл CSV и запустите с --rates." % e)

    segs = segments(d1, d2, rates)
    print("%-10s %-10s %5s %7s %9s %12s" % ("с", "по", "дней", "ставка%", "дн. в году", "проценты"))
    total_exact, total_rows, table = 0.0, 0.0, []
    for s, e, r, yd in segs:
        n = (e - s).days + 1
        val = amount * r / 100 * n / yd
        total_exact += val
        total_rows += round(val, 2)
        table.append([fdate(s), fdate(e), n, r, yd, "%.2f" % round(val, 2)])
        print("%-10s %-10s %5d %7.2f %9d %12.2f" % (fdate(s), fdate(e), n, r, yd, val))
    print("-" * 58)
    print("Сумма долга: %.2f; период %s - %s включительно, %d дн." % (amount, fdate(d1), fdate(d2), (d2 - d1).days + 1))
    print("ИТОГО: %.2f" % round(total_exact, 2) + ("   (сумма строк по копейкам: %.2f)" % total_rows
          if abs(total_rows - round(total_exact, 2)) > 0.001 else ""))
    print("Источник ставок:", source)
    if a.out:
        with open(a.out, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["с", "по", "дней", "ставка %", "дней в году", "проценты"])
            w.writerows(table)
            w.writerow(["ИТОГО", "", "", "", "", "%.2f" % round(total_exact, 2)])
            w.writerow(["Источник ставок", source])


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Выписка бизнес-счёта из PDF (Danske Bank «PosOversigt») → ISTOCHNIKI/bank/vypiska_<с>_<по>.csv

Запуск:  python3 raschet/vypiska_pdf.py "путь/к/выписке.pdf"
Нужна библиотека pypdf. Если её нет, скрипт скажет, как поставить (python3 -m pip install --user pypdf).
Лучше всего — сразу выгрузить выписку из интернет-банка в CSV и положить в ISTOCHNIKI/bank: тогда этот скрипт не нужен.
"""
import csv
import datetime as dt
import os
import re
import sys

KOREN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STROKA = re.compile(r"^\s*(\d{2}\.\d{2}\.\d{4})\s+(.*?)\s+(-?[\d.]+,\d{2})\s+(-?[\d.]+,\d{2})\s*¨?\s*$")


def main():
    if len(sys.argv) < 2:
        sys.exit("Укажите PDF выписки: python3 raschet/vypiska_pdf.py выписка.pdf")
    try:
        import pypdf
    except ImportError:
        sys.exit("ОШИБКА: нет библиотеки pypdf. Поставьте: python3 -m pip install --user pypdf (Windows: py -3 -m pip install --user pypdf)")
    ops = []
    for stranica in pypdf.PdfReader(sys.argv[1]).pages:
        for l in (stranica.extract_text() or "").splitlines():
            m = STROKA.match(l)
            if m:
                ops.append(m.groups())
    if not ops:
        sys.exit("ОШИБКА: в PDF не нашлось ни одной операции (дата, текст, остаток, сумма). Выгрузите выписку в CSV из интернет-банка.")
    ops.reverse()                       # в PDF новые операции сверху; в файле — по порядку времени
    d = lambda s: dt.datetime.strptime(s, "%d.%m.%Y").date()
    imya = "vypiska_%s_%s.csv" % (d(ops[0][0]).isoformat(), d(ops[-1][0]).isoformat())
    papka = os.path.join(KOREN, "ISTOCHNIKI", "bank")
    os.makedirs(papka, exist_ok=True)
    with open(os.path.join(papka, imya), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Dato", "Tekst", "Beløb", "Saldo"])
        for data, tekst, saldo, summa in ops:
            w.writerow([data, tekst.strip(), summa, saldo])
    print("Записано %d операций: ISTOCHNIKI/bank/%s" % (len(ops), imya))
    print("OK")


if __name__ == "__main__":
    main()

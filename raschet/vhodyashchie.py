#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Разбор папки «Входящие»: узнаёт файл по содержимому, даёт ему стандартное имя и кладёт на место.

  Записи (программа записи клиентов, CSV или Excel) → ISTOCHNIKI/zapisi/zapisi_<дата выгрузки>.csv|xlsx
  Клиенты (контакты, CSV или Excel)                 → ISTOCHNIKI/zapisi/kontakty_<дата выгрузки>.csv|xlsx
     столбцы узнаются по nastrojki/zapisi.json (настраивает навык podklyuchit-zapisi)
  Прайс из программы записи (Admind)                → ISTOCHNIKI/prajs_<дата выгрузки>.csv
  Выписка банка (CSV)    → ISTOCHNIKI/bank/vypiska_<с>_<по>.csv
  Выписка банка (PDF)    → переводится в CSV (vypiska_pdf.py), сам PDF → ISTOCHNIKI/dokumenty/
  Документы (PDF, Excel…) → ISTOCHNIKI/dokumenty/<вид>_<дата>_<имя>.<расширение>
  Не понял               → Входящие/_непонятно/
  Такой файл уже есть    → Входящие/_дубли/

Запуск:  python3 raschet/vhodyashchie.py            (разобрать)
         python3 raschet/vhodyashchie.py --proba    (только показать, ничего не двигать)
Журнал: dannye/zhurnal-vhodyashchih.csv. Только стандартный Python (pypdf — по желанию, для PDF).
"""
import csv
import datetime as dt
import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile

KOREN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(KOREN, "raschet"))
import bank  # noqa: E402
import raschet  # noqa: E402
import zapisi  # noqa: E402

VHOD = os.path.join(KOREN, "Входящие")
ISTOCHNIKI = os.path.join(KOREN, "ISTOCHNIKI")
ZHURNAL = os.path.join(KOREN, "dannye", "zhurnal-vhodyashchih.csv")
PROPUSTIT = {"ЧТО-СЮДА-КЛАСТЬ.txt", "_непонятно", "_дубли"}

# вид документа: (ключ в имени, слова в тексте/имени, подпись)
DOKUMENTY = [
    ("arsrapport", ("årsrapport", "arsrapport", "annual report"), "годовой отчёт"),
    ("moms", ("momsangivelse", "salgsmoms", "købsmoms", "moms"), "декларация moms"),
    ("skattekonto", ("skattekonto",), "выписка налогового счёта"),
    ("lon", ("lønseddel", "lønsedler", "lønspecifikation", "lønoversigt", "danløn", "proløn", "løn"), "зарплаты"),
    ("nalog-kompanii", ("selvangivelse", "oplysningsskema", "selskabsskat"), "налоговая декларация компании"),
    ("arenda", ("lejekontrakt", "lejeaftale", "lejemål", "husleje"), "аренда"),
    ("strakhovka", ("forsikring", "police"), "страховка"),
    ("terminal", ("mobilepay", "sumup", "nets", "terminal", "flatpay", "zettle"), "отчёт терминала / MobilePay"),
    ("usloviya-masterov", ("provision", "procent", "мастер", "условия"), "условия мастеров"),
]


def heh(put):
    h = hashlib.sha256()
    with open(put, "rb") as f:
        for kusok in iter(lambda: f.read(1 << 16), b""):
            h.update(kusok)
    return h.hexdigest()


def uzhe_est(put, papka):
    """Такой же файл (байт в байт) уже лежит в папке назначения?"""
    if not os.path.isdir(papka):
        return None
    moj = heh(put)
    for kor, _, fajly in os.walk(papka):
        for f in fajly:
            p = os.path.join(kor, f)
            if os.path.getsize(p) == os.path.getsize(put) and heh(p) == moj:
                return p
    return None


def svobodnoe_imya(put):
    if not os.path.exists(put):
        return put
    osn, rassh = os.path.splitext(put)
    n = 2
    while os.path.exists("%s_%d%s" % (osn, n, rassh)):
        n += 1
    return "%s_%d%s" % (osn, n, rassh)


def chistoe(s):
    s = re.sub(r"[^\w\-]+", "-", s, flags=re.UNICODE).strip("-")
    return s[:40] or "fajl"


def uznat_zapisi(put):
    """Выгрузка программы записи (записи или контакты) по карте столбцов nastrojki/zapisi.json — или None."""
    try:
        k = zapisi.karta()
        vid, shapka, stroki, moment = zapisi.prochitat_vygruzku(put, k)
    except (Exception, SystemExit):
        return None
    if not vid:
        return None
    rassh = os.path.splitext(put)[1].lower()
    den = (moment or dt.datetime.fromtimestamp(os.path.getmtime(put))).date().isoformat()
    papka = os.path.join(ISTOCHNIKI, "zapisi")
    if vid == "zapisi":
        daty = [zapisi.razobrat_datu(zapisi.pole(z, k["zapisi"]["data"]), k["format_daty"]) for z in stroki]
        daty = [d for d in daty if d]
        period = "%s – %s" % (min(daty), max(daty)) if daty else "без дат"
        dop = "" if (k["zapisi"]["vremya"] or k["zapisi"]["dlit"]) else " (без времени и длительности — часы мастеров не посчитаются)"
        return ("записи клиентов" + dop, papka, "zapisi_%s%s" % (den, rassh), period, len(stroki))
    return ("клиенты (контакты)", papka, "kontakty_%s%s" % (den, rassh), "на %s" % den, len(stroki))


def uznat_csv(put):
    """Возвращает (вид, папка, имя, описание периода, строк) или None."""
    vygr = uznat_zapisi(put)
    if vygr:
        return vygr
    tekst = raschet.prochitat_tekst(put)
    pervye = tekst[:3000].lower()
    if "description" in pervye and "unitprice" in pervye:
        den = dt.datetime.fromtimestamp(os.path.getmtime(put)).date().isoformat()
        m = re.search(r"(\d{2})-(\d{2})-(\d{2}) \d{2}:\d{2}", tekst[:400])
        if m:
            den = "20%s-%s-%s" % (m.group(3), m.group(2), m.group(1))
        return ("прайс из программы записи", ISTOCHNIKI, "prajs_%s.csv" % den, "на %s" % den, tekst.count("\n"))
    # выписка банка: пробуем прочитать тем же модулем, что и расчёт
    with tempfile.TemporaryDirectory() as tmp:
        shutil.copy(put, os.path.join(tmp, "v.csv"))
        ops, _ = bank.prochitat(tmp, lambda _t: None)
    if ops:
        s, po = min(o["data"] for o in ops), max(o["data"] for o in ops)
        return ("выписка банка", os.path.join(ISTOCHNIKI, "bank"), "vypiska_%s_%s.csv" % (s, po), "%s – %s" % (s, po), len(ops))
    return None


def tekst_pdf(put):
    try:
        import pypdf
    except ImportError:
        return None
    try:
        r = pypdf.PdfReader(put)
        return "\n".join((s.extract_text() or "") for s in r.pages[:4])
    except Exception:
        return ""


def vid_dokumenta(imya, tekst):
    gde = (imya + "\n" + (tekst or "")).lower()
    for kl, slova, podpis in DOKUMENTY:
        if any(s in gde for s in slova):
            return kl, podpis
    return "dokument", "документ (вид не узнал)"


def razobrat(proba=False):
    if not os.path.isdir(VHOD):
        os.makedirs(VHOD)
    fajly = sorted(f for f in os.listdir(VHOD) if f not in PROPUSTIT and not f.startswith((".", "~$")))
    segodnya = dt.date.today().isoformat()
    itog = {"prinyato": 0, "neponyal": 0, "dubli": 0, "dannye": False, "dokumenty": False}
    zhurnal = []
    for f in fajly:
        put = os.path.join(VHOD, f)
        if os.path.isdir(put):
            print("ПРОПУСК: %s — это папка, положите файлы из неё прямо во «Входящие»." % f)
            continue
        rassh = os.path.splitext(f)[1].lower()
        uznal = None
        pdf_v_csv = False
        if rassh in (".csv", ".txt"):
            uznal = uznat_csv(put)
        elif rassh == ".pdf":
            t = tekst_pdf(put)
            if t is None:
                print("ВНИМАНИЕ: нет библиотеки pypdf — PDF кладу в документы по имени файла. "
                      "Поставить: python3 -m pip install --user pypdf (Windows: py -3 -m pip install --user pypdf)")
            stroki_vypiski = len([l for l in (t or "").splitlines() if bank_stroka(l)])
            if stroki_vypiski >= 5:
                pdf_v_csv = True
                uznal = ("выписка банка (PDF)", os.path.join(ISTOCHNIKI, "dokumenty"), "bank-pdf_%s_%s.pdf" % (segodnya, chistoe(os.path.splitext(f)[0])), "", stroki_vypiski)
            else:
                kl, podpis = vid_dokumenta(f, t)
                uznal = (podpis, os.path.join(ISTOCHNIKI, "dokumenty"), "%s_%s_%s.pdf" % (kl, segodnya, chistoe(os.path.splitext(f)[0])), "", 0)
        elif rassh == ".xlsx" and uznat_zapisi(put):
            uznal = uznat_zapisi(put)
        elif rassh in (".xlsx", ".xls", ".docx", ".doc", ".jpg", ".jpeg", ".png", ".heic", ".numbers"):
            kl, podpis = vid_dokumenta(f, "")
            uznal = (podpis, os.path.join(ISTOCHNIKI, "dokumenty"), "%s_%s_%s%s" % (kl, segodnya, chistoe(os.path.splitext(f)[0]), rassh), "", 0)

        if uznal is None:
            itog["neponyal"] += 1
            print("НЕ ПОНЯЛ: %s — не похоже ни на выгрузку записей, ни на выписку банка. Кладу в «_непонятно». Если это выгрузка новой программы записи — скажите Claude «подключи запись клиентов»." % f)
            if not proba:
                os.makedirs(os.path.join(VHOD, "_непонятно"), exist_ok=True)
                shutil.move(put, svobodnoe_imya(os.path.join(VHOD, "_непонятно", f)))
            zhurnal.append([segodnya, f, "не понял", "Входящие/_непонятно", "", ""])
            continue

        vid, papka, imya, period, strok = uznal
        dubl = uzhe_est(put, papka)
        if dubl:
            itog["dubli"] += 1
            print("ДУБЛЬ: %s — такой файл уже есть (%s). Кладу в «_дубли»." % (f, os.path.relpath(dubl, KOREN)))
            if not proba:
                os.makedirs(os.path.join(VHOD, "_дубли"), exist_ok=True)
                shutil.move(put, svobodnoe_imya(os.path.join(VHOD, "_дубли", f)))
            zhurnal.append([segodnya, f, "дубль: " + vid, os.path.relpath(dubl, KOREN), period, strok])
            continue

        cel = svobodnoe_imya(os.path.join(papka, imya))
        if not proba:
            os.makedirs(papka, exist_ok=True)
            shutil.move(put, cel)
            if pdf_v_csv:
                r = subprocess.run([sys.executable, os.path.join(KOREN, "raschet", "vypiska_pdf.py"), cel],
                                   capture_output=True, text=True)
                soobshch = (r.stdout + r.stderr).strip().splitlines()
                print("  PDF выписки → CSV: %s" % (soobshch[-1] if soobshch else "готово"))
        itog["prinyato"] += 1
        if papka.endswith("dokumenty") and not pdf_v_csv:
            itog["dokumenty"] = True
        else:
            itog["dannye"] = True
        print("ПРИНЯТ: %s → %s · %s%s%s" % (f, os.path.relpath(cel, KOREN), vid,
                                            (" · " + period) if period else "", (" · строк: %d" % strok) if strok else ""))
        zhurnal.append([segodnya, f, vid, os.path.relpath(cel, KOREN), period, strok])

    if zhurnal and not proba:
        novyj = not os.path.isfile(ZHURNAL)
        os.makedirs(os.path.dirname(ZHURNAL), exist_ok=True)
        with open(ZHURNAL, "a", encoding="utf-8-sig" if novyj else "utf-8", newline="") as fh:
            w = csv.writer(fh, delimiter=";")
            if novyj:
                w.writerow(["Дата", "Файл во Входящих", "Что это", "Куда положен", "Период", "Строк"])
            w.writerows(zhurnal)
    print("ИТОГ: принято %d, не понял %d, дублей %d; пересчитать табло: %s; новые документы для «настрой финансы»: %s%s" % (
        itog["prinyato"], itog["neponyal"], itog["dubli"], "да" if itog["dannye"] else "нет",
        "да" if itog["dokumenty"] else "нет", " (проба — ничего не двигал)" if proba else ""))
    if not fajly:
        print("Во «Входящих» пусто.")


def bank_stroka(l):
    return re.match(r"^\s*\d{2}\.\d{2}\.\d{4}\s+.*?\s+-?[\d.]+,\d{2}\s+-?[\d.]+,\d{2}\s*¨?\s*$", l) is not None


if __name__ == "__main__":
    razobrat(proba="--proba" in sys.argv)

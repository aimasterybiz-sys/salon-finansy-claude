# -*- coding: utf-8 -*-
"""
Чтение выгрузок программы записи клиентов — любой: Admind, Planway, Fresha, Booksy, EasyTimeBooking и т. д.

Какие столбцы что значат, лежит в nastrojki/zapisi.json (его заполняет навык podklyuchit-zapisi).
Файла нет — берётся образец из shablony/nastrojki/zapisi.json. Понимает CSV (разделитель «;» или «,»)
и Excel (.xlsx, первый лист). Только стандартный Python 3.8+.

Два вида файлов:
  записи   — одна строка = одна услуга клиенту: дата, клиент, мастер, услуга (+ время, длительность, цена, статус)
  контакты — одна строка = один клиент: номер/имя, телефон, email, согласие на SMS
"""
import csv
import datetime as dt
import glob
import io
import json
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET

KOREN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PAPKA = os.path.join(KOREN, "ISTOCHNIKI", "zapisi")
NASTROJKA = os.path.join(KOREN, "nastrojki", "zapisi.json")
SHABLONY = os.path.join(KOREN, "shablony", "nastrojki")
RASSHIRENIYA = (".csv", ".xlsx")

POLYA_ZAPISI = ("data", "klient", "imya", "master", "usluga", "status", "telefon", "email", "vremya", "dlit", "cena")
POLYA_KONTAKTA = ("klient", "imya", "telefon", "email", "sms")
SMS_DA = {"ja", "yes", "true", "1", "x", "да", "y", "j"}


# ── настройки ──────────────────────────────────────────────────────────────────
def nastroit_papku():
    """Первый запуск: копирует шаблоны настроек в nastrojki/, если там их ещё нет. Возвращает список скопированных."""
    os.makedirs(os.path.join(KOREN, "nastrojki"), exist_ok=True)
    skopirovano = []
    for put in sorted(glob.glob(os.path.join(SHABLONY, "*.json"))):
        cel = os.path.join(KOREN, "nastrojki", os.path.basename(put))
        if not os.path.exists(cel):
            shutil.copy(put, cel)
            skopirovano.append(os.path.basename(put))
    return skopirovano


def karta():
    """Карта столбцов: {'zapisi': {pole: [столбцы]}, 'kontakty': {...}, 'otmeneno': set, 'format_daty': str,
    'dlit_v': 'minuty'|'sloty_admind', 'programma': str}. Названия столбцов — в нижнем регистре."""
    put = NASTROJKA if os.path.isfile(NASTROJKA) else os.path.join(SHABLONY, "zapisi.json")
    if not os.path.isfile(put):
        raise SystemExit("ОШИБКА: нет nastrojki/zapisi.json — скажите Claude «подключи запись клиентов».")
    n = json.load(open(put, encoding="utf-8"))
    z, k = n.get("zapisi") or {}, n.get("kontakty") or {}

    def stolbcy(blok, polya):
        st = blok.get("stolbcy") or {}
        out = {}
        for p in polya:
            v = st.get(p) or []
            out[p] = [x.strip().lower() for x in ([v] if isinstance(v, str) else v) if x and x.strip()]
        return out

    return {
        "programma": n.get("programma", ""),
        "zapisi": stolbcy(z, POLYA_ZAPISI),
        "kontakty": stolbcy(k, POLYA_KONTAKTA),
        "otmeneno": {s.strip().lower() for s in z.get("otmenennye_statusy") or [] if s.strip()},
        "format_daty": z.get("format_daty") or "",
        "dlit_v": z.get("dlitelnost_v") or "minuty",
        "sms_da": {s.strip().lower() for s in k.get("sms_da") or []} or SMS_DA,
    }


# ── чтение файлов ──────────────────────────────────────────────────────────────
def prochitat_tekst(put):
    with open(put, "rb") as f:
        syroe = f.read()
    for kod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return syroe.decode(kod)
        except UnicodeDecodeError:
            continue
    return syroe.decode("latin-1", errors="replace")


def _stroki_xlsx(put):
    """Первый лист .xlsx → список строк (списков строковых ячеек). Числа — как в файле, даты Excel — числом."""
    with zipfile.ZipFile(put) as zf:
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        obshchie = []
        if "xl/sharedStrings.xml" in zf.namelist():
            for si in ET.fromstring(zf.read("xl/sharedStrings.xml")).findall("m:si", ns):
                obshchie.append("".join(t.text or "" for t in si.iter("{%s}t" % ns["m"])))
        listy = sorted(n for n in zf.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        if not listy:
            return []
        list_ = "xl/worksheets/sheet1.xml" if "xl/worksheets/sheet1.xml" in listy else listy[0]
        koren = ET.fromstring(zf.read(list_))
    stroki = []
    for row in koren.iter("{%s}row" % ns["m"]):
        yach = {}
        for c in row.findall("m:c", ns):
            ssylka = c.get("r", "")
            bukvy = re.match(r"[A-Z]+", ssylka)
            if bukvy:
                n = 0
                for ch in bukvy.group(0):
                    n = n * 26 + ord(ch) - 64
                kol = n - 1
            else:
                kol = len(yach)
            t = c.get("t")
            if t == "inlineStr":
                znach = "".join(x.text or "" for x in c.iter("{%s}t" % ns["m"]))
            else:
                v = c.find("m:v", ns)
                znach = v.text if v is not None and v.text is not None else ""
                if t == "s" and znach.isdigit() and int(znach) < len(obshchie):
                    znach = obshchie[int(znach)]
            yach[kol] = znach
        if yach:
            stroki.append([yach.get(i, "") for i in range(max(yach) + 1)])
    return stroki


def _stroki_fajla(put):
    if put.lower().endswith(".xlsx"):
        return _stroki_xlsx(put), ""
    tekst = prochitat_tekst(put)
    probe = tekst[:4000]
    razdelitel = max((";", ",", "\t"), key=probe.count)
    return list(csv.reader(io.StringIO(tekst), delimiter=razdelitel)), tekst[:600]


def _est(shapka, imena):
    return any(i in shapka for i in imena)


def vid(shapka, k=None):
    """'zapisi', 'kontakty' или None по шапке (список в нижнем регистре)."""
    k = k or karta()
    z, kn = k["zapisi"], k["kontakty"]
    if _est(shapka, z["data"]) and _est(shapka, z["usluga"]) and (_est(shapka, z["klient"]) or _est(shapka, z["imya"]) or _est(shapka, z["telefon"])):
        return "zapisi"
    if (_est(shapka, kn["klient"]) or _est(shapka, kn["imya"])) and (_est(shapka, kn["telefon"]) or _est(shapka, kn["email"]) or _est(shapka, kn["sms"])):
        return "kontakty"
    return None


def prochitat_vygruzku(put, k=None):
    """Возвращает (вид, шапка в нижнем регистре, строки-словари, момент выгрузки) или (None, None, [], None)."""
    k = k or karta()
    try:
        stroki, nachalo = _stroki_fajla(put)
    except (zipfile.BadZipFile, ET.ParseError, KeyError, OSError):
        return None, None, [], None
    shapka_i, v = None, None
    for i, r in enumerate(stroki[:30]):
        v = vid([c.strip().lower() for c in r], k)
        if v:
            shapka_i = i
            break
    if shapka_i is None:
        return None, None, [], None
    shapka = [c.strip().lower() for c in stroki[shapka_i]]
    zapisi = []
    for r in stroki[shapka_i + 1:]:
        if not r or not any(str(c).strip() for c in r):
            continue
        if [str(c).strip().lower() for c in r] == shapka:      # шапка повторяется на каждой странице печати
            continue
        zapisi.append({shapka[j]: (r[j] if j < len(r) else "") for j in range(len(shapka)) if shapka[j]})
    moment = None
    m = re.search(r"(\d{2})-(\d{2})-(\d{2}) (\d{2}):(\d{2})", nachalo)       # Admind пишет момент выгрузки в шапке
    if m:
        d, mo, y, h, mi = (int(x) for x in m.groups())
        try:
            moment = dt.datetime(2000 + y, mo, d, h, mi)
        except ValueError:
            moment = None
    return v, shapka, zapisi, moment


# ── значения ───────────────────────────────────────────────────────────────────
def pole(z, imena):
    for im in imena:
        if im in z and str(z[im]).strip():
            return str(z[im]).strip()
    return ""


def razobrat_datu(s, fmt=""):
    s = (s or "").strip()
    if re.fullmatch(r"\d{5}(\.\d+)?", s) and 20000 < float(s) < 80000:     # дата Excel числом
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(float(s)))
    s = re.split(r"[ T]", s)[0]
    formaty = ([fmt] if fmt else []) + ["%d-%m-%y", "%d-%m-%Y", "%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%Y/%m/%d"]
    for f in formaty:
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            continue
    m = re.match(r"(\d{1,2})[-./](\d{1,2})[-./](\d{2,4})", s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        try:
            return dt.date(y, mo, d)
        except ValueError:
            return None
    return None


def _vremya(s):
    """«14:00», «2026-11-09 14:00», «0.5833» (доля суток Excel) → «14:00» или ''."""
    s = (s or "").strip()
    if not s:
        return ""
    m = re.search(r"(?<!\d)(\d{1,2}):(\d{2})(?!\d)", s) or re.fullmatch(r"(\d{1,2})\.(\d{2})", s)
    if m and int(m.group(1)) < 24:
        return "%02d:%02d" % (int(m.group(1)), int(m.group(2)))
    m = re.fullmatch(r"\d{0,5}(\.\d+)", s)             # доля суток Excel: 0.5833 или 46000.5833
    if m:
        mins = round(float("0" + m.group(1)) * 24 * 60)
        return "%02d:%02d" % (mins // 60, mins % 60) if mins else ""
    return ""


def _minuty(s, v_chem):
    """Длительность → минуты. v_chem: 'minuty' (60, «60 min», «1:30», «1 t 30 min») или 'sloty_admind'."""
    s = (s or "").strip().lower().replace(",", ".")
    if not s:
        return None
    try:
        if v_chem == "sloty_admind":
            return (int(float(s)) + 1) * 15
        m = re.fullmatch(r"(\d{1,2}):(\d{2})(:\d{2})?", s)
        if m:
            return int(m.group(1)) * 60 + int(m.group(2))
        chasy = re.search(r"(\d+(?:\.\d+)?)\s*(t|h|ч)", s)
        minuty = re.search(r"(\d+)\s*(min|м)", s)
        if chasy or minuty:
            return round(float(chasy.group(1)) * 60 if chasy else 0) + (int(minuty.group(1)) if minuty else 0)
        return round(float(s))
    except ValueError:
        return None


def _chislo(s):
    s = re.sub(r"[^\d,.\-]", "", str(s or ""))
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def klyuch_klienta(nomer, telefon, imya):
    """Один и тот же клиент в записях и контактах: номер из программы, иначе телефон, иначе имя."""
    if nomer:
        return nomer
    cifry = re.sub(r"\D", "", telefon or "")
    if len(cifry) >= 8:
        return "tel:" + cifry[-8:]
    return ("imya:" + re.sub(r"\s+", " ", imya).strip().lower()) if imya else ""


def stroka_zapisi(z, k):
    """Строка выгрузки → запись для расчёта или None (нет даты, отменена)."""
    p = k["zapisi"]
    d = razobrat_datu(pole(z, p["data"]), k["format_daty"])
    if d is None:
        return None
    status = pole(z, p["status"])
    if status and status.lower() in k["otmeneno"]:
        return None
    imya, tel = pole(z, p["imya"]), pole(z, p["telefon"])
    vremya_syroe = pole(z, p["vremya"]) or (pole(z, p["data"]) if p["vremya"] == [] else "")
    cena = _chislo(pole(z, p["cena"])) if p["cena"] else None
    return {
        "data": d,
        "klient": klyuch_klienta(pole(z, p["klient"]), tel, imya),
        "imya": imya,
        "master": pole(z, p["master"]),
        "usluga": re.sub(r"\s+", " ", pole(z, p["usluga"])),
        "status": status,
        "telefon": tel,
        "email": pole(z, p["email"]),
        "vremya": _vremya(vremya_syroe),
        "dlit_min": _minuty(pole(z, p["dlit"]), k["dlit_v"]),
        "cena": cena,
    }


def stroka_kontakta(z, k):
    p = k["kontakty"]
    imya, tel = pole(z, p["imya"]), pole(z, p["telefon"])
    kl = klyuch_klienta(pole(z, p["klient"]), tel, imya)
    if not kl:
        return None, {}
    sms = pole(z, p["sms"])
    return kl, {"imya": imya, "telefon": tel, "email": pole(z, p["email"]),
                "sms": ("Ja" if sms.lower() in k["sms_da"] else "Nej") if sms else ""}


def fajly():
    return sorted(f for f in glob.glob(os.path.join(PAPKA, "*")) if f.lower().endswith(RASSHIRENIYA))

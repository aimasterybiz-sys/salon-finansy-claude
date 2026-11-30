#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel-отчёт для владелицы салона: собирает книгу Excel с шестью листами
(Вывод, Год, Деньги, Налоги, Мастера, Проверка) из уже посчитанных цифр.
Ничего не пересчитывает по смыслу: числа берутся из dannye/tablo.json и dannye/proverka.json;
складываются только итоги (формулой SUM), делятся только доли, которых нет в json.

Читает:
  dannye/tablo.json     все цифры: финансы, налоги, деньги по банку, мастера, источники
  dannye/proverka.json  вердикт проверки, ошибки, замечания, «государству из 1000 kr»
  dannye/vyvod.txt      текст вывода для первого листа (его пишет аналитик).
                        Другой файл: переменная окружения SALON_VYVOD=<путь>
  Русские подписи статей и налогов скопированы с табло (tablo/index.html, словарь T.ru) — см. PODPISI_* ниже.
  Список «кого разбудить» (имена и телефоны клиентов) НЕ читается: из раздела razbudit берутся только числа.
Пишет:
  Отчёты/Отчёт салона <дата данных>.xlsx   (файл с такой же датой перезаписывается)

Запуск из корня проекта:  python3 raschet/excel.py     (Windows: py -3 raschet\\excel.py)
В конце печатает OK или ОШИБКА (код выхода 1).
Нужен только стандартный Python 3.8+: файл .xlsx собирается вручную (zipfile + XML), ничего ставить не надо.
Отчёт только для владелицы: на листе «Мастера» — рейтинг по вкладу, команде не пересылать.
"""
import copy
import datetime as dt
import json
import math
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

KOREN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TABLO = os.path.join(KOREN, "dannye", "tablo.json")
PROVERKA = os.path.join(KOREN, "dannye", "proverka.json")
VYVOD = os.environ.get("SALON_VYVOD") or os.path.join(KOREN, "dannye", "vyvod.txt")
PAPKA = os.path.join(KOREN, "Отчёты")

NET_DANNYH = "нет данных"
BEZ_SOGLASOVANIYA = "Вывод ещё не написан. Скажите Claude: «сделай отчёт в Excel»"
VYVOD_USTAREL = "⚠️ Вывод написан по старым цифрам — попросите сделать отчёт заново"

# ── подписи: те же русские названия, что на табло (tablo/index.html, T.ru) ─────────────────────────
MESYACY = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]
MESYACY_K = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]

PODPISI_STATEJ = {   # T.ru.line — статьи расходов
    "raskhodniki": "Расходники (гель, лак, воск, бельё)", "arenda": "Аренда", "zarplaty": "Зарплаты (брутто)",
    "vznosy": "Взносы работодателя (ATP, AUB, AES, barsel)", "soft": "Софт, SMS, сайт, маркетинг",
    "prochie": "Прочие расходы", "amortizaciya": "Амортизация"}
PODPISI_STATEJ_BANK = {   # T.ru.lineB — когда финансы считаются по выписке банка
    "zarplaty": "Сотрудникам (зарплата, налоги сотрудников, отпускные, ATP)", "prochie": "Прочие расходы",
    "dop_dohody": "Прочие поступления (субаренда, кресло, субсидия, счета)"}
PODPISI_100 = {      # T.ru.i100
    "moms": "Moms (НДС) 25 %", "zarplaty_vznosy": "Зарплаты и взносы", "arenda": "Аренда", "raskhodniki": "Расходники",
    "prochee": "Прочее, амортизация, налог на прибыль", "vladelcu": "Осталось владельцу"}
PODPISI_100_BANK = {   # T.ru.i100B
    "moms": "Moms к уплате", "zarplaty_vznosy": "Сотрудникам", "arenda": "Аренда", "raskhodniki": "Расходники и товар",
    "prochie_fakt": "Прочие расходы и налог на прибыль", "dop_dohody": "Прочие поступления", "vladelcu": "Остаётся салону"}
PODPISI_GRUPP = {    # T.ru.grp — группы статей по банку
    "sotrudniki": "Сотрудники", "arenda": "Аренда", "moms": "Moms", "raskhodniki": "Расходники и товар",
    "prochie": "Прочие расходы", "nalog_pribyl": "Налог на прибыль", "vladelcy": "Владельцам"}
PODPISI_NALOGOV = {  # T.ru.tx: налог, база и ставка, периодичность, чьи деньги
    "moms": ("Moms", "25 % на услуги. Исходящий moms минус входящий", "раз в полгода (оборот < 5 млн)", "расход компании"),
    "a_skat": ("A-skat + AM-bidrag", "AM 8 % от брутто + подоходный ≈35 % от остатка", "ежемесячно, до 10-го числа",
               "деньги сотрудников — вы только перечисляете"),
    "vznosy": ("ATP, AUB, AES, barsel.dk", "ATP ≈198 kr/мес за полную ставку + фиксированные взносы", "ежеквартально", "расход компании"),
    "ferie": ("Feriepenge", "12,5 % от брутто-зарплаты почасовых", "ежемесячно в FerieKonto", "обязательство перед сотрудником"),
    "selskabsskat": ("Selskabsskat", "22 % от прибыли {b} kr", "аванс двумя ставками: 20 марта и 20 ноября", "расход компании")}
PODPISI_GOSUDARSTVU = [   # T.ru.gl.n1–n3: ключ в proverka.json → подпись
    ("moms_klienta", "moms клиента — салон только собирает"),
    ("nalog_masterov_uderzhivaem", "налог мастеров — салон удерживает из зарплаты"),
    ("nalogi_salona", "налоги самого салона")]
PODPISI_BEZUBYTOCHNOSTI = [   # ключ, подпись, формат
    ("postoyannye", "Постоянные затраты за год, kr", "dengi"),
    ("vklad", "Вклад с 1 kr выручки после moms и расходников, kr", "tri"),
    ("tochka_god", "Точка безубыточности в год (выручка с moms), kr", "dengi"),
    ("tochka_mes", "Точка безубыточности в месяц (выручка с moms), kr", "dengi"),
    ("seychas_mes", "Выручка сейчас в месяц (с moms), kr", "dengi"),
    ("zapas_mes", "Запас в месяц, kr (минус — не хватает до нуля)", "dengi"),
    ("zapas_vizitov", "Запас в визитах за месяц (минус — не хватает до нуля)", "dengi")]
PODPISI_STATUSOV = {"факт": "факт", "модель": "оценка"}

# ── оформление ────────────────────────────────────────────────────────────────────────────────────
SERYJ = "E7E6E6"           # заливка заголовков блоков
SVETLO_SERYJ = "F2F2F2"    # заливка заголовков таблиц и групп
ZHELTYJ = "FFFF99"
ZELENYJ = "C6EFCE"
KRASNYJ = "FFC7CE"
SERYJ_TEKST = "7F7F7F"
KRASNYJ_TEKST = "C00000"

F_DENGI = "#,##0;[Red]-#,##0"
F_DOLYA = "0.0%;[Red]-0.0%"
F_DESYATKI = "#,##0.0;[Red]-#,##0.0"
F_SOTYE = "#,##0.00;[Red]-#,##0.00"
F_TRI = "0.000;[Red]-0.000"
F_DATA = "dd\\.mm\\.yyyy"
F_SKOBKI = "\\(#,##0\\)"
FORMATY = {"dengi": F_DENGI, "tri": F_TRI}

preduprezhdeniya = []


def preduprezhdenie(tekst):
    preduprezhdeniya.append(tekst)
    print("  ! " + tekst)


# ── мелкие помощники для текста и дат ─────────────────────────────────────────────────────────────
def okrugl(x):
    """Округление к ближайшему целому, .5 — вверх (как Math.round на табло)."""
    return int(math.floor(x + 0.5))


def chislo_tekst(x):
    """1 183 217; минус — «−» (как на табло)."""
    s = "{:,}".format(abs(okrugl(x))).replace(",", " ")
    return ("−" if x < 0 else "") + s


def k100(x):
    return chislo_tekst(okrugl(x / 100.0) * 100)


def procent_tekst(x, znakov=0):
    return ("%.*f" % (znakov, x * 100)).replace(".", ",") + " %"


def data_rus(iso):
    """2026-11-09 → 09.11.2026."""
    if iso is None:
        return NET_DANNYH
    chasti = str(iso)[:10].split("-")
    return ".".join(reversed(chasti)) if len(chasti) == 3 else str(iso)


def data_vremya_rus(iso):
    """2026-11-11T17:53 → 11.11.2026 17:53."""
    if iso is None:
        return NET_DANNYH
    s = str(iso).replace("T", " ")
    return data_rus(s[:10]) + (" " + s[11:] if len(s) > 10 else "")


def mes_podpis(mes):
    """2025-09 → сен 2025."""
    g, m = str(mes)[:7].split("-")
    return "%s %s" % (MESYACY_K[int(m) - 1], g)


def mes_period(a, b):
    return "%s – %s" % (mes_podpis(a), mes_podpis(b))


def serial_daty(iso):
    """Число дней от 30.12.1899: так Excel хранит даты."""
    return (dt.date.fromisoformat(str(iso)[:10]) - dt.date(1899, 12, 30)).days


def bukva(c):
    s = ""
    while c:
        c, o = divmod(c - 1, 26)
        s = chr(65 + o) + s
    return s


def podpis_statusa(status):
    return PODPISI_STATUSOV.get(status, status or "")


def podpis_stati(s, bank):
    i = s.get("id")
    return (bank and PODPISI_STATEJ_BANK.get(i)) or PODPISI_STATEJ.get(i) or s.get("nazvanie") or i or NET_DANNYH


# ── XML ───────────────────────────────────────────────────────────────────────────────────────────
NEDOPUSTIMYE = re.compile("[\x00-\x08\x0b-\x1f\ud800-\udfff￾￿]")   # символы, которых XML 1.0 не допускает


def ekran(tekst):
    s = NEDOPUSTIMYE.sub("", str(tekst))
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def chislo_xml(v):
    if isinstance(v, bool):
        raise ValueError("в ячейку-число попало True/False")
    if isinstance(v, int):
        return str(v)
    v = float(v)
    if v != v or v in (float("inf"), float("-inf")):
        raise ValueError("в ячейку-число попало nan или inf")
    if v == int(v) and abs(v) < 1e15:
        return str(int(v))
    return repr(v)


class Stili:
    """Реестр стилей: каждое сочетание шрифта, заливки, формата и выравнивания получает номер ячейки (xf)."""

    def __init__(self):
        self.shrifty = ['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>']
        self.zalivki = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
        self.ramki = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
        self.formaty = []
        self.yachejki = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']

    @staticmethod
    def _nomer(spisok, xml):
        if xml not in spisok:
            spisok.append(xml)
        return spisok.index(xml)

    def poluchit(self, zhirnyj=False, kursiv=False, razmer=11, cvet=None, zalivka=None, format=None,
                 perenos=False, gorizont=None, vertikal="center", ramka=None, otstup=0):
        shrift = "<font>%s%s<sz val=\"%s\"/>%s<name val=\"Calibri\"/><family val=\"2\"/></font>" % (
            "<b/>" if zhirnyj else "", "<i/>" if kursiv else "", razmer,
            "<color rgb=\"FF%s\"/>" % cvet if cvet else "")
        n_shrift = self._nomer(self.shrifty, shrift)
        n_zalivka = 0
        if zalivka:
            n_zalivka = self._nomer(self.zalivki, "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF%s\"/>"
                                                  "<bgColor indexed=\"64\"/></patternFill></fill>" % zalivka)
        n_ramka = 0
        if ramka:
            verh = "<top style=\"thin\"><color rgb=\"FF808080\"/></top>" if ramka in ("verh", "verh_niz") else "<top/>"
            niz = "<bottom style=\"thin\"><color rgb=\"FF808080\"/></bottom>" if ramka in ("niz", "verh_niz") else "<bottom/>"
            n_ramka = self._nomer(self.ramki, "<border><left/><right/>%s%s<diagonal/></border>" % (verh, niz))
        n_format = 0
        if format:
            if format not in self.formaty:
                self.formaty.append(format)
            n_format = 164 + self.formaty.index(format)
        if otstup and not gorizont:
            gorizont = "left"
        atributy = []
        if gorizont:
            atributy.append("horizontal=\"%s\"" % gorizont)
        if vertikal:
            atributy.append("vertical=\"%s\"" % vertikal)
        if perenos:
            atributy.append("wrapText=\"1\"")
        if otstup:
            atributy.append("indent=\"%d\"" % otstup)
        xf = "<xf numFmtId=\"%d\" fontId=\"%d\" fillId=\"%d\" borderId=\"%d\" xfId=\"0\" applyNumberFormat=\"1\" " \
             "applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment %s/></xf>" % (
                 n_format, n_shrift, n_zalivka, n_ramka, " ".join(atributy))
        return self._nomer(self.yachejki, xf)

    def xml(self):
        chasti = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                  "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"]
        if self.formaty:
            chasti.append("<numFmts count=\"%d\">%s</numFmts>" % (len(self.formaty), "".join(
                "<numFmt numFmtId=\"%d\" formatCode=\"%s\"/>" % (164 + i, ekran(f)) for i, f in enumerate(self.formaty))))
        for imya, spisok in (("fonts", self.shrifty), ("fills", self.zalivki), ("borders", self.ramki)):
            chasti.append("<%s count=\"%d\">%s</%s>" % (imya, len(spisok), "".join(spisok), imya))
        chasti.append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>")
        chasti.append("<cellXfs count=\"%d\">%s</cellXfs>" % (len(self.yachejki), "".join(self.yachejki)))
        chasti.append("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>")
        chasti.append("<dxfs count=\"0\"/><tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium9\" "
                      "defaultPivotStyle=\"PivotStyleLight16\"/></styleSheet>")
        return "".join(chasti)


STILI = Stili()


def st(**kw):
    return STILI.poluchit(**kw)


def chislo_strok(tekst, shirina, zhirnyj=False):
    """Сколько строк займёт текст в колонке заданной ширины (с запасом, чтобы ничего не обрезалось)."""
    vmestit = max(1, int(shirina * (0.85 if zhirnyj else 0.95)))
    return sum(max(1, -(-len(a) // vmestit)) for a in str(tekst).split("\n"))


class List:
    """Один лист книги: ячейки, ширины колонок, высоты строк, слияния, закрепление."""

    def __init__(self, nazvanie, shirina):
        self.nazvanie = nazvanie
        self.shirina = dict(shirina)
        self.yachejki = {}        # строка → {колонка: (вид, значение, стиль, формула)}
        self.vysoty = {}          # строка → высота, pt
        self.strok_nuzhno = {}    # строка → сколько строк текста надо уместить
        self.slijaniya = []       # (строка, колонка с, колонка по)
        self.zakrep = None        # (колонок слева, строк сверху)
        self.bez_setki = False

    def snimok(self):
        return copy.deepcopy((self.yachejki, self.vysoty, self.strok_nuzhno, self.slijaniya))

    def vernut(self, snimok):
        self.yachejki, self.vysoty, self.strok_nuzhno, self.slijaniya = copy.deepcopy(snimok)

    def _polozhit(self, r, c, yachejka):
        self.yachejki.setdefault(r, {})[c] = yachejka

    def t(self, r, c, tekst, do=None, **stil):
        """Текст в ячейке; do=N — растянуть на колонки c..N (слияние)."""
        tekst = str(tekst)[:32000]
        if do and do > c:
            self.slijaniya.append((r, c, do))
        if stil.get("perenos"):
            shirina = sum(self.shirina.get(k, 9) for k in range(c, (do or c) + 1))
            n = chislo_strok(tekst, shirina, stil.get("zhirnyj"))
            self.strok_nuzhno[r] = max(n, self.strok_nuzhno.get(r, 1))
        s = st(**stil)
        self._polozhit(r, c, ("t", tekst, s, None) if tekst != "" else ("p", None, s, None))
        if do and do > c:
            for k in range(c + 1, do + 1):
                self._polozhit(r, k, ("p", None, s, None))

    def n(self, r, c, znachenie, formula=None, **stil):
        """Число (при formula — формула с посчитанным значением). Нет значения → «нет данных»."""
        if znachenie is None:
            self.t(r, c, NET_DANNYH, cvet=SERYJ_TEKST, kursiv=True, zalivka=stil.get("zalivka"), gorizont="right")
            return
        chislo_xml(znachenie)    # заранее проверить, что это число
        stil.setdefault("format", F_DENGI)
        self._polozhit(r, c, ("n", znachenie, st(**stil), formula))

    def data(self, r, c, iso, **stil):
        stil.setdefault("format", F_DATA)
        stil.setdefault("gorizont", "left")
        self._polozhit(r, c, ("n", serial_daty(iso), st(**stil), None))

    def zalit(self, r, c1, c2, **stil):
        """Пустые ячейки со стилем (чтобы заливка шла по всей строке), занятые не трогает."""
        for k in range(c1, c2 + 1):
            if k not in self.yachejki.get(r, {}):
                self._polozhit(r, k, ("p", None, st(**stil), None))

    def vysota(self, r, pt):
        self.vysoty[r] = pt

    def xml(self, vybran):
        zanyato = set()
        for (r, c1, c2) in self.slijaniya:
            for k in range(c1, c2 + 1):
                if (r, k) in zanyato:
                    raise ValueError("лист «%s»: слияния ячеек пересекаются в %s%d" % (self.nazvanie, bukva(k), r))
                zanyato.add((r, k))
        poslednyaya_r = max(self.yachejki) if self.yachejki else 1
        poslednyaya_c = max([max(s) for s in self.yachejki.values()] + [1])
        chasti = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                  "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                  "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
                  "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>",
                  "<dimension ref=\"A1:%s%d\"/>" % (bukva(poslednyaya_c), poslednyaya_r)]
        vid = "<sheetView workbookViewId=\"0\"%s%s>" % (" tabSelected=\"1\"" if vybran else "",
                                                       " showGridLines=\"0\"" if self.bez_setki else "")
        if self.zakrep:
            kol, strok = self.zakrep
            verh_levo = "%s%d" % (bukva(kol + 1), strok + 1)
            if kol and strok:
                vid += ("<pane xSplit=\"%d\" ySplit=\"%d\" topLeftCell=\"%s\" activePane=\"bottomRight\" state=\"frozen\"/>"
                        "<selection pane=\"topRight\" activeCell=\"%s1\" sqref=\"%s1\"/>"
                        "<selection pane=\"bottomLeft\" activeCell=\"A%d\" sqref=\"A%d\"/>"
                        "<selection pane=\"bottomRight\" activeCell=\"%s\" sqref=\"%s\"/>" % (
                            kol, strok, verh_levo, bukva(kol + 1), bukva(kol + 1), strok + 1, strok + 1, verh_levo, verh_levo))
            elif strok:
                vid += ("<pane ySplit=\"%d\" topLeftCell=\"%s\" activePane=\"bottomLeft\" state=\"frozen\"/>"
                        "<selection pane=\"bottomLeft\" activeCell=\"%s\" sqref=\"%s\"/>" % (strok, verh_levo, verh_levo, verh_levo))
        chasti.append("<sheetViews>%s</sheetView></sheetViews>" % vid)
        chasti.append("<sheetFormatPr defaultRowHeight=\"15\"/>")
        if self.shirina:
            chasti.append("<cols>%s</cols>" % "".join(
                "<col min=\"%d\" max=\"%d\" width=\"%s\" customWidth=\"1\"/>" % (c, c, self.shirina[c]) for c in sorted(self.shirina)))
        chasti.append("<sheetData>")
        for r in sorted(set(self.yachejki) | set(self.vysoty)):
            vysota = self.vysoty.get(r)
            if vysota is None and self.strok_nuzhno.get(r, 1) > 1:
                vysota = 15 * self.strok_nuzhno[r] + 2
            if vysota is not None:
                vysota = min(vysota, 409)    # выше 409 pt Excel строку не допускает
            chasti.append("<row r=\"%d\"%s>" % (r, " ht=\"%s\" customHeight=\"1\"" % vysota if vysota else ""))
            for c in sorted(self.yachejki.get(r, {})):
                vid_y, znachenie, stil, formula = self.yachejki[r][c]
                adres = "%s%d" % (bukva(c), r)
                if vid_y == "t":
                    chasti.append("<c r=\"%s\" s=\"%d\" t=\"inlineStr\"><is><t xml:space=\"preserve\">%s</t></is></c>" % (
                        adres, stil, ekran(znachenie)))
                elif vid_y == "n":
                    chasti.append("<c r=\"%s\" s=\"%d\">%s<v>%s</v></c>" % (
                        adres, stil, "<f>%s</f>" % ekran(formula) if formula else "", chislo_xml(znachenie)))
                else:
                    chasti.append("<c r=\"%s\" s=\"%d\"/>" % (adres, stil))
            chasti.append("</row>")
        chasti.append("</sheetData>")
        if self.slijaniya:
            chasti.append("<mergeCells count=\"%d\">%s</mergeCells>" % (len(self.slijaniya), "".join(
                "<mergeCell ref=\"%s%d:%s%d\"/>" % (bukva(c1), r, bukva(c2), r) for (r, c1, c2) in self.slijaniya)))
        chasti.append("<pageMargins left=\"0.5\" right=\"0.5\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>")
        chasti.append("<pageSetup paperSize=\"9\" orientation=\"landscape\" fitToWidth=\"1\" fitToHeight=\"0\"/>")
        chasti.append("</worksheet>")
        return "".join(chasti)


def sobrat_xlsx(put, listy):
    n = len(listy)
    tipy = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"]
    for i in range(1, n + 1):
        tipy.append("<Override PartName=\"/xl/worksheets/sheet%d.xml\" "
                    "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" % i)
    tipy.append("<Override PartName=\"/xl/styles.xml\" "
                "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>")
    korn_svyazi = ("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                   "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                   "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" "
                   "Target=\"xl/workbook.xml\"/></Relationships>")
    kniga = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
             "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
             "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
             "<bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"28800\" windowHeight=\"17000\" activeTab=\"0\"/></bookViews>"
             "<sheets>"]
    svyazi_knigi = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"]
    for i, lst in enumerate(listy, 1):
        kniga.append("<sheet name=\"%s\" sheetId=\"%d\" r:id=\"rId%d\"/>" % (ekran(lst.nazvanie), i, i))
        svyazi_knigi.append("<Relationship Id=\"rId%d\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" "
                            "Target=\"worksheets/sheet%d.xml\"/>" % (i, i))
    kniga.append("</sheets><calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/></workbook>")
    svyazi_knigi.append("<Relationship Id=\"rId%d\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" "
                        "Target=\"styles.xml\"/></Relationships>" % (n + 1))
    chasti = [("[Content_Types].xml", "".join(tipy)), ("_rels/.rels", korn_svyazi), ("xl/workbook.xml", "".join(kniga)),
              ("xl/_rels/workbook.xml.rels", "".join(svyazi_knigi))]
    for i, lst in enumerate(listy, 1):
        chasti.append(("xl/worksheets/sheet%d.xml" % i, lst.xml(i == 1)))
    chasti.append(("xl/styles.xml", STILI.xml()))   # стили — после листов: они заполняются при сборке листов
    with zipfile.ZipFile(put, "w", zipfile.ZIP_DEFLATED) as z:
        for imya, soderzhimoe in chasti:
            z.writestr(imya, soderzhimoe.encode("utf-8"))


def proverit_xlsx(put, ozhidaemoe_listov):
    """Открывает готовый файл и разбирает каждую часть как XML: ловит поломку до того, как файл увидит владелица."""
    with zipfile.ZipFile(put) as z:
        if z.testzip() is not None:
            raise ValueError("архив .xlsx повреждён")
        imena = z.namelist()
        for imya in imena:
            ET.fromstring(z.read(imya))
        tipy = z.read("[Content_Types].xml").decode("utf-8")
        for imya in imena:
            if imya.endswith(".xml") and imya != "[Content_Types].xml" and "/" + imya not in tipy:
                raise ValueError("часть %s не описана в [Content_Types].xml" % imya)
        listov = [x for x in imena if x.startswith("xl/worksheets/sheet")]
        if len(listov) != ozhidaemoe_listov:
            raise ValueError("в файле %d листов вместо %d" % (len(listov), ozhidaemoe_listov))


# ── блоки: общие приёмы ───────────────────────────────────────────────────────────────────────────
def zagolovok_bloka(L, r, tekst, do):
    L.t(r, 1, tekst, zhirnyj=True, razmer=12, zalivka=SERYJ)
    L.zalit(r, 2, do, zalivka=SERYJ)
    L.vysota(r, 20)
    return r + 1


def shapka(L, r, podpisi, c0=1, ramka="niz"):
    """Строка заголовков таблицы: первая колонка слева, остальные по центру."""
    for i, podpis in enumerate(podpisi):
        L.t(r, c0 + i, podpis, zhirnyj=True, perenos=True, zalivka=SVETLO_SERYJ, ramka=ramka,
            gorizont="left" if (i == 0 and c0 == 1) else "center")
    return r + 1


def zametka(L, r, tekst, do, **stil):
    stil.setdefault("cvet", SERYJ_TEKST)
    stil.setdefault("kursiv", True)
    L.t(r, 1, tekst, do=do, perenos=True, vertikal="top", **stil)
    return r + 1


def blok(L, r, nazvanie, do, funkciya, *args):
    """Строит блок; если данных не хватает, оставляет заголовок блока и «нет данных» (отчёт при этом не падает)."""
    snimok = L.snimok()
    try:
        return funkciya(L, r, *args)
    except (KeyError, TypeError, ValueError, IndexError, AttributeError, ZeroDivisionError) as oshibka:
        L.vernut(snimok)
        preduprezhdenie("Лист «%s», блок «%s» пропущен: %s %s" % (L.nazvanie, nazvanie, type(oshibka).__name__, oshibka))
        r = zagolovok_bloka(L, r, nazvanie, do)
        L.t(r, 1, NET_DANNYH, cvet=SERYJ_TEKST, kursiv=True)
        return r + 2


def po_banku(d):
    return (d.get("finansy") or {}).get("istochnik") == "bank"


# ── лист 1: Вывод ─────────────────────────────────────────────────────────────────────────────────
def prochitat_vyvod():
    if not os.path.isfile(VYVOD):
        return None, False
    with open(VYVOD, encoding="utf-8-sig", errors="replace") as f:
        stroki = f.read().splitlines()
    if not "".join(stroki).strip():
        return None, False
    ustarel = os.path.isfile(TABLO) and os.path.getmtime(VYVOD) < os.path.getmtime(TABLO)
    return stroki, ustarel


def list_vyvod():
    L = List("Вывод", {1: 110})
    L.bez_setki = True
    stroki, ustarel = prochitat_vyvod()
    if stroki is None:
        L.t(1, 1, BEZ_SOGLASOVANIYA, perenos=True, vertikal="top")
        print("  ! Вывод не найден (%s): на первом листе стоит подсказка." % os.path.relpath(VYVOD, KOREN))
        return L
    r = 1
    if ustarel:
        L.t(r, 1, VYVOD_USTAREL, zhirnyj=True, perenos=True, vertikal="top", cvet=KRASNYJ_TEKST)
        r += 1
        preduprezhdenie("Вывод старше dannye/tablo.json — на листе стоит пометка «написан по старым цифрам».")
    for stroka in stroki:
        if stroka.strip() == "":
            r += 1
            continue
        zagolovok = re.match(r"^#{1,3} +(.*)$", stroka)
        if zagolovok:
            L.t(r, 1, zagolovok.group(1), zhirnyj=True, razmer=12, perenos=True, vertikal="top")
        else:
            L.t(r, 1, stroka, perenos=True, vertikal="top")
        r += 1
    return L


# ── лист 2: Год ───────────────────────────────────────────────────────────────────────────────────
def god_shapka(L, r, d, p):
    period = d.get("period") or {}
    f = d.get("finansy") or {}
    stroki = [("Период записей (программа записи)", "%s – %s" % (data_rus(period.get("s")), data_rus(period.get("po")))
               if period.get("s") and period.get("po") else NET_DANNYH)]
    if f.get("okno") and po_banku(d):
        stroki.append(("Период денег (выписка банка)", mes_period(f["okno"]["s"], f["okno"]["po"])))
    stroki.append(("Данные на", data_rus(d.get("dannye_na"))))
    for podpis, znachenie in stroki:
        L.t(r, 1, podpis, zhirnyj=True)
        L.t(r, 2, znachenie, do=6, gorizont="left")
        r += 1
    verdikt = p.get("verdikt")
    L.t(r, 1, "Проверка цифр", zhirnyj=True)
    if verdikt:
        L.t(r, 2, verdikt, zhirnyj=True, gorizont="center",
            zalivka=ZELENYJ if "ВЫПУСК" in str(verdikt).upper() else KRASNYJ)
    else:
        L.t(r, 2, NET_DANNYH, do=6, cvet=SERYJ_TEKST, kursiv=True, gorizont="left")
    return r + 2


def god_dohody(L, r, d):
    f = d["finansy"]
    bank = po_banku(d)
    vb = f["vyruchka_bez_moms"]
    r = zagolovok_bloka(L, r, "Доходы и расходы за 12 месяцев", 6)
    r = shapka(L, r, ["Статья", "За год, kr", "В месяц, kr", "Доля выручки без moms", "Норма", "Факт / оценка"])
    est_minus = [False]
    est_ocenka = [False]

    def pisat(podpis, god, dolya, norma="—", status="", mes=None, zhirnyj=False, seryj=False):
        nonlocal r
        stil = dict(zhirnyj=zhirnyj, kursiv=seryj, cvet=SERYJ_TEKST if seryj else None)
        L.t(r, 1, podpis, perenos=True, **stil)
        L.n(r, 2, god, **stil)
        L.n(r, 3, okrugl(god / 12.0) if mes is None else mes, **stil)
        L.n(r, 4, dolya, format=F_DOLYA, **stil)
        L.t(r, 5, norma, gorizont="center", **stil)
        L.t(r, 6, status, gorizont="center", **stil)
        r += 1

    def doliu(x):
        return x / float(vb) if vb else None

    pisat("Оплаты клиентов (вкл. moms)" if bank else "Выручка с клиентов (вкл. moms)", f["vyruchka_s_moms"], doliu(f["vyruchka_s_moms"]))
    pisat("Moms к уплате (два последних полугодия)" if bank else "Moms 25 %", f["moms"], doliu(f["moms"]), "ставка DK")
    pisat("Выручка после moms" if bank else "Выручка компании (без moms)", vb, doliu(vb), zhirnyj=True)
    stroki = f["stroki"]

    def stati(nizhe):
        for s in stroki:
            if bool(s.get("nizhe_ebitda")) != nizhe:
                continue
            status = s.get("status")
            seryj = status != "факт"
            est_ocenka[0] = est_ocenka[0] or seryj
            est_minus[0] = est_minus[0] or s["god"] < 0
            pisat(podpis_stati(s, bank), s["god"], s.get("dolya"), s.get("benchmark") or "—",
                  podpis_statusa(status), mes=s.get("mes"), seryj=seryj)

    stati(False)
    pisat("EBITDA", f["ebitda"], doliu(f["ebitda"]), "10–18 %", zhirnyj=True)
    stati(True)
    pisat("Результат до налога на прибыль" if bank else "Прибыль до налога", f["do_naloga"], doliu(f["do_naloga"]), "8–15 %", zhirnyj=True)
    pisat("Налог на прибыль (уплачено)" if bank else "Selskabsskat 22 %", f["nalog"], doliu(f["nalog"]), "22 %")
    pisat("Результат: остаётся салону" if bank else "Чистая прибыль", f["chistaya"], doliu(f["chistaya"]), "8–15 %", zhirnyj=True)
    L.t(r, 1, "Маржа (чистая прибыль к выручке без moms)", zhirnyj=True, perenos=True)
    L.n(r, 2, f["marzha"], format=F_DOLYA, zhirnyj=True)
    r += 1
    if est_minus[0]:
        r = zametka(L, r, "Расходы показаны положительными числами. Число со знаком минус в строке расходов (красное) — это деньги, "
                          "пришедшие в салон: они уменьшают расходы.", 6)
    if est_ocenka[0]:
        r = zametka(L, r, "Серым курсивом — оценка (модель), а не факт: её нужно подтвердить у бухгалтера.", 6)
    return r + 1


def god_klienty(L, r, d):
    f = d["finansy"]
    razb = d.get("razbudit") or {}
    r = zagolovok_bloka(L, r, "Клиенты", 6)
    r = shapka(L, r, ["Показатель", "Значение"])
    for podpis, znachenie in (
            ("Визитов за год", f.get("vizitov")),
            ("Средний чек, kr", f.get("chek")),
            ("Клиентов за год", f.get("klientov")),
            ("Пора разбудить, человек", razb.get("vsego")),
            ("Из них согласие на SMS, человек", razb.get("sms_da")),
            ("Сколько приносили салону за всё время, kr", razb.get("prinesli")),
            ("Если каждый вернётся хотя бы один раз, kr", razb.get("potencial"))):
        L.t(r, 1, podpis, perenos=True)
        L.n(r, 2, znachenie)
        r += 1
    return r + 1


def god_iz_100(L, r, d):
    f = d["finansy"]
    podpisi = PODPISI_100_BANK if po_banku(d) else PODPISI_100
    r = zagolovok_bloka(L, r, "Из 100 kr клиента", 6)
    r = shapka(L, r, ["Куда уходят деньги", "kr из 100 kr"])
    for x in f["iz_100"]:
        L.t(r, 1, podpisi.get(x["id"], x["id"]), perenos=True)
        L.n(r, 2, x["kr"], format=F_SOTYE)
        r += 1
    return r + 1


def god_bezubytochnost(L, r, d):
    be = d["finansy"]["bezubytochnost"]
    r = zagolovok_bloka(L, r, "Безубыточность", 6)
    r = shapka(L, r, ["Показатель", "Значение"])
    for klyuch, podpis, vid in PODPISI_BEZUBYTOCHNOSTI:
        L.t(r, 1, podpis, perenos=True)
        L.n(r, 2, be[klyuch], format=FORMATY[vid])
        r += 1
    return r + 1


def scenarij_tekst(s, f):
    """Название сценария и «чем подкреплено» — как на табло (T.ru.sc и T.ru.scBasis)."""
    i = s.get("id")
    if i == "seychas":
        return "Сейчас", "чистыми после налога — %s" % k100(f["chistaya"])
    if i == "roznica":
        return "Розница %s от сервиса" % procent_tekst(s["dolya_vyruchki"]), "товар для продажи в салоне"
    if i == "arenda":
        seychas = [x for x in f["stroki"] if x.get("id") == "arenda"][0]["mes"]
        return "Аренда %s → %s kr/мес" % (chislo_tekst(seychas), chislo_tekst(s["novaya_v_mesyac"])), \
            "переговоры или субаренда пустых часов"
    if i == "vizity":
        return "+%s визитов" % procent_tekst(s["prirost"]), "больше визитов той же командой"
    if i == "perezapis":
        return "Перезапись: интервал %s → %s дней" % (s["interval_seychas"], s["interval_cel"]), \
            "+%s визитов, мощность есть" % s["plus_vizitov"]
    return str(i), ""


def god_scenarii(L, r, d):
    f = d["finansy"]
    r = zagolovok_bloka(L, r, "Сценарии: что меняем", 6)
    L.t(r, 1, "Что меняем", zhirnyj=True, zalivka=SVETLO_SERYJ, ramka="niz")
    L.t(r, 2, "Прибыль до налога за год, kr", zhirnyj=True, perenos=True, zalivka=SVETLO_SERYJ, ramka="niz", gorizont="center")
    L.t(r, 3, "Чем подкреплено", do=6, zhirnyj=True, zalivka=SVETLO_SERYJ, ramka="niz", gorizont="left")
    L.vysota(r, 32)
    r += 1
    for s in f["scenarii"]:
        nazvanie, osnovanie = scenarij_tekst(s, f)
        stil = dict(zhirnyj=(s.get("id") == "seychas"))
        L.t(r, 1, nazvanie, perenos=True, **stil)
        L.n(r, 2, s["pribyl"], **stil)
        L.t(r, 3, osnovanie, do=6, perenos=True)
        r += 1
    r = zametka(L, r, "С каждой дополнительной кроны прибыли 22 øre уйдут на selskabsskat.", 6)
    return r + 1


def god_gosudarstvu(L, r, p):
    g = p["gosudarstvu_iz_1000"]
    r = zagolovok_bloka(L, r, "Из 1000 kr клиента государству", 6)
    r = shapka(L, r, ["Кому и за что", "kr из 1000 kr"])
    for klyuch, podpis in PODPISI_GOSUDARSTVU:
        L.t(r, 1, podpis, perenos=True)
        L.n(r, 2, g[klyuch])
        r += 1
    return r + 1


def list_god(d, p):
    L = List("Год", {1: 46, 2: 15, 3: 15, 4: 16, 5: 14, 6: 14})
    L.t(1, 1, "Год: доходы, расходы и клиенты", zhirnyj=True, razmer=16)
    L.vysota(1, 26)
    r = god_shapka(L, 3, d, p)
    r = blok(L, r, "Доходы и расходы за 12 месяцев", 6, god_dohody, d)
    r = blok(L, r, "Клиенты", 6, god_klienty, d)
    r = blok(L, r, "Из 100 kr клиента", 6, god_iz_100, d)
    r = blok(L, r, "Безубыточность", 6, god_bezubytochnost, d)
    r = blok(L, r, "Сценарии: что меняем", 6, god_scenarii, d)
    blok(L, r, "Из 1000 kr клиента государству", 6, god_gosudarstvu, p)
    return L


# ── лист 3: Деньги ────────────────────────────────────────────────────────────────────────────────
def dengi_dlina(b_nazvanie, spisok, n):
    if spisok is None or len(spisok) != n:
        raise ValueError("в %s %s значений вместо %d" % (b_nazvanie, "нет" if spisok is None else len(spisok), n))


def dengi_stroka(L, r, n, podpis, znacheniya, zhirnyj=False, otstup=0):
    """Строка таблицы «Деньги»: двенадцать месяцев и «За год» формулой SUM с посчитанным значением."""
    stil = dict(zhirnyj=zhirnyj)
    L.t(r, 1, podpis, otstup=otstup, **stil)
    for i, v in enumerate(znacheniya):
        L.n(r, 2 + i, v, **stil)
    L.n(r, n + 2, sum(znacheniya), formula="SUM(B%d:%s%d)" % (r, bukva(n + 1), r), zhirnyj=True)


def dengi_itog(L, r, n, podpis, a, z, znacheniya):
    """Итоговая строка: по месяцам SUM(...) вниз по колонке (строки a..z), с посчитанным значением."""
    stil = dict(zhirnyj=True, ramka="verh")
    L.t(r, 1, podpis, **stil)
    for i, v in enumerate(znacheniya):
        kol = bukva(2 + i)
        L.n(r, 2 + i, v, formula="SUM(%s%d:%s%d)" % (kol, a, kol, z), **stil)
    L.n(r, n + 2, sum(znacheniya), formula="SUM(B%d:%s%d)" % (r, bukva(n + 1), r), **stil)


def dengi_prihod(L, r, b, n):
    prihod = b["prihod"]
    klienty = prihod["klienty_po_mesyacam"]
    vsego = prihod["po_mesyacam"]
    dengi_dlina("prihod.klienty_po_mesyacam", klienty, n)
    dengi_dlina("prihod.po_mesyacam", vsego, n)
    r = zagolovok_bloka(L, r, "Приход", n + 2)
    prochie = [vsego[i] - klienty[i] for i in range(n)]    # отдельно по месяцам в json нет: приход итого минус от клиентов
    dengi_stroka(L, r, n, "Приход от клиентов", klienty, otstup=1)
    dengi_stroka(L, r + 1, n, "Прочий приход", prochie, otstup=1)
    dengi_itog(L, r + 2, n, "Приход итого", r, r + 1, [klienty[i] + prochie[i] for i in range(n)])
    if abs(sum(prochie) - (prihod.get("prochie") or 0)) > n:
        preduprezhdenie("Лист «Деньги»: прочий приход за год (%s) не сходится с prihod.prochie в tablo.json (%s)." % (
            chislo_tekst(sum(prochie)), chislo_tekst(prihod.get("prochie") or 0)))
    return r + 3


def dengi_rashod(L, r, b, n):
    stati = b["stati"]
    for s in stati:
        dengi_dlina("статье %s" % s.get("id"), s["po_mesyacam"], n)
    r = zagolovok_bloka(L, r, "Расход", n + 2)
    gruppy = []
    for s in stati:
        if s.get("gruppa") not in gruppy:
            gruppy.append(s.get("gruppa"))
    pervaya = r
    summy = [0] * n
    for g in gruppy:
        L.t(r, 1, PODPISI_GRUPP.get(g, g or "Без группы"), zhirnyj=True, zalivka=SVETLO_SERYJ)
        L.zalit(r, 2, n + 2, zalivka=SVETLO_SERYJ)
        r += 1
        for s in stati:
            if s.get("gruppa") != g:
                continue
            dengi_stroka(L, r, n, s.get("nazvanie") or s.get("id"), s["po_mesyacam"], otstup=1)
            summy = [summy[i] + s["po_mesyacam"][i] for i in range(n)]
            r += 1
    dengi_itog(L, r, n, "Расход итого", pervaya, r - 1, summy)
    gotovye = b.get("rashod_po_mesyacam")
    if gotovye is not None and list(gotovye) != summy:
        preduprezhdenie("Лист «Деньги»: сумма статей по месяцам не совпала с rashod_po_mesyacam в tablo.json.")
    return r + 2


def dengi_ostatok(L, r, b, n):
    saldo = b["saldo"]["po_mesyacam"]
    dengi_dlina("saldo.po_mesyacam", saldo, n)
    stil = dict(zhirnyj=True, ramka="verh_niz", zalivka=SVETLO_SERYJ)
    L.t(r, 1, "Остаток на счету на конец месяца", **stil)
    for i, v in enumerate(saldo):
        L.n(r, 2 + i, v, **stil)
    L.zalit(r, n + 2, n + 2, **stil)
    return r + 2


def dengi_primechaniya(L, r, b, n):
    saldo = b.get("saldo") or {}
    if all(k in saldo for k in ("posledn_data", "posledn", "nedel")):
        r = zametka(L, r, "Остаток на %s: %s kr, хватит примерно на %s нед." % (
            data_rus(saldo["posledn_data"]), chislo_tekst(saldo["posledn"]), ("%.1f" % saldo["nedel"]).replace(".", ",")),
            n + 2, cvet=None, kursiv=False, zhirnyj=True)
    else:
        r = zametka(L, r, "Остаток на конец выписки: %s." % NET_DANNYH, n + 2, cvet=None, kursiv=False, zhirnyj=True)
    if b.get("po"):
        r = zametka(L, r, "Выписка заканчивается %s." % data_rus(b["po"]), n + 2, cvet=None, kursiv=False)
    r = zametka(L, r, "«За год» в каждой строке — сумма двенадцати месяцев. От годовых цифр на листе «Год» она может отличаться "
                      "на 1–2 kr: месяцы округлены по отдельности.", n + 2)
    return r


def list_dengi(d):
    b = d.get("bank") or {}
    mesyacy = b.get("mesyacy") or []
    n = len(mesyacy)
    L = List("Деньги", dict([(1, 38)] + [(2 + i, 11) for i in range(max(n, 12))] + [(2 + max(n, 12), 13)]))
    if not n:
        preduprezhdenie("Лист «Деньги»: в tablo.json нет bank.mesyacy — лист пустой.")
        L.t(1, 1, "Деньги по выписке банка", zhirnyj=True, razmer=16)
        L.t(3, 1, NET_DANNYH, cvet=SERYJ_TEKST, kursiv=True)
        return L
    L.zakrep = (1, 2)
    L.t(1, 1, "Деньги по выписке банка · %s" % mes_period(mesyacy[0], mesyacy[-1]), zhirnyj=True, razmer=16)
    L.vysota(1, 26)
    shapka(L, 2, ["Статья, kr"] + [mes_podpis(m) for m in mesyacy] + ["За год"])
    L.vysota(2, 20)
    r = 3
    r = blok(L, r, "Приход", n + 2, dengi_prihod, b, n)
    r = blok(L, r, "Расход", n + 2, dengi_rashod, b, n)
    r = blok(L, r, "Остаток на счету на конец месяца", n + 2, dengi_ostatok, b, n)
    blok(L, r, "Примечания", n + 2, dengi_primechaniya, b, n)
    return L


# ── лист 4: Налоги ────────────────────────────────────────────────────────────────────────────────
def nalogi_god(L, r, d):
    n = d["nalogi"]
    r = zagolovok_bloka(L, r, "За год: что компания платит за 12 месяцев", 7)
    r = shapka(L, r, ["Налог", "За год к уплате, kr", "Moms исходящий, kr", "Moms входящий, kr", "База и ставка",
                      "Периодичность", "Чьи это деньги"])
    L.vysota(r - 1, 32)
    for x in n["god"]:
        podpisi = PODPISI_NALOGOV.get(x["id"]) or (x["id"], "", "", "")
        L.t(r, 1, podpisi[0], zhirnyj=True)
        L.n(r, 2, x["summa"], format=F_SKOBKI if x.get("obyazatelstvo") else F_DENGI)
        if x["id"] == "moms":
            L.n(r, 3, x.get("ishodyashchiy"))
            L.n(r, 4, x.get("vhodyashchiy"))
        L.t(r, 5, podpisi[1].replace("{b}", k100(x.get("baza") or 0)), perenos=True)
        L.t(r, 6, podpisi[2], perenos=True)
        L.t(r, 7, podpisi[3], perenos=True)
        r += 1
    L.t(r, 1, "Всего налогов", zhirnyj=True, ramka="verh")
    L.n(r, 2, n["vsego"], zhirnyj=True, ramka="verh")
    L.zalit(r, 3, 7, ramka="verh")
    r += 1
    L.t(r, 1, "из них собственные расходы салона")
    L.n(r, 2, n["svoi"])
    r += 1
    L.t(r, 1, "Доля налогов от выручки без moms")
    L.n(r, 2, n["dolya_vyruchki"], format=F_DOLYA)
    r += 1
    r = zametka(L, r, "Feriepenge в «Всего налогов» не входят: это деньги сотрудников, отложенные на отпуск.", 7)
    return r + 1


def podpis_otlozhit(x, n):
    """Подписи строк «отложить на счёт» — как на табло (T.ru.acc)."""
    if x["id"] == "moms":
        srok = [k for k in n.get("kalendar") or [] if k["id"] == "moms" and k.get("god") == x.get("god") and k.get("pol") == x.get("pol")]
        if x.get("polnoe"):
            return "Moms за %s-е полугодие %s, срок %s" % (x["pol"], x["god"], data_rus(srok[0]["data"]) if srok else "")
        return "Moms, накопленный с 1 %s" % ("января", "июля")[0 if x["pol"] == 1 else 1]
    if x["id"] == "a_skat":
        return "A-skat и AM-bidrag за %s%s" % (MESYACY[x["mes"] - 1], " (накоплено)" if x.get("nakopleno") else "")
    return "Selskabsskat, ставка к %s" % data_rus(x["data"])


def nalogi_na_schetu(L, r, d):
    n = d["nalogi"]
    r = zagolovok_bloka(L, r, "Отложить на счёт сейчас", 7)
    r = shapka(L, r, ["Что отложить", "Сумма, kr"])
    for x in n["na_schetu"]:
        L.t(r, 1, podpis_otlozhit(x, n), perenos=True)
        L.n(r, 2, x["summa"])
        r += 1
    L.t(r, 1, "Итого отложить", zhirnyj=True, ramka="verh")
    L.n(r, 2, n["na_schetu_itogo"], zhirnyj=True, ramka="verh")
    r += 1
    r = zametka(L, r, "Если на счету меньше этой суммы — салон уже живёт за счёт чужих денег, и разрыв всплывёт в ближайший срок платежа.", 7)
    return r + 1


def kalendar_nazvanie(k):
    if k["id"] == "moms":
        nazvanie = "Moms за %s-е полугодие %s" % (k["pol"], k["god"])
    elif k["id"] == "a_skat":
        nazvanie = "A-skat и AM-bidrag за %s" % MESYACY[k["mes"] - 1]
    else:
        nazvanie = "Acontoskat, %s-я ставка %s" % (k["nomer"], k["god"])
    return nazvanie + (" · прогноз" if k.get("prognoz") else "")


def kalendar_primechanie(k):
    if k["id"] == "moms":
        return "Прогноз: прошедшие месяцы — по записям, остальные — как год назад" if k.get("prognoz") \
            else "Полугодовой период: оборот меньше 5 млн kr"
    if k["id"] == "a_skat":
        return "10-е — выходной, срок сдвигается на понедельник" if k.get("sdvig") else "Ежемесячно, до 10-го числа"
    return "Половина ожидаемого налога на прибыль за год"


def nalogi_kalendar(L, r, d, segodnya):
    n = d["nalogi"]
    r = zagolovok_bloka(L, r, "Календарь платежей", 7)
    r = shapka(L, r, ["Платёж", "Срок", "Сумма, kr", "Статус"])
    L.t(r - 1, 5, "Комментарий", do=7, zhirnyj=True, zalivka=SVETLO_SERYJ, ramka="niz", gorizont="left")
    for k in n["kalendar"]:
        dnej = (dt.date.fromisoformat(k["data"][:10]) - segodnya).days
        status = "прошёл" if dnej < 0 else ("≤ 10 дней" if dnej <= 10 else "")
        zalivka = ZHELTYJ if status == "≤ 10 дней" else None
        seryj = status == "прошёл"
        stil = dict(zalivka=zalivka, kursiv=seryj, cvet=SERYJ_TEKST if seryj else None)
        L.t(r, 1, kalendar_nazvanie(k), perenos=True, **stil)
        L.data(r, 2, k["data"], **stil)
        L.n(r, 3, k["summa"], **stil)
        L.t(r, 4, status, gorizont="center", **stil)
        L.t(r, 5, kalendar_primechanie(k), do=7, perenos=True, **stil)
        r += 1
    r = zametka(L, r, "Статус на %s: «прошёл» — срок уже был; «≤ 10 дней» (жёлтым) — платить в ближайшие 10 дней. "
                      "Датские праздники в сроках не учтены: если срок выпал на праздник, проверьте дату на skat.dk." % data_rus(
                          segodnya.isoformat()), 7)
    return r + 1


def list_nalogi(d, segodnya):
    L = List("Налоги", {1: 40, 2: 16, 3: 16, 4: 16, 5: 48, 6: 32, 7: 38})
    L.t(1, 1, "Налоги", zhirnyj=True, razmer=16)
    L.vysota(1, 26)
    r = 3
    r = blok(L, r, "За год", 7, nalogi_god, d)
    r = blok(L, r, "Отложить на счёт сейчас", 7, nalogi_na_schetu, d)
    blok(L, r, "Календарь платежей", 7, nalogi_kalendar, d, segodnya)
    return L


# ── лист 5: Мастера ───────────────────────────────────────────────────────────────────────────────
def usloviya_tekst(m):
    """Тип оплаты мастера — как на табло (T.ru.uslTip)."""
    tip = m.get("tip")
    if tip == "procent":
        tekst = procent_tekst(m.get("dolya") or 0)
        if m.get("dolya_brovi"):
            tekst += " / " + procent_tekst(m["dolya_brovi"])
        tekst += " мастеру"
    elif tip == "oklad":
        tekst = "оклад %s kr" % chislo_tekst(m.get("oklad") or 0)
    elif tip == "arenda":
        tekst = "аренда места %s kr" % chislo_tekst(m.get("arenda_v_mesyac") or 0)
    else:
        tekst = "не сотрудник"
    if m.get("usloviya_ukazany") is False:
        tekst += " (условия не указаны — 50/50)"
    return tekst


def mastera_itogi(L, r, d):
    s = d["sotrudniki"]
    mastera = sorted(s["mastera"], key=lambda m: (bool(m.get("byvshij")), -(m.get("vklad") or 0)))
    r = zagolovok_bloka(L, r, "Итоги за период %s" % mes_period(s["period"]["s"], s["period"]["po"]), 11)
    r = shapka(L, r, ["Мастер", "Роль", "Тип оплаты", "Визитов", "Часов", "Оборот без moms, kr", "Оплата мастеру (стоимость), kr",
                      "Вклад салону, kr", "Вклад в день, kr", "Оборот в час, kr", "Бывший"])
    L.vysota(r - 1, 48)
    pervaya = r
    for m in mastera:
        L.t(r, 1, m["imya"], zhirnyj=True, perenos=True)
        L.t(r, 2, m.get("rol") or "", perenos=True)
        L.t(r, 3, usloviya_tekst(m), perenos=True)
        L.n(r, 4, m.get("vizity"))
        L.n(r, 5, m.get("chasov"), format=F_DESYATKI)
        L.n(r, 6, m.get("oborot_bez_moms"))
        L.n(r, 7, m["stoimost"] if "stoimost" in m else m.get("oplata"))
        L.n(r, 8, m.get("vklad"), zhirnyj=True)
        L.n(r, 9, m.get("vklad_na_den"))
        L.n(r, 10, m.get("oborot_na_chas"))
        L.t(r, 11, "да" if m.get("byvshij") else "нет", gorizont="center")
        r += 1
    posledniy = r - 1
    L.t(r, 1, "Итого", zhirnyj=True, ramka="verh")
    L.zalit(r, 2, 11, ramka="verh")
    for kol, klyuch, format in ((4, "vizity", F_DENGI), (5, "chasov", F_DESYATKI), (6, "oborot_bez_moms", F_DENGI),
                                (7, "stoimost", F_DENGI), (8, "vklad", F_DENGI)):
        znacheniya = [(m["stoimost"] if "stoimost" in m else m.get("oplata")) if klyuch == "stoimost" else m.get(klyuch) for m in mastera]
        summa = round(sum(v or 0 for v in znacheniya), 6)
        L.n(r, kol, summa, formula="SUM(%s%d:%s%d)" % (bukva(kol), pervaya, bukva(kol), posledniy), format=format,
            zhirnyj=True, ramka="verh")
    r += 1
    ne_mastera = ", ".join("%s, оклад %s kr в год" % (x["imya"], chislo_tekst(x.get("oplata") or 0)) for x in s.get("ne_mastera") or [])
    if ne_mastera:
        r = zametka(L, r, "В таблице только мастера, «Итого» — сумма по ним. Не мастера: %s." % ne_mastera, 11)
    r = zametka(L, r, "«Вклад салону» — оборот без moms минус всё, что стоит мастер (оплата, отпускные, ATP). У мастера на аренде места — "
                      "сама аренда. Оборот посчитан по прайсу: касса не ведётся, это оценка.", 11)
    return r + 1


def mastera_po_mesyacam(L, r, d):
    s = d["sotrudniki"]
    mastera = sorted(s["mastera"], key=lambda m: (bool(m.get("byvshij")), -(m.get("vklad") or 0)))
    mesyacy = s.get("mesyacy") or sorted(set(x["m"] for m in mastera for x in m["po_mesyacam"]))
    n = len(mesyacy)
    ctog = n + 2
    posl = bukva(n + 1)
    r = zagolovok_bloka(L, r, "Вклад салону по месяцам, kr", ctog)
    r = shapka(L, r, ["Мастер"] + [mes_podpis(m) for m in mesyacy] + ["Итого"])
    L.vysota(r - 1, 20)
    pervaya = r
    summy_mesyacev = [0] * n
    for m in mastera:
        po_mes = dict((x["m"], x["vklad"]) for x in m["po_mesyacam"])
        znacheniya = [po_mes.get(k, 0) for k in mesyacy]
        L.t(r, 1, m["imya"], zhirnyj=True)
        for i, v in enumerate(znacheniya):
            L.n(r, 2 + i, v)
            summy_mesyacev[i] += v
        L.n(r, ctog, sum(znacheniya), formula="SUM(B%d:%s%d)" % (r, posl, r), zhirnyj=True)
        r += 1
    posledniy = r - 1
    L.t(r, 1, "Итого", zhirnyj=True, ramka="verh")
    for i, v in enumerate(summy_mesyacev):
        kol = bukva(2 + i)
        L.n(r, 2 + i, v, formula="SUM(%s%d:%s%d)" % (kol, pervaya, kol, posledniy), zhirnyj=True, ramka="verh")
    L.n(r, ctog, sum(summy_mesyacev), formula="SUM(B%d:%s%d)" % (r, posl, r), zhirnyj=True, ramka="verh")
    r += 1
    r = zametka(L, r, "Сумма по месяцам чуть больше «Вклада салону» в таблице выше: ATP (взносы работодателя) в месячные цифры "
                      "не разнесён, он вычтен только из годового итога.", ctog)
    return r + 1


def list_mastera(d):
    L = List("Мастера", dict([(1, 24), (2, 20), (3, 26)] + [(c, 12) for c in range(4, 15)]))
    L.t(1, 1, "Мастера", zhirnyj=True, razmer=16)
    L.vysota(1, 26)
    L.t(2, 1, "Только для владелицы — не пересылать команде", zhirnyj=True, do=11, cvet=KRASNYJ_TEKST, zalivka=KRASNYJ)
    L.zakrep = (1, 2)
    r = 4
    r = blok(L, r, "Итоги за период", 11, mastera_itogi, d)
    blok(L, r, "Вклад салону по месяцам", 14, mastera_po_mesyacam, d)
    return L


# ── лист 6: Проверка ──────────────────────────────────────────────────────────────────────────────
def proverka_spisok(L, r, nazvanie, spisok, esli_pusto):
    r = zagolovok_bloka(L, r, nazvanie, 6)
    if spisok is None:
        L.t(r, 1, NET_DANNYH, do=6, cvet=SERYJ_TEKST, kursiv=True)
        r += 1
    elif not spisok:
        L.t(r, 1, esli_pusto, do=6)
        r += 1
    else:
        for tekst in spisok:
            L.t(r, 1, "• " + str(tekst), do=6, perenos=True, vertikal="top")
            r += 1
    return r + 1


def proverka_istochniki(L, r, d):
    r = zagolovok_bloka(L, r, "Источники данных", 6)
    r = shapka(L, r, ["Файл", "Тип", "Выгружен", "Период с", "Период по", "Строк"])
    for x in d["istochniki"]:
        L.t(r, 1, x.get("fajl") or "", perenos=True)
        L.t(r, 2, x.get("tip") or "")
        L.t(r, 3, x.get("vygruzhen") or "")
        L.t(r, 4, data_rus(x["s"]) if x.get("s") else "", gorizont="center")
        L.t(r, 5, data_rus(x["po"]) if x.get("po") else "", gorizont="center")
        L.n(r, 6, x.get("strok"))
        r += 1
    return r + 1


def list_proverka(d, p):
    L = List("Проверка", {1: 34, 2: 14, 3: 20, 4: 14, 5: 14, 6: 10})
    L.t(1, 1, "Проверка цифр", zhirnyj=True, razmer=16)
    L.vysota(1, 26)
    r = zagolovok_bloka(L, 3, "Вердикт", 6)
    L.t(r, 1, "Вердикт проверки", zhirnyj=True)
    verdikt = p.get("verdikt")
    if verdikt:
        L.t(r, 2, verdikt, do=3, zhirnyj=True, gorizont="center", zalivka=ZELENYJ if "ВЫПУСК" in str(verdikt).upper() else KRASNYJ)
    else:
        L.t(r, 2, NET_DANNYH, do=3, cvet=SERYJ_TEKST, kursiv=True, gorizont="left")
    r += 1
    L.t(r, 1, "Проверено")
    L.t(r, 2, data_vremya_rus(p.get("proveril")), do=3, gorizont="left")
    r += 2
    r = proverka_spisok(L, r, "Ошибки", p.get("oshibki"), "Ошибок нет")
    r = proverka_spisok(L, r, "Замечания", p.get("zamechaniya"), "Замечаний нет")
    r = proverka_spisok(L, r, "Что сошлось", p.get("ok"), "Нет данных о сверках")
    r = proverka_spisok(L, r, "Предупреждения расчёта", d.get("preduprezhdeniya"), "Предупреждений нет")
    r = blok(L, r, "Источники данных", 6, proverka_istochniki, d)
    r = zagolovok_bloka(L, r, "Когда посчитано", 6)
    L.t(r, 1, "Расчёт сделан", zhirnyj=True)
    L.t(r, 2, data_vremya_rus(d.get("sozdano")), do=3, gorizont="left")
    return L


# ── главная ───────────────────────────────────────────────────────────────────────────────────────
def prochitat_json(put, chto, obyazatelno):
    if not os.path.isfile(put):
        if obyazatelno:
            raise SystemExit("ОШИБКА: нет %s — сначала расчёт (raschet/raschet.py)." % chto)
        preduprezhdenie("Нет %s — на листах будет «%s»." % (chto, NET_DANNYH))
        return {}
    try:
        with open(put, encoding="utf-8") as f:
            dannye = json.load(f)
    except ValueError as oshibka:
        raise SystemExit("ОШИБКА: %s не читается (%s)." % (chto, oshibka))
    if not isinstance(dannye, dict):
        raise SystemExit("ОШИБКА: %s устроен не так, как ожидается." % chto)
    return dannye


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")   # чтобы русский текст не ломался в консоли Windows
    except (AttributeError, ValueError):
        pass
    segodnya = dt.date.today()
    d = prochitat_json(TABLO, "dannye/tablo.json", True)
    p = prochitat_json(PROVERKA, "dannye/proverka.json", False)
    # Список клиентов не нужен и в отчёт не попадёт: оставляем из раздела только четыре числа.
    razb = d.get("razbudit") if isinstance(d.get("razbudit"), dict) else {}
    d["razbudit"] = dict((k, razb.get(k)) for k in ("vsego", "sms_da", "prinesli", "potencial"))
    del razb

    dannye_na = str(d.get("dannye_na") or "без даты")
    imya_fajla = "Отчёт салона %s.xlsx" % re.sub(r"[\\/:*?\"<>|]", "-", dannye_na)
    print("Собираю Excel-отчёт: данные на %s." % dannye_na)

    listy = []
    for nazvanie, sobrat in (("Вывод", lambda: list_vyvod()), ("Год", lambda: list_god(d, p)), ("Деньги", lambda: list_dengi(d)),
                             ("Налоги", lambda: list_nalogi(d, segodnya)), ("Мастера", lambda: list_mastera(d)),
                             ("Проверка", lambda: list_proverka(d, p))):
        listy.append(sobrat())
        print("  лист «%s»: готов" % nazvanie)

    os.makedirs(PAPKA, exist_ok=True)
    put = os.path.join(PAPKA, imya_fajla)
    vremenno = put + ".tmp"
    try:
        sobrat_xlsx(vremenno, listy)
        proverit_xlsx(vremenno, len(listy))
        os.replace(vremenno, put)
    except PermissionError:
        raise SystemExit("ОШИБКА: не удалось записать «%s» — закройте этот файл в Excel и запустите ещё раз." % imya_fajla)
    finally:
        if os.path.isfile(vremenno):
            os.remove(vremenno)
    print("OK: Отчёты/%s" % imya_fajla)


if __name__ == "__main__":
    try:
        main()
    except SystemExit as vyhod:
        if vyhod.code not in (None, 0):
            print(vyhod.code)
            sys.exit(1)
    except Exception as oshibka:   # noqa: BLE001 — любую поломку показываем одной строкой
        print("ОШИБКА: %s: %s" % (type(oshibka).__name__, oshibka))
        sys.exit(1)

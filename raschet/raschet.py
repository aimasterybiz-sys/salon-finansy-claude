#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Расчёт табло салона: финансы за 12 месяцев, налоги и клиенты, которых стоит разбудить.

Читает:
  ISTOCHNIKI/zapisi/*.csv|xlsx выгрузки программы записи клиентов: записи (дата, клиент, мастер, услуга…)
                               и контакты клиентов (телефон, email, согласие на SMS) — в любом количестве файлов;
                               какие столбцы что значат — nastrojki/zapisi.json (модуль zapisi.py)
  nastrojki/prajs.json         цены услуг
  nastrojki/dopushcheniya.json затраты, налоговые параметры, правила списка «кого разбудить»
Пишет:
  dannye/tablo.json            все числа для табло (открывается только по паролю)
  dannye/kogo-razbudit.csv     список для обзвона с телефонами и email (UTF-8, разделитель «;», открывается в Excel)

Запуск из корня проекта:  python3 raschet/raschet.py     (Windows: py -3 raschet\\raschet.py)
В конце печатает OK или ОШИБКА. Считает только по файлам: чего нет в файлах, того нет и в табло.
Нужен только стандартный Python 3.8+, ничего ставить не надо.
"""
import csv
import datetime as dt
import glob
import io
import json
import os
import re
import statistics
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bank  # noqa: E402  деньги по выписке банка
import zapisi  # noqa: E402  выгрузки программы записи клиентов
import sotrudniki  # noqa: E402  сотрудники в деньгах и календарь услуг

KOREN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PRAJS = os.path.join(KOREN, "nastrojki", "prajs.json")
DOPUSHCHENIYA = os.path.join(KOREN, "nastrojki", "dopushcheniya.json")
VYHOD = os.path.join(KOREN, "dannye", "tablo.json")
VYHOD_CSV = os.path.join(KOREN, "dannye", "kogo-razbudit.csv")

NE_USLUGI = {"pause", "lukket", "frokost", "ferie", "fri", "syg"}   # служебные записи в календаре, не визиты
preduprezhdeniya = []


def preduprezhdenie(tekst):
    preduprezhdeniya.append(tekst)
    print("  ! " + tekst)


# ── чтение выгрузок программы записи (модуль zapisi.py, столбцы — в nastrojki/zapisi.json) ─────
prochitat_tekst = zapisi.prochitat_tekst
razobrat_datu = zapisi.razobrat_datu


def zagruzit():
    k = zapisi.karta()
    fajly = zapisi.fajly()
    if not fajly:
        raise SystemExit("ОШИБКА: в папке ISTOCHNIKI/zapisi нет ни одной выгрузки записей (.csv или .xlsx). "
                         "Положите выгрузку во «Входящие»; если программа записи новая — скажите Claude «подключи запись клиентов».")
    vygruzki, kontakty, istochniki, fajly_kontaktov = [], {}, [], []
    for put in fajly:
        vid, shapka, stroki_fajla, moment = zapisi.prochitat_vygruzku(put, k)
        imya = os.path.basename(put)
        if vid is None:
            preduprezhdenie("Файл %s не похож на выгрузку записей или клиентов (столбцы не совпадают с nastrojki/zapisi.json) — пропускаю. "
                            "Если это новая программа записи — скажите Claude «подключи запись клиентов»." % imya)
            continue
        if moment is None:
            moment = dt.datetime.fromtimestamp(os.path.getmtime(put))
        if vid == "zapisi":
            stroki = [r for r in (zapisi.stroka_zapisi(z, k) for z in stroki_fajla) if r]
            if not stroki:
                preduprezhdenie("В файле %s нет ни одной записи с датой — пропускаю." % imya)
                continue
            s, po = min(r["data"] for r in stroki), max(r["data"] for r in stroki)
            vygruzki.append({"fajl": imya, "moment": moment, "s": s, "po": po, "stroki": stroki})
            istochniki.append({"fajl": imya, "tip": "записи", "vygruzhen": moment.strftime("%Y-%m-%d %H:%M"),
                               "s": s.isoformat(), "po": po.isoformat(), "strok": len(stroki)})
        else:
            fajly_kontaktov.append((moment, imya, stroki_fajla))
    # контакты: сначала старые файлы, потом свежие — свежее значение перекрывает старое
    for moment, imya, stroki_fajla in sorted(fajly_kontaktov, key=lambda x: x[0]):
        n = 0
        for z in stroki_fajla:
            kl, dannye = zapisi.stroka_kontakta(z, k)
            if not kl:
                continue
            kont = kontakty.setdefault(kl, {})
            for pole_, v in dannye.items():
                if v:
                    kont[pole_] = v
            n += 1
        istochniki.append({"fajl": imya, "tip": "контакты", "vygruzhen": moment.strftime("%Y-%m-%d %H:%M"), "strok": n})
    if not vygruzki:
        raise SystemExit("ОШИБКА: среди файлов в ISTOCHNIKI/zapisi нет ни одной выгрузки записей. "
                         "Скажите Claude «подключи запись клиентов» — он посмотрит файл и настроит столбцы.")
    # контакты прямо из записей (если в выгрузке записей есть телефон/email — отдельный файл клиентов не обязателен)
    for v in vygruzki:
        for r in v["stroki"]:
            kont = kontakty.setdefault(r["klient"], {})
            for pole_ in ("imya", "telefon", "email"):
                if r.get(pole_) and not kont.get(pole_):
                    kont[pole_] = r[pole_]
    return vygruzki, kontakty, istochniki


def dopolnit_prajs(prajs, vygruzki):
    """Если в выгрузке есть цена услуги, а в прайсе такой услуги нет — берём обычную (медианную) цену из выгрузки."""
    ceny = {}
    for v in vygruzki:
        for r in v["stroki"]:
            if r.get("cena") and r["cena"] > 0 and r["usluga"]:
                ceny.setdefault(r["usluga"].lower(), []).append(r["cena"])
    dobavleno = 0
    for u, spisok in ceny.items():
        if u not in prajs:
            prajs[u] = [statistics.median(spisok), None]
            dobavleno += 1
    if dobavleno:
        print("  цены %d услуг взяты из выгрузки записей (в прайсе их нет)" % dobavleno)
    return prajs


def sobrat_uslugi(vygruzki):
    """Одна услуга одному клиенту в один день — одна строка. На каждую дату берётся самая свежая выгрузка, которая её покрывает."""
    po_svezhesti = sorted(vygruzki, key=lambda v: v["moment"], reverse=True)
    vse_daty = set()
    for v in vygruzki:
        for r in v["stroki"]:
            vse_daty.add(r["data"])
    istochnik_daty = {}
    for d in vse_daty:
        for v in po_svezhesti:
            if v["s"] <= d <= v["po"]:
                istochnik_daty[d] = v["fajl"]
                break
    # некоторые программы (например, Admind) раздваивают запись: строка на стол и строка на мастера — оставляем строку мастера
    stoly = set()
    put_s = os.path.join(KOREN, "nastrojki", "sotrudniki.json")
    if os.path.isfile(put_s):
        stoly = {x.lower() for x in json.load(open(put_s, encoding="utf-8"))["stoly"]["spisok"]}
    vybrannye = {}
    for v in vygruzki:
        for r in v["stroki"]:
            if istochnik_daty.get(r["data"]) != v["fajl"] or not r["klient"]:
                continue
            if r["usluga"].strip().lower() in NE_USLUGI or not r["usluga"]:
                continue
            kl = (r["data"], r["klient"], r["usluga"].lower())
            tek = vybrannye.get(kl)
            if tek is None or (tek["master"].lower() in stoly and r["master"].lower() not in stoly):
                vybrannye[kl] = r
    return list(vybrannye.values())


def cena(prajs, usluga, net_ceny):
    """Цена по прайсу. Программы записи иногда обрезают длинные названия, поэтому при неточном совпадении
    берётся самое длинное название из прайса, с которого начинается услуга (или наоборот)."""
    u = usluga.lower()
    p = prajs.get(u)
    if p is None:
        podhodyat = [k for k in prajs if len(k) >= 12 and (u.startswith(k) or k.startswith(u))]
        if podhodyat:
            p = prajs[max(podhodyat, key=len)]
    if p is None:
        net_ceny[usluga] = net_ceny.get(usluga, 0) + 1
        return 0.0
    return float(p[0] or 0)


def mesyac_nazad(d, n):
    vsego = d.year * 12 + (d.month - 1) - n
    return dt.date(vsego // 12, vsego % 12 + 1, 1)


def konec_mesyaca(d):
    sled = mesyac_nazad(d, -1)
    return sled - dt.timedelta(days=1)


def rabochiy_den(d):
    while d.weekday() >= 5:      # суббота, воскресенье → понедельник
        d += dt.timedelta(days=1)
    return d


def okr(x, shag=100):
    return int(round(x / shag) * shag)


def summa_zatrat(z, vyr_bez):
    if z.get("dolya_vyruchki") is not None:
        return vyr_bez * float(z["dolya_vyruchki"])
    if z.get("v_mesyac") is not None:
        return 12 * float(z["v_mesyac"])
    return float(z.get("v_god") or 0)


def raschet():
    novye = zapisi.nastroit_papku()
    if novye:
        print("  первый запуск: шаблоны настроек скопированы в nastrojki/: %s" % ", ".join(novye))
    print("Расчёт табло салона")
    vygruzki, kontakty, istochniki = zagruzit()
    prajs_fajl = json.load(open(PRAJS, encoding="utf-8"))
    prajs = {re.sub(r"\s+", " ", k).strip().lower(): v for k, v in prajs_fajl["uslugi"].items()}
    prajs = dopolnit_prajs(prajs, vygruzki)
    dop = json.load(open(DOPUSHCHENIYA, encoding="utf-8"))

    dannye_na = max(v["moment"] for v in vygruzki).date()
    uslugi = sobrat_uslugi(vygruzki)
    proshlye = [r for r in uslugi if r["data"] <= dannye_na]
    budushchie = [r for r in uslugi if r["data"] > dannye_na]
    print("  данные на %s: %d строк услуг в прошлом, %d будущих" % (dannye_na.strftime("%d.%m.%Y"), len(proshlye), len(budushchie)))

    # период: 12 полных месяцев перед месяцем выгрузки
    period_s = mesyac_nazad(dannye_na, 12)
    period_po = konec_mesyaca(mesyac_nazad(dannye_na, 1))
    pokryto_s = min(v["s"] for v in vygruzki)
    if pokryto_s > period_s:
        preduprezhdenie("Выгрузки начинаются %s, а период — %s: выручка за год будет занижена. Выгрузите записи с начала периода."
                        % (pokryto_s.strftime("%d.%m.%Y"), period_s.strftime("%d.%m.%Y")))

    net_ceny = {}
    vyruchka_po_mesyacam = {}
    for r in proshlye:
        kl = r["data"].strftime("%Y-%m")
        vyruchka_po_mesyacam[kl] = vyruchka_po_mesyacam.get(kl, 0.0) + cena(prajs, r["usluga"], net_ceny)

    v_periode = [r for r in proshlye if period_s <= r["data"] <= period_po]
    net_ceny = {}
    vyr = sum(cena(prajs, r["usluga"], net_ceny) for r in v_periode)
    vizity = {(r["data"], r["klient"]) for r in v_periode}
    klienty_perioda = {r["klient"] for r in v_periode}
    if net_ceny:
        spisok = sorted(net_ceny.items(), key=lambda x: -x[1])
        preduprezhdenie("Нет цены в прайсе у %d услуг (%d строк, посчитаны как 0 kr): %s. Добавьте цены через навык nastroyka-finansov."
                        % (len(spisok), sum(net_ceny.values()), ", ".join("%s ×%d" % s for s in spisok[:8])))

    moms = float(dop["stavki"]["moms"])
    sskat = float(dop["stavki"]["selskabsskat"])
    moms_dolya = moms / (1 + moms)                     # 20 % от суммы с moms
    vyr_bez = vyr / (1 + moms)

    # ── отчёт о прибыли ──
    stroki, vse_fakt = [], True
    for z in dop["zatraty"]:
        s = summa_zatrat(z, vyr_bez)
        vse_fakt = vse_fakt and z.get("status") == "факт"
        stroki.append({"id": z["id"], "nazvanie": z.get("nazvanie", ""), "god": round(s), "mes": round(s / 12), "dolya": s / vyr_bez if vyr_bez else 0,
                       "benchmark": z.get("benchmark", "—"), "status": z.get("status", "модель"),
                       "istochnik": z.get("istochnik", ""), "nizhe_ebitda": bool(z.get("nizhe_ebitda")),
                       "peremennaya": bool(z.get("peremennaya"))})
    ebitda = vyr_bez - sum(s["god"] for s in stroki if not s["nizhe_ebitda"])
    do_naloga = ebitda - sum(s["god"] for s in stroki if s["nizhe_ebitda"])
    nalog = max(0.0, do_naloga) * sskat
    chistaya = do_naloga - nalog

    def za_god(id_):
        return sum(s["god"] for s in stroki if s["id"] == id_)

    zarplaty = za_god("zarplaty")
    iz_100 = []
    if vyr:
        k = 100.0 / vyr
        prochee = sum(s["god"] for s in stroki if s["id"] not in ("zarplaty", "vznosy", "arenda", "raskhodniki")) + nalog
        iz_100 = [
            {"id": "moms", "kr": round(vyr * moms_dolya * k, 2)},
            {"id": "zarplaty_vznosy", "kr": round((zarplaty + za_god("vznosy")) * k, 2)},
            {"id": "arenda", "kr": round(za_god("arenda") * k, 2)},
            {"id": "raskhodniki", "kr": round(za_god("raskhodniki") * k, 2)},
            {"id": "prochee", "kr": round(prochee * k, 2)},
            {"id": "vladelcu", "kr": round(chistaya * k, 2)},
        ]

    peremennaya_dolya = sum(float(z.get("dolya_vyruchki") or 0) for z in dop["zatraty"] if z.get("peremennaya"))
    postoyannye = sum(s["god"] for s in stroki if not s["peremennaya"])
    vklad = (1 - moms_dolya) * (1 - peremennaya_dolya)          # сколько остаётся с каждой кроны клиента
    tochka_god = postoyannye / vklad if vklad else 0
    chek = vyr / len(vizity) if vizity else 0
    zapas_mes = vyr / 12 - tochka_god / 12

    scenarii = [{"id": "seychas", "pribyl": round(do_naloga)}]
    for sc in dop.get("scenarii", []):
        if sc["id"] == "roznica":
            delta = float(sc["dolya_vyruchki"]) * vyr_bez * float(dop["roznica_marzha"]["summa"])
        elif sc["id"] == "arenda":
            sejchas = za_god("arenda") / 12.0
            novaya = sejchas - float(sc["snizhenie_v_mesyac"]) if "snizhenie_v_mesyac" in sc else float(sc["novaya_v_mesyac"])
            sc = dict(sc, novaya_v_mesyac=round(novaya))
            delta = (sejchas - novaya) * 12
        elif sc["id"] == "vizity":
            delta = float(sc["prirost"]) * vyr * vklad
        elif sc["id"] == "perezapis":
            prirost = float(sc["interval_seychas"]) / float(sc["interval_cel"]) - 1
            sc = dict(sc, plus_vizitov=round(len(vizity) * prirost))
            delta = prirost * vyr * vklad
        else:
            continue
        scenarii.append(dict(sc, pribyl=round(do_naloga + delta)))

    finansy = {
        "vyruchka_s_moms": round(vyr), "moms": round(vyr * moms_dolya), "vyruchka_bez_moms": round(vyr_bez),
        "stroki": stroki, "ebitda": round(ebitda), "do_naloga": round(do_naloga), "nalog": round(nalog),
        "chistaya": round(chistaya), "marzha": chistaya / vyr_bez if vyr_bez else 0,
        "zatraty_fakt": vse_fakt, "vizitov": len(vizity), "klientov": len(klienty_perioda), "chek": round(chek),
        "iz_100": iz_100,
        "bezubytochnost": {"postoyannye": round(postoyannye), "vklad": vklad, "tochka_god": round(tochka_god),
                           "tochka_mes": round(tochka_god / 12), "seychas_mes": round(vyr / 12),
                           "zapas_mes": round(zapas_mes), "zapas_vizitov": round(zapas_mes / chek) if chek else 0},
        "scenarii": scenarii,
        "zarplaty_dolya": zarplaty / vyr_bez if vyr_bez else 0,
        "istochnik": "model",
    }

    # ── деньги по факту: если есть выписка банка, финансы считаются по ней ──
    bnk = bank.analiz(KOREN, dt.date.today(), preduprezhdenie)
    if bnk:
        finansy = bank.finansy(bnk, dop, vizity, chek)
        finansy["klientov"] = len(klienty_perioda)
        nalog, do_naloga, chistaya = finansy["nalog"], finansy["do_naloga"], finansy["chistaya"]
        if (dt.date.today() - dt.date.fromisoformat(bnk["po"])).days > 30:
            preduprezhdenie("Выписка банка заканчивается %s — цифры по деньгам старше месяца. Положите свежую выписку в ISTOCHNIKI/bank."
                            % dt.date.fromisoformat(bnk["po"]).strftime("%d.%m.%Y"))

    # ── налоги ──
    vhod_moms = float(dop["nalogi"]["vhodyashchiy_moms_v_god"]["summa"])
    a_skat_mes = float(dop["nalogi"]["a_skat_am_v_mesyac"]["summa"])
    ferie = float(dop["nalogi"]["feriepenge_dolya"]["summa"])
    vznosy = za_god("vznosy")
    moms_god = vyr * moms_dolya - vhod_moms
    ferie_god = zarplaty * ferie
    if bnk:                                   # налоги — сколько реально ушло со счёта за 12 месяцев
        a_skat_mes, vznosy, moms_god, ferie_god = bnk["a_skat_mes"], bnk["atp_god"], bnk["moms_god"], bnk["feriepenge_god"]
        vhod_moms = max(0.0, vyr * moms_dolya - moms_god)
    nalogi_god = [
        {"id": "moms", "summa": round(moms_god), "ishodyashchiy": round(vyr * moms_dolya), "vhodyashchiy": round(vhod_moms)},
        {"id": "a_skat", "summa": round(a_skat_mes * 12)},
        {"id": "vznosy", "summa": round(vznosy)},
        {"id": "ferie", "summa": round(ferie_god), "obyazatelstvo": not bnk, "uplacheno": bool(bnk)},
        {"id": "selskabsskat", "summa": round(nalog), "baza": round(do_naloga)},
    ]
    vsego = moms_god + a_skat_mes * 12 + vznosy + nalog

    def vyruchka_mesyaca(god, mes):
        return vyruchka_po_mesyacam.get("%04d-%02d" % (god, mes), 0.0)

    def moms_polugodiya(god, pol, do_daty=None):
        """Moms за полугодие: исходящий минус половина входящего. Незаконченное — прогноз по тем же месяцам прошлого года."""
        mesyacy = range(1, 7) if pol == 1 else range(7, 13)
        nakopleno, prognoz, chast = 0.0, 0.0, 0.0
        for m in mesyacy:
            nachalo = dt.date(god, m, 1)
            konec = konec_mesyaca(nachalo)
            if konec <= dannye_na:
                nakopleno += vyruchka_mesyaca(god, m) * moms_dolya
                chast += 1
            elif nachalo <= dannye_na:
                nakopleno += vyruchka_mesyaca(god, m) * moms_dolya
                dolya_m = (dannye_na - nachalo).days / float((konec - nachalo).days + 1)
                chast += dolya_m
                prognoz += vyruchka_mesyaca(god - 1, m) * moms_dolya * (1 - dolya_m)
            else:
                prognoz += vyruchka_mesyaca(god - 1, m) * moms_dolya
        polnoe = chast >= 6 - 1e-9
        return {"nakopleno": nakopleno - vhod_moms / 12 * chast,
                "itog": nakopleno + prognoz - vhod_moms / 2, "prognoz": not polnoe}

    kalendar = []
    for god in (dannye_na.year - 1, dannye_na.year, dannye_na.year + 1):
        for pol in (1, 2):
            srok = dt.date(god, 9, 1) if pol == 1 else dt.date(god + 1, 3, 1)
            srok = rabochiy_den(srok)
            if dannye_na - dt.timedelta(days=60) <= srok <= dannye_na + dt.timedelta(days=400):
                mp = moms_polugodiya(god, pol)
                kalendar.append({"data": srok.isoformat(), "id": "moms", "god": god, "pol": pol,
                                 "summa": okr(mp["itog"]), "prognoz": mp["prognoz"]})
    for i in range(-1, 13):
        mes = mesyac_nazad(dannye_na, -i)          # начало месяца, за который платится
        srok = rabochiy_den(dt.date(mesyac_nazad(mes, -1).year, mesyac_nazad(mes, -1).month, 10))
        kalendar.append({"data": srok.isoformat(), "id": "a_skat", "mes": mes.month, "god": mes.year,
                         "summa": okr(a_skat_mes), "sdvig": srok.day != 10})
    for god in (dannye_na.year, dannye_na.year + 1):
        for nomer, (m, d) in enumerate(((3, 20), (11, 20)), start=1):
            srok = rabochiy_den(dt.date(god, m, d))
            kalendar.append({"data": srok.isoformat(), "id": "aconto", "nomer": nomer, "god": god,
                             "summa": okr(nalog / 2), "sdvig": srok.day != d})
    kalendar.sort(key=lambda x: x["data"])

    # сколько чужих денег на счету в день данных
    na_schetu = []
    for k in kalendar:
        nachalo_pol = dt.date(k["god"], 1, 1) if k.get("pol") == 1 else dt.date(k.get("god", 1), 7, 1)
        if k["id"] == "moms" and dt.date.fromisoformat(k["data"]) > dannye_na and nachalo_pol <= dannye_na:
            mp = moms_polugodiya(k["god"], k["pol"])
            na_schetu.append({"id": "moms", "god": k["god"], "pol": k["pol"], "summa": okr(mp["nakopleno"]),
                              "polnoe": not mp["prognoz"]})
    if dannye_na.day < 10:
        prosh = mesyac_nazad(dannye_na, 1)
        na_schetu.append({"id": "a_skat", "mes": prosh.month, "god": prosh.year, "summa": okr(a_skat_mes)})
    dney_v_mes = konec_mesyaca(dannye_na).day
    na_schetu.append({"id": "a_skat", "mes": dannye_na.month, "god": dannye_na.year, "nakopleno": True,
                      "summa": okr(a_skat_mes * dannye_na.day / dney_v_mes)})
    sled_aconto = next((k for k in kalendar if k["id"] == "aconto" and dt.date.fromisoformat(k["data"]) > dannye_na), None)
    if sled_aconto:
        na_schetu.append({"id": "aconto", "nomer": sled_aconto["nomer"], "god": sled_aconto["god"],
                          "data": sled_aconto["data"], "summa": sled_aconto["summa"]})

    nalogi = {"god": nalogi_god, "vsego": round(vsego), "svoi": round(vsego - a_skat_mes * 12),
              "dolya_vyruchki": vsego / vyr if vyr else 0, "kalendar": kalendar,
              "na_schetu": na_schetu, "na_schetu_itogo": sum(x["summa"] for x in na_schetu)}

    # ── кого разбудить ──
    pr = dop["razbudit"]
    granicy = pr["granicy_segmentov_dney"]
    ves = pr["ves_segmenta"]
    po_klientu = {}
    for r in proshlye:
        k = po_klientu.setdefault(r["klient"], {"dni": set(), "vyr": 0.0, "mastera": {}, "uslugi": {}, "imya": "", "tel": ""})
        k["dni"].add(r["data"])
        k["vyr"] += cena(prajs, r["usluga"], {})
        if r["master"]:
            k["mastera"][r["master"]] = k["mastera"].get(r["master"], 0) + 1
        k["uslugi"][r["usluga"]] = k["uslugi"].get(r["usluga"], 0) + 1
        if r["imya"]:
            k["imya"] = r["imya"]
        if r["telefon"]:
            k["tel"] = r["telefon"]
    s_budushchey = {r["klient"] for r in budushchie}
    spisok = []
    for no, k in po_klientu.items():
        dni = sorted(k["dni"])
        if len(dni) < int(pr["min_vizitov"]) or no in s_budushchey:
            continue
        ne_byla = (dannye_na - dni[-1]).days
        if ne_byla < int(pr["ne_byla_dney_ot"]):
            continue
        seg = "S" if ne_byla <= granicy[0] else ("P" if ne_byla <= granicy[1] else "U")
        promezhutki = [(b - a).days for a, b in zip(dni, dni[1:])]
        kont = kontakty.get(no, {})
        lyubimye = sorted(k["uslugi"].items(), key=lambda x: (-x[1], x[0]))
        spisok.append({
            "no": no, "n": kont.get("imya") or k["imya"] or ("Клиент №" + no), "seg": seg, "viz": len(dni),
            "cikl": round(statistics.median(promezhutki)), "net_dney": ne_byla,
            "chek": round(k["vyr"] / len(dni)), "prinesla": round(k["vyr"]),
            "master": max(k["mastera"].items(), key=lambda x: x[1])[0] if k["mastera"] else "",
            "sms": (kont.get("sms") or "").strip().capitalize(), "email": bool(kont.get("email")),
            "usluga": lyubimye[0][0], "posledniy": dni[-1].isoformat(),
            "prioritet": round(k["vyr"] * float(ves[seg]), 1),
            "_tel": kont.get("telefon") or k["tel"], "_email": kont.get("email", ""),
            "_uslugi": " | ".join("%s ×%d" % u for u in lyubimye[:3]),
        })
    spisok.sort(key=lambda x: (-x["prioritet"], x["n"]))
    if not kontakty:
        preduprezhdenie("Нет выгрузки контактов клиентов: в списке «кого разбудить» не будет согласий на SMS, телефонов и email.")
    potencial = sum(x["chek"] for x in spisok)
    razbudit = {
        "vsego": len(spisok), "segmenty": {s: sum(1 for x in spisok if x["seg"] == s) for s in ("S", "P", "U")},
        "potencial": potencial, "sms_da": sum(1 for x in spisok if x["sms"] == "Ja"),
        "s_email": sum(1 for x in spisok if x["email"]), "prinesli": sum(x["prinesla"] for x in spisok),
        "otklik": pr["otklik"], "granicy": granicy, "ot_dney": pr["ne_byla_dney_ot"], "min_vizitov": pr["min_vizitov"],
        "spisok": [{k: v for k, v in x.items() if not k.startswith("_")} for x in spisok],
    }

    sotr = sotrudniki.analiz(KOREN, vygruzki, prajs, lambda u: cena(prajs, u, {}), NE_USLUGI,
                             period_s, period_po, dannye_na, bnk)

    itog = {
        "sozdano": dt.datetime.now().strftime("%Y-%m-%dT%H:%M"),
        "dannye_na": dannye_na.isoformat(),
        "period": {"s": period_s.isoformat(), "po": period_po.isoformat()},
        "istochniki": istochniki,
        "dopushcheniya_obnovleny": dop.get("obnovleno", ""),
        "preduprezhdeniya": preduprezhdeniya,
        "finansy": finansy, "nalogi": nalogi, "razbudit": razbudit, "bank": bnk, "sotrudniki": sotr,
    }
    os.makedirs(os.path.dirname(VYHOD), exist_ok=True)
    vremennyj = VYHOD + ".tmp"
    with open(vremennyj, "w", encoding="utf-8") as f:
        json.dump(itog, f, ensure_ascii=False, indent=1)
    os.replace(vremennyj, VYHOD)

    with open(VYHOD_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Порядок", "Сегмент", "Клиент", "Номер клиента", "Телефон", "Email", "Согласие на SMS", "Визитов",
                    "Не была, дней", "Ходила раз в, дней", "Средний чек, kr", "Принесла всего, kr", "Последний визит",
                    "Свой мастер", "Любимые услуги"])
        nazv = {"S": "Спящий 3–6 мес", "P": "Потерянный 6–12 мес", "U": "Ушёл больше года"}
        for i, x in enumerate(spisok, start=1):
            w.writerow([i, nazv[x["seg"]], x["n"], x["no"], x["_tel"], x["_email"], x["sms"], x["viz"], x["net_dney"],
                        x["cikl"], x["chek"], x["prinesla"], dt.date.fromisoformat(x["posledniy"]).strftime("%d.%m.%Y"),
                        x["master"], x["_uslugi"]])

    print("  период: %s – %s" % (period_s.strftime("%d.%m.%Y"), period_po.strftime("%d.%m.%Y")))
    print("  выручка с moms: %s kr · визитов %d · клиентов %d · средний чек %d kr"
          % (format(round(vyr), ",").replace(",", " "), len(vizity), len(klienty_perioda), round(chek)))
    print("  чистая прибыль: %s kr (%.1f %%) · затраты: %s"
          % (format(round(chistaya), ",").replace(",", " "), finansy["marzha"] * 100, "факт" if vse_fakt else "есть строки-модели"))
    if bnk:
        print("  банк: %s – %s, %d операций; на счету %s kr на %s; сотрудникам %.1f kr из каждых 100"
              % (bnk["s"], bnk["po"], bnk["operacij"], format(bnk["saldo"]["posledn"], ",").replace(",", " "),
                 bnk["saldo"]["posledn_data"], finansy["sotrudnikam_so_100"]))
    print("  чужих денег на счету в день данных: ≈%s kr" % format(nalogi["na_schetu_itogo"], ",").replace(",", " "))
    print("  кого разбудить: %d (спящих %d, потерянных %d, ушедших %d)"
          % (len(spisok), razbudit["segmenty"]["S"], razbudit["segmenty"]["P"], razbudit["segmenty"]["U"]))
    print("  записано: dannye/tablo.json, dannye/kogo-razbudit.csv")
    print("OK" if not preduprezhdeniya else "OK, есть предупреждения: %d" % len(preduprezhdeniya))


if __name__ == "__main__":
    try:
        raschet()
    except SystemExit:
        raise
    except Exception as beda:          # человеку — понятная строка, а не трассировка
        print("ОШИБКА: расчёт упал: %s: %s" % (type(beda).__name__, beda))
        sys.exit(1)

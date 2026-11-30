# -*- coding: utf-8 -*-
"""
Деньги по факту: выписка банка → статьи расходов по месяцам, «из каждых 100 kr», остаток на счёте, прогноз платежей.

Читает ISTOCHNIKI/bank/*.csv (столбцы Dato;Tekst;Beløb;Saldo — так их пишет vypiska_pdf.py; подходят и выгрузки
интернет-банка с похожими названиями) и правила nastrojki/kategorii.json. Только стандартный Python.
Период — 12 полных месяцев, которые заканчиваются последним полным месяцем выписки.
"""
import csv
import datetime as dt
import glob
import io
import json
import os
import re
import statistics

STOLBCY = {
    "data": ("dato", "date", "bogføringsdato", "posteringsdato"),
    "tekst": ("tekst", "posteringstekst", "text", "beskrivelse", "description"),
    "summa": ("beløb", "belob", "amount", "beløb dkk"),
    "saldo": ("saldo", "balance", "mellemsaldo"),
}


def _chislo(s):
    s = (s or "").strip().replace(" ", "").replace(" ", "")
    if not s:
        return None
    if "," in s:                       # датский формат 1.234,56
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _data(s):
    s = (s or "").strip()[:10]
    for fmt in ("%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def prochitat(papka, preduprezhdenie):
    ops, fajly = [], sorted(glob.glob(os.path.join(papka, "*.csv")))
    for put in fajly:
        syroe = open(put, "rb").read()
        for kod in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                tekst = syroe.decode(kod)
                break
            except UnicodeDecodeError:
                continue
        razd = ";" if tekst[:2000].count(";") >= tekst[:2000].count(",") else ","
        stroki = list(csv.reader(io.StringIO(tekst), delimiter=razd))
        if not stroki:
            continue
        shapka = [c.strip().lower() for c in stroki[0]]
        idx = {}
        for kl, varianty in STOLBCY.items():
            for i, c in enumerate(shapka):
                if c in varianty:
                    idx[kl] = i
                    break
        if not {"data", "tekst", "summa"} <= set(idx):
            preduprezhdenie("Файл выписки %s: не нашёл столбцы «дата, текст, сумма» — пропускаю." % os.path.basename(put))
            continue
        for nomer, r in enumerate(stroki[1:]):
            if len(r) <= max(idx.values()):
                continue
            d, s = _data(r[idx["data"]]), _chislo(r[idx["summa"]])
            if d is None or s is None:
                continue
            ops.append({"data": d, "tekst": r[idx["tekst"]].strip(), "summa": s, "n": nomer,
                        "saldo": _chislo(r[idx["saldo"]]) if "saldo" in idx else None, "fajl": os.path.basename(put)})
    # одна и та же операция из двух файлов — один раз
    vidali, itog = set(), []
    for o in sorted(ops, key=lambda o: (o["data"], o["fajl"], o["n"])):
        kl = (o["data"], o["tekst"], round(o["summa"], 2), None if o["saldo"] is None else round(o["saldo"], 2))
        if kl in vidali:
            continue
        vidali.add(kl)
        itog.append(o)
    return itog, fajly


def _mesyacy(do_mes, n=12):
    v = do_mes.year * 12 + do_mes.month - 1
    return [((v - i) // 12, (v - i) % 12 + 1) for i in range(n - 1, -1, -1)]


def _chastota(n):
    if n >= 11:
        return "mes"
    if n >= 9:
        return "pochti_mes"
    if n >= 6:
        return "chasto"
    if n >= 4:
        return "kvartal"
    if n >= 2:
        return "neskolko"
    return "god" if n == 1 else "net"


def analiz(koren, segodnya, preduprezhdenie):
    papka = os.path.join(koren, "ISTOCHNIKI", "bank")
    if not os.path.isdir(papka):
        return None
    ops, fajly = prochitat(papka, preduprezhdenie)
    if not ops:
        return None
    kat = json.load(open(os.path.join(koren, "nastrojki", "kategorii.json"), encoding="utf-8"))
    prihod = [(k, re.compile(k["pravilo"], re.I)) for k in kat["prihod"]]
    rashod = [(k, re.compile(k["pravilo"], re.I)) for k in kat["rashod"]]

    def statya(o):
        spisok = prihod if o["summa"] > 0 else rashod
        for k, rx in spisok:
            if k.get("do_summy") and abs(o["summa"]) >= float(k["do_summy"]):
                continue
            if rx.search(o["tekst"]):
                return k
        return spisok[-1][0]

    posledn = max(o["data"] for o in ops)
    # последний полный месяц выписки
    konec = dt.date(posledn.year, posledn.month, 1) - dt.timedelta(days=1)
    if (posledn + dt.timedelta(days=1)).month != posledn.month:      # выписка доходит до конца месяца
        konec = posledn
    mesyacy = _mesyacy(dt.date(konec.year, konec.month, 1))
    nachalo = dt.date(mesyacy[0][0], mesyacy[0][1], 1)
    v_okne = [o for o in ops if nachalo <= o["data"] <= konec]
    if min(o["data"] for o in ops) > nachalo:
        preduprezhdenie("Выписка банка начинается %s — меньше 12 месяцев, цифры по счёту неполные."
                        % min(o["data"] for o in ops).strftime("%d.%m.%Y"))

    po_statyam, prih, vozvraty = {}, {}, 0.0
    moms_platezhi = []
    for o in v_okne:
        k = statya(o)
        m = (o["data"].year, o["data"].month)
        if o["summa"] > 0:
            if k["id"] == "vozvrat":
                vozvraty += o["summa"]
                continue
            p = prih.setdefault(k["id"], {"nazvanie": k["nazvanie"], "mes": {mm: 0.0 for mm in mesyacy}})
            p["mes"][m] += o["summa"]
        else:
            s = po_statyam.setdefault(k["id"], {"id": k["id"], "nazvanie": k["nazvanie"], "gruppa": k["gruppa"],
                                                 "mes": {mm: 0.0 for mm in mesyacy}})
            s["mes"][m] += -o["summa"]
            if k["id"] == "moms":
                moms_platezhi.append(o)
    if vozvraty and "prochee" in po_statyam:              # возвращённые переводы уменьшают «прочее»
        ostalos = vozvraty
        for mm in reversed(mesyacy):
            snyat = min(ostalos, po_statyam["prochee"]["mes"][mm])
            po_statyam["prochee"]["mes"][mm] -= snyat
            ostalos -= snyat

    # moms: в окно может попасть три расчёта за полугодие — на год берём два последних
    raschety = {}
    for o in moms_platezhi:
        g, m = o["data"].year, o["data"].month
        kl = (g - 1, 2) if m <= 4 else ((g, 1) if m <= 10 else (g, 2))
        raschety[kl] = raschety.get(kl, 0.0) - o["summa"]
    poslednie = sorted(raschety)[-2:]
    moms_god = sum(raschety[k] for k in poslednie)

    chastota_pravil = {k["id"]: k["chastota"] for k, _ in rashod if k.get("chastota")}
    stati = []
    for s in po_statyam.values():
        znach = [s["mes"][mm] for mm in mesyacy]
        nenul = [z for z in znach if z > 0.5]
        stati.append({"id": s["id"], "nazvanie": s["nazvanie"], "gruppa": s["gruppa"],
                      "po_mesyacam": [round(z) for z in znach], "god": round(sum(znach)),
                      "chastota": chastota_pravil.get(s["id"]) or _chastota(len(nenul)), "mesyacy_oplaty": [mm[1] for mm, z in zip(mesyacy, znach) if z > 0.5],
                      "tipichno": round(statistics.median(nenul)) if nenul else 0})
    poryadok = {k["id"]: i for i, (k, _) in enumerate(rashod)}
    stati.sort(key=lambda s: (["sotrudniki", "arenda", "moms", "raskhodniki", "prochie", "nalog_pribyl", "vladelcy"].index(s["gruppa"])
                              if s["gruppa"] in ("sotrudniki", "arenda", "moms", "raskhodniki", "prochie", "nalog_pribyl", "vladelcy") else 9,
                              -s["god"], poryadok.get(s["id"], 99)))

    def gruppa(g):
        return sum(s["god"] for s in stati if s["gruppa"] == g)

    klienty = sum(prih.get("klienty", {"mes": {}})["mes"].values())
    prochie_post = sum(sum(p["mes"].values()) for kid, p in prih.items() if kid != "klienty")

    # остаток на счёте на конец каждого месяца
    saldo_mes = []
    for g, m in mesyacy:
        kon = dt.date(g + (m // 12), m % 12 + 1, 1) - dt.timedelta(days=1)
        do = [o for o in ops if o["data"] <= kon and o["saldo"] is not None]
        saldo_mes.append(round(do[-1]["saldo"]) if do else None)
    s_saldo = [o for o in ops if o["saldo"] is not None]
    saldo_nachalo = None
    if s_saldo:
        do_nachala = [o for o in s_saldo if o["data"] < nachalo]
        saldo_nachalo = round(do_nachala[-1]["saldo"]) if do_nachala else round(s_saldo[0]["saldo"] - s_saldo[0]["summa"])
    saldo_posledn = round(s_saldo[-1]["saldo"]) if s_saldo else None

    # прогноз на текущий и следующий месяц (от сегодняшней даты): ежемесячное — среднее трёх последних месяцев,
    # остальное — сколько платили в тот же месяц годом раньше
    prognoz = []
    for sdvig in (0, 1):
        v = segodnya.year * 12 + segodnya.month - 1 + sdvig
        g, m = v // 12, v % 12 + 1
        punkty = []
        for s in stati:
            if s["gruppa"] in ("vladelcy", "moms", "nalog_pribyl"):     # налоги — в календаре налогов
                continue
            if s["chastota"] in ("mes", "pochti_mes"):
                summa = sum(s["po_mesyacam"][-3:]) / 3.0
            else:
                summa = sum(z for mm, z in zip(mesyacy, s["po_mesyacam"]) if mm[1] == m)
            if summa >= 50:
                punkty.append({"id": s["id"], "nazvanie": s["nazvanie"], "summa": round(summa / 100) * 100,
                               "regulyarno": s["chastota"] in ("mes", "pochti_mes")})
        punkty.sort(key=lambda p: -p["summa"])
        prognoz.append({"god": g, "mes": m, "punkty": punkty, "itogo": sum(p["summa"] for p in punkty)})

    rashod_bez_moms_vlad = sum(s["god"] for s in stati if s["gruppa"] not in ("moms", "vladelcy"))
    nedel = None
    if saldo_posledn is not None and rashod_bez_moms_vlad:
        nedel = saldo_posledn / (rashod_bez_moms_vlad / 52.0)

    # ── свободные деньги на дату последней операции: остаток минус то, что уже принадлежит государству и сотрудникам ──
    svobodnye = None
    if saldo_posledn is not None:
        def klienty_mezhdu(a, b):
            return sum(o["summa"] for o in ops if o["summa"] > 0 and a <= o["data"] <= b and statya(o)["id"] == "klienty")

        def srednee_v_mes(id_):
            return sum(s["god"] for s in stati if s["id"] == id_) / 12.0

        def plateno_v_etom_mesyace(id_):
            return any(o["summa"] < 0 and o["data"] >= posledn.replace(day=1) and statya(o)["id"] == id_ for o in ops)

        dolya_moms = moms_god / klienty if klienty else 0.0          # сколько moms на деле уходит с каждой кроны клиента
        nach_pol = dt.date(posledn.year, 1 if posledn.month <= 6 else 7, 1)
        prosh_nach = dt.date(nach_pol.year - 1, 7, 1) if nach_pol.month == 1 else dt.date(nach_pol.year, 1, 1)
        prosh_kl = (prosh_nach.year, 2 if prosh_nach.month == 7 else 1)
        vse_moms = {}
        for o in ops:
            if o["summa"] < 0 and statya(o)["id"] == "moms":
                g_, m_ = o["data"].year, o["data"].month
                kl = (g_ - 1, 2) if m_ <= 4 else ((g_, 1) if m_ <= 10 else (g_, 2))
                vse_moms[kl] = vse_moms.get(kl, 0.0) - o["summa"]
        dney = (dt.date(posledn.year + posledn.month // 12, posledn.month % 12 + 1, 1) - dt.timedelta(days=1)).day
        chast = posledn.day / float(dney)
        punkty = []
        if prosh_kl not in vse_moms and prosh_nach >= ops[0]["data"]:   # moms за прошлое полугодие ещё не заплачен
            punkty.append({"id": "moms_prosh", "god": prosh_kl[0], "pol": prosh_kl[1],
                           "summa": round(klienty_mezhdu(prosh_nach, nach_pol - dt.timedelta(days=1)) * dolya_moms)})
        punkty.append({"id": "moms_tek", "god": nach_pol.year, "pol": 1 if nach_pol.month == 1 else 2, "s": nach_pol.isoformat(),
                       "summa": round(klienty_mezhdu(nach_pol, posledn) * dolya_moms)})
        for id_ in ("a_skat", "feriepenge"):
            if not plateno_v_etom_mesyace(id_):
                punkty.append({"id": id_ + "_prosh", "summa": round(srednee_v_mes(id_))})
            punkty.append({"id": id_ + "_tek", "summa": round(srednee_v_mes(id_) * chast)})
        if not plateno_v_etom_mesyace("zarplata"):                        # зарплата за уже отработанные дни месяца
            punkty.append({"id": "zarplata_tek", "summa": round(srednee_v_mes("zarplata") * chast)})
        punkty = [p for p in punkty if p["summa"] > 0]
        chuzhie = sum(p["summa"] for p in punkty)
        svobodnye = {"data": posledn.isoformat(), "saldo": saldo_posledn, "punkty": punkty, "chuzhie": chuzhie,
                     "svobodnye": saldo_posledn - chuzhie, "dolya_moms": round(dolya_moms, 4)}

    return {
        "fajly": [os.path.basename(f) for f in fajly], "operacij": len(ops),
        "s": ops[0]["data"].isoformat(), "po": posledn.isoformat(),
        "okno": {"s": nachalo.isoformat(), "po": konec.isoformat()},
        "mesyacy": ["%04d-%02d" % mm for mm in mesyacy],
        "stati": stati,
        "prihod": {"klienty": round(klienty), "prochie": round(prochie_post),
                   "po_mesyacam": [round(sum(p["mes"][mm] for p in prih.values())) for mm in mesyacy],
                   "klienty_po_mesyacam": [round(prih.get("klienty", {"mes": {mm: 0 for mm in mesyacy}})["mes"][mm]) for mm in mesyacy]},
        "rashod_po_mesyacam": [round(sum(s["po_mesyacam"][i] for s in stati)) for i in range(len(mesyacy))],
        "gruppy": {g: gruppa(g) for g in ("sotrudniki", "arenda", "raskhodniki", "prochie", "nalog_pribyl", "moms", "vladelcy")},
        "moms_god": round(moms_god), "moms_raschety": [{"god": k[0], "pol": k[1], "summa": round(raschety[k])} for k in sorted(raschety)],
        "saldo": {"po_mesyacam": saldo_mes, "nachalo": saldo_nachalo, "posledn": saldo_posledn, "posledn_data": posledn.isoformat(),
                  "nedel": round(nedel, 1) if nedel is not None else None},
        "prognoz": prognoz,
        "svobodnye": svobodnye,
        "a_skat_mes": sum(s["god"] for s in stati if s["id"] == "a_skat") / 12.0,
        "atp_god": sum(s["god"] for s in stati if s["id"] == "atp"),
        "feriepenge_god": sum(s["god"] for s in stati if s["id"] == "feriepenge"),
    }


def finansy(b, dop, vizity, chek):
    """Отчёт о прибыли по деньгам на счёте: та же форма, что у модели, чтобы табло рисовало её одинаково."""
    g = b["gruppy"]
    vyr = float(b["prihod"]["klienty"])
    moms = float(b["moms_god"])
    vyr_bez = vyr - moms
    okno = "%s – %s" % (b["okno"]["s"][:7], b["okno"]["po"][:7])
    ist = "Выписка банка, %s" % okno

    def stroka(id_, god, nazvanie="", peremennaya=False, benchmark="—", primech=""):
        return {"id": id_, "nazvanie": nazvanie, "god": round(god), "mes": round(god / 12),
                "dolya": god / vyr_bez if vyr_bez else 0, "benchmark": benchmark, "status": "факт",
                "istochnik": ist + (". " + primech if primech else ""), "nizhe_ebitda": False, "peremennaya": peremennaya}

    sost = [s for s in b["stati"] if s["gruppa"] == "sotrudniki"]
    proch = [s for s in b["stati"] if s["gruppa"] == "prochie"]
    stroki = [
        stroka("raskhodniki", g["raskhodniki"], peremennaya=True, benchmark="5–10 %"),
        stroka("arenda", g["arenda"], benchmark="8–12 %"),
        stroka("zarplaty", g["sotrudniki"], nazvanie="Сотрудникам", benchmark="40–50 %",
               primech="Сюда входит: " + ", ".join("%s %s kr" % (s["nazvanie"].lower(), format(s["god"], ",").replace(",", " ")) for s in sost)),
        stroka("prochie", g["prochie"], benchmark="—",
               primech="Сюда входит: " + ", ".join("%s %s kr" % (s["nazvanie"].lower(), format(s["god"], ",").replace(",", " "))
                                                 for s in sorted(proch, key=lambda x: -x["god"]))),
    ]
    if b["prihod"]["prochie"]:
        stroki.append(stroka("dop_dohody", -float(b["prihod"]["prochie"]), nazvanie="Прочие поступления",
                             primech="субаренда, аренда кресла, субсидия, счета компаниям"))
    rashody = sum(s["god"] for s in stroki)
    do_naloga = vyr_bez - rashody
    nalog = float(g["nalog_pribyl"])
    chistaya = do_naloga - nalog

    k = 100.0 / vyr if vyr else 0
    iz_100 = [
        {"id": "moms", "kr": round(moms * k, 2)},
        {"id": "zarplaty_vznosy", "kr": round(g["sotrudniki"] * k, 2)},
        {"id": "arenda", "kr": round(g["arenda"] * k, 2)},
        {"id": "raskhodniki", "kr": round(g["raskhodniki"] * k, 2)},
        {"id": "prochie_fakt", "kr": round((g["prochie"] + nalog) * k, 2)},
    ]
    if b["prihod"]["prochie"]:
        iz_100.append({"id": "dop_dohody", "kr": round(-b["prihod"]["prochie"] * k, 2)})
    iz_100.append({"id": "vladelcu", "kr": round(chistaya * k, 2)})

    dolya_moms = moms / vyr if vyr else 0
    dolya_rash = g["raskhodniki"] / vyr if vyr else 0
    vklad = 1 - dolya_moms - dolya_rash
    postoyannye = rashody - g["raskhodniki"]
    tochka = postoyannye / vklad if vklad else 0
    zapas_mes = vyr / 12 - tochka / 12

    scenarii = [{"id": "seychas", "pribyl": round(do_naloga)}]
    for sc in dop.get("scenarii", []):
        if sc["id"] == "roznica":
            delta = float(sc["dolya_vyruchki"]) * vyr_bez * float(dop["roznica_marzha"]["summa"])
        elif sc["id"] == "arenda":
            sejchas = g["arenda"] / 12.0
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

    return {
        "istochnik": "bank", "okno": b["okno"],
        "vyruchka_s_moms": round(vyr), "moms": round(moms), "vyruchka_bez_moms": round(vyr_bez),
        "stroki": stroki, "ebitda": round(do_naloga), "do_naloga": round(do_naloga), "nalog": round(nalog),
        "chistaya": round(chistaya), "marzha": chistaya / vyr_bez if vyr_bez else 0,
        "zatraty_fakt": True, "vizitov": len(vizity), "chek": round(chek),
        "iz_100": iz_100,
        "bezubytochnost": {"postoyannye": round(postoyannye), "vklad": vklad, "tochka_god": round(tochka),
                           "tochka_mes": round(tochka / 12), "seychas_mes": round(vyr / 12), "zapas_mes": round(zapas_mes),
                           "zapas_vizitov": round(zapas_mes / chek) if chek else 0},
        "scenarii": scenarii,
        "zarplaty_dolya": g["sotrudniki"] / vyr_bez if vyr_bez else 0,
        "sotrudnikam_so_100": round(g["sotrudniki"] * k, 2),
        "vladelcam": round(g["vladelcy"]),
    }

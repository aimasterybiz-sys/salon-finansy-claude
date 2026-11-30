# -*- coding: utf-8 -*-
"""
Сотрудники в деньгах и календарь оказанных услуг.

По выгрузкам программы записи: кто когда работал, сколько услуг и оборота сделал, сколько из этого его доля (по условиям из
nastrojki/sotrudniki.json), сколько осталось салону и сколько налогов связано с его работой.
Некоторые программы записи раздваивают запись (стол + мастер) — выручка относится к мастеру, строки столов без пары — «мастер не указан».
Время и длительность записей — если они есть в выгрузке (какие столбцы — nastrojki/zapisi.json).
Только стандартный Python.
"""
import datetime as dt
import json
import os
import re
import statistics

BEZ_MASTERA = "Мастер не указан"


def _minuty(vremya):
    """«10:30», «10.30», «1030», «10,5» → минуты от полуночи."""
    v = (vremya or "").strip()
    if not v:
        return None
    m = re.match(r"^(\d{1,2})[:.](\d{2})", v)
    if m:
        return int(m.group(1)) * 60 + int(m.group(2))
    m = re.match(r"^(\d{1,2}),(\d+)$", v)
    if m:
        return round(float(v.replace(",", ".")) * 60)
    m = re.match(r"^(\d{3,4})$", v)
    if m:
        return int(v[:-2]) * 60 + int(v[-2:])
    return None


def _hhmm(m):
    return "%02d:%02d" % (m // 60, m % 60) if m is not None else None


def _soyuz(intervaly):
    """Сумма минут по объединению отрезков (занятость без двойного счёта параллельных услуг)."""
    itog, konec = 0, None
    for a, b in sorted(intervaly):
        if konec is None or a > konec:
            itog += b - a
            konec = b
        elif b > konec:
            itog += b - konec
            konec = b
    return itog


def _mesyacy(s, po):
    v, kon, itog = s.year * 12 + s.month - 1, po.year * 12 + po.month - 1, []
    while v <= kon:
        itog.append("%04d-%02d" % (v // 12, v % 12 + 1))
        v += 1
    return itog


def analiz(koren, vygruzki, prajs, cena_fn, ne_uslugi, period_s, period_po, dannye_na, bnk):
    put = os.path.join(koren, "nastrojki", "sotrudniki.json")
    if not os.path.isfile(put):
        return None
    nast = json.load(open(put, encoding="utf-8"))
    stoly = {x.lower() for x in nast["stoly"]["spisok"]}
    mastera = nast["mastera"]
    po_umolch = nast["po_umolchaniyu"]
    brovi = re.compile(nast["brovi_pravilo"], re.I)
    ferie_dolya = float(nast.get("feriepenge_dolya", 0.125))

    # строки по самой свежей выгрузке на каждую дату (как в основном расчёте), без склейки
    po_svezhesti = sorted(vygruzki, key=lambda v: v["moment"], reverse=True)
    istochnik = {}
    for v in vygruzki:
        for r in v["stroki"]:
            istochnik.setdefault(r["data"], None)
    for d in istochnik:
        for v in po_svezhesti:
            if v["s"] <= d <= v["po"]:
                istochnik[d] = v["fajl"]
                break
    stroki = [r for v in vygruzki for r in v["stroki"] if istochnik[r["data"]] == v["fajl"]]
    est_vremya = any(r.get("vremya") for r in stroki)

    # одна услуга одному клиенту в день: берём строку мастера, а не стола
    luchshaya = {}
    for r in stroki:
        if not r["klient"] or not r["usluga"] or r["usluga"].strip().lower() in ne_uslugi:
            continue
        kl = (r["data"], r["klient"], r["usluga"].lower())
        stol = r["master"].lower() in stoly or not r["master"]
        tek = luchshaya.get(kl)
        if tek is None or (tek[0] and not stol):
            luchshaya[kl] = (stol, r)
    uslugi = []
    for stol, r in luchshaya.values():
        nach = _minuty(r.get("vremya"))
        dl = r.get("dlit_min")             # минуты из выгрузки (модуль zapisi.py уже перевёл в минуты)
        if dl is None:
            p = prajs.get(r["usluga"].lower())
            dl = int(p[1]) if p and p[1] else None
        uslugi.append({"data": r["data"], "klient": r["klient"], "master": BEZ_MASTERA if stol else r["master"],
                       "usluga": r["usluga"], "cena": cena_fn(r["usluga"]), "nach": nach, "dlit": dl})

    mesyacy = _mesyacy(period_s, period_po)
    v_periode = [u for u in uslugi if period_s <= u["data"] <= period_po]

    # налоги из зарплаты и ATP — фактические суммы по банку, распределяются пропорционально зарплате
    a_skat_god = float(bnk["a_skat_mes"]) * 12 if bnk else None
    atp_god = float(bnk["atp_god"]) if bnk else None

    po_masteru = {}
    for u in v_periode:
        po_masteru.setdefault(u["master"], []).append(u)

    def usloviya(imya):
        if imya == BEZ_MASTERA:
            return dict(po_umolch, ukazano=False)
        if imya in mastera:
            return dict(mastera[imya], ukazano=True)
        return dict(po_umolch, ukazano=False)

    rezultat = []
    for imya, spisok in po_masteru.items():
        us = usloviya(imya)
        m_stat = {m: {"oborot": 0.0, "dolya": 0.0, "dni": set(), "minut": 0, "uslug": 0} for m in mesyacy}
        dni_nedeli = [0] * 7
        dni = {}
        for u in spisok:
            m = u["data"].strftime("%Y-%m")
            st = m_stat[m]
            bez = u["cena"] / 1.25
            st["oborot"] += u["cena"]
            st["uslug"] += 1
            st["dni"].add(u["data"])
            if us["tip"] == "procent":
                d = float(us.get("dolya_brovi", us["dolya"])) if us.get("dolya_brovi") and brovi.search(u["usluga"]) else float(us["dolya"])
                st["dolya"] += bez * d
            den = dni.setdefault(u["data"], {"intervaly": [], "minut_prajs": 0, "vizity": set()})
            den["vizity"].add(u["klient"])
            if u["nach"] is not None and u["dlit"]:
                den["intervaly"].append((u["nach"], u["nach"] + u["dlit"]))
            elif u["dlit"]:
                den["minut_prajs"] += u["dlit"]
        nachala, koncy = [], []
        for d, den in dni.items():
            dni_nedeli[d.weekday()] += 1
            zanyato = _soyuz(den["intervaly"]) + den["minut_prajs"]
            m_stat[d.strftime("%Y-%m")]["minut"] += zanyato
            if den["intervaly"]:
                nachala.append(min(a for a, _ in den["intervaly"]))
                koncy.append(max(b for _, b in den["intervaly"]))

        po_mes, oborot, oplata, aktivnyh = [], 0.0, 0.0, 0
        for m in mesyacy:
            st = m_stat[m]
            rabotal = bool(st["dni"])
            if us["tip"] == "oklad":
                zp = float(us["oklad_v_mesyac"]) if rabotal else 0.0
            elif us["tip"] == "procent":
                zp = st["dolya"]
            else:
                zp = 0.0
            arenda = 0.0
            if us["tip"] == "arenda" and rabotal and (not us.get("arenda_s") or m >= us["arenda_s"][:7]):
                arenda = float(us["arenda_v_mesyac"])
            oborot += st["oborot"]
            oplata += zp
            aktivnyh += 1 if zp > 0 else 0
            po_mes.append({"m": m, "oborot": round(st["oborot"]), "oplata": round(zp), "arenda": round(arenda),
                           "dni": len(st["dni"]), "chasov": round(st["minut"] / 60.0, 1), "uslug": st["uslug"]})
        vizity = sum(len(den["vizity"]) for den in dni.values())
        rezultat.append({
            "imya": imya, "tip": us["tip"], "dolya": us.get("dolya"), "dolya_brovi": us.get("dolya_brovi"),
            "oklad": us.get("oklad_v_mesyac"), "arenda_v_mesyac": us.get("arenda_v_mesyac"), "rol": us.get("rol", ""),
            "byvshij": bool(us.get("byvshij")), "usloviya_ukazany": us["ukazano"],
            "dni": len(dni), "dni_nedeli": dni_nedeli, "vizity": vizity, "uslug": len(spisok),
            "chasov": round(sum(x["chasov"] for x in po_mes), 1),
            "oborot_s_moms": round(oborot), "oborot_bez_moms": round(oborot / 1.25), "moms_v_chekah": round(oborot - oborot / 1.25),
            "oplata": round(oplata), "aktivnyh_mes": aktivnyh,
            "arenda_salonu": round(sum(x["arenda"] for x in po_mes)),
            "nachalo": _hhmm(round(statistics.median(nachala))) if nachala else None,
            "konec": _hhmm(round(statistics.median(koncy))) if koncy else None,
            "dney_so_vremenem": len(nachala),
            "po_mesyacam": po_mes,
        })

    # сотрудники не мастера (оклад) — в общую зарплату, чтобы налоги делились честно
    ne_mastera = []
    for x in nast.get("ne_mastera", []):
        if x.get("tip") == "oklad":
            ne_mastera.append({"imya": x["imya"], "oplata": float(x["oklad_v_mesyac"]) * len(mesyacy), "mes": len(mesyacy)})

    vsego_oplata = sum(r["oplata"] for r in rezultat) + sum(x["oplata"] for x in ne_mastera)
    vsego_mes = sum(r["aktivnyh_mes"] for r in rezultat) + sum(x["mes"] for x in ne_mastera)
    for r in rezultat + ne_mastera:
        r["ferie"] = round(r["oplata"] * ferie_dolya)
        r["atp"] = round(atp_god * (r.get("aktivnyh_mes", r.get("mes", 0)) / vsego_mes)) if atp_god and vsego_mes else 0
        if a_skat_god is not None and vsego_oplata:
            r["nalogi_iz_zp"] = round(a_skat_god * r["oplata"] / vsego_oplata)
        else:
            r["nalogi_iz_zp"] = round(r["oplata"] * (0.08 + 0.92 * 0.30))
        r["na_ruki"] = round(r["oplata"] - r["nalogi_iz_zp"])
        r["stoimost"] = round(r["oplata"] + r["ferie"] + r["atp"])
    for r in rezultat:
        if r["tip"] == "arenda":
            r["vklad"] = round(r["arenda_salonu"])                         # салону — только аренда места
        elif r["tip"] == "net":
            r["vklad"] = 0
        else:
            r["vklad"] = round(r["oborot_bez_moms"] - r["stoimost"])
        r["vklad_na_den"] = round(r["vklad"] / r["dni"]) if r["dni"] else 0
        r["oborot_na_chas"] = round(r["oborot_bez_moms"] / r["chasov"]) if r["chasov"] else None
        for x in r["po_mesyacam"]:
            if r["tip"] in ("procent", "oklad"):
                k = (1 + ferie_dolya)
                x["vklad"] = round(x["oborot"] / 1.25 - x["oplata"] * k)
            else:
                x["vklad"] = x["arenda"]
    rezultat.sort(key=lambda r: (r["imya"] == BEZ_MASTERA, -r["oborot_s_moms"]))

    # календарь: по каждому дню и мастеру — услуги, оборот, первое и последнее время
    kalendar = {}
    for u in uslugi:
        if u["data"] < period_s or u["data"] > dannye_na + dt.timedelta(days=62):
            continue
        d = kalendar.setdefault(u["data"].isoformat(), {})
        x = d.setdefault(u["master"], [0, 0, None, None])
        x[0] += 1
        x[1] += round(u["cena"])
        if u["nach"] is not None:
            kon = u["nach"] + (u["dlit"] or 0)
            x[2] = u["nach"] if x[2] is None else min(x[2], u["nach"])
            x[3] = kon if x[3] is None else max(x[3], kon)
    for d in kalendar.values():
        for x in d.values():
            x[2], x[3] = _hhmm(x[2]), _hhmm(x[3])

    itog_model = sum(r["stoimost"] for r in rezultat + ne_mastera)
    return {
        "period": {"s": period_s.isoformat(), "po": period_po.isoformat()}, "mesyacy": mesyacy,
        "est_vremya": est_vremya, "mastera": rezultat,
        "ne_mastera": [{k: v for k, v in x.items()} for x in ne_mastera],
        "itogo": {"oborot_s_moms": sum(r["oborot_s_moms"] for r in rezultat), "oplata": round(vsego_oplata),
                  "stoimost": itog_model, "vklad": sum(r["vklad"] for r in rezultat),
                  "nalogi_iz_zp": sum(r["nalogi_iz_zp"] for r in rezultat + ne_mastera),
                  "moms_v_chekah": sum(r["moms_v_chekah"] for r in rezultat if r["tip"] != "arenda")},
        "sverka_bank": {"model": itog_model, "bank": bnk["gruppy"]["sotrudniki"] if bnk else None,
                        "bank_okno": bnk["okno"] if bnk else None},
        "nalogi_istochnik": "bank" if bnk else "model",
        "kalendar": kalendar,
        "data_po": dannye_na.isoformat(),
    }

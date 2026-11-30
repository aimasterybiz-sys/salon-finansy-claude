#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Проверка цифр табло перед тем, как показывать или выкладывать. Читает dannye/tablo.json, ничего в нём не меняет.
Пишет dannye/proverka.json и печатает вердикт: ВЫПУСКАТЬ или ЗАДЕРЖАТЬ (+ список замечаний).

Запуск:  python3 raschet/proverka.py
Ошибка (ЗАДЕРЖАТЬ) — цифры противоречат друг другу. Замечание — цифры верны, но есть что поправить.
"""
import datetime as dt
import glob
import json
import os
import re

KOREN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TABLO = os.path.join(KOREN, "dannye", "tablo.json")
VYHOD = os.path.join(KOREN, "dannye", "proverka.json")

# Сколько государству из 1000 kr клиента по ставкам 2026 (moms, налоги мастеров, взносы, налог на прибыль):
# модель даёт 290–340 kr (исследование 11.11.2026). Шире — запас на разные месяцы.
GOSUDARSTVU_NA_1000 = (240, 400)


def dni_nazad(data_str, segodnya):
    try:
        return (segodnya - dt.date.fromisoformat(data_str[:10])).days
    except Exception:
        return None


def main():
    segodnya = dt.date.today()
    oshibki, zamechaniya, ok = [], [], []
    if not os.path.isfile(TABLO):
        raise SystemExit("ЗАДЕРЖАТЬ: нет dannye/tablo.json — сначала расчёт (raschet/raschet.py).")
    d = json.load(open(TABLO, encoding="utf-8"))

    # 1. Мастера в сумме = итог
    s = d.get("sotrudniki") or {}
    if s.get("mastera"):
        summa = sum(m.get("oborot_s_moms", 0) for m in s["mastera"])
        itogo = s["itogo"]["oborot_s_moms"]
        if abs(summa - itogo) > max(5, itogo * 0.001):
            oshibki.append("Оборот мастеров в сумме %d kr, а итог %d kr — не сходится." % (summa, itogo))
        else:
            ok.append("Оборот мастеров в сумме = итог (%d kr)." % itogo)
        bez = [m for m in s["mastera"] if m.get("imya") == "Мастер не указан"]
        if bez and itogo:
            dolya = bez[0]["oborot_s_moms"] / itogo
            if dolya > 0.05:
                zamechaniya.append("%.0f %% оборота — записи без мастера (%d kr). В рейтинге мастеров этих денег нет." % (dolya * 100, bez[0]["oborot_s_moms"]))
        if not s.get("est_vremya"):
            zamechaniya.append("В выгрузке записей нет времени и длительности — загрузка мастеров не считается, часы взяты из прайса. Нужна выгрузка с \"Time\" и Duration.")

    # 2. Государству из 1000 kr — в пределах модели
    n, b = d.get("nalogi") or {}, d.get("bank") or {}
    klienty = (b.get("prihod") or {}).get("klienty")
    na_1000_chasti = None
    if klienty and n.get("god"):
        g = {x["id"]: x.get("summa", 0) for x in n["god"]}
        na_1000_chasti = {"moms_klienta": round(g.get("moms", 0) / klienty * 1000),
                          "nalog_masterov_uderzhivaem": round(g.get("a_skat", 0) / klienty * 1000),
                          "nalogi_salona": round((g.get("vznosy", 0) + g.get("selskabsskat", 0)) / klienty * 1000)}
    if klienty and n.get("vsego") is not None:
        na_1000 = round(n["vsego"] / klienty * 1000)
        lo, hi = GOSUDARSTVU_NA_1000
        if lo <= na_1000 <= hi:
            ok.append("Государству из 1000 kr: %d kr — в пределах модели %d–%d." % (na_1000, lo, hi))
        else:
            oshibki.append("Государству из 1000 kr: %d kr — вне модели %d–%d. Проверить статьи налогов в выписке." % (na_1000, lo, hi))

    # 3. Банк и программа записи рассказывают одно и то же
    if b.get("mesyacy") and s.get("mastera"):
        po_bank = dict(zip(b["mesyacy"], b["prihod"]["klienty_po_mesyacam"]))
        po_zapisyam = {}
        for m in s["mastera"]:
            for pm in m.get("po_mesyacam", []):
                po_zapisyam[pm["m"]] = po_zapisyam.get(pm["m"], 0) + pm.get("oborot", 0)
        obshchie = [m for m in po_bank if m in po_zapisyam]
        if len(obshchie) >= 3:
            sb, sa = sum(po_bank[m] for m in obshchie), sum(po_zapisyam[m] for m in obshchie)
            raznica = (sa - sb) / sb if sb else 0
            tekst = "Записи по прайсу против банка за %d мес. (%s – %s): %+.1f %%." % (len(obshchie), obshchie[0], obshchie[-1], raznica * 100)
            (ok if abs(raznica) <= 0.10 else zamechaniya).append(
                tekst + ("" if abs(raznica) <= 0.10 else " Больше 10 % — проверить прайс или выписку."))

    # 4. Свежесть
    zap = sorted(glob.glob(os.path.join(KOREN, "ISTOCHNIKI", "zapisi", "zapisi_*")))
    if zap:
        m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(zap[-1]))
        dn = dni_nazad(m.group(1), segodnya) if m else None
        if dn is not None and dn > 7:
            zamechaniya.append("Последние записи из программы записи — %d дней назад. Нужна свежая выгрузка." % dn)
    kont = sorted(glob.glob(os.path.join(KOREN, "ISTOCHNIKI", "zapisi", "kontakty_*")))
    if kont:
        m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(kont[-1]))
        dn = dni_nazad(m.group(1), segodnya) if m else None
        if dn is not None and dn > 35:
            zamechaniya.append("Клиенты из программы записи (согласия на SMS) — %d дней назад. Нужна свежая выгрузка." % dn)
    if b.get("saldo", {}).get("posledn_data"):
        dn = dni_nazad(b["saldo"]["posledn_data"], segodnya)
        if dn is not None and dn > 40:
            zamechaniya.append("Выписка банка заканчивается %s (%d дней назад) — деньги на счету и расходы устарели." % (b["saldo"]["posledn_data"], dn))

    # 5. Группы клиентов на табло — от 10 человек
    seg = (d.get("razbudit") or {}).get("segmenty") or {}
    malo = [k for k, v in seg.items() if 0 < v < 10]
    if malo:
        zamechaniya.append("В сегментах «разбудить» %s меньше 10 человек — показывать только списком, без долей." % ", ".join(malo))

    # 6. Предупреждения расчёта и Входящие
    for p in d.get("preduprezhdeniya", []):
        if "цены" in p or "цен" in p:
            zamechaniya.append(p.split(":")[0] + ".")
    vhod = [f for f in os.listdir(os.path.join(KOREN, "Входящие"))
            if not f.startswith(".") and f not in ("ЧТО-СЮДА-КЛАСТЬ.txt", "_непонятно", "_дубли")] \
        if os.path.isdir(os.path.join(KOREN, "Входящие")) else []
    if vhod:
        zamechaniya.append("Во «Входящих» лежат неразобранные файлы: %d. Сначала «разбери входящие»." % len(vhod))

    verdikt = "ЗАДЕРЖАТЬ" if oshibki else "ВЫПУСКАТЬ"
    rez = {"proveril": dt.datetime.now().strftime("%Y-%m-%dT%H:%M"), "dannye_na": d.get("dannye_na"),
           "verdikt": verdikt, "oshibki": oshibki, "zamechaniya": zamechaniya, "ok": ok,
           "gosudarstvu_iz_1000": na_1000_chasti}
    with open(VYHOD, "w", encoding="utf-8") as f:
        json.dump(rez, f, ensure_ascii=False, indent=1)
    print("%s (данные на %s)" % (verdikt, d.get("dannye_na")))
    for x in oshibki:
        print("ОШИБКА: " + x)
    for x in zamechaniya:
        print("ЗАМЕЧАНИЕ: " + x)
    for x in ok:
        print("OK: " + x)


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Табло салона на этом компьютере. Открывается только здесь (адрес 127.0.0.1) и только по паролю.

Запуск:   python3 tablo/server.py      (Windows: py -3 tablo\\server.py)
          или двойной щелчок по «Запустить табло» в корне папки.
Пароль придумывают в браузере при первом открытии. Хранится не сам пароль, а его отпечаток (PBKDF2) в dannye/.parol.json.
Сбросить пароль: удалить dannye/.parol.json и перезапустить табло.
Нужен только стандартный Python 3.8+.
"""
import hashlib
import hmac
import json
import os
import re
import secrets
import socket
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PAPKA = os.path.dirname(os.path.abspath(__file__))
KOREN = os.path.dirname(PAPKA)
DANNYE = os.path.join(KOREN, "dannye")
FAJL_DANNYH = os.path.join(DANNYE, "tablo.json")
FAJL_PAROLYA = os.path.join(DANNYE, ".parol.json")
FAJL_ADRESA = os.path.join(DANNYE, ".adres")
PORTY = range(8795, 8806)
ITERACIJ = 200000
ZHIVET = 12 * 3600                      # сессия живёт 12 часов
KUKA = "salon_sid"
STATIKA = {
    "/static/fonts/" + f: ("fonts", f, "font/woff2") for f in (
        "manrope-cyrillic-400-normal.woff2", "manrope-cyrillic-600-normal.woff2", "manrope-latin-400-normal.woff2",
        "manrope-latin-600-normal.woff2", "unbounded-cyrillic-600-normal.woff2", "unbounded-latin-600-normal.woff2")
}
STATIKA.update({"/static/bg/bg-dark.jpg": ("bg", "bg-dark.jpg", "image/jpeg"),
                "/static/bg/bg-light.jpg": ("bg", "bg-light.jpg", "image/jpeg")})
ZAGOLOVKI = (
    ("X-Frame-Options", "DENY"),
    ("X-Content-Type-Options", "nosniff"),
    ("Referrer-Policy", "no-referrer"),
    ("Content-Security-Policy", "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
                                "img-src 'self' data:; font-src 'self'; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'"),
)

sessii = {}                             # отпечаток sid → когда истекает
zamok = threading.Lock()
neudachi = []                           # время неудачных попыток входа
PORT = None


# ── пароль ───────────────────────────────────────────────────────────────────
def otpechatok(parol, sol, iteracij):
    return hashlib.pbkdf2_hmac("sha256", parol.encode("utf-8"), sol, iteracij).hex()


def parol_zadan():
    return os.path.isfile(FAJL_PAROLYA)


def zadat_parol(parol):
    os.makedirs(DANNYE, exist_ok=True)
    sol = secrets.token_bytes(16)
    zapis = {"sol": sol.hex(), "iteracij": ITERACIJ, "otpechatok": otpechatok(parol, sol, ITERACIJ)}
    try:
        fd = os.open(FAJL_PAROLYA, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)   # только если файла ещё нет
    except FileExistsError:
        return False
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(zapis, f)
    return True


def parol_vernyj(parol):
    try:
        with open(FAJL_PAROLYA, encoding="utf-8") as f:
            z = json.load(f)
        zhdem = otpechatok(parol, bytes.fromhex(z["sol"]), int(z["iteracij"]))
        return hmac.compare_digest(zhdem, z["otpechatok"])
    except (OSError, ValueError, KeyError):
        return False


def novaya_sessiya():
    sid = secrets.token_urlsafe(32)
    with zamok:
        sessii[hashlib.sha256(sid.encode()).hexdigest()] = time.time() + ZHIVET
    return sid


def slishkom_chasto():
    seychas = time.time()
    with zamok:
        neudachi[:] = [t for t in neudachi if seychas - t < 60]
        return len(neudachi) >= 10


FAJL_OBZVONA = os.path.join(os.path.dirname(FAJL_DANNYH), "obzvon.json")


def prochitat_obzvon():
    try:
        with open(FAJL_OBZVONA, encoding="utf-8") as f:
            j = json.load(f)
        return j if isinstance(j, dict) else {}
    except (OSError, ValueError):
        return {}


# ── обработчик ───────────────────────────────────────────────────────────────
class Tablo(BaseHTTPRequestHandler):
    server_version = "Tablo"
    sys_version = ""

    def log_message(self, fmt, *args):     # в окно пишем только ошибки
        pass

    def svoy_host(self):
        return (self.headers.get("Host") or "") in ("127.0.0.1:%d" % PORT, "localhost:%d" % PORT)

    def svoy_origin(self):
        return self.headers.get("Origin") in ("http://127.0.0.1:%d" % PORT, "http://localhost:%d" % PORT)

    def sid(self):
        for chast in (self.headers.get("Cookie") or "").split(";"):
            k, _, v = chast.strip().partition("=")
            if k == KUKA and v:
                return v
        return None

    def voshel(self):
        sid = self.sid()
        if not sid:
            return False
        h = hashlib.sha256(sid.encode()).hexdigest()
        with zamok:
            srok = sessii.get(h)
            if srok and srok > time.time():
                return True
            sessii.pop(h, None)
        return False

    def otdat(self, kod, telo, tip="application/json; charset=utf-8", dop=()):
        if isinstance(telo, (dict, list)):
            telo = json.dumps(telo, ensure_ascii=False).encode("utf-8")
        elif isinstance(telo, str):
            telo = telo.encode("utf-8")
        self.send_response(kod)
        self.send_header("Content-Type", tip)
        self.send_header("Content-Length", str(len(telo)))
        self.send_header("Cache-Control", "no-store")
        for k, v in ZAGOLOVKI + tuple(dop):
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(telo)

    def stranica(self, imya, rezhim=None):
        with open(os.path.join(PAPKA, imya), encoding="utf-8") as f:
            html = f.read()
        if rezhim:
            html = html.replace("@@РЕЖИМ@@", rezhim)
        self.otdat(200, html, "text/html; charset=utf-8")

    def do_HEAD(self):
        self.do_GET()

    def do_GET(self):
        if not self.svoy_host():
            return self.otdat(403, {"beda": "Табло открывается только по адресу 127.0.0.1"})
        put = self.path.split("?", 1)[0]
        if put in STATIKA:
            papka, imya, tip = STATIKA[put]
            with open(os.path.join(PAPKA, "static", papka, imya), "rb") as f:
                return self.otdat(200, f.read(), tip, (("Cache-Control", "max-age=86400"),))
        if put in ("/", "/index.html"):
            if not parol_zadan():
                return self.stranica("vhod.html", "parol")
            if not self.voshel():
                return self.stranica("vhod.html", "vhod")
            return self.stranica("index.html")
        if put == "/api/obzvon":
            if not self.voshel():
                return self.otdat(401, {"beda": "Нужен пароль"})
            return self.otdat(200, prochitat_obzvon())
        if put == "/api/otzyvy":
            if not self.voshel():
                return self.otdat(401, {"beda": "Нужен пароль"})
            try:
                with open(os.path.join(os.path.dirname(FAJL_DANNYH), "otzyvy.json"), "rb") as f:
                    return self.otdat(200, f.read())
            except OSError:
                return self.otdat(200, {})
        if put == "/api/dannye":
            if not self.voshel():
                return self.otdat(401, {"beda": "Нужен пароль"})
            if not os.path.isfile(FAJL_DANNYH):
                return self.otdat(404, {"beda": "Цифр пока нет"})
            with open(FAJL_DANNYH, "rb") as f:
                return self.otdat(200, f.read())
        return self.otdat(404, {"beda": "Нет такой страницы"})

    def do_POST(self):
        if not self.svoy_host() or not self.svoy_origin():
            return self.otdat(403, {"beda": "Запрос не с этого компьютера"})
        put = self.path.split("?", 1)[0]
        if put == "/api/vyhod":
            sid = self.sid()
            if sid:
                with zamok:
                    sessii.pop(hashlib.sha256(sid.encode()).hexdigest(), None)
            return self.otdat(200, {"ok": True}, dop=(("Set-Cookie", "%s=; Path=/; Max-Age=0; HttpOnly; SameSite=Strict" % KUKA),))
        if put == "/api/obzvon":
            # отметка обзвона: номер клиента в программе записи → итог и дата; имён здесь нет
            if not self.voshel():
                return self.otdat(401, {"beda": "Нужен пароль"})
            try:
                dlina = min(int(self.headers.get("Content-Length") or 0), 1024)
                telo = json.loads(self.rfile.read(dlina).decode("utf-8"))
                no, itog = str(telo.get("no", "")), str(telo.get("itog", ""))
            except (ValueError, AttributeError):
                no, itog = "", ""
            if not re.fullmatch(r"[0-9A-Za-z-]{1,20}", no) or itog not in ("zapisalas", "otkaz", "ne_otvetila", "sbros"):
                return self.otdat(400, {"beda": "Не тот запрос"})
            with zamok:
                vse = prochitat_obzvon()
                if itog == "sbros":
                    vse.pop(no, None)
                else:
                    vse[no] = {"i": itog, "d": time.strftime("%Y-%m-%d")}
                vr = FAJL_OBZVONA + ".tmp"
                with open(vr, "w", encoding="utf-8") as f:
                    json.dump(vse, f, ensure_ascii=False)
                os.replace(vr, FAJL_OBZVONA)
            return self.otdat(200, {"ok": True})
        if put not in ("/api/parol", "/api/vhod"):
            return self.otdat(404, {"beda": "Нет такой команды"})
        try:
            dlina = min(int(self.headers.get("Content-Length") or 0), 4096)
            parol = json.loads(self.rfile.read(dlina).decode("utf-8")).get("parol")
        except (ValueError, AttributeError):
            parol = None
        if not isinstance(parol, str) or not parol:
            return self.otdat(400, {"beda": "Пустой пароль"})
        if put == "/api/parol":
            if len(parol) < 6:
                return self.otdat(400, {"beda": "Пароль короче 6 знаков"})
            if not zadat_parol(parol):
                return self.otdat(409, {"beda": "Пароль уже задан. Обновите страницу и войдите."})
        else:
            if slishkom_chasto():
                return self.otdat(429, {"beda": "Слишком много попыток. Подождите минуту."})
            if not parol_vernyj(parol):
                with zamok:
                    neudachi.append(time.time())
                return self.otdat(401, {"beda": "Пароль не подошёл"})
        sid = novaya_sessiya()
        kuka = "%s=%s; Path=/; Max-Age=%d; HttpOnly; SameSite=Strict" % (KUKA, sid, ZHIVET)
        return self.otdat(200, {"ok": True}, dop=(("Set-Cookie", kuka),))


def main():
    global PORT
    server = None
    for p in PORTY:
        try:
            server = ThreadingHTTPServer(("127.0.0.1", p), Tablo)
            PORT = p
            break
        except OSError:
            continue
    if server is None:
        sys.exit("Не нашёл свободный порт 8795–8805. Возможно, табло уже открыто в другом окне.")
    adres = "http://127.0.0.1:%d/" % PORT
    os.makedirs(DANNYE, exist_ok=True)
    with open(FAJL_ADRESA, "w", encoding="utf-8") as f:
        f.write(adres)
    print("")
    print("  Табло салона работает: %s" % adres)
    print("  Пока это окно открыто, табло доступно в браузере. Чтобы выключить — закройте окно.")
    print("")
    if "--bez-brauzera" not in sys.argv:
        threading.Timer(0.6, lambda: webbrowser.open(adres)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()

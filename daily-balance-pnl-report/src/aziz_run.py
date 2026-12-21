r"""
Aziz (Agentlar ofisi) uchun kunlik Баланс/ОПУ yangilash.

    py -3.14 aziz_run.py            # sana xom fayldagi ma'lumotdan (last_load_date)
    py -3.14 aziz_run.py --date 01.11.2026

1. raw\ dagi barcha .xlsx xom fayllarni oladi (nomi muhim emas). Bo'sh bo'lsa
   hech narsa qilmaydi va 0 kod bilan chiqadi (Claude chaqirilmaydi).
2. "hisobot balans\" dagi oldingi (eng oxirgi) hisobotlarni tarix\ ga ko'chiradi.
3. mfo_daily.py ni ishga tushiradi (u tarix\ dan shablon oladi).
4. Muvaffaqiyatli tugasa: yangi kunlik fayl va yangi master "hisobot balans\" ga,
   ishlatilgan xom fayllar raw_arxiv\yyyymmdd\ ga ko'chiriladi.
   Xato bo'lsa: oldingi hisobotlar "hisobot balans\" ga qaytariladi.
Xato bo'lsa 1+ kod bilan chiqadi -> ofis Claude'ni tuzatishga chaqiradi.
"""
import argparse
import glob
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(BASE, "raw")
TARIX = os.path.join(BASE, "tarix")
ARXIV = os.path.join(BASE, "raw_arxiv")
OUT = os.path.join(BASE, "hisobot balans")
DAILY_RE = re.compile(r"^(\d{2})_(\d{2})_(\d{4})\.xlsx$", re.I)


def say(msg):
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        print(msg.encode("ascii", "replace").decode(), flush=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default=None,
                    help="dd.mm.yyyy. Berilmasa, sana xom fayldagi ma'lumotdan olinadi")
    args = ap.parse_args()

    os.makedirs(OUT, exist_ok=True)
    os.makedirs(TARIX, exist_ok=True)

    raw_files = [f for f in glob.glob(os.path.join(RAW, "*.xlsx"))
                 if not os.path.basename(f).startswith("~$")]
    if not raw_files:
        say("raw\\ papkasida xom fayl yo'q — balans fayllarini raw\\ ga qo'ying.")
        return 0
    say(f"{len(raw_files)} ta xom fayl: {', '.join(os.path.basename(f) for f in raw_files)}")

    # oldingi hisobotlar -> tarix (mfo_daily ular asosida ishlaydi)
    prev = [f for f in os.listdir(OUT) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    for f in prev:
        shutil.move(os.path.join(OUT, f), os.path.join(TARIX, f))
    if prev:
        say(f"Oldingi hisobot tarix\\ ga ko'chirildi: {', '.join(prev)}")

    def restore():
        for f in prev:
            src = os.path.join(TARIX, f)
            if os.path.exists(src):
                shutil.move(src, os.path.join(OUT, f))

    before = {f: os.path.getmtime(os.path.join(TARIX, f)) for f in os.listdir(TARIX)}
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    cmd = [sys.executable, os.path.join(BASE, "mfo_daily.py"), "--base-dir", BASE]
    if args.date:
        cmd += ["--date", args.date]
    code = subprocess.call(cmd, cwd=BASE, env=env)
    if code == 3:
        restore()
        say("Bu xom fayllar sanasi uchun hisobot allaqachon bor — qayta qilinmadi. "
            "Yangi kun fayllarini raw\\ ga qo'ying.")
        return 0
    if code != 0:
        restore()
        say(f"mfo_daily.py {code} kodi bilan xato berdi. Xom fayllar raw\\ da qoldi, oldingi hisobot joyiga qaytarildi.")
        return code or 1

    new = [f for f in os.listdir(TARIX)
           if f.lower().endswith(".xlsx") and before.get(f) != os.path.getmtime(os.path.join(TARIX, f))
           and (DAILY_RE.match(f) or "Баланс_ОПУ_МФО_" in f)]
    daily = [f for f in new if DAILY_RE.match(f)]
    if not daily:
        restore()
        say("mfo_daily.py tugadi, lekin yangi kunlik fayl topilmadi.")
        return 2
    for f in new:
        shutil.move(os.path.join(TARIX, f), os.path.join(OUT, f))

    dd, mm, yyyy = DAILY_RE.match(daily[0]).groups()
    dest = os.path.join(ARXIV, f"{yyyy}{mm}{dd}")
    os.makedirs(dest, exist_ok=True)
    for f in raw_files:
        shutil.move(f, os.path.join(dest, os.path.basename(f)))
    say(f"TAYYOR: {dd}.{mm}.{yyyy} sanali hisobot \"hisobot balans\\\" da: {', '.join(new)}. "
        f"Xom fayllar raw_arxiv\\{yyyy}{mm}{dd}\\ ga ko'chirildi.")
    return 0


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""
mko_yangilash.py  —  9 ta MKO "Hisobot" faylini avtomatik yangilash

Har bir MKO uchun:
  1. Hisobot shablonini (oldingi oyning/kunning tayyor fayli) ochadi (faqat o'qish rejimida)
  2. "<mko> баланс.xlsx"  ->  МАНБА!A1        (A:H tozalanadi, keyin qo'yiladi)
  3. "<mko> КП.xlsx"      ->  МАНБА_КРЕДИТ!A1  (A:IF tozalanadi, keyin qo'yiladi)
  4. МАНБА_КРЕДИТ dagi yordamchi formulalar (IG:IL) oxirgi qatorgacha yetmasa, davom ettiradi
  5. Hisoblaydi -> Баланс, Кредит портфели va boshqa varaqlar yangilanadi
  6. Tekshiruvlar (balans nazorati, sana, kreditlar soni) -> logga yozadi
  7. Yangi nom bilan saqlaydi (shablon o'zgarmaydi)

Ishga tushirish:
  python mko_yangilash.py --check            # fayllarni topdimi? (Excel ochilmaydi)
  python mko_yangilash.py --only клиент9     # bitta MKO (birinchi sinov uchun)
  python mko_yangilash.py --only клиент9 --no-save   # saqlamasdan sinash
  python mko_yangilash.py                     # hammasi

Talab: Windows, Excel (64-bit), Python 3 + `pip install pywin32`
"""
import argparse
import datetime as dt
import re
import sys
import time
import traceback
from pathlib import Path

# =====================================================================
#                              SOZLAMA
# =====================================================================
# Xom fayllar turgan papka ("клиент1 баланс.xlsx", "клиент1 КП.xlsx", ...)
RAW_FOLDER = Path(r".\MFO\MFO_CB\RAW_FOLDER")

# Har bir MKO ning Hisobot fayllari turgan papka (shablon = eng yangi mos fayl)
REPORT_FOLDER = Path(r".\MFO\MFO_CB\HISOBOT")

# Natija rejimi:
#   "values"   — tayyor fayl FAQAT QIYMATLARDA (formulasiz) saqlanadi: kichik (bir necha MB), tez ochiladi.
#                Shablon (formulali fayl) HISOBOT papkasida o'zgarishsiz qoladi, tayyorlari TAYYOR papkaga tushadi.
#   "formulas" — tayyor fayl formulalari bilan saqlanadi (112 MB, sekin); keyingi safar u shablon bo'ladi.
OUTPUT_MODE = "values"

# Tayyor fayllar shu yerga saqlanadi (None bo'lsa: values -> HISOBOT\TAYYOR, formulas -> HISOBOT)
OUT_FOLDER = None

# MKO nomi (xom fayl nomining birinchi so'zi)  ->  Hisobot fayl nomi shabloni
# !!! Faqat "клиент9" fayl nomi (Hisobot_Client9_...) rasmdan ma'lum.
# !!! Qolganlarini o'z fayl nomlaringizga qarab TO'G'RILANG ( --check bilan tekshiring ).
TEMPLATES = {
    "клиент1":       "Hisobot_Client1_*.xlsx",
    "клиент2":     "Hisobot_Client2_*.xlsx",
    "клиент3":     "Hisobot_Client3_*.xlsx",
    "клиент4":      "Hisobot_Client4_*.xlsx",
    "клиент5":    "Hisobot_Client5_*.xlsx",
    "клиент6": "Hisobot_Client6_*.xlsx",
    "клиент7":     "Hisobot_Client7_*.xlsx",
    "клиент8":       "Hisobot_Client8_*.xlsx",
    "клиент9":    "Hisobot_Client9_*.xlsx",
}

# КП fayli bo'lmasa (masalan клиент3, клиент7): МАНБА_КРЕДИТ dagi eski ma'lumot
# tozalansinmi? True = tozalanadi (eski oy raqamlari qolib ketmaydi) + ogohlantirish
CLEAR_CREDIT_IF_NO_KP = True

# Varaq nomlari (shablondagi bilan bir xil)
SH_BAL_SRC = "МАНБА"
SH_KP_SRC = "МАНБА_КРЕДИТ"
SH_KP_OUT = "Кредит портфели"

# МАНБА_КРЕДИТ tuzilishi (shablondan olingan)
KP_LAST_DATA_COL = 240      # IF — xom КП fayli shu ustungacha (IF faqat sarlavha)
KP_HELPER_FIRST_COL = 241   # IG  (IG, IH, II, IJ, IL — yordamchi formulalar)
KP_HELPER_LAST_COL = 246    # IL
KP_FIRST_FORMULA_ROW = 3
BAL_LAST_COL = 8            # H — МАНБА dagi balans ma'lumoti A:H

# Bir marta nusxalanadigan qatorlar soni (xotira tejash uchun bo'lib qo'yiladi)
COPY_CHUNK_ROWS = 20000

# "values" rejimida МАНБА_КРЕДИТ varag'i (katta xom ma'lumot) tayyor fayldan o'chiriladimi
DROP_KP_SOURCE_IN_VALUES = True

# Hisoblash: False = faqat o'zgargan kataklar, True = to'liq (sekinroq)
FULL_RECALC = False
# =====================================================================

xlFormulas, xlPart, xlByRows, xlByColumns, xlPrevious, xlUp = -4123, 2, 1, 2, 2, -4162
xlCalculationManual = -4135
xlOpenXMLWorkbook = 51
xlPasteValues = -4163
KP_OUT_FIRST_ROW = 16       # "Кредит портфели" da birinchi kredit qatori

_LOOK = str.maketrans("acekmoptxy", "асекмортху")


def norm(s: str) -> str:
    """Nomlarni solishtirish uchun: kichik harf, lotin/kirill o'xshash harflar bir xil, ortiqcha bo'shliqsiz."""
    s = s.lower().translate(_LOOK)
    return re.sub(r"\s+", " ", s).strip()


class Log:
    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.f = open(path, "a", encoding="utf-8")

    def __call__(self, msg=""):
        line = f"[{dt.datetime.now():%H:%M:%S}] {msg}"
        print(line, flush=True)
        self.f.write(line + "\n")
        self.f.flush()


# ----------------------------------------------------------------- fayl qidirish
def find_raw(key: str):
    want_bal = norm(f"{key} баланс")
    want_kp = {norm(f"{key} кп"), norm(f"{key} kp")}      # кирилл КП ёки лотин KP
    bal = kp = None
    for p in RAW_FOLDER.glob("*.xls*"):
        if p.name.startswith("~$"):
            continue
        n = norm(p.stem)
        if n == want_bal:
            bal = p
        elif n in want_kp:
            kp = p
    return bal, kp


def find_template(key: str):
    pat = TEMPLATES.get(key)
    if not pat:
        return None
    cands = [p for p in REPORT_FOLDER.glob(pat) if not p.name.startswith("~$")]
    return max(cands, key=lambda p: p.stat().st_mtime) if cands else None


def to_date(v):
    if v is None or v == "":
        return None
    if hasattr(v, "year"):
        return dt.date(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    return None


# ----------------------------------------------------------------- Excel yordamchilar
def sheet_exists(wb, name):
    return any(ws.Name == name for ws in wb.Worksheets)


def last_row_col(ws, max_col):
    """Xom varaqdagi haqiqiy oxirgi to'ldirilgan qator va ustun (A:max_col ichida)."""
    ur = ws.UsedRange
    c_end = min(ur.Column + ur.Columns.Count - 1, max_col)
    lr = lc = 0
    for c in range(1, c_end + 1):
        r = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        if r > 1 or ws.Cells(1, c).Value is not None:
            lr = max(lr, r)
            lc = c
    return lr, lc


def clear_cols(ws, first_col, last_col):
    rng = ws.Range(ws.Cells(1, first_col), ws.Cells(ws.Rows.Count, last_col))
    try:
        rng.ClearContents()
    except Exception:           # birlashtirilgan kataklar bo'lsa
        rng.Clear()


def copy_to(xl, src_ws, dst_ws, last_row, last_col):
    """Qo'lda Ctrl+C / Ctrl+V qilgandek (qiymat turi, format saqlanadi), lekin bo'laklab."""
    chunk = COPY_CHUNK_ROWS
    r = 1
    while r <= last_row:
        r2 = min(last_row, r + chunk - 1)
        try:
            src_ws.Range(src_ws.Cells(r, 1), src_ws.Cells(r2, last_col)).Copy(dst_ws.Cells(r, 1))
            r = r2 + 1
        except Exception:
            if chunk <= 1000:
                raise
            chunk //= 4          # xotira yetmasa kichikroq bo'lak
        finally:
            xl.CutCopyMode = False


def to_values(xl, wb, loans_n, log, warn):
    """Hisobot varaqlaridagi formulalarni qiymatga aylantiradi (matn turi saqlanadi),
    "Кредит портфели" dagi ortiqcha bo'sh qatorlarni o'chiradi, МАНБА_КРЕДИТ ni olib tashlaydi."""
    for ws in wb.Worksheets:
        if ws.Name in (SH_KP_SRC, SH_BAL_SRC):
            continue
        try:
            if ws.ProtectContents:                  # qulflangan varaq: tegmaymiz (parol so'rovi ilib qo'yadi)
                log(f"   '{ws.Name}' qulflangan — formula holida qoldi (МАНБА orqali to'g'ri ishlaydi)")
                continue
            ur = ws.UsedRange
            if ur.HasFormula is False:
                continue
            r0, c0, nr, nc = ur.Row, ur.Column, ur.Rows.Count, ur.Columns.Count
            r = 0
            while r < nr:
                k = min(COPY_CHUNK_ROWS, nr - r)
                rng = ws.Range(ws.Cells(r0 + r, c0), ws.Cells(r0 + r + k - 1, c0 + nc - 1))
                rng.Copy()
                rng.PasteSpecial(xlPasteValues)
                r += k
            xl.CutCopyMode = False
        except Exception as e:
            warn(f"'{ws.Name}' qiymatga aylanmadi: {e}")
    # ortiqcha formulali bo'sh qatorlar
    if loans_n is not None:
        try:
            ws = wb.Worksheets(SH_KP_OUT)
            ur = ws.UsedRange
            last = ur.Row + ur.Rows.Count - 1
            first_del = KP_OUT_FIRST_ROW + int(loans_n)
            if last >= first_del:
                ws.Rows(f"{first_del}:{last}").Delete()
                log(f"   '{SH_KP_OUT}': {last - first_del + 1} ta bo'sh qator o'chirildi")
        except Exception as e:
            warn(f"'{SH_KP_OUT}' ni qisqartirib bo'lmadi: {e}")
    if DROP_KP_SOURCE_IN_VALUES and sheet_exists(wb, SH_KP_SRC):
        try:
            wb.Worksheets(SH_KP_SRC).Delete()
        except Exception as e:
            warn(f"{SH_KP_SRC} o'chmadi: {e}")
    try:                                    # tashqi havolalar (so'rov chiqmasligi uchun)
        for src in (wb.LinkSources(1) or []):
            wb.BreakLink(src, 1)
    except Exception:
        pass


def pick_big_sheet(wb, log=None):
    """Ma'lumoti eng ko'p ko'rinadigan varaqni tanlaydi (varaq nomiga bog'liq emas)."""
    best, best_n = None, -1
    for ws in wb.Worksheets:
        ur = ws.UsedRange
        n = ur.Rows.Count * ur.Columns.Count
        if log:
            log(f"      varaq '{ws.Name}' ko'rinadi={ws.Visible == -1} oraliq={ur.Address}")
        if ws.Visible == -1 and n > best_n:
            best, best_n = ws, n
    return best or wb.Worksheets(1)


# ----------------------------------------------------------------- bitta MKO
def process(xl, key, tmpl: Path, bal_f: Path, kp_f, out_dir: Path, save: bool, log):
    res = {"mko": key, "status": "OK", "warn": []}
    t0 = time.time()
    wb = bal = kp = None

    def warn(m):
        res["warn"].append(m)
        log(f"   ⚠ {m}")

    try:
        # ---------- 0) баланс faylini AVVAL tekshiramiz (shablon ochilishi ~2 daqiqa)
        log(f"   баланс: {bal_f.name}")
        bal = xl.Workbooks.Open(str(bal_f), UpdateLinks=0, ReadOnly=True)
        xl.Calculation = xlCalculationManual
        sb = pick_big_sheet(bal, log)
        lr, lc = last_row_col(sb, 200)
        log(f"   tanlandi: '{sb.Name}', oxirgi qator={lr}, oxirgi ustun={lc}")
        if lr < 10:
            raise RuntimeError(f"баланс faylida ma'lumot topilmadi (oxirgi qator={lr})")
        if lc > BAL_LAST_COL:
            warn(f"баланс faylida H ustundan keyin ham ma'lumot bor (ustun {lc}); faqat A:H olindi")

        log(f"   shablon: {tmpl.name} (ochilishi ~2 daqiqa)")
        wb = xl.Workbooks.Open(str(tmpl), UpdateLinks=0, ReadOnly=True)
        xl.Calculation = xlCalculationManual
        ws_src = wb.Worksheets(SH_BAL_SRC)

        # ---------- 1) БАЛАНС -> МАНБА
        clear_cols(ws_src, 1, BAL_LAST_COL)
        copy_to(xl, sb, ws_src, lr, BAL_LAST_COL)
        bal.Close(SaveChanges=False)
        bal = None
        log(f"   МАНБА: {lr} qator qo'yildi")

        # ---------- 2) КП -> МАНБА_КРЕДИТ
        has_kp_sheet = sheet_exists(wb, SH_KP_SRC)
        loans_n = None
        if has_kp_sheet:
            ws_kp = wb.Worksheets(SH_KP_SRC)
            if kp_f is not None:
                log(f"   КП: {kp_f.name} (katta fayl, kuting...)")
                kp = xl.Workbooks.Open(str(kp_f), UpdateLinks=0, ReadOnly=True)
                sk = pick_big_sheet(kp, log)
                klr, klc = last_row_col(sk, KP_LAST_DATA_COL + 20)
                if klr < 3:
                    raise RuntimeError(f"КП faylida ma'lumot topilmadi (oxirgi qator={klr})")
                if klc > KP_LAST_DATA_COL:
                    warn(f"КП faylida IF dan keyin ham ustun bor ({klc}); faqat A:IF olindi")
                clear_cols(ws_kp, 1, KP_LAST_DATA_COL)
                copy_to(xl, sk, ws_kp, klr, KP_LAST_DATA_COL)
                title = str(sk.Cells(1, 2).Value or "")
                kp.Close(SaveChanges=False)
                kp = None
                kp_rows = klr
                res["kp_title"] = title
                log(f"   МАНБА_КРЕДИТ: {klr} qator qo'yildi")

                # yordamchi formulalar oxirgi qatorgacha yetib borsinmi
                lfr = ws_kp.Cells(ws_kp.Rows.Count, KP_HELPER_FIRST_COL).End(xlUp).Row
                if lfr < KP_FIRST_FORMULA_ROW:
                    raise RuntimeError("МАНБА_КРЕДИТ da IG:IL yordamchi formulalar topilmadi (shablon buzilgan?)")
                if klr > lfr:
                    ws_kp.Range(ws_kp.Cells(lfr, KP_HELPER_FIRST_COL),
                                ws_kp.Cells(klr, KP_HELPER_LAST_COL)).FillDown()
                    log(f"   IG:IL formulalar {lfr} -> {klr} qatorgacha uzaytirildi")
            else:
                if CLEAR_CREDIT_IF_NO_KP:
                    clear_cols(ws_kp, 1, KP_LAST_DATA_COL)
                    warn("КП fayli yo'q — МАНБА_КРЕДИТ tozalandi (kredit portfeli 0 chiqadi)")
                else:
                    warn("КП fayli yo'q — МАНБА_КРЕДИТ ESKI holicha qoldi!")
        else:
            log("   (shablonda МАНБА_КРЕДИТ varag'i yo'q — kredit qismi o'tkazib yuborildi)")
            if kp_f is not None:
                warn("КП fayli bor, lekin shablonda МАНБА_КРЕДИТ yo'q")

        # ---------- 3) hisoblash
        log("   hisoblanmoqda...")
        if FULL_RECALC:
            xl.CalculateFull()
        else:
            xl.Calculate()

        # ---------- 4) tekshiruvlar
        rep = to_date(ws_src.Range("L13").Value)
        res["org"] = ws_src.Range("L14").Value
        diff = ws_src.Range("L23").Value
        if rep is None:
            raise RuntimeError("Hisobot sanasi o'qilmadi (МАНБА!B5 \"за дд.мм.гггг\" ko'rinishida emasmi?)")
        res["date"] = rep
        log(f"   tashkilot: {res['org']} | sana: {rep:%d.%m.%Y}")
        try:
            if abs(float(diff)) > 1:
                warn(f"БАЛАНС НАЗОРАТИ: фарқ = {diff} (0 bo'lishi kerak)")
            res["diff"] = diff
        except (TypeError, ValueError):
            warn(f"Баланс назорати o'qilmadi: {diff!r}")

        if has_kp_sheet and kp_f is not None:
            m = re.match(r"\s*(\d{2})\.(\d{2})\.(\d{4})", res.get("kp_title", ""))
            if m:
                kd = dt.date(int(m[3]), int(m[2]), int(m[1]))
                if kd != rep:
                    warn(f"SANA MOS EMAS: баланс {rep:%d.%m.%Y}, КП {kd:%d.%m.%Y}")
            else:
                warn("КП sarlavhasidagi sana o'qilmadi (B1)")
            cnt = ws_kp.Range("IL1").Value
            res["loans"] = cnt
            loans_n = int(cnt or 0)
            try:
                ws_out = wb.Worksheets(SH_KP_OUT)
                cap = ws_out.Cells(ws_out.Rows.Count, 1).End(xlUp).Row - 15
                if cnt and cap and cnt > cap:
                    warn(f"Kredit soni ({int(cnt)}) 'Кредит портфели' sig'imidan ({cap}) katta — formulalarni uzaytiring!")
            except Exception:
                pass
            log(f"   faol kreditlar: {int(cnt) if cnt else 0}")

        # ---------- 5) saqlash
        if save and OUTPUT_MODE == "values":
            log("   formulalar qiymatga aylantirilmoqda...")
            to_values(xl, wb, loans_n, log, warn)
        if save:
            nxt = rep + dt.timedelta(days=1)          # 30.09 hisobot -> fayl nomida 01_10_26
            m = re.search(r"\d{2}([._])\d{2}\1\d{2}", tmpl.stem)     # 01.10.26 yoki 01_10_26
            sep = m.group(1) if m else "_"
            tok = f"{nxt:%d}{sep}{nxt:%m}{sep}{nxt:%y}"
            stem = tmpl.stem[:m.start()] + tok + tmpl.stem[m.end():] if m else f"{tmpl.stem}_{tok}"
            out = out_dir / f"{stem}{tmpl.suffix}"
            n = 2
            while out.exists():
                out = out_dir / f"{stem}_{n}{tmpl.suffix}"
                n += 1
            log(f"   saqlanmoqda: {out.name}")
            wb.SaveAs(str(out), FileFormat=xlOpenXMLWorkbook)
            res["file"] = out.name
        wb.Close(SaveChanges=False)
        wb = None
    except Exception as e:
        res["status"] = "XATO"
        res["error"] = f"{type(e).__name__}: {e}"
        log(f"   ✗ {res['error']}")
        log(traceback.format_exc())
    finally:
        for w in (kp, bal, wb):
            try:
                if w is not None:
                    w.Close(SaveChanges=False)
            except Exception:
                pass
    if res["status"] == "OK" and res["warn"]:
        res["status"] = "OGOHLANTIRISH"
    res["sec"] = int(time.time() - t0)
    return res


# ----------------------------------------------------------------- asosiy
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true", help="faqat fayllarni qidirish (Excel ochilmaydi)")
    ap.add_argument("--only", nargs="+", help="faqat shu MKO(lar), masalan: клиент9")
    ap.add_argument("--no-save", action="store_true", help="saqlamasdan sinash")
    a = ap.parse_args()

    if OUT_FOLDER:
        out_dir = Path(OUT_FOLDER)
    else:
        out_dir = REPORT_FOLDER / "TAYYOR" if OUTPUT_MODE == "values" else REPORT_FOLDER
    out_dir.mkdir(parents=True, exist_ok=True)
    keys = list(TEMPLATES)
    if a.only:
        wanted = [norm(x) for x in a.only]
        keys = [k for k in keys if any(w in norm(k) for w in wanted)]
        if not keys:
            sys.exit("--only bo'yicha MKO topilmadi")

    log = Log(REPORT_FOLDER / "logs" / f"log_{dt.datetime.now():%Y%m%d_%H%M}.txt")
    jobs, problems = [], 0
    log(f"Xom fayllar: {RAW_FOLDER}\nHisobotlar : {REPORT_FOLDER}")
    for k in keys:
        bal, kp = find_raw(k)
        tm = find_template(k)
        flag = "OK " if (bal and tm) else "XATO"
        log(f"{flag} {k:12} | баланс: {bal.name if bal else '— YO`Q'} | КП: {kp.name if kp else '— yo`q'} | "
            f"shablon: {tm.name if tm else '— TOPILMADI (' + TEMPLATES.get(k, '?') + ')'}")
        if bal and tm:
            jobs.append((k, tm, bal, kp))
        else:
            problems += 1
    if a.check:
        log(f"Tekshiruv tugadi: tayyor {len(jobs)}, muammo {problems}")
        return
    if not jobs:
        sys.exit("Ishlaydigan MKO yo'q. Avval --check ni ko'ring.")

    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")      # alohida Excel — ochiq fayllaringizga tegmaydi
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    xl.EnableEvents = False
    xl.AskToUpdateLinks = False
    xl.AutomationSecurity = 3                         # makroslar o'chiq
    results = []
    try:
        for i, (k, tm, bal, kp) in enumerate(jobs, 1):
            log(f"=== [{i}/{len(jobs)}] {k}")
            results.append(process(xl, k, tm, bal, kp, out_dir, not a.no_save, log))
    finally:
        try:
            xl.Quit()
        except Exception:
            pass

    log("\n================= NATIJA =================")
    for r in results:
        d = f"{r['date']:%d.%m.%Y}" if r.get("date") else "-"
        log(f"{r['status']:14} {r['mko']:12} {d}  {r['sec']:>5}s  {r.get('file', '')}")
        for w in r["warn"]:
            log(f"{'':14}   ⚠ {w}")
        if r.get("error"):
            log(f"{'':14}   ✗ {r['error']}")
    bad = [r for r in results if r["status"] != "OK"]
    log(f"Jami: {len(results)} ta, to'liq OK: {len(results) - len(bad)}, e'tibor talab: {len(bad)}")


if __name__ == "__main__":
    main()

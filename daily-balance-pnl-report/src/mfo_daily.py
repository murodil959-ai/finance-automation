r"""
MFO kunlik balans/OPU hisobotini TO'LIQ avtomatik yangilaydi.

ISHLATILISHI (Windows'da Task Scheduler orqali har kuni bir marta):
    py -3.14 ".\Баланс_ОПУ\mfo_daily.py" --base-dir ".\Баланс_ОПУ"

PAPKA TUZILISHI (--base-dir ichida):
    raw\     - bugungi xom fayllar (тест_баланс_N.xlsx). Filtrlash SHART EMAS:
               9-klass va nol qoldiqli schetlarni olib tashlash kerak emas.
    tarix\   - kunlik fayllar (dd_mm_yyyy.xlsx) va master (Баланс_ОПУ_МФО_dd.xlsx)
    logs\    - ishlash loglari (avtomatik yaratiladi)

Nima qiladi:
  1. raw\ dagi barcha *.xlsx fayllarni xom ma'lumot deb o'qiydi (filial kodi fayl
     ICHIDAGI 'branch' ustunidan olinadi, fayl nomidan emas).
  2. tarix\ dan ENG OXIRGI kunlik faylni (dd_mm_yyyy.xlsx) shablon qilib oladi.
     Uning ichidagi Отчет!-ga tayanadigan SUMIFS formulalar (yoki, agar shablon
     o'zi ham skript natijasi bo'lsa, yashirin '_formulalar' varag'idagi nusxasi)
     Python'da hisoblanib, formula o'rniga TOZA RAQAM yoziladi. Shuning uchun
     Excel'ning 1 048 576 qator chegarasi muammo bo'lmaydi.
  3. Yangi kunlik faylni tarix\ ga dd_mm_yyyy.xlsx nomi bilan yozadi.
  4. tarix\ dagi ENG OXIRGI master faylni (…Баланс_ОПУ_МФО_dd.xlsx, oldidagi belgi
     ('_' yoki '!') o'zgarmaydi) topib, unga yangi sana ustunini (AB) qo'shadi
     (qiymatlar kunlik fayldan ko'chiriladi) va yangi nom bilan saqlaydi.
  5. logs\ ga log yozadi. Hech qanday tashqi dastur (Excel/LibreOffice) kerak emas.

Sana: standart bo'yicha BUGUNGI kompyuter sanasi. Boshqa sana uchun:
    --date 22.09.2026
"""
import argparse
import copy
import glob
import os
import re
import sys
import time
import traceback
from datetime import datetime, timedelta

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.dimensions import ColumnDimension

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from strip_sheet import strip_sheets
from build_report import load_raw, build_frames, parse_and_eval, full_eval, RAW_META
import yangi_schetlar

DAILY_RE = re.compile(r"^(\d{2})_(\d{2})_(\d{4})\.xlsx$", re.IGNORECASE)
MASTER_RE = re.compile(r"^(.*?)Баланс_ОПУ_МФО_(\d{2})(?:_(\d{2}))?\.xlsx$", re.IGNORECASE)
MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август",
          "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
COMPANY_SHEETS_DEFAULT = ['Клиент1', 'Клиент8', 'Фондфлоу', 'Клиент5', 'Клиент4',
                          'Дарров', 'Мувафак', 'Клиент3', 'Клиент7']
SKIP_SHEETS = {"шаблон", "МКО"}
FORMULA_SHEET = "_formulalar"   # yashirin varaq: Отчет!-formulalarning nusxasi
DAILY_CHG_HEADER = "Кунлик узгариши"   # masterdagi kunlik o'zgarish ustuni sarlavhasi


def log(msg, logf=None):
    line = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
    try:
        print(line)
    except UnicodeEncodeError:
        print(line.encode("ascii", "replace").decode())
    if logf:
        logf.write(line + "\n")
        logf.flush()


# ---------------------------------------------------------------------------
# Fayllarni topish
# ---------------------------------------------------------------------------

def find_latest_daily(history_dir):
    """'tarix' papkasidan eng oxirgi dd_mm_yyyy.xlsx faylni topadi."""
    best, best_date = None, None
    for fn in os.listdir(history_dir):
        m = DAILY_RE.match(fn)
        if not m:
            continue
        dd, mm, yyyy = m.groups()
        try:
            d = datetime(int(yyyy), int(mm), int(dd))
        except ValueError:
            continue
        if best_date is None or d > best_date:
            best, best_date = fn, d
    if best is None:
        return None, None
    return os.path.join(history_dir, best), best_date


def master_last_date(path):
    """Master faylning company varag'idagi 4-qatordan eng oxirgi sanani o'qiydi."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for sn in COMPANY_SHEETS_DEFAULT:
            if sn in wb.sheetnames:
                for row in wb[sn].iter_rows(min_row=4, max_row=4, values_only=True):
                    dates = [v for v in row if isinstance(v, datetime)]
                    return max(dates) if dates else None
    finally:
        wb.close()
    return None


def find_latest_master(history_dir):
    """Eng oxirgi sanali master faylni topadi. Qaytaradi: (yo'l, sana, nom_prefiksi)."""
    best = None
    for fn in os.listdir(history_dir):
        if fn.startswith("~$"):        # Excel vaqtinchalik (ochiq fayl) belgisi
            continue
        m = MASTER_RE.match(fn)
        if not m:
            continue
        path = os.path.join(history_dir, fn)
        try:
            d = master_last_date(path)
        except Exception:
            continue
        if d is None:
            continue
        key = (d, os.path.getmtime(path))
        if best is None or key > best[0]:
            best = (key, path, d, m.group(1))
    if best is None:
        return None, None, "_"
    return best[1], best[2], best[3]


# ---------------------------------------------------------------------------
# Formulalarni Excel'dagidek "ustun qo'shish" bo'yicha siljitish
# (openpyxl insert_cols formulalarni o'zgartirmaydi - shuning uchun o'zimiz qilamiz)
# ---------------------------------------------------------------------------

REF_RE = re.compile(
    r"(?<![\w.$])"
    r"(?P<sheet>(?:'[^']+'|[^\s!+\-*/(),:=<>&\"']+)!)?"
    r"(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)"
    r"(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?"
    r"(?![\w(])"
)


def shift_formula_cols(formula, home_sheet, shift_sheets, at):
    """shift_sheets ga tegishli varaqlarda 'at' ustundan boshlab yangi ustun qo'shilgan
    deb faraz qilib, formuladagi havolalarni +1 ga suradi."""
    def sc(col):
        dollar = col.startswith("$")
        letters = col.lstrip("$")
        try:
            idx = column_index_from_string(letters)
        except ValueError:
            return col
        if idx >= at:
            idx += 1
        return ("$" if dollar else "") + get_column_letter(idx)

    def repl(m):
        sheet_tok = m.group("sheet")
        target = home_sheet if not sheet_tok else sheet_tok[:-1].strip("'")
        if target not in shift_sheets:
            return m.group(0)
        out = (sheet_tok or "") + sc(m.group("c1")) + m.group("r1")
        if m.group("c2"):
            out += ":" + sc(m.group("c2")) + m.group("r2")
        return out

    return REF_RE.sub(repl, formula)


def shift_col_dims(ws, at):
    """Ustun kengliklari/yashirinligini 'at' dan boshlab 1 ustunga suradi."""
    old = []
    for key, d in list(ws.column_dimensions.items()):
        mn = d.min or column_index_from_string(key)
        mx = d.max or mn
        old.append((mn, mx, d))
    for key in list(ws.column_dimensions.keys()):
        del ws.column_dimensions[key]
    for mn, mx, d in sorted(old, key=lambda t: t[0]):
        if mn >= at:
            mn += 1
            mx = 16384 if mx >= 16384 else mx + 1
        elif mx >= at:
            mx = 16384 if mx >= 16384 else mx + 1
        letter = get_column_letter(mn)
        nd = ColumnDimension(ws, index=letter, min=mn, max=mx, width=d.width,
                             hidden=d.hidden, outlineLevel=d.outlineLevel,
                             collapsed=d.collapsed, bestFit=d.bestFit)
        nd._style = copy.copy(d._style)
        ws.column_dimensions[letter] = nd


def copy_col_style(ws, src_col, dst_col, max_row):
    for r in range(1, max_row + 1):
        sc = ws.cell(row=r, column=src_col)
        if sc.has_style:
            ws.cell(row=r, column=dst_col)._style = copy.copy(sc._style)


def rebuild_month_cols(wb, sheets, probe_name, log):
    """Masterdagi oylik ustunlarni sana ustunlaridan qayta quradi (yetishmasa qo'shadi).
    Oy formulasi: =+{oy oxirgi sanasi}{r}-{oldingi oy oxirgi sanasi}{r} (birinchi oy: =+{..}{r})."""
    probe = wb[probe_name]
    groups = []          # [((yil, oy), oxirgi_ustun)]
    for c in range(1, probe.max_column + 1):
        v = probe.cell(row=4, column=c).value
        if isinstance(v, datetime):
            key = (v.year, v.month)
            if groups and groups[-1][0] == key:
                groups[-1] = (key, c)
            else:
                groups.append((key, c))
    chg = next((c for c in range(1, probe.max_column + 1)
                if probe.cell(row=4, column=c).value == DAILY_CHG_HEADER), None)
    if not groups or chg is None:
        log("OGOHLANTIRISH: oylik ustunlar qayta qurilmadi (sana yoki 'Кунлик узгариши' ustuni topilmadi)")
        return
    start = next((c for c in range(chg + 1, probe.max_column + 1)
                  if str(probe.cell(row=4, column=c).value or "").split(" ")[0] in MONTHS), None)
    if start is None:
        log("OGOHLANTIRISH: oylik ustunlar (Январь...) topilmadi — qayta qurilmadi")
        return
    years = {k[0] for k, _ in groups}
    added = []
    for sn in sheets:
        ws = wb[sn]
        rows = [r for r in range(5, ws.max_row + 1)
                if isinstance(ws.cell(row=r, column=start).value, str)
                and ws.cell(row=r, column=start).value.startswith("=")]
        existing = 0
        while str(ws.cell(row=4, column=start + existing).value or "").split(" ")[0] in MONTHS:
            existing += 1
        for i, ((y, m), end_col) in enumerate(groups):
            col = start + i
            if i >= existing:
                for r in range(1, ws.max_row + 1):
                    src = ws.cell(row=r, column=col - 1)
                    if src.has_style:
                        ws.cell(row=r, column=col)._style = copy.copy(src._style)
                pw = ws.column_dimensions[get_column_letter(col - 1)].width
                if pw:
                    ws.column_dimensions[get_column_letter(col)].width = pw
                if sn == sheets[0]:
                    added.append(MONTHS[m - 1])
            ws.cell(row=4, column=col).value = MONTHS[m - 1] + (f" {y}" if len(years) > 1 else "")
            base = groups[i - 1][1] if i > 0 else None
            for r in rows:
                f = f"=+{get_column_letter(end_col)}{r}"
                if base:
                    f += f"-{get_column_letter(base)}{r}"
                ws.cell(row=r, column=col).value = f
        if existing > len(groups):
            log(f"OGOHLANTIRISH {sn}: oylik ustunlar sana oylaridan ko'p ({existing} > {len(groups)})")
    log(f"Oylik ustunlar qayta qurildi: {', '.join(MONTHS[m - 1] for (y, m), _ in groups)}"
        + (f" (yangi qo'shildi: {', '.join(added)})" if added else ""))


# ---------------------------------------------------------------------------
# Asosiy jarayon
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base-dir", required=True)
    ap.add_argument("--date", default=None,
                    help="dd.mm.yyyy. Berilmasa, sana xom fayldagi 'last_load_date' ustunidan olinadi")
    args = ap.parse_args()

    raw_dir = os.path.join(args.base_dir, "raw")
    hist_dir = os.path.join(args.base_dir, "tarix")
    logs_dir = os.path.join(args.base_dir, "logs")
    os.makedirs(raw_dir, exist_ok=True)
    os.makedirs(hist_dir, exist_ok=True)
    os.makedirs(logs_dir, exist_ok=True)

    records = None
    date_note = ""
    if args.date:
        new_date = datetime.strptime(args.date, "%d.%m.%Y")
    else:
        # Sana xom ma'lumotning o'zidan: 'last_load_date' (yuklanish kuni), bo'lmasa oxirgi l_date
        raw_files0 = [f for f in glob.glob(os.path.join(raw_dir, "*.xlsx"))
                      if not os.path.basename(f).startswith("~$")]
        if not raw_files0:
            print(f"XATO: {raw_dir} papkasida xlsx fayl topilmadi. To'xtatildi.")
            sys.exit(1)
        print("Xom fayllar o'qilmoqda (sanani aniqlash uchun)...")
        t_load = time.time()
        records = load_raw(raw_files0)
        print(f"Jami {len(records):,} qator ({time.time()-t_load:.0f}s)")
        loads = sorted(RAW_META["last_load"])
        if loads:
            # last_load_date = ertalabki yuklanish; ma'lumot oldingi kun oxiriga
            new_date = datetime.strptime(loads[-1], "%Y-%m-%d") - timedelta(days=1)
            date_note = (f"Hisobot sanasi {new_date:%d.%m.%Y} "
                         f"(xom fayldagi last_load_date {loads[-1]} dan 1 kun oldin)")
            if len(loads) > 1:
                date_note += f" (fayllarda turli sanalar bor: {loads} — eng oxirgisi olindi)"
            if RAW_META["l_date_max"]:
                date_note += f"; oxirgi operatsiya sanasi (l_date) {datetime.strptime(RAW_META['l_date_max'], '%Y-%m-%d'):%d.%m.%Y}"
        elif RAW_META["l_date_max"]:
            new_date = datetime.strptime(RAW_META["l_date_max"], "%Y-%m-%d")
            date_note = f"OGOHLANTIRISH: last_load_date ustuni yo'q — sana oxirgi l_date dan olindi: {new_date:%d.%m.%Y}"
        else:
            print("XATO: xom fayllarda na last_load_date, na l_date sanasi topildi. "
                  "Sanani --date dd.mm.yyyy bilan bering.")
            sys.exit(1)
    new_date = datetime(new_date.year, new_date.month, new_date.day)

    log_path = os.path.join(logs_dir, f"log_{new_date:%Y%m%d}.txt")
    with open(log_path, "w", encoding="utf-8") as logf:
        t0 = time.time()
        try:
            log(f"=== {new_date:%d.%m.%Y} uchun hisobot boshlandi ===", logf)
            if date_note:
                log(date_note, logf)

            raw_files = [f for f in glob.glob(os.path.join(raw_dir, "*.xlsx"))
                         if not os.path.basename(f).startswith("~$")]
            if not raw_files:
                log(f"XATO: {raw_dir} papkasida xlsx fayl topilmadi. To'xtatildi.", logf)
                sys.exit(1)
            log(f"{len(raw_files)} ta xom fayl topildi: {[os.path.basename(f) for f in raw_files]}", logf)

            daily_template, template_date = find_latest_daily(hist_dir)
            if daily_template is None:
                log(f"XATO: {hist_dir} papkasida oldingi kunlik fayl (dd_mm_yyyy.xlsx) topilmadi.", logf)
                sys.exit(1)
            if template_date == new_date:
                log(f"{new_date:%d.%m.%Y} uchun hisobot allaqachon bor ({os.path.basename(daily_template)}). "
                    f"Qayta qilinmadi.", logf)
                sys.exit(3)
            if template_date > new_date:
                log(f"XATO: eng oxirgi kunlik fayl ({template_date:%d.%m.%Y}) yangi sanadan "
                    f"({new_date:%d.%m.%Y}) oldin emas. To'xtatildi. Shu sanani qayta hisoblash uchun "
                    f"tarix\\ dan {new_date:%d_%m_%Y}.xlsx (va shu kunning master faylini) olib tashlang.", logf)
                sys.exit(1)
            log(f"Shablon: {os.path.basename(daily_template)} ({template_date:%d.%m.%Y})", logf)

            master_template, master_date, master_prefix = find_latest_master(hist_dir)
            if master_template is None:
                log("OGOHLANTIRISH: master fayl topilmadi - faqat kunlik fayl yangilanadi.", logf)
            elif master_date >= new_date:
                log(f"OGOHLANTIRISH: master fayldagi oxirgi sana ({master_date:%d.%m.%Y}) yangi sanadan "
                    f"oldin emas - master yangilanmaydi.", logf)
                master_template = None
            else:
                log(f"Master shablon: {os.path.basename(master_template)} (oxirgi sana {master_date:%d.%m.%Y})", logf)

            # ------------------------------------------------------------------
            # 1) Shablonni tayyorlash (katta 'Отчет' varag'ini olib tashlaymiz)
            # ------------------------------------------------------------------
            stripped = os.path.join(args.base_dir, "_tmpl_stripped.xlsx")
            strip_sheets(daily_template, stripped, {"Отчет"})

            log("Shablon o'qilmoqda...", logf)
            wb_ref = openpyxl.load_workbook(stripped, data_only=True)
            wb_edit = openpyxl.load_workbook(stripped, data_only=False)

            shablon_map = {}
            for row in wb_ref["шаблон"].iter_rows(min_row=3, values_only=True):
                code, target = row[0], row[2]
                if code is not None and target is not None:
                    shablon_map[str(code)] = target
            mko_map = {}
            for row in wb_ref["МКО"].iter_rows(min_row=2, values_only=True):
                branch, name_uz = row[0], row[1]
                if branch is not None:
                    mko_map[str(branch)] = name_uz
            log(f"{len(shablon_map)} shablon qatori, {len(mko_map)} kompaniya yuklandi", logf)

            if records is None:
                log("Xom fayllar o'qilmoqda...", logf)
                records = load_raw(raw_files)
                log(f"Jami {len(records):,} qator ({time.time()-t0:.0f}s)", logf)

            # Yangi schetlar (ОПУ 4/5, balans 1/2/3) -> barcha MKO varaqlariga alohida qator
            new_accs = yangi_schetlar.find_new_accounts(records, shablon_map, mko_map)
            added_rows = yangi_schetlar.add_to_daily(
                wb_edit, wb_ref, COMPANY_SHEETS_DEFAULT, new_accs, shablon_map,
                log=lambda m: log(m, logf))
            if not new_accs:
                log("Yangi schet yo'q (shablonga qo'shiladigan)", logf)

            # Отчет!-ga tayanadigan formulalar: (varaq, hujayra) -> (formula, eski qiymat)
            targets = {}
            for sn in wb_edit.sheetnames:
                if sn in SKIP_SHEETS or sn == FORMULA_SHEET:
                    continue
                for row in wb_edit[sn].iter_rows():
                    for cell in row:
                        v = cell.value
                        if isinstance(v, str) and v.startswith("=") and "Отчет!" in v:
                            targets[(sn, cell.coordinate)] = (v, wb_ref[sn][cell.coordinate].value)
            n_direct = len(targets)
            if FORMULA_SHEET in wb_edit.sheetnames:
                for r in wb_edit[FORMULA_SHEET].iter_rows(min_row=2, values_only=True):
                    sn, coord, f = r[0], r[1], r[2]
                    if sn in wb_edit.sheetnames and coord and f and (sn, coord) not in targets:
                        targets[(sn, coord)] = ("=" + f, wb_ref[sn][coord].value)
            log(f"Hisoblanadigan formulalar: {len(targets)} ta "
                f"({n_direct} ta shablonda, {len(targets) - n_direct} ta '{FORMULA_SHEET}' varag'idan)", logf)
            if not targets:
                log("XATO: shablonda Отчет!-ga tayanadigan formula ham, '_formulalar' varag'i ham topilmadi.", logf)
                sys.exit(1)

            # ------------------------------------------------------------------
            # 2) Xom fayllarni o'qish va yig'ish
            # ------------------------------------------------------------------
            agg = build_frames(records, shablon_map, mko_map)
            seen = agg["companies_seen"]
            log(f"Shu partiyadagi kompaniyalar ({len(seen)}): {sorted(seen)}", logf)
            if agg["unmapped_branch"]:
                log(f"OGOHLANTIRISH: МКОda yo'q filiallar: {sorted(agg['unmapped_branch'])}", logf)
            bad_unmapped = {a: v for a, v in agg["unmapped_amount"].items()
                            if a[:1] != "9" and abs(v) > 0.5}
            if bad_unmapped:
                log(f"OGOHLANTIRISH: 'шаблон'да yo'q, lekin qoldig'i bor schetlar (balansga kirmayapti): "
                    f"{dict(sorted(bad_unmapped.items()))}", logf)

            # ------------------------------------------------------------------
            # 3) Formulalarni qiymatga almashtirish
            # ------------------------------------------------------------------
            n_replaced = n_cached = n_err = 0
            stale = {}
            for (sn, coord), (formula, old_val) in targets.items():
                ws = wb_edit[sn]
                cell = ws[coord]
                try:
                    value, comps = parse_and_eval(formula, sn, cell.row, agg, wb_ref)
                except Exception as e:
                    log(f"XATO {sn}!{coord}: {e}", logf)
                    n_err += 1
                    cell.value = old_val
                    continue
                if comps and not comps.issubset(seen):
                    cell.value = old_val
                    n_cached += 1
                    for c in comps - seen:
                        stale[c] = stale.get(c, 0) + 1
                else:
                    cell.value = value
                    n_replaced += 1
            log(f"{n_replaced} hujayra yangilandi, {n_cached} eskicha qoldi, {n_err} xato", logf)
            if stale:
                log(f"Eskicha qolgan kompaniyalar (bugun xom fayli yo'q): {stale}", logf)

            # Formulalar nusxasi: ertangi kun shu faylni shablon qilib ola oladi
            if FORMULA_SHEET in wb_edit.sheetnames:
                del wb_edit[FORMULA_SHEET]
            ws_f = wb_edit.create_sheet(FORMULA_SHEET)
            ws_f.append(["varaq", "hujayra", "formula (boshidagi '=' siz)"])
            for (sn, coord), (formula, _old) in targets.items():
                ws_f.append([sn, coord, formula[1:]])
            ws_f.sheet_state = "hidden"

            # Sanalar
            for sn in wb_edit.sheetnames:
                if sn in SKIP_SHEETS or sn in ("Бухгалтерия", FORMULA_SHEET):
                    continue
                ws = wb_edit[sn]
                if ws["B4"].value is not None:
                    ws["B4"] = new_date
            if "Бухгалтерия" in wb_edit.sheetnames:
                wb_edit["Бухгалтерия"]["C2"] = new_date.strftime("%d.%m.%Y")

            # Balans tekshiruvi (Актив - Мажбурият - Капитал = 0 bo'lishi kerak)
            eval_cache = {}
            for sn in COMPANY_SHEETS_DEFAULT:
                if sn not in wb_edit.sheetnames:
                    continue
                ws = wb_edit[sn]
                for r in range(1, ws.max_row + 1):
                    a = ws.cell(row=r, column=1).value
                    if isinstance(a, str) and a.startswith("БАЛАНС (Актив"):
                        try:
                            bal = full_eval(wb_edit, sn, f"B{r}", eval_cache)
                        except Exception as e:
                            bal = f"hisoblab bo'lmadi: {e}"
                        flag = ""
                        if isinstance(bal, (int, float)) and abs(bal) > 1:
                            flag = "   <-- DIQQAT: balans tushmayapti!"
                        log(f"Balans tekshiruvi {sn}: {bal}{flag}", logf)
                        break

            out_daily = os.path.join(hist_dir, f"{new_date:%d_%m_%Y}.xlsx")
            wb_edit.save(out_daily)
            log(f"Kunlik fayl saqlandi: {out_daily}", logf)

            # ------------------------------------------------------------------
            # 4) Master faylni yangilash
            # ------------------------------------------------------------------
            if master_template:
                log("Master fayl yangilanmoqda...", logf)
                wb_master = openpyxl.load_workbook(master_template, data_only=False)
                if added_rows:
                    yangi_schetlar.add_to_master(wb_master, COMPANY_SHEETS_DEFAULT, added_rows,
                                                 log=lambda m: log(m, logf))

                # 4.1 kunlik fayldan B ustunidagi qiymatlar (jami/subtotal formulalar ham hisoblanadi)
                daily_col_b, bux_vals = {}, {}
                for comp in COMPANY_SHEETS_DEFAULT:
                    if comp in wb_edit.sheetnames:
                        ws_c = wb_edit[comp]
                        vals = {}
                        for r in range(1, ws_c.max_row + 1):
                            try:
                                vals[r] = full_eval(wb_edit, comp, f"B{r}", eval_cache)
                            except Exception as e:
                                log(f"OGOHLANTIRISH {comp}!B{r} hisoblanmadi: {e}", logf)
                                vals[r] = None
                        daily_col_b[comp] = vals
                if "Бухгалтерия" in wb_edit.sheetnames and "Бухгалтерия" in wb_master.sheetnames:
                    ws_bx = wb_edit["Бухгалтерия"]
                    for r in range(1, ws_bx.max_row + 1):
                        for c in range(1, ws_bx.max_column + 1):
                            coord = f"{get_column_letter(c)}{r}"
                            try:
                                bux_vals[(r, c)] = full_eval(wb_edit, "Бухгалтерия", coord, eval_cache)
                            except Exception as e:
                                log(f"OGOHLANTIRISH Бухгалтерия!{coord} hisoblanmadi: {e}", logf)

                shift_sheets = {s for s in COMPANY_SHEETS_DEFAULT + ["СВОД"] if s in wb_master.sheetnames}

                # Masterdagi hozirgi oxirgi sana ustunini 4-qatordan dinamik topamiz
                # (har kuni bir ustun o'ngga suriladi: AA, AB, AC, ...)
                probe = wb_master[next(s for s in COMPANY_SHEETS_DEFAULT if s in shift_sheets)]
                date_cols = [c for c in range(1, probe.max_column + 1)
                             if isinstance(probe.cell(row=4, column=c).value, datetime)]
                if not date_cols:
                    log("XATO: masterda 4-qatorda sanalar topilmadi, tuzilma o'zgargan. Master yangilanmadi.", logf)
                    sys.exit(1)
                last_col = max(date_cols)
                insert_at = last_col + 1
                if probe.cell(row=4, column=last_col + 2).value != DAILY_CHG_HEADER:
                    log(f"XATO: masterda oxirgi sana ustunidan keyin '{DAILY_CHG_HEADER}' ustuni kutilgan joyda "
                        f"emas - tuzilma o'zgargan. Master yangilanmadi.", logf)
                    sys.exit(1)
                daily_chg_col = last_col + 3    # ustun qo'shilgandan keyingi o'rni
                log(f"Master: oxirgi sana ustuni {get_column_letter(last_col)}, "
                    f"yangi ustun {get_column_letter(insert_at)} ga qo'shiladi", logf)

                # 4.2 yangi ustun qo'shish (hujayralar suriladi)
                for sn in shift_sheets:
                    wb_master[sn].insert_cols(insert_at, 1)

                # 4.3 formulalar havolalarini surish (Excel'dagi 'ustun qo'shish' kabi)
                n_shift = 0
                for ws in wb_master.worksheets:
                    for row in ws.iter_rows():
                        for cell in row:
                            v = cell.value
                            if isinstance(v, str) and v.startswith("="):
                                nv = shift_formula_cols(v, ws.title, shift_sheets, insert_at)
                                if nv != v:
                                    cell.value = nv
                                    n_shift += 1
                log(f"Master: {n_shift} formula havolasi ustun qo'shilgani sababli surildi", logf)

                # 4.4 ustun kengliklari, yangi ustun formati va qiymatlari
                new_col = insert_at
                new_letter = get_column_letter(new_col)
                prev_letter = get_column_letter(last_col)
                roll_re = re.compile(rf"=\+?{prev_letter}(\d+)-([A-Z]{{1,3}})(\d+)")
                for sn in COMPANY_SHEETS_DEFAULT + ["СВОД"]:
                    if sn not in shift_sheets:
                        continue
                    ws = wb_master[sn]
                    max_row = ws.max_row
                    shift_col_dims(ws, insert_at)
                    ws.column_dimensions[new_letter] = ColumnDimension(
                        ws, index=new_letter, min=new_col, max=new_col, width=20.0)
                    copy_col_style(ws, last_col, new_col, max_row)

                    label_warn = 0
                    for r in range(1, max_row + 1):
                        aa_val = ws.cell(row=r, column=last_col).value
                        if aa_val is None:
                            continue
                        if sn == "СВОД":
                            if r == 4:
                                ws.cell(row=r, column=new_col).value = f"=+Клиент1!{new_letter}4"
                            else:
                                parts = "+".join(f"{c}!{new_letter}{r}" for c in COMPANY_SHEETS_DEFAULT
                                                 if c in shift_sheets)
                                ws.cell(row=r, column=new_col).value = f"=+{parts}"
                        else:
                            if r == 4:
                                prev4 = ws.cell(row=r, column=last_col).value
                                if isinstance(prev4, str) and prev4.startswith("="):
                                    ws.cell(row=r, column=new_col).value = prev4.replace(prev_letter + "4", new_letter + "4")
                                else:
                                    ws.cell(row=r, column=new_col).value = new_date
                            else:
                                ws.cell(row=r, column=new_col).value = daily_col_b.get(sn, {}).get(r)
                                # varaq tuzilmasi kunlik fayl bilan mos ekanini tekshiramiz
                                if sn in wb_edit.sheetnames:
                                    la = ws.cell(row=r, column=1).value
                                    ld = wb_edit[sn].cell(row=r, column=1).value
                                    if isinstance(la, str) and isinstance(ld, str) and la.strip() != ld.strip():
                                        label_warn += 1
                    if label_warn:
                        log(f"OGOHLANTIRISH {sn}: {label_warn} ta qator nomi kunlik fayl bilan mos emas "
                            f"(qatorlar tartibi o'zgargan bo'lishi mumkin!)", logf)

                    # 4.5 "Кунлик узгариши" va joriy oy ustuni yangi sanaga ko'chadi:
                    #     kunlik:  =+{oldingi}{r}-{oldingi-1}{r}  ->  =+{yangi}{r}-{oldingi}{r}
                    #     oylik:   =+{oldingi}{r}-{oy_boshi}{r}   ->  =+{yangi}{r}-{oy_boshi}{r}
                    for r in range(1, max_row + 1):
                        for c in range(new_col + 2, ws.max_column + 1):
                            cell = ws.cell(row=r, column=c)
                            v = cell.value
                            if not (isinstance(v, str) and v.startswith("=")):
                                continue
                            m = roll_re.fullmatch(v)
                            if m and int(m.group(1)) == r and int(m.group(3)) == r:
                                if c == daily_chg_col:
                                    cell.value = f"=+{new_letter}{r}-{prev_letter}{r}"
                                else:
                                    cell.value = f"=+{new_letter}{r}-{m.group(2)}{r}"
                            elif re.search(rf"(?<![A-Z]){prev_letter}\d", v):
                                log(f"OGOHLANTIRISH {sn}!{cell.coordinate}: kutilmagan formula {v} - qo'lda tekshiring", logf)

                # 4.5b Oylik ustunlar (Январь, Февраль, ...) sana ustunlaridan qaytadan quriladi:
                #      har oy = shu oyning oxirgi sanasi - oldingi oyning oxirgi sanasi
                rebuild_month_cols(wb_master, [s for s in COMPANY_SHEETS_DEFAULT + ["СВОД"] if s in shift_sheets],
                                   probe.title, lambda m: log(m, logf))

                # 4.6 МФО varag'i: oxirgi sana ustuniga havolalar AA -> AB
                if "МФО" in wb_master.sheetnames:
                    n_sub = 0
                    for row in wb_master["МФО"].iter_rows():
                        for cell in row:
                            if isinstance(cell.value, str) and cell.value.startswith("="):
                                nv, n1 = re.subn(rf"(?<=!)(\$?){prev_letter}(\d)", rf"\g<1>{new_letter}\2", cell.value)
                                if n1:
                                    cell.value = nv
                                    n_sub += n1
                    log(f"МФО: {n_sub} havola yangi sana ustuniga o'tkazildi", logf)

                # 4.7 Бухгалтерия (agar masterda bo'lsa) - qiymatlar
                if bux_vals and "Бухгалтерия" in wb_master.sheetnames:
                    wsm = wb_master["Бухгалтерия"]
                    for (r, c), v in bux_vals.items():
                        cell = wsm.cell(row=r, column=c)
                        if isinstance(cell, MergedCell):
                            continue
                        cell.value = v

                out_master = os.path.join(hist_dir, f"{master_prefix}Баланс_ОПУ_МФО_{new_date:%d_%m}.xlsx")
                wb_master.save(out_master)
                log(f"Master fayl saqlandi: {out_master}", logf)

            try:
                os.remove(stripped)
            except OSError:
                pass
            log(f"=== TUGADI ({time.time()-t0:.0f}s) ===", logf)
        except SystemExit:
            raise
        except Exception:
            log("KUTILMAGAN XATO:\n" + traceback.format_exc(), logf)
            sys.exit(1)


if __name__ == "__main__":
    main()

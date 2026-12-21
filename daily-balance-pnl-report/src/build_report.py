"""
MFO kunlik balans/OPU/boshqaruv hisobotini avtomatlashtirish.

Mantiq:
  1. Xom тест_баланс_N.xlsx fayllarni o'qiydi (branch koди FAYL ICHIDAGI 'branch'
     ustunidan olinadi, fayl nomidan emas).
  2. Oldingi kunning tayyor fayli (masalan 21_09_2026.xlsx) TEMPLATE sifatida
     ishlatiladi: undagi 'шаблон' (счет->satr) va 'МКО' (filial->компания)
     lookup jadvallari o'qiladi.
  3. Har bir kompaniya varag'i va 'Бухгалтерия' varag'idagi *faqat* Отчет!$X:$X
     ga tayanadigan SUMIFS formulalar aniqlanadi va ularning natijasi Python/
     pandas orqali (xotirada, Excel qator chegarasisiz) hisoblanib, formula
     o'rniga TOZA RAQAM yoziladi. Boshqa barcha formulalar (SUM, +B10+B11,
     balans tekshiruvi va h.k.) formulaligicha qoladi.
  4. Natijada gigant 'Отчет' varag'i (1 mln+ qator) umuman kerak bo'lmaydi ->
     Excel'ning 1 048 576 qator chegarasi muammosi butunlay yo'qoladi.
  5. Ushbu partiyada xom fayli KELMAGAN kompaniyalar uchun oldingi qiymatlar
     o'zgarishsiz saqlanadi (nolga tushirilmaydi).
"""
import os
import re
import sys
import glob
from datetime import datetime
from collections import defaultdict

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

RAW_COLS = ["branch", "id", "account_name", "act", "pas", "bdt", "bct", "l_date"]

# ---------------------------------------------------------------------------
# 1) Load raw ledger files
# ---------------------------------------------------------------------------

RAW_META = {"last_load": set(), "l_date_max": None}


def _as_date_str(v):
    """datetime yoki '2026-11-01 04:32:31+05:00' -> '2026-11-01' (bo'lmasa None)."""
    if v is None:
        return None
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    m = re.match(r"\s*(\d{4}-\d{2}-\d{2})", str(v))
    if m:
        return m.group(1)
    m = re.match(r"\s*(\d{2})\.(\d{2})\.(\d{4})", str(v))
    return f"{m.group(3)}-{m.group(2)}-{m.group(1)}" if m else None


def load_raw(raw_files):
    """Xom баланс fayllarni o'qiydi. Ustunlar SARLAVHA NOMI bo'yicha topiladi,
    shuning uchun ba'zi fayllarda 'v_date' ustuni bo'lmasa ham ishlaydi.
    Natija har doim 9 elementli tuple:
    (branch, id, account_name, v_date, act, pas, bdt, bct, l_date)."""
    aliases = {
        "branch": ["branch"],
        "id": ["id"],
        "account_name": ["account_name"],
        "v_date": ["v_date"],
        "act": ["остаток актив", "act"],
        "pas": ["остаток пассив", "pas"],
        "bdt": ["bdt"],
        "bct": ["bct"],
        "l_date": ["l_date"],
    }
    required = ["branch", "id", "act", "pas", "bdt", "bct"]
    order = ["branch", "id", "account_name", "v_date", "act", "pas", "bdt", "bct", "l_date"]
    records = []
    RAW_META["last_load"] = set()
    RAW_META["l_date_max"] = None
    for path in raw_files:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = ws.iter_rows(values_only=True)
        header = [str(h).strip().lower() if h is not None else "" for h in next(rows)]
        idx = {}
        for key, names in aliases.items():
            for nm in names:
                if nm in header:
                    idx[key] = header.index(nm)
                    break
        missing = [k for k in required if k not in idx]
        if missing:
            wb.close()
            raise ValueError(f"{os.path.basename(path)}: ustun(lar) topilmadi: {missing}. Sarlavha: {header}")
        i_load = header.index("last_load_date") if "last_load_date" in header else None
        i_ld = idx.get("l_date")
        n = 0
        prev_load, ld_raw = object(), []
        for row in rows:
            if row is None or len(row) <= idx["id"] or row[idx["id"]] is None:
                continue
            records.append(tuple(row[idx[k]] if k in idx and idx[k] < len(row) else None for k in order))
            n += 1
            if i_load is not None and i_load < len(row) and row[i_load] != prev_load:
                prev_load = row[i_load]
                ds = _as_date_str(prev_load)
                if ds:
                    RAW_META["last_load"].add(ds)
            if i_ld is not None and i_ld < len(row) and row[i_ld] is not None:
                ld_raw.append(row[i_ld])
        dts = [d for d in ld_raw if hasattr(d, "strftime")]
        cand = [_as_date_str(max(dts))] if dts else []
        cand += [s for s in {_as_date_str(d) for d in ld_raw if not hasattr(d, "strftime")} if s]
        if RAW_META["l_date_max"]:
            cand.append(RAW_META["l_date_max"])
        RAW_META["l_date_max"] = max(cand) if cand else None
        wb.close()
        print(f"  {os.path.basename(path)}: {n:,} qator ({len(header)} ustun)")
    return records


def build_frames(records, shablon_map, mko_map):
    """Xom qatorlarni hisoblab, aggregatsiya uchun lug'atlar quradi."""
    suma_by_company_line = defaultdict(float)
    suma_by_digit1_company = defaultdict(float)
    suma_by_acc5_company = defaultdict(float)
    bdt_by_acc5_company = defaultdict(float)
    suma_by_unik = defaultdict(float)

    unmapped_acc5 = set()
    unmapped_amount = defaultdict(float)   # shablonda yo'q schetlar bo'yicha |qoldiq| yig'indisi
    unmapped_branch = set()
    companies_seen = set()

    for row in records:
        branch, _id, _name, _vdate, act, pas, bdt, bct, _ldate = row
        branch = str(branch)
        _id = str(_id)
        act = act or 0
        pas = pas or 0
        bdt = bdt or 0
        suma = act - pas

        acc5 = _id[:5]
        digit1 = _id[:1]
        company = mko_map.get(branch)
        line_item = shablon_map.get(acc5)
        unik = f"{acc5}{company or ''}{_id[19:20]}"

        if company is None:
            unmapped_branch.add(branch)
            continue
        companies_seen.add(company)

        if line_item is not None:
            suma_by_company_line[(company, line_item)] += suma
        else:
            unmapped_acc5.add(acc5)
            unmapped_amount[acc5] += abs(suma)

        suma_by_digit1_company[(digit1, company)] += suma
        suma_by_acc5_company[(acc5, company)] += suma
        bdt_by_acc5_company[(acc5, company)] += bdt
        suma_by_unik[unik] += suma

    return {
        "suma_by_company_line": suma_by_company_line,
        "suma_by_digit1_company": suma_by_digit1_company,
        "suma_by_acc5_company": suma_by_acc5_company,
        "bdt_by_acc5_company": bdt_by_acc5_company,
        "suma_by_unik": suma_by_unik,
        "unmapped_acc5": unmapped_acc5,
        "unmapped_amount": unmapped_amount,
        "unmapped_branch": unmapped_branch,
        "companies_seen": companies_seen,
    }


# ---------------------------------------------------------------------------
# 2) Formula parser/evaluator for "=...SUMIFS(Отчет!...)..." cells
# ---------------------------------------------------------------------------

SUMIFS_RE = re.compile(r"SUMIFS\(([^()]*)\)")
CELLREF_RE = re.compile(r"^(?:([^!]+)!)?(\$?)([A-Z]+)(\$?)(\d+)$")


def split_args(s):
    return [a.strip() for a in s.split(",")]


def resolve_ref(token, cur_sheet_name, cur_row, wb_values, wb_formulas):
    """$A6 / C$3 / Бухгалтерия!$N6 kabi hujayra havolasini haqiqiy qiymatga aylantiradi."""
    token = token.strip()
    m = CELLREF_RE.match(token)
    if not m:
        # literal number yoki so'z (masalan 42001, 10503, 4, 5)
        try:
            return float(token)
        except ValueError:
            return token.strip('"')
    sheet, _, col, _, row = m.groups()
    sheet = sheet or cur_sheet_name
    row = int(row)
    ws_vals = wb_values[sheet]
    val = ws_vals[f"{col}{row}"].value
    return val


def parse_and_eval(formula, cur_sheet_name, row_num, agg, wb_values):
    """Formulani baholaydi: umumiy ishora, SUMIFS hadlari (+/-), va /1000 ni izlaydi.

    Qaytaradi: (qiymat, shu formulaga aloqador kompaniyalar to'plami)
    """
    body = formula[1:]  # remove leading '='
    scale = 1.0
    if body.endswith("/1000"):
        scale = 1.0 / 1000.0
        body = body[: -len("/1000")]

    total = 0.0
    companies = set()
    for m in re.finditer(r"([+-]?)SUMIFS\(([^()]*)\)", body):
        sign = -1.0 if m.group(1) == "-" else 1.0
        args = split_args(m.group(2))
        sum_range = args[0]
        crit_pairs = list(zip(args[1::2], args[2::2]))

        sum_col_letter = re.search(r"\$?([A-Z]+):\$?[A-Z]+", sum_range).group(1)

        crits = {}
        for crit_range, crit_val_token in crit_pairs:
            crit_col = re.search(r"\$?([A-Z]+):\$?[A-Z]+", crit_range).group(1)
            val = resolve_ref(crit_val_token, cur_sheet_name, row_num, wb_values, None)
            crits[crit_col] = val

        term, company = _lookup(sum_col_letter, crits, agg)
        if company:
            companies.add(company)
        total += sign * term

    return total * scale, companies


def _lookup(sum_col_letter, crits, agg):
    """Qaytaradi: (qiymat, kompaniya_nomi_yoki_None)."""
    cols = set(crits.keys())
    if cols == {"K", "L"}:
        company = crits["L"]
        key = (company, crits["K"])
        return agg["suma_by_company_line"].get(key, 0.0), company
    if cols == {"I", "L"}:
        company = crits["L"]
        key = (_norm_num_str(crits["I"]), company)
        return agg["suma_by_digit1_company"].get(key, 0.0), company
    if cols == {"J", "L"}:
        company = crits["L"]
        key = (_norm_num_str(crits["J"]), company)
        if sum_col_letter == "N":
            return agg["suma_by_acc5_company"].get(key, 0.0), company
        elif sum_col_letter == "F":
            return agg["bdt_by_acc5_company"].get(key, 0.0), company
    if cols == {"M"}:
        unik_key = crits["M"]
        # unik = acc5(5) + company + last_digit(1) -> companyni matndan ajratib olamiz
        company = str(unik_key)[5:-1]
        return agg["suma_by_unik"].get(unik_key, 0.0), company
    raise ValueError(f"Notanish SUMIFS shabloni: cols={cols} sum_col={sum_col_letter}")


def _norm_num_str(v):
    """42001 (float 42001.0) yoki '42001' -> '42001' qilib solishtirish uchun."""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


# ---------------------------------------------------------------------------
# 3) LibreOffice'siz oddiy formulalarni (SUM, +B10+B11, +Sheet!Cell) rekursiv
#    hisoblovchi mini-evaluator. Faqat Отчет!-ga tayanmagan, ALMASHTIRILGANDAN
#    KEYINGI formulalar (subtotal/jami qatorlar) uchun ishlatiladi.
# ---------------------------------------------------------------------------

CELL_RE = re.compile(r"^(?:([^!]+)!)?(\$?)([A-Z]+)(\$?)(\d+)$")
RANGE_RE = re.compile(r"^(?:([^!]+)!)?(\$?)([A-Z]+)(\$?)(\d+):(\$?)([A-Z]+)(\$?)(\d+)$")


def full_eval(wb, sheet_name, coord, _cache=None, _stack=None):
    """wb (openpyxl Workbook, formulalar bilan) ichidagi istalgan hujayrani
    rekursiv hisoblaydi. Qo'llab-quvvatlanadi: son/matn/sana qiymatlar,
    =+Cell, =Cell1+Cell2-Cell3..., =SUM(range,cell,range,...),
    =Sheet!Cell, =Sheet!Cell1+Sheet!Cell2..."""
    if _cache is None:
        _cache = {}
    if _stack is None:
        _stack = set()
    key = (sheet_name, coord)
    if key in _cache:
        return _cache[key]
    if key in _stack:
        raise ValueError(f"Aylanma havola: {key}")
    _stack.add(key)

    ws = wb[sheet_name]
    val = ws[coord].value

    if not (isinstance(val, str) and val.startswith("=")):
        _cache[key] = val
        _stack.discard(key)
        return val

    body = val[1:]

    if body.upper().startswith("SUM(") and body.endswith(")"):
        inner = body[4:-1]
        total = 0.0
        for part in inner.split(","):
            part = part.strip()
            rm = RANGE_RE.match(part)
            if rm:
                rsheet, _, c1, _, r1, _, c2, _, r2 = rm.groups()
                rsheet = rsheet or sheet_name
                col1i = column_index_from_string(c1)
                col2i = column_index_from_string(c2)
                for rr in range(int(r1), int(r2) + 1):
                    for cc in range(col1i, col2i + 1):
                        cl = get_column_letter(cc)
                        v = full_eval(wb, rsheet, f"{cl}{rr}", _cache, _stack)
                        total += (v or 0) if isinstance(v, (int, float)) else 0
            else:
                cm = CELL_RE.match(part)
                if cm:
                    csheet, _, col, _, row = cm.groups()
                    csheet = csheet or sheet_name
                    v = full_eval(wb, csheet, f"{col}{row}", _cache, _stack)
                    total += (v or 0) if isinstance(v, (int, float)) else 0
        _cache[key] = total
        _stack.discard(key)
        return total

    # +/- zanjiri: +Cell1+Cell2-Cell3 yoki +Sheet!Cell1-Sheet!Cell2 ...
    terms = re.findall(r"([+-])((?:[^!+-]+!)?\$?[A-Z]+\$?\d+)", "+" + body if not body.startswith(("+", "-")) else body)
    if terms:
        total = 0.0
        for sign, ref in terms:
            cm = CELL_RE.match(ref)
            csheet, _, col, _, row = cm.groups()
            csheet = csheet or sheet_name
            v = full_eval(wb, csheet, f"{col}{row}", _cache, _stack)
            if isinstance(v, (int, float)):
                total += v if sign == "+" else -v
        _cache[key] = total
        _stack.discard(key)
        return total

    # bitta oddiy havola (masalan =+A4 matn/sana bo'lishi mumkin)
    cm = CELL_RE.match(body.lstrip("+"))
    if cm:
        csheet, _, col, _, row = cm.groups()
        csheet = csheet or sheet_name
        v = full_eval(wb, csheet, f"{col}{row}", _cache, _stack)
        _cache[key] = v
        _stack.discard(key)
        return v

    raise ValueError(f"full_eval: notanish formula {sheet_name}!{coord} = {val!r}")

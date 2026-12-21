"""
Xom fayllarda paydo bo'lgan YANGI schetlarni hisobotga alohida qator qilib qo'shish:
4xxxx (daromad) va 5xxxx (xarajat) — ОПУ; shuningdek 1xxxx/2xxxx/3xxxx — balans
tushishi uchun (aktiv / majburiyat / kapital). 9xxxx (balansdan tashqari) qo'shilmaydi.

"Yangi" = 'шаблон' varag'ida yo'q va shu partiyada qaysidir MKO'da qoldig'i yoki
aylanmasi (act/pas/bdt/bct) noldan farqli.

Har bir yangi schet uchun:
  * 'шаблон' ga (schet, NCI nomi, qator nomi, qator nomi) qo'shiladi -> ertaga u
    oddiy schet bo'lib qoladi, qayta qo'shilmaydi;
  * BARCHA MKO varaqlarida (va masterda СВОД, МФО da ham) "ЖАМИ ДАРОМАДЛАР"
    (4xxxx) yoki "ЖАМИ ХАРАЖАТЛАР" (5xxxx) qatoridan oldin yangi qator qo'shiladi;
  * Excel'dagi "qator qo'shish" kabi barcha formulalar havolalari suriladi va JAMI
    qatori yangi qatorni ham o'z ichiga oladigan qilib kengaytiriladi.
"""
import copy
import re

from openpyxl.utils import get_column_letter

TOTALS = {"1": "ЖАМИ АКТИВЛАР", "2": "ЖАМИ МАЖБУРИЯТЛАР", "3": "ЖАМИ КАПИТАЛ",
          "4": "ЖАМИ ДАРОМАДЛАР", "5": "ЖАМИ ХАРАЖАТЛАР"}
MINUS = {"2", "3", "4"}      # passiv/kapital/daromad: -SUMIFS (mavjud qatorlardagidek)
SUMIFS_TMPL = "SUMIFS(Отчет!$N:$N,Отчет!$K:$K,$A{r},Отчет!$L:$L,$A$4)/1000"

REF_RE = re.compile(
    r"(?<![\w.$])"
    r"(?P<sheet>(?:'[^']+'|[^\s!+\-*/(),:=<>&\"']+)!)?"
    r"(?P<c1>\$?[A-Z]{1,3})(?P<d1>\$?)(?P<r1>\d+)"
    r"(?::(?P<c2>\$?[A-Z]{1,3})(?P<d2>\$?)(?P<r2>\d+))?"
    r"(?![\w(])"
)


def find_new_accounts(records, shablon_map, mko_map):
    """[(acc5, nom)] — shablonda yo'q, 1–5 bilan boshlanadigan, noldan farqli schetlar."""
    activity, names = {}, {}
    for branch, _id, name, _v, act, pas, bdt, bct, _l in records:
        acc5 = str(_id)[:5]
        if acc5[:1] not in TOTALS or acc5 in shablon_map:
            continue
        if mko_map.get(str(branch)) is None:
            continue
        a = abs(act or 0) + abs(pas or 0) + abs(bdt or 0) + abs(bct or 0)
        activity[acc5] = activity.get(acc5, 0) + a
        if name and acc5 not in names:
            names[acc5] = str(name).strip()
    return [(acc, names.get(acc, "")) for acc in sorted(activity) if activity[acc] > 0.005]


def make_label(acc5, name):
    return f"{acc5} {name}".strip() if name else f"{acc5} (yangi schet)"


def _shift_formula(formula, home, sheets, at):
    def repl(m):
        tok = m.group("sheet")
        target = home if not tok else tok[:-1].strip("'")
        if target not in sheets:
            return m.group(0)
        r1 = int(m.group("r1"))
        out = (tok or "") + m.group("c1") + m.group("d1") + str(r1 + 1 if r1 >= at else r1)
        if m.group("c2"):
            r2 = int(m.group("r2"))
            out += ":" + m.group("c2") + m.group("d2") + str(r2 + 1 if r2 >= at else r2)
        return out
    return REF_RE.sub(repl, formula)


def _row_ref_sub(formula, old_row, new_row):
    """Formuladagi old_row qatoriga havolalarni new_row ga almashtiradi (qator nusxasi uchun)."""
    def repl(m):
        out = (m.group("sheet") or "") + m.group("c1") + m.group("d1") + \
            str(new_row if int(m.group("r1")) == old_row else m.group("r1"))
        if m.group("c2"):
            out += ":" + m.group("c2") + m.group("d2") + \
                str(new_row if int(m.group("r2")) == old_row else m.group("r2"))
        return out
    return REF_RE.sub(repl, formula)


def _extend_total(formula, home, at):
    """JAMI qatoridagi at-1 da tugaydigan vertikal diapazonlarni at gacha kengaytiradi."""
    def repl(m):
        if not m.group("c2") or m.group("sheet"):
            return m.group(0)
        r1, r2 = int(m.group("r1")), int(m.group("r2"))
        if r2 == at - 1 and r1 < at and m.group("c1").lstrip("$") == m.group("c2").lstrip("$"):
            return m.group("c1") + m.group("d1") + str(r1) + ":" + m.group("c2") + m.group("d2") + str(at)
        return m.group(0)
    return REF_RE.sub(repl, formula)


def find_total_row(ws, cls):
    label = TOTALS[cls]
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.strip() == label:
            return r
    return None


def insert_row(wb, sheets, at, extra_formula_sheets=()):
    """wb dagi `sheets` varaqlariga `at` qatoriga bo'sh qator qo'shadi, butun kitobdagi
    formulalarni suradi va JAMI qatorini kengaytiradi. Qaytaradi: yangi qator raqami (=at)."""
    sheets = [s for s in sheets if s in wb.sheetnames]
    shift_set = set(sheets)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    nv = _shift_formula(v, ws.title, shift_set, at)
                    if nv != v:
                        cell.value = nv
    # '_formulalar' kabi formulani matn sifatida saqlaydigan varaqlar: (varaq, hujayra, formula)
    for fs in extra_formula_sheets:
        if fs not in wb.sheetnames:
            continue
        for row in wb[fs].iter_rows(min_row=2):
            sn, coord, f = row[0].value, row[1].value, row[2].value
            if sn in shift_set and coord:
                m = re.fullmatch(r"([A-Z]+)(\d+)", str(coord))
                if m and int(m.group(2)) >= at:
                    row[1].value = f"{m.group(1)}{int(m.group(2)) + 1}"
            if sn in shift_set and isinstance(f, str):
                row[2].value = _shift_formula("=" + f, sn, shift_set, at)[1:]
    for sn in sheets:
        ws = wb[sn]
        heights = {r: d.height for r, d in ws.row_dimensions.items() if r >= at and d.height}
        ws.insert_rows(at, 1)
        for r in sorted(heights, reverse=True):
            ws.row_dimensions[r + 1].height = heights[r]
        for c in range(1, ws.max_column + 1):
            src = ws.cell(row=at - 1, column=c)
            if src.has_style:
                ws.cell(row=at, column=c)._style = copy.copy(src._style)
        # JAMI qatori endi at+1 da
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=at + 1, column=c)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = _extend_total(cell.value, sn, at)
    return at


def fill_copy_of_above(ws, at, label, zero_numbers=True):
    """Master varaqlari uchun: yangi qatorni yuqoridagi qatordan nusxalaydi
    (formulalar qator raqami almashtirilib), sonlar 0, A ustun = yangi nom."""
    for c in range(1, ws.max_column + 1):
        src = ws.cell(row=at - 1, column=c).value
        dst = ws.cell(row=at, column=c)
        if c == 1:
            dst.value = label
        elif isinstance(src, str) and src.startswith("="):
            dst.value = _row_ref_sub(src, at - 1, at)
        elif isinstance(src, (int, float)) and not isinstance(src, bool):
            dst.value = 0 if zero_numbers else src
        else:
            dst.value = None


def add_to_daily(wb_edit, wb_ref, company_sheets, new_accounts, shablon_map, log=print):
    """Kunlik shablonga yangi qatorlarni qo'shadi. Qaytaradi: [(cls, label, at)]."""
    done = []
    sheets = [s for s in company_sheets if s in wb_edit.sheetnames]
    if not sheets or not new_accounts:
        return done
    for acc5, name in new_accounts:
        cls = acc5[0]
        label = make_label(acc5, name)
        at = find_total_row(wb_edit[sheets[0]], cls)
        if at is None:
            log(f"OGOHLANTIRISH: '{TOTALS[cls]}' qatori topilmadi — {acc5} qo'shilmadi")
            continue
        bad = [s for s in sheets if find_total_row(wb_edit[s], cls) != at]
        if bad:
            log(f"OGOHLANTIRISH: {bad} varaqlarida '{TOTALS[cls]}' boshqa qatorda — {acc5} qo'shilmadi")
            continue
        insert_row(wb_edit, sheets, at, extra_formula_sheets=("_formulalar",))
        insert_row(wb_ref, sheets, at)
        sign = "-" if cls in MINUS else ""
        for sn in sheets:
            wb_edit[sn].cell(row=at, column=1).value = label
            wb_edit[sn].cell(row=at, column=2).value = "=" + sign + SUMIFS_TMPL.format(r=at)
            wb_ref[sn].cell(row=at, column=1).value = label
            wb_ref[sn].cell(row=at, column=2).value = 0
        if "шаблон" in wb_edit.sheetnames:
            wb_edit["шаблон"].append([acc5, name, label, label])
        shablon_map[acc5] = label
        done.append((cls, label, at))
        log(f"YANGI SCHET {acc5} «{name}» -> barcha MKO varaqlarida {at}-qator ({TOTALS[cls]} dan oldin)")
    return done


def add_to_master(wb_master, company_sheets, added, log=print):
    """Masterga kunlik faylda qo'shilgan qatorlarni xuddi shu joyga qo'shadi."""
    sheets = [s for s in list(company_sheets) + ["СВОД", "МФО"] if s in wb_master.sheetnames]
    for cls, label, at in added:
        probe = next((s for s in company_sheets if s in wb_master.sheetnames), None)
        if probe is None or find_total_row(wb_master[probe], cls) != at:
            raise ValueError(f"masterda '{TOTALS[cls]}' qatori kunlik fayldagi {at}-qatorga mos emas")
        insert_row(wb_master, sheets, at)
        for sn in sheets:
            fill_copy_of_above(wb_master[sn], at, label)
        log(f"Master: «{label}» {at}-qatorga qo'shildi ({len(sheets)} varaq)")

"""Katta varaqni (masalan 1 mln qatorli 'Отчет') xlsx paketidan TEZ olib tashlaydi,
openpyxl bilan to'liq o'qimasdan (zip/XML darajasida)."""
import zipfile
import shutil
import re
from xml.etree import ElementTree as ET

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}
for k, v in NS.items():
    ET.register_namespace("" if k in ("m", "ct", "pr") else k, v)


def strip_sheets(src_path, dst_path, sheet_names_to_remove):
    with zipfile.ZipFile(src_path, "r") as zin:
        wb_xml = zin.read("xl/workbook.xml")
        rels_xml = zin.read("xl/_rels/workbook.xml.rels")
        ct_xml = zin.read("[Content_Types].xml")

        wb_root = ET.fromstring(wb_xml)
        sheets_el = wb_root.find("m:sheets", NS)
        rids_to_remove = []
        for sh in list(sheets_el.findall("m:sheet", NS)):
            if sh.get("name") in sheet_names_to_remove:
                rid = sh.get("{%s}id" % NS["r"])
                rids_to_remove.append(rid)
                sheets_el.remove(sh)

        rels_root = ET.fromstring(rels_xml)
        targets_to_remove = []
        for rel in list(rels_root.findall("pr:Relationship", NS)):
            if rel.get("Id") in rids_to_remove:
                targets_to_remove.append(rel.get("Target"))
                rels_root.remove(rel)

        parts_to_remove = set()
        for t in targets_to_remove:
            t = t.lstrip("/")
            if not t.startswith("xl/"):
                t = "xl/" + t
            parts_to_remove.add(t)

        ct_root = ET.fromstring(ct_xml)
        for override in list(ct_root.findall("ct:Override", NS)):
            pn = override.get("PartName", "").lstrip("/")
            if pn in parts_to_remove:
                ct_root.remove(override)

        xml_decl = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        new_wb_xml = xml_decl + ET.tostring(wb_root, encoding="UTF-8")
        new_rels_xml = xml_decl + ET.tostring(rels_root, encoding="UTF-8")
        new_ct_xml = xml_decl + ET.tostring(ct_root, encoding="UTF-8")

        with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in parts_to_remove:
                    continue
                if item.filename == "xl/workbook.xml":
                    zout.writestr(item, new_wb_xml)
                elif item.filename == "xl/_rels/workbook.xml.rels":
                    zout.writestr(item, new_rels_xml)
                elif item.filename == "[Content_Types].xml":
                    zout.writestr(item, new_ct_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))
    return parts_to_remove

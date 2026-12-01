"""Create data-free report templates from the two supplied December examples."""
import os
import sys
import zipfile
import xml.etree.ElementTree as ET

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT = "http://schemas.openxmlformats.org/package/2006/content-types"
ET.register_namespace("", MAIN)
ET.register_namespace("r", DOC_REL)


def q(ns, tag):
    return f"{{{ns}}}{tag}"


def sanitize(source, target, keep_data_formulas):
    with zipfile.ZipFile(source, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}
    workbook = ET.fromstring(files["xl/workbook.xml"])
    rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rel_map = {r.attrib["Id"]: r for r in rels.findall(q(PKG_REL, "Relationship"))}
    sheets = workbook.find(q(MAIN, "sheets"))
    removed_parts = set()
    for sheet in list(sheets):
        name = sheet.attrib.get("name", "")
        rel_id = sheet.attrib.get(q(DOC_REL, "id"))
        rel = rel_map.get(rel_id)
        if rel is None:
            continue
        part = rel.attrib["Target"].lstrip("/")
        if not part.startswith("xl/"):
            part = "xl/" + part
        if name == "DRM Data":
            sheets.remove(sheet)
            rels.remove(rel)
            removed_parts.add(part)
            continue
        if name == "Data":
            root = ET.fromstring(files[part])
            for row in root.findall(f".//{q(MAIN, 'sheetData')}/{q(MAIN, 'row')}"):
                row_number = int(row.attrib.get("r", "0"))
                for cell in list(row.findall(q(MAIN, "c"))):
                    formula = cell.find(q(MAIN, "f"))
                    col = "".join(ch for ch in cell.attrib.get("r", "") if ch.isalpha())
                    keep_formula = (
                        formula is not None
                        and col in {"BC", "BD", "BE"}
                        and ((keep_data_formulas is True and row_number == 2)
                             or (keep_data_formulas == "all" and row_number > 1))
                    )
                    for child in list(cell):
                        if child.tag == q(MAIN, "f") and keep_formula:
                            continue
                        cell.remove(child)
                    cell.attrib.pop("t", None)
                    if not cell.attrib.get("s"):
                        row.remove(cell)
            files[part] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        else:
            root = ET.fromstring(files[part])
            for cell in root.findall(f".//{q(MAIN, 'sheetData')}/{q(MAIN, 'row')}/{q(MAIN, 'c')}"):
                if cell.find(q(MAIN, "f")) is not None:
                    cached = cell.find(q(MAIN, "v"))
                    if cached is not None:
                        cell.remove(cached)
                    cell.attrib.pop("t", None)
            files[part] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    files["xl/workbook.xml"] = ET.tostring(workbook, encoding="utf-8", xml_declaration=True)
    files["xl/_rels/workbook.xml.rels"] = ET.tostring(rels, encoding="utf-8", xml_declaration=True)
    content_types = ET.fromstring(files["[Content_Types].xml"])
    for item in list(content_types):
        if item.attrib.get("PartName", "").lstrip("/") in removed_parts:
            content_types.remove(item)

    # Remove deleted-sheet references and the stale cached calculation chain, if present.
    for name in list(files):
        if name in removed_parts or name == "xl/calcChain.xml":
            files.pop(name, None)
    for item in list(content_types):
        if item.attrib.get("PartName", "").lstrip("/") == "xl/calcChain.xml":
            content_types.remove(item)
    files["[Content_Types].xml"] = ET.tostring(content_types, encoding="utf-8", xml_declaration=True)

    # Prune shared strings so removed employee rows do not remain hidden in the package.
    sst_path = "xl/sharedStrings.xml"
    if sst_path in files:
        sst = ET.fromstring(files[sst_path])
        old_items = list(sst.findall(q(MAIN, "si")))
        used = set()
        worksheet_paths = [n for n in files if n.startswith("xl/worksheets/") and n.endswith(".xml")]
        for path in worksheet_paths:
            root = ET.fromstring(files[path])
            changed = False
            for cell in root.findall(f".//{q(MAIN, 'sheetData')}/{q(MAIN, 'row')}/{q(MAIN, 'c')}"):
                if cell.attrib.get("t") == "s":
                    value = cell.find(q(MAIN, "v"))
                    if value is not None and value.text is not None:
                        old_index = int(value.text)
                        used.add(old_index)
                        value.text = str(old_index)
            if changed:
                files[path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        remap = {old: new for new, old in enumerate(sorted(used))}
        kept = [old_items[index] for index in sorted(used)]
        for child in list(sst):
            sst.remove(child)
        for item in kept:
            sst.append(item)
        sst.attrib["count"] = str(len(used))
        sst.attrib["uniqueCount"] = str(len(used))
        for path in worksheet_paths:
            root = ET.fromstring(files[path])
            changed = False
            for cell in root.findall(f".//{q(MAIN, 'sheetData')}/{q(MAIN, 'row')}/{q(MAIN, 'c')}"):
                if cell.attrib.get("t") == "s":
                    value = cell.find(q(MAIN, "v"))
                    if value is not None and value.text is not None:
                        value.text = str(remap[int(value.text)])
                        changed = True
            if changed:
                files[path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        files[sst_path] = ET.tostring(sst, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)


if __name__ == "__main__":
    if len(sys.argv) != 4:
        raise SystemExit("Usage: sanitize_report_templates.py integration.xlsx cloudops.xlsx output-directory")
    integration, cloud, output_dir = sys.argv[1:]
    os.makedirs(output_dir, exist_ok=True)
    sanitize(integration, os.path.join(output_dir, "integration-template.xlsx"), "all")
    sanitize(cloud, os.path.join(output_dir, "cloudops-template.xlsx"), "all")

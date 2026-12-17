import datetime
import os
import zipfile
import xml.etree.ElementTree as ET

BASE = "/Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร"
DELIVERY_TEMPLATE = os.path.join(BASE, "ใบส่งของ 68", "0033.ใบส่งของมิตรทวี.xlsx")
BILLING_TEMPLATE = os.path.join(BASE, "ใบวางบิล 69", "ใบวางบิล 11.xlsx")

DELIVERY_OUT_DIR = os.path.join(BASE, "ใบส่งของ 69")
BILLING_OUT_DIR = os.path.join(BASE, "ใบวางบิล 69")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS = {"a": NS_MAIN}

# Register all OOXML namespaces found in the templates so ET preserves prefixes cleanly
NAMESPACES = {
    "": NS_MAIN,
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "xr2": "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
    "xr3": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
}
for prefix, uri in NAMESPACES.items():
    ET.register_namespace(prefix, uri)


def bahttext(amount: float) -> str:
    """Convert numeric THB amount to Thai BAHTTEXT string."""
    digits = ["", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"]
    positions = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน", "ล้าน"]

    def int_to_thai(n: int) -> str:
        if n == 0:
            return "ศูนย์"
        if n >= 1_000_000:
            return int_to_thai(n // 1_000_000) + "ล้าน" + (int_to_thai(n % 1_000_000) if n % 1_000_000 else "")
        s = str(n)
        length = len(s)
        out = []
        for idx, ch in enumerate(s):
            d = int(ch)
            pos = length - idx - 1
            if d == 0:
                continue
            if pos == 0 and d == 1 and length > 1:
                out.append("เอ็ด")
            elif pos == 1 and d == 2:
                out.append("ยี่สิบ")
            elif pos == 1 and d == 1:
                out.append("สิบ")
            else:
                out.append(digits[d] + positions[pos])
        return "".join(out)

    cents = int(round(amount * 100))
    baht = cents // 100
    satang = cents % 100
    if satang == 0:
        return f"{int_to_thai(baht)}บาทถ้วน"
    return f"{int_to_thai(baht)}บาท{int_to_thai(satang)}สตางค์"


def thai_be_serial(day: int, month: int, year_be: int) -> int:
    """Excel date serial when a Buddhist Era year (e.g. 2569) is entered directly."""
    return (datetime.date(year_be, month, day) - datetime.date(1899, 12, 30)).days


def fmt_num(val):
    if abs(val - round(val)) < 1e-9:
        return str(int(round(val)))
    return f"{val:.2f}".rstrip("0").rstrip(".")


def set_cell_value(cell, value=None, cell_type=None):
    """Set numeric or shared-string value on a cell, preserving style and removing old value."""
    # Remove existing <v> and <is>
    for tag in ("a:v", "a:is"):
        el = cell.find(tag, NS)
        if el is not None:
            cell.remove(el)
    if value is None:
        if "t" in cell.attrib:
            del cell.attrib["t"]
        return
    if cell_type is not None:
        cell.attrib["t"] = cell_type
    elif "t" in cell.attrib:
        del cell.attrib["t"]
    v = ET.SubElement(cell, f"{{{NS_MAIN}}}v")
    v.text = str(value)


def set_formula_cached_value(cell, value, cell_type=None):
    """Update cached <v> on a formula cell while keeping <f> intact."""
    v = cell.find("a:v", NS)
    if v is None:
        v = ET.SubElement(cell, f"{{{NS_MAIN}}}v")
    v.text = str(value)
    if cell_type is not None:
        cell.attrib["t"] = cell_type
    elif "t" in cell.attrib:
        del cell.attrib["t"]


def add_shared_string(sst_root, text: str) -> int:
    """Append a plain string <si><t>...</t></si> and return its index."""
    sis = sst_root.findall("a:si", NS)
    idx = len(sis)
    si = ET.SubElement(sst_root, f"{{{NS_MAIN}}}si")
    t = ET.SubElement(si, f"{{{NS_MAIN}}}t")
    if text.startswith(" ") or text.endswith(" "):
        t.attrib["{http://www.w3.org/XML/1998/namespace}space"] = "preserve"
    t.text = text
    sst_root.attrib["count"] = str(idx + 1)
    sst_root.attrib["uniqueCount"] = str(idx + 1)
    return idx


def serialize_xml(root) -> bytes:
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body


def build_delivery_note(bill_no: str, day: int, month: int, year_be: int, items: list, out_path: str):
    """
    items: list of (qty, description, unit_price)
    """
    dd = f"{day:02d}"
    mm = f"{month:02d}"
    yy = f"{year_be % 100:02d}"

    with zipfile.ZipFile(DELIVERY_TEMPLATE, "r") as zin:
        sst = ET.fromstring(zin.read("xl/sharedStrings.xml"))
        ws = ET.fromstring(zin.read("xl/worksheets/sheet1.xml"))

        sis = sst.findall("a:si", NS)

        # Update [14]: 'เลขที่        00033' -> 'เลขที่        00040'
        sis[14].find("a:t", NS).text = f"เลขที่        {bill_no}"

        # Update [15]: rich text Nam + Date
        runs15 = sis[15].findall("a:r", NS)
        # runs15[0]: นาม
        # runs15[1]: …..........บริษัท มงกุฎสิงห์...
        # runs15[2]: วันที่ (bold)
        # runs15[3]: .....24.../....06......../......68........
        runs15[3].find("a:t", NS).text = f".....{dd}.../....{mm}......../......{yy}........"

        # Update [20]: footer date '                      วันที่' + '  24/06/68'
        runs20 = sis[20].findall("a:r", NS)
        runs20[1].find("a:t", NS).text = f"  {dd}/{mm}/{yy}"

        # Map cells by ref
        cell_map = {}
        for row in ws.findall(".//a:sheetData/a:row", NS):
            for c in row.findall("a:c", NS):
                cell_map[c.attrib["r"]] = c

        # Populate rows 13..22
        total = 0.0
        for offset in range(10):
            r = 13 + offset
            cA = cell_map[f"A{r}"]
            cB = cell_map[f"B{r}"]
            cF = cell_map[f"F{r}"]
            cG = cell_map[f"G{r}"]

            if offset < len(items):
                qty, desc, price = items[offset]
                line_total = round(qty * price, 2)
                total = round(total + line_total, 2)
                desc_idx = add_shared_string(sst, desc)

                set_cell_value(cA, fmt_num(qty))
                set_cell_value(cB, desc_idx, cell_type="s")
                set_cell_value(cF, fmt_num(price))
                set_formula_cached_value(cG, fmt_num(line_total))
            else:
                set_cell_value(cA, None)
                set_cell_value(cB, None)
                set_cell_value(cF, None)
                set_formula_cached_value(cG, "0")

        # Update total & Thai Baht text
        thai_txt = bahttext(total)
        set_formula_cached_value(cell_map["G23"], fmt_num(total))
        set_formula_cached_value(cell_map["A23"], thai_txt, cell_type="str")

        # Write out new xlsx preserving all other zip entries verbatim
        os.makedirs(os.path.dirname(out_path), exist_ok=True)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/sharedStrings.xml":
                    zout.writestr(item, serialize_xml(sst))
                elif item.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(item, serialize_xml(ws))
                else:
                    zout.writestr(item, zin.read(item.filename))

    return total, thai_txt


def build_billing_note(billing_no: str, day: int, month: int, year_be: int, bills: list, out_path: str):
    """
    bills: list of (bill_num_int, day, month, year_be, amount)
    """
    dd = f"{day:02d}"
    mm = f"{month:02d}"
    yy = f"{year_be % 100:02d}"

    with zipfile.ZipFile(BILLING_TEMPLATE, "r") as zin:
        sst = ET.fromstring(zin.read("xl/sharedStrings.xml"))
        ws = ET.fromstring(zin.read("xl/worksheets/sheet1.xml"))

        sis = sst.findall("a:si", NS)

        # [9]: ที่อยู่ - trim 14 dots so it stays on page 1 cleanly
        runs9 = sis[9].findall("a:r", NS)
        runs9[1].find("a:t", NS).text = "." * 165

        # [12]: รวมบิล............5..............ฉบับ
        runs12 = sis[12].findall("a:r", NS)
        runs12[1].find("a:t", NS).text = f"............{len(bills)}.............."

        # [14]: เลขที่    R00012
        sis[14].find("a:t", NS).text = f"เลขที่    {billing_no}"

        # [16]: นาม + บริษัท มงกุฎสิงห์ + วันที่
        # Rebuild clean rich-text runs with bold นาม and bold วันที่
        sis[16].clear()
        def add_run(parent, text, bold=False):
            r_el = ET.SubElement(parent, f"{{{NS_MAIN}}}r")
            rpr = ET.SubElement(r_el, f"{{{NS_MAIN}}}rPr")
            if bold:
                ET.SubElement(rpr, f"{{{NS_MAIN}}}b")
            ET.SubElement(rpr, f"{{{NS_MAIN}}}sz", val="14")
            ET.SubElement(rpr, f"{{{NS_MAIN}}}color", theme="1")
            ET.SubElement(rpr, f"{{{NS_MAIN}}}rFont", val="Angsana New")
            ET.SubElement(rpr, f"{{{NS_MAIN}}}family", val="1")
            t_el = ET.SubElement(r_el, f"{{{NS_MAIN}}}t")
            t_el.text = text
        add_run(sis[16], "นาม", bold=True)
        add_run(sis[16], "…..........บริษัท มงกุฎสิงห์........................................................................................", bold=False)
        add_run(sis[16], "วันที่", bold=True)
        add_run(sis[16], f".....{dd}....../…{mm}......./.......{yy}.......", bold=False)

        # [18]: footer date วันที่  17/12/2569
        sis[18].find("a:t", NS).text = f"วันที่  {dd}/{mm}/{year_be}"

        # Map cells by ref
        cell_map = {}
        for row in ws.findall(".//a:sheetData/a:row", NS):
            for c in row.findall("a:c", NS):
                cell_map[c.attrib["r"]] = c

        # Populate rows 13..22 (up to 10 bills)
        total = 0.0
        for offset in range(10):
            r = 13 + offset
            cA = cell_map[f"A{r}"]
            cB = cell_map[f"B{r}"]
            cC = cell_map[f"C{r}"]
            cD = cell_map[f"D{r}"]
            cE = cell_map[f"E{r}"]

            if offset < len(bills):
                bill_int, bd, bm, by, amt = bills[offset]
                total = round(total + amt, 2)
                serial = thai_be_serial(bd, bm, by)

                set_cell_value(cA, str(offset + 1))
                set_cell_value(cB, "1")
                set_cell_value(cC, str(bill_int))
                set_cell_value(cD, str(serial))
                set_cell_value(cE, fmt_num(amt))
            else:
                set_cell_value(cA, None)
                set_cell_value(cB, None)
                set_cell_value(cC, None)
                set_cell_value(cD, None)
                set_cell_value(cE, None)

        # Update total & Thai Baht text
        thai_txt = bahttext(total)
        set_formula_cached_value(cell_map["F23"], fmt_num(total))
        set_formula_cached_value(cell_map["A23"], thai_txt, cell_type="str")

        os.makedirs(os.path.dirname(out_path), exist_ok=True)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/sharedStrings.xml":
                    zout.writestr(item, serialize_xml(sst))
                elif item.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(item, serialize_xml(ws))
                else:
                    zout.writestr(item, zin.read(item.filename))

    return total, thai_txt


def main():
    delivery_specs = [
        (
            "00040", 12, 5, 2569,
            [
                (47000, "ฉลากหัวไม้ รวมโลโก้", 0.24),
            ],
        ),
        (
            "00041", 17, 6, 2569,
            [
                (300, "ปก SAMPLE TN 445 3 ตอน 42 สี", 14),
            ],
        ),
        (
            "00042", 17, 8, 2569,
            [
                (378, "ปก SAMPLE TN 445 3 ตอน 42 สี", 14),
                (4000, "ฉลากหัวไม้ รวมโลโก้", 0.24),
            ],
        ),
        (
            "00043", 16, 11, 2569,
            [
                (600, "ปฏิทิน 15.5 x 21 ราย 12 เดือน พิมพ์ 4 สี", 23),
                (20, "ใบรับคืนสินค้า", 150),
            ],
        ),
        (
            "00044", 17, 12, 2569,
            [
                (7750, "สายคาดมงกุฎทอง", 1),
                (46000, "ฉลากมงกุฎทอง", 0.15),
            ],
        ),
    ]

    billing_entries = []
    for bill_no, d, m, y, items in delivery_specs:
        out_path = os.path.join(DELIVERY_OUT_DIR, f"ใบส่งของ เลขที่{bill_no} มงกุฎสิงห์.xlsx")
        total, txt = build_delivery_note(bill_no, d, m, y, items, out_path)
        print(f"Created {out_path} -> {total:,.2f} ({txt})")
        billing_entries.append((int(bill_no), d, m, y, total))

    billing_out = os.path.join(BILLING_OUT_DIR, "ใบวางบิล R00012 มงกุฎสิงห์.xlsx")
    btotal, btxt = build_billing_note("R00012", 17, 12, 2569, billing_entries, billing_out)
    print(f"Created {billing_out} -> {btotal:,.2f} ({btxt})")


if __name__ == "__main__":
    main()

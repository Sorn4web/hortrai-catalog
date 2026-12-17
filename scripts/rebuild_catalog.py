#!/usr/bin/env python3
"""
Scan all historical Excel bills in หอไตร and build:
1. ~/.agents/skills/hortrai-billing/references/price-catalog.json
2. ~/.agents/skills/hortrai-billing/references/price-catalog.md
3. /Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร/ราคาสินค้า หอไตรการพิมพ์ (Offline).html
"""
import datetime
import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

BASE = "/Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร"
SKILL_DIR = "/Users/sorn/.agents/skills/hortrai-billing"
REF_DIR = os.path.join(SKILL_DIR, "references")
CLAUDE_HTML = "/Users/sorn/Downloads/ราคาสินค้า หอไตรการพิมพ์.html"
OFFLINE_HTML = os.path.join(BASE, "ราคาสินค้า หอไตรการพิมพ์ (Offline).html")

NS = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def norm_text(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("ฏ", "ฎ").strip().lower())


def clean_customer(raw: str) -> str:
    s = (raw or "").strip()
    if "มงกุฎสิงห์" in s or "มงกุฏสิงห์" in s:
        return "บริษัท มงกุฎสิงห์ จำกัด"
    if "ครุศาสตร์" in s:
        return "คณะครุศาสตร์ จุฬาลงกรณ์มหาวิทยาลัย"
    if "เฉลิมกาญจนา" in s:
        return "มหาวิทยาลัยเฉลิมกาญจนา"
    if "ธนพล" in s:
        return "คุณธนพล"
    return s or "ไม่ระบุลูกค้า"


def parse_thai_date_from_header(a10: str):
    """Extract (yyyy_be, mm, dd) from header string."""
    # Look for วันที่ ... dd / mm / yy
    m = re.search(r"วันที่[^\d]*(\d{1,2})\D+(\d{1,2}|[ก-ฮ\.]+)\D+(\d{2,4})", a10)
    if not m:
        return None
    d = int(m.group(1))
    m_raw = m.group(2)
    y = int(m.group(3))
    if y < 100:
        y += 2500
    thai_months = {
        "มกราคม": 1, "กุมภาพันธ์": 2, "มีนาคม": 3, "เมษายน": 4,
        "พฤษภาคม": 5, "มิถุนายน": 6, "กรกฎาคม": 7, "สิงหาคม": 8,
        "กันยายน": 9, "ตุลาคม": 10, "พฤศจิกายน": 11, "ธันวาคม": 12,
    }
    if m_raw.isdigit():
        mo = int(m_raw)
    else:
        mo = next((v for k, v in thai_months.items() if k in m_raw), 1)
    return f"{y:04d}-{mo:02d}-{d:02d}", y


def read_xlsx(path: str):
    with zipfile.ZipFile(path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            sroot = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sroot.findall("a:si", NS):
                ss.append("".join(t.text or "" for t in si.findall(".//a:t", NS)))
        ws = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        cells = {}
        for row in ws.findall(".//a:sheetData/a:row", NS):
            for c in row.findall("a:c", NS):
                ref = c.attrib.get("r", "")
                t = c.attrib.get("t", "")
                v = c.find("a:v", NS)
                is_el = c.find("a:is", NS)
                val = None
                if t == "s" and v is not None:
                    val = ss[int(v.text)]
                elif t == "inlineStr" and is_el is not None:
                    val = "".join(x.text or "" for x in is_el.findall(".//a:t", NS))
                elif v is not None:
                    val = v.text
                if val is not None:
                    cells[ref] = val
        return cells


def canonical_item_key(customer: str, name: str):
    n = norm_text(name)
    # Group known equivalent product names for บริษัท มงกุฎสิงห์ จำกัด
    if "มงกุฎสิงห์" in customer:
        if "หัวไม้" in n and "รวมโลโก้" in n:
            return "ฉลากหัวไม้ รวมโลโก้"
        if "หัวไม้" in n and "สิงห์ภูเขา" in n:
            return "ฉลากหัวไม้ สิงห์ภูเขา"
        if ("445" in n) and ("3 ตอน" in n or "42" in n):
            return "ปก SAMPLE TN 445 3 ตอน 42 สี"
        if ("h9898" in n or "ม้าราชา" in n) and ("ปก" in n or "sample" in n or "ตัวอย่าง" in n or "3 ตอน" in n):
            return "ปก SAMPLE ม้าราชา H9898 42 สี 3 ตอน"
        if "m333" in n:
            return "ปก SAMPLE สิงห์ M333 3 ตอน"
        if "tn 2020" in n or "tn2020" in n:
            return "ปก SAMPLE มงกุฎทอง TN 2020 3 ตอน"
        if ("60 สี" in n) and ("มงกุฎทอง" in n or "sample" in n or "ปก" in n):
            return "ปก SAMPLE มงกุฎทอง 4 ตอน 60 สี"
        if ("24 สี" in n or "2 ตอน" in n) and ("มงกุฎทอง" in n or "sample" in n):
            return "ปก SAMPLE มงกุฎทอง 2 ตอน 24 สี"
        if "ไม่มีเบอร์" in n or "ไม่มีนัมเบอร์" in n:
            return "ปก SAMPLE มงกุฎทอง ไม่มีเบอร์ 3 ตอน 42 สี"
        if "มงกุฎทอง" in n and ("42 สี" in n or "3 ตอน" in n) and ("ปก" in n or "sample" in n):
            return "ปก SAMPLE มงกุฎทอง 3 ตอน 42 สี"
        if "ปฎิทิน" in n:
            return "ปฏิทิน 15.5 x 21 ราย 12 เดือน พิมพ์ 4 สี (ปฏิทินมงกุฎสิงห์)"
        if "ใบรับคืนสินค้า" in n or n == "ใบคืนสินค้า":
            return "ใบรับคืนสินค้า"
        if "ใบส่งคืนสินค้า" in n:
            return "ใบส่งคืนสินค้า"
        if "สายคาด" in n:
            return "สายคาดมงกุฎทอง"
        if "ฉลากมงกุฎทอง" in n:
            return "ฉลากมงกุฎทอง (ไดคัทมน)"
        if "ฉลากมงกุฎสิงห์" in n and "ฟ้า" in n:
            return "ฉลากมงกุฎสิงห์ สีฟ้า (2 สี ฟ้า+ดำ)"
        if "ฉลากกรรไกร" in n and "แดง" in n:
            return "ฉลากกรรไกรแดง"
        if "ฉลากกรรไกร" in n:
            return "ฉลากกรรไกร (พื้นเทา)"
        if "ฉลากม้าราชา" in n:
            return "ฉลากม้าราชา"
        if "ฉลากช้างราชา" in n:
            return "ฉลากช้างราชา"
        if "ฉลากสิงห์ภูเขา" in n:
            return "ฉลากสิงห์ภูเขา"
        if "ฉลากกิเลนทอง" in n:
            return "ฉลากกิเลนทอง"
        if "ฉลาก nt" in n:
            return "ฉลาก NT (print on demand)"
        if "hanger" in n or "แฮงเกอร์" in n:
            return "Hanger (แฮงเกอร์ รวมตะขอแขวน)"
        if "เล่มตัวอย่าง" in n and "ไม่พิมพ์" in n:
            return "เล่มตัวอย่าง ไม่พิมพ์ไดคัท เส้นพับ + เจาะรู"
    return re.sub(r"\s+", " ", name.strip())


def scan_all_documents():
    docs = []
    seen_ids = set()

    # Collect candidate xlsx files (skip templates, AutoRecovered, and duplicate R00011 in claude_generated)
    all_xlsx = []
    for root, dirs, files in os.walk(BASE):
        for f in sorted(files):
            if not f.endswith(".xlsx") or f.startswith("~$"):
                continue
            full = os.path.join(root, f)
            rel = os.path.relpath(full, BASE)
            if rel.startswith("ฟอร์มเอกสารใหม่/") and "เฉลิมกาญจนา" not in rel:
                continue
            if "รวมข้อมูลลูกค้า" in rel:
                continue
            if rel == "ใบวางบิล 68/claude_generated/ใบวางบิล R00011 มงกุฎสิงห์.xlsx":
                continue  # superseded by ใบวางบิล 69/ใบวางบิล 11.xlsx
            if rel == "ใบวางบิล 66/0001.บิลเงินสดคุณธนพล.xlsx":
                continue  # duplicate of บิลเงินสด 66/0001.บิลเงินสดคุณธนพล.xlsx
            all_xlsx.append((rel, full))

    for rel, full in all_xlsx:
        cells = read_xlsx(full)
        c8 = (cells.get("C8") or "").strip()
        if c8 == "ใบส่งของ":
            kind = "delivery"
        elif c8 == "ใบวางบิล":
            kind = "billing"
        elif c8 == "บิลเงินสด":
            kind = "cash"
        elif c8 == "ใบเสร็จรับเงิน":
            kind = "receipt"
        else:
            continue

        # Document number
        f8 = (cells.get("F8") or "").replace("เลขที่", "").strip()
        h8 = (cells.get("H8") or "").strip()
        doc_no = (f8 or h8).strip()
        # Fix known filename vs cell typos in old 2566 files
        if "0011.ใบส่งของมิตรทวี" in rel and doc_no == "00010":
            doc_no = "00011"
        if "R00006.ใบวางบิลมิตรทวี" in rel:
            doc_no = "R00006"
        if "R00007.ใบวางบิลมิตรทวี" in rel:
            doc_no = "R00007"

        a10 = cells.get("A10") or ""
        customer = clean_customer(a10)
        parsed = parse_thai_date_from_header(a10)
        date_iso, year_be = parsed if parsed else (None, None)

        # Fix known typo in R00010 (dated 08/08/68 in footer, header said 67)
        if doc_no == "R00010":
            date_iso, year_be = "2568-08-08", 2568

        prefix = {"delivery": "DN", "billing": "BN", "cash": "CB", "receipt": "RC"}[kind]
        doc_id = f"{prefix}-{doc_no}"
        if doc_id in seen_ids:
            doc_id = f"{prefix}-{doc_no}-{len(docs)}"
        seen_ids.add(doc_id)

        if kind in ("delivery", "cash", "receipt"):
            lines = []
            total = 0.0
            for r in range(13, 23):
                qty_raw = cells.get(f"A{r}")
                name = (cells.get(f"B{r}") or "").strip()
                unit_raw = cells.get(f"F{r}")
                if (unit_raw or "").strip() == "รวมเงินทั้งสิ้น":
                    break
                if qty_raw is not None:
                    try:
                        float(qty_raw)
                    except ValueError:
                        continue
                if not name and qty_raw is None:
                    continue
                if qty_raw is None and name:
                    # Continuation note on next row (e.g. เฉลิมกาญจนา)
                    if lines:
                        lines[-1]["name"] += " " + name
                    continue
                qty = float(qty_raw) if qty_raw is not None else None
                unit = float(unit_raw) if unit_raw is not None else None
                if unit == 0 and qty is not None and "TN. 1705" in name:
                    unit = None
                amount = round(qty * unit, 2) if (qty is not None and unit is not None) else None
                if amount is not None:
                    total = round(total + amount, 2)
                lines.append({
                    "name": name,
                    "qty": int(qty) if (qty is not None and qty.is_integer()) else qty,
                    "unit": unit,
                    "amount": amount,
                })
            docs.append({
                "id": doc_id,
                "kind": kind,
                "no": doc_no,
                "date": date_iso,
                "year": year_be,
                "customer": customer,
                "total": total,
                "lines": lines,
                "xlsx": rel,
            })
        elif kind == "billing":
            refs = []
            total = 0.0
            for r in range(13, 23):
                idx = cells.get(f"A{r}")
                ref_no = cells.get(f"C{r}")
                dt_raw = cells.get(f"D{r}")
                amt_raw = cells.get(f"E{r}")
                if idx is None and amt_raw is None:
                    continue
                amt = float(amt_raw) if amt_raw is not None else None
                if amt is not None:
                    total = round(total + amt, 2)
                ref_date = None
                if dt_raw is not None:
                    try:
                        n = int(float(dt_raw))
                        if n > 200000:
                            dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=n)
                            ref_date = dt.strftime("%Y-%m-%d")
                    except Exception:
                        pass
                ref_no_str = str(int(float(ref_no))).zfill(5) if (ref_no and str(ref_no).replace(".", "", 1).isdigit()) else str(ref_no or "")
                refs.append({
                    "no": ref_no_str,
                    "date": ref_date,
                    "amount": amt,
                })
            docs.append({
                "id": doc_id,
                "kind": kind,
                "no": doc_no,
                "date": date_iso,
                "year": year_be,
                "customer": customer,
                "total": total,
                "refs": refs,
                "xlsx": rel,
            })

    # Link delivery notes to their billing note
    dn_to_bn = {}
    for d in docs:
        if d["kind"] == "billing":
            for r in d.get("refs", []):
                if r["no"]:
                    dn_to_bn[r["no"]] = d["no"]
    for d in docs:
        if d["kind"] == "delivery" and d["no"] in dn_to_bn:
            d["billing"] = dn_to_bn[d["no"]]

    # Build consolidated price catalog items
    grouped = {}
    for d in sorted(docs, key=lambda x: (x.get("date") or "", x.get("no") or "")):
        if d["kind"] == "receipt":
            continue
        for line in d.get("lines", []):
            canon = canonical_item_key(d["customer"], line["name"])
            key = (d["customer"], canon)
            if key not in grouped:
                grouped[key] = {
                    "customer": d["customer"],
                    "item": canon,
                    "price": None,
                    "years": set(),
                    "history": [],
                }
            g = grouped[key]
            if d.get("year"):
                g["years"].add(d["year"])
            if line.get("unit") is not None:
                g["price"] = line["unit"]  # latest chronologically
            g["history"].append({
                "docId": d["id"],
                "docNo": d["no"],
                "date": d.get("date"),
                "name": line["name"],
                "qty": line.get("qty"),
                "unit": line.get("unit"),
                "amount": line.get("amount"),
            })

    # Assign stable IDs and link back into docs[*].lines[*].itemId
    items = []
    key_to_id = {}
    sorted_keys = sorted(grouped.keys(), key=lambda k: (0 if "มงกุฎสิงห์" in k[0] else 1, k[0], k[1]))
    for idx, key in enumerate(sorted_keys, 1):
        g = grouped[key]
        item_id = f"IT-{idx:03d}"
        key_to_id[key] = item_id
        # Add price change note if price varied over time
        prices_seen = []
        for h in g["history"]:
            if h["unit"] is not None and (not prices_seen or prices_seen[-1] != h["unit"]):
                prices_seen.append(h["unit"])
        note = ""
        if len(prices_seen) > 1:
            note = "ราคาเดิม: " + " → ".join(f"{p:g}" for p in prices_seen) + " บาท"
        items.append({
            "id": item_id,
            "no": idx,
            "customer": g["customer"],
            "item": g["item"],
            "price": g["price"],
            "years": sorted(g["years"]),
            "note": note,
        })

    for d in docs:
        if d["kind"] == "receipt":
            continue
        for line in d.get("lines", []):
            canon = canonical_item_key(d["customer"], line["name"])
            line["itemId"] = key_to_id.get((d["customer"], canon))

    return items, docs


def write_outputs(items, docs):
    os.makedirs(REF_DIR, exist_ok=True)

    # 1. JSON database
    catalog_json_path = os.path.join(REF_DIR, "price-catalog.json")
    payload = {
        "generatedAt": datetime.datetime.now().isoformat(timespec="seconds"),
        "sourceDir": BASE,
        "items": items,
        "docs": docs,
    }
    with open(catalog_json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    # 2. Markdown quick reference for Gemini
    catalog_md_path = os.path.join(REF_DIR, "price-catalog.md")
    lines = [
        "# บัญชีราคาสินค้า หอไตรการพิมพ์",
        "",
        f"อัปเดตล่าสุดจากไฟล์ต้นฉบับทั้งหมดใน `{BASE}`",
        "",
        "## ตารางราคาล่าสุด (แยกตามลูกค้า)",
        "",
    ]
    by_cust = defaultdict(list)
    for it in items:
        by_cust[it["customer"]].append(it)

    for cust, clist in by_cust.items():
        lines.append(f"### {cust}")
        lines.append("")
        lines.append("| # | รายการสินค้า | ราคาล่าสุด (บาท/หน่วย) | ปี พ.ศ. | หมายเหตุ |")
        lines.append("| ---: | :--- | ---: | :--- | :--- |")
        for it in clist:
            p = f"{it['price']:,.2f}" if isinstance(it["price"], (int, float)) else "ไม่ระบุ"
            yrs = ", ".join(str(y) for y in it["years"])
            lines.append(f"| {it['no']} | {it['item']} | {p} | {yrs} | {it.get('note', '')} |")
        lines.append("")

    # Latest document numbers summary
    deliv_nos = sorted(
        [d for d in docs if d["kind"] == "delivery" and d["no"].isdigit()],
        key=lambda x: int(x["no"]),
    )
    bill_nos = sorted(
        [d for d in docs if d["kind"] == "billing" and d["no"].startswith("R")],
        key=lambda x: int(re.sub(r"\D", "", x["no"]) or 0),
    )
    lines.append("## เลขที่เอกสารล่าสุด")
    lines.append("")
    if deliv_nos:
        last_d = deliv_nos[-1]
        lines.append(f"- **ใบส่งของล่าสุด**: เล่มที่ 1 เลขที่ `{last_d['no']}` ({last_d['date']} — {last_d['customer']})")
    if bill_nos:
        last_b = bill_nos[-1]
        lines.append(f"- **ใบวางบิลล่าสุด**: เล่มที่ 1 เลขที่ `{last_b['no']}` ({last_b['date']} — {last_b['customer']})")
    lines.append("")

    with open(catalog_md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    # 3. Standalone Offline HTML app (based on user's exported Claude HTML, with real embedded data + localStorage)
    if os.path.exists(CLAUDE_HTML):
        html_src = open(CLAUDE_HTML, "r", encoding="utf-8").read()
        data_json = json.dumps({"items": items, "docs": docs}, ensure_ascii=False).replace("</", "<\\/")

        # Replace the Claude cloud connect() block with local embedded + localStorage DB adapter
        connect_marker = "  (async function connect() {"
        idx = html_src.find(connect_marker)
        if idx != -1:
            end_idx = html_src.find("})();\n</script>", idx)
            local_adapter = f"""  // Standalone offline data embedded by Gemini from หอไตร folder (persisted in localStorage)
  const SEED_DATA = {data_json};
  const LS_KEY = "hortrai-offline-db-v1";

  function loadLocalDb() {{
    try {{
      const raw = localStorage.getItem(LS_KEY);
      if (raw) {{
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed.items) && Array.isArray(parsed.docs)) return parsed;
      }}
    }} catch (e) {{}}
    return JSON.parse(JSON.stringify(SEED_DATA));
  }}
  let localStore = loadLocalDb();
  const listeners = {{ items: [], docs: [] }};
  function persistAndEmit(col) {{
    try {{ localStorage.setItem(LS_KEY, JSON.stringify(localStore)); }} catch (e) {{}}
    const snap = {{ docs: localStore[col].map((d) => ({{ id: d.id, data: () => ({{ ...d }}) }})) }};
    listeners[col].forEach((fn) => fn(snap));
  }}
  const localDb = {{
    collection(col) {{
      return {{
        onSnapshot(cb) {{
          listeners[col].push(cb);
          persistAndEmit(col);
        }},
        doc(id) {{
          return {{
            async set(data) {{
              const idx = localStore[col].findIndex((x) => x.id === id);
              const next = {{ ...data, id }};
              if (idx >= 0) localStore[col][idx] = next; else localStore[col].push(next);
              persistAndEmit(col);
            }},
            async update(patch) {{
              const idx = localStore[col].findIndex((x) => x.id === id);
              if (idx >= 0) {{ localStore[col][idx] = {{ ...localStore[col][idx], ...patch }}; persistAndEmit(col); }}
            }},
            async delete() {{
              localStore[col] = localStore[col].filter((x) => x.id !== id);
              persistAndEmit(col);
            }},
          }};
        }},
        async add(data) {{
          const id = (col === "items" ? "IT-" : "DOC-") + Date.now();
          localStore[col].push({{ ...data, id }});
          persistAndEmit(col);
          return {{ id }};
        }},
      }};
    }},
  }};

  (function connectOffline() {{
    state.db = localDb;
    state.canWrite = true;
    localDb.collection("items").onSnapshot((snap) => {{
      state.items = snap.docs.map((d) => {{
        const v = d.data() || {{}};
        return {{ ...v, id: d.id, years: Array.isArray(v.years) ? v.years.map(Number) : [] }};
      }});
      refreshOptions();
      state.loaded = true;
      notice("");
      renderAll();
    }});
    localDb.collection("docs").onSnapshot((snap) => {{
      state.docs = snap.docs.map((d) => ({{ ...(d.data() || {{}}), id: d.id }}));
      buildHist();
      refreshDocOptions();
      state.docsLoaded = true;
      renderAll();
    }});
  }})();
"""
            new_html = html_src[:idx] + local_adapter + html_src[end_idx:]
            with open(OFFLINE_HTML, "w", encoding="utf-8") as f:
                f.write(new_html)
            print(f"Wrote offline HTML app: {OFFLINE_HTML} ({len(new_html):,} bytes)")

    print(f"Wrote {catalog_json_path}: {len(items)} items, {len(docs)} docs")
    print(f"Wrote {catalog_md_path}")


if __name__ == "__main__":
    items, docs = scan_all_documents()
    write_outputs(items, docs)

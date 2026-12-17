import base64
import datetime
import html
import os
import subprocess
import zipfile
import xml.etree.ElementTree as ET

BASE = "/Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร"
SCRATCH = "/Users/sorn/.gemini/antigravity/brain/665cc436-360a-4f93-9775-0470402cb1f4/scratch"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

FONT_ANGSA_REG = "/Applications/Microsoft Excel.app/Contents/Resources/DFonts/angsa.ttf"
FONT_ANGSA_BOLD = "/Applications/Microsoft Excel.app/Contents/Resources/DFonts/angsab.ttf"
FONT_CHARMONMAN = "/Users/sorn/Library/Fonts/Charmonman-Regular.ttf"

NS = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def read_xlsx_cells(path):
    with zipfile.ZipFile(path, "r") as z:
        logo_b64 = base64.b64encode(z.read("xl/media/image1.png")).decode("ascii")
        ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        ss = ["".join(t.text or "" for t in si.findall(".//a:t", NS)) for si in ss_root.findall("a:si", NS)]
        ws = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        cells = {}
        for row in ws.findall(".//a:sheetData/a:row", NS):
            for c in row.findall("a:c", NS):
                ref = c.attrib.get("r", "")
                t = c.attrib.get("t", "")
                v = c.find("a:v", NS)
                if v is None:
                    continue
                if t == "s":
                    cells[ref] = ss[int(v.text)]
                else:
                    cells[ref] = v.text
        return cells, logo_b64


def common_css():
    return f"""
@page {{
  size: A4 portrait;
  margin: 16mm 18mm 16mm 18mm;
}}
@font-face {{
  font-family: 'AngsanaNew';
  src: url('file://{FONT_ANGSA_REG}') format('truetype');
  font-weight: normal;
  font-style: normal;
}}
@font-face {{
  font-family: 'AngsanaNew';
  src: url('file://{FONT_ANGSA_BOLD}') format('truetype');
  font-weight: bold;
  font-style: normal;
}}
@font-face {{
  font-family: 'CharmonmanLocal';
  src: url('file://{FONT_CHARMONMAN}') format('truetype');
  font-weight: normal;
  font-style: normal;
}}
* {{
  box-sizing: border-box;
  margin: 0;
  padding: 0;
}}
body {{
  font-family: 'AngsanaNew', sans-serif;
  font-size: 15pt;
  color: #000;
  background: #fff;
  line-height: 1.25;
  -webkit-print-color-adjust: exact;
}}
.header {{
  display: flex;
  align-items: center;
  gap: 18px;
  margin-bottom: 10px;
}}
.header img {{
  width: 112px;
  height: auto;
  margin-left: 16px;
}}
.company-info {{
  font-family: 'CharmonmanLocal', serif;
  padding-top: 4px;
}}
.company-name {{
  font-size: 25pt;
  line-height: 1.3;
  margin-bottom: 2px;
}}
.company-addr {{
  font-size: 13.5pt;
  line-height: 1.55;
}}
.doc-meta {{
  display: grid;
  grid-template-columns: 1fr 1fr 1fr;
  align-items: baseline;
  margin-top: 4px;
  margin-bottom: 22px;
  font-weight: bold;
}}
.doc-meta .left {{
  font-size: 15pt;
}}
.doc-meta .left span.val {{
  margin-left: 44px;
}}
.doc-meta .center {{
  text-align: center;
  font-size: 16.5pt;
}}
.doc-meta .right {{
  text-align: right;
  font-size: 15pt;
  padding-right: 16px;
}}
.doc-meta .right span.val {{
  margin-left: 22px;
}}
.customer-line {{
  display: flex;
  align-items: baseline;
  font-size: 14.5pt;
  margin-bottom: 6px;
  white-space: nowrap;
}}
.customer-line .label {{
  font-weight: bold;
}}
.dots-fill {{
  flex: 1;
  border-bottom: 1px dotted #000;
  margin: 0 4px;
  position: relative;
  top: -3px;
  min-width: 16px;
}}
.dotted-field {{
  display: inline-flex;
  align-items: baseline;
  flex: 1;
}}
.field-val {{
  padding: 0 8px;
}}
.address-line {{
  display: flex;
  align-items: baseline;
  font-size: 14.5pt;
  margin-bottom: 8px;
}}
.address-line .label {{
  font-weight: bold;
}}
table.main {{
  width: 100%;
  border-collapse: collapse;
  border: 2px solid #000;
  table-layout: fixed;
}}
table.main th {{
  border: 1.5px solid #000;
  border-bottom: 1.5px solid #000;
  font-weight: bold;
  font-size: 15pt;
  text-align: center;
  padding: 4px 6px;
  height: 30px;
}}
table.main td {{
  border-left: 1.5px solid #000;
  border-right: 1.5px solid #000;
  border-top: 1px solid #000;
  border-bottom: 1px solid #000;
  font-size: 15pt;
  padding: 2px 8px;
  height: 31px;
  vertical-align: middle;
}}
table.main tr.total-row td {{
  border-top: 2px solid #000;
  border-bottom: 2px solid #000;
  height: 34px;
  font-weight: bold;
}}
table.main tr.total-row td.bahttext {{
  font-weight: normal;
  text-align: center;
  font-size: 15pt;
}}
table.main tr.total-row td.total-label {{
  text-align: center;
  font-weight: bold;
  font-size: 14.5pt;
  white-space: nowrap;
  padding: 2px 4px;
}}
table.main tr.total-row td.total-amt {{
  text-align: right;
  font-weight: bold;
  font-size: 15pt;
  border: 2px solid #000;
}}
.num {{
  text-align: right;
}}
.center {{
  text-align: center;
}}
.bill-summary-row {{
  display: flex;
  justify-content: space-between;
  align-items: baseline;
  margin-top: 10px;
  font-size: 14.5pt;
}}
.signatures {{
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 36px;
  margin-top: 38px;
  font-size: 14.5pt;
}}
.sig-col {{
  text-align: center;
}}
.sig-line {{
  margin-bottom: 8px;
  white-space: nowrap;
}}
.sig-name {{
  margin-bottom: 8px;
}}
.sig-date {{
  white-space: nowrap;
}}
.bold {{
  font-weight: bold;
}}
"""


def render_delivery_html(xlsx_path):
    cells, logo_b64 = read_xlsx_cells(xlsx_path)
    bill_no = cells.get("F8", "").replace("เลขที่", "").strip()
    book_no = cells.get("B8", "1").strip()

    # Extract date dd/mm/yy from A27
    a27 = cells.get("A27", "")
    date_str = a27.replace("วันที่", "").strip()
    dd, mm, yy = date_str.split("/")

    rows_html = []
    for r in range(13, 23):
        qty_raw = cells.get(f"A{r}", "")
        desc = cells.get(f"B{r}", "")
        price_raw = cells.get(f"F{r}", "")
        amt_raw = cells.get(f"G{r}", "0")

        if qty_raw != "":
            qty_fmt = f"{int(round(float(qty_raw))):,}"
            price_fmt = f"{float(price_raw):,.2f}"
            amt_fmt = f"{float(amt_raw):,.2f}"
        else:
            qty_fmt = ""
            price_fmt = ""
            amt_fmt = "-"

        rows_html.append(f"""
        <tr>
          <td class="num">{qty_fmt}</td>
          <td>{html.escape(desc)}</td>
          <td class="num">{price_fmt}</td>
          <td class="num">{amt_fmt}</td>
        </tr>""")

    total_amt = f"{float(cells.get('G23', '0')):,.2f}"
    baht_txt = html.escape(cells.get("A23", ""))

    return f"""<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<style>{common_css()}</style>
</head>
<body>
  <div class="header">
    <img src="data:image/png;base64,{logo_b64}" alt="Logo">
    <div class="company-info">
      <div class="company-name">หอไตรการพิมพ์</div>
      <div class="company-addr">
        21/21 หมู่ 2 ถ.งามวงศ์วาน ต.บางเขน อ.เมือง จ.นนทบุรี 11000<br>
        โทร 085-813-1516, 081-456-4696
      </div>
    </div>
  </div>

  <div class="doc-meta">
    <div class="left">เล่มที่<span class="val">{html.escape(book_no)}</span></div>
    <div class="center">ใบส่งของ</div>
    <div class="right">เลขที่<span class="val">{html.escape(bill_no)}</span></div>
  </div>

  <div class="customer-line">
    <span class="label">นาม</span>
    <span style="padding-left: 4px;">....................................บริษัท มงกุฎสิงห์</span>
    <span class="dots-fill"></span>
    <span class="label" style="margin-left: 4px;">วันที่</span>
    <span>......{dd}....../......{mm}....../......{yy}........</span>
  </div>

  <div class="address-line">
    <span class="label">ที่อยู่</span>
    <span class="dots-fill"></span>
  </div>

  <table class="main">
    <colgroup>
      <col style="width: 14%;">
      <col style="width: 52%;">
      <col style="width: 16%;">
      <col style="width: 18%;">
    </colgroup>
    <thead>
      <tr>
        <th>จำนวน</th>
        <th>รายการ</th>
        <th>หน่วยละ</th>
        <th>จำนวนเงิน</th>
      </tr>
    </thead>
    <tbody>
      {"".join(rows_html)}
      <tr class="total-row">
        <td colspan="2" class="bahttext">{baht_txt}</td>
        <td class="total-label">รวมเงินทั้งสิ้น</td>
        <td class="total-amt">{total_amt}</td>
      </tr>
    </tbody>
  </table>

  <div class="signatures">
    <div class="sig-col">
      <div class="sig-line"><span class="bold">ลงชื่อ</span>......................................................<span class="bold">ผู้ส่งของ</span></div>
      <div class="sig-name">(ชูศรี ฤทธิ์ไตรรัตน์)</div>
      <div class="sig-date"><span class="bold">วันที่</span>&nbsp;&nbsp;{date_str}</div>
    </div>
    <div class="sig-col">
      <div class="sig-line"><span class="bold">ลงชื่อ</span>......................................................<span class="bold">ผู้รับของ</span></div>
      <div class="sig-name">(.......................................................................)</div>
      <div class="sig-date"><span class="bold">วันที่</span>................./.................../...............</div>
    </div>
  </div>
</body>
</html>"""


def render_billing_html(xlsx_path):
    cells, logo_b64 = read_xlsx_cells(xlsx_path)
    bill_no = cells.get("F8", "").replace("เลขที่", "").strip()
    book_no = cells.get("A8", "1").replace("เล่มที่", "").strip()

    a28 = cells.get("A28", "")
    date_full = a28.replace("วันที่", "").strip()  # e.g. 17/12/2569
    dd, mm, yyyy = date_full.split("/")
    yy = yyyy[-2:]

    rows_html = []
    bill_count = 0
    for r in range(13, 23):
        idx = cells.get(f"A{r}", "")
        bk = cells.get(f"B{r}", "")
        no = cells.get(f"C{r}", "")
        dt_serial = cells.get(f"D{r}", "")
        amt_raw = cells.get(f"E{r}", "")

        if idx != "":
            bill_count += 1
            dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(dt_serial))
            dt_str = f"{dt.day}/{dt.month}/{dt.year}"
            amt_fmt = f"{float(amt_raw):,.2f}"
        else:
            dt_str = ""
            amt_fmt = ""

        rows_html.append(f"""
        <tr>
          <td class="center">{idx}</td>
          <td class="num" style="padding-right: 12px;">{bk}</td>
          <td class="num" style="padding-right: 12px;">{no}</td>
          <td class="num" style="padding-right: 12px;">{dt_str}</td>
          <td class="num">{amt_fmt}</td>
        </tr>""")

    total_amt = f"{float(cells.get('F23', '0')):,.2f}"
    baht_txt = html.escape(cells.get("A23", ""))

    return f"""<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<style>{common_css()}</style>
</head>
<body>
  <div class="header">
    <img src="data:image/png;base64,{logo_b64}" alt="Logo">
    <div class="company-info">
      <div class="company-name">หอไตรการพิมพ์</div>
      <div class="company-addr">
        21/21 หมู่ 2 ถ.งามวงศ์วาน ต.บางเขน อ.เมือง จ.นนทบุรี 11000<br>
        โทร 085-813-1516, 081-456-4696
      </div>
    </div>
  </div>

  <div class="doc-meta">
    <div class="left">เล่มที่<span class="val" style="margin-left: 28px;">{html.escape(book_no)}</span></div>
    <div class="center">ใบวางบิล</div>
    <div class="right">เลขที่<span class="val">{html.escape(bill_no)}</span></div>
  </div>

  <div class="customer-line">
    <span class="label">นาม</span>
    <span style="padding-left: 4px;">................บริษัท มงกุฎสิงห์</span>
    <span class="dots-fill"></span>
    <span class="label" style="margin-left: 4px;">วันที่</span>
    <span>......{dd}....../......{mm}....../......{yy}........</span>
  </div>

  <div class="address-line">
    <span class="label">ที่อยู่</span>
    <span class="dots-fill"></span>
  </div>

  <table class="main">
    <colgroup>
      <col style="width: 12%;">
      <col style="width: 14%;">
      <col style="width: 14%;">
      <col style="width: 20%;">
      <col style="width: 40%;">
    </colgroup>
    <thead>
      <tr>
        <th>ลำดับที่</th>
        <th>เล่มที่</th>
        <th>เลขที่</th>
        <th>ลงวันที่</th>
        <th>จำนวนเงิน</th>
      </tr>
    </thead>
    <tbody>
      {"".join(rows_html)}
      <tr class="total-row">
        <td colspan="4" class="bahttext">{baht_txt}</td>
        <td style="padding: 0; border: 2px solid #000;">
          <table style="width: 100%; border-collapse: collapse; table-layout: fixed;">
            <tr>
              <td style="border: none; border-right: 1.5px solid #000; width: 38%; text-align: center; font-weight: bold; padding: 2px 4px; height: 32px;">รวมเงินทั้งสิ้น</td>
              <td style="border: none; width: 62%; text-align: right; font-weight: bold; padding: 2px 8px; height: 32px;">{total_amt}</td>
            </tr>
          </table>
        </td>
      </tr>
    </tbody>
  </table>

  <div class="bill-summary-row">
    <div><span class="bold">รวมบิล</span>............{bill_count}..............<span class="bold">ฉบับ</span></div>
    <div><span class="bold">นัดเก็บเช็ค วันที่</span>................./.................../...............</div>
  </div>

  <div class="signatures" style="margin-top: 32px;">
    <div class="sig-col">
      <div class="sig-line"><span class="bold">ลงชื่อ</span>......................................................<span class="bold">ผู้วางบิล</span></div>
      <div class="sig-name">(ชูศรี ฤทธิ์ไตรรัตน์)</div>
      <div class="sig-date"><span class="bold">วันที่</span>&nbsp;&nbsp;{date_full}</div>
    </div>
    <div class="sig-col">
      <div class="sig-line"><span class="bold">ลงชื่อ</span>......................................................<span class="bold">ผู้รับบิล</span></div>
      <div class="sig-name">(.......................................................................)</div>
      <div class="sig-date"><span class="bold">วันที่</span>................./.................../...............</div>
    </div>
  </div>
</body>
</html>"""


def html_to_pdf(html_str: str, tmp_name: str, pdf_out_path: str):
    html_path = os.path.join(SCRATCH, f"{tmp_name}.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_str)
    cmd = [
        CHROME,
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_out_path}",
        f"file://{html_path}",
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0 or not os.path.exists(pdf_out_path):
        raise RuntimeError(f"Chrome failed: {res.stderr}")
    print(f"Exported PDF: {pdf_out_path} ({os.path.getsize(pdf_out_path):,} bytes)")


def main():
    for bill_no in ["00040", "00041", "00042", "00043", "00044"]:
        xlsx = os.path.join(BASE, "ใบส่งของ 69", f"ใบส่งของ เลขที่{bill_no} มงกุฎสิงห์.xlsx")
        pdf = os.path.join(BASE, "ใบส่งของ 69", f"ใบส่งของ เลขที่{bill_no} มงกุฎสิงห์.pdf")
        html_to_pdf(render_delivery_html(xlsx), f"delivery_{bill_no}", pdf)

    bxlsx = os.path.join(BASE, "ใบวางบิล 69", "ใบวางบิล R00012 มงกุฎสิงห์.xlsx")
    bpdf = os.path.join(BASE, "ใบวางบิล 69", "ใบวางบิล R00012 มงกุฎสิงห์.pdf")
    html_to_pdf(render_billing_html(bxlsx), "billing_R00012", bpdf)


if __name__ == "__main__":
    main()

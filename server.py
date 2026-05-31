#!/usr/bin/env python3
import cgi
import json
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import uuid
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "static"
ASSET_DIR = ROOT / "assets"
UPLOAD_DIR = ROOT / "uploads"
GENERATED_DIR = ROOT / "generated"
TEMPLATE = ROOT / "templates" / "slip_template.docx"

PDFTOTEXT = shutil.which("pdftotext") or "/opt/homebrew/bin/pdftotext"
SOFFICE = shutil.which("soffice") or "/opt/homebrew/bin/soffice"

MONTHS_ID = {
    1: "Januari",
    2: "Februari",
    3: "Maret",
    4: "April",
    5: "Mei",
    6: "Juni",
    7: "Juli",
    8: "Agustus",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Desember",
}


def ensure_dirs():
    for directory in (UPLOAD_DIR, GENERATED_DIR):
        directory.mkdir(parents=True, exist_ok=True)


def rupiah(value):
    return "Rp " + f"{int(round(value)):,}".replace(",", ".")


def parse_date_slash(value):
    return datetime.strptime(value.strip(), "%d/%m/%Y").date()


def parse_date_iso(value):
    return datetime.strptime(value.strip(), "%Y-%m-%d").date()


def display_date(value):
    return f"{value.day} {MONTHS_ID[value.month]} {value.year}"


def salary_title(start, end):
    if start.month == end.month and start.year == end.year:
        return f"Gaji Bulan {MONTHS_ID[start.month]} {start.year}"
    return f"Gaji Periode {display_date(start)} - {display_date(end)}"


def daterange(start, end):
    current = start
    while current <= end:
        yield current
        current += timedelta(days=1)


def get_sundays(start, end):
    return [day for day in daterange(start, end) if day.weekday() == 6]


def safe_filename(value):
    value = re.sub(r"[^A-Za-z0-9._-]+", "_", value.strip())
    return value.strip("._") or "file"


def read_pdf_text(pdf_path):
    if not Path(PDFTOTEXT).exists():
        raise RuntimeError("pdftotext tidak ditemukan di komputer ini.")
    result = subprocess.run(
        [PDFTOTEXT, "-layout", str(pdf_path), "-"],
        check=True,
        capture_output=True,
        text=True,
    )
    return result.stdout


def parse_report_text(text):
    compact = " ".join(text.split())

    period = re.search(
        r"Start Date:\s*(\d{2}/\d{2}/\d{4})\s+End Date:\s*(\d{2}/\d{2}/\d{4})",
        compact,
        re.I,
    )
    if not period:
        raise ValueError("Periode laporan tidak kebaca dari PDF.")

    totals = re.search(
        r"Total Orders:\s*(\d+)\s+Total Order Amount:\s*Rp\s*([\d,.]+)\s+Total KG:\s*([\d.]+)\s*KG\s+Total PCS:\s*(\d+)\s*PCS",
        compact,
        re.I,
    )
    if not totals:
        raise ValueError("Total order/KG/PCS tidak kebaca dari PDF.")

    dates = sorted({parse_date_slash(item) for item in re.findall(r"\b\d{2}/\d{2}/\d{4}\b", text)})
    start = parse_date_slash(period.group(1))
    end = parse_date_slash(period.group(2))
    order_dates = [day for day in dates if start <= day <= end]

    status_counts = {}
    for status in ("Delivered", "Ready To Deliver", "Processing", "Cancelled"):
        count = len(re.findall(re.escape(status), text, re.I))
        if count:
            status_counts[status] = count

    return {
        "startDate": start.isoformat(),
        "endDate": end.isoformat(),
        "periodDisplay": f"{display_date(start)} - {display_date(end)}",
        "totalOrders": int(totals.group(1)),
        "totalOrderAmount": float(totals.group(2).replace(",", "")),
        "totalKg": float(totals.group(3)),
        "totalPcs": int(totals.group(4)),
        "orderDates": [day.isoformat() for day in order_dates],
        "statusCounts": status_counts,
        "rawTextPreview": "\n".join(line for line in text.splitlines() if line.strip())[:1200],
    }


def payroll_payload(data):
    start = parse_date_iso(data["startDate"])
    end = parse_date_iso(data["endDate"])
    period_days = (end - start).days + 1

    kg = float(data.get("totalKg") or 0)
    pcs = int(float(data.get("totalPcs") or 0))
    kg_rate = int(float(data.get("kgRate") or 0))
    pcs_rate = int(float(data.get("pcsRate") or 0))
    meal_rate = int(float(data.get("mealRate") or 0))
    total_orders = int(float(data.get("totalOrders") or 0))

    weekly_off_enabled = bool(data.get("weeklyOffEnabled", True))
    weekly_off_dates = get_sundays(start, end) if weekly_off_enabled else []

    absent_dates = []
    for value in data.get("absentDates", []):
        try:
            parsed = parse_date_iso(value)
        except ValueError:
            continue
        if start <= parsed <= end:
            absent_dates.append(parsed)

    unpaid_dates = {day for day in weekly_off_dates}
    absent_effective = []
    for day in absent_dates:
        if day not in unpaid_dates:
            absent_effective.append(day)
        unpaid_dates.add(day)

    meal_days = max(0, period_days - len(unpaid_dates))
    kg_pay = round(kg * kg_rate)
    pcs_pay = pcs * pcs_rate
    meal_pay = meal_days * meal_rate
    total = kg_pay + pcs_pay + meal_pay

    return {
        "company": data.get("company") or "SULTAN LAUNDRY",
        "employee": data.get("employee") or "Woko",
        "role": data.get("role") or "Karyawan Laundry",
        "source": data.get("source") or "Order Report",
        "salaryTitle": salary_title(start, end),
        "start": start,
        "end": end,
        "periodDisplay": f"{display_date(start)} - {display_date(end)}",
        "periodDays": period_days,
        "totalOrders": total_orders,
        "kg": kg,
        "pcs": pcs,
        "kgRate": kg_rate,
        "pcsRate": pcs_rate,
        "mealRate": meal_rate,
        "weeklyOffEnabled": weekly_off_enabled,
        "weeklyOffDates": weekly_off_dates,
        "absentDates": absent_dates,
        "absentEffective": absent_effective,
        "mealDays": meal_days,
        "kgPay": kg_pay,
        "pcsPay": pcs_pay,
        "mealPay": meal_pay,
        "total": total,
    }


def clear_paragraph(paragraph):
    for run in list(paragraph.runs):
        paragraph._p.remove(run._r)


def set_paragraph_text(
    paragraph,
    text,
    *,
    bold=None,
    size=None,
    color=None,
    align=None,
    before=None,
    after=None,
    line_spacing=None,
):
    clear_paragraph(paragraph)
    lines = text.split("\n")
    run = paragraph.add_run(lines[0])
    if bold is not None:
        run.bold = bold
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = RGBColor(*color)
    for line in lines[1:]:
        run.add_break()
        run.add_text(line)
    if align is not None:
        paragraph.alignment = align
    if before is not None:
        paragraph.paragraph_format.space_before = Pt(before)
    if after is not None:
        paragraph.paragraph_format.space_after = Pt(after)
    if line_spacing is not None:
        paragraph.paragraph_format.line_spacing = line_spacing


def set_cell_text(cell, text, *, bold=False, align=None):
    paragraph = cell.paragraphs[0]
    clear_paragraph(paragraph)
    run = paragraph.add_run(text)
    run.bold = bold
    if align is not None:
        paragraph.alignment = align
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=90, start=120, bottom=90, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_row_height(row, value, rule="atLeast"):
    tr_pr = row._tr.get_or_add_trPr()
    height = tr_pr.find(qn("w:trHeight"))
    if height is None:
        height = OxmlElement("w:trHeight")
        tr_pr.append(height)
    height.set(qn("w:val"), str(value))
    height.set(qn("w:hRule"), rule)


def paragraph_containing(doc, needle):
    for paragraph in doc.paragraphs:
        if needle in paragraph.text:
            return paragraph
    raise ValueError(f"Paragraph not found: {needle}")


def remove_paragraph(paragraph):
    paragraph._element.getparent().remove(paragraph._element)
    paragraph._p = paragraph._element = None


def remove_extra_blank_paragraphs(doc):
    for paragraph in list(doc.paragraphs):
        if paragraph.text.strip():
            continue
        has_picture = any(run._r.xpath(".//pic:pic") for run in paragraph.runs)
        if not has_picture and len(paragraph.runs) <= 1:
            remove_paragraph(paragraph)


def generate_docx(payroll):
    doc = Document(str(TEMPLATE))
    for section in doc.sections:
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.72)
        section.right_margin = Inches(0.72)

    set_paragraph_text(
        paragraph_containing(doc, "SLIP GAJI KARYAWAN"),
        "SLIP GAJI KARYAWAN",
        bold=True,
        size=16,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        before=0,
        after=2,
        line_spacing=1,
    )
    set_paragraph_text(
        paragraph_containing(doc, "SULTAN LAUNDRY"),
        f"{payroll['company']}\n{payroll['salaryTitle']}\nPeriode: {payroll['periodDisplay']}",
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        before=3,
        after=7,
        line_spacing=1.12,
    )
    set_paragraph_text(
        paragraph_containing(doc, "Nama Karyawan"),
        f"Nama Karyawan : {payroll['employee']}\n"
        f"Jabatan : {payroll['role']}\n"
        "Sistem Gaji : Borongan (KG & PCS) + Uang Makan",
        before=5,
        after=5,
        line_spacing=1.12,
    )
    set_paragraph_text(
        paragraph_containing(doc, "RINCIAN"),
        "RINCIAN GAJI",
        bold=True,
        size=12,
        before=7,
        after=2,
    )

    rows = [
        ("Keterangan", "Perhitungan", "Jumlah"),
        ("Upah per KG", f"{payroll['kg']:g} KG x {rupiah(payroll['kgRate'])}", rupiah(payroll["kgPay"])),
        ("Upah per PCS", f"{payroll['pcs']} PCS x {rupiah(payroll['pcsRate'])}", rupiah(payroll["pcsPay"])),
        ("Uang Makan", f"{payroll['mealDays']} hari x {rupiah(payroll['mealRate'])}", rupiah(payroll["mealPay"])),
        ("TOTAL GAJI", "", rupiah(payroll["total"])),
    ]

    table = doc.tables[0]
    for row_idx, values in enumerate(rows):
        set_row_height(table.rows[row_idx], 410)
        for col_idx, value in enumerate(values):
            cell = table.rows[row_idx].cells[col_idx]
            is_header = row_idx == 0
            is_total = row_idx == len(rows) - 1
            set_cell_text(
                cell,
                value,
                bold=is_header or is_total,
                align=WD_ALIGN_PARAGRAPH.RIGHT if col_idx == 2 and not is_header else None,
            )
            set_cell_margins(cell)
            if is_header:
                shade_cell(cell, "E8F1EE")
            elif is_total:
                shade_cell(cell, "DCEBE5")
            else:
                shade_cell(cell, "FFFFFF")

    weekly_note = ""
    if payroll["weeklyOffDates"]:
        weekly_note = (
            f"{len(payroll['weeklyOffDates'])} hari libur Minggu "
            f"({', '.join(display_date(day) for day in payroll['weeklyOffDates'])})"
        )
    absent_note = ""
    if payroll["absentDates"]:
        absent_note = "tidak masuk kerja pada " + ", ".join(display_date(day) for day in payroll["absentDates"])

    deductions = " dan ".join(part for part in (weekly_note, absent_note) if part) or "tanpa potongan hari makan"

    set_paragraph_text(
        paragraph_containing(doc, "Catatan"),
        "Catatan",
        bold=True,
        size=12,
        before=7,
        after=2,
    )
    set_paragraph_text(
        paragraph_containing(doc, "Total cucian"),
        f"Total cucian: {payroll['kg']:g} KG",
        before=0,
        after=0,
    )
    set_paragraph_text(
        paragraph_containing(doc, "Total satuan"),
        f"Total satuan: {payroll['pcs']} PCS",
        before=0,
        after=0,
    )
    set_paragraph_text(
        paragraph_containing(doc, "Uang makan"),
        f"Uang makan dihitung {payroll['mealDays']} hari dari {payroll['periodDays']} hari periode laporan, dikurangi {deductions}.",
        before=0,
        after=3,
    )
    set_paragraph_text(
        paragraph_containing(doc, "Pelunasan"),
        f"Perhitungan gaji berdasarkan {payroll['source']} ({payroll['totalOrders']} order). "
        f"Tarif: {rupiah(payroll['kgRate'])}/KG, {rupiah(payroll['pcsRate'])}/PCS, "
        f"uang makan {rupiah(payroll['mealRate'])}/hari.",
        size=10,
        before=3,
        after=5,
        line_spacing=1.05,
    )
    set_paragraph_text(
        paragraph_containing(doc, "PENGESAHAN"),
        "PENGESAHAN",
        bold=True,
        size=12,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        before=5,
        after=1,
    )

    signature_table = doc.tables[1]
    for row_idx, row in enumerate(signature_table.rows):
        set_row_height(row, 140 if row_idx != 2 else 570)
        for cell in row.cells:
            set_cell_margins(cell, top=30, start=80, bottom=30, end=80)

    remove_extra_blank_paragraphs(doc)

    slug_period = payroll["start"].strftime("%Y%m%d") + "_" + payroll["end"].strftime("%Y%m%d")
    filename = f"slip_gaji_{safe_filename(payroll['employee']).lower()}_{slug_period}_{uuid.uuid4().hex[:8]}.docx"
    out_path = GENERATED_DIR / filename
    doc.core_properties.title = f"Slip Gaji {payroll['employee']} - {payroll['periodDisplay']}"
    doc.core_properties.subject = "Slip gaji otomatis Sultan Laundry"
    doc.save(str(out_path))
    return out_path


def convert_docx_to_pdf(docx_path):
    if not Path(SOFFICE).exists():
        raise RuntimeError("LibreOffice/soffice tidak ditemukan, PDF belum bisa dibuat.")
    subprocess.run(
        [SOFFICE, "--headless", "--convert-to", "pdf", "--outdir", str(GENERATED_DIR), str(docx_path)],
        check=True,
        capture_output=True,
        text=True,
    )
    pdf_path = docx_path.with_suffix(".pdf")
    if not pdf_path.exists():
        raise RuntimeError("Konversi PDF gagal: file hasil tidak ditemukan.")
    return pdf_path


class PayrollHandler(BaseHTTPRequestHandler):
    server_version = "SultanPayroll/1.0"

    def log_message(self, fmt, *args):
        print("%s - - [%s] %s" % (self.address_string(), self.log_date_time_string(), fmt % args))

    def send_json(self, payload, status=200):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_error_json(self, message, status=400):
        self.send_json({"ok": False, "error": message}, status=status)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        if path == "/":
            return self.serve_file(STATIC_DIR / "index.html")
        if path == "/favicon.ico":
            return self.serve_file(ASSET_DIR / "logo.png")
        if path.startswith("/static/"):
            return self.serve_file(STATIC_DIR / path.removeprefix("/static/"))
        if path.startswith("/assets/"):
            return self.serve_file(ASSET_DIR / path.removeprefix("/assets/"))
        if path.startswith("/download/"):
            filename = path.removeprefix("/download/")
            file_path = (GENERATED_DIR / filename).resolve()
            if GENERATED_DIR.resolve() not in file_path.parents:
                return self.send_error_json("Path download tidak valid.", 403)
            return self.serve_file(file_path, download=True)
        return self.send_error_json("Halaman tidak ditemukan.", 404)

    def do_POST(self):
        try:
            if self.path == "/api/parse-report":
                return self.handle_parse_report()
            if self.path == "/api/generate-slip":
                return self.handle_generate_slip()
            return self.send_error_json("Endpoint tidak ditemukan.", 404)
        except Exception as exc:
            return self.send_error_json(str(exc), 500)

    def handle_parse_report(self):
        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": self.headers.get("Content-Type"),
            },
        )
        if "report" not in form:
            return self.send_error_json("File PDF belum dikirim.")
        item = form["report"]
        if not getattr(item, "filename", ""):
            return self.send_error_json("Nama file PDF kosong.")

        report_id = uuid.uuid4().hex
        upload_path = UPLOAD_DIR / f"{report_id}_{safe_filename(item.filename)}"
        with upload_path.open("wb") as file:
            shutil.copyfileobj(item.file, file)

        text = read_pdf_text(upload_path)
        parsed = parse_report_text(text)
        parsed.update(
            {
                "ok": True,
                "reportId": report_id,
                "fileName": item.filename,
                "source": f"Order Report {parsed['periodDisplay']}",
            }
        )
        return self.send_json(parsed)

    def handle_generate_slip(self):
        content_length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(content_length)
        data = json.loads(body.decode("utf-8"))
        payroll = payroll_payload(data)
        docx_path = generate_docx(payroll)

        fmt = (data.get("outputFormat") or "docx").lower()
        if fmt == "pdf":
            output_path = convert_docx_to_pdf(docx_path)
        else:
            output_path = docx_path

        return self.send_json(
            {
                "ok": True,
                "format": fmt,
                "fileName": output_path.name,
                "downloadUrl": f"/download/{output_path.name}",
                "docxDownloadUrl": f"/download/{docx_path.name}",
                "summary": {
                    "mealDays": payroll["mealDays"],
                    "kgPay": payroll["kgPay"],
                    "pcsPay": payroll["pcsPay"],
                    "mealPay": payroll["mealPay"],
                    "total": payroll["total"],
                    "weeklyOffDates": [day.isoformat() for day in payroll["weeklyOffDates"]],
                    "absentDates": [day.isoformat() for day in payroll["absentDates"]],
                },
            }
        )

    def serve_file(self, file_path, download=False):
        file_path = file_path.resolve()
        roots = [STATIC_DIR.resolve(), ASSET_DIR.resolve(), GENERATED_DIR.resolve()]
        if not any(root == file_path or root in file_path.parents for root in roots):
            return self.send_error_json("Path file tidak valid.", 403)
        if not file_path.exists() or not file_path.is_file():
            return self.send_error_json("File tidak ditemukan.", 404)

        mime, _ = mimetypes.guess_type(str(file_path))
        body = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", mime or "application/octet-stream")
        self.send_header("Content-Length", str(len(body)))
        if download:
            self.send_header("Content-Disposition", f'attachment; filename="{file_path.name}"')
        self.end_headers()
        self.wfile.write(body)


def main():
    ensure_dirs()
    host = "127.0.0.1"
    port = int(sys.argv[1] if len(sys.argv) > 1 else os.environ.get("PORT", "8765"))
    server = ThreadingHTTPServer((host, port), PayrollHandler)
    print(f"Sultan Payroll running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()

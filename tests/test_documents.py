import io
import zipfile
from datetime import date
from decimal import Decimal

from openpyxl import Workbook

from autopilot import certificates, invoices
from autopilot.branding import Brand, load_brand
from autopilot.pdfbase import Doc

BRAND = Brand()


def sheet(rows: list[list]) -> io.BytesIO:
    wb = Workbook()
    for r in rows:
        wb.active.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    buf.name = "items.xlsx"
    return buf


HEAD = ["Invoice", "Date", "Customer", "Description", "Qty", "Unit price", "Tax rate"]


def test_totals_round_per_line_and_tax_follows_each_lines_rate():
    # Why: an invoice whose lines don't add up to its total gets rejected by the customer's accounts team.
    f = sheet([HEAD, ["A-1", "2026-11-02", "Cafe", "Design", 3, 33.335, ""], ["A-1", "2026-11-02", "Cafe", "Training", 1, 100, 0]])
    (inv,), problems = invoices.load_invoices(f, BRAND)
    assert not problems
    assert [ln.amount for ln in inv.lines] == [Decimal("100.01"), Decimal("100.00")]  # 3 x 33.335 = 100.005 -> 100.01
    assert inv.tax == Decimal("8.00")  # only the taxable line, at the default 8 %
    assert inv.total == inv.subtotal + inv.tax == Decimal("208.01")


def test_tax_given_as_a_whole_number_means_percent():
    f = sheet([HEAD, ["A-1", "2026-11-02", "Cafe", "Design", 1, 100, 20]])
    (inv,), _ = invoices.load_invoices(f, BRAND)
    assert inv.tax == Decimal("20.00")


def test_an_invoice_with_a_bad_line_is_held_back_whole():
    # Why: sending an invoice with a line silently missing under-bills the customer.
    f = sheet([HEAD, ["A-1", "", "Cafe", "Design", 1, 100, ""], ["A-2", "", "Deli", "Logo", "two", 50, ""], ["A-2", "", "Deli", "Menu", 1, 80, ""]])
    invs, problems = invoices.load_invoices(f, BRAND)
    assert [i.number for i in invs] == ["A-1"]
    assert problems[0].invoice == "A-2" and problems[0].row == 3


def test_one_invoice_number_with_two_customers_is_refused():
    f = sheet([HEAD, ["A-1", "", "Cafe", "Design", 1, 100, ""], ["A-1", "", "Deli", "Logo", 1, 50, ""]])
    invs, problems = invoices.load_invoices(f, BRAND)
    assert invs == [] and "differs" in problems[0].message


def test_due_date_defaults_to_the_payment_terms():
    f = sheet([HEAD, ["A-1", "2026-11-02", "Cafe", "Design", 1, 100, ""]])
    (inv,), _ = invoices.load_invoices(f, BRAND)
    assert inv.due == date(2026, 11, 16)


def test_long_invoices_run_onto_a_second_page():
    rows = [HEAD] + [["A-1", "2026-11-02", "Cafe", f"Item {i}", 1, 10, ""] for i in range(30)]
    (inv,), _ = invoices.load_invoices(sheet(rows), BRAND)
    pdf = invoices.render_invoice(inv, BRAND)
    assert pdf.startswith(b"%PDF") and b"/Count 2" in pdf


def test_the_zip_holds_every_invoice_and_a_register():
    f = sheet([HEAD, ["A-1", "", "Cafe", "Design", 1, 100, ""], ["A-2", "", "Deli", "Logo", 1, 50, ""]])
    invs, _ = invoices.load_invoices(f, BRAND)
    z = zipfile.ZipFile(io.BytesIO(invoices.batch_zip(invs, BRAND)))
    assert sorted(z.namelist()) == ["A-1_Cafe.pdf", "A-2_Deli.pdf", "invoice_register.csv"]


PEOPLE = "Full name,Course,Completed on,Hours\nJosé García,Brewing 1,2026-11-21,16\nŁukasz Nowak,Brewing 1,2026-11-21,16\nJosé García,Brewing 1,2026-11-21,16\n,Brewing 1,2026-11-21,16\n"


def people():
    f = io.BytesIO(PEOPLE.encode())
    f.name = "people.csv"
    return f


def test_duplicates_and_blank_names_are_skipped_and_serials_stay_sequential():
    certs, problems = certificates.load_people(people())
    assert [c.serial for c in certs] == ["CERT-2026-0001", "CERT-2026-0002"]
    assert len(problems) == 2


def test_verification_code_changes_if_a_certificate_is_edited():
    # Why: the code is how an employer checks a certificate wasn't doctored.
    (c, _), _ = certificates.load_people(people())
    code = certificates.verification_code(c, "secret")
    c.name = "Someone Else"
    assert certificates.verification_code(c, "secret") != code


def test_names_outside_latin1_do_not_break_the_batch():
    # Why: one "Ł" must not stop 200 certificates from printing.
    doc = Doc(BRAND)
    assert doc.t("Łukasz – Zoë") == "Lukasz - Zoë"
    certs, _ = certificates.load_people(people())
    pdf = certificates.render_all(certs, BRAND)
    assert b"/Count 2" in pdf


def test_brand_file_typos_are_reported(tmp_path):
    p = tmp_path / "brand.toml"
    p.write_text('company_nmae = "Oops"\n', encoding="utf-8")
    try:
        load_brand(p)
    except ValueError as e:
        assert "company_nmae" in str(e)
    else:
        raise AssertionError("a typo in brand.toml must not be ignored")


def test_csv_lists_keep_formula_looking_names_as_text():
    # Why: the register is opened in Excel by the accounts team; a customer "name" like =HYPERLINK(...)
    # or +cmd|... must show as text there, not run.
    f = io.BytesIO(b"Invoice,Date,Customer,Description,Qty,Unit price,Tax rate\nA-1,,=1+2,Design,1,100,\nA-2,,@SUM(1),Logo,1,50,\n")
    f.name = "items.csv"
    invs, _ = invoices.load_invoices(f, BRAND)
    z = zipfile.ZipFile(io.BytesIO(invoices.batch_zip(invs, BRAND)))
    text = z.read("invoice_register.csv").decode()
    assert "'=1+2" in text and "'@SUM(1)" in text
    assert "\n=1+2" not in text and ",=1+2" not in text

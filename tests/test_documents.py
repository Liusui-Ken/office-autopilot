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


def csv_file(text: str) -> io.BytesIO:
    buf = io.BytesIO(text.encode())
    buf.name = "items.csv"
    return buf


def test_prices_written_the_european_way_are_billed_correctly():
    # Why: "1.234,50" read as 1.2345 bills a customer 1.23 instead of 1,234.50, and "12,5"
    # read as 125 bills ten times too much. Either one goes out on a real invoice.
    f = csv_file("Invoice;Date;Customer;Description;Qty;Unit price;Tax rate\nA-1;2026-11-02;Cafe;Design;1;1.234,50;0\nA-1;2026-11-02;Cafe;Hours;2;12,5;0")
    (inv,), problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert not problems
    assert [ln.unit_price for ln in inv.lines] == [Decimal("1234.50"), Decimal("12.5")]
    assert inv.total == Decimal("1259.50")


def test_a_discount_in_brackets_is_subtracted():
    # Why: accounting exports write credits as (50.00); adding it instead charges the customer 100 extra.
    f = sheet([HEAD, ["A-1", "2026-11-02", "Cafe", "Design", 1, 100, 0], ["A-1", "2026-11-02", "Cafe", "Discount", 1, "(50.00)", 0]])
    (inv,), _ = invoices.load_invoices(f, BRAND)
    assert inv.total == Decimal("50.00")


def test_day_first_dates_are_read_and_unreadable_dates_hold_the_invoice():
    # Why: an invoice dated "today" instead of 13 July looks overdue or not yet due, and the
    # customer's accounts team rejects it. A date nobody can read must not be replaced quietly.
    f = sheet([HEAD, ["A-1", "13/07/2026", "Cafe", "Design", 1, 100, 0], ["A-2", "next tuesday", "Deli", "Logo", 1, 50, 0]])
    invs, problems = invoices.load_invoices(f, BRAND, today=date(2026, 12, 1))
    assert [(i.number, i.issued) for i in invs] == [("A-1", date(2026, 7, 13))]
    assert problems[0].invoice == "A-2" and "date" in problems[0].message


def test_a_title_line_above_the_headers_is_skipped():
    f = sheet([["November invoices"], HEAD, ["A-1", "2026-11-02", "Cafe", "Design", 1, 100, 0]])
    (inv,), problems = invoices.load_invoices(f, BRAND)
    assert not problems and inv.total == Decimal("100.00")


def test_certificate_dates_are_read_day_first_and_unreadable_ones_are_not_replaced():
    # Why: a certificate dated the day it was printed, instead of the day the course ended,
    # is a wrong official document; it must be either right or held back.
    f = csv_file("Name,Course,Completed on\nAna Silva,First Aid,21/11/2026\nBo Lee,First Aid,sometime in november")
    people, problems = certificates.load_people(f, "people.csv", default_date=date(2026, 12, 1))
    assert [(p.name, p.on) for p in people] == [("Ana Silva", date(2026, 11, 21))]
    assert any("Bo Lee" in p and "date" in p for p in problems)

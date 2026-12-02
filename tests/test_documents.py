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


def test_lines_that_disagree_on_an_invoices_date_or_email_hold_it_back():
    # Why: the first line's date and email would be used without a word, so the invoice could be
    # dated wrong or sent to the wrong address. When lines disagree, a person has to decide.
    f = sheet([
        HEAD + ["Email"],
        ["A-1", "2026-11-02", "Cafe", "Design", 1, 100, "", "a@cafe.example"],
        ["A-1", "2026-11-09", "Cafe", "Logo", 1, 50, "", "a@cafe.example"],
        ["A-2", "2026-11-02", "Deli", "Design", 1, 100, "", "x@deli.example"],
        ["A-2", "2026-11-02", "Deli", "Logo", 1, 50, "", "y@deli.example"],
        ["A-3", "2026-11-02", "Bar", "Design", 1, 100, "", "b@bar.example"],
        ["A-3", "", "", "Logo", 1, 50, "", ""],
    ])
    invs, problems = invoices.load_invoices(f, BRAND)
    assert [i.number for i in invs] == ["A-3"]  # blanks on later lines are fine
    text = " ".join(p.message for p in problems).lower()
    assert "date" in text and "email" in text


def test_unit_prices_are_shown_with_every_decimal_they_have():
    # Why: the customer checks Qty x Unit price against the amount. A price of 3.333 printed as 3.33
    # makes 3 x 3.33 = 9.99 look like a billing error next to an amount of 10.00.
    from autopilot.pdfbase import unit_money
    assert unit_money(BRAND, Decimal("3.333")).endswith("3.333")
    assert unit_money(BRAND, Decimal("12.5")).endswith("12.50")
    assert unit_money(BRAND, Decimal("1200")).endswith("1,200.00")


def test_tax_written_as_exempt_or_none_is_zero_and_unknown_words_hold_the_invoice():
    # Why: a customer marked "exempt" must not be charged the default 8 %; and a word we don't
    # understand in the tax column must not silently turn into the default rate either.
    f = csv_file("Invoice,Date,Customer,Description,Qty,Unit price,Tax rate\n"
                 "B-1,2026-11-02,Cafe,Design,1,100,exempt\nB-2,2026-11-02,Deli,Design,1,100,none\n"
                 "B-3,2026-11-02,Bar,Design,1,100,N/A\nB-4,2026-11-02,Inn,Design,1,100,reduced\n")
    invs, problems = invoices.load_invoices(f, BRAND)
    assert {i.number: i.total for i in invs} == {"B-1": Decimal("100.00"), "B-2": Decimal("100.00"), "B-3": Decimal("100.00")}
    assert [p.invoice for p in problems] == ["B-4"]


def test_an_invoice_with_a_negative_total_is_held_back():
    # Why: an "invoice" for -54.00 is really a credit note; sent as an invoice it confuses the
    # customer's accounts team. Return lines inside a positive invoice are fine.
    f = csv_file("Invoice,Date,Customer,Description,Qty,Unit price,Tax rate\n"
                 "A-1,2026-11-02,Cafe,Design,1,100,\nA-1,2026-11-02,Cafe,Returned mug,-1,20,\n"
                 "A-3,2026-11-02,Bar,Refund,-1,50,\n")
    invs, problems = invoices.load_invoices(f, BRAND)
    assert [i.number for i in invs] == ["A-1"]
    assert [p.invoice for p in problems] == ["A-3"] and "credit note" in problems[0].message.lower()


def test_an_empty_list_gives_a_clear_message_not_a_crash():
    # Why: uploading an empty sheet by mistake should say so, not show a Python error.
    for load in (lambda f: invoices.load_invoices(f, BRAND), certificates.load_people):
        try:
            load(csv_file(""))
        except ValueError as e:
            assert "empty" in str(e).lower()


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


def test_two_different_people_with_the_same_name_both_get_a_certificate():
    # Why: two students called "Daniel Kim" in one course are common in a big class; silently skipping
    # the second leaves a real person without a certificate. Different emails tell them apart, and the
    # list says so, in case it is one person with a typo.
    f = io.BytesIO("Name,Email,Course\nDaniel Kim,dk1@example.com,Brewing 1\nDaniel Kim,dk2@example.com,Brewing 1\nDaniel Kim,DK1@example.com,Brewing 1\n".encode())
    f.name = "people.csv"
    certs, problems = certificates.load_people(f)
    assert [c.email for c in certs] == ["dk1@example.com", "dk2@example.com"]
    assert any("different email" in p for p in problems)
    assert any("listed twice" in p for p in problems)


def test_verification_code_changes_if_a_certificate_is_edited():
    # Why: the code is how an employer checks a certificate wasn't doctored.
    (c, _), _ = certificates.load_people(people())
    code = certificates.verification_code(c, "secret")
    c.name = "Someone Else"
    assert certificates.verification_code(c, "secret") != code


def test_a_verification_code_cannot_be_made_without_the_private_key():
    # Why: if the code only depends on what is printed on the certificate, anyone can edit a certificate
    # and compute a matching code, so the check proves nothing. Without a key we print no code at all.
    (c, _), _ = certificates.load_people(people())
    assert certificates.verification_code(c, "key-one") != certificates.verification_code(c, "key-two")
    try:
        certificates.verification_code(c, "")
        raise AssertionError("a code was made without a key")
    except ValueError:
        pass
    assert "Verification" not in certificates.certificate_list([c], "").columns
    assert "Verification" in certificates.certificate_list([c], "key-one").columns


def test_csv_lists_open_in_excel_with_accents_intact():
    # Why: Excel reads a CSV without a byte-order mark as the local code page, so "Zoë" or "Łukasz"
    # in the certificate list or invoice register turns into gibberish for the person who opens it.
    (c, _), _ = certificates.load_people(people())
    z = zipfile.ZipFile(io.BytesIO(certificates.batch_zip([c], BRAND, "key")))
    assert z.read("certificate_list.csv").startswith(b"\xef\xbb\xbf")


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


# ---- found by an independent review (2026-12-01); each one printed a wrong invoice with no warning


def csv_items(text: str) -> io.BytesIO:
    buf = io.BytesIO(text.strip().encode())
    buf.name = "items.csv"
    return buf


def test_hours_written_as_a_clock_are_hours_not_a_number():
    # Why: "1:30" was read as 130 hours, billing $10,400 instead of $120.
    f = csv_items("Invoice,Customer,Description,Hours,Rate\nINV-701,Acme,Consulting,1:30,80")
    (inv,), problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert inv.subtotal == Decimal("120.00") and not problems
    wb = Workbook()
    wb.active.append(["Invoice", "Customer", "Description", "Hours", "Rate"])
    from datetime import time

    wb.active.append(["INV-702", "Acme", "Support", time(0, 45), 80])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    (inv,), _ = invoices.load_invoices(buf, BRAND, "items.xlsx")
    assert inv.subtotal == Decimal("60.00")  # 0.75 h, not 45 h


def test_european_prices_keep_their_size():
    # Why: "1.299 €" was billed as 1.30 and "0,125 €" as 125, a thousand times off either way.
    f = csv_items("Invoice;Customer;Description;Qty;Unit price\nINV-400;Acme;Laptop;1;1.299 €\nINV-401;Beta;Screws;1000;0,125 €")
    invs, problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert {i.number: i.subtotal for i in invs} == {"INV-400": Decimal("1299.00"), "INV-401": Decimal("125.00")}
    assert not problems


def test_a_price_that_reads_two_ways_holds_the_invoice():
    # "1,299" alone could be 1299 or 1.299; guessing either way risks a wrong bill.
    f = csv_items('Invoice,Customer,Description,Qty,Unit price\nINV-1,Acme,A,1,"1,299"')
    invs, problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert invs == []
    assert "thousands or decimals" in problems[0].message


def test_a_line_number_column_is_not_taken_as_the_invoice_number():
    # Why: with a "No." column every line became its own invoice, numbered 1, 2, 3.
    f = csv_items("No.,Invoice,Customer,Description,Qty,Unit price\n1,INV-100,Acme,Design,10,50\n2,INV-100,Acme,Hosting,1,20\n3,INV-101,Beta,Design,5,50")
    invs, _ = invoices.load_invoices(f, BRAND, "items.csv")
    assert {i.number: i.subtotal for i in invs} == {"INV-100": Decimal("520.00"), "INV-101": Decimal("250.00")}


def test_lines_without_a_number_hold_back_the_invoice_above_them():
    # Why: with the number only on the first line, INV-200 was printed with one line of three.
    f = csv_items("Invoice,Customer,Description,Qty,Unit price\nINV-200,Acme,Design,10,50\n,,Hosting,12,20\n,,Domain,1,15")
    invs, problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert invs == []
    assert all(p.invoice == "INV-200" for p in problems)


def test_tax_written_with_a_percent_sign_is_that_percent_and_absurd_rates_are_refused():
    # Why: "1%" was charged as 100 % tax and "0.5%" as 50 %; "150" went through as 150 %.
    f = csv_items("Invoice,Customer,Description,Qty,Unit price,Tax\nINV-300,Acme,A,1,100,1%\nINV-301,Beta,B,1,100,0.5%\nINV-302,Gamma,C,1,1000,150")
    invs, problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert {i.number: i.tax for i in invs} == {"INV-300": Decimal("1.00"), "INV-301": Decimal("0.50")}
    assert [p.invoice for p in problems] == ["INV-302"]


# ---- Letters the PDF can't show (independent review, 2026-12-01)


def tiny_font(path, chars: str):
    """A real TrueType font that has only `chars`, to stand in for a customer's own font."""
    chars = "".join(dict.fromkeys(chars))
    from fontTools.fontBuilder import FontBuilder
    from fontTools.pens.ttGlyphPen import TTGlyphPen

    names = [".notdef"] + [f"u{ord(c):04X}" for c in chars]
    pen = TTGlyphPen(None)
    pen.moveTo((0, 0))
    pen.lineTo((0, 500))
    pen.lineTo((400, 500))
    pen.closePath()
    fb = FontBuilder(1000, isTTF=True)
    fb.setupGlyphOrder(names)
    fb.setupCharacterMap({ord(c): f"u{ord(c):04X}" for c in chars})
    fb.setupGlyf({n: pen.glyph() for n in names})
    fb.setupHorizontalMetrics({n: (500, 0) for n in names})
    fb.setupHorizontalHeader(ascent=800, descent=-200)
    fb.setupNameTable({"familyName": "Tiny", "styleName": "Regular"})
    fb.setupOS2()
    fb.setupPost()
    fb.save(str(path))
    return path


def test_names_the_pdf_cannot_show_are_held_back_not_printed_as_question_marks():
    # Why: a certificate that says "???" instead of the person's name is worse than none; the
    # organiser must hear which people need another font before handing anything out.
    f = csv_file("Name,Course\nJosé Núñez,First Aid\n王小明,First Aid\nИван Петров,First Aid\nΕλένη,First Aid\nأحمد,First Aid\nŁukasz,First Aid")
    people, problems = certificates.load_people(f, "people.csv", brand=BRAND)
    assert [p.name for p in people] == ["José Núñez", "Łukasz"]
    for who in ("王小明", "Иван Петров", "Ελένη", "أحمد"):
        assert any(who in p and "font" in p for p in problems), who
    assert any("أحمد" in p and "right-to-left" in p for p in problems)


def test_a_brand_font_that_has_the_letters_lets_them_print(tmp_path):
    import string

    font = tiny_font(tmp_path / "brand.ttf", string.printable.strip() + " ИванПетров")
    brand = Brand(font=font)
    f = csv_file("Name,Course\nИван Петров,First Aid\n王小明,First Aid")
    people, problems = certificates.load_people(f, "people.csv", brand=brand)
    assert [p.name for p in people] == ["Иван Петров"]
    assert any("王小明" in p for p in problems)  # this font has no Chinese
    assert b"/Count 1" in certificates.render_all(people, brand)


def test_an_invoice_with_text_the_pdf_cannot_show_is_held_back():
    # Why: an invoice addressed to "????" can't be sent; the rest of the batch still goes out.
    f = csv_items("Invoice,Customer,Description,Qty,Price\nINV-801,台北咖啡,Beans,1,10\nINV-802,Acme,Ремонт,1,10\nINV-803,Café Müller,Beans,1,10")
    invs, problems = invoices.load_invoices(f, BRAND, "items.csv")
    assert [i.number for i in invs] == ["INV-803"]
    assert {p.invoice for p in problems} == {"INV-801", "INV-802"}
    assert all("font" in p.message for p in problems)


def test_first_and_last_name_in_two_columns_both_go_on_the_certificate():
    # Why: sign-up forms often split the name; a certificate for "Ana" instead of "Ana Silva" is unusable.
    for head in ("Name,Surname", "First name,Last name", "Given name,Family name"):
        f = csv_file(f"{head},Course\nAna,Silva,First Aid\nBo,,First Aid")
        people, problems = certificates.load_people(f, "people.csv")
        assert [p.name for p in people] == ["Ana Silva", "Bo"], head
    # A full-name column already has everything; a surname column next to it is not added twice.
    f = csv_file("Full name,Surname,Course\nAna Silva,Silva,First Aid")
    assert [p.name for p in certificates.load_people(f, "people.csv")[0]] == ["Ana Silva"]


def test_a_completion_date_with_a_time_is_read():
    f = csv_file("Name,Course,Completed on\nAna Silva,First Aid,13.07.2026 14:30\nBo Lee,First Aid,2026-07-14 09:00:00")
    people, problems = certificates.load_people(f, "people.csv")
    assert [p.on for p in people] == [date(2026, 7, 13), date(2026, 7, 14)] and not problems

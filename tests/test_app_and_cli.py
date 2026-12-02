from pathlib import Path

from streamlit.testing.v1 import AppTest

from autopilot.cli import main

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples" / "input"


def test_cli_exit_codes_tell_a_scheduler_what_happened(tmp_path):
    # Why: when this runs unattended, the exit code is the only signal that something needs a person.
    clean = tmp_path / "clean.csv"
    clean.write_text("Date,Product,Qty,Price\n2026-07-01,Mug,1,5\n", encoding="utf-8")
    assert main(["report", str(clean), "-o", str(tmp_path / "c.xlsx")]) == 0
    # The sample sales files have two unreadable rows: the report is made, but someone should look.
    assert main(["report", str(SAMPLES / "sales" / "*"), "-o", str(tmp_path / "r.xlsx")]) == 1
    assert (tmp_path / "r.xlsx").stat().st_size > 5000
    # The sample invoice sheet has one invoice with a typo: done, but flagged.
    assert main(["invoices", str(SAMPLES / "invoice_items.xlsx"), "-o", str(tmp_path / "inv"), "--brand", str(SAMPLES / "brand.toml")]) == 1
    assert len(list((tmp_path / "inv").glob("*.pdf"))) == 7
    assert main(["report", str(tmp_path / "nothing*.csv")]) == 2


def page(name: str) -> AppTest:
    at = AppTest.from_file(str(ROOT / "app_pages" / f"{name}.py"), default_timeout=60)
    return at.run()


def test_report_page_works_with_the_sample_files():
    at = page("report")
    assert not at.exception
    assert at.metric[0].label == "Revenue" and at.metric[3].value == "8"


def test_invoice_page_warns_about_the_held_back_invoice():
    at = page("invoices")
    assert not at.exception
    assert any("INV-2026-106" in w.value for w in at.warning)


def test_certificate_page_lists_everyone_once():
    at = page("certificates")
    assert not at.exception
    assert at.metric[0].value == "13"


def test_cli_certificates_come_with_a_list_and_no_fakeable_codes(tmp_path, monkeypatch, capsys):
    # Why: the person who runs the batch needs the list (who got which number) to send and file them;
    # and without a private key a "verification code" could be faked, so none is printed and they are told.
    monkeypatch.delenv("AUTOPILOT_CERT_SECRET", raising=False)
    assert main(["certificates", str(SAMPLES / "attendees.csv"), "-o", str(tmp_path / "c")]) in (0, 1)
    listing = (tmp_path / "c" / "certificate_list.csv").read_text(encoding="utf-8-sig")
    assert "Verification" not in listing.splitlines()[0]
    assert "no verification code" in capsys.readouterr().err.lower()

    monkeypatch.setenv("AUTOPILOT_CERT_SECRET", "a-private-key")
    main(["certificates", str(SAMPLES / "attendees.csv"), "-o", str(tmp_path / "k")])
    assert "Verification" in (tmp_path / "k" / "certificate_list.csv").read_text(encoding="utf-8-sig").splitlines()[0]


def test_a_crash_has_its_own_exit_code(tmp_path, monkeypatch, capsys):
    # Why: "done, but some rows were left out" (1) and "the program broke" (3) need different responses.
    from autopilot import report

    def boom(*a, **k):
        raise RuntimeError("disk on fire")

    monkeypatch.setattr(report, "build_report", boom)
    clean = tmp_path / "clean.csv"
    clean.write_text("Date,Product,Qty,Price\n2026-07-01,Mug,1,5\n", encoding="utf-8")
    assert main(["report", str(clean), "-o", str(tmp_path / "c.xlsx")]) == 3
    assert "disk on fire" in capsys.readouterr().err


def test_two_uploads_with_the_same_name_do_not_break_the_report_page(monkeypatch):
    # Why: "sales.csv" from two branch folders is an everyday upload; the page used to crash.
    import ui

    south = (SAMPLES / "sales" / "south_branch_q3.csv").read_bytes()
    monkeypatch.setattr(ui, "choose_files", lambda *a, **k: [("sales.csv", south), ("sales.csv", b"Date,Product,Qty,Price\n2026-07-01,Mug,1,5\n")])
    at = page("report")
    assert not at.exception
    assert at.metric[1].value != "0"

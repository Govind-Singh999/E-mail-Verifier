import csv
import importlib
from types import SimpleNamespace
from unittest.mock import Mock, patch

import dns.resolver
import openpyxl
import pytest
import tkinter

with patch.object(tkinter, "Tk", side_effect=AssertionError("GUI opened on import")):
    import email_verifier_with_progress as app


def test_import_is_headless():
    with patch.object(tkinter, "Tk", side_effect=AssertionError("GUI opened on import")):
        importlib.reload(app)
    assert app.root is None


def test_gui_main_launches_only_when_called():
    with patch.object(app.tk, "Tk") as factory, patch.object(app.tk, "Label"), patch.object(app.tk, "Button"):
        app.main()
        factory.assert_called_once_with()
        factory.return_value.mainloop.assert_called_once_with()
    app.root = None
    app.status_label = None


@pytest.mark.parametrize("email,expected", [("person@example.invalid", True), ("bad address", False), ("missing@domain", False)])
def test_syntax(email, expected):
    assert app.is_valid_syntax(email) is expected


def test_mx_found_and_missing():
    with patch.object(app.dns.resolver, "resolve", return_value=[object()]) as resolver:
        assert app.has_mx_record("example.invalid")
        resolver.assert_called_once_with("example.invalid", "MX")
    with patch.object(app.dns.resolver, "resolve", side_effect=dns.resolver.NXDOMAIN):
        assert not app.has_mx_record("example.invalid")


@pytest.mark.parametrize("code,expected", [(250, True), (251, True), (550, False)])
def test_smtp_response(code, expected):
    with patch.object(app.dns.resolver, "resolve", return_value=[SimpleNamespace(exchange="mx.example.invalid")]), patch.object(app.smtplib, "SMTP") as smtp:
        server = smtp.return_value
        server.rcpt.return_value = (code, b"synthetic")
        assert app.smtp_check("person@example.invalid") is expected
        server.connect.assert_called_once_with("mx.example.invalid")
        server.rcpt.assert_called_once_with("person@example.invalid")
        server.quit.assert_called_once_with()


def test_csv_and_txt(tmp_path):
    path = tmp_path / "input.csv"
    path.write_text(" person@example.invalid ,ignored\n\n", encoding="utf-8")
    assert app.read_emails(str(path)) == ["person@example.invalid"]
    path = tmp_path / "input.txt"
    path.write_text("\n person@example.invalid \n", encoding="utf-8")
    assert app.read_emails(str(path)) == ["person@example.invalid"]


def test_xlsx(tmp_path):
    path = tmp_path / "input.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append([" person@example.invalid ", "ignored"])
    wb.active.append([None])
    wb.save(path)
    wb.close()
    assert app.read_emails(str(path)) == ["person@example.invalid"]


def test_verify_and_save(tmp_path):
    source = tmp_path / "input.txt"
    source.write_text("bad\na@nomx.invalid\nb@example.invalid\nc@example.invalid\n", encoding="utf-8")
    with patch.object(app, "root", Mock()), patch.object(app, "has_mx_record", side_effect=[False, True, True]), patch.object(app, "smtp_check", side_effect=[False, True]) as smtp:
        label = Mock()
        results = app.verify_emails(str(source), label)
        assert label.config.call_count == 4
        assert smtp.call_count == 2
    assert results == [("bad", "Invalid Format"), ("a@nomx.invalid", "No MX Record"), ("b@example.invalid", "SMTP Failed"), ("c@example.invalid", "Valid")]
    out = tmp_path / "results.csv"
    app.save_results(results, str(out))
    with out.open(newline="", encoding="utf-8") as f:
        assert list(csv.reader(f)) == [["Email", "Status"], *[list(row) for row in results]]

import logging

from office_organizer import diag


def test_describe_path_hides_the_name():
    assert diag.describe_path(r"C:\Users\Dana\Documents\secret plan.docx") == "<local .docx file>"
    assert diag.describe_path(r"\\server\share\a.PPTX") == "<network .pptx file>"


def test_redact_masks_user_profile(monkeypatch, tmp_path):
    monkeypatch.setenv("USERPROFILE", r"C:\Users\Dana")
    assert diag.redact(r"opened c:\users\dana\Desktop\x") == r"opened %USERPROFILE%\Desktop\x"


def test_tail_starts_on_a_line_boundary(tmp_path):
    f = tmp_path / "x.log"
    f.write_bytes(b"aaaa\nbbbb\ncccc\n")
    assert diag.tail(f, 8) == "cccc\n"
    assert diag.tail(f, 1000) == "aaaa\nbbbb\ncccc\n"
    assert diag.tail(tmp_path / "missing.log", 10) == ""


def test_report_has_environment_and_is_capped(monkeypatch, tmp_path):
    monkeypatch.setattr(diag, "logs_dir", lambda: tmp_path)
    (tmp_path / diag.LOG_NAME).write_text("line of log\n" * 5000, encoding="utf-8")
    full = diag.build_report()
    capped = diag.build_report(10_000)
    assert "Office Organizer" in full and "WebView2 runtime" in full and "Word COM" in full
    assert len(capped) <= 10_000 and "== Activity log ==" in capped
    assert capped.rstrip().endswith("line of log")


def test_setup_writes_a_log_file(monkeypatch, tmp_path):
    monkeypatch.setattr(diag, "logs_dir", lambda: tmp_path)
    root = logging.getLogger()
    before = list(root.handlers)
    try:
        diag.setup()
        logging.getLogger("t").info("hello from test")
        for h in root.handlers:
            h.flush()
        assert "hello from test" in (tmp_path / diag.LOG_NAME).read_text(encoding="utf-8")
    finally:
        for h in list(root.handlers):
            if h not in before:
                root.removeHandler(h); h.close()

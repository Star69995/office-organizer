import pytest
import pywintypes

from office_organizer import com_session, diag
from office_organizer.word_session import WordSession


def _raise_unavailable(_prog_id):
    raise pywintypes.com_error(-2147221021, "Operation unavailable", None, None)


@pytest.fixture
def session():
    s = WordSession()
    yield s
    s.close()


def test_not_running_says_not_open(monkeypatch, session):
    monkeypatch.setattr(com_session.win32com.client, "GetActiveObject", _raise_unavailable)
    monkeypatch.setattr(diag, "process_running", lambda exe: False)
    with pytest.raises(com_session.UserError, match="לא פתוח"):
        session._running_app()


def test_running_but_unreachable_points_at_permissions(monkeypatch, session):
    monkeypatch.setattr(com_session.win32com.client, "GetActiveObject", _raise_unavailable)
    monkeypatch.setattr(diag, "process_running", lambda exe: True)
    with pytest.raises(com_session.UserError, match="הרשאות"):
        session._running_app()


def test_protected_view_is_explained(session):
    class App:
        class ProtectedViewWindows:
            Count = 1
    assert "תצוגה מוגנת" in str(session._no_document(App, "אין מסמך"))


def test_no_document_default_message(session):
    class App:
        class ProtectedViewWindows:
            Count = 0
    assert str(session._no_document(App, "אין מסמך")) == "אין מסמך"

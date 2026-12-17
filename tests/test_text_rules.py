from office_organizer.text_rules import arrange_punctuation, remove_dates, remove_dates_generic

LRM = "\u200e"


def test_remove_dates_whatsapp_brackets():
    assert remove_dates("[10/19/26, 5:00:03 PM] שלום") == "שלום"
    assert remove_dates(f"{LRM}[19.10.2026, 17:00:03] שלום") == "שלום"
    assert remove_dates("[17:00, 19.10.2026] שלום") == "שלום"
    assert remove_dates("[17:00, 19/10/2026] שלום") == "שלום"


def test_remove_dates_dash_format():
    assert remove_dates("19.10.2026, 17:00 - דני: היי") == "דני: היי"


def test_remove_dates_leaves_other_text():
    assert remove_dates("אין כאן תאריך") == "אין כאן תאריך"
    assert remove_dates("") == ""


def test_remove_dates_generic():
    assert remove_dates_generic("[19.10.2026, 17:00] שלום") == "שלום"
    assert remove_dates_generic("17:00, 19-10-2026 - שלום") == "שלום"
    assert remove_dates_generic("2026/10/19, 5:00 PM - hi") == "hi"
    assert remove_dates_generic("שלום") == "שלום"


def test_arrange_punctuation():
    assert arrange_punctuation("שלום ,עולם") == "שלום, עולם"
    assert arrange_punctuation("שלום,עולם") == "שלום, עולם"
    assert arrange_punctuation("a  -  b") == "a - b"
    assert arrange_punctuation("ב 19. 10. 2026") == "ב 19.10.2026"
    assert arrange_punctuation("") == ""

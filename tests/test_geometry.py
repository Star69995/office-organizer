from office_organizer.geometry import centered, cm_to_points


def test_cm_to_points():
    assert round(cm_to_points(2.54), 2) == 72.0
    assert cm_to_points(0) == 0


def test_centered():
    assert centered(960, 200) == 380
    assert centered(100, 100) == 0

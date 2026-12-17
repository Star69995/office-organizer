"""PowerPoint picture sizing maths (pure, unit-tested)."""

POINTS_PER_CM = 28.3464567


def cm_to_points(cm: float) -> float:
    return cm * POINTS_PER_CM


def centered(slide_size: float, shape_size: float) -> float:
    """Offset that centers a shape of shape_size on a slide of slide_size (same unit)."""
    return (slide_size - shape_size) / 2

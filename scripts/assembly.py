"""Six registered Blender plates, animated as editable PowerPoint pictures."""
from pathlib import Path

from pptx.util import Inches

PLATES = Path(__file__).resolve().parents[1] / "assets" / "assembly"
# Back to front. Coordinates refer to the full orthographic camera gate,
# not the tight bounds of the part. All parts share a common optical axis.
PARTS = ("foot", "board", "copper", "rotor", "grille", "dial")
EXPLODED = (
    (2.04, 5.33, 3.55), (3.85, 4.80, 3.58), (5.58, 4.25, 3.60),
    (7.33, 3.86, 4.15), (9.67, 3.10, 3.60), (11.39, 2.23, 3.55),
)


def add_assembly(slide, actor, pose="closed", *, center=(6.67, 4.18),
                 width=6.6, plates=PLATES):
    """Return actor names and boxes in inches, for the registry and custom decks.

    Supply a mapping of part names to (cx, cy, width) for a custom pose.
    The focus pose moves the housing above and the base below the frame.
    """
    if pose == "closed":
        boxes = dict.fromkeys(PARTS, (*center, width))
    elif pose == "exploded":
        boxes = dict(zip(PARTS, EXPLODED))
    elif pose == "focus":
        boxes = {
            "foot": (2.3, 12.0, 5.6), "board": (3.65, 10.8, 5.8),
            "copper": (5.25, 10.1, 6.25), "rotor": (*center, width),
            "grille": (9.68, -2.55, 6.45), "dial": (11.4, -3.55, 6.4),
        }
    elif isinstance(pose, dict):
        boxes = pose
    else:
        raise ValueError(f"Unknown assembly pose: {pose}")
    result = {}
    for part in PARTS:
        if part not in boxes:
            continue
        cx, cy, w = boxes[part]
        box = (cx - w / 2, cy - w * .375, w, w * .75)
        pic = slide.shapes.add_picture(str(Path(plates) / f"plate_{part}.png"),
                                       *(Inches(v) for v in box))
        pic.name = f"!!{actor.lstrip('!')}::{part}"
        result[pic.name] = box
    return result

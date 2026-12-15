"""A short, self-contained PowerPoint motion study. No local Blender dependency."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts import DeckBuilder
from scripts.assembly import add_assembly
from scripts.morph_engine import set_morph
from scripts.native_orbit import add_orbit_pose


def build(path):
    deck = DeckBuilder("AeroCore S1 · 风从哪里来", theme="keynote_dark")
    for step, (label, title, sub, cx, cy, x, y, dur) in enumerate([
        ("A E R O C O R E    /    S 1", "风从哪里来？", "从一枚藏在机身里的叶轮开始。", 9.1, 3.98, .86, 2.54, 0),
        ("01    /    ASSEMBLY", "一层层打开。", "从底座到顶盖，六个部件沿轴线展开。", 7.3, 3.86, .86, .69, 1500),
        ("02    /    IMPELLER", "九片弧叶。", "沿着曲面，空气向外流动。", 8.83, 4.52, .86, 2.56, 1450),
        ("03    /    ENCLOSURE", "收回机身。", "格栅环绕叶轮，留出一圈风道。", 4.05, 3.94, 7.95, 2.55, 1450),
        ("04    /    PROFILE", "环绕一周的出风口。", "细密的格栅，隐入侧面。", 4.18, 3.77, 7.48, 2.55, 900),
        ("A E R O C O R E    /    S 1", "风，穿过细节。", "AeroCore S1", 9.06, 3.84, .86, 2.54, 1950),
    ]):
        s = deck.new_slide(notes=title + sub, bg="060910" if step < 4 else "D7E2F1")
        deck.glow(s, cx, cy, 4.75, "36618A" if step < 4 else "FFFFFF", alpha=44, slot=1)
        x = min(x, 7.21)
        if step == 3:
            x = 7.86
        if step in (0, 3):
            add_assembly(s, "hub", center=(cx, cy), width=7.72)
        elif step == 1:
            add_assembly(s, "hub", "exploded")
        elif step == 2:
            add_assembly(s, "hub", "focus", center=(cx, cy), width=11.9)
        else:
            add_orbit_pose(s, "!!turn", step - 3, center=(cx, cy), scale=1.82)
        deck.text(s, x, y, 6, .42, label, size=13, bold=True, color="7BCBFA" if step < 4 else "336096")
        deck.text(s, x-.03, y+.46, 6.06, 1.02, title, size=38 if step == 4 else 46,
                  bold=True, color="F5F8FF" if step < 4 else "0A1730")
        deck.text(s, x, y+1.6, 6, .55, sub, size=17, color="B1C4DD" if step < 4 else "405270")
        if step == 4:
            deck.set_transition(s, kind="fade", dur=570)
        elif dur:
            set_morph(s, dur=dur)
    path.parent.mkdir(exist_ok=True, parents=True)
    deck.save(path)


if __name__ == "__main__":
    build(Path(sys.argv[1]) if len(sys.argv) > 1 else Path("build/relay.pptx"))

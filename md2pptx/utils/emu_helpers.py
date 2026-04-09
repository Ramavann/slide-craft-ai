"""EMU / Inches / Points conversion utilities."""

from pptx.util import Inches, Pt, Emu


def inches(val: float) -> int:
    return Inches(val)


def pt(val: float) -> int:
    return Pt(val)


def emu(val: int) -> int:
    return Emu(val)


def inches_to_emu(val: float) -> int:
    return int(val * 914400)


def emu_to_inches(val: int) -> float:
    return val / 914400.0


def pt_to_emu(val: float) -> int:
    return int(val * 12700)

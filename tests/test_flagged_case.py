"""Flagged Case rules of ExcelProcessor: a case is read only when its eMed No. cell looks black with no fill.

Unclear formats count as Flagged Cases (fail-safe), so the reader skips them.
"""
import pytest
from openpyxl import Workbook
from openpyxl.styles import Font, GradientFill, PatternFill
from openpyxl.styles.colors import Color


def _read(main_module, tmp_path, font=None, fill=None):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "eMedical No."
    ws["A2"] = "HAP 1"
    if font is not None:
        ws["A2"].font = font
    if fill is not None:
        ws["A2"].fill = fill
    path = tmp_path / "cases.xlsx"
    wb.save(path)
    return main_module.ExcelProcessor().extract_emedical_no(str(path))


@pytest.mark.parametrize(
    "font",
    [
        Font(color=Color(theme=1)),  # 黑色，文字 1 (Excel default)
        Font(color=Color(theme=1, tint=-0.5)),  # darker black is still black
        Font(color=Color(auto=True)),
        Font(color="00000000"),  # Excel ignores alpha
        Font(color=Color(indexed=8)),  # legacy palette black
    ],
    ids=["theme-text1", "theme-text1-darker", "auto", "rgb-black-zero-alpha", "indexed-black"],
)
def test_font_that_looks_black_is_read(main_module, tmp_path, font):
    assert _read(main_module, tmp_path, font=font) == ["HAP 1"]


@pytest.mark.parametrize(
    "font",
    [
        Font(color=Color(theme=1, tint=0.5)),  # gray
        Font(color=Color(theme=0)),  # white text
        Font(color=Color(theme=5)),  # accent colour
        Font(color="FF400000"),  # dark red, near black
        Font(color=Color(indexed=64)),  # system foreground: unclear
    ],
    ids=["theme-text1-lighter", "theme-background1", "theme-accent", "dark-red", "indexed-system"],
)
def test_font_that_does_not_look_black_is_skipped(main_module, tmp_path, font):
    assert _read(main_module, tmp_path, font=font) == []


@pytest.mark.parametrize(
    "fill",
    [
        PatternFill(fill_type="solid", fgColor="FFFFFFFF"),
        PatternFill(fill_type="solid", fgColor=Color(theme=0)),  # 背景 1
    ],
    ids=["solid-white", "theme-background1"],
)
def test_fill_that_looks_empty_is_read(main_module, tmp_path, fill):
    assert _read(main_module, tmp_path, fill=fill) == ["HAP 1"]


@pytest.mark.parametrize(
    "fill",
    [
        PatternFill(fill_type="solid", fgColor=Color(theme=2, tint=-0.249977111117893)),  # clerk's gray mark
        PatternFill(fill_type="solid", fgColor=Color(theme=0, tint=-0.05)),  # very light gray
        PatternFill(fill_type="gray125"),
        GradientFill(stop=("FFFFFFFF", "FFFFFF00")),
    ],
    ids=["theme-gray", "white-darker-5pct", "pattern", "gradient"],
)
def test_fill_that_does_not_look_empty_is_skipped(main_module, tmp_path, fill):
    assert _read(main_module, tmp_path, fill=fill) == []

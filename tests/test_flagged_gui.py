"""Issue #23: the GUI gets the Flagged Cases through start_workflow (ADR-0002: fakes only, no Live Portal)."""
import threading

import pytest
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BLACK = Font(color="FF000000")


class FakeAutomator:
    def __init__(self, main_module, login_ok=True):
        self.main = main_module
        self.login_ok = login_ok
        self.processed = []

    def login(self):
        return self.login_ok

    def run_cxr_exam(self, emed_no, country):
        self.processed.append(emed_no)
        return self.main.CxrResult(True, "Close")


def build_xlsx(path, cells):
    """cells: list of (value, font, fill) under one "eMedical No." header."""
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "eMedical No."
    for row, (value, font, fill) in enumerate(cells, start=2):
        cell = ws.cell(row=row, column=1, value=value)
        cell.font = font
        if fill is not None:
            cell.fill = fill
    wb.save(path)
    return str(path)


@pytest.fixture
def run(main_module, tmp_path, monkeypatch):
    monkeypatch.setattr(main_module, "stop_event", threading.Event())

    def _run(cells, automator):
        calls = []
        manager = main_module.EmedicalWorkflowManager(main_module.ExcelProcessor(), automator)
        manager.set_gui_callbacks(
            update_status=lambda msg: None,
            update_emed_no_listbox=lambda *a, **k: calls.append(("all", a[0])),
            update_success_listbox=lambda *a: None,
            update_failure_listbox=lambda *a: None,
            update_counts=lambda: None,
            clear_listboxes=lambda: calls.append(("clear",)),
            update_flagged_listbox=lambda cases: calls.append(("flagged", list(cases))),
        )
        manager.start_workflow(build_xlsx(tmp_path / "cases.xlsx", cells), close_browser=False)
        return calls

    return _run


def flagged_calls(calls):
    return [c[1] for c in calls if c[0] == "flagged"]


def test_flagged_cases_reach_the_gui_and_never_the_automator(main_module, run):
    automator = FakeAutomator(main_module)
    calls = run(
        [
            ("HAP 11111111", BLACK, None),
            ("HAP 22222222", Font(color="FFFF0000"), None),
            ("HAP 33333333", BLACK, PatternFill(fill_type="solid", fgColor="FFFFFF00")),
        ],
        automator,
    )

    assert flagged_calls(calls) == [["HAP 22222222", "HAP 33333333"]]
    assert automator.processed == ["HAP 11111111"]


def test_flagged_list_fills_before_login(main_module, run):
    automator = FakeAutomator(main_module, login_ok=False)
    calls = run([("HAP 11111111", BLACK, None), ("HAP 22222222", Font(color="FFFF0000"), None)], automator)

    assert flagged_calls(calls) == [["HAP 22222222"]]
    assert automator.processed == []


def test_flagged_list_fills_when_no_case_is_readable(main_module, run):
    calls = run([("HAP 22222222", Font(color="FFFF0000"), None)], FakeAutomator(main_module))

    assert flagged_calls(calls) == [["HAP 22222222"]]


def test_legend_row_and_empty_cell_are_not_flagged(main_module, run):
    calls = run(
        [
            ("HAP No. (紅字=異常)", Font(color="FFFF0000"), None),  # clerk's legend: no digit
            (None, BLACK, PatternFill(fill_type="solid", fgColor="FFFFFF00")),
            ("UMI U123456789", Font(color="FFFF0000"), None),
        ],
        FakeAutomator(main_module),
    )

    assert flagged_calls(calls) == [["UMI U123456789"]]


def test_flagged_list_is_set_after_the_lists_are_cleared(main_module, run):
    calls = run([("HAP 22222222", Font(color="FFFF0000"), None), ("HAP 1", BLACK, None)], FakeAutomator(main_module))

    kinds = [c[0] for c in calls]
    assert kinds.index("clear") < kinds.index("flagged") < kinds.index("all")
    assert "clear" not in kinds[kinds.index("flagged"):]  # a later clear would wipe the Flagged list

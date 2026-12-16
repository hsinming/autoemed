"""Issue #28: Browse previews the cases through preview_cases (ADR-0002: fakes only, no Live Portal)."""
import threading

import pytest
from openpyxl.styles import Font

from test_flagged_gui import BLACK, build_xlsx

RED = Font(color="FFFF0000")


class RecordingAutomator:
    """Records every call; on_login runs inside login(), while the batch runs."""

    def __init__(self, main_module, login_ok=True, on_login=None):
        self.main = main_module
        self.login_ok = login_ok
        self.on_login = on_login
        self.calls = []

    def login(self):
        self.calls.append("login")
        if self.on_login:
            self.on_login()
        return self.login_ok

    def run_cxr_exam(self, emed_no, country):
        self.calls.append(emed_no)
        return self.main.CxrResult(True, "Close")


@pytest.fixture
def gui(main_module, tmp_path, monkeypatch):
    monkeypatch.setattr(main_module, "stop_event", threading.Event())
    calls = []

    def make(automator):
        manager = main_module.EmedicalWorkflowManager(main_module.ExcelProcessor(), automator)
        manager.set_gui_callbacks(
            update_status=lambda msg: calls.append(("status", msg)),
            update_emed_no_listbox=lambda emed_no, index=None, highlight=False: calls.append(("all", emed_no)),
            update_success_listbox=lambda emed_no: calls.append(("success", emed_no)),
            update_failure_listbox=lambda emed_no: calls.append(("failure", emed_no)),
            update_counts=lambda: calls.append(("counts",)),
            clear_listboxes=lambda: calls.append(("clear",)),
            update_flagged_listbox=lambda cases: calls.append(("flagged", list(cases))),
        )
        return manager

    return make, calls, tmp_path


def list_calls(calls):
    return [c for c in calls if c[0] != "status"]


def statuses(calls):
    return [c[1] for c in calls if c[0] == "status"]


def test_preview_fills_lists_in_order_and_never_calls_the_automator(main_module, gui):
    make, calls, tmp = gui
    automator = RecordingAutomator(main_module)
    path = build_xlsx(tmp / "a.xlsx", [("HAP 1", BLACK, None), ("HAP 2", RED, None), ("HAP 3", BLACK, None)])

    make(automator).preview_cases(path)

    assert list_calls(calls) == [
        ("clear",), ("flagged", ["HAP 2"]), ("all", "HAP 1"), ("all", "HAP 3"), ("counts",),
    ]
    assert statuses(calls) == ["Read 2 eMedical No., 1 flagged"]
    assert automator.calls == []


def test_preview_with_no_readable_case_still_shows_flagged(main_module, gui):
    make, calls, tmp = gui
    path = build_xlsx(tmp / "a.xlsx", [("HAP 2", RED, None)])

    make(RecordingAutomator(main_module)).preview_cases(path)

    assert list_calls(calls) == [("clear",), ("flagged", ["HAP 2"]), ("counts",)]
    assert statuses(calls) == ["No eMedical No. read."]


def test_preview_of_a_missing_file_clears_the_lists(main_module, gui):
    make, calls, tmp = gui

    make(RecordingAutomator(main_module)).preview_cases(str(tmp / "missing.xlsx"))

    assert list_calls(calls) == [("clear",), ("flagged", []), ("counts",)]
    assert statuses(calls) == ["No eMedical No. read."]


def test_second_preview_replaces_the_first(main_module, gui):
    make, calls, tmp = gui
    manager = make(RecordingAutomator(main_module))
    manager.preview_cases(build_xlsx(tmp / "a.xlsx", [("HAP 1", BLACK, None)]))
    calls.clear()

    manager.preview_cases(build_xlsx(tmp / "b.xlsx", [("HAP 9", BLACK, None)]))

    assert list_calls(calls) == [("clear",), ("flagged", []), ("all", "HAP 9"), ("counts",)]


def test_preview_during_a_batch_changes_no_list(main_module, gui):
    make, calls, tmp = gui
    other = build_xlsx(tmp / "other.xlsx", [("HAP 9", BLACK, None)])
    seen = {}

    def preview_while_running():
        mark = len(calls)
        manager.preview_cases(other)
        seen["calls"] = calls[mark:]

    manager = make(RecordingAutomator(main_module, on_login=preview_while_running))
    manager.start_workflow(build_xlsx(tmp / "a.xlsx", [("HAP 1", BLACK, None)]), close_browser=False)

    assert seen["calls"] == [("status", "Running: list not refreshed")]
    assert ("all", "HAP 9") not in calls


@pytest.mark.parametrize("login_ok", [True, False])
def test_preview_works_again_after_the_batch_ends(main_module, gui, login_ok):
    make, calls, tmp = gui
    manager = make(RecordingAutomator(main_module, login_ok=login_ok))
    manager.start_workflow(build_xlsx(tmp / "a.xlsx", [("HAP 1", BLACK, None)]), close_browser=False)
    calls.clear()

    manager.preview_cases(build_xlsx(tmp / "b.xlsx", [("HAP 9", BLACK, None)]))

    assert ("all", "HAP 9") in calls
    assert statuses(calls) == ["Read 1 eMedical No., 0 flagged"]


def test_preview_works_again_after_the_batch_raises(main_module, gui):
    make, calls, tmp = gui

    def boom():
        raise RuntimeError("login crashed")

    manager = make(RecordingAutomator(main_module, on_login=boom))
    with pytest.raises(RuntimeError):
        manager.start_workflow(build_xlsx(tmp / "a.xlsx", [("HAP 1", BLACK, None)]), close_browser=False)
    calls.clear()

    manager.preview_cases(build_xlsx(tmp / "b.xlsx", [("HAP 9", BLACK, None)]))

    assert ("all", "HAP 9") in calls

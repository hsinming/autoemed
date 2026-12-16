"""Tester in CI: --base for test protection, and the version check in the syntax gate."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

TESTER = Path(__file__).resolve().parents[1] / "scripts" / "quality_gate.py"


def git(repo, *args):
    subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@t", *args], cwd=repo, check=True)


@pytest.fixture
def repo(tmp_path):
    """A temp git repo with a committed tests/test_kept.py; the base commit is tagged `base`."""
    git(tmp_path, "init", "-q")
    git(tmp_path, "config", "core.autocrlf", "false")
    (tmp_path / ".gitignore").write_text("__pycache__/\n.loop/\n")
    (tmp_path / "tests").mkdir()
    (tmp_path / "tests" / "test_kept.py").write_bytes(b"def test_kept():\n    assert 1 == 1\n")
    git(tmp_path, "add", "-A")
    git(tmp_path, "commit", "-q", "-m", "init")
    git(tmp_path, "tag", "base")
    return tmp_path


def run_tester(repo, *args):
    git(repo, "add", "-A")
    proc = subprocess.run([sys.executable, str(TESTER), *args], cwd=repo, capture_output=True, text=True)
    report = json.loads((repo / ".loop" / "test-report.json").read_text(encoding="utf-8"))
    return proc.returncode, {g["name"]: g for g in report["gates"]}


def test_base_catches_a_test_line_changed_in_a_commit(repo):
    (repo / "tests" / "test_kept.py").write_bytes(b"def test_kept():\n    assert True\n")
    git(repo, "add", "-A")
    git(repo, "commit", "-q", "-m", "weaken test")

    _code, head_gates = run_tester(repo)
    code, base_gates = run_tester(repo, "--base", "base")

    assert head_gates["protection"]["passed"] is True  # the commit hides the change from a HEAD diff
    assert code != 0
    assert [f["location"] for f in base_gates["protection"]["failures"]] == ["tests/test_kept.py"]


def test_base_passes_added_test_lines(repo):
    (repo / "tests" / "test_new.py").write_bytes(b"def test_new():\n    assert 2 == 2\n")
    git(repo, "add", "-A")
    git(repo, "commit", "-q", "-m", "add test")

    _code, gates = run_tester(repo, "--base", "base")

    assert gates["protection"]["passed"] is True, gates["protection"]["failures"]


def test_unknown_base_fails_protection(repo):
    code, gates = run_tester(repo, "--base", "no-such-ref")

    assert code != 0
    assert [f["location"] for f in gates["protection"]["failures"]] == ["--base"]


def write_versions(repo, project, app):
    (repo / "pyproject.toml").write_text(f'[project]\nname = "x"\nversion = "{project}"\n')
    (repo / "main.py").write_text(f'VERSION = "{app}"\n')


def test_version_mismatch_fails_syntax(repo):
    write_versions(repo, "0.1.0", "1.8.0")

    code, gates = run_tester(repo)

    assert code != 0
    assert [f["location"] for f in gates["syntax"]["failures"]] == ["pyproject.toml"]


def test_matching_versions_pass_syntax(repo):
    write_versions(repo, "1.8.0", "1.8.0")

    _code, gates = run_tester(repo)

    assert gates["syntax"]["passed"] is True, gates["syntax"]["failures"]

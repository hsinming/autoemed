"""ChromeDriver fallback: when Selenium Manager gives a driver that does not fit Chrome, the app fetches one.

ADR-0002: no real browser, no network; start_chrome and the download are fakes.
"""
import json
import zipfile

import pytest
from selenium.common.exceptions import SessionNotCreatedException

MISMATCH = (
    "session not created: This version of ChromeDriver only supports Chrome version 131\n"
    "Current browser version is 157.0.8103.79 with binary path C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe"
)


class FakeDownload:
    """Serves the Chrome for Testing listing and a driver zip; records each URL."""

    def __init__(self, main_module, tmp_path):
        self.main = main_module
        self.urls = []
        self.zip = tmp_path / "served.zip"
        with zipfile.ZipFile(self.zip, "w") as z:
            z.writestr("chromedriver-win64/chromedriver.exe", b"driver-157")

    def __call__(self, url, dest):
        self.urls.append(url)
        if url == self.main.CFT_BUILDS_URL:
            dest.write_text(json.dumps({"builds": {"157.0.8103": {"version": "157.0.8103.78", "downloads": {"chromedriver": [
                {"platform": "mac-arm64", "url": "https://x/mac.zip"},
                {"platform": "win64", "url": "https://x/win64.zip"},
            ]}}}}), encoding="utf-8")
        else:
            dest.write_bytes(self.zip.read_bytes())


def test_fetch_downloads_the_driver_of_the_chrome_build(main_module, tmp_path):
    download = FakeDownload(main_module, tmp_path)

    driver = main_module.fetch_chromedriver("157.0.8103.79", tmp_path / "drivers", download)

    assert driver == tmp_path / "drivers" / "157.0.8103" / "chromedriver.exe"
    assert driver.read_bytes() == b"driver-157"
    assert download.urls == [main_module.CFT_BUILDS_URL, "https://x/win64.zip"]
    assert sorted(p.name for p in driver.parent.iterdir()) == ["chromedriver.exe"]


def test_fetch_reuses_a_driver_already_downloaded(main_module, tmp_path):
    main_module.fetch_chromedriver("157.0.8103.79", tmp_path / "drivers", FakeDownload(main_module, tmp_path))
    again = FakeDownload(main_module, tmp_path)

    main_module.fetch_chromedriver("157.0.8103.12", tmp_path / "drivers", again)

    assert again.urls == []


def test_fetch_fails_for_a_build_with_no_driver(main_module, tmp_path):
    with pytest.raises(KeyError):
        main_module.fetch_chromedriver("999.0.1.2", tmp_path / "drivers", FakeDownload(main_module, tmp_path))


@pytest.fixture
def browser(main_module, monkeypatch):
    """Fake start_chrome: raises each queued error, then succeeds; records SE_CHROMEDRIVER at each start."""
    monkeypatch.delenv("SE_CHROMEDRIVER", raising=False)
    monkeypatch.setattr(main_module, "wait_until", lambda *a, **k: None)
    monkeypatch.setattr(main_module, "Text", lambda *a, **k: type("FakeText", (), {"exists": None})())
    starts, errors = [], []

    def start_chrome(url, options=None):
        starts.append(main_module.os.environ.get("SE_CHROMEDRIVER"))
        if errors:
            raise errors.pop(0)

    monkeypatch.setattr(main_module, "start_chrome", start_chrome)
    return starts, errors


def test_login_retries_with_a_fetched_driver_after_a_version_mismatch(main_module, monkeypatch, tmp_path, browser):
    starts, errors = browser
    errors.append(SessionNotCreatedException(MISMATCH))
    driver = tmp_path / "chromedriver.exe"
    asked = []
    monkeypatch.setattr(main_module, "fetch_chromedriver", lambda version, driver_dir: asked.append(version) or driver)

    assert main_module.EmedicalWebAutomator("about:blank").login() is True
    assert asked == ["157.0.8103.79"]
    assert starts == [None, str(driver.resolve())]


def test_login_fails_when_the_driver_download_fails(main_module, monkeypatch, browser):
    _starts, errors = browser
    errors.append(SessionNotCreatedException(MISMATCH))

    def no_network(version, driver_dir):
        raise main_module.subprocess.CalledProcessError(35, ["curl.exe"])

    monkeypatch.setattr(main_module, "fetch_chromedriver", no_network)

    assert main_module.EmedicalWebAutomator("about:blank").login() is False


def test_login_does_not_fetch_for_another_session_error(main_module, monkeypatch, browser):
    starts, errors = browser
    errors.append(SessionNotCreatedException("session not created: Chrome failed to start"))
    monkeypatch.setattr(main_module, "fetch_chromedriver", lambda *a: pytest.fail("fetched a driver"))

    assert main_module.EmedicalWebAutomator("about:blank").login() is False
    assert starts == [None]

from types import SimpleNamespace

import auto


class FakeRoot:
    def __init__(self):
        self.cleared = False
        self.copied = None

    def clipboard_clear(self):
        self.cleared = True

    def clipboard_append(self, value):
        self.copied = value

    def update(self):
        pass


def test_write_text_uses_direct_type_when_selected(monkeypatch):
    app = object.__new__(auto.ExcelAutomationUI)
    app.input_method = SimpleNamespace(get=lambda: "type")
    app.root = FakeRoot()

    calls = {}

    class FakePyAutoGUI:
        @staticmethod
        def write(value, interval):
            calls["write"] = (value, interval)

    monkeypatch.setattr(auto, "pyautogui", FakePyAutoGUI)

    app.write_text("hello")

    assert calls["write"] == ("hello", auto.TYPE_DELAY)


def test_write_text_uses_clipboard_when_selected(monkeypatch):
    app = object.__new__(auto.ExcelAutomationUI)
    app.input_method = SimpleNamespace(get=lambda: "clipboard")
    app.root = FakeRoot()

    calls = {}

    class FakePyAutoGUI:
        @staticmethod
        def hotkey(*keys):
            calls["hotkey"] = list(keys)

    monkeypatch.setattr(auto, "pyautogui", FakePyAutoGUI)

    app.write_text("world")

    assert app.root.copied == "world"
    assert calls["hotkey"] == ["ctrl", "v"]


def test_version_to_tuple_handles_release_tags():
    assert auto._version_to_tuple("v1.2.3") == (1, 2, 3)
    assert auto._version_to_tuple("1.2") == (1, 2)
    assert auto._version_to_tuple("release-2.0.1") == (2, 0, 1)


def test_find_release_asset_prefers_installer_exe():
    release = {
        "tag_name": "v1.2.0",
        "assets": [
            {"name": "README.md", "browser_download_url": "https://example.com/readme.md"},
            {"name": "RaSahLemburInstaller.exe", "browser_download_url": "https://example.com/download.exe"},
        ],
    }

    asset = auto.find_release_asset(release, "RaSahLembur")
    assert asset["name"] == "RaSahLemburInstaller.exe"
    assert asset["browser_download_url"] == "https://example.com/download.exe"

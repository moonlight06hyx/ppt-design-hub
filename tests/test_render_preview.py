import sys
import subprocess
import types
from types import SimpleNamespace
from pathlib import Path

import pytest
from PIL import Image

sys.path.insert(0, str(Path(__file__).parents[1] / "scripts"))
import render_preview
from render_preview import _clean_sheet_outputs, _make_contact_sheet, _make_sheets, _normalise_png_names, _parse_pages


def test_parse_pages_supports_ranges_and_rejects_invalid():
    assert _parse_pages("2,5-6") == [2, 5, 6]
    try:
        _parse_pages("4-2")
    except ValueError:
        pass
    else:
        raise AssertionError("descending ranges must fail")
    with pytest.raises(ValueError):
        _parse_pages("2", total=1)


def test_contact_sheet_uses_zero_padded_slide_labels(tmp_path):
    paths = []
    for number in (1, 10):
        path = tmp_path / f"slide-{number:03d}.png"
        Image.new("RGB", (80, 45), "white").save(path)
        paths.append(path)
    output = _make_contact_sheet(paths, tmp_path / "contact_sheet.png", thumb_w=80)
    assert output is not None and output.exists()


def test_sheets_split_and_old_outputs_are_cleaned(tmp_path):
    paths = []
    for number in range(1, 11):
        path = tmp_path / f"slide-{number}.png"
        Image.new("RGB", (80, 45), "white").save(path)
        paths.append(path)
    normalized = _normalise_png_names(paths, total=10)
    assert normalized[0].name == "slide-001.png"
    assert normalized[-1].name == "slide-010.png"
    outputs = _make_sheets(normalized, tmp_path, max_slides=3, prefix="contact_sheet")
    assert len(outputs) == 4
    (tmp_path / "patch_sheet_old.png").write_bytes(b"old")
    _clean_sheet_outputs(tmp_path)
    assert not list(tmp_path.glob("contact_sheet*.png"))
    assert not list(tmp_path.glob("patch_sheet*.png"))


def test_incremental_render_removes_out_of_range_old_pages(monkeypatch, tmp_path):
    stale = tmp_path / "slide-003.png"
    unchanged = tmp_path / "slide-002.png"
    Image.new("RGB", (80, 45), "white").save(stale)
    Image.new("RGB", (80, 45), "black").save(unchanged)
    monkeypatch.setattr(render_preview, "_pdf_page_count", lambda path: 2)
    monkeypatch.setattr(render_preview.shutil, "which", lambda name: "pdftoppm" if name == "pdftoppm" else None)
    def fake_run(*args, **kwargs):
        prefix = Path(args[0][-1])
        Image.new("RGB", (80, 45), "white").save(prefix.parent / "slide-1.png")
        return SimpleNamespace(returncode=0, stdout="", stderr="")
    monkeypatch.setattr(render_preview.subprocess, "run", fake_run)
    rendered = render_preview._render_pdf_to_pngs(tmp_path / "deck.pdf", tmp_path, pages=[1])
    assert not stale.exists()
    assert unchanged.exists()
    assert [path.name for path in rendered] == ["slide-001.png"]


def test_com_timeout_is_wrapped_for_fallback(monkeypatch, tmp_path):
    def timeout(*args, **kwargs):
        raise subprocess.TimeoutExpired(cmd="powerpoint", timeout=60)

    monkeypatch.setattr(render_preview.subprocess, "run", timeout)
    with pytest.raises(TimeoutError, match="60 seconds"):
        render_preview._convert_pptx_to_pdf_powerpoint_com(tmp_path / "deck.pptx", tmp_path / "deck.pdf")


def test_windows_com_timeout_falls_back_to_libreoffice(monkeypatch, tmp_path):
    expected = tmp_path / "deck.pdf"
    calls = []
    monkeypatch.setattr(render_preview.sys, "platform", "win32")
    def fail_com(*args):
        calls.append(args)
        raise TimeoutError("60 seconds")
    monkeypatch.setattr(render_preview, "_convert_pptx_to_pdf_powerpoint_com", fail_com)
    def fake_soffice(*args):
        expected.write_bytes(b"pdf")
        return expected
    monkeypatch.setattr(render_preview, "_convert_with_soffice", fake_soffice)
    assert render_preview._convert_pptx_to_pdf(tmp_path / "deck.pptx", tmp_path) == expected
    assert len(calls) == 1


def test_com_worker_does_not_quit_preexisting_powerpoint(monkeypatch, tmp_path):
    class Presentations:
        Count = 1

        def Open(self, *args, **kwargs):
            return types.SimpleNamespace(SaveAs=lambda path, kind: Path(path).write_bytes(b"pdf"), Close=lambda: None)

    class App:
        quit_called = False

        def Quit(self):
            self.quit_called = True

    app = App()
    app.Presentations = Presentations()
    pythoncom = types.ModuleType("pythoncom")
    pythoncom.CoInitialize = lambda: None
    pythoncom.CoUninitialize = lambda: None
    client = types.ModuleType("win32com.client")
    client.DispatchEx = lambda name: app
    win32com = types.ModuleType("win32com")
    win32com.client = client
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom)
    monkeypatch.setitem(sys.modules, "win32com", win32com)
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    assert render_preview._powerpoint_com_worker(str(tmp_path / "deck.pptx"), str(tmp_path / "deck.pdf")) == 0
    assert not app.quit_called


def test_pdf_input_skips_conversion(monkeypatch, tmp_path):
    pdf = tmp_path / "deck.pdf"
    pdf.write_bytes(b"placeholder")
    called = []
    monkeypatch.setattr(render_preview, "_convert_pptx_to_pdf", lambda *args: called.append(args))
    def fake_render(*args, **kwargs):
        output = args[1]
        paths = []
        for number in (2, 3):
            path = output / f"slide-{number:03d}.png"
            Image.new("RGB", (80, 45), "white").save(path)
            paths.append(path)
        return paths
    monkeypatch.setattr(render_preview, "_render_pdf_to_pngs", fake_render)
    monkeypatch.setattr(render_preview.sys, "argv", ["render_preview.py", str(pdf), "--out", str(tmp_path / "out"), "--pages", "2,3"])
    assert render_preview.main() == 0
    assert called == []
    assert (tmp_path / "out" / "patch_sheet.png").exists()


"""Observe running Word and EndNote windows without activating them or starting Office."""
from __future__ import annotations

import argparse
from pathlib import Path

from enw_common import write_json


def probe(path=None):
    import win32gui
    import win32process

    windows = []
    def collect(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        class_name = win32gui.GetClassName(hwnd)
        title = win32gui.GetWindowText(hwnd)
        if class_name in ("OpusApp", "#32770") or title.startswith("EndNote"):
            windows.append({"hwnd": hwnd, "title": title, "class": class_name,
                            "pid": win32process.GetWindowThreadProcessId(hwnd)[1]})
    win32gui.EnumWindows(collect, None)
    word = [row for row in windows if row["class"] == "OpusApp"]
    endnote = [row for row in windows if row["title"].startswith("EndNote") and row not in word]
    result = {"word_windows": word, "endnote_title_candidates": endnote,
              "foreground_hwnd": win32gui.GetForegroundWindow(),
              "group_scope": "requires_operator_confirmation"}
    pids = {row["pid"] for row in word + endnote}
    result["observed_dialogs"] = [row for row in windows if row["class"] == "#32770" and row["pid"] in pids]
    if len(word) == 1 and not result["observed_dialogs"]:
        try:
            import win32com.client
            app = win32com.client.GetActiveObject("Word.Application")
            doc = app.ActiveDocument
            hwnd = app.ActiveWindow.Hwnd
            if hwnd != word[0]["hwnd"]:
                raise ValueError("The active COM Word window does not match the observed window")
            result["word_version"] = app.Version
            result["observed_active_word_hwnd"] = hwnd
            result["requested_document_matches"] = bool(path and Path(doc.FullName).samefile(path))
            try:
                result["addin_loaded"] = bool(app.COMAddIns.Item("EndNote.WordAddin.Connect").Connect)
            except Exception as exc:
                result["addin_probe_error"] = str(exc)
        except Exception as exc:
            result["word_probe_error"] = str(exc)
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--doc", help="Compare full file identity to the active Word document if observable")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    write_json(args.out, probe(args.doc))


if __name__ == "__main__":
    main()

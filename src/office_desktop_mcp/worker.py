"""One invocation per subprocess. All COM references stay on its main STA."""

from __future__ import annotations

import contextlib
import gc
import json
from pathlib import Path
import shutil
import sys
import tempfile
import threading

import psutil
from pydantic import TypeAdapter
import win32api
import win32com.client
import win32event
import win32gui
import win32process

from .files import check_package, FORMATS, publish

APPS = {
    "word": ("WINWORD.EXE", "Word.Application", "Documents"),
    "excel": ("EXCEL.EXE", "Excel.Application", "Workbooks"),
    "powerpoint": ("POWERPNT.EXE", "PowerPoint.Application", "Presentations"),
}


def processes(exe):
    return {p.pid for p in psutil.process_iter(["name"]) if (p.info["name"] or "").upper() == exe}


class Visibility:
    """Sample only window visibility and owning process IDs, never window content."""

    def __init__(self, executables=()):
        self.executables = executables
        self.seen = set()
        self.polls = 0
        self.failed = False
        self.finished = threading.Event()
        self.thread = threading.Thread(target=self.watch, daemon=True)

    def watch(self):
        def visit(hwnd, _):
            try:
                if win32gui.IsWindowVisible(hwnd):
                    pid = win32process.GetWindowThreadProcessId(hwnd)[1]
                    if not self.executables or pid in self.tracked:
                        self.seen.add(pid)
            except win32gui.error:
                pass
            return True

        try:
            while not self.finished.is_set():
                if self.executables:
                    self.tracked = {
                        p.pid
                        for p in psutil.process_iter(["name"])
                        if (p.info["name"] or "").upper() in self.executables
                    }
                win32gui.EnumWindows(visit, None)
                self.polls += 1
                self.finished.wait(0.05)
        except Exception:
            self.failed = True


@contextlib.contextmanager
def exclusive(kind):
    handle = win32event.CreateMutex(None, False, f"Local\\OfficeDesktopMCP-{kind}")
    try:
        if win32event.WaitForSingleObject(handle, 15000) not in (0, 128):
            raise TimeoutError("Another Office job is in progress. Retry shortly.")
        try:
            yield
        finally:
            win32event.ReleaseMutex(handle)
    finally:
        win32api.CloseHandle(handle)


def open_document(app, kind, path):
    if kind == "word":
        if path:
            return app.Documents.Open(
                FileName=str(path),
                ReadOnly=True,
                AddToRecentFiles=False,
                ConfirmConversions=False,
                Visible=False,
            )
        return app.Documents.Add(Visible=False)
    if kind == "excel":
        if path:
            return app.Workbooks.Open(
                str(path), UpdateLinks=0, ReadOnly=True, AddToMru=False, IgnoreReadOnlyRecommended=True
            )
        return app.Workbooks.Add(-4167)
    if path:
        return app.Presentations.Open(str(path), -1, 0, 0)
    return app.Presentations.Add(0)


def save(doc, kind, dest, pdf):
    if kind == "powerpoint" and not doc.Slides.Count:
        raise ValueError("Add at least one slide before exporting")
    if dest:
        if kind == "word":
            doc.SaveAs2(FileName=str(dest), FileFormat=12, AddToRecentFiles=False)
        elif kind == "excel":
            doc.SaveAs(Filename=str(dest), FileFormat=51, AddToMru=False)
        else:
            doc.SaveAs(str(dest), 24)
    if pdf:
        if kind == "word":
            doc.ExportAsFixedFormat(str(pdf), 17, False)
        elif kind == "excel":
            doc.ExportAsFixedFormat(0, str(pdf), OpenAfterPublish=False)
        else:
            doc.SaveCopyAs(str(pdf), 32)


def operate(app, kind, actions, src, dest, pdf):
    from . import excel, powerpoint, word

    module, schema = {
        "word": (word, word.WordAction),
        "excel": (excel, excel.ExcelAction),
        "powerpoint": (powerpoint, powerpoint.PowerPointAction),
    }[kind]
    adapter = TypeAdapter(schema)
    doc = open_document(app, kind, src)
    try:
        results = []
        for index, item in enumerate(actions, 1):
            try:
                results.append(module.apply(doc, adapter.validate_python(item)))
            except Exception as exc:
                raise ValueError(f"Action {index} ({item['op']}): {exc}") from exc
        if len(json.dumps(results, ensure_ascii=False, allow_nan=False)) > 1_000_000:
            raise ValueError("Response too large. Request fewer items.")
        save(doc, kind, dest, pdf)
        return results
    finally:
        if kind == "powerpoint":
            doc.Saved = -1
            doc.Close()
        else:
            doc.Close(0)


def automate(kind, actions, src, dest, pdf):
    exe, progid, collection = APPS[kind]
    before = processes(exe)
    if kind == "powerpoint" and before:
        raise RuntimeError("PowerPoint is already running. Close it before starting a background job.")
    app = None
    owned = False
    previous = {}
    probe = Visibility()
    probe.thread.start()
    try:
        app = win32com.client.DispatchEx(progid)
        fresh = processes(exe) - before
        if len(fresh) != 1 or getattr(app, collection).Count != 0:
            raise RuntimeError("Could not confirm a fresh, empty Office instance. No files opened.")
        pid = next(iter(fresh))
        if kind == "excel" and win32process.GetWindowThreadProcessId(app.Hwnd)[1] != pid:
            raise RuntimeError("Excel process ownership mismatch")
        process = psutil.Process(pid)
        owned = True
        previous["AutomationSecurity"] = app.AutomationSecurity
        previous["DisplayAlerts"] = app.DisplayAlerts
        if kind == "excel":
            previous["EnableEvents"] = app.EnableEvents
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        if kind != "powerpoint":
            app.Visible = False
            app.DisplayAlerts = 0
        else:
            app.DisplayAlerts = 1  # ppAlertsNone
        if kind == "excel":
            app.EnableEvents = False
        results = operate(app, kind, actions, src, dest, pdf)
    finally:
        try:
            if owned:
                # A user may have opened another document during this request.
                # Never close it, hide its window or leave automation settings enabled.
                for key, value in previous.items():
                    try:
                        setattr(app, key, value)
                    except Exception as exc:
                        print(f"Could not restore {key}: {exc}", file=sys.stderr)
                if getattr(app, collection).Count == 0:
                    app.Quit()
        finally:
            app = None
            gc.collect()
            probe.finished.set()
            probe.thread.join(2)
    try:
        process.wait(timeout=8)
    except psutil.TimeoutExpired:
        pass  # Never terminate an Office process forcibly.
    return {
        "results": results,
        "runtime": {
            "window_observed": pid in probe.seen
            if probe.polls and not probe.failed and not probe.thread.is_alive()
            else None,
            "window_samples": probe.polls,
            "instance_exited": not process.is_running(),
            "previous_processes_present": before.issubset(processes(exe)),
        },
    }


def word_with_mathtype(actions, src, dest, report, root):
    from . import mathtype_client as mathtype

    script = mathtype.entrypoint()
    ordinary, blocks, slots = mathtype.plan(actions)
    if not dest or not (src or ordinary):
        raise ValueError("Use a new DOCX destination and a source document for existing markers.")
    draft = root / "markers.docx"
    if ordinary:
        initial = automate("word", ordinary, src, draft, None)
        check_package(draft, "word")
    else:
        draft = src
        initial = {"results": []}
    # The renderer starts its own Word instance and can reuse an existing MathType server.
    # Measure all three process names during this pass, including any existing windows.
    probe = Visibility({"WINWORD.EXE", "MATHTYPE.EXE", "MATHTYPELIB.EXE"})
    probe.thread.start()
    try:
        details = mathtype.render(script, draft, dest, blocks)
    finally:
        probe.finished.set()
        probe.thread.join(2)
    details["window_samples"] = probe.polls
    details["any_word_or_mathtype_window_observed"] = (
        bool(probe.seen) if probe.polls and not probe.failed and not probe.thread.is_alive() else None
    )
    check_package(dest, "word")
    final = automate("word", [{"op": "inspect", "max_chars": 1}], dest, None, report)
    if final["results"][0]["mathtype"] != details["quality"]["objects"]:
        raise RuntimeError("Saved MathType object count did not match Word readback.")
    results = [initial["results"][s] if isinstance(s, int) else s for s in slots]
    return {
        "results": results,
        "mathtype": details,
        "runtime": final["runtime"],
        "preparation_runtime": initial.get("runtime"),
    }


def execute(kind, actions, source, output, pdf):
    suffix = FORMATS[kind][0]
    with tempfile.TemporaryDirectory(prefix="office-mcp-") as folder:
        root = Path(folder)
        src = root / ("source" + suffix) if source else None
        dest = root / ("result" + suffix) if output else None
        report = root / "result.pdf" if pdf else None
        if src:
            shutil.copyfile(source, src)
            check_package(src, kind)
        with exclusive(kind):
            if kind == "word" and any(a["op"] == "mathtype" for a in actions):
                result = word_with_mathtype(actions, src, dest, report, root)
            else:
                result = automate(kind, actions, src, dest, report)
        if dest:
            check_package(dest, kind)
        if report:
            with report.open("rb") as f:
                if f.read(5) != b"%PDF-":
                    raise ValueError("Office did not generate a valid PDF header")
        if dest:
            publish(dest, Path(output))
        if report:
            try:
                publish(report, Path(pdf))
            except OSError as exc:
                message = f"Native file saved to {output}. " if dest else ""
                raise RuntimeError(message + f"PDF publication failed: {exc}") from exc
        return {**result, "output": output, "pdf": pdf}


if __name__ == "__main__":
    try:
        with contextlib.redirect_stdout(sys.stderr):
            reply = execute(**json.load(sys.stdin))
        print(json.dumps(reply, ensure_ascii=True, allow_nan=False))
    except Exception as exc:
        print(f"{type(exc).__name__}: {exc}"[:1200], file=sys.stderr)
        sys.exit(1)

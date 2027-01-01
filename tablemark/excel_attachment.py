"""Optional, user-chosen Excel data sources for explicit macOS copy actions.

Only documents explicitly approved by the user in Application Scripts are
eligible. Requests contain data only. Opening the app never creates a file.
"""
from __future__ import annotations

from contextlib import contextmanager
import hashlib
import os
from pathlib import Path
import re
import stat
import time
import unicodedata

from Foundation import (
    NSAppleEventDescriptor, NSApplicationScriptsDirectory, NSDate, NSFileManager,
    NSRunLoop, NSURL, NSUserAppleScriptTask, NSUserDefaults, NSUserDomainMask,
)

from .excel_formula import (
    AUTOMATION_TIMEOUT, CONNECTION_FAILED, EXCEL_NOT_RUNNING, MAX_PARALLEL_FLOW_READS, ExcelFormulaError,
    _AUTOMATION_CODES, _descriptor_to_python,
)

_PREFERENCE = "com.tabledown.app.excel_reader_v1"
_DOCUMENT_STEM = "Tabledown Excel Reader"
_OPERATIONS = {"check", "table", "mask", "root", "areas", "references", "inputs", "labels", "formats", "points"}
_MAX_SCRIPT_BYTES = 2 * 1024 * 1024
_FLOW_OPERATIONS = {"inputs", "labels", "formats", "points"}
_FLOW_TIMEOUT = 20
_TIMEOUT = 120


def _require(ok):
    if not ok:
        raise ExcelFormulaError(CONNECTION_FAILED)


def scripts_directory():
    url, error = NSFileManager.defaultManager().URLForDirectory_inDomain_appropriateForURL_create_error_(
        NSApplicationScriptsDirectory, NSUserDomainMask, None, True, None,
    )
    _require(url is not None and error is None)
    folder = Path(url.path())
    _require(folder.is_dir() and not folder.is_symlink())
    return folder


def proposed_document(folder):
    """Never propose overwriting a file, even a broken symbolic link."""
    for n in range(1, 101):
        name = _DOCUMENT_STEM + ("" if n == 1 else f" {n}") + ".scpt"
        path = folder / name
        if not os.path.lexists(path):
            return path
    raise ExcelFormulaError(CONNECTION_FAILED)


def matching_document(scripts):
    """Offer (never run) a previously saved, byte-identical reader for reapproval."""
    from .excel_reader import compile_document, reader_source

    candidates = [name for name in scripts if re.fullmatch(
        re.escape(_DOCUMENT_STEM) + r"(?: (?:[2-9]|[1-9][0-9]|100))?\.scpt", name,
    )]
    if not candidates:
        return None
    try:
        digest = hashlib.sha256(compile_document(reader_source())).hexdigest()
    except Exception:
        # Compiler versions can differ. Fall back to explicit user selection.
        return None
    return next((name for name in candidates if scripts[name] == digest), None)


def save_approved_document(url, proposed, source):
    """Write just the file the user approved in the system Save panel.

    The grant is transient. Never persist write access, request access to the
    whole directory, update an existing document or mark the file executable.
    """
    try:
        _require(url.isFileURL() and url.path() == str(proposed))
        folder = scripts_directory()
        _require(proposed.parent == folder and proposed == proposed_document(folder))
        from .excel_reader import compile_document
        data = compile_document(source)
        _require(0 < len(data) <= _MAX_SCRIPT_BYTES)
        digest = hashlib.sha256(data).hexdigest()
        directory = os.open(folder, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
        try:
            flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW
            fd = os.open(proposed.name, flags, 0o600, dir_fd=directory)
            with os.fdopen(fd, "wb") as stream:
                stream.write(data)
                stream.flush()
                os.fsync(stream.fileno())
                stamp = _stamp(os.fstat(stream.fileno()))
            _require(_stamp(proposed.lstat()) == stamp and _fingerprint(proposed) == digest)
        finally:
            os.close(directory)
        return digest
    except (OSError, ValueError):
        raise ExcelFormulaError(CONNECTION_FAILED) from None
    finally:
        url.stopAccessingSecurityScopedResource()


def _eligible(name):
    return (isinstance(name, str) and name and not name.startswith(".")
            and Path(name).name == name and name.endswith((".applescript", ".scpt"))
            and not any(unicodedata.category(c).startswith("C") or c == ":" for c in name))


def _open_script(path):
    # Open with O_NOFOLLOW and reject special, shared or writable-by-others files.
    _require(_eligible(path.name) and stat.S_ISREG(path.lstat().st_mode))
    return os.fdopen(os.open(path, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK), "rb")


def _stamp(attr):
    _require(stat.S_ISREG(attr.st_mode) and attr.st_uid == os.getuid()
             and attr.st_nlink == 1 and not attr.st_mode & 0o022
             and 0 < attr.st_size <= _MAX_SCRIPT_BYTES)
    return attr.st_dev, attr.st_ino, attr.st_size, attr.st_mtime_ns, attr.st_ctime_ns


def _digest(file):
    before = os.fstat(file.fileno())
    stamp = _stamp(before)
    file.seek(0)
    data = file.read(_MAX_SCRIPT_BYTES + 1)
    _require(len(data) == before.st_size and _stamp(os.fstat(file.fileno())) == stamp)
    return hashlib.sha256(data).hexdigest()


def _fingerprint(path):
    with _open_script(path) as file:
        return _digest(file)


@contextmanager
def _approved_script(path, digest):
    # A path URL can run a different file if an editor replaces it between
    # task creation and dispatch. Keep the verified file open and give macOS
    # a file reference URL, which tracks that object for this request only.
    with _open_script(path) as file:
        stamp = _stamp(os.fstat(file.fileno()))
        _require(_digest(file) == digest)
        url = NSURL.fileURLWithPath_(str(path)).fileReferenceURL()
        _require(url is not None and url.isFileReferenceURL())

        def check():
            resolved = url.path()
            _require(resolved is not None and _stamp(Path(resolved).lstat()) == stamp
                     and _stamp(path.lstat()) == stamp and _stamp(os.fstat(file.fileno())) == stamp)

        check()
        yield url, check
        check()
        _require(_digest(file) == digest)


def choices(folder):
    scripts = {}
    for path in folder.iterdir():
        try:
            scripts[path.name] = _fingerprint(path)
        except (OSError, ExcelFormulaError):
            continue
    return dict(sorted(scripts.items(), key=lambda item: item[0].casefold()))


def _four(code):
    return int.from_bytes(code.encode("ascii"), "big")


def _encode(item):
    if type(item) is int:
        return NSAppleEventDescriptor.descriptorWithInt32_(item)
    if isinstance(item, str):
        return NSAppleEventDescriptor.descriptorWithString_(item)
    _require(type(item) is tuple)
    values = NSAppleEventDescriptor.listDescriptor()
    for i, value in enumerate(item, 1):
        values.insertDescriptor_atIndex_(_encode(value), i)
    return values


def _event(request):
    _require(type(request) is tuple and request and request[0] in _OPERATIONS)
    desc = NSAppleEventDescriptor
    event = desc.appleEventWithEventClass_eventID_targetDescriptor_returnID_transactionID_(
        _four("ascr"), _four("psbr"), desc.nullDescriptor(), -1, 0,
    )
    event.setParamDescriptor_forKeyword_(_encode("tabledownreadv1"), _four("snam"))
    event.setParamDescriptor_forKeyword_(_encode((request,)), _four("----"))
    return event


def _execute(url, requests, check):
    """Run independent, bounded reads and return them in request order."""
    tasks = []
    replies = {}

    def callback(index):
        def complete(result, failure):
            replies[index] = (result, failure)
        return complete

    for request in requests:
        task, error = NSUserAppleScriptTask.alloc().initWithURL_error_(url, None)
        _require(task is not None and error is None)
        tasks.append((task, _event(request)))
    for index, (task, event) in enumerate(tasks):
        check()
        task.executeWithAppleEvent_completionHandler_(event, callback(index))

    # Keep the export gate held and service AppKit while waiting. The next
    # level and next snapshot only start after the entire group has finished.
    timeout = _FLOW_TIMEOUT if requests[0][0] in _FLOW_OPERATIONS else _TIMEOUT
    deadline = time.monotonic() + timeout
    loop = NSRunLoop.currentRunLoop()
    while len(replies) < len(tasks):
        if time.monotonic() >= deadline:
            raise ExcelFormulaError(AUTOMATION_TIMEOUT)
        loop.runUntilDate_(NSDate.dateWithTimeIntervalSinceNow_(0.01))
    responses = []
    for index in range(len(tasks)):
        response, failure = replies[index]
        if failure is not None:
            raise ExcelFormulaError(_AUTOMATION_CODES.get(failure.code(), CONNECTION_FAILED))
        _require(response is not None)
        responses.append(_descriptor_to_python(response))
    return responses


class AttachedReader:
    uses_data_requests = True
    parallel_reads = True

    def __init__(self, is_excel_running, name, digest):
        self.is_excel_running = is_excel_running
        self.name = name
        self.digest = digest

    def run(self, request):
        return self.run_group((request,))[0]

    def run_group(self, requests):
        try:
            _require(_eligible(self.name) and 1 <= len(requests) <= MAX_PARALLEL_FLOW_READS)
            if len(requests) > 1:
                # Never combine selections or include a root/selection operation.
                ops = tuple(r[0] for r in requests)
                _require(all(len(r) >= 5 and r[1:4] == requests[0][1:4] for r in requests))
                _require(ops == ("inputs", "references") or set(ops) <= {"formats", "labels"}
                         or set(ops) == {"inputs"})
            path = scripts_directory() / self.name
            with _approved_script(path, self.digest) as (url, check):
                results = _execute(url, requests, check)
        except ExcelFormulaError as exc:
            if exc.code in _AUTOMATION_CODES.values():
                raise
            raise ExcelFormulaError(CONNECTION_FAILED) from None
        except Exception:
            raise ExcelFormulaError(CONNECTION_FAILED) from None
        for result in results:
            if isinstance(result, list) and len(result) == 2 and result[0] == "error":
                _require(isinstance(result[1], str))
                raise ExcelFormulaError(result[1])
        return results


def preference():
    try:
        value = NSUserDefaults.standardUserDefaults().objectForKey_(_PREFERENCE)
        if value is None:
            return None
        _require(isinstance(value, str))
        digest, _, name = value.partition("/")
        _require(len(digest) == 64 and _eligible(name))
        return name, digest
    except Exception:
        raise ExcelFormulaError(CONNECTION_FAILED) from None


def configured_reader(direct):
    chosen = preference()
    return AttachedReader(direct.is_excel_running, *chosen) if chosen else direct


def connect(name, digest, direct):
    """Only called from the user's explicit approval button. No clipboard access."""
    _require(_eligible(name))
    if not direct.is_excel_running():
        raise ExcelFormulaError(EXCEL_NOT_RUNNING)
    reply = AttachedReader(direct.is_excel_running, name, digest).run(("check",))
    _require(reply == ["tabledown_excel_v1", "ready"])
    NSUserDefaults.standardUserDefaults().setObject_forKey_(digest + "/" + name, _PREFERENCE)


def disconnect():
    NSUserDefaults.standardUserDefaults().removeObjectForKey_(_PREFERENCE)

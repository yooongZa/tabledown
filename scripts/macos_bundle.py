"""Prepare and verify the arm64 py2app bundle before packaging it for distribution."""

import argparse
import hashlib
import os
from pathlib import Path
import plistlib
import re
import subprocess
import sys
import tempfile
import zipfile

MINIMUM = "15.0"
ARCH = "arm64"
READER_NAME = "TabledownExcelReader.scpt"
READER_KEY = "TabledownExcelReaderSHA256"
# Both byte orders of Mach-O, fat and fat64. Do not rely on executable bits.
MAGIC = {
    magic.to_bytes(4, order)
    for magic in (0xFEEDFACE, 0xFEEDFACF, 0xCAFEBABE, 0xCAFEBABF)
    for order in ("little", "big")
}


def macho_files(app):
    for path in sorted((app / "Contents").rglob("*")):
        if path.is_symlink() or not path.is_file():
            continue
        with path.open("rb") as stream:
            if stream.read(4) in MAGIC:
                yield path


def version(value):
    parts = tuple(map(int, value.split(".")))
    return parts + (0,) * (3 - len(parts))


def minimum_os(commands):
    """Read the deployment target, never the SDK version or a dylib version."""
    for block in commands.split("Load command "):
        if re.search(r"\bcmd LC_BUILD_VERSION\b", block):
            if not re.search(r"\bplatform (?:1|macos)\b", block, re.I):
                raise ValueError("not a macOS binary")
            match = re.search(r"\bminos ([\d.]+)", block)
        elif "cmd LC_VERSION_MIN_MACOSX" in block:
            match = re.search(r"\bversion ([\d.]+)", block)
        else:
            continue
        if match:
            return match[1]
    raise ValueError("missing macOS deployment target")


def check_binary(path, *, preflight=False):
    commands = subprocess.check_output(
        ["/usr/bin/otool", "-arch", ARCH, "-l", path], text=True
    )
    try:
        target = minimum_os(commands)
    except ValueError as error:
        raise ValueError(f"{path}: {error}") from error
    if version(target) > version(MINIMUM):
        raise ValueError(f"{path}: {ARCH} requires macOS {target}, supported minimum is {MINIMUM}")
    for dependency in re.findall(r"^\s*(?:name|path) (.+?) \(offset \d+\)", commands, re.M):
        if dependency.startswith(("/opt/homebrew/", "/usr/local/")):
            raise ValueError(f"{path}: external dependency {dependency}")
        if not preflight and dependency.startswith("/") and not dependency.startswith(
            ("/usr/lib/", "/System/Library/")
        ):
            raise ValueError(f"{path}: external dependency {dependency}")
    return target


def check_python():
    framework = Path(sys.base_prefix) / "Python"
    if not framework.is_file():
        raise ValueError("Set TABLEDOWN_PYTHON to a venv based on a macOS framework build")
    print(f"{framework}: {ARCH} macOS {check_binary(framework, preflight=True)}")


def is_test_file(name):
    path = Path(name)
    return (
        path.name.startswith(("_testcapi", "_testinternalcapi", "_testlimitedcapi"))
        or "decimaltestdata" in path.parts
    )


def audit(app, *, prepare=False):
    contents = app / "Contents"
    plist = contents / "Info.plist"
    info = plistlib.loads(plist.read_bytes())
    reader = contents / "Resources" / READER_NAME
    if READER_KEY in info or reader.exists():
        if reader.is_symlink() or hashlib.sha256(reader.read_bytes()).hexdigest() != info.get(READER_KEY):
            raise ValueError("Bundled Excel reader does not match the app")
    python = info["PythonInfoDict"]
    short = ".".join(python["PythonLongVersion"].split(".")[:2])
    if prepare:
        if info.get("NSMainNibFile") == "MainMenu":
            del info["NSMainNibFile"]
        python.pop("PythonExecutable", None)
        python["PythonShortVersion"] = short
        plist.write_bytes(plistlib.dumps(info))
    if (info.get("LSMinimumSystemVersion") != MINIMUM
            or info.get("CFBundleLocalizations") != ["ko", "en"]
            or info.get("NSMainNibFile") == "MainMenu"
            or "PythonExecutable" in python or python.get("PythonShortVersion") != short):
        raise ValueError(f"Invalid distribution metadata in {plist}")
    for path in (contents / "Resources").rglob("*"):
        if is_test_file(path):
            raise ValueError(f"Test data in app: {path}")
        if path.suffix == ".zip":
            with zipfile.ZipFile(path) as archive:
                if any(map(is_test_file, archive.namelist())):
                    raise ValueError(f"Test data in archive: {path}")

    files = list(macho_files(app))
    for required in (contents / "MacOS" / info["CFBundleExecutable"],
                     contents / "Frameworks/Python.framework/Versions" / short / "Python",
                     contents / "MacOS/python"):
        if required not in files:
            raise ValueError(f"Missing native component: {required}")
    targets = set()
    for path in files:
        archs = subprocess.check_output(["/usr/bin/lipo", "-archs", path], text=True).split()
        if prepare and ARCH in archs and len(archs) > 1:
            subprocess.run(["/usr/bin/lipo", path, "-thin", ARCH, "-output", path], check=True)
        elif archs != [ARCH]:
            raise ValueError(f"{path}: expected {ARCH}, found {archs}")
        if prepare:
            path.chmod(0o755)
        if path.stat().st_mode & 0o111 != 0o111:
            raise ValueError(f"Missing executable permissions: {path}")
        targets.add(check_binary(path))
    print(f"{len(files)} Mach-O files, {ARCH}, maximum minos {max(targets, key=version)}, app {MINIMUM}")
    return files


def signing_plan(app, files, entitlements, inherit):
    """The bundle signatures cover their own main executables. Sign all children first."""
    contents = app / "Contents"
    main = contents / "MacOS" / plistlib.loads((contents / "Info.plist").read_bytes())["CFBundleExecutable"]
    frameworks = list((contents / "Frameworks").rglob("*.framework"))
    covered = {main.resolve(), *((folder / folder.stem).resolve() for folder in frameworks)}
    for path in sorted(files, key=lambda p: (-len(p.parts), p)):
        if path.resolve() not in covered:
            # Nested MAS interpreters must not carry the app ID (ASC error 90885).
            yield path, inherit if path.parent == contents / "MacOS" else None
    for folder in sorted(frameworks, key=lambda p: (-len(p.parts), p)):
        yield folder, None
    yield app, entitlements


def sign(app, files, identity, entitlements, inherit):
    for path, rights in signing_plan(app, files, entitlements, inherit):
        args = ["/usr/bin/codesign", "--force", "--sign", identity]
        if identity == "-":
            # Local ad-hoc libraries have no team ID for library validation.
            args.append("--timestamp=none")
        else:
            args.extend(["--options", "runtime", "--timestamp"])
        if rights:
            args.extend(["--entitlements", rights])
        subprocess.run([*args, path], check=True)


def verify(app, files, *, distribution=True):
    subprocess.run(["/usr/bin/codesign", "--verify", "--deep", "--strict", app], check=True)
    for path in files:
        # py2app also places extensions under Resources. Verify their signatures independently.
        subprocess.run(["/usr/bin/codesign", "--verify", "--strict", path], check=True)
        if not distribution:
            continue
        details = subprocess.check_output(
            ["/usr/bin/codesign", "-dvv", path], stderr=subprocess.STDOUT, text=True
        )
        if not re.search(r"flags=0x[\da-f]+\([^)]*\bruntime\b", details) or (
            not re.search(r"^Timestamp=.+", details, re.M)
        ):
            raise ValueError(f"{path}: missing hardened runtime or secure timestamp")
    mode = "runtime and secure timestamps" if distribution else "ad-hoc"
    print(f"Verified bundle and {len(files)} individual code signatures ({mode})")


def _compile_reader(app):
    """Compile the app's fixed reader without executing it or opening Excel."""
    from AppKit import NSWorkspace

    if not NSWorkspace.sharedWorkspace().URLForApplicationWithBundleIdentifier_("com.microsoft.Excel"):
        # CI machines without Excel terminology still support source compilation at use time.
        return
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    try:
        from tablemark.excel_reader import compile_document, reader_source

        data = compile_document(reader_source())
    finally:
        sys.path.pop(0)
    contents = app / "Contents"
    (contents / "Resources" / READER_NAME).write_bytes(data)
    plist = contents / "Info.plist"
    info = plistlib.loads(plist.read_bytes())
    info[READER_KEY] = hashlib.sha256(data).hexdigest()
    plist.write_bytes(plistlib.dumps(info))


def build(app):
    check_python()
    if app.name != "Tabledown.app" or app.exists():
        raise ValueError("Build into a fresh staging directory for Tabledown.app")
    with tempfile.TemporaryDirectory() as obj:
        subprocess.run(
            [sys.executable, "setup.py", "py2app", "--bdist-base", obj, "--dist-dir", app.parent],
            env={**os.environ, "COPYFILE_DISABLE": "1", "MACOSX_DEPLOYMENT_TARGET": MINIMUM},
            check=True,
        )
    _compile_reader(app)
    subprocess.run(["/usr/bin/xattr", "-cr", app], check=True)
    audit(app, prepare=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=["check-python", "build", "prepare", "sign", "verify"])
    parser.add_argument("--identity")
    parser.add_argument("--entitlements", type=Path)
    parser.add_argument("--inherit", type=Path)
    parser.add_argument("app", nargs="?", type=Path)
    args = parser.parse_args()
    if args.action == "check-python":
        check_python()
        return
    if not args.app:
        parser.error("missing app path")
    if args.action == "build":
        build(args.app)
        return
    files = audit(args.app, prepare=args.action == "prepare")
    if args.action == "sign":
        if not args.identity:
            parser.error("sign needs --identity")
        sign(args.app, files, args.identity, args.entitlements, args.inherit)
    if args.action in {"sign", "verify"}:
        verify(args.app, files, distribution=args.identity != "-")


if __name__ == "__main__":
    try:
        main()
    except ValueError as error:
        sys.exit(str(error))

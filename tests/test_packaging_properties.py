"""Exercise packaging decisions in temporary directories, without accounts or signing identities."""

import os
from pathlib import Path
import plistlib
import runpy
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch
import xml.etree.ElementTree as ET

from hypothesis import example, given, settings, strategies as st

from scripts import macos_bundle
from windows.tabledown_windows import startup_task
from windows.tools import verify_release

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"


def executable(path, body):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("#!/bin/sh\nset -eu\n" + body + "\n", encoding="utf-8")
    path.chmod(0o755)


class PackageProperties(unittest.TestCase):
    @given(st.lists(st.integers(0, 99), min_size=1, max_size=3))
    def test_app_store_build_number_is_independent_of_the_marketing_version(self, parts):
        """2ae9247, 6504faf, 7c1eec7. Re-uploads preserve the train and use the supplied build."""
        from tablemark import __version__

        build = ".".join(map(str, parts))
        setup = Mock()
        with (
            patch.dict(sys.modules, setuptools=SimpleNamespace(setup=setup, find_packages=Mock())),
            patch.dict(os.environ, TABLEDOWN_BUILD=build),
        ):
            runpy.run_path(str(ROOT / "setup.py"))
        plist = setup.call_args.kwargs["options"]["py2app"]["plist"]
        self.assertEqual(plist["CFBundleShortVersionString"], __version__)
        self.assertEqual(plist["CFBundleVersion"], build)
        self.assertEqual(plist["LSMinimumSystemVersion"], "15.0")
        self.assertEqual(plist["CFBundleLocalizations"], ["ko", "en"])
        self.assertEqual(plist["CFBundleSupportedPlatforms"], ["MacOSX"])
        self.assertTrue(plist["LSApplicationCategoryType"].startswith("public.app-category."))

    @unittest.skipUnless(sys.platform == "darwin", "requires PlistBuddy")
    @given(
        st.text(alphabet="abc XYZ012", min_size=1, max_size=10),
        st.sampled_from(["com.apple.application-identifier", "application-identifier"]),
        st.integers(1, 4),
    )
    @settings(max_examples=10, deadline=None)
    def test_profile_lookup_and_per_executable_entitlements(self, name, key, helpers):
        """53c9ecc, fa9735d, 2ae9247. Exercise the real shell functions with simulated identity tools."""
        # Load just the declarations. The remainder is the real signing/upload entry point.
        script = (SCRIPTS / "build_app_store.sh").read_text()
        functions = script[script.index("find_identity()") : script.index("\nAPP_SIGN_IDENTITY=")]
        with TemporaryDirectory() as folder:
            work = Path(folder)
            contents = work / "Test.app" / "Contents"
            plist = contents / "Info.plist"
            main = "Main-" + name
            binaries = [
                contents / "MacOS" / main,
                *(contents / "MacOS" / f"helper {i}" for i in range(helpers)),
                contents / "Frameworks" / "module.so",
            ]
            for path in binaries:
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(bytes.fromhex("cffaedfe"))
            plist.write_bytes(plistlib.dumps({"CFBundleExecutable": main}))
            profile = work / "test profile"
            identifier = "TEST.com.tabledown.app"
            profile.write_bytes(plistlib.dumps({"Entitlements": {key: identifier}}))
            harness = 'security() { cat "$4"; }\nprofile_app_id "$1"'
            full = ROOT / "entitlements/mac-app-store.plist"
            inherit = ROOT / "entitlements/mac-app-store-inherit.plist"
            profile_id = subprocess.check_output(
                ["/bin/bash", "-eu", "-c", functions + harness, "test", profile], text=True
            ).strip()
            self.assertEqual(profile_id, identifier)
            app = contents.parent
            framework = contents / "Frameworks" / "Python.framework"
            binary = framework / "Versions" / "3.12" / "Python"
            binary.parent.mkdir(parents=True)
            binary.write_bytes(bytes.fromhex("cffaedfe"))
            (framework / "Python").symlink_to("Versions/3.12/Python")
            nested = binary.parent / "inside.dylib"
            nested.write_bytes(bytes.fromhex("cafebabe"))
            files = list(macos_bundle.macho_files(app))
            with patch.object(macos_bundle.subprocess, "run") as call:
                macos_bundle.sign(app, reversed(files), "identity", full, inherit)
            signed = {}
            for invocation in call.call_args_list:
                args = invocation.args[0]
                self.assertIn("--timestamp", args)
                self.assertEqual(args[args.index("--options") + 1], "runtime")
                signed[args[-1]] = (
                    plistlib.loads(args[args.index("--entitlements") + 1].read_bytes())
                    if "--entitlements" in args
                    else {}
                )
            self.assertEqual(set(signed), {*binaries[1:], framework, nested, app})
            self.assertEqual(list(signed)[-2:], [framework, app])
            self.assertEqual(list(signed), [p for p, _ in macos_bundle.signing_plan(app, files, full, inherit)])
            self.assertEqual(len(signed), call.call_count)
            self.assertIn("com.apple.application-identifier", signed[app])
            self.assertNotIn("keychain-access-groups", signed[app])
            for path in binaries[1:-1]:
                self.assertEqual(
                    signed[path], {"com.apple.security.app-sandbox": True, "com.apple.security.inherit": True}
                )
            self.assertEqual(signed[binaries[-1]], {})

    def test_macos_deployment_and_external_library_guards(self):
        header = "Load command 5\n cmd LC_BUILD_VERSION\n platform 1\n minos "
        legacy = "Load command 1\n cmd LC_VERSION_MIN_MACOSX\n version 10.13\n sdk 26.1"
        self.assertEqual(macos_bundle.minimum_os(legacy), "10.13")
        for target in ("11.0", "15.0", "15.0.0"):
            with patch.object(subprocess, "check_output", return_value=header + target + "\n sdk 27.0"):
                self.assertEqual(macos_bundle.check_binary("lib.so"), target)
        for invalid in ("", "cmd LC_VERSION_MIN_IPHONEOS\n version 11.0",
                        header.replace("platform 1", "platform 2") + "14.0",
                        header + "15.0.1", header + "15.1", header + "26.0",
                        header + "11.0\n path /opt/homebrew/lib (offset 12)",
                        legacy + "\n name /Users/test/lib.dylib (offset 24)"):
            with self.subTest(invalid=invalid), patch.object(subprocess, "check_output", return_value=invalid):
                with self.assertRaises(ValueError):
                    macos_bundle.check_binary("lib.so")

    def test_signing_verification_rejects_unsigned_resources_or_missing_timestamp(self):
        for details in ("Timestamp=now", "flags=0x10000(runtime)", ""):
            with patch.object(subprocess, "run"), patch.object(subprocess, "check_output", return_value=details):
                with self.assertRaises(ValueError):
                    macos_bundle.verify("Main.app", ["module.so"])

    @unittest.skipUnless(sys.platform == "darwin", "macOS distribution script")
    def test_each_dmg_verification_failure_aborts_distribution(self):
        """5488380. Vary the failing step and assert that later release steps never execute."""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            script = root / "scripts/build_dmg.sh"
            script.parent.mkdir()
            shutil.copyfile(SCRIPTS / script.name, script)
            executable(root / ".venv/bin/python", "mkdir -p dist/Tabledown.app/Contents")
            # Each command runs only against the test tree. No calls to system signing or notarization.
            stubs = root / "stubs"
            stubs.write_text(
                r"""
trace() {
  echo "$1" >> "$TRACE"
  [[ "$1" != "$FAIL_AT" ]]
}
ditto() { if [[ "$1" == --noextattr ]]; then mkdir -p "$4/Contents"; else touch "${@: -1}"; fi; }
xattr() { :; }
function /usr/bin/codesign {
  if [[ "${@: -1}" == *.dmg ]]; then
    if [[ "$1" == --verify ]]; then trace verify; else trace sign; fi
  fi
}
hdiutil() { touch "${@: -1}"; }
xcrun() { if [[ "$*" == *".dmg"* ]]; then trace "$2"; fi; }
spctl() { trace gatekeeper; }
shasum() { trace checksums; }
""",
                encoding="utf-8",
            )
            stages = ["sign", "verify", "submit", "staple", "validate", "gatekeeper", "checksums"]
            for failure in [*stages[:-1], "none"]:
                trace = root / "calls"
                trace.write_text("")
                env = {
                    "PATH": "/usr/bin:/bin",
                    "BASH_ENV": str(stubs),
                    "TRACE": str(trace),
                    "APP_SIGN_IDENTITY": "test-only",
                    "FAIL_AT": failure,
                }
                result = subprocess.run(["/bin/bash", str(script)], env=env, capture_output=True)
                self.assertEqual(result.returncode == 0, failure == "none", result.stderr)
                expected = stages if failure == "none" else stages[: stages.index(failure) + 1]
                self.assertEqual(trace.read_text().splitlines(), expected)

    @unittest.skipUnless(os.name == "posix" and shutil.which("pwsh"), "POSIX stub SDK and PowerShell 7")
    @given(
        st.lists(st.integers(0, 250), min_size=1, max_size=3),
        st.sampled_from(["ok", "icon", "freeze", "assets"]),
    )
    @example([0, 3, 4], "ok")
    @example([1, 2], "freeze")
    @settings(max_examples=10, deadline=None)
    def test_msix_uses_windows_version_and_stops_on_build_failure(self, parts, failure):
        """4d299c6, 9ec27a3, 7be5ba5. Exercise both PS1 scripts against an existing stale onedir."""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            win = root / "windows"
            shutil.copytree(ROOT / "windows/packaging", win / "packaging")
            for script in ("build_windows.ps1", "build_msix.ps1"):
                shutil.copyfile(ROOT / "windows" / script, win / script)
            (win / "dist/Tabledown-Windows").mkdir(parents=True)
            (win / "dist/Tabledown-Windows/stale.exe").touch()
            version = ".".join(map(str, parts))
            (win / "tabledown_windows").mkdir()
            (win / "tabledown_windows/__init__.py").write_text(f"__version__ = '{version}'")
            # Run the actual version probe using the project's interpreter location.
            executable(
                win / ".venv/Scripts/python.exe",
                r"""
case "$1" in
  -c) exec "$TEST_PYTHON" "$@" ;;
  *make_icon.py) stage=icon ;;
  -m) stage=freeze ;;
  *make_msix_assets.py) stage=assets ;;
  *) exit 90 ;;
esac
echo "$stage" >> "$TRACE"
[ "$stage" != "$FAIL_AT" ]""",
            )
            executable(root / "bin/makeappx.exe", 'echo pack >> "$TRACE"')
            trace = root / "calls"
            env = dict(
                os.environ,
                TRACE=str(trace),
                FAIL_AT=failure,
                TEST_PYTHON=sys.executable,
                PATH=str(root / "bin") + os.pathsep + os.environ["PATH"],
            )
            result = subprocess.run(
                ["pwsh", "-NoProfile", "-File", str(win / "build_msix.ps1")],
                env=env,
                text=True,
                capture_output=True,
            )
            self.assertEqual(result.returncode == 0, failure == "ok", result.stderr)
            stages = ["icon", "freeze", "assets", "pack"]
            self.assertEqual(
                trace.read_text().splitlines(),
                stages if failure == "ok" else stages[: stages.index(failure) + 1],
            )
            if failure == "ok":
                manifest = ET.parse(win / "dist/msix-staging/AppxManifest.xml")
                identity = manifest.find("{*}Identity")
                self.assertEqual(identity.get("Version"), ".".join(map(str, (parts + [0] * 3)[:3])) + ".0")

    @given(st.binary(max_size=128), st.binary(max_size=128), st.binary(max_size=128), st.booleans())
    def test_verification_report_hashes_only_artifacts_for_this_distribution(
        self, exe_zip, msix, cert, store
    ):
        """5cb5ade. Store submissions do not produce the development certificate."""
        import hashlib
        from windows.tools.verify_release import artifact_checksums

        with TemporaryDirectory() as folder:
            root = Path(folder)
            contents = {"portable.zip": exe_zip, "app.msix": msix}
            if not store:
                contents["Tabledown-dev.cer"] = cert
            for name, data in contents.items():
                (root / name).write_bytes(data)
            report = artifact_checksums(root / "portable.zip", root / "app.msix", store=store)
            self.assertEqual(
                report,
                {
                    name: {"sha256": hashlib.sha256(data).hexdigest(), "bytes": len(data)}
                    for name, data in contents.items()
                },
            )

    @given(st.integers(0, 30))
    def test_packaged_verifier_polls_only_the_marker_until_conversion_finishes(self, delay):
        """5dbf85a. Polling all clipboard data can trigger delayed Excel HTML reads."""
        from windows.tools import verify_release as release

        marker = Mock(side_effect=[False] * delay + [True])
        clip = SimpleNamespace(has_generated_marker=marker)
        process = Mock()
        process.poll.return_value = None
        with (
            patch.dict(sys.modules, {"tabledown_windows.win_clipboard": clip}),
            patch.object(release.time, "sleep"),
        ):
            release.wait_for_conversion("timeout", process)
        self.assertEqual(marker.call_count, delay + 1)

    @unittest.skipUnless(
        os.environ.get("TABLEDOWN_TEST_PUBLIC_RELEASE") == "1", "opt-in public GitHub release check"
    )
    def test_download_links_resolve_to_published_assets_in_each_readme(self):
        """1cf00e8, c546982. The release selected by each download link must actually carry its asset."""
        import json
        import re
        from urllib.request import urlopen

        base = "https://github.com/yooongZa/tabledown/releases/"
        api = "https://api.github.com/repos/yooongZa/tabledown/releases/"
        releases = {}
        for path in (ROOT / "README.md", ROOT / "README.en.md"):
            links = dict(re.findall(r"\[(DMG|Windows ZIP)\]\(([^)]+)\)", path.read_text(encoding="utf-8")))
            self.assertEqual(set(links), {"DMG", "Windows ZIP"})
            for platform, link in links.items():
                self.assertTrue(link.startswith(base), link)
                route = link[len(base) :]
                if route.startswith("latest/download/"):
                    endpoint, asset = "latest", route.split("/")[-1]
                elif route.startswith("download/"):
                    _, tag, asset = route.split("/")
                    endpoint = "tags/" + tag
                else:
                    self.assertTrue(route.startswith("tag/"), route)
                    endpoint, asset = "tags/" + route[4:], None
                if endpoint not in releases:
                    with urlopen(api + endpoint, timeout=15) as response:
                        releases[endpoint] = json.load(response)
                assets = {
                    a["name"] for a in releases[endpoint]["assets"] if a["state"] == "uploaded" and a["size"]
                }
                if asset:
                    self.assertIn(asset, assets)
                else:
                    self.assertTrue(any(name.endswith(".zip") for name in assets))

    @given(st.text(alphabet="abc 한글🙂", min_size=1, max_size=30), st.booleans())
    def test_portable_startup_check_matches_the_actual_winrt_diagnostic(self, detail, no_identity):
        """c86ceb5. An unpackaged process can import WinRT but lacks package identity."""
        # Import WinRT once outside the timed examples. Keep the same deadline
        # for each diagnostic and its package-identity assertion.
        records = ["windows Excel formula hotkey registered", "windows global hotkey registered"]
        code = -2147023728 if no_identity else 5

        async def unavailable(_):
            raise OSError(f"[WinError {code}] {detail}")

        with (
            patch.object(startup_task, "StartupTask", object()),
            patch.object(startup_task, "_task_state", unavailable),
            patch.object(startup_task, "log", records.append),
        ):
            self.assertIsNone(startup_task.current_state())

        def logs():
            return "\n".join(records)

        if no_identity:
            verify_release.verify_startup(logs, None)
        else:
            with self.assertRaises(AssertionError):
                verify_release.verify_startup(logs, None)

    @given(
        st.integers(0, 5000),
        st.sampled_from(["tabledown_windows.app", "tablemark.converter", "tablemark.excel_formula", None]),
    )
    def test_packaged_source_verification_detects_stale_modules_and_ignores_mac_only_files(
        self, version, stale
    ):
        """f3a2b67, 9ec27a3. Compare shipped bytecode to source even when build paths differ."""
        from windows.tools.verify_release import verify_bundled_sources

        files = {
            "windows/tabledown_windows/app.py": "tabledown_windows.app",
            "tablemark/converter/__init__.py": "tablemark.converter",
            "tablemark/converter/table_xml.py": "tablemark.converter.table_xml",
            **{
                f"tablemark/{n}.py": f"tablemark.{n}"
                for n in ("excel_table", "excel_formula", "web_clipboard")
            },
        }
        with TemporaryDirectory() as folder:
            root = Path(folder)
            archive = {}
            for path, name in files.items():
                source = root / path
                source.parent.mkdir(parents=True, exist_ok=True)
                source.write_text(f"def build():\n    return {version}\n")
                frozen = f"def build():\n    return {version + (name == stale)}\n"
                archive[name] = compile(frozen, f"runner/{path}", "exec", dont_inherit=True)
            (root / "tablemark/app.py").write_text("import AppKit")
            pyz = SimpleNamespace(extract=archive.__getitem__)
            if stale:
                with self.assertRaisesRegex(AssertionError, stale):
                    verify_bundled_sources(pyz, root)
            else:
                self.assertEqual(set(verify_bundled_sources(pyz, root)), set(archive))

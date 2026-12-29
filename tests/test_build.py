import os
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path


class BuildScriptTests(unittest.TestCase):
    def test_build_replaces_output_only_after_success(self):
        script = Path(__file__).resolve().parents[1] / "build-windows.ps1"
        with tempfile.TemporaryDirectory() as directory:
            fixture = Path(directory)
            shutil.copy2(script, fixture / script.name)
            (fixture / "default.css").write_text("default", encoding="utf-8")
            (fixture / "enhance-website.css").write_text("enhanced", encoding="utf-8")
            env = os.environ.copy()
            env["TEST_BUILD_SCRIPT"] = str(fixture / script.name)
            command = r"""
function python {
    if ($args -notcontains '--onefile-tempdir-spec={CACHE_DIR}\AutoWebCapture\payload') {
        throw 'Missing onefile cache configuration.'
    }
    if ($args -notcontains '--include-data-files=app.ico=app.ico' -or
        $args -notcontains '--windows-icon-from-ico=app.ico') {
        throw 'Missing application icon configuration.'
    }
    if ($env:TEST_BUILD_FAIL -eq '1') {
        $global:LASTEXITCODE = 1
        return
    }
    $arg = $args | Where-Object { $_ -like '--output-dir=*' } | Select-Object -First 1
    $dir = $arg.Substring('--output-dir='.Length)
    [System.IO.File]::WriteAllText((Join-Path $dir 'AutoWebCapture.exe'), $env:TEST_BUILD_VERSION)
    $global:LASTEXITCODE = 0
}
$env:TEST_BUILD_VERSION = 'first'
& $env:TEST_BUILD_SCRIPT
$css = Join-Path (Split-Path $env:TEST_BUILD_SCRIPT) 'build\default.css'
$enhancedCss = Join-Path (Split-Path $env:TEST_BUILD_SCRIPT) 'build\enhance-website.css'
if (-not (Test-Path -LiteralPath $css) -or [System.IO.File]::ReadAllText($css) -ne 'default') {
    throw 'Default stylesheet was not copied.'
}
if (-not (Test-Path -LiteralPath $enhancedCss) -or [System.IO.File]::ReadAllText($enhancedCss) -ne 'enhanced') {
    throw 'Enhanced stylesheet was not copied.'
}
[System.IO.File]::WriteAllText($css, 'customized')
[System.IO.File]::WriteAllText($enhancedCss, 'customized enhanced')
$env:TEST_BUILD_VERSION = 'second'
& $env:TEST_BUILD_SCRIPT
$env:TEST_BUILD_FAIL = '1'
try {
    & $env:TEST_BUILD_SCRIPT
    throw 'The failing build unexpectedly succeeded.'
} catch {
    if ($_.Exception.Message -ne 'Nuitka compilation failed.') { throw }
}
$global:LASTEXITCODE = 0
"""
            result = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", command],
                capture_output=True, text=True, env=env, timeout=30,
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            build = fixture / "build"
            self.assertEqual((build / "AutoWebCapture.exe").read_text(), "second")
            self.assertEqual((build / "default.css").read_text(), "customized")
            self.assertEqual((build / "enhance-website.css").read_text(), "customized enhanced")
            self.assertEqual(
                {path.name for path in build.iterdir()},
                {"AutoWebCapture.exe", "default.css", "enhance-website.css"},
            )


if __name__ == "__main__":
    unittest.main()

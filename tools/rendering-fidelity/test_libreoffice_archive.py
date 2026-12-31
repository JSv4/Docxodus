"""The measurement host installs LibreOffice from the cached archive without contacting the archive server,
and never installs an archive whose signature does not verify.

The install step runs as GitHub Actions runs it, with stub executables for the network, gpg and the install.
"""
import os
from pathlib import Path
import re
import subprocess
import tempfile
import unittest
from unittest import mock

import test_background_build as steps

GITHUB = steps.WORKFLOW.parents[1]
ACTION = GITHUB / 'actions' / 'fidelity-measurement-host' / 'action.yml'
INSTALL = 'Install signed LibreOffice 25.8.7.3 reference runtime'
FINGERPRINT = 'C2839ECAD9408FBE9531C3E9F434A1EFAFEEAEA3'
STUBS = {
    # The URL is the https argument that is not a protocol list; the archive server answers $SERVED.
    'curl': '''while [ $# -gt 0 ]; do case "$1" in -o) out=$2; shift;; https://*) url=$1;; esac; shift; done
echo "fetch $url" >> "$CALLS"
case "$url" in *documentfoundation*) [ -n "$SERVED" ] || exit 22;; esac
echo "$SERVED" > "$out"''',
    # An archive verifies only when it is the genuine one.
    'gpg': '''for last; do :; done
case "$*" in
  *--verify*) grep -qx genuine "$last";;
  *--fingerprint*) echo "fpr:::::::::%s:";;
esac''' % FINGERPRINT,
    'tar': 'echo "extract" >> "$CALLS"',
    'sudo': ':',
    'soffice': ':',
}


@unittest.skipUnless(steps.BASH, 'needs bash')
class LibreOfficeArchive(unittest.TestCase):
    def install(self, cached, served):
        """Runs the install step; returns its exit code, the archive-server fetches, and whether it extracted."""
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            bin_dir, archive_dir = root / 'bin', root / 'home' / '.cache' / 'libreoffice-archive'
            for d in (bin_dir, root / 'home', root / 'temp'):
                d.mkdir()
            for name, body in STUBS.items():
                (bin_dir / name).write_text(f'#!/bin/bash\n{body}\n', newline='\n')
                (bin_dir / name).chmod(0o755)
            if cached:
                archive_dir.mkdir(parents=True)
                for name in ('libreoffice.tar.gz', 'libreoffice.tar.gz.asc'):
                    (archive_dir / name).write_text(cached + '\n', newline='\n')
            calls = root / 'calls'
            calls.touch()
            env = dict(os.environ, PATH=f'{bin_dir}{os.pathsep}{os.environ["PATH"]}', HOME=str(root / 'home'),
                       RUNNER_TEMP=str(root / 'temp'), BENCH_LIBREOFFICE=str(bin_dir / 'soffice'),
                       CALLS=str(calls), SERVED=served)
            with mock.patch.object(steps, 'WORKFLOW', ACTION):
                script = steps.run_block(INSTALL)
            code = subprocess.run([steps.BASH, '--noprofile', '--norc', '-eo', 'pipefail', '-c', script],
                                  env=env, capture_output=True, text=True, timeout=30).returncode
            log = calls.read_text().splitlines()
            return code, sum('documentfoundation' in line for line in log), 'extract' in log

    def test_a_cached_archive_installs_while_the_archive_server_is_down(self):
        self.assertEqual(self.install(cached='genuine', served=''), (0, 0, True))

    def test_without_a_cached_archive_it_downloads_the_archive_and_signature(self):
        self.assertEqual(self.install(cached='', served='genuine'), (0, 2, True))

    def test_a_cached_archive_that_does_not_verify_is_downloaded_again(self):
        self.assertEqual(self.install(cached='tampered', served='genuine'), (0, 2, True))

    def test_an_archive_that_never_verifies_is_not_extracted(self):
        for cached in ('', 'tampered'):
            with self.subTest(cached=cached):
                code, _, extracted = self.install(cached=cached, served='tampered')
                self.assertNotEqual(code, 0)
                self.assertFalse(extracted)

    def test_it_shares_the_visual_parity_cache_entry(self):
        # A cache entry is found only by the same key and the same literal path.
        def entries(path):
            return set(re.findall(r'path: (\S*libreoffice-archive)\n\s+key: (\S+)', path.read_text(encoding='utf-8')))
        self.assertEqual(len(entries(ACTION)), 1)
        self.assertEqual(entries(ACTION), entries(GITHUB / 'workflows' / 'visual-parity.yml'))


if __name__ == '__main__':
    unittest.main()

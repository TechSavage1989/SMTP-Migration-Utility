"""Rejects unexpected files in the repository root (docs/REPOSITORY_STANDARDS.md, section 3).

    python scripts/check_layout.py              # check this checkout
    python scripts/check_layout.py --self-test  # prove the check fails on clutter

Works with or without .git: it uses `git ls-files` when available, otherwise the
files on disk minus build output. To add a genuinely needed root file, add it to
ALLOWED below in the same pull request and record why in AGENTS.md.
"""
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile

ALLOWED = {
    'README.md', 'AGENTS.md', 'CLAUDE.md', 'DEVELOPMENT_HANDOFF.md', 'VERSION', 'go.mod',
    '.gitignore', '.gitattributes', '.github', 'src', 'tests', 'scripts', 'docs',
}
# Build output and local files that are never committed (see .gitignore).
IGNORED_ON_DISK = {'.git', 'dist', 'out', '.vscode', '.idea'}
# Files that must exist for the build and the docs.
REQUIRED = [
    'README.md', 'AGENTS.md', 'CLAUDE.md', 'DEVELOPMENT_HANDOFF.md', 'VERSION', 'go.mod',
    'docs/REPOSITORY_STANDARDS.md', 'src/main.go', 'src/app/Start-SmtpMigrationGui.ps1',
    'src/app/AppUpdates.ps1', 'scripts/build.ps1', 'scripts/build_resources.py',
]
# Images may only be PNGs under docs/images.
BINARY_SUFFIXES = {'.exe', '.dll', '.zip', '.msi', '.syso', '.7z', '.pdb'}


def tracked_files(root):
    if (root / '.git').exists():
        try:
            out = subprocess.run(['git', 'ls-files'], cwd=root, capture_output=True, text=True, check=True).stdout
            return [l for l in out.splitlines() if l]
        except (OSError, subprocess.CalledProcessError):
            pass
    files = []
    for dirpath, dirnames, filenames in os.walk(root):
        rel = pathlib.Path(dirpath).relative_to(root)
        if rel == pathlib.Path('.'):
            dirnames[:] = [d for d in dirnames if d not in IGNORED_ON_DISK]
        for f in filenames:
            p = (rel / f).as_posix()
            if p.endswith('.syso'):
                continue  # generated during a local build
            files.append(p)
    return files


def check(root):
    problems = []
    files = tracked_files(root)
    roots = {f.split('/')[0] for f in files}
    for name in sorted(roots - ALLOWED):
        problems.append(f'unexpected root entry: {name}')
    present = set(files)
    for req in REQUIRED:
        if req not in present:
            problems.append(f'missing required file: {req}')
    for f in files:
        suffix = pathlib.PurePosixPath(f).suffix.lower()
        if suffix in BINARY_SUFFIXES:
            problems.append(f'binary or archive must not be committed: {f}')
        if suffix in {'.png', '.jpg', '.jpeg', '.gif'} and not f.startswith('docs/images/'):
            problems.append(f'images belong in docs/images/: {f}')
        if suffix in {'.jpg', '.jpeg', '.gif'}:
            problems.append(f'use PNG for docs images: {f}')
    claude = root / 'CLAUDE.md'
    if claude.exists() and '@AGENTS.md' not in claude.read_text(encoding='utf-8'):
        problems.append('CLAUDE.md must import @AGENTS.md')
    return problems


def self_test(root):
    with tempfile.TemporaryDirectory() as tmp:
        copy = pathlib.Path(tmp) / 'repo'
        shutil.copytree(root, copy, ignore=shutil.ignore_patterns('.git', 'dist', 'out'))
        if check(copy):
            print('self-test: the clean copy should pass but failed:', check(copy))
            return 1
        (copy / 'notes-old.txt').write_text('clutter')
        if not any('unexpected root entry: notes-old.txt' in p for p in check(copy)):
            print('self-test: an unapproved root file was NOT rejected')
            return 1
        (copy / 'notes-old.txt').unlink()
        (copy / 'src' / 'tool.exe').write_bytes(b'MZ')
        if not any('tool.exe' in p for p in check(copy)):
            print('self-test: a committed binary was NOT rejected')
            return 1
    print('self-test passed: clean tree passes, clutter and binaries are rejected')
    return 0


if __name__ == '__main__':
    repo = pathlib.Path(__file__).resolve().parent.parent
    if '--self-test' in sys.argv:
        sys.exit(self_test(repo))
    found = check(repo)
    for p in found:
        print('ERROR:', p)
    if not found:
        print('layout OK')
    sys.exit(1 if found else 0)

"""Was this code already tested? (AGENTS.md: never re-run tests on unchanged code.)

Prints the URL of a successful CI run whose code fingerprint matches HEAD and
exits 0, or exits 1 when there is none. The fingerprint covers every tracked
file except documentation (docs/ and *.md) and the release and branch-cleanup
workflows, which CI does not run, so a docs-only change, such as new
README screenshots, reuses the earlier result instead of testing again.

    python scripts/tested_before.py --repo OWNER/NAME [--workflow ci.yml] [--exclude-run ID]
    python scripts/tested_before.py --fingerprint [REV]

Needs git and the gh CLI (GH_TOKEN) for the run search.
"""
import hashlib
import json
import subprocess
import sys


def git(*args):
    return subprocess.run(['git', *args], capture_output=True, text=True, check=True).stdout


# Files CI does not exercise: documentation, and workflows that CI never runs.
NOT_TESTED = {'.github/workflows/release.yml', '.github/workflows/delete-merged-branches.yml', 'scripts/tested_before.py'}


def is_doc(path):
    return path.startswith('docs/') or path.lower().endswith('.md') or path in NOT_TESTED


def fingerprint(rev='HEAD'):
    lines = []
    for line in git('ls-tree', '-r', rev).splitlines():
        meta, path = line.split('\t', 1)
        if not is_doc(path):
            lines.append(f'{meta}\t{path}')
    return hashlib.sha256('\n'.join(sorted(lines)).encode()).hexdigest()


def main(argv):
    if '--fingerprint' in argv:
        rest = [a for a in argv if not a.startswith('--')]
        print(fingerprint(rest[0] if rest else 'HEAD'))
        return 0
    repo = argv[argv.index('--repo') + 1]
    workflow = argv[argv.index('--workflow') + 1] if '--workflow' in argv else 'ci.yml'
    exclude = argv[argv.index('--exclude-run') + 1] if '--exclude-run' in argv else ''
    want = fingerprint('HEAD')
    out = subprocess.run(['gh', 'api', f'repos/{repo}/actions/workflows/{workflow}/runs?status=success&per_page=30'],
                         capture_output=True, text=True, check=True).stdout
    seen = set()
    for run in json.loads(out).get('workflow_runs', []):
        sha = run['head_sha']
        if str(run['id']) == exclude or sha in seen:
            continue
        seen.add(sha)
        if subprocess.run(['git', 'cat-file', '-e', f'{sha}^{{commit}}'], capture_output=True).returncode != 0:
            if subprocess.run(['git', 'fetch', '--quiet', '--depth=1', 'origin', sha], capture_output=True).returncode != 0:
                continue
        if fingerprint(sha) == want:
            print(run['html_url'])
            return 0
    return 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))

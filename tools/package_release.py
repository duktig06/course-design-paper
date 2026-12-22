"""Create a user-installable archive from a fixed list. No uploads, no overwrites."""
import argparse
import hashlib
import io
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
NAME = 'course-design-paper'
sys.path.insert(0, str(ROOT / 'scripts'))
from _version import VERSION as SSOT_VERSION  # noqa: E402
from compat_harness import PACKAGE_FILES as FILES  # noqa: E402


def _check_gitignore_allows_all():
    gi = (ROOT/'.gitignore').read_text('utf-8').splitlines()
    allow = [line[1:].lstrip('/') for line in gi if line.startswith('!')]
    import fnmatch
    for rel in FILES:
        if not any(fnmatch.fnmatch(rel, pat) for pat in allow):
            raise ValueError(f'{rel} 未被 .gitignore 允许列表收录，推送 GitHub 时会被忽略')


def _check_version_ssot():
    version = SSOT_VERSION
    skill_ver = re.search(r'^  version: "(\d+\.\d+\.\d+)"$', (ROOT/'SKILL.md').read_text('utf-8'), re.M)
    if not skill_ver or skill_ver.group(1) != version:
        raise ValueError(f'SKILL.md 版本与 scripts/_version.py ({version}) 不一致')
    for rel in ('scripts/cite.py', 'scripts/evidence.py', 'scripts/report.py'):
        txt = (ROOT/rel).read_text('utf-8')
        if '_version' not in txt:
            raise ValueError(f'{rel} 尚未引用 scripts/_version.py')
    html_txt = (ROOT/'docs/index.html').read_text('utf-8')
    if f'v{version}' not in html_txt:
        raise ValueError(f'docs/index.html 版本徽章未同步为 v{version}')
    bug_tpl = (ROOT/'.github/ISSUE_TEMPLATE/bug_report.yml').read_text('utf-8')
    if f'v{version}' not in bug_tpl:
        raise ValueError(f'.github/ISSUE_TEMPLATE/bug_report.yml 示例版本未同步为 v{version}')
    return version


def build():
    _check_gitignore_allows_all()
    version = _check_version_ssot()
    buf = io.BytesIO()
    with ZipFile(buf, 'w') as package:
        for rel in sorted(FILES):
            src = ROOT/rel
            if src.resolve() != src or not src.is_file():
                raise ValueError(f'Expected a regular file at {rel}')
            data = src.read_bytes()
            if rel.endswith('.py'):
                compile(data, rel, 'exec')
            item = ZipInfo(f'{NAME}/{rel}')
            item.create_system = 3
            item.external_attr = 0o100644 << 16
            package.writestr(item, data, compress_type=ZIP_DEFLATED, compresslevel=9)
    return f'{NAME}-v{version}.zip', buf.getvalue()


def verify(payload):
    with TemporaryDirectory(prefix='安装 测试 ') as work:
        with ZipFile(io.BytesIO(payload)) as package:
            if package.testzip() or sorted(package.namelist()) != sorted(f'{NAME}/{p}' for p in FILES):
                raise ValueError('Archive content mismatch')
            package.extractall(work)
        root = Path(work)/NAME
        def execute(*args):
            subprocess.run([sys.executable, '-B', '-X', 'utf8', *args], cwd=root,
                           check=True, timeout=180)
        execute('scripts/compat_harness.py', '--summary')
        execute('scripts/run.py', 'setup', '--check')
        execute('scripts/run.py', 'presets', 'list')
        execute('scripts/selftest.py')
        execute('scripts/run.py', 'init', '--from-md', 'examples/quickstart.md',
                '--type', '实验报告', '--output', '../demo.json')
        execute('scripts/run.py', 'report', '../demo.json', '../demo.docx', '--draft-only')
        execute('scripts/run.py', 'compliance', '../demo.docx', '--format', 'md', '--output', '../compliance.md')
        if not (root.parent/'demo.docx').is_file() or not (root.parent/'compliance.md').is_file():
            raise RuntimeError('Missing demo.docx or compliance.md')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--out', type=Path, default=ROOT/'dist')
    dest = ap.parse_args().out
    name, payload = build()
    verify(payload)
    dest.mkdir(parents=True, exist_ok=True)
    archive = dest/name
    checksum = dest/(name+'.sha256')
    if archive.exists() or checksum.exists():
        ap.error('Output exists. Choose an empty directory with --out.')
    line = hashlib.sha256(payload).hexdigest()+'  '+name+'\n'
    with archive.open('xb') as f:
        f.write(payload)
    with checksum.open('x', encoding='utf-8', newline='\n') as f:
        f.write(line)
    print(line, end='')


if __name__ == '__main__':
    main()

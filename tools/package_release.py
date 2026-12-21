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
FILES = (
    'SKILL.md', 'README.md', '使用说明.md', '网页AI通用提示词.md', 'LICENSE', 'SECURITY.md',
    'CONTRIBUTING.md', 'CHANGELOG.md',
    'agents/openai.yaml', 'examples/quickstart.md', 'examples/complete.json',
    'examples/验收报告.md', 'examples/preview.png', 'examples/banner.jpg', 'scripts/requirements.txt',
    'scripts/capture.cjs',
    *(f'references/{name}.md' for name in
      'citation evidence presets quality runtime teacher tools workbench writing'.split()),
    *(f'scripts/{name}.py' for name in (
        'audit check_all citation_tokens cite compat_harness compliance_report diagram doctor '
        'eval_suite evidence init_draft manuscript native presets preview quality report run '
        'selftest session setup_env sources teacher template').split()),
)


def _check_gitignore_allows_all():
    gi = (ROOT/'.gitignore').read_text('utf-8').splitlines()
    allow = [line[1:].lstrip('/') for line in gi if line.startswith('!')]
    import fnmatch
    for rel in FILES:
        if not any(fnmatch.fnmatch(rel, pat) for pat in allow):
            raise ValueError(f'{rel} 未被 .gitignore 允许列表收录，推送 GitHub 时会被忽略')


def build():
    _check_gitignore_allows_all()
    version = re.search(r'^  version: "(\d+\.\d+\.\d+)"$', (ROOT/'SKILL.md').read_text('utf-8'), re.M)
    if not version:
        raise ValueError('Missing version in SKILL.md')
    version = version.group(1)
    buf = io.BytesIO()
    with ZipFile(buf, 'w') as package:
        for rel in sorted(FILES):
            src = ROOT/rel
            if src.resolve() != src or not src.is_file():
                raise ValueError(f'Expected a regular file at {rel}')
            data = src.read_bytes()
            if src.suffix.lower() not in ('.png', '.jpg', '.jpeg'):
                body = src.read_text(encoding='utf-8')
                data = body.encode('utf-8')
            if rel.endswith('.py'):
                compile(body, rel, 'exec')
            if rel in ('README.md','使用说明.md','scripts/cite.py','scripts/evidence.py','scripts/report.py'):
                if version not in body:
                    raise ValueError(f'Check version in {rel}')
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

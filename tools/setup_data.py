"""Find or fetch the notary project databases for this MarHisData install.

1. Looks for notary projects already on this computer (an older MarHisData install, Appie's Akteherkenning
   folders, a copy in Downloads, an external drive ...): any folder holding project.db + project.json.
2. Links each one it finds into projecten\\ with a directory junction (no copy, no extra disk space; it falls
   back to a copy if a junction is not possible).
3. Downloads from the GitHub release only the notaries that are still missing.

Run by INSTALL.bat. Uses only the Python standard library.
"""
import json
import os
import re
import shutil
import string
import subprocess
import sys
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PROJ = ROOT / 'projecten'
REPO = 'ahward21/marhisdata'
RELEASE = 'data-v1'
RELEASE_NOTARIES = {'55': '55_frans_bruijningh', '59': '59_pieter_capoen',
                    '85': '85_jacob_van_loosdrecht', '119': '119_vincent_swanenburgh'}
SKIP_NAME = re.compile(r'backup|_oud\b|\bold\b|kopie|copy', re.I)
SKIP_DIRS = {'appdata', 'windows', 'program files', 'program files (x86)', 'programdata', '$recycle.bin',
             'system volume information', 'node_modules', '.git', '.venv', 'venv', '__pycache__', 'site-packages',
             'scans', 'jpg', 'jpgs', 'images', 'maritime_knowledge_graph.kuzu'}
TIME_BUDGET = 90  # seconds for the whole search


def notary_of(folder):
    try:
        no = json.loads((folder / 'project.json').read_text(encoding='utf-8')).get('notary_no')
        if no not in (None, ''):
            return str(no)
    except Exception:
        pass
    m = re.match(r'(\d+)_', folder.name)
    return m.group(1) if m else None


def is_project(folder):
    return (folder / 'project.db').is_file() and ((folder / 'project.json').is_file() or re.match(r'\d+_', folder.name))


def local_projects():
    """notary -> folder already inside projecten\\ (real folders and junctions)."""
    out = {}
    if PROJ.is_dir():
        for d in PROJ.iterdir():
            if d.is_dir() and not SKIP_NAME.search(d.name) and is_project(d):
                no = notary_of(d)
                if no:
                    out.setdefault(no, d)
    return out


def search_roots():
    home = Path.home()
    roots = [(ROOT.parent, 4)]
    for name in ('Downloads', 'Documents', 'Desktop', 'OneDrive', 'Documenten', 'Bureaublad'):
        roots.append((home / name, 6))
    roots += [(p, 6) for p in home.glob('OneDrive*') if p.is_dir()]
    if os.name == 'nt':
        sysdrive = os.environ.get('SystemDrive', 'C:').upper()
        for letter in string.ascii_uppercase:
            drive = Path(f'{letter}:\\')
            if drive.exists() and f'{letter}:' != sysdrive:
                roots.append((drive, 4))
    seen, uniq = set(), []
    for r, depth in roots:
        try:
            key = str(r.resolve()).lower()
        except OSError:
            continue
        if r.is_dir() and key not in seen:
            seen.add(key)
            uniq.append((r, depth))
    return uniq


def find_existing(deadline):
    """notary -> [folders] found anywhere in the search roots, outside this install."""
    found = {}
    own = str(PROJ.resolve()).lower()
    for root, max_depth in search_roots():
        stack = [(root, 0)]
        while stack:
            if time.time() > deadline:
                print('    (search time limit reached; continuing with what was found)')
                return found
            d, depth = stack.pop()
            try:
                entries = list(os.scandir(d))
            except (PermissionError, OSError):
                continue
            names = {e.name for e in entries}
            if 'project.db' in names and str(Path(d).resolve()).lower().rsplit(os.sep, 1)[0] != own:
                folder = Path(d)
                if not SKIP_NAME.search(folder.name) and is_project(folder):
                    no = notary_of(folder)
                    if no:
                        found.setdefault(no, []).append(folder)
                continue
            if depth >= max_depth:
                continue
            for e in entries:
                try:
                    if e.is_dir(follow_symlinks=False) and e.name.lower() not in SKIP_DIRS and not e.name.startswith('.'):
                        stack.append((e.path, depth + 1))
                except OSError:
                    pass
    return found


def newest(folders):
    def stamp(f):
        try:
            return (f / 'project.db').stat().st_mtime
        except OSError:
            return 0
    return max(folders, key=stamp)


def link(src, dst):
    if os.name == 'nt':
        r = subprocess.run(['cmd', '/c', 'mklink', '/J', str(dst), str(src)], capture_output=True, text=True)
        if r.returncode == 0:
            return 'linked'
    else:
        try:
            dst.symlink_to(src, target_is_directory=True)
            return 'linked'
        except OSError:
            pass
    shutil.copytree(src, dst)
    return 'copied'


def ask(q, default='Y'):
    if '--yes' in sys.argv:
        return True
    try:
        a = input(f'{q} [{"Y/n" if default == "Y" else "y/N"}]: ').strip().lower()
    except EOFError:
        return default == 'Y'
    return (a or default.lower()) == 'y'


def gh_ok():
    try:
        return subprocess.run(['gh', 'auth', 'status'], capture_output=True).returncode == 0
    except FileNotFoundError:
        return False


def download(missing):
    if not gh_ok():
        print('    GitHub CLI (gh) is not installed or not logged in, so the release cannot be downloaded.')
        print('    Install it from https://cli.github.com, run  gh auth login , then run INSTALL.bat again,')
        print(f'    or download these zips by hand from github.com/{REPO}/releases/tag/{RELEASE} into projecten\\:')
        for no in missing:
            print(f'      {RELEASE_NOTARIES[no]}.zip')
        return False
    tmp = PROJ / '_download'
    tmp.mkdir(parents=True, exist_ok=True)
    for no in missing:
        name = RELEASE_NOTARIES[no]
        print(f'    Downloading {name}.zip ...')
        r = subprocess.run(['gh', 'release', 'download', RELEASE, '--repo', REPO, '--pattern', f'{name}.zip',
                            '--dir', str(tmp), '--skip-existing'])
        if r.returncode != 0:
            print(f'    [!] Download of {name} failed.')
            continue
        with zipfile.ZipFile(tmp / f'{name}.zip') as z:
            z.extractall(PROJ)
        (tmp / f'{name}.zip').unlink()
        print(f'    [OK] {name}')
    shutil.rmtree(tmp, ignore_errors=True)
    return True


def main():
    PROJ.mkdir(exist_ok=True)
    have = local_projects()
    print(f'Projects already in this install: {", ".join(sorted(have, key=int)) or "none"}')

    print('Looking for notary databases already on this computer (up to 90 s) ...')
    found = find_existing(time.time() + TIME_BUDGET)
    new = {no: newest(fs) for no, fs in found.items() if no not in have}
    changed = False
    if new:
        print('Found existing project data, no download needed for:')
        for no, f in sorted(new.items(), key=lambda x: int(x[0])):
            print(f'    notary {no:>4}  {f}')
        if ask('Use these in this install (linked, not copied)?'):
            for no, f in new.items():
                dst = PROJ / f.name
                if dst.exists():
                    dst = PROJ / f'{f.name}_{no}'
                how = link(f, dst)
                print(f'    [OK] notary {no} {how}: {dst.name}')
                have[no] = dst
                changed = True
    else:
        print('    No other copies found.')

    missing = [no for no in RELEASE_NOTARIES if no not in have]
    if missing:
        sizes = {'55': 19, '59': 63, '85': 153, '119': 91}
        print(f'Still missing from the release: notaries {", ".join(missing)} (about {sum(sizes[m] for m in missing)} MB).')
        if ask('Download them now from GitHub?'):
            if download(missing):
                changed = True
    else:
        print('[OK] All release notaries are present; nothing to download.')

    if changed:
        (PROJ / '.data_changed').write_text(time.strftime('%Y-%m-%d %H:%M'), encoding='utf-8')
    have = local_projects()
    print(f'[OK] Projects in this install: {", ".join(sorted(have, key=int)) or "none"}')


if __name__ == '__main__':
    main()

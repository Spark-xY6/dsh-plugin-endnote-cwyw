"""Bounded, read-only discovery of EndNote library paths; never selects a new master."""
from __future__ import annotations

import argparse
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import stat
import sys
import time

SKIP_DIRS = {'.git', '.venv', 'node_modules', '__pycache__'}
MAX_CONFIG_BYTES = 2 * 1024 * 1024
UNAVAILABLE_ATTRIBUTES = stat.FILE_ATTRIBUTE_REPARSE_POINT | 0x1000 | 0x40000 | 0x400000


def is_link(path: Path) -> bool:
    # 不跟随目录链接、junction 或云端占位目录；不触发隐式跨目录扫描。
    info = path.lstat()
    return path.is_symlink() or bool(getattr(info, 'st_file_attributes', 0) & UNAVAILABLE_ATTRIBUTES)


def checked_path(path: Path) -> Path:
    # 先逐段检查原路径，再消去 ..；避免通过链接祖先或 .. 越出指定边界。
    raw = path.expanduser().absolute()
    current = Path(raw.anchor)
    for part in raw.parts[1:]:
        current = current.parent if part == '..' else current / part
        try:
            if is_link(current):
                raise ValueError('Linked or placeholder path component: '+str(current))
        except FileNotFoundError:
            continue
    return Path(os.path.abspath(raw))


def registered_library(config_path: Path | None) -> Path | None:
    if config_path is None:
        return None
    config_path = checked_path(config_path)
    with config_path.open('rb') as handle:
        raw = handle.read(MAX_CONFIG_BYTES + 1)
    if len(raw) > MAX_CONFIG_BYTES:
        raise ValueError('Project configuration exceeds 2 MiB')
    config = json.loads(raw.decode('utf-8-sig'))
    if not isinstance(config, dict) or config.get('schema') != 'endnote-project/1':
        raise ValueError('Expected endnote-project/1 configuration')
    value = config.get('canonical_enl')
    if not isinstance(value, str) or not value.strip():
        raise ValueError('canonical_enl must be a nonempty path')
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = config_path.parent / path
    if path.suffix.lower() != '.enl':
        raise ValueError('Registered library must be an .enl file')
    return checked_path(path)


def candidate(path: Path, source: str) -> dict:
    path = path.absolute()
    kind = path.suffix.lower()
    enl = path.with_suffix('.enl') if kind == '.data' else path
    data = enl.with_suffix('.Data')
    database = data / 'sdb' / 'sdb.eni'
    issues = []
    if kind == '.enlx':
        state = 'COMPRESSED_LIBRARY'
        issues.append('Open a copy in EndNote before inspecting the extracted pair')
    else:
        for item, label, directory in [(enl, 'enl', False), (data, 'data', True), (database, 'database', False)]:
            try:
                item = checked_path(item)
                if not item.exists():
                    issues.append('Missing '+label)
                elif is_link(item):
                    issues.append('Linked or placeholder '+label+' requires explicit inspection')
                elif not (item.is_dir() if directory else item.is_file()):
                    issues.append('Unexpected type for '+label)
            except (OSError, ValueError) as exc:
                issues.append(label+': '+type(exc).__name__+': '+str(exc))
        state = 'PATHS_PRESENT' if not issues else 'INCOMPLETE_OR_UNAVAILABLE'
    return {
        'id': hashlib.sha256(os.path.normcase(str(enl)).encode('utf-8')).hexdigest()[:16],
        'name': enl.stem, 'folder': str(enl.parent), 'enl': str(enl),
        'data_dir': str(data) if kind != '.enlx' else None,
        'database': str(database) if kind != '.enlx' else None,
        'state': state, 'source': source, 'issues': issues,
        'content_and_identity': 'NOT_INSPECTED',
    }


def discover(roots: list[Path], config_path: Path | None = None, *, max_depth: int = 4,
             max_entries: int = 10000, max_candidates: int = 50) -> dict:
    started = time.monotonic()
    if not 0 <= max_depth <= 20 or not 1 <= max_entries <= 100000 or not 1 <= max_candidates <= 1000:
        raise ValueError('Invalid discovery limits')
    if len(roots) > 16:
        raise ValueError('Use at most 16 bounded roots')
    canonical = registered_library(config_path)
    records: dict[str, dict] = {}
    issues: list[dict] = []
    omitted: list[dict] = []
    visited = 0

    def add(path: Path, source: str) -> None:
        item = candidate(path, source)
        if item['id'] in records:
            return
        if len(records) >= max_candidates:
            omitted.append({'reason': 'max_candidates', 'path': str(path)})
            return
        records[item['id']] = item

    if canonical is not None:
        add(canonical, 'registered_project')
        # 已登记路径优先；缺失时也不靠搜索结果悄悄换库。
        return {'schema': 'endnote-library-discovery/1', 'status': 'REGISTERED_PATHS_PRESENT' if next(iter(records.values()))['state'] == 'PATHS_PRESENT' else 'REGISTERED_NEEDS_REPAIR',
                'candidates': list(records.values()), 'registered_config': str(checked_path(config_path)),
                'scan_complete_within_requested_scope': True, 'entries_visited': 0,
                'issues': issues, 'omitted': omitted, 'selected_new_master': False,
                'next_action': 'Verify registered library identity on a closed copy; repair stale routing before choosing another library',
                'elapsed_seconds': round(time.monotonic()-started, 4)}

    if not roots:
        raise ValueError('Supply a project configuration or at least one bounded --root')
    checked_roots = []
    for root in roots:
        root = root.expanduser().absolute()
        if Path(os.path.abspath(root)) == Path(root.anchor):
            raise ValueError('Drive/filesystem roots are not allowed; choose a project or document folder')
        checked_roots.append(root)
    stack = [(path, 0) for path in reversed(checked_roots)]
    seen = set()
    while stack:
        folder, depth = stack.pop()
        key = os.path.normcase(str(folder))
        if key in seen:
            continue
        seen.add(key)
        if visited >= max_entries or len(records) >= max_candidates:
            omitted.append({'reason': 'scan_budget', 'path': str(folder)})
            break
        try:
            folder = checked_path(folder)
            if is_link(folder):
                omitted.append({'reason': 'linked_or_placeholder_root', 'path': str(folder)})
                continue
            if folder.suffix.lower() == '.data':
                add(folder, 'bounded_search')
                continue
            if folder.is_file():
                if folder.suffix.lower() in {'.enl', '.enlx'}:
                    add(folder, 'bounded_search')
                else:
                    issues.append({'path': str(folder), 'error': 'Unsupported input file'})
                continue
            # 逐条枚举而不一次加载整棵目录树；文件数预算也约束大目录。
            with os.scandir(folder) as entries:
                for entry in entries:
                    if visited >= max_entries or len(records) >= max_candidates:
                        omitted.append({'reason': 'scan_budget', 'path': str(folder)})
                        break
                    visited += 1
                    path = Path(entry.path)
                    try:
                        if is_link(path):
                            omitted.append({'reason': 'linked_or_placeholder_entry', 'path': str(path)})
                        elif entry.is_file(follow_symlinks=False) and path.suffix.lower() in {'.enl', '.enlx'}:
                            add(path, 'bounded_search')
                        elif entry.is_dir(follow_symlinks=False):
                            if path.suffix.lower() == '.data':
                                add(path, 'bounded_search')
                            elif path.name not in SKIP_DIRS:
                                if depth < max_depth:
                                    stack.append((path, depth+1))
                                else:
                                    omitted.append({'reason': 'max_depth', 'path': str(path)})
                    except OSError as exc:
                        issues.append({'path': str(path), 'error': type(exc).__name__+': '+str(exc)})
        except (OSError, ValueError) as exc:
            issues.append({'path': str(folder), 'error': type(exc).__name__+': '+str(exc)})
    items = sorted(records.values(), key=lambda item: (item['name'].casefold(), item['folder'].casefold()))
    complete = not issues and not omitted
    status = 'CHOICE_REQUIRED' if items else 'NOT_FOUND_IN_SCOPE'
    if not complete:
        status = 'SEARCH_INCOMPLETE'
    return {'schema': 'endnote-library-discovery/1', 'status': status, 'candidates': items,
            'roots': [str(p) for p in checked_roots], 'scan_complete_within_requested_scope': complete,
            'entries_visited': visited, 'limits': {'depth': max_depth, 'entries': max_entries, 'candidates': max_candidates},
            'skipped_directory_names': sorted(SKIP_DIRS), 'issues': issues, 'omitted': omitted,
            'selected_new_master': False, 'next_action': 'Show recognizable candidates; confirm a new permanent library once, then verify identity and persist the project configuration',
            'elapsed_seconds': round(time.monotonic()-started, 4)}


def save_report(output: Path, text: str) -> None:
    destination = checked_path(output)
    code_root = Path(__file__).resolve().parents[3]
    if destination.is_relative_to(code_root) or destination.suffix.lower() != '.json' or any(p.name.lower() in {'scripts','codings','src','bin','skills'} or p.suffix.lower() == '.data' for p in destination.parents):
        raise ValueError('Write a new .json report outside code and .Data directories')
    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open('x', encoding='utf-8') as handle:
        handle.write(text)


def main() -> int:
    # 固定管道编码，避免 Windows 本地化错误文字或中文路径破坏 JSON 读取。
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--project-config', type=Path)
    parser.add_argument('--root', action='append', default=[], type=Path)
    parser.add_argument('--max-depth', type=int, default=4)
    parser.add_argument('--max-entries', type=int, default=10000)
    parser.add_argument('--max-candidates', type=int, default=50)
    parser.add_argument('--output', type=Path)
    args = parser.parse_args()
    try:
        result = discover(args.root, args.project_config, max_depth=args.max_depth,
                          max_entries=args.max_entries, max_candidates=args.max_candidates)
        text = json.dumps(result, ensure_ascii=False, indent=2)+'\n'
        if args.output:
            save_report(args.output, text)
        print(text, end='')
        return 1 if result['status'] in {'SEARCH_INCOMPLETE', 'REGISTERED_NEEDS_REPAIR'} else 0
    except (OSError, ValueError) as exc:
        print('[ERROR] '+type(exc).__name__+': '+str(exc), file=sys.stderr)
        return 2


if __name__ == '__main__':
    raise SystemExit(main())

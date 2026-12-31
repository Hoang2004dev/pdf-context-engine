"""Reusable run_workflow script for low-token IDE chat PDF extraction.

Executed via `run_workflow(ScriptPath=..., Args={"pdf": ..., "route": ...})`.
Eliminates coordinator intermediate wakeups, JSON re-typing, and redundant
tool schemas by running `prepare` -> parallel `research` (`flash`) Vision
extraction -> Python normalization -> `commit` in a single workflow turn.
"""
from __future__ import annotations

import json
import re
import subprocess
from pathlib import Path

ROOT = Path(WORKSPACES[0]) if WORKSPACES else Path.cwd()
PY_EXE = str(ROOT / '.venv' / 'Scripts' / 'python.exe')
PIPELINE_SCRIPT = str(ROOT / 'scripts' / 'chat_pipeline.py')
ROUTE_FILES = {'van-ban-di': 'van_ban_di.txt', 'tu-phap': 'tu_phap.txt'}
BARE_PREFIX_RE = re.compile(r'^(?:về\s+việc|v\s*/\s*v)(?:\s*[:.\-–]|\s+|$)', re.IGNORECASE)


def _run_pipeline(cmd_args: list[str]) -> dict:
    """Run chat_pipeline.py subcommand and parse its JSON stdout."""
    proc = subprocess.run(
        [PY_EXE, PIPELINE_SCRIPT, *cmd_args],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding='utf-8',
        errors='replace',
    )
    if proc.returncode != 0:
        raise RuntimeError(f'chat_pipeline failed ({proc.returncode}):\n{proc.stderr}\n{proc.stdout}')
    return json.loads(proc.stdout)


def _build_schema(route: str) -> dict:
    """Return a compact JSON schema tailored to the route (no unused keys)."""
    props = {
        'page': {'type': 'integer'},
        'status': {'type': 'string', 'enum': ['read', 'blank', 'unreadable']},
        'number': {'type': 'string'},
        'date': {'type': 'string'},
        'summary': {'type': 'string'},
        'author': {'type': 'string'},
        'folio': {'type': 'string'},
    }
    required = ['page', 'status', 'number', 'date', 'summary', 'author', 'folio']
    if route == 'tu-phap':
        props['codes'] = {'type': 'string'}
        required.append('codes')
    return {
        'type': 'object',
        'properties': {
            'rows': {
                'type': 'array',
                'items': {'type': 'object', 'properties': props, 'required': required},
            }
        },
        'required': ['rows'],
    }


def _load_route_rules(route: str) -> str:
    """Load RUN_RULES.md and the active route prompt rules once from disk."""
    run_rules = (ROOT / 'RUN_RULES.md').read_text(encoding='utf-8-sig').strip()
    prompt_rules = (ROOT / 'prompts' / ROUTE_FILES[route]).read_text(encoding='utf-8-sig').strip()
    return f'{run_rules}\n\n{prompt_rules}'


def _build_agent_prompt(group: dict, route: str, rules_text: str) -> str:
    """Build a concise, self-contained Vision extraction prompt for one batch group."""
    pages_csv = ','.join(str(p) for p in group['pages'])
    imgs = '\n'.join(f'- {p}' for p in group['images'])
    route_note = (
        'LƯU Ý: Trích yếu `summary` bắt đầu bằng tên loại đầy đủ (nếu thiếu -> `Công văn về việc ...`). '
        'Nếu nội dung về cá nhân/vụ việc mà tiêu đề chưa có tên, đọc thân bài lấy 1-4 tên trực tiếp (`cho...`, `đối với...`, `giữa... và...`).'
        if route == 'van-ban-di'
        else 'LƯU Ý: Trích yếu `summary` bắt đầu bằng `Về việc ...` (kèm `đăng ký lại` / `quá hạn` nếu văn bản ghi); lấy đủ `folio` (góc trên phải) và `codes` (góc trên trái).'
    )
    return (
        f'Extract PDF PAGE [{pages_csv}] (route: {route}).\n'
        'Steps:\n'
        '1. Call `read_file` with `ImageOptions={"MediaResolution": "medium"}` in parallel on ALL listed images below. Do NOT read any other file.\n'
        '2. Follow the exact rules below and call `finish` with `{"rows": [...]}` covering EVERY page above in order.\n\n'
        f'Images:\n{imgs}\n\n'
        f'Rules:\n{rules_text}\n{route_note}'
    )


def _normalize_row_local(row: dict, route: str, default_author: str) -> dict:
    """Ensure schema cleanliness and van-ban-di prefix normalization before commit."""
    out = dict(row)
    status = out.get('status', 'read') or 'read'
    out['status'] = status
    if status == 'blank':
        return {'page': out['page'], 'status': 'blank', 'number': '', 'date': '', 'summary': '', 'author': '', 'folio': '', **({'codes': ''} if route == 'tu-phap' else {})}
    if route != 'tu-phap':
        out.pop('codes', None)
    if default_author and not str(out.get('author', '')).strip():
        out['author'] = default_author
    if route == 'van-ban-di' and status == 'read':
        s = str(out.get('summary', '')).strip()
        m = BARE_PREFIX_RE.match(s)
        if m:
            rest = s[m.end():].strip()
            out['summary'] = f'Công văn về việc {rest}' if rest else 'Công văn về việc [không rõ]'
    return out


async def _extract_groups(groups: list[dict], route: str, rules_text: str, model: str) -> list[dict]:
    """Run parallel Vision extraction agents and return collected rows."""
    schema = _build_schema(route)
    batch_results = await parallel(
        groups,
        lambda g: agent(
            _build_agent_prompt(g, route, rules_text),
            schema=schema,
            role=f'Vision p{g["pages"][0]}-{g["pages"][-1]}',
            type_name='research',
            model=model,
        ),
    )
    rows: list[dict] = []
    for res in batch_results:
        rows.extend(res.get('rows', []))
    return rows


async def main() -> None:
    pdf = args['pdf']
    route = args.get('route', 'van-ban-di')
    author = args.get('author', '')
    model = args.get('model', 'flash')
    force = bool(args.get('force', False))

    phase('Prepare')
    prep_cmd = ['prepare', pdf, '--route', route]
    if author:
        prep_cmd += ['--author', author]
    if force:
        prep_cmd.append('--force')
    prep = _run_pipeline(prep_cmd)
    if prep['status'] == 'ALREADY_DONE':
        log('Already verified complete:', prep['excel'])
        print(json.dumps(prep, ensure_ascii=False))
        return

    by_page: dict[int, dict] = {}
    if prep['target_pages']:
        phase('Vision Extract')
        rules_text = _load_route_rules(route)
        collected = await _extract_groups(prep['subagent_groups'], route, rules_text, model)

        for r in collected:
            p = int(r['page'])
            if p in prep['target_pages'] and p not in by_page:
                by_page[p] = _normalize_row_local(r, route, author)

        missing = [p for p in prep['target_pages'] if p not in by_page]
        if missing:
            log('Recovering missing pages:', missing)
            rec_prep = _run_pipeline(
                ['prepare', pdf, '--route', route, '--pages', ','.join(str(p) for p in missing)]
                + (['--author', author] if author else [])
            )
            rec_rows = await _extract_groups(rec_prep['subagent_groups'], route, rules_text, model)
            for r in rec_rows:
                p = int(r['page'])
                if p in missing and p not in by_page:
                    by_page[p] = _normalize_row_local(r, route, author)

    phase('Commit')
    ordered_rows = [by_page[p] for p in sorted(by_page)]
    rows_file = Path(prep['checkpoint_dir']) / 'workflow_rows.json'
    rows_file.write_text(json.dumps({'rows': ordered_rows}, ensure_ascii=False, indent=2), encoding='utf-8')
    commit_cmd = ['commit', pdf, '--route', route, '--rows-file', str(rows_file)]
    if author:
        commit_cmd += ['--author', author]
    res = _run_pipeline(commit_cmd)
    res['tokens'] = tokens_used()
    log('Committed:', res['status'], f"{res.get('rows', 0)}/{res.get('pages', 0)}")
    print(json.dumps(res, ensure_ascii=False))


await main()

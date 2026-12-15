"""Smoke-test frozen onefile EXE, including all internal worker entry points.

Run on the build target (Windows), not on Linux/macOS. Does not submit any
prompts, send HTTP requests or create Desktop shortcuts.
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
from pathlib import Path


def run_checks(exe: Path, output: Path, timeout: int = 120) -> list[dict]:
    if not exe.is_file():
        raise FileNotFoundError(f'Missing packaged EXE: {exe}')
    output.mkdir(parents=True, exist_ok=True)
    checks = (
        '--self-test', '--faq-docx-worker',
        '--slug-map-worker', '--redirect-worker', '--gemini-grok-worker',
        '--lightshot-worker', '--doc-pdf-worker', '--chatgpt-worker', '--gemini-worker', '--perplexity-worker',
    )
    results = []
    for marker in checks:
        log = output / (marker.strip('-') + '.log')
        log.unlink(missing_ok=True)
        args = [str(exe), marker] + ([] if marker == '--self-test' else ['--help'])
        env = {**os.environ, 'GPT_TOOL_WORKER_LOG_FILE': str(log), 'PYTHONUTF8': '1'}
        try:
            completed = subprocess.run(args, env=env, cwd=output,
                                       capture_output=True, timeout=timeout, check=False)
            log_text = log.read_text(encoding='utf-8', errors='replace') if log.exists() else ''
            ok = completed.returncode == 0 and (
                'SELF-TEST OK' in log_text if marker == '--self-test'
                else 'usage:' in log_text.lower()
            )
            results.append({'marker': marker, 'passed': ok,
                            'exit_code': completed.returncode,
                            'last_log': log_text[-1000:]})
        except subprocess.TimeoutExpired:
            results.append({'marker': marker, 'passed': False,
                            'error': f'timeout {timeout}s'})
        print(f'{marker}: {"PASS" if results[-1]["passed"] else "FAIL"}', flush=True)
    (output / 'results.json').write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
    return results


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument('--exe', type=Path, default=Path('dist/ToolSEO.exe'))
    parser.add_argument('--output', type=Path, default=Path('verification/frozen_onefile'))
    parser.add_argument('--timeout', type=int, default=120)
    args = parser.parse_args()
    exe = args.exe.resolve()
    output = args.output.resolve()
    results = run_checks(exe, output, args.timeout)
    return 0 if all(r['passed'] for r in results) else 1


if __name__ == '__main__':
    raise SystemExit(main())

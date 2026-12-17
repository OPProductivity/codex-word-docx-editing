from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

from docx_common import extract_json_payload, make_backup, timestamp


SCRIPT_DIR = Path(__file__).resolve().parent
STEP_SCRIPTS = {
    "transform": SCRIPT_DIR / "text_transform.py",
    "comments": SCRIPT_DIR / "add_comments_lxml.py",
    "comments-sdk": SCRIPT_DIR / "add_comments_openxml_sdk.py",
    "rewrite": SCRIPT_DIR / "prose_rewrite.py",
    "proposals": SCRIPT_DIR / "strikethrough_proposals.py",
    "accept-proposals": SCRIPT_DIR / "accept_proposals.py",
}


def step_args(raw_args: dict[str, object]) -> list[str]:
    args: list[str] = []
    for key, value in raw_args.items():
        flag = "--" + key.replace("_", "-")
        if isinstance(value, bool):
            if value:
                args.append(flag)
        elif isinstance(value, list):
            for item in value:
                args.extend([flag, str(item)])
        elif value is not None:
            args.extend([flag, str(value)])
    return args


def write_manifest(path: Path, manifest: dict[str, object]) -> None:
    path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


def classify_failure(stdout: str, stderr: str, payload: dict[str, object] | None) -> tuple[str, str]:
    if isinstance(payload, dict):
        kind = str(payload.get("failure_kind") or "")
        if kind:
            return kind, str(payload.get("guardrail_reason") or payload.get("status") or kind)
    text = "\n".join(part for part in [stdout, stderr] if part).lower()
    if "structured_paragraphs_blocked=true" in text:
        return "guardrail", "structured_or_run_formatting_guardrail"
    if "preflight_ok=false" in text:
        if "failure_kind=split_needles" in text:
            return "split_needles", "comment_needles_span_multiple_paragraphs"
        if "failure_kind=ambiguous_match" in text:
            return "ambiguous_match", "multiple_paragraphs_matched"
        return "preflight", "preflight_failed"
    if "word_open_ok=false" in text:
        return "validation", "word_open_failed"
    return "tool_error", "command_failed"


def run_step_command(cmd: list[str], *, timeout: int = 180) -> tuple[subprocess.CompletedProcess[str], dict[str, object] | None]:
    print("RUN " + " ".join(f'"{part}"' if " " in part else part for part in cmd))
    proc = subprocess.run(cmd, text=True, capture_output=True, timeout=timeout)
    if proc.stdout:
        print(proc.stdout.rstrip())
    if proc.stderr:
        print(proc.stderr.rstrip())
    payload = extract_json_payload(proc.stdout)
    return proc, payload


def main() -> int:
    parser = argparse.ArgumentParser(description="Run a copy-first DOCX editing pipeline with validation after each step.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--pipeline", required=True, help="JSON list of {type,args}")
    parser.add_argument("--preflight-only", action="store_true", help="Run each step in dry-run mode without writing staged outputs.")
    parser.add_argument("--replace-live", action="store_true", help="Replace input only after all staged validations pass.")
    parser.add_argument("--word-open", action="store_true", help="Run Word OpenNoRepairDialog validation after each step.")
    parser.add_argument("--cleanup-hidden-word", action="store_true")
    parser.add_argument("--keep-workdir", action="store_true")
    args = parser.parse_args()

    docx = Path(args.docx).resolve()
    from word_access import prepare, publish
    if args.cleanup_hidden_word: raise SystemExit("Bulk Word cleanup removed")
    if args.replace_live and not args.preflight_only: prepare(docx)
    steps = json.loads(Path(args.pipeline).read_text(encoding="utf-8-sig"))
    if not isinstance(steps, list):
        raise SystemExit("pipeline JSON must be a list")

    workdir = docx.with_name(f"_docx_pipeline_{timestamp()}")
    workdir.mkdir(parents=True, exist_ok=False)
    backup = make_backup(docx, "backup-before-pipeline") if not args.preflight_only else None
    if backup is not None:
        print(f"backup={backup}")
    current = workdir / f"00-input{docx.suffix}"
    shutil.copy2(docx, current)
    manifest: dict[str, object] = {
        "status": "running",
        "backup": str(backup) if backup is not None else None,
        "workdir": str(workdir),
        "preflight_only": args.preflight_only,
        "steps": [],
    }
    manifest_path = workdir / "manifest.json"

    try:
        for index, step in enumerate(steps, start=1):
            step_type = step["type"]
            script = STEP_SCRIPTS.get(step_type)
            if script is None:
                raise SystemExit(f"unknown step type: {step_type}")
            out = workdir / f"{index:02d}-{step_type}{docx.suffix}"
            cmd = [sys.executable, str(script), "--docx", str(current), "--out", str(out)]
            step_raw_args = dict(step.get("args", {}))
            if args.preflight_only:
                step_raw_args["dry_run"] = True
            cmd.extend(step_args(step_raw_args))
            cmd.append("--json")
            validate = [sys.executable, str(SCRIPT_DIR / "validate_docx.py"), "--docx", str(out), "--json"]
            if args.word_open:
                validate.append("--word-open")
            if args.cleanup_hidden_word:
                validate.append("--cleanup-hidden-word")

            try:
                step_proc, step_payload = run_step_command(cmd)
                if step_proc.returncode != 0:
                    failure_kind, failure_reason = classify_failure(step_proc.stdout, step_proc.stderr, step_payload)
                    manifest["status"] = "failed"
                    manifest["failed_step"] = {
                        "index": index,
                        "type": step_type,
                        "input": str(current),
                        "planned_output": str(out),
                        "command": cmd,
                        "exit_code": step_proc.returncode,
                        "failure_kind": failure_kind,
                        "failure_reason": failure_reason,
                        "step_payload": step_payload,
                        "stdout": step_proc.stdout,
                        "stderr": step_proc.stderr,
                    }
                    write_manifest(manifest_path, manifest)
                    print(f"manifest={manifest_path}")
                    raise SystemExit(step_proc.returncode)
                validate_payload = None
                validate_proc = None
                if not args.preflight_only:
                    validate_proc, validate_payload = run_step_command(validate)
                    if validate_proc.returncode != 0:
                        failure_kind, failure_reason = classify_failure(validate_proc.stdout, validate_proc.stderr, validate_payload)
                        manifest["status"] = "failed"
                        manifest["failed_step"] = {
                            "index": index,
                            "type": step_type,
                            "input": str(current),
                            "planned_output": str(out),
                            "command": cmd,
                            "validate_command": validate,
                            "exit_code": validate_proc.returncode,
                            "failure_kind": failure_kind,
                            "failure_reason": failure_reason,
                            "step_payload": step_payload,
                            "validate_payload": validate_payload,
                            "stdout": validate_proc.stdout,
                            "stderr": validate_proc.stderr,
                        }
                        write_manifest(manifest_path, manifest)
                        print(f"manifest={manifest_path}")
                        raise SystemExit(validate_proc.returncode)
            except SystemExit as exc:
                raise

            manifest["steps"].append({
                "index": index,
                "type": step_type,
                "input": str(current),
                "output": str(out),
                "step_payload": step_payload,
                "validate_payload": None if args.preflight_only else validate_payload,
                "word_metrics": None if args.preflight_only else (validate_payload or {}).get("word_metrics"),
            })
            if not args.preflight_only:
                current = out

        manifest["status"] = "ok" if not args.preflight_only else "preflight_ok"
        manifest["final_staged"] = str(current)
        write_manifest(manifest_path, manifest)
        print(f"manifest={manifest_path}")
        if not args.preflight_only:
            print(f"final_staged={current}")
        if args.replace_live and not args.preflight_only:
            import uuid
            staged = workdir / (uuid.uuid4().hex + ".docx")
            shutil.copy2(current, staged)
            publish(staged, docx)
            validate = [sys.executable, str(SCRIPT_DIR / "validate_docx.py"), "--docx", str(docx), "--json"]
            if args.word_open:
                validate.append("--word-open")
            if args.cleanup_hidden_word:
                validate.append("--cleanup-hidden-word")
            validate_proc, validate_payload = run_step_command(validate)
            if validate_proc.returncode != 0:
                raise SystemExit(validate_proc.returncode)
            manifest["replaced_live"] = str(docx)
            manifest["live_validate_payload"] = validate_payload
            write_manifest(manifest_path, manifest)
            print(f"replaced_live={docx}")
        return 0
    finally:
        should_cleanup = sys.exc_info()[0] is None and not args.keep_workdir and manifest.get("status") in {"ok", "preflight_ok"}
        if should_cleanup and workdir.exists():
            shutil.rmtree(workdir)


if __name__ == "__main__":
    raise SystemExit(main())

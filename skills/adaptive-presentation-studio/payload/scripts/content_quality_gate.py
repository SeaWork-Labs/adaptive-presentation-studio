#!/usr/bin/env python3
"""Finalization gate for one-shot PPT delivery.

Runs content review and applies conservative repairs when blocking issues remain.
This module is intentionally deterministic: it never invents facts; it only trims,
normalizes and restructures fields already present in deck_spec.json.
"""
from __future__ import annotations
import argparse, json, subprocess, sys
from pathlib import Path


def run(cmd: list[str], timeout: int = 180) -> int:
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
    return p.returncode


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--analysis", required=True)
    ap.add_argument("--report", required=True)
    ap.add_argument("--max-rounds", type=int, default=3)
    args = ap.parse_args()
    root = Path(__file__).resolve().parent
    spec = Path(args.spec).resolve(); report = Path(args.report).resolve()
    history=[]
    for n in range(1, max(1,args.max_rounds)+1):
        rc = run([sys.executable, str(root/"review_content.py"), "--spec", str(spec), "--analysis", args.analysis, "--report", str(report)])
        data = json.loads(report.read_text(encoding="utf-8")) if report.exists() else {}
        history.append({"round": n, "review_return_code": rc, "status": data.get("status"), "issues": len(data.get("issues") or [])})
        if rc == 0:
            data["finalization"] = {"passed": True, "rounds": history}
            report.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            return 0
        repair = run([sys.executable, str(root/"repair_spec.py"), "--spec", str(spec), "--validation", str(spec.with_name("validation.json")), "--aggressive"], 120)
        history[-1]["repair_return_code"] = repair
        if repair != 0:
            break
    data = json.loads(report.read_text(encoding="utf-8")) if report.exists() else {}
    data["finalization"] = {"passed": False, "rounds": history, "reason": "仍存在阻断性内容问题"}
    report.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return 2

if __name__ == "__main__":
    raise SystemExit(main())

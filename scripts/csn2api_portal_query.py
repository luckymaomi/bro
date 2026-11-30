#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""临时只读代查：启动本机 csn2api 工具、验凭据、开跑后立即返回（不等待跑完）。

凭据仅落 _tmp，不入库。路径经 resolve_csn2api 发现，不写死。
"""

from __future__ import annotations

import argparse
import base64
import json
import re
import subprocess
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path

BRO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_WORK = BRO_ROOT / "_tmp"
_SCRIPTS = Path(__file__).resolve().parent
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))

from resolve_csn2api import resolve_csn2api_root, resolve_tool_app  # noqa: E402


def _http_json(method: str, url: str, body: dict | None = None, timeout: float = 60) -> dict:
    data = None
    headers = {"Accept": "application/json"}
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8")
            return json.loads(raw) if raw else {}
    except urllib.error.HTTPError as err:
        raw = err.read().decode("utf-8", errors="replace")
        try:
            payload = json.loads(raw) if raw else {}
        except json.JSONDecodeError:
            payload = {"error": raw or str(err)}
        raise RuntimeError(payload.get("error") or raw or str(err)) from err


def _read_credentials(credentials: str, credentials_file: str) -> str:
    if credentials_file:
        return Path(credentials_file).read_text(encoding="utf-8")
    if credentials:
        return credentials
    raise SystemExit("需要 --credentials 或 --credentials-file（主人当轮粘贴的 cURL／Cookie，仅临时用）")


def _excel_b64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("ascii")


def start_tool_server(tool: str, work_dir: Path) -> tuple[subprocess.Popen, str, int]:
    app = resolve_tool_app(tool)
    log_path = work_dir / f"csn2api_{tool}_server.log"
    proc = subprocess.Popen(
        [sys.executable, "start.py", "--port", "0", "--no-open"],
        cwd=str(app),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
    )
    url = ""
    port = 0
    deadline = time.time() + 30
    assert proc.stdout is not None
    lines: list[str] = []
    while time.time() < deadline:
        line = proc.stdout.readline()
        if not line and proc.poll() is not None:
            break
        if not line:
            time.sleep(0.05)
            continue
        lines.append(line)
        m = re.search(r"https?://127\.0\.0\.1:(\d+)/?", line)
        if m:
            port = int(m.group(1))
            url = f"http://127.0.0.1:{port}/"
            break
    log_path.write_text("".join(lines), encoding="utf-8")
    if not url:
        proc.terminate()
        raise RuntimeError(f"未能从 start.py 输出解析到本地地址，见 {log_path}")
    # 余下日志继续吞到文件，避免撑满管道
    def _drain() -> None:
        try:
            with log_path.open("a", encoding="utf-8") as fh:
                while True:
                    chunk = proc.stdout.readline()
                    if not chunk:
                        if proc.poll() is not None:
                            break
                        time.sleep(0.2)
                        continue
                    fh.write(chunk)
        except Exception:
            pass

    import threading

    threading.Thread(target=_drain, name=f"drain-{tool}", daemon=True).start()
    return proc, url, port


def kickoff(
    tool: str,
    excel: Path,
    credentials: str,
    work_dir: Path,
    scope: list[str] | None = None,
    job_name: str = "",
) -> dict:
    work_dir.mkdir(parents=True, exist_ok=True)
    root = resolve_csn2api_root()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    job_id = job_name or f"{tool}_{stamp}"
    cred_path = work_dir / f"{job_id}_credentials.txt"
    cred_path.write_text(credentials, encoding="utf-8")
    proc, base_url, port = start_tool_server(tool, work_dir)
    excel_b64 = _excel_b64(excel)
    payload = {
        "inputMode": "excel",
        "excelName": excel.name,
        "excelBase64": excel_b64,
        "pastedText": "",
    }
    if tool == "flight-stats":
        payload["scope"] = scope or ["flight_experience", "left_seat_experience"]
        payload["credentials"] = credentials
        state = _http_json("POST", base_url + "api/start", payload, timeout=120)
    elif tool == "flight-detail":
        _http_json("POST", base_url + "api/session/verify", {"credentials": credentials}, timeout=60)
        check = _http_json("POST", base_url + "api/check-data", payload, timeout=60)
        data_check = (check.get("checks") or {}).get("data") or {}
        if not data_check.get("ok"):
            proc.terminate()
            raise RuntimeError(f"数据检查未通过：{data_check}")
        state = _http_json("POST", base_url + "api/run", payload, timeout=60)
    else:
        proc.terminate()
        raise SystemExit("kickoff 仅支持只读查询：flight-detail / flight-stats；锁班录入不在代查范围")

    job = {
        "ok": True,
        "job_id": job_id,
        "tool": tool,
        "csn2api_root": str(root),
        "base_url": base_url,
        "port": port,
        "pid": proc.pid,
        "excel": str(excel),
        "credentials_path": str(cred_path),
        "started_at": datetime.now().isoformat(timespec="seconds"),
        "phase": state.get("phase"),
        "message": state.get("message"),
        "note": "已开跑，本命令不等待结束。稍后用 status / download。",
    }
    job_path = work_dir / f"{job_id}_job.json"
    job_path.write_text(json.dumps(job, ensure_ascii=False, indent=2), encoding="utf-8")
    job["job_path"] = str(job_path)
    return job


def load_job(job_path: Path) -> dict:
    return json.loads(job_path.read_text(encoding="utf-8"))


def status(job_path: Path) -> dict:
    job = load_job(job_path)
    state = _http_json("GET", job["base_url"] + "api/status", timeout=30)
    out = {
        "ok": True,
        "job_id": job.get("job_id"),
        "phase": state.get("phase"),
        "message": state.get("message"),
        "progress": state.get("progress"),
        "downloads": state.get("downloads"),
    }
    return out


def download(job_path: Path, out_dir: Path, kind: str = "result") -> dict:
    job = load_job(job_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    tool = job["tool"]
    if tool == "flight-detail":
        url = job["base_url"] + "api/download/result"
        name = f"{job['job_id']}_航班明细.xlsx"
    elif tool == "flight-stats":
        # kind: original | stripped
        k = kind if kind in ("original", "stripped") else "stripped"
        url = job["base_url"] + f"api/download/{k}"
        suffix = "原版" if k == "original" else "去分钟版"
        name = f"{job['job_id']}_飞行经历_{suffix}.xlsx"
    else:
        raise SystemExit("该工具不支持 download")
    req = urllib.request.Request(url, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            data = resp.read()
    except urllib.error.HTTPError as err:
        raw = err.read().decode("utf-8", errors="replace")
        raise RuntimeError(raw or str(err)) from err
    out_path = out_dir / name
    out_path.write_bytes(data)
    return {"ok": True, "path": str(out_path), "bytes": len(data)}


def scrub_credentials(job_path: Path) -> dict:
    job = load_job(job_path)
    cred = Path(job.get("credentials_path") or "")
    removed = False
    if cred.is_file():
        cred.unlink()
        removed = True
    job["credentials_path"] = ""
    job["credentials_scrubbed_at"] = datetime.now().isoformat(timespec="seconds")
    job_path.write_text(json.dumps(job, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"ok": True, "removed": removed, "job_path": str(job_path)}


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="csn2api 临时只读代查启动器")
    sub = p.add_subparsers(dest="cmd", required=True)

    p0 = sub.add_parser("resolve", help="只打印发现到的 csn2api 根")
    p0.add_argument("--tool", default="")

    p1 = sub.add_parser("kickoff", help="验凭据并开跑，立刻返回")
    p1.add_argument("--tool", required=True, choices=["flight-detail", "flight-stats"])
    p1.add_argument("--excel", required=True)
    p1.add_argument("--credentials", default="")
    p1.add_argument("--credentials-file", default="")
    p1.add_argument("--work-dir", default=str(DEFAULT_WORK))
    p1.add_argument("--job-name", default="")
    p1.add_argument("--scope", default="", help="flight-stats 专用，逗号分隔键：flight_experience,left_seat_experience 或 all")

    p2 = sub.add_parser("status", help="读任务进度")
    p2.add_argument("--job", required=True)

    p3 = sub.add_parser("download", help="下载已收口结果")
    p3.add_argument("--job", required=True)
    p3.add_argument("--out-dir", default=str(DEFAULT_WORK))
    p3.add_argument("--kind", default="stripped", help="flight-stats: original|stripped；flight-detail 忽略")

    p4 = sub.add_parser("scrub", help="删除任务旁临时凭据文件")
    p4.add_argument("--job", required=True)
    return p


def main() -> None:
    args = build_parser().parse_args()
    if args.cmd == "resolve":
        root = resolve_csn2api_root()
        print(json.dumps({"ok": True, "root": str(root), "tool_app": str(resolve_tool_app(args.tool, root)) if args.tool else None}, ensure_ascii=False, indent=2))
        return
    if args.cmd == "kickoff":
        cred = _read_credentials(args.credentials, args.credentials_file)
        scope = None
        if args.scope.strip():
            scope = [s.strip() for s in args.scope.split(",") if s.strip()]
        job = kickoff(
            tool=args.tool,
            excel=Path(args.excel),
            credentials=cred,
            work_dir=Path(args.work_dir),
            scope=scope,
            job_name=args.job_name,
        )
        print(json.dumps(job, ensure_ascii=False, indent=2))
        return
    if args.cmd == "status":
        print(json.dumps(status(Path(args.job)), ensure_ascii=False, indent=2))
        return
    if args.cmd == "download":
        print(json.dumps(download(Path(args.job), Path(args.out_dir), kind=args.kind), ensure_ascii=False, indent=2))
        return
    if args.cmd == "scrub":
        print(json.dumps(scrub_credentials(Path(args.job)), ensure_ascii=False, indent=2))
        return


if __name__ == "__main__":
    main()

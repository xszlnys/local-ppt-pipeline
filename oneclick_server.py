#!/usr/bin/env python3
"""Tiny local web UI for the PPT pipeline. Standard library only."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "output" / "latest"
JOBS = ROOT / "output" / "jobs"
GUI_INPUT = ROOT / "input" / "gui"
PORT = 8787
HOST = "127.0.0.1"
CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

LOCK = threading.Lock()
STATE = {
    "running": False,
    "done": False,
    "error": None,
    "log": [],
}


def latest_out_dir() -> Path:
    """Newest job folder that actually produced a deck."""
    JOBS.mkdir(parents=True, exist_ok=True)
    for d in sorted(JOBS.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True):
        if d.is_dir() and (d / "deck.pptx").exists():
            return d
    return OUT


def log(line: str) -> None:
    line = str(line).rstrip()
    with LOCK:
        STATE["log"].append(line)
        if len(STATE["log"]) > 600:
            del STATE["log"][:200]


def ollama_up() -> bool:
    try:
        urllib.request.urlopen("http://127.0.0.1:11434/api/tags", timeout=2).read()
        return True
    except Exception:
        return False


def ensure_ollama() -> bool:
    if ollama_up():
        return True
    exe = Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Ollama" / "ollama.exe"
    if not exe.exists():
        log("没找到 Ollama；如果后面报错，先打开 Ollama 再试。")
        return False
    log("Ollama 没开着，正在帮你拉起来……")
    try:
        subprocess.Popen(
            [str(exe), "serve"],
            cwd=str(exe.parent),
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=CREATE_NO_WINDOW,
        )
    except Exception as exc:
        log(f"启动 Ollama 失败：{exc}")
        return False
    for _ in range(40):
        time.sleep(0.5)
        if ollama_up():
            log("Ollama 已就绪。")
            return True
    log("Ollama 启动超时；如果后面报错，关掉页面重新点一次。")
    return False


def find_resumable():
    """Newest unfinished job: has content_final.json and state.json but no completed flag."""
    JOBS.mkdir(parents=True, exist_ok=True)
    for d in sorted(JOBS.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True):
        if not d.is_dir() or not (d / "content_final.json").exists():
            continue
        state_file = d / "state.json"
        if not state_file.exists():
            continue
        try:
            state = json.loads(state_file.read_text(encoding="utf-8"))
        except Exception:
            continue
        if not state.get("completed"):
            return d
    return None


def run_job(payload: dict) -> None:
    try:
        resume = bool(payload.get("resume"))
        if resume:
            run_out = find_resumable()
            if run_out is None:
                raise RuntimeError("没有找到没做完的任务。")
            topic = run_out.name
            with LOCK:
                STATE["out_dir"] = str(run_out)
            log(f"继续上次没做完的任务：{run_out.name}")
            ensure_ollama()
            cmd = [sys.executable, "pipeline.py", "--resume", str(run_out)]
            env = os.environ.copy()
            env["PYTHONUTF8"] = "1"
            env["PYTHONIOENCODING"] = "utf-8"
            env.setdefault("PPT_PIPELINE_PYTHON", sys.executable)
            log("正在跑流水线……")
            proc = subprocess.Popen(
                cmd, cwd=str(ROOT), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                stdin=subprocess.DEVNULL, text=True, encoding="utf-8", errors="replace",
                bufsize=1, env=env, creationflags=CREATE_NO_WINDOW,
            )
            assert proc.stdout is not None
            for line in proc.stdout:
                log(line)
            code = proc.wait()
            if code != 0:
                raise RuntimeError(f"流水线退出码 {code}。上面最后几行是线索。")
            with LOCK:
                STATE["done"] = True
            log("做完了。")
            return

        topic = str(payload.get("topic", "")).strip()
        audience = str(payload.get("audience", "")).strip()
        goal = str(payload.get("goal", "")).strip()
        raw_points = str(payload.get("points", ""))
        template = str(payload.get("template", "editorial")).strip() or "editorial"
        no_images = bool(payload.get("noImages", False))

        if not topic:
            raise ValueError("主题还没填。")

        points = []
        for line in raw_points.splitlines():
            p = line.strip().lstrip("-•* \t").strip()
            if p:
                points.append(p)

        GUI_INPUT.mkdir(parents=True, exist_ok=True)
        (GUI_INPUT / "topic.txt").write_text(topic + "\n", encoding="utf-8")
        brief = []
        if audience:
            brief.append(f"受众：{audience}")
        if goal:
            brief.append(f"目标：{goal}")
        brief.append("")
        brief.append("作者的核心观点（已确认）：")
        if points:
            brief.extend(f"- {p}" for p in points)
        else:
            brief.append("- 作者还没有补充核心观点；请按主题搭一个保守、克制的草稿框架，不要编造数字、年份、专名。")
        (GUI_INPUT / "brief.md").write_text("\n".join(brief) + "\n", encoding="utf-8")

        # Every run gets a fresh folder: old images cannot leak in, and an open
        # deck.pptx from a previous run does not block the new write.
        JOBS.mkdir(parents=True, exist_ok=True)
        run_out = JOBS / time.strftime("%Y%m%d-%H%M%S")
        n = 1
        base = run_out
        while run_out.exists():
            run_out = Path(str(base) + f"-{n}")
            n += 1
        run_out.mkdir(parents=True)
        with LOCK:
            STATE["out_dir"] = str(run_out)

        log(f"开始：{topic}")
        ensure_ollama()

        cmd = [
            sys.executable,
            "pipeline.py",
            "--topic-file",
            str(GUI_INPUT / "topic.txt"),
            "--brief",
            str(GUI_INPUT / "brief.md"),
            "--no-edit",
            "--template",
            template,
            "--output",
            str(run_out),
        ]
        if no_images:
            cmd.append("--no-images")

        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        env.setdefault("PPT_PIPELINE_PYTHON", sys.executable)

        log("正在跑流水线……")
        proc = subprocess.Popen(
            cmd,
            cwd=str(ROOT),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            stdin=subprocess.DEVNULL,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            env=env,
            creationflags=CREATE_NO_WINDOW,
        )
        assert proc.stdout is not None
        for line in proc.stdout:
            log(line)
        code = proc.wait()
        if code != 0:
            raise RuntimeError(f"流水线退出码 {code}。上面最后几行是线索。")

        deck = run_out / "deck.pptx"
        if not deck.exists():
            raise RuntimeError("跑完了但没找到 deck.pptx。")
        with LOCK:
            STATE["done"] = True
        log("做完了。")
    except Exception as exc:
        with LOCK:
            STATE["error"] = str(exc)
        log(f"出错：{exc}")
    finally:
        with LOCK:
            STATE["running"] = False


class Handler(BaseHTTPRequestHandler):
    server_version = "PPTOneClick/1.0"

    def log_message(self, fmt, *args):
        pass

    def _send(self, body: bytes, ctype: str, code: int = 200) -> None:
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj: dict, code: int = 200) -> None:
        self._send(json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8", code)

    def do_GET(self):
        path = self.path.split("?", 1)[0]
        if path in ("/", "/index.html"):
            html = (ROOT / "oneclick.html").read_text(encoding="utf-8")
            self._send(html.encode("utf-8"), "text/html; charset=utf-8")
        elif path == "/api/ping":
            self._json({"ok": True})
        elif path == "/api/status":
            with LOCK:
                state = {
                    "running": STATE["running"],
                    "done": STATE["done"],
                    "error": STATE["error"],
                    "log": list(STATE["log"]),
                }
            out = latest_out_dir()
            state["out_dir"] = str(out)
            state["deck_exists"] = (out / "deck.pptx").exists()
            state["report_exists"] = (out / "review" / "report.md").exists()
            rs = find_resumable()
            state["resumable"] = bool(rs)
            state["resumable_job"] = rs.name if rs else None
            self._json(state)
        else:
            self._send(b"not found", "text/plain; charset=utf-8", 404)

    def do_POST(self):
        path = self.path.split("?", 1)[0]
        if path == "/api/run":
            try:
                length = int(self.headers.get("Content-Length") or "0")
                payload = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
            except Exception:
                self._json({"ok": False, "error": "请求格式不对"}, 400)
                return
            with LOCK:
                if STATE["running"]:
                    self._json({"ok": False, "error": "正在跑上一条，等它跑完。"}, 409)
                    return
                STATE["running"] = True
                STATE["done"] = False
                STATE["error"] = None
                STATE["log"] = []
            threading.Thread(target=run_job, args=(payload,), daemon=True).start()
            self._json({"ok": True})
        elif path == "/api/open":
            try:
                length = int(self.headers.get("Content-Length") or "0")
                payload = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
                target = payload.get("target")
                out = latest_out_dir()
                files = {
                    "deck": out / "deck.pptx",
                    "folder": out,
                    "report": out / "review" / "report.md",
                }
                p = files.get(target or "")
                if p is None or not p.exists():
                    self._json({"ok": False, "error": "文件还没生成"}, 404)
                    return
                os.startfile(str(p))  # type: ignore[attr-defined]
                self._json({"ok": True})
            except Exception as exc:
                self._json({"ok": False, "error": str(exc)}, 500)
        else:
            self._send(b"not found", "text/plain; charset=utf-8", 404)


if __name__ == "__main__":
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"PPT one-click UI: http://{HOST}:{PORT}", flush=True)
    server.serve_forever()

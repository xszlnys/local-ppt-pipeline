# -*- coding: utf-8 -*-
"""Minimal local AI PPT pipeline (serial loading, draft-only, human review gate).

Stages:
  1. outline   : qwen3.5:4b-yu (Ollama) -> content JSON
  2. rewrite   : same model, 去 AI 味 + number/date guard
  3. unload    : ollama stop, wait VRAM free
  4. images    : Z-Image-Turbo via 小鲸画师 (ComfyUI) -> PNG, then /free VRAM
  5. build     : python-pptx 16:9 draft
  6. check     : deterministic bounds / overlap / fit / banned words
  7. report    : review/report.md + run_log.json + deck.pptx
"""
import argparse
import json
import os
import re
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

HERE = Path(__file__).resolve().parent
ROOT = HERE
sys.path.insert(0, str(HERE))

import checks  # noqa: E402
import deck  # noqa: E402
import vision_check  # noqa: E402

BANNED = checks.BANNED
NUM_RE = re.compile(r"\d+(?:\.\d+)?(?:%|年|月|日|小时|分钟|秒|GB|MB|G|页|步|行)?")
TRAIL_PUNCT = re.compile(r"[。．.；;，,]+$")
BULLET_LIMIT = 28
BULLET_TARGET = 22


def clean_text(s):
    return TRAIL_PUNCT.sub("", str(s or "").strip()).strip()


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


class Run:
    def __init__(self, config):
        self.config = config
        self.t0 = time.time()
        self.events = []
        self.gpu_samples = []

    def event(self, stage, **kw):
        rec = {"stage": stage, "t": round(time.time() - self.t0, 2), **kw}
        self.events.append(rec)
        log(f"{stage}: {kw}")


def gpu_stats():
    try:
        out = subprocess.check_output(
            ["nvidia-smi", "--query-gpu=memory.used,memory.total,temperature.gpu", "--format=csv,noheader,nounits"],
            text=True, timeout=10)
        parts = [p.strip() for p in out.strip().splitlines()[0].split(",")]
        used, total, temp = int(float(parts[0])), int(float(parts[1])), float(parts[2])
        return {"used_mb": used, "total_mb": total, "free_mb": total - used, "temp_c": temp}
    except Exception as e:
        return {"error": str(e)}


def http_json(url, payload=None, timeout=30):
    data = None
    headers = {}
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method="POST" if payload is not None else "GET")
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def http_bytes(url, timeout=30):
    with urllib.request.urlopen(url, timeout=timeout) as r:
        return r.read()


# ---------------- text ----------------
def ollama_chat(config, prompt):
    payload = {
        "model": config["text_model"],
        "messages": [{"role": "user", "content": prompt}],
        "stream": False,
        "think": False,
        "options": {"temperature": 0.45, "num_predict": 1800},
    }
    try:
        data = http_json(config["ollama_url"].rstrip("/") + "/api/chat", payload, timeout=600)
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", errors="replace")[:400]
        raise RuntimeError(f"Ollama HTTP {e.code}: {detail}")
    msg = data.get("message") or {}
    content = (msg.get("content") or "").strip()
    if not content:
        raise RuntimeError("Ollama returned empty content")
    return content


def parse_json_text(text):
    t = text.strip()
    t = re.sub(r"^```(?:json)?\s*", "", t)
    t = re.sub(r"\s*```$", "", t)
    try:
        return json.loads(t)
    except Exception:
        pass
    i, j = t.find("{"), t.rfind("}")
    if i >= 0 and j > i:
        return json.loads(t[i:j + 1])
    raise ValueError("模型输出不是合法 JSON：" + t[:200])


def normalize_content(raw, slide_count):
    if not isinstance(raw, dict):
        raise ValueError("内容 JSON 顶层不是对象")
    title = str(raw.get("title") or "未命名主题").strip()
    subtitle = str(raw.get("subtitle") or "").strip()
    slides = []
    for s in raw.get("slides") or []:
        if not isinstance(s, dict):
            continue
        heading = str(s.get("heading") or "").strip()
        bullets = [clean_text(b) for b in (s.get("bullets") or []) if str(b).strip()]
        image_prompt = str(s.get("image_prompt") or "").strip()
        if not heading and not bullets:
            continue
        layout = str(s.get("layout") or "auto").strip().lower()
        if layout not in ("auto", "image_right", "image_left", "bullets", "statement"):
            layout = "auto"
        slides.append({"heading": heading or "未命名页", "bullets": bullets[:5], "image_prompt": image_prompt,
                       "layout": layout})
    if not slides:
        raise ValueError("模型没有生成任何幻灯片")
    slides = slides[:slide_count + 1]
    return {"title": title, "subtitle": subtitle, "slides": slides}


def stop_ollama(config, run):
    exe = Path.home() / "AppData" / "Local" / "Programs" / "Ollama" / "ollama.exe"
    cmd = [str(exe) if exe.exists() else "ollama", "stop", config["text_model"]]
    try:
        subprocess.run(cmd, check=False, capture_output=True, timeout=30)
        log("已请求停止 Ollama 文本模型")
    except Exception as e:
        log(f"停止文本模型失败（继续）：{e}")
    target = config["gpu"]["vram_min_free_mb"]
    deadline = time.time() + 40
    while time.time() < deadline:
        st = gpu_stats()
        if "free_mb" in st and st["free_mb"] >= target:
            run.event("unload_ollama", gpu=st)
            return True
        time.sleep(1.5)
    st = gpu_stats()
    run.event("unload_ollama_timeout", gpu=st)
    return False


def rewrite_content(config, content, run):
    prompt_tpl = (ROOT / "prompts" / "rewrite.md").read_text(encoding="utf-8")
    draft_json = json.dumps(content, ensure_ascii=False, indent=2)
    prompt = prompt_tpl.replace("{draft_json}", draft_json)
    try:
        raw = ollama_chat(config, prompt)
        new = parse_json_text(raw)
        new = normalize_content(new, len(content["slides"]))
    except Exception as e:
        run.event("rewrite_failed", error=str(e))
        return content, [{"field": "*", "before": "", "after": "", "note": f"改写失败，已保留原稿：{e}"}]

    changes, reverts = [], []
    # structure must match
    if len(new["slides"]) != len(content["slides"]):
        run.event("rewrite_rejected", reason="slide count changed")
        return content, [{"field": "*", "note": "改写改变了页数，已整体回退原稿"}]

    def guard(field, before, after, parent_new, key, idx=None):
        before = str(before or "").strip()
        after = str(after or "").strip()
        if not after:
            reverts.append({"field": field, "reason": "empty"})
            return before
        nb, na = Counter(NUM_RE.findall(before)), Counter(NUM_RE.findall(after))
        if nb != na:
            reverts.append({"field": field, "reason": f"数字变化 {dict(nb)} -> {dict(na)}", "before": before, "after": after})
            return before
        if before != after:
            changes.append({"field": field, "before": before, "after": after})
        return after

    out = {"title": guard("title", content["title"], new.get("title"), new, "title"),
           "subtitle": guard("subtitle", content["subtitle"], new.get("subtitle"), new, "subtitle"),
           "slides": []}
    for i, (os_, ns_) in enumerate(zip(content["slides"], new["slides"])):
        ob = [str(b) for b in os_.get("bullets", [])]
        nb = [str(b) for b in ns_.get("bullets", [])]
        if len(ob) != len(nb):
            reverts.append({"field": f"slide{i+1}.bullets", "reason": "条数变化"})
            nb = ob
        else:
            nb2 = []
            for j, (b0, b1) in enumerate(zip(ob, nb)):
                nb2.append(guard(f"slide{i+1}.bullets[{j+1}]", b0, b1, ns_, "bullets", j))
            nb = nb2
        out["slides"].append({
            "heading": guard(f"slide{i+1}.heading", os_["heading"], ns_.get("heading"), ns_, "heading"),
            "bullets": nb,
            "image_prompt": os_.get("image_prompt", ""),
            "layout": os_.get("layout", "auto"),
        })
    if reverts:
        run.event("rewrite_guard_reverts", reverts=reverts)
    run.event("rewrite_done", changes=len(changes), reverts=len(reverts))
    notes = [{"field": c["field"], "before": c["before"], "after": c["after"]} for c in changes]
    notes += [{"field": r["field"], "before": r.get("before", ""), "after": "", "note": r["reason"]} for r in reverts]
    return out, notes


def shorten_long_bullets(config, content, run):
    """LLM-assisted guard: if a bullet is too long, ask the (already loaded) text model to shorten it
    one by one. Rejects any rewritten bullet that is not shorter, still too long, or changes numbers."""
    changed, failed = 0, 0
    for si, s in enumerate(content["slides"]):
        for bi, b in enumerate(s.get("bullets", [])):
            if len(b) <= BULLET_LIMIT:
                continue
            prompt = (
                f"把下面这句 PPT 要点改短，整句不超过 {BULLET_TARGET} 个字符（中英文、标点都算），"
                "保留原意、数字和专有名词，不新增信息。只输出改短后的这一句话，不要引号、编号或解释：\n" + b
            )
            try:
                raw = ollama_chat(config, prompt)
            except Exception:
                failed += 1
                continue
            lines = [ln.strip() for ln in raw.strip().splitlines() if ln.strip()]
            if not lines:
                failed += 1
                continue
            cand = lines[0]
            cand = re.sub(r"^(改短后|改写后|答案|要点)\s*[:：]\s*", "", cand)
            cand = re.sub(r"^[\-\*•\d\.、\s]+", "", cand).strip().strip("\"'“”")
            cand = clean_text(cand)
            if (cand and len(cand) <= BULLET_LIMIT and len(cand) < len(b)
                    and Counter(NUM_RE.findall(cand)) == Counter(NUM_RE.findall(b))):
                content["slides"][si]["bullets"][bi] = cand
                changed += 1
            else:
                failed += 1
    run.event("bullets_shortened", changed=changed, failed=failed)
    return content


# ---------------- images ----------------
def ensure_imagegen(config, run):
    base = config["imagegen_url"].rstrip("/")
    try:
        st = http_json(base + "/api/status", timeout=3)
        if st.get("ready"):
            return True
    except Exception:
        pass
    script = (ROOT / config.get("imagegen_script", "../local-model/imagegen/server.py")).resolve()
    if script.exists():
        # launch the bundled image service (pythonw if available) — it spawns ComfyUI if needed
        pyw = Path(sys.executable).with_name("pythonw.exe")
        exe = str(pyw if pyw.exists() else sys.executable)
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        env = os.environ.copy()
        if config.get("comfy_root"):
            env["COMFY_ROOT"] = str(config["comfy_root"])
        subprocess.Popen([exe, str(script)], cwd=str(script.parent), env=env, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=flags)
        log(f"已尝试启动本地生图服务：{script}")
    deadline = time.time() + 180
    while time.time() < deadline:
        try:
            st = http_json(base + "/api/status", timeout=5)
            if st.get("ready"):
                run.event("imagegen_ready", status=st)
                return True
        except Exception:
            pass
        time.sleep(2)
    raise RuntimeError("小鲸画师服务 180 秒内未就绪，请先双击桌面「小鲸画师」确认能出图")


def stop_comfy_process(run):
    """Close the ComfyUI server after a run so it doesn't idle in RAM/VRAM; 小鲸画师 relaunches it on demand."""
    try:
        cmd = ("Get-NetTCPConnection -LocalPort 8188 -State Listen -ErrorAction SilentlyContinue | "
               "ForEach-Object { Stop-Process -Id $_.OwningProcess -Force -ErrorAction SilentlyContinue }")
        subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True, timeout=30)
        time.sleep(2)
        run.event("comfy_stopped", gpu=gpu_stats())
    except Exception as e:
        run.event("comfy_stop_failed", error=str(e))


def free_comfy(run):
    try:
        req = urllib.request.Request(
            "http://127.0.0.1:8188/free",
            data=json.dumps({"unload_models": True, "free_memory": True}).encode(),
            headers={"Content-Type": "application/json"}, method="POST")
        urllib.request.urlopen(req, timeout=10).read()
        time.sleep(2)
        run.event("comfy_free", gpu=gpu_stats())
    except Exception as e:
        run.event("comfy_free_failed", error=str(e))


class ThermalPause(Exception):
    """Raised when the card stays too hot after the cooldown wait."""


def existing_image(path):
    try:
        return Path(path).exists() and Path(path).stat().st_size > 5000
    except Exception:
        return False


def wait_for_cooldown(config, run, tag):
    """Unload image models, wait until the GPU cools, then let the caller retry."""
    limit = float(config["gpu"].get("temp_limit_c", 80))
    resume_c = float(config["gpu"].get("temp_resume_c", max(50, limit - 12)))
    poll_s = int(config["gpu"].get("cooldown_poll_s", 10))
    max_s = int(config["gpu"].get("cooldown_max_min", 20)) * 60

    free_comfy(run)
    st = gpu_stats()
    run.event(f"{tag}_cooldown_start", gpu=st, resume_c=resume_c)
    log(f"温度 {st.get('temp_c', '?')}°C 超过 {limit:g}°C：先停手、卸掉生图模型，等降到 {resume_c:g}°C 以下再接着做。")
    t0 = time.time()
    last_note = 0.0
    while time.time() - t0 < max_s:
        time.sleep(poll_s)
        st = gpu_stats()
        if "temp_c" in st:
            run.gpu_samples.append(st)
            temp = st["temp_c"]
            waited = time.time() - t0
            if temp <= resume_c:
                run.event(f"{tag}_cooldown_done", waited=round(waited, 1), gpu=st)
                log(f"降到 {temp}°C 了，继续。")
                return True
            if waited - last_note >= 60:
                log(f"还在等温度下降：{temp}°C（已经等了 {int(waited)} 秒，目标 ≤{resume_c:g}°C）")
                last_note = waited
    raise ThermalPause(f"温度等了 {max_s // 60} 分钟还没降下来，先暂停。凉了以后用「继续上次」接着做。")


def _generate_one_image(base, prompt, w, h, steps, i, config, run):
    """Generate one image; on high temperature wait for cooldown and retry instead of skipping."""
    img_dir = run._out_dir / "images"
    while True:
        log(f"出图 {i}/{run._slide_total}：{prompt[:40]}…")
        try:
            resp = http_json(base + "/api/generate", {"prompt": prompt, "width": w, "height": h, "steps": steps, "seed": 0}, timeout=30)
            pid = resp["prompt_id"]
        except Exception as e:
            run.event(f"image_{i}_submit_failed", error=str(e))
            return None
        t0 = time.time()
        wait_reason = None
        while time.time() - t0 < 420:
            st = gpu_stats()
            run.gpu_samples.append(st)
            if st.get("temp_c", 0) > config["gpu"]["temp_limit_c"]:
                run.event(f"image_{i}_temp_guard", gpu=st)
                wait_for_cooldown(config, run, f"image_{i}")
                ensure_imagegen(config, run)
                wait_reason = "cooldown"
                break
            try:
                res = http_json(base + f"/api/result?prompt_id={urllib.parse.quote(pid)}", timeout=15)
            except Exception:
                time.sleep(2)
                continue
            if res.get("error"):
                run.event(f"image_{i}_failed", error=res["error"])
                return None
            if res.get("done"):
                if not res.get("images"):
                    run.event(f"image_{i}_failed", error="empty result")
                    return None
                img = res["images"][0]
                q = urllib.parse.urlencode({"filename": img["filename"], "subfolder": img.get("subfolder", ""), "type": img.get("type", "output")})
                try:
                    data = http_bytes(base + "/image?" + q, timeout=60)
                    path = img_dir / f"slide_{i:02d}.png"
                    path.write_bytes(data)
                    run.event(f"image_{i}_done", seconds=round(time.time() - t0, 1), path=str(path), gpu=gpu_stats())
                    return str(path)
                except Exception as e:
                    run.event(f"image_{i}_download_failed", error=str(e))
                    return None
            time.sleep(2)
        if wait_reason == "cooldown":
            continue
        run.event(f"image_{i}_timeout")
        return None


def generate_images(config, content, out_dir, run):
    base = config["imagegen_url"].rstrip("/")
    img_dir = out_dir / "images"
    img_dir.mkdir(parents=True, exist_ok=True)
    w, h = config["image_size"]["width"], config["image_size"]["height"]
    steps = int(config["image_steps"])
    images = []
    made = 0
    max_imgs = int(config.get("max_images", 3))
    run._out_dir = out_dir
    run._slide_total = len(content["slides"])
    for i, slide in enumerate(content["slides"], start=1):
        prompt = (slide.get("image_prompt") or "").strip()
        if not prompt or made >= max_imgs:
            images.append(None)
            continue
        existing = img_dir / f"slide_{i:02d}.png"
        if existing_image(existing):
            images.append(str(existing))
            made += 1
            run.event(f"image_{i}_reused", path=str(existing))
            continue
        path = _generate_one_image(base, prompt, w, h, steps, i, config, run)
        if path:
            images.append(path)
            made += 1
        else:
            images.append(None)
    free_comfy(run)
    return images


def apply_edits(config, images, out_dir, run, edits_file):
    """Optional edit stage: input/edits.json = {"2": "把背景改成暖色黄昏..."} (1-based slide index).
    Calls FLUX.2 Klein 4B via 小鲸画师 /api/edit on the generated image; keeps the original untouched."""
    edits_file = Path(edits_file)
    if not edits_file.exists():
        return images, []
    try:
        edits = json.loads(edits_file.read_text(encoding="utf-8") or "{}")
    except Exception as e:
        run.event("edits_bad_json", error=str(e))
        return images, []
    if not isinstance(edits, dict) or not edits:
        return images, []
    base = config["imagegen_url"].rstrip("/")
    ensure_imagegen(config, run)
    notes = []
    for k, prompt in edits.items():
        try:
            idx = int(str(k)) - 1
        except Exception:
            continue
        prompt = str(prompt or "").strip()
        if not prompt or idx < 0 or idx >= len(images) or not images[idx] or not Path(images[idx]).exists():
            run.event(f"edit_skip_slide_{k}")
            continue
        new_path = out_dir / "images" / f"slide_{idx+1:02d}_edited.png"
        if existing_image(new_path):
            old_path = images[idx]
            images[idx] = str(new_path)
            notes.append({"slide": idx + 1, "prompt": prompt, "source": old_path, "edited": str(new_path),
                          "seconds": 0, "resumed": True})
            run.event(f"edit_{idx+1}_reused", path=str(new_path))
            continue
        while True:
            log(f"改图 第 {idx + 1} 页：{prompt[:40]}…")
            try:
                resp = http_json(base + "/api/edit", {
                    "image_path": str(images[idx]), "prompt": prompt, "seed": 0, "steps": 4}, timeout=30)
                pid = resp["prompt_id"]
            except Exception as e:
                run.event(f"edit_{idx+1}_submit_failed", error=str(e))
                break
            t0 = time.time()
            done, result, wait_reason = False, None, None
            while time.time() - t0 < 420:
                st = gpu_stats()
                if "free_mb" in st:
                    run.gpu_samples.append(st)
                if st.get("temp_c", 0) > config["gpu"]["temp_limit_c"]:
                    run.event(f"edit_{idx+1}_temp_guard", gpu=st)
                    wait_for_cooldown(config, run, f"edit_{idx+1}")
                    ensure_imagegen(config, run)
                    wait_reason = "cooldown"
                    break
                try:
                    res = http_json(base + f"/api/result?prompt_id={urllib.parse.quote(pid)}", timeout=15)
                except Exception:
                    time.sleep(2)
                    continue
                if res.get("error"):
                    run.event(f"edit_{idx+1}_failed", error=res["error"])
                    break
                if res.get("done"):
                    result, done = res, True
                    break
                time.sleep(2)
            if wait_reason == "cooldown":
                continue
            if not done or not result or not result.get("images"):
                break
            img = result["images"][0]
            q = urllib.parse.urlencode({"filename": img["filename"], "subfolder": img.get("subfolder", ""), "type": img.get("type", "output")})
            try:
                data = http_bytes(base + "/image?" + q, timeout=60)
                new_path.write_bytes(data)
                old_path = images[idx]
                images[idx] = str(new_path)
                note = {"slide": idx + 1, "prompt": prompt, "source": old_path, "edited": str(new_path),
                        "seconds": round(time.time() - t0, 1)}
                notes.append(note)
                run.event(f"edit_{idx+1}_done", seconds=note["seconds"], path=str(new_path), gpu=gpu_stats())
            except Exception as e:
                run.event(f"edit_{idx+1}_download_failed", error=str(e))
            break
    free_comfy(run)
    return images, notes


# ---------------- report ----------------
def write_report(run, config, out_dir, topic, content, rewrite_notes, images, check_res, vision_res=None, template=None, edit_notes=None):
    events = run.events
    gpu_samples = [g for g in run.gpu_samples if "free_mb" in g]
    peak_used = max((g["used_mb"] for g in gpu_samples), default=None)
    min_free = min((g["free_mb"] for g in gpu_samples), default=None)
    max_temp = max((g.get("temp_c", 0) for g in gpu_samples), default=None)
    total_mb = gpu_samples[0]["total_mb"] if gpu_samples else None

    lines = []
    lines.append("# PPT 草稿审阅报告\n")
    lines.append(f"- 主题：{topic}")
    lines.append(f"- 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"- 文本模型：`{config['text_model']}`（Ollama，串行加载）")
    lines.append(f"- 生图模型：Z-Image-Turbo FP8（小鲸画师 / ComfyUI）")
    tpl_name = (template or {}).get("name", config.get("template", "deep-sea"))
    lines.append(f"- 模板：`{tpl_name}`（{config.get('template', 'deep-sea')}）")
    lines.append(f"- 产出文件：`{out_dir / 'deck.pptx'}`")
    lines.append("\n> 这是 AI 生成的**草稿**。核心观点、事实核对、最终署名由作者完成。\n")

    lines.append("## 1. 内容草稿\n")
    lines.append(f"**{content['title']}** — {content['subtitle']}\n")
    for i, s in enumerate(content["slides"], start=1):
        lines.append(f"### 第 {i} 页：{s['heading']}")
        for b in s["bullets"]:
            lines.append(f"- {b}")
        if s.get("image_prompt"):
            lines.append(f"- 配图提示词：{s['image_prompt']}")
        lines.append("")

    all_text = json.dumps(content, ensure_ascii=False)
    nums = sorted(set(NUM_RE.findall(all_text)))
    lines.append("### 待核对的数字 / 日期（自动提取）\n")
    if nums:
        lines.append("- " + "、".join(nums))
        lines.append("- 以上数字/日期来自草稿正文，发布前请逐条对照原始资料。")
    else:
        lines.append("- 正文未出现数字或日期。")
    lines.append("")

    if edit_notes:
        lines.append("### 改图记录（FLUX.2 Klein 4B，蒸馏 4 步）\n")
        for n in edit_notes:
            lines.append(f"- 第 {n['slide']} 页：{n['prompt']}（{n['seconds']}s）→ `{n['edited']}`")
        lines.append("")

    lines.append("## 2. 去 AI 味改写记录（供核对）\n")
    if not rewrite_notes:
        lines.append("- 本次未改写或没有改动。")
    else:
        for n in rewrite_notes[:40]:
            if n.get("note"):
                lines.append(f"- `{n['field']}`：{n['note']}（已回退：{n.get('before', '')[:50]}）")
            else:
                lines.append(f"- `{n['field']}`：{n['before']} → {n['after']}")
    lines.append("")

    lines.append("## 3. 布局检查（确定性）\n")
    lines.append(f"- 结果：{'通过' if check_res['ok'] else '有错误'}；错误 {check_res['errors']}，警告 {check_res['warnings']}")
    for it in check_res["issues"]:
        lines.append(f"- [{it['severity']}] 第 {it['slide']} 页 · {it['code']}：{it['message']}")
    if not check_res["issues"]:
        lines.append("- 未发现越界、重叠、溢出风险或禁用词。")
    lines.append("")

    lines.append("## 4. 视觉抽查（本地视觉模型，仅粗检）\n")
    if not vision_res:
        lines.append("- 本次未执行视觉抽查。")
    elif vision_res.get("error"):
        lines.append(f"- 视觉抽查未完成：{vision_res['error']}")
    else:
        lines.append(f"- 模型：`{vision_res.get('model')}`；截图在 `{vision_res.get('render_dir')}`")
        lines.append("- 说明：视觉模型只做粗检，可能误报或漏报；最终以人工在 PowerPoint 里过一遍为准。")
        for it in vision_res.get("slides", []):
            if it.get("error"):
                lines.append(f"- 第 {it['slide']} 页：无法判定（{it['error']}）")
                continue
            verdict = "通过" if it.get("pass") else "有问题"
            lines.append(f"- 第 {it['slide']} 页：{verdict}")
            for iss in it.get("issues", []):
                lines.append(f"  - [{iss.get('severity')}] {iss.get('type')}：{iss.get('detail')}")
    lines.append("")

    lines.append("## 5. 显存 / 温度 / 耗时\n")
    lines.append(f"- 总耗时：{round(time.time() - run.t0, 1)} 秒")
    outline_ev = next((e for e in events if e["stage"] == "outline_done"), None)
    if outline_ev and isinstance(outline_ev.get("gpu"), dict) and "free_mb" in outline_ev["gpu"]:
        g = outline_ev["gpu"]
        lines.append(f"- 文本阶段（大纲完成时）显存：{g['used_mb']} MiB / {g['total_mb']} MiB；余量 {g['free_mb']} MiB；温度 {g['temp_c']}°C")
        if g["free_mb"] < config["gpu"]["vram_min_free_mb"]:
            lines.append(f"- ⚠️ 文本阶段余量低于预设阈值 {config['gpu']['vram_min_free_mb']} MiB。")
    if peak_used is not None:
        lines.append(f"- 生图/改图阶段采样峰值显存：{peak_used} MiB / {total_mb} MiB；最低余量 {min_free} MiB；最高温度 {max_temp}°C")
        if min_free is not None and min_free < config["gpu"]["vram_min_free_mb"]:
            lines.append(f"- ⚠️ 余量低于预设阈值 {config['gpu']['vram_min_free_mb']} MiB，需要改用更小量化或降分辨率。")
    for e in events:
        g = e.get("gpu")
        extra = f"；显存 {g['used_mb']}MiB 温度 {g['temp_c']}°C" if isinstance(g, dict) and "used_mb" in g else ""
        lines.append(f"- `{e['stage']}` @ {e['t']}s{extra}")
    lines.append("")

    lines.append("## 6. 人工核对清单（发布前必做）\n")
    lines.append("- [ ] 观点是否认同，是否愿意用自己的名字署名")
    lines.append("- [ ] 数字、日期、专有名词、英文缩写逐条核对")
    lines.append("- [ ] 配图是否得体，有无乱码文字/扭曲人脸")
    lines.append("- [ ] 在 PowerPoint 里过一遍每页版式与动画")
    lines.append("- [ ] 把最终核对过的版本另存发布，不直接发布本草稿")
    lines.append("")

    (out_dir / "review").mkdir(exist_ok=True)
    (out_dir / "review" / "report.md").write_text("\n".join(lines), encoding="utf-8")
    json.dump({
        "topic": topic,
        "config": config,
        "events": events,
        "gpu_peak_used_mb": peak_used,
        "gpu_min_free_mb": min_free,
        "gpu_max_temp_c": max_temp,
        "checks": check_res,
        "vision": vision_res,
        "rewrite_notes": rewrite_notes,
        "edits": edit_notes or [],
        "images": images,
    }, open(out_dir / "run_log.json", "w", encoding="utf-8"), ensure_ascii=False, indent=2)


def load_template(name):
    base = ROOT / "templates"
    p = Path(name)
    if not p.exists():
        p = base / (name if name.endswith(".json") else name + ".json")
    if not p.exists():
        raise FileNotFoundError(f"找不到模板：{name}（可选：{', '.join(x.stem for x in base.glob('*.json'))}）")
    tpl = json.loads(p.read_text(encoding="utf-8"))
    for key in ("cover_bg", "cover_ink", "page_bg", "page_ink", "page_muted", "accent"):
        if key not in (tpl.get("colors") or {}):
            raise ValueError(f"模板 {p.name} 缺少颜色 {key}")
    tpl["_path"] = str(p)
    return tpl


def apply_image_style(content, template):
    """Append the template's image-style suffix to every visual prompt (idempotent)."""
    style = str(template.get("image_style") or "").strip()
    if not style:
        return
    for slide in content.get("slides", []):
        prompt = str(slide.get("image_prompt") or "").strip()
        if not prompt or style in prompt:
            continue
        slide["image_prompt"] = prompt.rstrip("。；; ") + "。" + style


# ---------------- main ----------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--topic", default="")
    ap.add_argument("--topic-file", default="")
    ap.add_argument("--brief", default="", help="作者简报文件；默认读取 input/brief.md（存在时）")
    ap.add_argument("--no-rewrite", action="store_true")
    ap.add_argument("--no-images", action="store_true")
    ap.add_argument("--no-vision", action="store_true")
    ap.add_argument("--no-edit", action="store_true")
    ap.add_argument("--edits", default="", help="改图指令 JSON；默认 input/edits.json")
    ap.add_argument("--template", default="", help="templates/<name>.json 的名字或自定路径")
    ap.add_argument("--slides", type=int, default=0)
    ap.add_argument("--output", default="")
    ap.add_argument("--resume", default="", help="已有的输出目录：接着没做完的图/排版继续跑")
    args = ap.parse_args()

    config = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
    local_cfg = ROOT / "config.local.json"
    if local_cfg.exists():
        try:
            config.update(json.loads(local_cfg.read_text(encoding="utf-8")))
        except Exception as e:
            log(f"config.local.json 读取失败，已忽略：{e}")
    if args.no_rewrite:
        config["rewrite"] = False
    if args.slides:
        config["content_slides"] = args.slides
    if args.no_images:
        config["max_images"] = 0
    if args.no_vision:
        config["vision_check"] = False
    if args.template:
        config["template"] = args.template

    resume_dir = Path(args.resume).resolve() if args.resume else None
    content = None
    if resume_dir:
        state_file = resume_dir / "state.json"
        if not state_file.exists():
            sys.exit(f"找不到续跑状态文件：{state_file}")
        state = json.loads(state_file.read_text(encoding="utf-8"))
        out_dir = resume_dir
        topic = str(state.get("topic", "")).strip()
        if state.get("template"):
            config["template"] = state["template"]
        if state.get("max_images") == 0:
            config["max_images"] = 0
        if state.get("no_edit"):
            args.no_edit = True
        out_dir.mkdir(parents=True, exist_ok=True)
        if not topic or not (out_dir / "content_final.json").exists():
            sys.exit("上次的任务还没走到内容那一步，没法续跑，只能重新开始。")
        content = json.loads((out_dir / "content_final.json").read_text(encoding="utf-8"))
        template = load_template(config.get("template", "deep-sea"))
        apply_image_style(content, template)
    else:
        topic = args.topic.strip()
        if not topic:
            tf = Path(args.topic_file) if args.topic_file else ROOT / "input" / "topic.txt"
            if not tf.exists():
                sys.exit("缺少主题：用 --topic 传入，或在 input/topic.txt 里写主题")
            topic = tf.read_text(encoding="utf-8").strip()
        if not topic:
            sys.exit("主题为空")
        template = load_template(config.get("template", "deep-sea"))
        out_dir = Path(args.output) if args.output else ROOT / "output" / "latest"
        out_dir.mkdir(parents=True, exist_ok=True)
        (out_dir / "state.json").write_text(json.dumps({
            "topic": topic,
            "template": config.get("template", "deep-sea"),
            "max_images": int(config.get("max_images", 3)),
            "no_edit": bool(args.no_edit),
            "completed": False,
        }, ensure_ascii=False, indent=2), encoding="utf-8")

    run = Run(config)
    log(f"主题：{topic}")
    run.event("gpu_start", gpu=gpu_stats())

    # Make sure ComfyUI from an earlier session isn't still holding VRAM before the text stage.
    try:
        urllib.request.urlopen("http://127.0.0.1:8188/system_stats", timeout=1).read()
        free_comfy(run)
    except Exception:
        pass

    rewrite_notes = []
    if resume_dir:
        run.event("resume_start", out_dir=str(out_dir), slides=len(content["slides"]))
        log("从上次停下的地方继续：内容不重写，已经有的图直接复用。")
    else:
        # 1. outline
        brief_file = Path(args.brief) if args.brief else ROOT / "input" / "brief.md"
        brief = brief_file.read_text(encoding="utf-8").strip() if brief_file.exists() else ""
        tpl = (ROOT / "prompts" / "outline.md").read_text(encoding="utf-8")
        outline_prompt = (tpl.replace("{topic}", topic).replace("{content_slides}", str(config["content_slides"]))
                          .replace("{brief}", brief or "（未提供简报，只有主题）"))
        raw = ollama_chat(config, outline_prompt)
        content = normalize_content(parse_json_text(raw), int(config["content_slides"]))
        (out_dir / "content_original.json").write_text(json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8")
        run.event("outline_done", slides=len(content["slides"]), title=content["title"], gpu=gpu_stats())

        # 2. rewrite (still text stage, same loaded model)
        if config.get("rewrite", True):
            content, rewrite_notes = rewrite_content(config, content, run)
        content = shorten_long_bullets(config, content, run)
        apply_image_style(content, template)
        (out_dir / "content_final.json").write_text(json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3. unload text model before image stage
    stop_ollama(config, run)

    # 4. images
    images = [None] * len(content["slides"])
    if int(config.get("max_images", 0)) > 0:
        ensure_imagegen(config, run)
        images = generate_images(config, content, out_dir, run)
    else:
        run.event("images_skipped")

    # 4b. optional image edit pass (FLUX.2 Klein 4B) — input/edits.json maps slide number -> edit instruction
    edit_notes = []
    if not args.no_edit and any(images):
        edits_file = Path(args.edits) if args.edits else ROOT / "input" / "edits.json"
        images, edit_notes = apply_edits(config, images, out_dir, run, edits_file)

    # 5. build pptx
    pptx_path = deck.build_deck(content, images, out_dir / "deck.pptx", template)
    run.event("deck_built", path=pptx_path, template=template.get("name", config.get("template")))

    # 6. deterministic checks
    check_res = checks.check_pptx(pptx_path)
    run.event("checks_done", ok=check_res["ok"], errors=check_res["errors"], warnings=check_res["warnings"])

    # 6b. visual layout check with the local vision model (PowerPoint renders slides -> Qwen vision)
    vision_res = None
    if config.get("vision_check", True):
        run.event("vision_start", gpu=gpu_stats())
        vision_res = vision_check.run_visual_check(config, out_dir, pptx_path, log=log)
        v_issues = sum(len(s.get("issues", [])) for s in vision_res.get("slides", []))
        v_failed = sum(1 for s in vision_res.get("slides", []) if s.get("error") or s.get("pass") is False)
        run.event("vision_done", slides=len(vision_res.get("slides", [])), issues=v_issues, flagged=v_failed,
                  error=vision_res.get("error"), gpu=gpu_stats())

    # 6c. release services so nothing idles in VRAM/RAM after the run
    if config.get("shutdown_services_after_run", True):
        stop_ollama(config, run)
        stop_comfy_process(run)

    # 7. report
    write_report(run, config, out_dir, topic, content, rewrite_notes, images, check_res, vision_res, template, edit_notes)
    try:
        state_path = out_dir / "state.json"
        state = json.loads(state_path.read_text(encoding="utf-8")) if state_path.exists() else {}
        state.update({"completed": True, "deck": str(pptx_path), "updated_at": datetime.now().isoformat(timespec="seconds")})
        state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass
    log(f"完成：{pptx_path}")
    log(f"报告：{out_dir / 'review' / 'report.md'}")
    if not check_res["ok"]:
        log(f"注意：布局检查有 {check_res['errors']} 个错误，请看报告")


if __name__ == "__main__":
    try:
        main()
    except ThermalPause as e:
        log(f"已暂停：{e}")
        sys.exit(2)

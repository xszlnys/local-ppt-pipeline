# -*- coding: utf-8 -*-
"""Render PPTX slides with PowerPoint and do a coarse visual layout check using the local Qwen vision model."""
import base64
import json
import re
import shutil
import subprocess
import urllib.request
from pathlib import Path

PROMPT = (
    "你是幻灯片版式检查员。下面是一张 16:9 PPT 页面的截图。只检查版式，不改内容，不评价观点和文采。"
    "逐项判断是否有：文字被裁切或溢出、文字与图片或其他元素重叠、字号太小看不清、配图缺失或异常、其他明显版面错误。"
    '只输出 JSON，不要 markdown，不要解释：{"pass": true, "issues": [{"type": "overflow|overlap|small_text|image|other", '
    '"severity": "error|warn", "detail": "一句话指出位置和问题"}]}。没有问题时 issues 为空数组。'
)


def _render(pptx_path, render_dir, timeout=180):
    render_dir = Path(render_dir)
    render_dir.mkdir(parents=True, exist_ok=True)
    script = Path(__file__).resolve().parent / "render_slides.ps1"
    shell = shutil.which("pwsh") or shutil.which("powershell")
    if not shell:
        return None, "找不到 PowerShell，无法渲染幻灯片"
    cmd = [shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
           "-Pptx", str(pptx_path), "-OutDir", str(render_dir)]
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except Exception as e:
        return None, f"PowerPoint 渲染失败：{e}"
    if p.returncode != 0:
        msg = (p.stderr or p.stdout or "").strip()[:300]
        return None, f"PowerPoint 渲染失败（exit {p.returncode}）：{msg}"
    pngs = sorted(render_dir.glob("slide_*.png"))
    if not pngs:
        return None, "PowerPoint 没有导出任何页面截图"
    return pngs, None


def _ask_vision(config, png_path, timeout=300):
    b64 = base64.b64encode(Path(png_path).read_bytes()).decode("ascii")
    model = config.get("vision_model") or config["text_model"]
    payload = {
        "model": model,
        "messages": [{"role": "user", "content": PROMPT, "images": [b64]}],
        "stream": False,
        "think": False,
        "options": {"temperature": 0.1, "num_predict": 500},
    }
    req = urllib.request.Request(
        config["ollama_url"].rstrip("/") + "/api/chat",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as r:
        data = json.loads(r.read().decode("utf-8"))
    return (data.get("message") or {}).get("content") or ""


def _parse(text):
    t = text.strip()
    t = re.sub(r"^```(?:json)?\s*", "", t)
    t = re.sub(r"\s*```$", "", t)
    try:
        obj = json.loads(t)
    except Exception:
        i, j = t.find("{"), t.rfind("}")
        if i < 0 or j <= i:
            return None
        obj = json.loads(t[i:j + 1])
    if not isinstance(obj, dict):
        return None
    issues = obj.get("issues") or []
    if not isinstance(issues, list):
        issues = []
    clean = []
    for it in issues:
        if isinstance(it, dict):
            clean.append({
                "type": str(it.get("type") or "other")[:30],
                "severity": str(it.get("severity") or "warn")[:10],
                "detail": str(it.get("detail") or "")[:300],
            })
    passed = obj.get("pass")
    if passed is None:
        passed = len(clean) == 0
    return {"pass": bool(passed), "issues": clean}


def run_visual_check(config, out_dir, pptx_path, log=print):
    """Returns {model, render_dir, slides:[{slide, pass, issues, error?}], error?}."""
    out_dir = Path(out_dir)
    render_dir = out_dir / "render"
    pngs, err = _render(pptx_path, render_dir)
    if err:
        return {"model": config.get("vision_model") or config["text_model"], "render_dir": str(render_dir),
                "slides": [], "error": err}
    results = []
    for idx, png in enumerate(pngs, start=1):
        item = {"slide": idx, "image": str(png)}
        try:
            raw = _ask_vision(config, png)
            parsed = _parse(raw)
            if parsed is None:
                item.update({"pass": None, "issues": [], "error": "模型输出无法解析为 JSON", "raw": raw[:400]})
            else:
                item.update(parsed)
            log(f"视觉抽查 第 {idx} 页：{'通过' if item.get('pass') else ('未通过' if item.get('pass') is False else '无法判定')}"
                + (f"（{len(item['issues'])} 条）" if item.get("issues") else ""))
        except Exception as e:
            item.update({"pass": None, "issues": [], "error": str(e)})
            log(f"视觉抽查 第 {idx} 页失败：{e}")
        results.append(item)
    return {"model": config.get("vision_model") or config["text_model"], "render_dir": str(render_dir),
            "slides": results, "error": None}

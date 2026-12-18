#!/usr/bin/env python
"""Download the open model weights used by ppt-pipeline (Windows; uses curl.exe for resumable chunks).

Usage:
  python tools/download_models.py --comfy-root D:/ComfyUI_windows_portable
  python tools/download_models.py --comfy-root ... --only zimage   # skip FLUX edit model
  python tools/download_models.py --comfy-root ... --only flux
"""
import argparse
import json
import math
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

MODELS = [
    # name, url, size_bytes, chunks, target subfolder under ComfyUI/models
    ("z_image_turbo_fp8_e4m3fn.safetensors",
     "https://modelscope.cn/models/drbaph/Z-Image-Turbo-FP8/resolve/master/z_image_turbo_fp8_e4m3fn.safetensors",
     6154958896, 8, "diffusion_models", "zimage"),
    ("qwen_3_4b_fp8_mixed.safetensors",
     "https://modelscope.cn/models/Comfy-Org/z_image_turbo/resolve/master/split_files/text_encoders/qwen_3_4b_fp8_mixed.safetensors",
     5631994051, 8, "text_encoders", "zimage"),
    ("ae.safetensors",
     "https://modelscope.cn/models/Comfy-Org/z_image_turbo/resolve/master/split_files/vae/ae.safetensors",
     336211292, 2, "vae", "zimage"),
    ("flux-2-klein-4b-fp8.safetensors",
     "https://modelscope.cn/models/black-forest-labs/FLUX.2-klein-4b-fp8/resolve/master/flux-2-klein-4b-fp8.safetensors",
     4070624520, 8, "diffusion_models", "flux"),
    ("flux2-vae.safetensors",
     "https://modelscope.cn/models/Comfy-Org/flux2-klein-4b/resolve/master/split_files/vae/flux2-vae.safetensors",
     336211292, 2, "vae", "flux"),
]


def download(url, size, chunks, dest, name):
    if dest.exists() and dest.stat().st_size == size:
        print(f"[skip] {name} already complete", flush=True)
        return True
    dest.parent.mkdir(parents=True, exist_ok=True)
    parts = dest.parent / (dest.name + ".parts")
    parts.mkdir(exist_ok=True)
    chunk_size = math.ceil(size / chunks)
    ranges = []
    for i in range(chunks):
        start = i * chunk_size
        if start >= size:
            break
        ranges.append((i, start, min(start + chunk_size - 1, size - 1)))

    def work(item):
        i, start, end = item
        part = parts / f"{i}.part"
        if part.exists() and part.stat().st_size == end - start + 1:
            return True
        for _ in range(4):
            p = subprocess.run(["curl.exe", "-sL", "--retry", "30", "--retry-all-errors", "--retry-delay", "2",
                                "-r", f"{start}-{end}", "-o", str(part), url])
            if p.returncode == 0 and part.exists() and part.stat().st_size == end - start + 1:
                return True
            time.sleep(2)
        return False

    print(f"[start] {name}: {size/1e6:.0f} MB / {len(ranges)} chunks", flush=True)
    with ThreadPoolExecutor(max_workers=len(ranges)) as ex:
        results = list(ex.map(work, ranges))
    if not all(results):
        print(f"[error] {name}: some chunks failed, rerun to retry", flush=True)
        return False
    with open(dest, "wb") as out:
        for i, start, end in ranges:
            with open(parts / f"{i}.part", "rb") as f:
                while True:
                    buf = f.read(16 * 1024 * 1024)
                    if not buf:
                        break
                    out.write(buf)
    if dest.stat().st_size != size:
        print(f"[error] {name}: final size mismatch", flush=True)
        return False
    for f in parts.glob("*.part"):
        f.unlink(missing_ok=True)
    try:
        parts.rmdir()
    except OSError:
        pass
    print(f"[done] {name}", flush=True)
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--comfy-root", required=True, help="ComfyUI portable root (contains ComfyUI/ and python_embeded/)")
    ap.add_argument("--only", choices=["all", "zimage", "flux"], default="all")
    args = ap.parse_args()
    models_dir = Path(args.comfy_root) / "ComfyUI" / "models"
    if not models_dir.exists():
        sys.exit(f"找不到 ComfyUI/models 目录：{models_dir}")
    ok = True
    for name, url, size, chunks, sub, group in MODELS:
        if args.only != "all" and group != args.only:
            continue
        ok = download(url, size, chunks, models_dir / sub / name, name) and ok
    print("[ALL DONE]" if ok else "[STOPPED WITH ERRORS]", flush=True)
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    main()

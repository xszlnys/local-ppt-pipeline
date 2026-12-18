#!/usr/bin/env python
"""Minimal local image service for ppt-pipeline (stdlib only).

Wraps a local ComfyUI instance:
  - /api/generate : Z-Image-Turbo text-to-image
  - /api/edit     : FLUX.2 Klein 4B single-reference image edit
  - /api/result, /api/image, /api/status

Environment variables:
  COMFY_ROOT              ComfyUI portable folder (contains ComfyUI/ and python_embeded/)
  PPT_IMAGEGEN_PORT       listen port (default 8766)
  COMFY_URL               default http://127.0.0.1:8188
  XIAOHUA_VRAM_HEADROOM   --vram-headroom passed to ComfyUI (default 2)
"""
import json
import os
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

COMFY_ROOT_ENV = os.environ.get("COMFY_ROOT", "")
COMFY_ROOT = Path(COMFY_ROOT_ENV) if COMFY_ROOT_ENV else (Path.home() / "ComfyUI_windows_portable")
COMFY_PY = COMFY_ROOT / "python_embeded" / "python.exe"
COMFY_DIR = COMFY_ROOT / "ComfyUI"
COMFY = os.environ.get("COMFY_URL", "http://127.0.0.1:8188").rstrip("/")
HOST = "127.0.0.1"
PORT = int(os.environ.get("PPT_IMAGEGEN_PORT", "8766"))

DIFFUSION_MODEL = "z_image_turbo_fp8_e4m3fn.safetensors"
TEXT_ENCODER = "qwen_3_4b_fp8_mixed.safetensors"
VAE_MODEL = "ae.safetensors"
FLUX_MODEL = "flux-2-klein-4b-fp8.safetensors"
FLUX_VAE = "flux2-vae.safetensors"
FLUX_TEXT_ENCODER = "qwen_3_4b_fp8_mixed.safetensors"
FLUX_STEPS = 4

_spawn_lock = threading.Lock()


def comfy_up(timeout=1.5):
    try:
        with urllib.request.urlopen(COMFY + "/system_stats", timeout=timeout) as r:
            return True
    except Exception:
        return False


def ensure_comfy():
    if comfy_up():
        return
    with _spawn_lock:
        if comfy_up():
            return
        if not COMFY_PY.exists() or not (COMFY_DIR / "main.py").exists():
            return
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        headroom = os.environ.get("XIAOHUA_VRAM_HEADROOM", "2")
        try:
            subprocess.Popen(
                [str(COMFY_PY), str(COMFY_DIR / "main.py"), "--lowvram",
                 "--vram-headroom", headroom, "--disable-auto-launch",
                 "--listen", "127.0.0.1", "--port", "8188"],
                cwd=str(COMFY_DIR), stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=flags)
        except Exception:
            pass


def comfy_json(path, payload=None, timeout=30):
    data, headers = None, {}
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(COMFY + path, data=data, headers=headers,
                                 method="POST" if payload is not None else "GET")
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def build_workflow(prompt, width, height, steps, seed):
    width = (max(256, min(2048, int(width))) // 64) * 64
    height = (max(256, min(2048, int(height))) // 64) * 64
    steps = max(1, min(30, int(steps)))
    return {
        "30": {"class_type": "CLIPLoader", "inputs": {"clip_name": TEXT_ENCODER, "type": "lumina2", "device": "default"}},
        "29": {"class_type": "VAELoader", "inputs": {"vae_name": VAE_MODEL}},
        "28": {"class_type": "UNETLoader", "inputs": {"unet_name": DIFFUSION_MODEL, "weight_dtype": "default"}},
        "27": {"class_type": "CLIPTextEncode", "inputs": {"text": prompt, "clip": ["30", 0]}},
        "33": {"class_type": "ConditioningZeroOut", "inputs": {"conditioning": ["27", 0]}},
        "13": {"class_type": "EmptySD3LatentImage", "inputs": {"width": width, "height": height, "batch_size": 1}},
        "11": {"class_type": "ModelSamplingAuraFlow", "inputs": {"shift": 3, "model": ["28", 0]}},
        "3": {"class_type": "KSampler", "inputs": {
            "seed": int(seed), "steps": steps, "cfg": 1, "sampler_name": "res_multistep", "scheduler": "simple",
            "positive": ["27", 0], "negative": ["33", 0], "latent_image": ["13", 0],
            "model": ["11", 0], "denoise": 1}},
        "8": {"class_type": "VAEDecode", "inputs": {"samples": ["3", 0], "vae": ["29", 0]}},
        "9": {"class_type": "SaveImage", "inputs": {"filename_prefix": "pptpipe", "images": ["8", 0]}},
    }


def build_edit_workflow(prompt, image_name, seed, steps=FLUX_STEPS):
    seed = int(seed)
    return {
        "1": {"class_type": "UNETLoader", "inputs": {"unet_name": FLUX_MODEL, "weight_dtype": "default"}},
        "2": {"class_type": "CLIPLoader", "inputs": {"clip_name": FLUX_TEXT_ENCODER, "type": "flux2", "device": "default"}},
        "3": {"class_type": "VAELoader", "inputs": {"vae_name": FLUX_VAE}},
        "4": {"class_type": "LoadImage", "inputs": {"image": image_name}},
        "5": {"class_type": "ImageScaleToTotalPixels", "inputs": {
            "image": ["4", 0], "upscale_method": "nearest-exact", "megapixels": 1.0, "resolution_steps": 1}},
        "6": {"class_type": "GetImageSize", "inputs": {"image": ["5", 0]}},
        "7": {"class_type": "CLIPTextEncode", "inputs": {"clip": ["2", 0], "text": prompt}},
        "8": {"class_type": "ConditioningZeroOut", "inputs": {"conditioning": ["7", 0]}},
        "9": {"class_type": "VAEEncode", "inputs": {"pixels": ["5", 0], "vae": ["3", 0]}},
        "10": {"class_type": "ReferenceLatent", "inputs": {"conditioning": ["7", 0], "latent": ["9", 0]}},
        "11": {"class_type": "ReferenceLatent", "inputs": {"conditioning": ["8", 0], "latent": ["9", 0]}},
        "12": {"class_type": "EmptyFlux2LatentImage", "inputs": {"width": ["6", 0], "height": ["6", 1], "batch_size": 1}},
        "13": {"class_type": "Flux2Scheduler", "inputs": {"steps": int(steps), "width": ["6", 0], "height": ["6", 1]}},
        "14": {"class_type": "CFGGuider", "inputs": {"cfg": 1.0, "model": ["1", 0], "positive": ["10", 0], "negative": ["11", 0]}},
        "15": {"class_type": "KSamplerSelect", "inputs": {"sampler_name": "euler"}},
        "16": {"class_type": "RandomNoise", "inputs": {"noise_seed": seed}},
        "17": {"class_type": "SamplerCustomAdvanced", "inputs": {
            "noise": ["16", 0], "guider": ["14", 0], "sampler": ["15", 0], "sigmas": ["13", 0], "latent_image": ["12", 0]}},
        "18": {"class_type": "VAEDecode", "inputs": {"samples": ["17", 0], "vae": ["3", 0]}},
        "19": {"class_type": "SaveImage", "inputs": {"images": ["18", 0], "filename_prefix": "pptpipe_edit"}},
    }


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        pass

    def _json(self, obj, status=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path, qs = parsed.path, urllib.parse.parse_qs(parsed.query)
        if path == "/":
            self._json({"app": "ppt-pipeline-image-service", "comfy_root": str(COMFY_ROOT)})
            return
        if path == "/api/status":
            up = comfy_up()
            if not up:
                ensure_comfy()
            models = {
                "diffusion": (COMFY_DIR / "models" / "diffusion_models" / DIFFUSION_MODEL).exists(),
                "text_encoder": (COMFY_DIR / "models" / "text_encoders" / TEXT_ENCODER).exists(),
                "vae": (COMFY_DIR / "models" / "vae" / VAE_MODEL).exists(),
            }
            edit_models = {
                "flux2_diffusion": (COMFY_DIR / "models" / "diffusion_models" / FLUX_MODEL).exists(),
                "flux2_vae": (COMFY_DIR / "models" / "vae" / FLUX_VAE).exists(),
                "text_encoder": (COMFY_DIR / "models" / "text_encoders" / FLUX_TEXT_ENCODER).exists(),
            }
            self._json({"comfy": up, "models": models, "edit_models": edit_models,
                        "ready": up and all(models.values())})
            return
        if path == "/api/result":
            pid = (qs.get("prompt_id") or [""])[0]
            if not pid:
                self._json({"error": "no prompt_id"}, 400); return
            try:
                hist = comfy_json("/history/" + urllib.parse.quote(pid), timeout=10)
            except Exception:
                self._json({"done": False, "status": "waiting"}); return
            entry = hist.get(pid)
            if not entry:
                try:
                    q = comfy_json("/queue", timeout=5)
                    running = any(item[1] == pid for item in q.get("queue_running", []) or [])
                    pending = any(item[1] == pid for item in q.get("queue_pending", []) or [])
                    self._json({"done": False, "status": "running" if running else ("pending" if pending else "waiting")})
                except Exception:
                    self._json({"done": False, "status": "waiting"})
                return
            status = entry.get("status") or {}
            images = []
            for node_id, out in (entry.get("outputs") or {}).items():
                for img in out.get("images", []):
                    images.append({"filename": img.get("filename", ""), "subfolder": img.get("subfolder", ""),
                                   "type": img.get("type", "output")})
            err = None
            if status.get("status_str") == "error":
                err = "生成失败：" + json.dumps(status.get("messages") or [], ensure_ascii=False)[:400]
            self._json({"done": True, "images": images, "error": err})
            return
        if path == "/image":
            fn = (qs.get("filename") or [""])[0]
            sub = (qs.get("subfolder") or [""])[0]
            typ = (qs.get("type") or ["output"])[0]
            dl = (qs.get("download") or ["0"])[0]
            if not fn:
                self._json({"error": "no filename"}, 400); return
            url = COMFY + "/view?" + urllib.parse.urlencode({"filename": fn, "subfolder": sub, "type": typ})
            try:
                with urllib.request.urlopen(url, timeout=30) as r:
                    data, ctype = r.read(), r.headers.get("Content-Type", "image/png")
            except Exception as e:
                self._json({"error": str(e)}, 502); return
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "max-age=3600")
            if dl == "1":
                self.send_header("Content-Disposition", 'attachment; filename="' + fn.replace('"', '') + '"')
            self.end_headers()
            self.wfile.write(data)
            return
        self._json({"error": "not found"}, 404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path not in ("/api/generate", "/api/edit"):
            self._json({"error": "not found"}, 404); return
        length = int(self.headers.get("Content-Length") or 0)
        try:
            body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
        except Exception:
            self._json({"error": "bad json"}, 400); return
        if parsed.path == "/api/edit":
            self._handle_edit(body); return
        prompt = (body.get("prompt") or "").strip()
        if not prompt:
            self._json({"error": "提示词是空的"}, 400); return
        if len(prompt) > 2000:
            prompt = prompt[:2000]
        if not comfy_up():
            ensure_comfy()
            self._json({"error": "画师还在启动，等十几秒再试一次"}, 503); return
        try:
            seed = int(body.get("seed") or 0) or int(time.time() * 1000) % 2147483647
            wf = build_workflow(prompt, body.get("width", 1024), body.get("height", 1024),
                                body.get("steps", 8), seed)
            resp = comfy_json("/prompt", {"prompt": wf, "client_id": "ppt_pipeline"}, timeout=20)
            self._json({"prompt_id": resp.get("prompt_id"), "seed": seed})
        except urllib.error.HTTPError as e:
            try:
                detail = e.read().decode("utf-8", errors="replace")[:600]
            except Exception:
                detail = str(e)
            self._json({"error": detail}, 500)
        except Exception as e:
            self._json({"error": "提交失败：" + str(e)}, 500)

    def _handle_edit(self, body):
        prompt = (body.get("prompt") or "").strip()
        image_path = (body.get("image_path") or "").strip()
        if not prompt:
            self._json({"error": "编辑指令是空的"}, 400); return
        if not image_path or not Path(image_path).exists():
            self._json({"error": "找不到要编辑的图片：" + image_path}, 400); return
        missing = [name for name, ok in {
            FLUX_MODEL: (COMFY_DIR / "models" / "diffusion_models" / FLUX_MODEL).exists(),
            FLUX_VAE: (COMFY_DIR / "models" / "vae" / FLUX_VAE).exists(),
            FLUX_TEXT_ENCODER: (COMFY_DIR / "models" / "text_encoders" / FLUX_TEXT_ENCODER).exists(),
        }.items() if not ok]
        if missing:
            self._json({"error": "改图模型还没装好，缺：" + "、".join(missing)}, 503); return
        if not comfy_up():
            ensure_comfy()
            self._json({"error": "画师还在启动，等十几秒再试"}, 503); return
        try:
            seed = int(body.get("seed") or 0) or int(time.time() * 1000) % 2147483647
            steps = int(body.get("steps") or FLUX_STEPS)
            in_dir = COMFY_DIR / "input"
            in_dir.mkdir(parents=True, exist_ok=True)
            src = Path(image_path)
            suffix = src.suffix.lower() if src.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp") else ".png"
            in_name = f"pptpipe_edit_{seed}{suffix}"
            (in_dir / in_name).write_bytes(src.read_bytes())
            wf = build_edit_workflow(prompt, in_name, seed, steps)
            resp = comfy_json("/prompt", {"prompt": wf, "client_id": "ppt_pipeline"}, timeout=20)
            self._json({"prompt_id": resp.get("prompt_id"), "seed": seed})
        except urllib.error.HTTPError as e:
            try:
                detail = e.read().decode("utf-8", errors="replace")[:600]
            except Exception:
                detail = str(e)
            self._json({"error": detail}, 500)
        except Exception as e:
            self._json({"error": "提交改图失败：" + str(e)}, 500)


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = (os.name != "nt")  # Windows: don't let two servers share a port


def _already_running():
    try:
        with urllib.request.urlopen(f"http://{HOST}:{PORT}/", timeout=0.8) as r:
            return json.loads(r.read().decode("utf-8")).get("app") == "ppt-pipeline-image-service"
    except Exception:
        return False


def main():
    if _already_running():
        return
    ensure_comfy()
    try:
        httpd = Server((HOST, PORT), Handler)
    except OSError as e:
        sys.exit(f"端口 {PORT} 已被占用：{e}")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()

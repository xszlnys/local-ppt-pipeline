# 8GB 显存本地 AI PPT 流水线（配方 + 实测）

不是又一个 AI PPT 框架，而是一份能在 **8GB 显存笔记本**上跑通的 PPT 最小流水线：脚本、提示词、模板、实测数据和踩坑记录。

定位很简单：**把「限载跑」的配方递出去**。核心观点、审美判断、事实核对、最终署名始终留给作者；生成出来的东西默认只是草稿。

## 长什么样

| 编辑部（一键界面默认） | 水墨（宣纸） |
|---|---|
| ![编辑部封面](docs/previews/editorial-cover.png) | ![水墨封面](docs/previews/inkwash-cover.png) |
| ![编辑部内容页](docs/previews/editorial-content.png) | ![水墨内容页](docs/previews/inkwash-content.png) |

这两套模板都是 `python-pptx` 原生形状，不是整页贴图；水墨模板还会自动给配图提示词追加水墨风格约束。

## 局限 & 想找人试

先说清楚，这不是能直接拿去交作业的成品：

- **只在一种环境完整跑过**：Windows 11 + RTX 4070 Laptop 8GB + 16GB 内存 + PowerPoint。其他显卡、ARM、macOS、没有 PowerPoint 的情况都没验证。
- **内容来自本地 4B 小模型**：会泛、会漏、会写错数字或专名；必须人工改写和核对。它只负责把草稿搭出来。
- **版式很有限**：一页几条短要点，没有复杂图表、表格、动画、旁白；配图最多 3 张，生图风格不一定每次都稳。
- **装起来偏重**：要 Ollama、ComfyUI 和约 16GB 模型权重；一键页面是 Windows PowerShell 的，其他平台要自己改。
- **温度只盯显卡**：用 `nvidia-smi` 读 GPU 温度，读不了 CPU 温度；等降温最多等 20 分钟。
- **模板不是可视化编辑器**：想改版式得改 `templates/*.json` 或 `deck.py`。

**最想找人试这几件事：**

1. 在别的 N 卡 / 8GB 以下显存上，能不能跑通？哪里先炸？
2. 一键页面 + 冷却续跑在你的 Windows 上顺不顺？
3. 本地 4B 写出来的内容，哪些地方最不能忍？
4. 编辑部 / 水墨两套模板，哪个更像能直接拿给老师看的东西？

愿意试的话，直接开个 issue，带上：系统版本、显卡和显存、Python / Ollama 版本、报错最后 20 行，以及 `output/jobs/<时间>/review/report.md`（记得先脱敏）。骂也行，别客气。

## 流水线

```
主题 + 作者简报(input/brief.md)
        ↓  qwen3.5:4b (Ollama)
    大纲 JSON（结论式标题 / 3~4 条短要点 / 配图提示词）
        ↓  同模型去 AI 味 + 数字/专名守卫 + 超长要点改短
        ↓  ollama stop 释放文本模型显存
    Z-Image-Turbo FP8 (ComfyUI)  生成 1024×1024 配图（最多 3 张）
        ↓  可选：input/edits.json → FLUX.2 Klein 4B FP8 单参考图改图
        ↓  POST /free 释放 ComfyUI 显存
    python-pptx 套模板排版（editorial / ink-wash / deep-sea / warm-paper / ink，16:9）
        ↓
    确定性检查（越界 / 重叠 / 溢出估算 / 字号 / 禁用词 / 长要点）
        ↓  PowerPoint 导出 PNG → qwen3.5:4b 视觉粗检
    审阅报告(review/report.md) + deck.pptx + run_log.json
        ↓
    人工通读、核对数字、最终把关
```

## 环境要求

- Windows 10/11（视觉抽查依赖 PowerPoint COM；没有 PowerPoint 时用 `-NoVision` 跳过渲染与视觉阶段）
- NVIDIA 显卡（实测 RTX 4070 Laptop 8GB；其他显存容量也能按需改配置）+ 较新的驱动
- [Ollama](https://ollama.com/) 与 `qwen3.5:4b`（视觉抽查需要带视觉投影）
- [ComfyUI portable](https://docs.comfy.org/zh/installation/comfyui_portable_windows) + 自定义节点无需额外安装（只用了 ComfyUI 内置节点）
- Python 3.10+，依赖：`python-pptx`、`Pillow`
- 中文字体（只引用字体名，不随仓库分发）：编辑部和正文用 Noto Serif SC / Noto Sans SC，水墨用 KaiTi / Noto Serif SC；没有可在模板 JSON 里换成可用字体
- 装好之后全程离线也能跑

## 快速开始

1. **装 Python 依赖**

   ```powershell
   pip install python-pptx Pillow
   ```

2. **准备 Ollama 模型**

   拉取 `qwen3.5:4b`（需要视觉抽查就确认它带视觉投影，Ollama 模型页面确认即可）：

   ```powershell
   ollama pull qwen3.5:4b
   ```

   如果官方源太慢，也可以从 ModelScope 取 Qwen3.5-4B GGUF 后用 Modelfile 导入（`ollama create qwen3.5:4b -f Modelfile`）。建议设置 `OLLAMA_NUM_PARALLEL=1`、`OLLAMA_MAX_LOADED_MODELS=1`。

3. **准备 ComfyUI 与模型权重**

   解压 ComfyUI portable（例如到 `D:\ComfyUI_windows_portable`），然后下载本流水线用到的 5 个权重文件（约 16 GB，全部来自 ModelScope 镜像）：

   ```powershell
   python tools\download_models.py --comfy-root D:\ComfyUI_windows_portable
   ```

   会放到 `ComfyUI\models\{diffusion_models,text_encoders,vae}`：

   | 文件 | 用途 |
   |---|---|
   | `z_image_turbo_fp8_e4m3fn.safetensors` | Z-Image-Turbo 生图模型 |
   | `qwen_3_4b_fp8_mixed.safetensors` | Qwen3-4B 文本编码器（生图与改图共用） |
   | `ae.safetensors` | Z-Image 的 VAE |
   | `flux-2-klein-4b-fp8.safetensors` | FLUX.2 Klein 4B 蒸馏版（改图） |
   | `flux2-vae.safetensors` | FLUX.2 的 VAE |

   静态图像模型：Z-Image-Turbo 8 步；FLUX.2 Klein 4B 蒸馏 4 步。

4. **本机配置**

   复制 `config.local.example.json` 为 `config.local.json`（已在 `.gitignore`），填入你的 ComfyUI 目录：

   ```json
   {
     "comfy_root": "D:/ComfyUI_windows_portable",
     "text_model": "qwen3.5:4b",
     "vision_model": "qwen3.5:4b"
   }
   ```

5. **跑**

   ```powershell
   .\run.ps1
   .\run.ps1 -Topic "你的主题"
   .\run.ps1 -Template warm-paper
   .\run.ps1 -NoVision
   .\run.ps1 -NoEdit
   .\run.ps1 -NoImages
   ```

   脚本会按顺序找 Python：`-Python` 参数 → 环境变量 `PPT_PIPELINE_PYTHON` → PATH 里的 `python` → `py -3`。也可以直接 `python pipeline.py --help`。

   首次运行时如果本机 8766 端口没有本地生图服务，流水线会自动用 `imagegen_service.py` 在后台拉起它；它会按需启动 ComfyUI。跑完会把 Ollama 模型和 ComfyUI 进程停掉（`config.json` 的 `shutdown_services_after_run`）。

## 懒人入口（本地网页）

不想记命令的话，双击桌面上的 **做PPT** 快捷方式（等价于运行 `oneclick.ps1`），会打开 `http://127.0.0.1:8787/` 的本地网页：填主题、给谁看、核心观点，点「开始做 PPT」，跑完直接点按钮打开 deck 或审阅报告。每次运行的结果单独放在 `output/jobs/<时间>/`，不会覆盖上一次；勾选「先只出文字稿」会跳过配图，几十秒出草稿。网页只监听 `127.0.0.1`，不会上传内容。

## 输入与输出

**输入**（都在 `input/`）：

- `topic.txt`：一句话主题（默认给了一个示例主题）。
- `brief.md`：可选但推荐。写清受众、目标、**作者已确认的核心观点**、必须包含、避免。模型只按简报整理，不替你立论；简报为空时才按主题搭保守框架。
- `edits.json`：可选改图指令，`{"2": "把画面改成温暖的黄昏色调，保持主体和构图不变"}`，页码从 1 起；留 `{}` 或删除就不改图。`-NoEdit` 强制跳过。

**输出**（`output/latest/`，整个 `output/` 都被 git 忽略）：

- `deck.pptx`：16:9 草稿（封面 + 4 页正文）
- `content_original.json` / `content_final.json`：改写前后内容
- `images/slide_XX.png`、`slide_XX_edited.png`
- `render/slide_XX.png`：PowerPoint 导出的页面截图
- `review/report.md`：阅读版审阅报告（内容草稿、改写记录、改图记录、确定性检查、视觉粗检、显存/温度/耗时、人工核对清单）
- `run_log.json`：机读日志

## 模板系统

- `templates/editorial.json`：墨黑封面 + 米色纸页，衬线标题与橙色强调（一键界面默认）
- `templates/ink-wash.json`：宣纸底色 + 墨色楷体标题 + 朱砂点缀，东方水墨留白风；配图提示词会自动追加 `image_style`（宋韵水墨、宣纸、留白、无文字、无清晰人脸）
- `templates/deep-sea.json`：深蓝封面 + 浅色内容页，青色强调
- `templates/warm-paper.json`：深棕封面 + 米色内容页，琥珀强调
- `templates/ink.json`：墨黑封面 + 宣纸内容页，朱砂强调
- 模板字段：`colors` / `fonts` / `decor`（`bubbles` / `bars` / `seal`）/ `kicker` / `footer`
- 每页支持 `layout`：`auto`（有图图文右排，无图纯文字）、`image_right`、`image_left`、`bullets`、`statement`（深色观点页）。可以在内容 JSON 里手改。
- 从参考 PPTX 提取配色/字体：`python learn_template.py 参考.pptx --name my-brand`，生成 `templates/my-brand.json`。v1 只提取实际填充色/文字色/字体（读不到再退回 Office theme），**不复制版式、母版和图片**；要完整的品牌 DNA 还得靠人工或 Presenton 那类工具。

## 内容质量与守卫

- 大纲提示词 `prompts/outline.md`：每页结论式标题、3~4 条要点且每条 ≤26 字、只使用简报里的观点和可靠常识、不新增统计数字/年份/专名、禁用词与绝对化措辞、至少 2 页给无字配图提示词。
- 改写提示词 `prompts/rewrite.md`：去 AI 味（禁用「此外 / 然而 / 值得注意的是 / 综上所述 / 赋能 / 底层逻辑 / 闭环 / 抓手 / 维度 / 路径 / 破折号 / 反问句」等），数字、日期被改动会自动回退该字段。
- 后处理：去掉要点末尾句号；超过 28 字符的要点逐条让模型改短，数字或专名被改就拒用。
- 报告自动列出正文出现的数字/日期，留给人工核对。
- 确定性检查（`checks.py`）：元素越界、文字/图片重叠、文字溢出估算、正文字号、禁用词/反问、超长要点。
- 视觉抽查（`vision_check.py`）：PowerPoint 导出每页 PNG，交给 `qwen3.5:4b` 视觉粗检溢出/重叠/小字/配图异常，输出 JSON；4B 只做粗检，可能误报漏报。

## 限载运行（8GB 笔记本）

- 本机实测显卡是 **RTX 4070 Laptop 8GB（8188 MiB）**，不要按桌面版 12GB 规划。
- Ollama 建议：`OLLAMA_NUM_PARALLEL=1`、`OLLAMA_MAX_LOADED_MODELS=1`；阶段切换靠显式 `ollama stop`，不设 `OLLAMA_KEEP_ALIVE=0`（否则每次调用都要重新冷加载，太慢）。
- ComfyUI 启动参数用 `--lowvram --vram-headroom 2`（由 `imagegen_service.py` 按 `XIAOHUA_VRAM_HEADROOM` 传入，默认 2）。**注意**：本机实测旧的 `--reserve-vram 1.5` 反而把峰值顶到 7600 MiB，已弃用；用 `--vram-headroom` 才把峰值压下来。
- ComfyUI 一次生成后不会自己放显存，流水线在文本阶段前、生图后都调 `POST /free {"unload_models":true,"free_memory":true}`；结束时关闭 ComfyUI 进程，下次按需拉起。
- 冷却续跑：温度超过 `temp_limit_c`（默认 80°C）时不再直接跳过剩余配图，而是先 `/free` 卸掉生图模型，等显卡降到 `temp_resume_c`（默认 68°C）以下再继续；等待超过 `cooldown_max_min`（默认 20 分钟）会暂停并保留输出目录。已生成的 `images/slide_XX.png` 会复用，用 `python pipeline.py --resume <输出目录>` 或一键页面的「继续上次没做完的」接着跑。
- 实时监控：`.\watch_gpu.ps1`（每 2 秒打印利用率 / 显存 / 余量 / 温度；温度 ≥80°C 或余量 <1GB 变黄，≥85°C 或余量 <512MB 变红）。等价于 `nvidia-smi -l 2`。
- 插电、垫高散热、别放床上；大批量拆小批，跑完关服务。

## 实测（2026-12-18，RTX 4070 Laptop 8GB，驱动 621.47）

一次完整运行（深海蓝模板、4 页正文、3 张 1024×1024 配图、1 张改图、视觉抽查）：

| 项目 | 结果 |
|---|---|
| 总耗时 | 171.1 秒 |
| 文本阶段（大纲完成时） | 5652 MiB / 8188 MiB，余量 2536 MiB，58.5°C |
| 生图/改图阶段采样峰值 | 5611 MiB / 8188 MiB，最低余量 2577 MiB，最高 68.6°C |
| 单张生图 | 约 26–30 秒（1024×1024，8 步） |
| 单张改图 | 19.5 秒（FLUX.2 Klein 4B，4 步） |
| 视觉抽查 | 5 页全过（冷加载后每页 1–2 秒） |
| 确定性检查 | 0 错误 0 警告 |
| 跑完空闲显存 | 约 1.1 GB |

优化前生图峰值 7345 MiB、余量仅 843 MiB；加上 `--vram-headroom 2` 和阶段间 `/free` 后降到上表水平。

已知不足：4B 模型生成的内容有时偏泛或有小错（例如把「流程各阶段」说成「六个关键步骤」而正文只列了三点），需要作者核对和改写；这正是保留「人工核对」环节的原因。

## 踩坑记录（别人的教程里常常不写）

- **Ollama 官方源拉大模型可能卡住**：本机从 Ollama 官方 registry 拉取时在 IPv6 上反复超时重试，改从 ModelScope 下载 GGUF + 投影文件再用 Modelfile 导入才成功。
- **ComfyUI 出完图不放显存**：空闲还占 5.3 GB，必须 `/free`（或结束进程）才能回去。
- **`--reserve-vram` 不是你要的那个开关**：在当前 DynamicVRAM 的 ComfyUI 上用 `--reserve-vram 1.5` 反而峰值到 7600 MiB；`--vram-headroom 2` 才有效。降分辨率（768/896）对峰值帮助不大。
- **PowerPoint COM 导出**：`render_slides.ps1` 需要本机装了 PowerPoint；导出的 PNG 在 `render/`。没有 PowerPoint 时 `-NoVision` 跳过视觉抽查，其余阶段不受影响。
- **模型文件很大**：Z-Image + FLUX.2 + 文本编码器约 16 GB 权重；仓库本身不打包任何模型权重，也不含 API Key。

## 边界与隐私

- 这是**草稿生成器**：核心观点、事实核对、审美取舍和最终署名必须由作者完成，报告里也保留了核对清单。
- 仓库不包含个人数据、聊天记录、QQ 机器人、桌面/系统路径或 API Key；`output/`、`config.local.json` 都在 `.gitignore`。
- 生成图片/模型输出可能与事实或原意有偏差，发布前请逐项核对。

## 许可证

- 本仓库代码：MIT（见 `LICENSE`）。
- 本仓库文档与提示词：CC-BY-4.0（转载注明来源即可）。
- 第三方组件（不随本仓库分发，请以各自仓库为准）：

| 项目 | 许可证 | 用途 |
|---|---|---|
| Qwen3.5-4B | Apache-2.0 | 文本生成 / 改写 / 视觉粗检 |
| Z-Image-Turbo | Apache-2.0 | 文生图 |
| FLUX.2 Klein 4B | Apache-2.0 | 改图 |
| ComfyUI | GPL-3.0 | 生图/改图运行时 |
| Ollama | MIT | 本地模型服务 |
| python-pptx / Pillow | MIT / MIT-CMU | 排版 / 图片处理 |
| Microsoft PowerPoint | 商业软件（不随仓库分发） | 渲染页面截图（可选） |

字体（微软雅黑、宋体等）仅以字体名引用，不随仓库分发；若你的系统没有对应字体，请在模板 JSON 里替换成可用字体。

## 欢迎

这就是一份思路记录，不是完整产品。欢迎 fork、重写、做成更漂亮的实现；发现问题请带上硬件信息、`review/report.md` 和脱敏后的日志提 issue。缝合不丢人，工程就是编排——把踩过的坑递出去，下一个人能少踩一次就好。

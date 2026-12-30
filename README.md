# ict-doc-builder

将 **2022 ICT Mentorship** 本地教学视频快速转化为结构化中文图文 `.docx` 教程的轻量工具链（专为高速字幕先行 + 精准关键帧抽帧 + 中英双语标注 + 统一样式 Word 排版设计）。

## 环境与目录

- **Python 环境**：`.\.venv\Scripts\python.exe`（已安装 `imageio-ffmpeg`、`python-docx`、`pillow`、`youtube-transcript-api`、`pymupdf`）
- **重建环境**（如迁移机器）：
  ```powershell
  uv venv .venv
  uv pip install --python .venv\Scripts\python.exe imageio-ffmpeg python-docx pillow youtube-transcript-api pymupdf
  ```

## 脚本说明

### 1. `fetch_transcript.py` — 拉取带时间戳字幕与视频时长

按集数匹配视频文件（从文件名 `[YouTubeID]` 解析 ID），输出 `transcript.txt`。

```powershell
.\.venv\Scripts\python.exe .\fetch_transcript.py --ep 3 --out-dir .\work\EP03
# 可选：--video-dir "C:\Users\ROG\OneDrive\Videos\2022 ICT Mentorship"
```

---

### 2. `media_tools.py` — 并发精准抽帧 & 自动换行侧栏标注

#### 2.1 `extract`（多线程 `-ss` 快速跳转抽帧，无需解码全片）

```powershell
.\.venv\Scripts\python.exe .\media_tools.py extract .\work\EP03\extract_spec.json
```

`extract_spec.json` 示例：
```json
{
  "video": "C:\\Users\\ROG\\OneDrive\\Videos\\2022 ICT Mentorship\\2022 ICT Mentorship Episode 3 [nQfHZ2DEJ8c].webm",
  "out_dir": "C:\\Code\\ict-doc-builder\\work\\EP03\\frames",
  "contact_sheet": "C:\\Code\\ict-doc-builder\\work\\EP03\\frames_sheet.jpg",
  "sheet_cols": 3,
  "shots": [
    {"name": "01_title.png", "ts": "00:00:25"},
    {"name": "02_chart.png", "ts": "00:15:25", "spread": [-3, 0, 3]},
    {"name": "03_crop.png", "ts": "00:24:50", "crop": [750, 420, 1280, 995]}
  ]
}
```
- `spread`（可选）：在目标时间前后偏移秒数批量抽多帧，方便避开视频中的鼠标蓝色光圈。
- `crop`（可选）：`[x1, y1, x2, y2]` 像素裁剪框。

#### 2.2 `annotate`（局部放大 + 左侧中英标注卡片 + 箭头）

内置基于 `font.getlength()` 的中英自动换行计算，不会出现文字溢出卡片的问题。

```powershell
.\.venv\Scripts\python.exe .\media_tools.py annotate .\work\EP03\annotate_spec.json
```

`annotate_spec.json` 示例：
```json
{
  "diagrams": [
    {
      "src": "...\\frames\\04_2m.png",
      "out": "...\\crops\\annot_entry.png",
      "title": "2分钟图入场结构拆解",
      "crop": [750, 420, 1280, 995],
      "scale": 1.35,
      "panel_width": 470,
      "dashed_lines": [
        {"start": [100, 212], "end": [320, 212], "color": "#1D4E89"}
      ],
      "cards": [
        {
          "color": "#C2410C",
          "title": "① 关键结构标题",
          "desc": "说明文字会自动按像素宽度折行。",
          "target": [274, 212]
        }
      ]
    }
  ]
}
```
- `target` 与 `dashed_lines` 的坐标均基于**裁剪后、缩放前**的局部图像素坐标系。
- 卡片按 `target` 的纵坐标从上到下排序可避免箭头交叉；也可显式传 `"y": 120` 微调纵坐标。

---

### 3. `build_doc.py` — JSON 驱动生成 `.docx` 及 Word 预览

```powershell
.\.venv\Scripts\python.exe .\build_doc.py .\work\EP03\doc_spec.json --preview-dir .\work\EP03\preview
```

- 不传 `--preview-dir` 时仅生成 `.docx`（耗时 ~0.2s）。
- 传入 `--preview-dir` 时调用本机 Word COM 导出 `preview.pdf`，并用 `pymupdf` 拼成 2×2 的 `preview_01.jpg` ... 供视觉验收。

#### `doc_spec.json` 结构速查

```json
{
  "output_path": "g:\\My Drive\\2022 ICT Mentorship 图文教程\\EP04 - 标题.docx",
  "header": "页眉文字",
  "footer": "页脚文字",
  "banner": {
    "kicker": "2022 ICT MENTORSHIP · EPISODE 4 图文精讲教程",
    "title": "主标题",
    "subtitle": "副标题说明"
  },
  "blocks": [
    {"type": "h1", "text": "一、章节标题", "ts": "00:00 – 10:00"},
    {"type": "h2", "text": "1.1 小节标题"},
    {"type": "p", "content": ["普通文本", ["加粗高亮", true, "blue"], "继续文本"]},
    {"type": "bullet", "lead": "要点前缀：", "lead_color": "navy", "content": "支持纯文本或内联数组"},
    {
      "type": "callout",
      "theme": "blue",
      "title": "提示框标题",
      "lines": ["第一行", [["重点：", true, "red"], "第二行"]]
    },
    {"type": "figure", "path": "...\\chart.png", "caption": "图 1：说明", "width": 6.45},
    {
      "type": "table",
      "headers": ["列1", "列2"],
      "widths": [5.0, 12.0],
      "rows": [["A", "B"]]
    }
  ]
}
```

- **可用主题色（`callout.theme`）**：`blue`、`sky`、`orange`、`red`、`green`
- **内置文字色（内联 `[text, bold, color]`）**：`navy`、`blue`、`teal`、`red`、`orange`、`dark`、`muted`、`white`、`sky`、`light`（或任意 `#RRGGBB`）
- **表格列宽（`widths`）**：单位厘米，A4 页面正文可用总宽度为 `17.0` cm。

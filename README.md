# Batch Markdown v3 (Near-Lossless High-Fidelity Skill & Plugin)

将本地单个文件或整个目录中的多格式文档**近无损、高保真**地转换为 Markdown (`.md`)，自动提取内嵌图片与附件至 `_assets/`，记录源文件 `SHA256`、元数据与风险标记，并生成可审计的 `_MANIFEST.md` 清单。

## 核心特性

- **广覆盖格式支持**：
  - **Word / WPS**：`.docx` / `.docm` / `.dotx` / `.dotm`（原生 OOXML 解析：保留修订留痕 `<ins>`/`~~del~~`、批注、脚注/尾注、页眉页脚、OMML→LaTeX 数学公式、有序列表、文本框去重、合并单元格 HTML 表格、内嵌图表与 OLE 附件），以及 `.doc` / `.wps` / `.dot`（Windows COM 透传）
  - **Excel / WPS 表格**：`.xlsx` / `.xlsm` / `.xltx` / `.xltm`（公式+缓存值、数字格式、超链接、合并单元格、批注、隐藏工作表/行/列、内嵌图片与图表数据）、`.xls`（原生 `xlrd`）、`.xlsb` / `.et`（Windows COM）
  - **PowerPoint / WPS 演示**：`.pptx` / `.pptm` / `.ppsx` / `.potx`（隐藏页、组合形状、run 级超链接、合并表格、原生图表、SmartArt 文本、幻灯片批注、演讲者备注、内嵌媒体与 OLE），以及 `.ppt` / `.pps` / `.dps`（Windows COM）
  - **PDF**：默认 `pdf-native`（书签目录 TOC、表格/正文交错去重、嵌入式 `pypdf` 无损原图提取 + `pypdfium2` 裁剪与页数/扫描页兜底、批注链接、本地 RapidOCR / 可选 VLM 转录），可选 `--pdf-engine docling|mineru|markitdown`
  - **OpenDocument / 电子书 / RTF**：零依赖原生解析 `.odt` / `.ods` / `.odp` / `.epub` / `.rtf`
  - **网页与邮件**：`.html` / `.htm` / `.xhtml` / `.mhtml` / `.mht` / `.eml` / `.msg`（`olefile` 原生提取含附件）
  - **结构化数据与多媒体**：`.ipynb` / `.xmind` / `.sqlite` / `.db` / `.ics` / `.vcf` / `.opml` / `.rss` / `.atom` / `.srt` / `.vtt` / `.ass` / `.lrc` / 代码与纯文本 / 图片（EXIF + OCR/VLM）
  - **压缩包安全递归解包**：`.zip`（GBK 解码 + 内部 `.doc` COM 透传）、`.tar` / `.tar.gz` / `.tgz` / `.tar.bz2` / `.tar.xz` / `.gz` / `.bz2` / `.xz`（防路径穿越、深度/体积上限、垃圾文件过滤）
- **100% 商用合规**：仅使用 MIT / BSD / Apache-2.0 / HPND / PSF-2.0 宽松协议，彻底剔除 AGPL (`PyMuPDF`) 与 GPL (`extract-msg`)，已将 `pypdf`（BSD-3-Clause）直接内置在 `scripts/vendor/` 中，详见 `skills/batch-markdown/THIRD_PARTY_LICENSES.md`。

---

## 安装方式

### 方式 A：作为 Antigravity Plugin 安装（推荐）
将 `batch-markdown-v3.0.0-plugin.zip` 解压到：
- **Windows**：`%USERPROFILE%\.gemini\config\plugins\batch-markdown\`
- **macOS / Linux**：`~/.gemini/config/plugins/batch-markdown/`

### 方式 B：作为独立 Skill 安装
将 `batch-markdown-v3.0.0-skill.zip` 解压到：
- **Windows**：`%USERPROFILE%\.gemini\config\skills\batch-markdown\`（或兼容 Agent Skills 规范的任意工具 `skills/` 目录）
- **macOS / Linux**：`~/.gemini/config/skills/batch-markdown/`

### 安装 Python 商用安全依赖
```bash
# 标准版（核心解析器 + pypdf + rapidocr-onnxruntime 本地中文/英文 OCR）
python skills/batch-markdown/scripts/install_deps.py

# 完整版（额外安装 MIT 协议的 IBM Docling 深度学习 PDF 版面解析引擎）
python skills/batch-markdown/scripts/install_deps.py --profile full
```

---

## 快速使用

```bash
# 批量转换整个文件夹（推荐 4 线程并行）
python skills/batch-markdown/scripts/batch_to_md.py "<源目录>" --out "<输出目录>" --workers 4

# 开启本地 OCR（扫描版 PDF 与图片）
python skills/batch-markdown/scripts/batch_to_md.py "<源目录>" --out "<输出目录>" --ocr --workers 4

# 单文件直接转换
python skills/batch-markdown/scripts/batch_to_md.py "<单个文件>" --out "<输出.md>"
```

## 运行自检测试

```bash
python -m unittest discover -s skills/batch-markdown/scripts/tests -v
```

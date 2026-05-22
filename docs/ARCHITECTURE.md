# pdf2word 技术架构文档

## 1. 概述

pdf2word 是一个基于 [pdf2docx](https://github.com/dothinking/pdf2docx) 的高保真 PDF 转 Word 工具。在原生 pdf2docx 的基础上，通过**精细化参数调优**、**多场景预设配置**和**Word 后处理**三层优化，显著提升复杂 PDF（表格、图片、多栏排版）的转换质量。

### 1.1 与原生 pdf2docx 的区别

| 维度 | 原生 pdf2docx | pdf2word（本项目） |
|------|--------------|------------------|
| 配置 | 单一默认参数 | 4 套场景化预设配置 |
| 表格 | 基础检测 | 有线框+无线框双重增强检测 |
| 图片 | 默认 288dpi | 最高 576dpi，保留微小图形 |
| 排版 | 基础还原 | 行间距、对齐、段落精确还原 |
| 后处理 | 无 | 页眉页脚去重、伪表格清理 |
| 引擎选择 | 固定使用 pdf2docx | 智能选择最优引擎 |

### 1.2 核心优化理念

pdf2docx 的转换质量高度依赖其**解析参数**。原生库使用一套通用默认参数，对于特定类型的 PDF（如财务报表、扫描件）效果不佳。pdf2word 的核心思路是：**针对不同文档类型，调整 pdf2docx 的解析阈值，使其更贴合该类文档的特征**。

---

## 2. 整体架构

```
┌─────────────────────────────────────────────────────────────┐
│                        客户端 (iOS/macOS)                      │
│  ┌─────────────┐  ┌─────────────┐  ┌─────────────────────┐  │
│  │ 选择 PDF 文件 │→│ 选择转换模式  │→│ 上传 → 后端转换 → 下载 │  │
│  │             │  │ balanced/   │  │                     │  │
│  │             │  │ table/image/│  │                     │  │
│  │             │  │ text        │  │                     │  │
│  └─────────────┘  └─────────────┘  └─────────────────────┘  │
└─────────────────────────────────────────────────────────────┘
                              ↓
┌─────────────────────────────────────────────────────────────┐
│                     后端 (filechemy-backend)                   │
│  ┌─────────────┐  ┌─────────────────┐  ┌─────────────────┐  │
│  │ 接收 mode   │→│ 智能引擎选择      │→│ pdf2docx 引擎    │  │
│  │ 参数        │  │ (auto/libreoffice│  │ (mode=xxx)      │  │
│  │             │  │ /hybrid/pdf2docx)│  │                 │  │
│  └─────────────┘  └─────────────────┘  └─────────────────┘  │
└─────────────────────────────────────────────────────────────┘
                              ↓
┌─────────────────────────────────────────────────────────────┐
│                    pdf2word 项目 (外部配置源)                   │
│  ┌─────────────────┐  ┌─────────────────┐  ┌─────────────┐  │
│  │ config_presets.py│  │ post_processor.py│  │ config.cfg  │  │
│  │ 4 套场景配置      │  │ Word 后处理       │  │ CLI 配置     │  │
│  └─────────────────┘  └─────────────────┘  └─────────────┘  │
└─────────────────────────────────────────────────────────────┘
```

---

## 3. pdf2docx 工作原理

pdf2docx 的转换流程可分为三个阶段：

### 3.1 阶段一：PDF 解析（PyMuPDF）

```
PDF 文件 → PyMuPDF 解析 → 提取页面元素
                              ├─ 文字块（位置、字体、大小）
                              ├─ 图片（位图、矢量图）
                              ├─ 线条（表格边框）
                              └─ 绘制指令（图形、图表）
```

pdf2docx 使用 [PyMuPDF](https://github.com/pymupdf/PyMuPDF)（fitz）读取 PDF，获取每页的：
- **文字块**：通过 `page.get_text("dict")` 获取带位置信息的文字
- **图片**：通过 `page.get_images()` 和 `page.get_drawings()` 获取
- **线条**：通过 `page.get_drawings()` 获取绘制指令中的线段

### 3.2 阶段二：版面分析（Layout Analysis）

```
页面元素 → 版面分析 → 识别结构
            ├─ 段落检测：将零散文字块合并为段落
            ├─ 表格检测：识别有线框/无线框表格
            ├─ 图片检测：识别嵌入式图片和矢量图形
            └─ 页眉页脚检测：识别重复出现的元素
```

这是转换质量最关键的阶段。pdf2docx 通过一系列**阈值参数**来判断：
- 两个文字块是否属于同一段落
- 一组线条是否构成表格
- 一个图形元素是否应该保留

**参数值的微小差异会显著影响识别结果**。

### 3.3 阶段三：Word 生成（python-docx）

```
识别出的结构 → python-docx 生成 → .docx 文件
                ├─ 段落：设置字体、大小、对齐方式
                ├─ 表格：创建表格并填充内容
                ├─ 图片：插入图片并设置尺寸
                └─ 样式：设置行间距、缩进等
```

---

## 4. 配置参数详解

pdf2word 的核心优化在于对 pdf2docx 解析参数的精细化调整。以下按功能分类说明关键参数。

### 4.1 图片相关参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `clip_image_res_ratio` | 4.0 | 图片裁剪分辨率倍数（72dpi × 倍数） |
| `shape_min_dimension` | 2.0 | 保留图形的最小尺寸（单位：点） |

**优化策略**：
- **balanced**：`clip_image_res_ratio=5.0`（360dpi），平衡清晰度与文件大小
- **image**：`clip_image_res_ratio=8.0`（576dpi），最大化图片清晰度
- 降低 `shape_min_dimension` 到 0.8，保留更小的装饰性图形

### 4.2 表格检测参数（核心优化）

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `parse_lattice_table` | True | 有线框表格检测 |
| `parse_stream_table` | True | 无线框表格检测 |
| `extract_stream_table` | False | 提取流式表格内容 |
| `connected_border_tolerance` | 0.5 | 边框连接容差（越小越严格） |
| `max_border_width` | 6.0 | 最大边框宽度 |
| `min_border_clearance` | 2.0 | 单元格最小间距 |

**优化策略**：
- **table**：`connected_border_tolerance=0.2`（更严格），`max_border_width=10.0`（支持粗边框），`min_border_clearance=0.5`（更紧凑）
- 启用 `extract_stream_table=True`（默认关闭），提取无线框表格

### 4.3 矢量图形参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `min_svg_gap_dx` | 15.0 | 水平方向合并矢量图形的间距阈值 |
| `min_svg_gap_dy` | 2.0 | 垂直方向合并阈值 |
| `min_svg_w` / `min_svg_h` | 2.0 | 最小保留尺寸 |

**优化策略**：
- 降低所有阈值，使更紧密、更小的矢量图形被识别为一个整体（如图表中的多个柱状条）

### 4.4 文字排版参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `max_line_spacing_ratio` | 1.5 | 最大行间距倍数 |
| `line_overlap_threshold` | 0.9 | 行重叠检测阈值 |
| `line_break_width_ratio` | 0.5 | 断行宽度比例 |
| `line_separate_threshold` | 5.0 | 文本块分离阈值 |
| `lines_*_aligned_threshold` | 1.0/2.0 | 对齐检测阈值 |
| `new_paragraph_free_space_ratio` | 0.85 | 新段落检测阈值 |

**优化策略**：
- **text**：放宽行间距支持到 2.5 倍，降低对齐检测阈值（更精确），启用 `delete_end_line_hyphen=True`
- 降低 `line_separate_threshold`，更精确分离独立文本块

### 4.5 其他参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `ignore_page_error` | False | 单页失败不中断 |
| `list_not_table` | False | 避免列表误判为表格 |
| `delete_end_line_hyphen` | False | 删除行尾连字符 |

---

## 5. 四档预设配置

### 5.1 balanced（平衡）— 默认

适合大多数文档。在各方面取平衡值，不特别偏向某一类元素。

```python
BALANCED_SETTINGS = {
    "clip_image_res_ratio": 5.0,
    "shape_min_dimension": 1.5,
    "extract_stream_table": True,
    "connected_border_tolerance": 0.3,
    "max_border_width": 8.0,
    "min_border_clearance": 1.0,
    # ... 其他参数见 config_presets.py
}
```

### 5.2 table（表格增强）

针对财务报表、数据手册等表格密集型文档。

**关键调整**：
- `connected_border_tolerance=0.2`：更严格的边框检测，减少虚线/浅色边框的漏检
- `max_border_width=10.0`：支持更粗的表格外边框
- `min_border_clearance=0.5`：允许更紧凑的单元格布局
- `line_separate_threshold=3.0`：更精确分离表格内的文本块

### 5.3 image（图片增强）

针对杂志、宣传册、扫描件等图片密集型文档。

**关键调整**：
- `clip_image_res_ratio=8.0`：576dpi 超高分辨率，保留图片细节
- `shape_min_dimension=0.8`：保留微小装饰图形
- `min_svg_gap_*=5.0/1.0`：更精细的矢量图形分离

### 5.4 text（文字排版增强）

针对论文、书籍、报告等文字密集型文档。

**关键调整**：
- `max_line_spacing_ratio=2.5`：支持更大的行间距（如标题与正文之间）
- `lines_*_aligned_threshold=0.3`：更精确检测左/右/居中对齐
- `delete_end_line_hyphen=True`：删除行尾连字符（更适合阅读）

---

## 6. 后处理策略

pdf2docx 转换后的 Word 文档存在两类常见问题，后处理模块针对性地修复。

### 6.1 页眉页脚去重

**问题**：pdf2docx 将每页的页眉/页脚识别为独立表格插入文档，导致同一个页眉在每一页都生成一个表格，Word 中查看时重复出现。

**策略**：
1. 提取所有表格的内容指纹（规范化后的文本拼接）
2. 统计指纹出现次数，出现 2 次以上的判定为页眉/页脚
3. 保留第一次出现，删除后续重复
4. 额外检测常见页眉模式（如 "请务必阅读" + "东吴证券" 的组合）

### 6.2 伪表格清理

**问题**：PDF 中的坐标轴标签、页码序列等被 pdf2docx 误判为表格（1 行 × N 列的横向排列）。

**判定规则**：
1. 列数超过 20 列 → 伪表格
2. 行数 ≤ 1 且列数 ≥ 3 且内容主要是数字/标点 → 伪表格
3. 非空单元格数 < 2 → 伪表格

---

## 7. 智能引擎选择（filechemy-backend）

在 filechemy-backend 中，pdf2word 作为**外部配置源**被集成。后端提供**智能引擎选择**，根据 PDF 特征动态选择最优引擎。

### 7.1 引擎对比

| 引擎 | 依赖 | 表格 | 图片 | 文字 | 适用场景 |
|------|------|------|------|------|----------|
| pdf2docx | PyMuPDF + OpenCV | 优秀 | 优秀 | 良好 | 综合文档（首选） |
| hybrid | python-docx + bs4 | 丢失 | 保留 | 良好 | 纯文字简单文档 |
| libreoffice | LibreOffice | 良好 | 一般 | 良好 | 简单文档（兜底） |

### 7.2 智能选择逻辑

```
1. 分析 PDF 特征（PyMuPDF）：
   - 页数、图片数、文字密度
   - 是否包含表格（线条检测）
   - 是否为网页打印 PDF

2. 计算各引擎适配度分数：
   - pdf2docx 基础分最高（5.0）
   - 有表格 +3.0，有图片 +2.0
   - 网页打印 PDF -1.0

3. 按分数降序排列，依次尝试直到成功
```

### 7.3 与 pdf2word 的集成

filechemy-backend 通过 `filechemy-config.toml` 配置 pdf2word 路径：

```toml
[pdf_to_docx]
engine = "auto"           # auto/libreoffice/hybrid/pdf2docx
pdf2word_path = "/app/pdf2word"  # 外部 pdf2word 项目路径
mode = "balanced"         # balanced/table/image/text
post_process = true
```

当使用 pdf2docx 引擎时，后端会：
1. 动态加载外部 `config_presets.py` 获取对应 mode 的配置
2. 将配置作为 kwargs 传给 `pdf2docx.Converter.convert()`
3. 转换完成后调用外部 `post_processor.py` 进行后处理

---

## 8. CLI 使用方式

```bash
# 默认平衡模式
python main.py input.pdf output.docx

# 指定转换模式
python main.py --mode table input.pdf output.docx
python main.py --mode image input.pdf output.docx
python main.py --mode text input.pdf output.docx

# 启用/禁用后处理
python main.py --post-process input.pdf output.docx
python main.py --no-post-process input.pdf output.docx

# 批量转换（使用 config.cfg）
python main.py
```

---

## 9. 文件结构

```
pdf2word/
├── main.py              # CLI 入口，单文件/批量转换
├── config_presets.py    # 4 套场景化配置预设
├── post_processor.py    # Word 后处理（页眉页脚去重、伪表格清理）
├── config.cfg           # 配置文件（mode、post_process、文件夹路径）
├── requirements.txt     # 依赖
└── docs/
    └── ARCHITECTURE.md  # 本文档
```

### 9.1 模块职责

| 文件 | 职责 | 与后端关系 |
|------|------|-----------|
| `main.py` | CLI 入口，ProcessPoolExecutor 批量转换 | 独立运行 |
| `config_presets.py` | `get_preset(mode)` 返回配置字典 | 被后端动态导入 |
| `post_processor.py` | `post_process_docx(path)` 后处理 | 被后端动态导入 |
| `config.cfg` | CLI 配置文件 | 仅 CLI 使用 |

---

## 10. 扩展方式

### 10.1 新增转换模式

在 `config_presets.py` 中定义新的配置字典并注册到 `PRESETS`：

```python
SCAN_SETTINGS = {
    **BALANCED_SETTINGS,
    "clip_image_res_ratio": 10.0,
    # ... 扫描件专用参数
}

PRESETS = {
    # ... 现有预设
    "scan": SCAN_SETTINGS,
}
```

### 10.2 自定义后处理规则

在 `post_processor.py` 的 `DocxPostProcessor` 中添加新方法：

```python
def _custom_cleanup(self, doc):
    # 自定义清理逻辑
    pass
```

### 10.3 与后端解耦

pdf2word 设计为**独立模块**，不依赖 filechemy-backend。后端的集成方式：
1. 通过 Docker volume 挂载 pdf2word 目录（只读）
2. 通过 `importlib.util` 动态导入 `config_presets.py` 和 `post_processor.py`
3. 如果外部配置不可用，回退到内置配置

这种设计允许 pdf2word 独立演进，后端只需更新挂载路径即可使用新版本。

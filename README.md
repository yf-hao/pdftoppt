# pdftoppt

将 PDF 课件转换为高保真、可编辑的 PPTX。项目支持 macOS（Intel/Apple
Silicon）、Linux（x64/ARM64）和 Windows（x64）。

## 用户使用流程

### 1. 获取完整项目目录

部署目录必须包含以下内容：

```text
pdftoppt/
├── artifacts/tessdata/chi_sim.traineddata
├── locks/
├── scripts/
├── environment.yml
└── 项目源码
```

`locks/` 中保存各平台的完整依赖锁文件。不要只复制源码或只复制
`environment.yml`。

### 2. 首次安装

安装脚本会自动检测或安装 Miniconda，选择当前平台的锁文件，安装固定版本
依赖，安装项目，并校验 Tesseract 中文模型。

#### macOS/Linux

在项目目录打开终端并执行：

```bash
bash scripts/setup.sh
```

如果脚本刚刚自动安装了 Miniconda，新终端中先加载 Conda：

```bash
source "${MINICONDA_DIR:-$HOME/miniconda3}/etc/profile.d/conda.sh"
```

#### Windows

在项目目录双击：

```text
scripts/setup.bat
```

或者在 PowerShell 中执行：

```powershell
Set-ExecutionPolicy -Scope Process Bypass
.\scripts\setup.ps1
```

如果 Miniconda 是脚本刚刚自动安装的，打开新的 PowerShell 后执行：

```powershell
& "$env:LOCALAPPDATA\Miniconda3\shell\condabin\conda-hook.ps1"
conda activate pdftoppt
```

### 3. 激活环境

安装完成后，在终端中执行：

```bash
conda activate pdftoppt
```

Windows PowerShell 使用相同的 `conda activate` 命令。

### 4. 转换 PDF

```bash
pdftoppt new.pdf
```

默认在 PDF 同目录生成：

```text
new.pptx
new.report.json
```

其中 `.pptx` 是转换结果，`.report.json` 是页面级报告，记录表格识别、图片
保留、降级处理和警告信息。

转换过程中，终端会在标准错误输出当前处理页和 PPTX 渲染阶段，例如：

```text
[pdftoppt] processing page 1/59 (PDF page 1)
[pdftoppt] rendering 59 pages to PPTX
```

部分页面包含 OCR 或高清图片降级处理，单页可能需要较长时间；只要能看到进度
并且进程仍在运行，就不是无响应。转换完成后才会输出最终的报告和 PPTX 路径。

带空格的路径需要加引号：

```bash
pdftoppt "/path/to/My Course.pdf"
```

### 5. 重复转换

环境只需安装一次。以后每次打开终端后执行：

```bash
conda activate pdftoppt
pdftoppt /path/to/input.pdf
```

### 6. 高级转换

可以指定输出文件、页码范围、Tesseract 数据目录和报告路径：

```bash
pdftoppt-convert 第4章.pdf artifacts/outputs/result.pptx \
  --pages 1,40,105 \
  --tessdata-dir artifacts/tessdata \
  --report artifacts/inspection/result.report.json
```

查看全部参数：

```bash
pdftoppt --help
pdftoppt-convert --help
```

也可以启动图形界面：

```bash
pdftoppt-gui
```

## 转换行为

- PDF 原生文字优先转换为可编辑文字对象。
- 简单矩形、线条和形状尽量转换为 PPT 原生对象；只有具有可靠长距离几何关系的方向箭头字符
  才会转换为带箭头端点的可编辑连接线。
- 短箭头、行内方向符号和无法确认两端关系的箭头保留为原始文本，避免把装饰性箭头误转换为连接线。
- 箭头判断优先使用同一文本行的局部关系；混合文本中的箭头会先按字符边界拆分，连接线长度
  使用两端文字之间的原始间距计算，绘制时的 padding 不参与长短判断。
- 规则栅格表格才会进入局部 OCR，并经过结构和置信度校验。
- 复杂图片、页面主体图片或不确定内容保留为图片，避免误判为表格。
- 透明度、绘制顺序和部分圆角属性通过 PPTX OOXML 进行补充修正。
- PDF 内部字体名 `SIL-Hei-Med-Jian` 在输出时映射为 `Microsoft YaHei`（微软雅黑）。
  普通文字的 Latin 字符使用 Arial，东亚字符使用 Microsoft YaHei；代码继续使用
  等宽字体，不参与中文字体映射。
- 文本 run 的前导和尾随空格保持原样，文本框位置继续使用 PDF 几何边界；项目符号间距
  仅由项目符号专用规范化逻辑补齐，避免破坏代码缩进和流程文本布局。
- 标题中没有真实空格但由 PDF 字符坐标表达的明显字间距，会通过局部独立的可编辑文本框
  保留视觉间隔；不会向原始文本内容中插入额外空格。
- 为避免 Windows/macOS 上的字体替换提示，主题字体 `Aptos Display` 和 `Aptos` 映射为
  Arial，代码字体 `DejaVuSansMono-Oblique` 映射为 Courier New 并保留斜体，数学字体
  `NewCMMath-Book` 映射为 Cambria Math。PPTX 保存后会再次扫描主题、母版、布局和页面
  XML，确保这些原始字体名不会残留。
- 文本绘制顺序匹配优先使用完整文本与 PDF trace 的精确匹配；仅在没有精确匹配时
  才使用严格的局部匹配，避免相似前缀文本被错误提升到遮罩之上。
- 复杂背景和特殊效果允许使用高清图片降级，以优先保证视觉一致性。

## 固定依赖

| 依赖 | 版本 |
|---|---:|
| Python | 3.11.16 |
| PyMuPDF | 1.28.0 |
| Pillow | 12.3.0 |
| lxml | 6.1.2 |
| PySide6 | 6.11.2 |
| Tesseract | 5.5.3 |
| Aspose.Slides FOSS | 26.8.0 |

平台锁文件如下：

```text
locks/pdftoppt-osx-arm64.lock.yml
locks/pdftoppt-osx-64.lock.yml
locks/pdftoppt-linux-64.lock.yml
locks/pdftoppt-linux-aarch64.lock.yml
locks/pdftoppt-win-64.lock.yml
```

Linux ARM64 使用 PyMuPDF 1.28.0 的固定 PyPI wheel，其它平台使用对应的
Conda 包。用户不需要手动安装这些依赖，也不需要每次重新生成锁文件。

## 更新项目版本

只有在项目发布新版本或依赖版本变更时，才需要获取新的完整项目目录并重新
执行对应安装脚本。不要手动安装未锁定的依赖，也不要删除平台锁文件。

依赖版本由开发者修改后，使用 `conda-lock` 重新生成锁文件：

```bash
conda install --name base --channel conda-forge conda-lock=4.0.2
./scripts/lock-environment.sh
```

替换 `chi_sim.traineddata` 时，必须同步更新 `locks/tessdata.sha256`。

## 开发者验证

在已激活的 `pdftoppt` 环境中运行：

```bash
pytest -q
ruff check src tests
python -m compileall -q src tests
```

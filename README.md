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
- 简单矩形、线条和形状尽量转换为 PPT 原生对象；方向箭头字符会转换为带箭头端点的可编辑连接线。
- 方向箭头和三角指针字符优先使用 PDF 字符级几何范围；当字符位于同一文本行的
  两段文字之间时，连接线会恢复两段文字之间的实际间距，避免只剩一个短箭头头部。
  普通矢量线使用 PDF 路径端点，避免按字体或外接框估算长度。
- 普通正文的连续行在满足相同样式、对齐、行距和层级条件时合并到同一个可编辑
  文本框中；源行之间的换行仍然保留。标题、代码、项目符号、箭头标注和不确定的
  段落不会强制合并。
- 文本框按源文字范围加少量留白计算，并限制在幻灯片页面边界内；只有发生边界
  裁剪时才启用自动换行，避免文本框越过页面右侧。
- 规则栅格表格才会进入局部 OCR，并经过结构和置信度校验。
- 复杂图片、页面主体图片或不确定内容保留为图片，避免误判为表格。
- 透明度、绘制顺序和部分圆角属性通过 PPTX OOXML 进行补充修正。
- 普通文字中的英文和数字使用 Arial；代码块继续使用等宽字体，中文使用独立的东亚字体设置。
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

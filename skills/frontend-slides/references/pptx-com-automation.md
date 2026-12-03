# Windows PowerPoint COM 自动化构建与增量精修实战手册

在已安装 Microsoft PowerPoint 的 Windows 环境下，使用 PowerShell 调用 `PowerPoint.Application` COM 接口可以直接继承真实 `.pptx` 模板母版、嵌入循环视频/GIF、保留已有手改页面，并直接调用原生引擎导出 `1920×1080` 渲染图完成闭环质检。

---

## 一、脚本编码与语法校验铁律（防乱码、防引号崩坏）

1. **强制 UTF-8 with BOM（`EF BB BF`）**：Windows PowerShell 5.1 读取无 BOM 的 UTF-8 `.ps1` 脚本会把中文字符串按本地代码页误判，导致写入 PPT 的中文变成乱码。**每次新建或编辑 `.ps1` 脚本后，必须写入 UTF-8 BOM 并执行 AST 静态语法检查**：

```powershell
$scriptPath = "path\to\script.ps1"
$raw = [System.IO.File]::ReadAllText($scriptPath, [System.Text.Encoding]::UTF8)
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
[System.IO.File]::WriteAllText($scriptPath, $raw, $utf8Bom)

$tokens = $null; $errors = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$errors)
if ($errors.Count -gt 0) { throw ($errors | Out-String) }
```

2. **中文弯引号转义避坑**：不要在 PowerShell 双引号字符串内直接裸写 `“` `”`，统一在脚本开头声明字符常量拼接（注意 PowerShell 变量名不区分大小写，切勿同时定义 `$qo` 与 `$QO`）：

```powershell
$QO = [char]0x201C
$QC = [char]0x201D
# 用法示例："大模型并非${QO}查字典的知识库${QC}"
```

3. **颜色整数换算（BGR 字节序）**：PowerPoint COM 的 `Color.RGB` 接收 `R + G*256 + B*65536`：

```powershell
function RGB([int]$r, [int]$g, [int]$b) {
    return [int]($r + ($g * 256) + ($b * 65536))
}
```

---

## 二、净白课堂/学术风可复用排版函数库

以下基础组件严格遵循“纯白画布、纯黑正文、中英文字体分离、图片等比居中、零多余背景框”标准（以 `960 × 540 pt` 16:9 标准画布为例，若模板为 `13.333 × 7.5 inch` 即 `960 × 540 pt`，构建前先读取 `$pres.PageSetup.SlideWidth` 与 `SlideHeight` 确认画布尺寸）：

```powershell
$cTitleNavy   = RGB 23 55 94      # #17375E 页眉藏青蓝（按实际模板主色调整）
$cDonutBlue   = RGB 79 129 189    # #4F81BD 模板主题蓝（小标题圆环 / 表头）
$cAccentBlue  = RGB 0 112 192     # #0070C0 关键词深蓝
$cAccentRed   = RGB 192 0 0       # #C00000 警示与关键结论红
$cAccentGreen = RGB 0 130 60      # #00823C 验证通过绿
$cBlack       = RGB 0 0 0         # #000000 纯黑正文与图注
$cDimMenu     = RGB 208 208 208   # #D0D0D0 分节页未激活章节浅灰
$cLineLight   = RGB 200 210 220   # #C8D2DC 1.0pt 极细分隔线
$cWhite       = RGB 255 255 255

function Set-FontStyle($range, [string]$nameCN = "微软雅黑", [string]$nameEN = "Times New Roman", [float]$size = 18, [int]$color = $cBlack, [bool]$bold = $false, [bool]$italic = $false) {
    $range.Font.NameFarEast = $nameCN
    $range.Font.NameAscii   = $nameEN
    $range.Font.NameOther   = $nameEN
    $range.Font.Name        = $nameCN
    $range.Font.Size        = $size
    $range.Font.Color.RGB   = $color
    $range.Font.Bold        = $(if ($bold) { -1 } else { 0 })
    $range.Font.Italic      = $(if ($italic) { -1 } else { 0 })
}

function Add-TextBox($slide, [float]$x, [float]$y, [float]$w, [float]$h, [string]$text, [float]$size = 18, [int]$color = $cBlack, [bool]$bold = $false, [int]$align = 1, [string]$fontCN = "微软雅黑", [string]$fontEN = "Times New Roman", [float]$lineRule = 1.24) {
    $shp = $slide.Shapes.AddTextbox(1, $x, $y, $w, $h)
    $shp.TextFrame.WordWrap     = -1
    $shp.TextFrame.MarginLeft   = 2
    $shp.TextFrame.MarginRight  = 2
    $shp.TextFrame.MarginTop    = 1
    $shp.TextFrame.MarginBottom = 1
    $shp.TextFrame2.AutoSize    = 0
    $shp.TextFrame.TextRange.Text = $text
    $shp.TextFrame.TextRange.ParagraphFormat.Alignment = $align
    $shp.TextFrame.TextRange.ParagraphFormat.LineRuleWithin = -1
    $shp.TextFrame.TextRange.ParagraphFormat.SpaceWithin = $lineRule
    Set-FontStyle $shp.TextFrame.TextRange -nameCN $fontCN -nameEN $fontEN -size $size -color $color -bold $bold
    return $shp
}

function Highlight-Phrase($shp, [string]$phrase, [int]$color, [bool]$bold = $true) {
    $found = $shp.TextFrame.TextRange.Find($phrase)
    if ($null -ne $found) {
        $found.Font.Color.RGB = $color
        $found.Font.Bold = $(if ($bold) { -1 } else { 0 })
    }
}

# 等比缩放居中贴图（严防图片拉伸变形）
function Add-PictureFit($slide, [string]$imgPath, [float]$bx, [float]$by, [float]$bw, [float]$bh) {
    if (-not (Test-Path -LiteralPath $imgPath)) { throw "Missing asset: $imgPath" }
    Add-Type -AssemblyName System.Drawing
    $sysImg = [System.Drawing.Image]::FromFile($imgPath)
    $iw = [float]$sysImg.Width; $ih = [float]$sysImg.Height
    $sysImg.Dispose()
    $scale = [Math]::Min($bw / $iw, $bh / $ih)
    $fw = $iw * $scale; $fh = $ih * $scale
    $fx = $bx + ($bw - $fw) / 2.0
    $fy = $by + ($bh - $fh) / 2.0
    return $slide.Shapes.AddPicture($imgPath, 0, -1, $fx, $fy, $fw, $fh)
}

# 内嵌静音自动循环 MP4 演示视频
function Add-LoopVideo($slide, [string]$mp4Path, [float]$x, [float]$y, [float]$w, [float]$h) {
    $vid = $slide.Shapes.AddMediaObject2($mp4Path, 0, -1, $x, $y, $w, $h)
    try {
        $vid.AnimationSettings.PlaySettings.PlayOnEntry = -1
        $vid.AnimationSettings.PlaySettings.LoopUntilStopped = -1
        $vid.MediaFormat.Muted = $true
    } catch {}
    return $vid
}

# 原生可编辑遮罩（互动悬念页遮挡关键区域，不透底）
function Add-OpaqueMask($slide, [float]$x, [float]$y, [float]$w, [float]$h, [string]$label = "", [int]$bg = (RGB 51 65 85)) {
    $m = $slide.Shapes.AddShape(1, $x, $y, $w, $h)
    $m.Fill.Visible = -1
    $m.Fill.Solid()
    $m.Fill.ForeColor.RGB = $bg
    $m.Fill.Transparency = 0.02
    $m.Line.Visible = 0
    if ($label -ne "") {
        $m.TextFrame.TextRange.Text = $label
        $m.TextFrame.TextRange.ParagraphFormat.Alignment = 2
        Set-FontStyle $m.TextFrame.TextRange -size 14 -color $cWhite -bold $true
    }
    return $m
}
```

---

## 三、定向增量精修与安全备份模式

修订已有 `.pptx` 时，切勿重跑全量构建脚本冲掉用户的手工改动，采用“检测占用锁 → 原稿备份 → 副本定向改页 → 渲染核验 → 安全回写”流程：

```powershell
$targetDir = "E:\path\to\project"
$srcPptx   = "$targetDir\课件定稿.pptx"
$lockFile  = "$targetDir\~$课件定稿.pptx"
$backupDir = "$targetDir\中间文件\历史备份"
New-Item -ItemType Directory -Force -Path $backupDir | Out-Null

# 1. 自动备份当前底稿
$stamp = Get-Date -Format "yyyyMMdd_HHmm"
Copy-Item -LiteralPath $srcPptx -Destination "$backupDir\课件定稿_${stamp}备份.pptx" -Force

# 2. 在工作副本上执行增量精修（避免 COM 锁冲突）
$workPptx = "$targetDir\中间文件\work_revise.pptx"
Copy-Item -LiteralPath $srcPptx -Destination $workPptx -Force

# 保留前 keepCount 个固定形状（如 [1]页眉、[2]Source、[3]页码 或已嵌入的视频），仅重排其余正文元素
function Clear-BodyKeepChrome($slide, [string]$newHeader = "", [int]$keepCount = 2) {
    if ($newHeader -ne "") {
        $slide.Shapes.Item(1).TextFrame.TextRange.Text = $newHeader
    }
    for ($i = $slide.Shapes.Count; $i -ge ($keepCount + 1); $i--) {
        $slide.Shapes.Item($i).Delete()
    }
}

$ppt = New-Object -ComObject PowerPoint.Application
# Open(FileName, ReadOnly, Untitled, WithWindow=0 后台无窗口静默打开)
$pres = $ppt.Presentations.Open($workPptx, 0, 0, 0)
try {
    # 仅修改目标页，其余人工改好的页面原封不动
    $s4 = $pres.Slides.Item(4)
    Clear-BodyKeepChrome $s4 "1. 大模型的原理分析" 2
    # ... 添加精修后的文本与权威原图 ...
    $pres.Save()
} finally {
    $pres.Close()
}

# 3. 检查锁状态决定直接覆盖还是另存提示
if (Test-Path -LiteralPath $lockFile) {
    Copy-Item -LiteralPath $workPptx -Destination "$targetDir\课件定稿_精修版.pptx" -Force
    Write-Warning "原文件正在 PowerPoint 中打开，已输出至 _精修版.pptx，关闭窗口后可覆盖。"
} else {
    Copy-Item -LiteralPath $workPptx -Destination $srcPptx -Force
    Remove-Item -LiteralPath $workPptx -Force -ErrorAction SilentlyContinue
}
```

---

## 四、素材预处理常用方案（PDF 高清裁图、WebP 转标准 PNG）

1. **伪装 `.png` 的 WebP 转标准 PNG**：部分技术博客下载的图片扩展名为 `.png` 但文件头为 `RIFF....WEBP`，`System.Drawing` 或旧版 Office 直接读取会抛异常，用 Windows 原生 WIC 解码器无损转成标准 PNG：

```powershell
Add-Type -AssemblyName PresentationCore
function Convert-ToStandardPng([string]$inPath, [string]$outPath) {
    $stream = [System.IO.File]::OpenRead($inPath)
    try {
        $decoder = [System.Windows.Media.Imaging.BitmapDecoder]::Create(
            $stream,
            [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat,
            [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        )
        $encoder = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
        $encoder.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($decoder.Frames[0]))
        $outStream = [System.IO.File]::Create($outPath)
        try { $encoder.Save($outStream) } finally { $outStream.Dispose() }
    } finally {
        $stream.Dispose()
    }
}
```

2. **论文 PDF 页面高分辨率渲染与精准裁切 Figure**：使用 `Windows.Data.Pdf.PdfDocument`（Windows 10/11 内置 WinRT API，零第三方依赖）将指定 PDF 页按高像素宽度（如 `2400 px`）渲染为 PNG，再用 `System.Drawing.Bitmap.Clone` 按矩形框裁出干净无白边的论文原图：

```powershell
# WinRT PDF 页高清渲染模板（PowerShell 5.1）
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]

function Await-WinRT($op, [Type]$resType) {
    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.IsGenericMethod
    })[0].MakeGenericMethod($resType)
    $task = $asTask.Invoke($null, @($op))
    $task.Wait()
    return $task.Result
}

function Render-PdfPage([string]$pdfPath, [int]$pageZeroBased, [string]$outPng, [uint32]$destWidth = 2400) {
    $file = Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfPath)) ([Windows.Storage.StorageFile])
    $doc  = Await-WinRT ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $page = $doc.GetPage([uint32]$pageZeroBased)
    $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $opts.DestinationWidth = $destWidth
    $mem  = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and -not $_.IsGenericMethod
    })[0]
    $asTaskAction.Invoke($null, @($page.RenderToStreamAsync($mem, $opts))).Wait()
    $fs = [System.IO.File]::Create($outPng)
    try {
        $inStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($mem)
        $inStream.Position = 0
        $inStream.CopyTo($fs)
    } finally {
        $fs.Dispose(); $mem.Dispose(); $page.Dispose()
    }
}
```

---

## 五、配套可直接调用的脚本工具

- **盘点 PPTX 结构、锁状态与逐页文本**：[`../scripts/inspect-pptx-slides.ps1`](../scripts/inspect-pptx-slides.ps1)
- **导出 1920×1080 逐页预览图并合成多页总览拼图**：[`../scripts/export-pptx-previews.ps1`](../scripts/export-pptx-previews.ps1)

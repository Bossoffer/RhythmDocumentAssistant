# Rhythm 文档助手 · Rhythm Document Assistant

> 一款开箱即用的 Windows 桌面文档转换工具：**Word ⇄ PDF、PDF 合并/拆分、图片 → PDF、PDF → 图片** 六项功能集成在一个界面里

![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D4)
![Python](https://img.shields.io/badge/Python-3.13-3776AB)
![wxPython](https://img.shields.io/badge/GUI-wxPython-4B8BBE)
![PyMuPDF](https://img.shields.io/badge/PDF_Engine-PyMuPDF-2E7D32)
![PyInstaller](https://img.shields.io/badge/Built_with-PyInstaller%206.22-FFD43B)
![Setup](https://img.shields.io/badge/Installer-Inno%20Setup%207.1-8E44AD)
![License](https://img.shields.io/badge/License-MIT-lightgrey)

无需安装 Python、无需配置环境：下载即用的便携 ZIP 解压双击即可运行，安装包则带开始菜单入口与卸载项。所有转换都在**本机**完成，不上传任何文件。

---

## 目录

- [一、项目简介](#一项目简介)
- [二、功能特性](#二功能特性)
- [三、技术栈](#三技术栈)
- [四、界面预览](#四界面预览)
- [五、项目结构](#五项目结构)
- [六、下载与安装](#六下载与安装)
- [七、使用教程](#七使用教程)
- [八、页码范围写法](#八页码范围写法)
- [九、从源码运行](#九从源码运行)
- [十、打包与发布](#十打包与发布)
- [十一、安全性说明](#十一安全性说明)
- [十二、注意事项](#十二注意事项)
- [十三、常见问题 FAQ](#十三常见问题-faq)
- [十四、开发记录：踩过的坑](#十四开发记录踩过的坑)
- [十五、后续可改进方向](#十五后续可改进方向)
- [十六、作者与许可](#十六作者与许可)

---

## 一、项目简介

平时处理文档总要在几个工具之间来回切换：Word 另存为 PDF、在线站点转 Word、用别的软件拆并 PDF……Rhythm 文档助手把这些动作收进同一个窗口：左侧选功能，右侧把文件拖进来，点一下"开始输出"，结果就落在你选的文件旁边。

三个设计取向：

- **本地处理**：不联网、不上传、不登录，转换全部在自己的电脑上完成；
- **一次多文件**：文件区支持多选和拖拽，批量任务能一次跑完，带进度条和逐条日志；
- **对排版不将就**：PDF 转 Word 不是简单套一层文本，而是按原始版面重建段落、字号、字体样式与表格，尽量还原阅读结构。

| 指标          | 数值                                                       |
| ------------- | ---------------------------------------------------------- |
| 功能项        | 6 项（Word→PDF、PDF→Word、合并、拆分、图片→PDF、PDF→图片） |
| 界面框架      | wxPython 4.3.2                                             |
| PDF 引擎      | PyMuPDF（fitz）1.26.7                                      |
| Word 引擎     | python-docx 1.2.0 + win32com（调用本机 Office）            |
| 语言 / 运行时 | Python 3.13.10（64 位），已随包内置                        |
| 发布形态      | 便携 ZIP ＋ EXE 安装包                                     |

---

## 二、功能特性

### 2.1 功能清单

| 序号 | 功能              | 输入                                | 输出          | 说明                                       |
| :--: | ----------------- | ----------------------------------- | ------------- | ------------------------------------------ |
|  1   | Word / PPT 转 PDF | `.docx` `.doc` `.pptx` `.ppt`       | `.pdf`        | 通过本机 Office 导出，排版与打印机效果一致 |
|  2   | PDF 转 Word       | `.pdf`                              | `.docx`       | 保留段落结构、字号、粗斜体与表格           |
|  3   | 合并 PDF          | 多个 `.pdf`                         | 单个 `.pdf`   | 按文件区列表顺序拼接                       |
|  4   | 拆分 PDF          | `.pdf`                              | 多个 `.pdf`   | 支持页码范围，留空表示全部页               |
|  5   | 图片转 PDF        | `.png` `.jpg` `.jpeg` `.bmp` `.gif` | `.pdf`        | 多张图合成一个 PDF，一图一页               |
|  6   | PDF 转图片        | `.pdf`                              | `.png` 等图片 | 逐页导出，可指定页码范围                   |

### 2.2 界面能力

| 能力       | 说明                                                 |
| ---------- | ---------------------------------------------------- |
| 拖拽添加   | 文件可直接拖到文件区，支持资源管理器多选后一次拖入   |
| 多选打开   | `File` 按钮打开系统对话框，`Ctrl` 多选               |
| 列表内操作 | 添加文件 / 移除所选 / 清空，顺序即处理顺序           |
| 输出目录   | 默认跟随第一个文件的所在目录，也可手动指定           |
| 进度与日志 | 进度条实时推进，运行日志逐条记录成功与失败原因       |
| 失败隔离   | 单个文件出错不影响其余文件继续处理，错误集中弹窗提示 |
| 暂停/取消  | 可"取消任务"中断整批处理                             |
| 自定义背景 | 上方横幅可换成本机任意 `.jpg`/`.png`，重启后保留     |

---

## 三、技术栈

| 分类           | 技术 / 工具                  | 版本             |
| -------------- | ---------------------------- | ---------------- |
| 语言           | Python                       | 3.13.10（64 位） |
| GUI            | wxPython                     | 4.3.2            |
| PDF 解析与渲染 | PyMuPDF（`fitz`）            | 1.26.7           |
| Word 生成      | python-docx                  | 1.2.0            |
| 图像处理       | Pillow                       | 13.0.0           |
| Office 自动化  | pywin32（`win32com.client`） | 312              |
| 打包           | PyInstaller                  | 6.22.3           |
| 安装包         | Inno Setup                   | 7.1.1            |

> 两个方向依赖不同引擎：**PDF → Word** 走 PyMuPDF + python-docx，纯本地解析，不需要 Office；**Word/PPT → PDF** 走 win32com 调用本机 Office，因此这条链路要求电脑上装有能正常打开文档的 Microsoft Office 或 WPS。

---

## 四、界面预览

![主界面](docs/images/p01_ui.png)

界面分四块：左侧**转换功能**列表、右上**待处理文件**区（可拖入、按列表顺序转换）、中部**输出目录**、下方**准备就绪 / 开始输出 / 取消任务 / 打开输出目录** 与**运行日志**。顶部菜单「外观」可换背景，「帮助」里有教程与作者信息。

---

## 五、项目结构

```text
Rhythm文档助手/
├── Rhythm文档助手.py            程序入口（GUI / --worker 两种启动模式）
├── Rhythm文档助手.spec          PyInstaller 打包配置
├── requirements.txt             运行依赖
├── README.md                    本文件
├── core/                        核心逻辑
│   ├── paths.py                 资源与临时目录定位
│   ├── tasks.py                 任务编排（批处理、进度回调）
│   ├── worker.py                子进程执行器
│   ├── office_to_pdf.py         Word/PPT → PDF（win32com）
│   ├── pdf_to_docx.py           PDF → Word（版面重建）
│   ├── pdf_ops.py               合并 / 拆分
│   ├── pdf_images.py            PDF ↔ 图片
│   ├── progress.py              进度上报
│   ├── report.py                结果汇总与提示
│   └── errors.py                异常类型
├── ui/
│   └── app.py                   主窗口（wxPython）
├── res/                         图标与界面素材
└── tests/                       单元测试
```

打包后的目录结构（便携 ZIP 解压后）：

```text
Rhythm文档助手/
├── Rhythm文档助手.exe            ← 双击这个启动
└── _internal/                    ← Python 运行时与全部依赖，必须与 exe 同目录
```

> `_internal` 不能删、不能移走，也不要单独把 exe 拷到桌面——两者是一对，拆开就会闪退。

---

## 六、下载与安装

### 6.1 便携版（推荐，免安装）

1. 下载 `Rhythm文档助手-Windows-x64.zip`；
2. 把整个 `Rhythm文档助手` 文件夹解压到任意目录（例如 `D:\`）；
3. 进入该文件夹，双击 `Rhythm文档助手.exe` 即可运行。

```text
D:\
└── Rhythm文档助手\
    ├── Rhythm文档助手.exe
    └── _internal\
```

![便携包结构](docs/images/p02_zip.png)

### 6.2 建立桌面快捷方式

右键 `Rhythm文档助手.exe` → **发送到** → **桌面快捷方式**。

![发送到桌面快捷方式](docs/images/p03_shotcut.png)

### 6.3 安装包版

下载 `Rhythm文档助手-Setup-x64.exe`，双击后按向导安装。默认安装目录为当前用户的

```text
%LOCALAPPDATA%\Programs\Rhythm文档助手
```

装完可从开始菜单启动；不再需要时，在「Windows 设置 → 应用」里卸载即可。

> 安装包**不需要管理员权限**，不会写入 `Program Files`，因此不会弹 UAC，也不会把配置写进受保护目录。

### 6.4 系统要求

```text
操作系统  Windows 10 / 11（64 位）
运行库    无需额外安装（Python 已内置）
转换 Office → PDF 时：需要本机安装 Microsoft Office 或 WPS
```

---

## 七、使用教程

### 7.1 操作总流程

```text
选择功能 → 选择文件（可多选）→ 指定输出目录 → 点击开始输出 → 在输出目录得到结果
```

### 7.2 选择文件（两种方式）

**方式一：菜单打开**

点击左上角 `File` 按钮 → 在对话框中选文件。单选直接双击；多选按住 `Ctrl` 依次点选后点「打开」。

![选择文件对话框](docs/images/p04_word2pdf.png)

**方式二：拖拽**

从资源管理器选中文件（可多选），直接拖到右上角的文件区。选择成功后，路径会依次列在文件区里。

![待处理文件列表](docs/images/p08_note01.png)

### 7.3 选择功能

左侧「转换功能」列表点哪一项，就执行哪种转换。未选功能时状态行显示「待选择」，此时「开始输出」不可用。

### 7.4 以 PDF 合并为例

**① 选「合并 PDF」，把多个 PDF 拖进文件区。**

![合并 PDF 文件列表](docs/images/p05_merge_files.png)

**② 确认输出目录。** 默认取第一个文件所在目录，本例为 `G:\PDF`，也可点「选择文件夹」改成别处。

**③ 点「开始输出」。** 进度条推进，运行日志逐条打印；完成后点「打开输出目录」直达结果。

![合并输出](docs/images/p06_merge_output.png)

> **想让合并结果有固定顺序？** 先把要合并的 PDF 复制到新文件夹，按顺序重命名（`1.pdf`、`2.pdf`、`3.pdf`…），再全选拖入即可——资源的排序会带回文件区，合并顺序就固定了。没有重命名也没关系，会按你在文件区里的**选择顺序**合并。

### 7.5 其他功能

其余五项操作方式完全一致：选功能 → 加文件 → 选输出目录 → 开始输出。

### 7.6 更换背景

点击左下角「更换背景」，选一张 `.jpg`/`.png`，确定即可；重启软件后依然保留。

> 背景图记录的是**文件的绝对路径**。之后若移动、删除或重命名了那张图，背景会自动回退为默认图片，需要在此重新选择。

### 7.7 查看教程与作者信息

点面板上的「教程」和「作者」按钮，可查看功能说明与联系方式。

---

## 八、页码范围写法

「拆分 PDF」和「PDF 转图片」支持填写页码范围：

| 想做什么         | 填写                 |
| ---------------- | -------------------- |
| 全部页（默认）   | **留空**             |
| 第 1 页到第 5 页 | `1-5`                |
| 只要第 5 页      | `5`                  |
| 从第 3 页到末尾  | 按软件提示的格式填写 |

填写格式不对时只会弹出提示，**不会损坏源文件**，改正后重试即可。超出实际页数同样会被拦下并明确告知：

![页码越界提示](docs/images/p07_page_range_error.png)

上图填了 `99`，而源文件只有 4 页，程序给出的提示是「这份 PDF 只有 4 页，你要求处理到第 99 页」，源文件未受影响。

---

## 九、从源码运行

### 9.1 环境

```text
Python  3.13.x（64 位）
依赖    requirements.txt
```

`requirements.txt` 内容：

```text
wxPython==4.3.2
PyMuPDF==1.26.7
python-docx==1.2.0
Pillow==13.0.0
pywin32==312
```

### 9.2 安装并启动

```powershell
# 建虚拟环境
py -3.13 -m venv .venv
$py = (Resolve-Path '.\.venv\Scripts\python.exe').Path

# 用国内镜像安装依赖
& $py -m pip install --index-url https://pypi.tuna.tsinghua.edu.cn/simple -r '.\requirements.txt'
& $py -m pip check

# 启动
& $py '.\Rhythm文档助手.py'
```

### 9.3 跑测试

```powershell
& $py -m unittest discover -s tests -v
```

---

## 十、打包与发布

两种产物共用**一次** PyInstaller 构建，取用的都是 `dist\Rhythm文档助手\` 整个目录。

### 10.1 构建程序目录

```powershell
& $py -m PyInstaller --noconfirm --clean '.\Rhythm文档助手.spec'
```

完成标志：日志出现 `Build complete!`，且下面两条都返回 `True`：

```powershell
Test-Path '.\dist\Rhythm文档助手\Rhythm文档助手.exe'
Test-Path '.\dist\Rhythm文档助手\_internal\res\text.ico'
```

### 10.2 生成便携 ZIP

```powershell
New-Item -ItemType Directory -Force '.\release' | Out-Null
Compress-Archive -LiteralPath '.\dist\Rhythm文档助手' `
  -DestinationPath '.\release\Rhythm文档助手-Windows-x64.zip' `
  -CompressionLevel Optimal -Force
```

### 10.3 生成安装包（Inno Setup）

源码根目录放 `installer.iss`，关键片段：

```ini
#define AppName "Rhythm文档助手"
#define AppExe  "Rhythm文档助手.exe"

[Setup]
DefaultDirName={localappdata}\Programs\{#AppName}
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=release
OutputBaseFilename={#AppName}-Setup-x64
SetupIconFile=res\text.ico

[Files]
Source: "dist\{#AppName}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
```

编译：

```powershell
& 'D:\Inno Setup 7\ISCC.exe' '.\installer.iss'
$LASTEXITCODE    # 0
```

> `[Files]` 里的 `recursesubdirs createallsubdirs` **不能省**。少了它 `_internal` 不会被打进安装包，装完双击必定闪退且不报错。

---

## 十一、安全性说明

- **本地处理**：不联网、不上传、不收集任何使用数据，转换全在本机完成；
- **无隐私采集**：不读取与转换无关的文件，不读写浏览器/聊天记录，不驻留后台；
- **可自证**：成品已提交奇安信威胁情报中心做静态分析，`_internal` 内各二进制与文档均未见风险项。

| 静态分析概要                               | 威胁情报检索                              |
| ------------------------------------------ | ----------------------------------------- |
| ![静态分析](docs/images/p10_scan_info.png) | ![威胁情报](docs/images/p11_scan_ioc.png) |

> PyInstaller 打包的程序偶尔会被部分杀毒引擎误报（启动器解包行为被判可疑）。若遇到，请将程序目录加入信任区；介意的话，直接用源码运行即可（见第九节）。

---

## 十二、注意事项

1. **只在功能匹配时选文件**：这是 PDF 为主的操作工具，选错后缀（例如把 `.exe` 拖进"PDF 合并"）可能触发难以预料的行为。程序有异常处理，但不排除卡死；遇到请用任务管理器结束进程后重启。
2. **页码范围要按格式填**：拆分时留空 = 全部页；指定页写 `1-5` 或 `5`。格式不对只会提示，不会影响源文件。
3. **输出位置**：默认放在第一个文件所在目录。批量处理前建议先确认「输出目录」，避免结果散落在各处。
4. **Office 相关功能依赖本机 Office/WPS**：Word/PPT 转 PDF 走 `win32com` 调用本机 Office。没装或 Office 正在弹窗（激活、登录）时，这条链路会失败——先手动打开一次 Word 确认可用。
5. **程序卡死时的处理**：`Ctrl+Alt+Delete` 打开任务管理器 → 找到「Rhythm 文档助手」→ 右键「结束任务」，然后重启软件。
6. **不要只拷贝 exe**：`_internal` 必须与 `Rhythm文档助手.exe` 保持同目录。

---

## 十三、常见问题 FAQ

<details>
<summary><b>1. 双击 exe 一闪就退，没有任何提示？</b></summary>


九成是 `_internal` 没跟 exe 待在一起。便携版请**整包解压**后再运行；安装版请确认安装目录里同时有 exe 和 `_internal` 文件夹。
</details>

<details>
<summary><b>2. Word 转 PDF 失败，日志里只有一句"失败原因"？</b></summary>


这条链路依赖本机 Office。先手动打开一次 Word/PPT，确认能正常打开该文档；若 Office 处于未激活、需要登录或受保护视图状态，自动化调用会被挂起。改用 WPS 也可以，但需保证它已设为默认打开程序。
</details>

<details>
<summary><b>3. PDF 转 Word 出来的排版和原文有差异？</b></summary>


PDF 本身不保存"段落"概念，只能从版面反推。程序按字号、行距、缩进、字体样式重建段落与表格，绝大多数文档效果良好；扫描件（整页是图）没有文本层，转换结果会是空白或图片，这类需要 OCR，本项目未包含。
</details>

<details>
<summary><b>4. 页码填了但报错"要求处理到第 99 页"？</b></summary>


页码超出了源文件实际页数。改成本文件范围内即可，源文件未被修改。
</details>

<details>
<summary><b>5. 合并后顺序不是我想要的？</b></summary>


合并按**文件区列表的顺序**执行。先把文件按目标顺序重命名（`1.pdf`、`2.pdf`…）再整批拖入，或拖入后在文件区核对顺序。
</details>

<details>
<summary><b>6. 换了背景图，重启后变回默认？</b></summary>


背景记录的是绝对路径。原图被移动、删除或改名后就会失效，重新选一次即可。
</details>

<details>
<summary><b>7. 杀毒软件报毒 / 直接把 exe 删了？</b></summary>


PyInstaller 程序的常见误报。把安装目录加入信任区；也可以从源码运行。
</details>

<details>
<summary><b>8. 能把程序放到 U 盘里带走吗？</b></summary>


可以，便携版就是为此设计的。整个文件夹一起拷，运行时注意 U 盘路径变动不影响（程序不依赖安装路径）。
</details>

---

## 十四、开发记录：踩过的坑

| 现象                              | 原因                                             | 解决                                                         |
| --------------------------------- | ------------------------------------------------ | ------------------------------------------------------------ |
| 打包后双击闪退、无报错            | `_internal` 未随 exe 一起分发                    | ZIP 整包解压；安装包 `[Files]` 加 `recursesubdirs`           |
| 装进 `Program Files` 后写不出文件 | 目录受保护，低权限进程无法写入                   | 安装目录改 `{localappdata}\Programs\`，`PrivilegesRequired=lowest` |
| 打包后界面图标/素材丢失           | `res` 未作为 `datas` 打入，或按相对路径找资源    | `.spec` 里 `datas=[('res','res')]`，运行时统一经 `core/paths.py` 定位 |
| 转换时整个界面卡住                | 转换在主线程执行                                 | 任务交给 `core/worker.py` 子进程，主进程只更新进度与日志     |
| Office 自动化偶发失败             | Office 弹窗（激活/登录/受保护视图）阻塞 COM 调用 | 单独捕获 Office 异常并在日志里给出可读原因                   |
| 超页数处理导致异常                | 未校验页码上界                                   | 处理前比对页数，越界给出明确提示且不动源文件                 |

---

## 十五、后续可改进方向

- [ ] 扫描件 PDF 的 OCR（图片型页面提取文字）
- [ ] 输出文件名模板（如 `原名_合并_20260101.pdf`）
- [ ] 记住上次使用的功能与输出目录
- [ ] 深色主题 / 界面缩放适配高 DPI
- [ ] 批量任务队列持久化，异常退出后可续跑
- [ ] 支持 EPUB / Markdown 到 PDF
- [ ] 为 `pdf_ops`、`pdf_to_docx` 补充更多边界用例测试

---

## 十六、作者与许可

```text
名称：Rhythm 文档助手
形态：Windows 桌面工具（Python + wxPython）
作者：CHENG
主页：https://github.com/Bossoffer
```

**License：MIT**

> 本软件已开源，欢迎学习与二次开发；禁止将源码用于任何违法犯罪活动。对源码的恶意删改与发布与原作者无关。软件不会获取用户私人信息，也不会破坏用户终端。软件最终解释权归作者所有。
>
> 使用中遇到 bug、异常或改进建议，欢迎邮件反馈。

**如果这个工具帮到了你，点个 ⭐ Star 就是最好的支持。**

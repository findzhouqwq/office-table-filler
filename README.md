# 表格批量填写工具（Windows GUI）

一个 Windows 桌面工具，用图形界面把各种来源的数据批量填进表格 / 文档。
主要适配 **Microsoft Office**（Excel / Word / PowerPoint），同时适配 **WPS Office** 与 **OnlyOffice**。

## 下载与运行

在 [v1.4.12 发布页](https://github.com/findzhouqwq/office-table-filler/releases/tag/v1.4.12) 下载对应的 ZIP 和 `SHA256SUMS`。本次更新保留未映射列的公式，加快大表处理，并支持取消任务。[更新日志](CHANGELOG.md)

- **Windows x64 便携版**，完整解压 `TableFiller-1.4.12-windows-x64.zip`，保留同目录的 `_internal` 文件夹，双击 `TableFiller.exe`。包内已包含 Python 和 RapidOCR 模型。
- **源码版**，安装带 `py` 启动器的 Python 3.12，解压 `app-1.4.12.zip` 后双击 `run.bat`，首次运行需联网安装依赖。

在下载目录打开 PowerShell，运行 `Get-FileHash *.zip -Algorithm SHA256`，将所下载文件的哈希与 `SHA256SUMS` 对照。此版本未签名，Windows 可能显示“未知发布者”。安装向导需要签名清单，请使用上面的启动方式。

## 三种填表方式

| 页面 | 功能 | 典型场景 |
| --- | --- | --- |
| ① 图片识别填表 | 批量选择图片，OCR 识别后填进 Excel；支持整张表格的**网格识别**，也支持**按字段提取** | 身份证、发票、报关单、表格截图批量录入 |
| ② 文字填表 | 粘贴文本 / 导入 CSV、TXT、JSON、XLSX，按列映射填进 Excel | 从聊天记录、报告、文本里抽字段入表 |
| ③ 跨文件填表 | 从一个或多个源文件读数据，按字段映射写入多个目标文件（Excel / Word / PPT） | 用 Excel 名单批量生成 Word 入职表、PPT 人员页 |

## 日常办公增强

| 能力 | 说明 |
| --- | --- |
| 模板保存 / 复用 | 每个页面顶部都有模板栏：保存、应用、删除、导入、导出 JSON 模板，重复任务一键还原 |
| 生成前预览 / 校验 | “预览 / 校验”按钮先展示将要写入的行、目标列和问题清单；有错误时禁止执行 |
| 自动备份 / 安全输出 | 覆盖已有文件前自动生成 `文件名.bak-时间戳` 备份；写入走临时文件 + 原子替换，失败不会留下半成品 |
| PDF / 扫描件 | 图片页可直接选择 PDF，自动按页渲染后 OCR；文字 / 跨文件页支持有文字层的 PDF |
| 侧边填表助手 | 贴在屏幕右缘的常驻面板：剪贴板一键识别分类、直接追加到目标表格、字段速填 / 单项 / 整行复制、读取表头，可收起为窄条 |

模板默认保存在用户配置目录（Windows：`%APPDATA%\TableFiller\templates`，
macOS：`~/Library/Application Support/TableFiller/templates`，
Linux：`~/.config/TableFiller/templates`），可用环境变量 `TABLE_FILLER_HOME` 覆盖。

## 侧边填表助手（贴屏幕右侧，可收起）

除了批量填表，工具还提供一个辅助**手工填表**的侧边面板：它贴着当前屏幕的右边缘，
默认置顶在 Excel / WPS 窗口旁边，随时取用。

- **打开方式**：主界面右上角「填表助手」按钮，或菜单「工具 → 侧边填表助手」，
  快捷键 `Ctrl+Shift+A`。
- **始终贴边**：面板贴着屏幕右侧显示，拖动渐变标题栏可上下调整位置；「已置顶」
  可切换是否总在最前。
- **字段速填**：按「字段名 + 值」维护常用字段，每个字段可单独点「复制」粘贴；
  在字段值输入框按回车也可复制。
- **整行复制**：点「复制整行（Tab 分隔）」按列顺序写入剪贴板，保留中间空列，
  在 Excel / WPS 中粘贴即可对齐到一行。
- **读取表头**：点「读取表头」自动从主界面当前目标表格读取表头生成字段，
  同名字段已填的值会保留。
- **一键识别剪贴板**：复制一段文字后点「⚡ 一键识别剪贴板」，自动识别并分类
  姓名、手机、座机、身份证、邮箱、地址、公司、部门、职位、日期、金额、银行卡、
  统一社会信用代码等 30 余类字段；优先解析 `字段：值` 形式，也支持无标签纯值、
  换行后的字段值，以及从 Excel 复制的单行 Tab 分隔内容（按列对齐表头）。
- **直接填入表格**：点「直接填入目标表格」，把当前字段作为新行追加到主界面选中的
  表格末尾；按真实表头匹配列（例如「手机」写入「联系电话」列），写入前确认并自动备份。
- **跨文件复制**：点「开始框选（长按右键拖动）」后出现全屏透明覆盖层，长按右键
  在 Excel / WPS 单元格上拖动即可用**绿色边框和绿色半透明填充**框选一块，松开后
  可继续框选更多块；`Enter` 完成、`Esc` 取消、`Backspace` 撤销上一块、`Delete` 清空。
  框选结果进入复制缓冲，切换到目标文件并选中目标表后点「一键粘贴 N 块」，按选择
  顺序追加到表格末尾，保留现有数据并自动备份；缓冲区可继续粘贴到其他文件。
  该功能仅支持 Windows（需要运行中的 Excel / WPS，WPS 若不支持按屏幕位置读取
  单元格会提示改用 Microsoft Excel）。目标文件若正被 Excel / WPS 打开会无法保存，
  请先关闭目标文件，或在主界面把输出路径设为新文件后再粘贴。面板收起为右缘
  窄条时，窄条顶部的绿色按钮也能直接开始框选。
- **收起 / 展开**：点标题栏「›」或按 `Esc` 收起为屏幕右缘的渐变窄条，
  点击窄条即可展开；点「✕」关闭面板，可从主界面再次打开。
- 字段内容、置顶状态与面板垂直位置自动保存，下次打开自动恢复。

## 界面与主题

- 统一主题层 `app/ui/theme.py`：集中管理配色与 Qt 样式表，主色靛蓝、浅灰背景、白色圆角卡片。
- 三个功能页均为「卡片 + 标签页」布局：配置项收进卡片，预览 / 规则 / 映射用标签页切换，
  表格获得更多纵向空间；主操作按钮统一为靛蓝实心主按钮。
- 执行报告为可折叠卡片，默认收起，运行结束自动展开。
- 侧边填表助手为无边框圆角面板：渐变标题栏、柔和投影、可收起为渐变窄条，
  字段列表与使用提示分区展示。
- 应用图标在运行时绘制，无需外部图片资源；窗口默认 1360×800，适配 1366×768 及以上屏幕。

## 对 Office 套件的适配

工具的写入引擎有两层：

1. **直接读写引擎（默认，始终可用）** —— 用 openpyxl / python-docx / python-pptx 直接读写 OOXML 文件。
   Office、WPS、OnlyOffice 都使用同一套 `.xlsx / .docx / .pptx` 格式，因此**三者通吃**，
   不需要 Office 正在运行。
2. **COM 引擎（可选，核心层提供）** —— 检测到已安装 Microsoft Excel 或 WPS 表格时，
   可以通过 Windows COM 驱动真实程序；打开工作簿前会强制禁用宏
   （`AutomationSecurity = ForceDisable`），避免来源不明的 `.xlsm` 执行宏。

> 说明：当前界面的三种填表流程统一使用「直接读写」引擎，不会启动 Office / WPS；
> COM 引擎保留给脚本或后续扩展使用。直接读写引擎不保留图表、透视表等复杂对象，
> 需要保留时请在 Office / WPS 中打开结果复核。

## 图形化安装程序（适用于带签名清单的版本）

`installer/` 目录提供与常见 Windows 软件一致的**向导式图形安装程序**，
全程无命令框（黑色控制台窗口）：

- `installer/TableFiller-Setup.exe`：编译好的安装程序，双击即可（需先按下面的步骤生成）。
- `installer/Install.vbs`：未编译时的等价入口，双击同样以无窗口方式启动安装向导。
- `installer/build-setup.bat`：在 Windows 上把安装脚本编译成单文件 EXE。

安装向导包含「欢迎 → 选择安装位置 → 附加任务 → 正在安装 → 完成」五个页面：

| 功能 | 说明 |
| --- | --- |
| 自定义安装位置 | 默认 `%LOCALAPPDATA%\Programs\TableFiller`，可浏览选择其他目录；安装在当前用户下，无需管理员权限 |
| 附加任务 | 可勾选创建**桌面快捷方式**、**开始菜单快捷方式**、**固定到任务栏** |
| 自动下载程序本体 | 从 GitHub Release 获取 `app-<版本>.zip` + `manifest-<版本>.json` + 签名，镜像依次 `ghfast.top` → `gh-proxy.com` → GitHub 官方 |
| 完整性校验 | 清单用内置 RSA 公钥验签，`app-<版本>.zip` 再校验 SHA256 与大小；任一不符自动切换下一源 |
| 自动准备 Python | 若未检测到 Python 3.10–3.13，自动下载 Python 3.12.8：华为云 → 阿里云 → Python 官方，并校验 Authenticode 签名 |
| VC++ 运行库 | 自动检测 Microsoft Visual C++ 2015–2022 x64 运行库，缺失时静默安装微软官方 `vc_redist.x64.exe`（校验微软签名；该组件可能触发一次 UAC 授权） |
| 自动安装依赖 | 创建独立 `.venv`，pip 依次尝试清华 PyPI → 阿里云 PyPI → PyPI 官方 |
| 卸载 | 「设置 → 应用」中卸载，或运行安装目录下的 `uninstall.ps1`；会清理快捷方式、任务栏固定项与注册表 |
| 卸载时的模板 | 卸载确认框可选择是否删除 `%APPDATA%\TableFiller`（用户模板与设置），默认选择“否”即保留 |
| 升级 | 覆盖安装前自动把旧版程序文件备份到 `%LOCALAPPDATA%\Programs\TableFiller-backup-<时间戳>`，用户模板不受影响 |

> 安装过程需要联网下载程序与依赖，首次安装依赖体积较大，请耐心等待进度条完成。

### 安全与完整性

镜像只负责搬运字节，可信性由签名兜底：

1. 安装程序内置发布公钥，只有用对应私钥签名的 `manifest-<版本>.json` 才会被接受；
2. 清单通过后，再校验 `app-<版本>.zip` 的 **SHA256 + 文件大小**；
3. 校验失败会自动切换到下一个镜像；全部失败则中止安装，不会运行未经验证的程序；
4. Python 安装包与 VC++ 运行库额外做 **Authenticode** 校验（分别要求 Python Software Foundation / Microsoft 签名）。

发布签名文件由 `installer/sign-release.ps1` 生成（需要私钥，私钥不进入仓库）：

```powershell
$env:TABLEFILLER_SIGNING_KEY = 'D:\keys\tablefiller-signing.xml'
pwsh -File installer\sign-release.ps1 -Version 1.4.12
```

生成 `dist\app-1.4.12.zip`、`dist\manifest-1.4.12.json`、`dist\manifest-1.4.12.sig` 后，作为 GitHub Release 资产上传；
安装程序先从 `releases/latest/download/` 获取，若找不到自身版本的清单（例如已有更新版本发布），
再回退到 `releases/download/v<版本>/`。资产名带版本号，
可避免 CDN / 镜像缓存把旧版本的清单或安装包混进新版本。

### 代码签名与 SmartScreen

未签名的 `TableFiller-Setup.exe` 和 PyInstaller 产物会触发
“Windows 已保护你的电脑”以及部分杀软拦截。建议用代码签名证书签名：

```bat
set SIGN_PFX=D:\certs\my.pfx
set SIGN_PASSWORD=******
installer\build-setup.bat
```

`build-setup.bat` 检测到 `SIGN_PFX` 或 `SIGN_THUMBPRINT` 时会自动调用
`installer\sign-setup.bat`，使用 `signtool` 做 SHA256 签名并打时间戳。
签名后仍需一定下载量才能建立 SmartScreen 信誉；EV 证书可立即获得信誉。

### 生成安装程序 EXE

在 Windows 上安装 PowerShell 5.1+ 后，双击或在命令行运行：

```bat
installer\build-setup.bat
```

脚本会自动安装 `ps2exe` 模块并生成 `installer\TableFiller-Setup.exe`
（无控制台、带图标、版本 1.4.12.0）。发布对应的程序包和签名清单后即可分发该 EXE。若希望窗口标题也显示图标，
可将 `installer\TableFiller.ico` 与 EXE 放在同一目录。

## 安装

需要 Python 3.10+（推荐 3.11 / 3.12）。

```bat
cd office-table-filler
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

也可以直接双击 `run.bat`（首次会自动创建虚拟环境并安装依赖）。

OCR 说明：默认引擎是 **RapidOCR（中文 + 英文）**，安装时自动下载 ONNX 模型，无需额外配置。
如已安装 Tesseract，也可在界面“识别引擎”中切换。

## 使用方法

三个功能页都可以先点“预览 / 校验”。表格最多显示 200 行，宽表会进一步减少显示行数。文字填表和跨文件填表也会检查预览范围之外的记录，执行时按完整数据处理。

处理过程中可点“取消任务”。程序会在当前步骤结束后停止。跨文件填表按文件保存，取消前已生成的文件会保留。

### ① 图片识别填表

1. 选择目标 Excel 文件（表头行用于列映射）。
2. 添加图片或扫描件 PDF（可多选）。批量预览取前 5 个文件，每份 PDF 最多识别前 3 页。
3. 选择方式：
   - **表格网格识别**：图片中画有表格线时，自动检测行列并整表写入。
   - **字段提取**：为每个字段配置提取规则（标签 / 关键词 / 正则 / 行号），每张图片填一行。
4. 选择写入位置（如 `A1`）、是否追加、输出文件，点击“开始批量填表”。

### ② 文字填表

1. 选择目标 Excel，读取目标表头。
2. 添加来源文件（CSV / TSV / TXT / JSON / XLSX / 文字版 PDF）或直接粘贴文本。
3. 建立“目标列 ↔ 源字段”映射，可点“按同名表头自动生成”。遇到重复表头，可用 `姓名_2` 选择第二个同名源字段，用列字母指定目标列。
4. 点击“开始填表”。

文字填表和图片字段提取只写入映射指定的列，其他列的原值和公式会保留。勾选“写入前清空目标工作表”会先清除整张表的单元格和合并区域。映射后整行为空的记录会跳过。

### ③ 跨文件填表

1. 添加源文件（可多个），载入预览。
2. 添加目标文件（可多个，Excel / Word / PPT）。
3. 添加映射行：`源字段 → 目标类型 → 位置参数`。
   - Excel 单元格：`Sheet1!B2`（可用 `步进=1` 让多条记录逐行下移）
   - Word 单元格：`table=0,row=1,col=2`
   - Word / PPT 占位符：在模板和位置参数里填写 `{{姓名}}`，也支持 `{{ 姓名 }}`。
   - PPT 单元格：`slide=0,table=0,row=1,col=1`
4. 选择输出目录。勾选“按源数据逐行生成”可为每条记录生成一份 Word / PPT，Excel 会将多条记录写入同一工作簿。点击“开始跨文件填表”。

## 打包为 exe

```bat
pyinstaller --noconfirm --windowed --name TableFiller --icon installer\TableFiller.ico --collect-all rapidocr_onnxruntime --add-data "app;app" main.py
```

也可直接运行 `build.bat`。脚本通过 `--collect-all rapidocr_onnxruntime` 收集 OCR 模型。分发便携版时，请压缩整个 `dist\TableFiller` 目录。

## 项目结构

```
office-table-filler/
├── main.py                 入口
├── make_samples.py         生成演示样例
├── requirements.txt
├── run.bat / build.bat
├── installer/
│   ├── TableFillerSetup.ps1  图形化安装向导（PowerShell + WinForms）
│   ├── Install.vbs           无命令框启动安装向导
│   ├── build-setup.bat       编译 TableFiller-Setup.exe
│   ├── sign-setup.bat        signtool 代码签名
│   ├── sign-release.ps1      生成签名发布清单（app.zip / manifest）
│   └── TableFiller.ico       安装程序图标
├── app/
│   ├── core/
│   │   ├── spreadsheet.py   表格引擎（openpyxl / Excel COM）
│   │   ├── data_io.py       读取 xlsx / csv / txt / json / docx / pptx / pdf
│   │   ├── ocr.py           OCR 引擎抽象（RapidOCR / Tesseract / Windows OCR）
│   │   ├── table_detect.py  OpenCV 表格线检测与词聚类
│   │   ├── mapping.py       字段提取与列匹配
│   │   ├── targets.py       跨文件目标位置解析
│   │   ├── filler.py        三种填表方式的编排
│   │   ├── validation.py    执行前校验
│   │   ├── preview.py       执行前预览
│   │   ├── templates.py     模板保存 / 复用
│   │   ├── safeio.py        原子写入与自动备份
│   │   ├── field_detect.py  剪贴板字段识别 / 表头对齐 / 追加行
│   │   ├── pdf_io.py        PDF 文本提取与逐页渲染
│   │   ├── models.py        数据结构
│   │   └── utils.py         文本 / 数字 / 日期工具
│   └── ui/
│       ├── main_window.py
│       ├── theme.py         主题：配色 / 样式表 / 卡片组件
│       ├── image_tab.py     图片识别填表
│       ├── text_tab.py      文字填表
│       ├── cross_tab.py     跨文件填表
│       ├── side_panel.py    侧边填表助手（贴屏幕右缘、可收起）
│       ├── template_bar.py  模板工具栏
│       ├── preview_dialog.py 预览 / 校验对话框
│       ├── mapping_widgets.py
│       └── common.py
└── tests/                  单元测试
```

## 运行测试

```bat
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python make_samples.py
python -m unittest discover -s tests -v
```

## 已知限制

- 图片是**照片 / 有透视变形**时，表格线检测会退化为按词聚类，建议先截成规整图片。
- 直接读写引擎会保留单元格值与样式，但复杂对象（图表、透视表）不会被保留；
  当前界面不自动切换到 COM 引擎，需要这些对象时请在 Office / WPS 中复核结果。
- Word / PPT 的表格行追加依赖 `python-docx` / `python-pptx` 能力，复杂模板建议在目标程序中检查。

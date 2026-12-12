# 交接文档：表格批量填写工具（Windows GUI）

> 面向接手维护的人。先读 `AGENTS.md`（协作约定、命令、分层规则、已知坑），
> 再看本文件的「架构」与「扩展点」。

## 1. 这是什么

一个 Windows 桌面工具，用图形界面把各种来源的数据批量填进表格 / 文档。
主要适配 **Microsoft Office**（Excel / Word / PowerPoint），同时适配 **WPS Office** 与 **OnlyOffice**。

三种填表方式：

| 页面 | 功能 | 典型场景 |
| --- | --- | --- |
| ① 图片识别填表 | 批量图片 OCR + 表格线检测，整表或按字段填入 Excel | 发票、证件、报关单、表格截图批量录入 |
| ② 文字填表 | 粘贴文本 / CSV / TXT / JSON / XLSX → Excel | 从聊天记录、报告里抽字段入表 |
| ③ 跨文件填表 | 多源文件 → 多目标文件（Excel / Word / PPT） | 用 Excel 名单批量生成 Word 入职表、PPT 人员页 |

日常办公增强（已实现）：

| 能力 | 说明 |
| --- | --- |
| 模板保存 / 复用 | 每个页面顶部模板栏：保存、应用、删除、导入、导出 JSON |
| 生成前预览 / 校验 | 先展示将写入的行、目标列和问题清单，有错误时禁止执行 |
| 自动备份 / 安全输出 | 覆盖前生成 `文件名.bak-时间戳`，写入走临时文件 + 原子替换 |
| PDF / 扫描件 | 图片页可直接选 PDF 逐页渲染后 OCR；文字 / 跨文件页支持带文字层 PDF |
| 侧边填表助手 | 贴屏幕右缘的常驻面板：剪贴板一键识别、直接追加、字段速填、跨文件框选复制 |
| 图形化安装程序 | 无控制台向导，自动下载程序与依赖，镜像失败自动回退 |

## 2. 快速开始

### 2.1 环境

- Windows 10/11
- Python 3.10+（推荐 3.11 / 3.12，已在 3.12 验证）
- 联网安装依赖（首次会下载 RapidOCR 的中文模型）

### 2.2 安装

推荐使用图形化安装程序（详见 README「图形化安装程序」章节）：

- `installer\TableFiller-Setup.exe`：编译好的无控制台安装向导（由 `installer\build-setup.bat` 生成）。
- `installer\Install.vbs`：未编译时双击启动同一向导，同样不显示命令框。

安装向导会自动完成：从 GitHub Release 下载程序本体（清单 RSA 验签 + SHA256 校验，
镜像一 → 镜像二 → GitHub 官方）、检测或安装 Python 3.12（华为云 → 阿里云 → python.org，
并校验 Authenticode）、检测并静默安装 VC++ 2015–2022 x64 运行库、
创建 `.venv` 并安装依赖（清华 → 阿里云 → PyPI 官方），
可选创建桌面 / 开始菜单 / 任务栏快捷方式，并注册卸载信息。

升级与卸载约定：

- 覆盖安装前，自动把旧版程序文件备份到 `%LOCALAPPDATA%\Programs\TableFiller-backup-<时间戳>`；
- 用户模板位于 `%APPDATA%\TableFiller\templates`，升级不触碰；
- 卸载时弹窗询问是否删除用户模板与设置（默认保留）。

手动安装（开发调试用）：

```bat
cd office-table-filler
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

或直接双击 `run.bat`（自动建虚拟环境 + 装依赖）。

### 2.3 环境自检

```bat
python main.py --check
```

输出表格引擎、OCR 引擎和各模块是否可用。

### 2.4 跑演示

```bat
python make_samples.py
python demo.py
```

`make_samples.py` 生成样例文件（含一张带表格线的合成图片）；`demo.py` 依次演示三种填表方式，结果写到 `demo_output/`。

### 2.5 跑测试

```bat
python -m unittest discover -s tests -v
```

Linux / CI（无显示器）下：

```bash
QT_QPA_PLATFORM=offscreen python -m unittest discover -s tests
```

当前基线 **201 个用例**（跳过数随环境变化）。OCR / Windows 相关用例在缺少对应依赖时自动跳过。

## 3. 架构

```
office-table-filler/
├── main.py                 入口：--check / 启动 GUI
├── make_samples.py         生成演示样例
├── demo.py                 三种填表方式的端到端演示
├── run.bat / build.bat     一键运行 / 打包
├── requirements.txt
├── AGENTS.md               编码助手协作约定
├── README.md               用户手册
├── CHANGELOG.md            版本更新报告
├── HANDOVER.md             本文件
├── installer/              图形化安装程序
│   ├── TableFillerSetup.ps1   WinForms 五页向导（校验 / 下载 / 依赖 / VC++ / 快捷方式 / 卸载）
│   ├── Install.vbs            无命令框启动向导
│   ├── build-setup.bat        ps2exe 编译 TableFiller-Setup.exe（可选自动签名）
│   ├── sign-setup.bat         signtool 代码签名
│   ├── sign-release.ps1       生成 app-<版本>.zip + 签名清单
│   └── TableFiller.ico        安装程序图标
├── app/
│   ├── core/               引擎层（与 UI 无关，可单独调用）
│   │   ├── spreadsheet.py  表格引擎：openpyxl 直接读写 + Excel/WPS COM
│   │   ├── data_io.py      读取 xlsx/csv/txt/json/docx/pptx/pdf
│   │   ├── ocr.py          OCR 引擎抽象：RapidOCR / Tesseract / Windows OCR
│   │   ├── table_detect.py OpenCV 表格线检测 + 词聚类
│   │   ├── mapping.py      字段提取规则 + 列匹配
│   │   ├── targets.py      跨文件目标位置解析（紧凑字符串）
│   │   ├── field_detect.py 剪贴板字段识别（纯规则，无第三方依赖）
│   │   ├── screen_copy.py  屏幕框选读取 + 多块追加写入（Windows COM）
│   │   ├── filler.py       三种填表方式的编排（核心）
│   │   ├── templates.py    模板保存 / 读取 / 导入导出
│   │   ├── validation.py   执行前校验
│   │   ├── preview.py      执行前预览
│   │   ├── safeio.py       自动备份 + 原子写入
│   │   ├── pdf_io.py       PDF 文本提取 / 逐页渲染
│   │   ├── models.py       数据结构
│   │   ├── errors.py       用户可见异常
│   │   └── utils.py        文本/数字/日期工具
│   └── ui/                 PySide6 界面
│       ├── main_window.py  主窗口（品牌栏 + 标签页 + 状态栏）
│       ├── theme.py        主题：配色 / 样式表 / 卡片与可折叠组件
│       ├── image_tab.py    图片识别填表
│       ├── text_tab.py     文字填表
│       ├── cross_tab.py    跨文件填表
│       ├── side_panel.py   侧边填表助手（含跨文件框选复制）
│       ├── screen_select.py 全屏透明框选覆盖层（绿色橡皮筋）
│       ├── template_bar.py 模板工具栏
│       ├── preview_dialog.py 预览 / 校验对话框
│       ├── mapping_widgets.py  规则/映射表格控件
│       └── common.py       文件对话框、后台线程
└── tests/
```

### 3.1 Office 适配原理（两层引擎）

1. **直接读写引擎（默认，始终可用）**
   用 openpyxl / python-docx / python-pptx 直接读写 OOXML 文件。
   Office、WPS、OnlyOffice 都用同一套 `.xlsx/.docx/.pptx` 格式，所以**三家通吃**，
   不需要 Office 在运行。

2. **COM 引擎（可选，核心层）**
   检测到已安装 Microsoft Excel 或 WPS 表格时，可通过 Windows COM 驱动真实程序。
   打开工作簿前会设置 `AutomationSecurity = ForceDisable`（3）强制禁用宏，
   再调用 `Workbooks.Open`；`DisplayAlerts = False` 不能替代这一步。
   **当前 GUI 的三种填表流程统一使用直接读写引擎**（`OpenpyxlEngine`），
   不会自动启动 Office / WPS；需要保留图表等复杂对象时请在 Office 中复核结果。
   非 Windows 上不得 import 崩溃：`pywin32` / `pythoncom` 只在方法内部延迟导入。

> 建议默认用直接读写引擎；如后续要让 GUI 自动启用 COM，需要先在
> `get_spreadsheet_engine()` 与各填表请求里显式串起来，并补 Windows 集成测试。

### 3.2 关键设计约定

- **坐标一致性**：OCR 词框与表格线检测必须在同一张（预处理后）图上，否则词会串列。
  `OcrEngine.recognize_with_image()` 返回识别结果 + 预处理图，网格检测复用同一张图。
  （曾经的坑：在原始图上找线、在放大图上取词，导致词全部错位。）

- **填表模式**：
  - `grid`：每张图一个完整表格，检测行列后整表写入。
  - `fields`：每张图提取字段，按列映射写一行。

- **跨文件映射**：一条映射 = `源字段 → 目标类型 + 位置参数`。
  位置参数示例：
  - Excel 单元格：`Sheet1!B2`（可加 `步进=1` 让多条记录逐行下移）
  - Word 单元格：`table=0,row=1,col=2`
  - Word 占位符：`{{姓名}}`（正文里写 `{{姓名}}`）
  - PPT 单元格：`slide=0,table=0,row=1,col=1`

  按目标文件扩展名过滤映射（`models.KIND_EXTENSIONS`），互不兼容的目标自动跳过。

- **批量语义**：
  - `batch_by_row=True`：每个源记录生成一份目标文件（`template_001.docx` 等）。
  - `batch_by_row=False`：所有记录写进同一个文件。
  - 输出重名（不同目录下同名目标）或目标目录已有同名文件时，会自动追加 `-2`、`-3`
    后缀并在报告里提示，绝不静默覆盖；`overwrite=True` 只允许覆盖“本次运行之前
    已存在”的文件，不会让同一次运行的输出互相覆盖。

- **重复表头**：`TableData.as_records()` 会把重复表头转成 `姓名`、`姓名_2`… 的
  唯一键，保留所有列的数据；按表头名映射时默认使用第一列，并在预览/报告里给出提示。
  目标表头的 `header_map()` 采用“首次出现优先”，与 COM 引擎及字段归一化保持一致。

- **后台任务**：`app/ui/common.py` 的 `Worker` 支持协作式取消（`should_stop`）。
  窗口关闭时 `on_before_close()` 请求取消并等待线程真正结束；若超时仍未结束，
  返回 `False` 阻止关闭，而不是销毁运行中的 `QThread`（会直接终止进程）。
  `QThread.terminate()` 禁止使用。

- **并发保存**：`OpenpyxlEngine` 记录打开时的 `(mtime, size)`，保存前再比对；
  目标在填写期间被 Excel / WPS / 另一个任务改写时拒绝覆盖并给出中文提示。
  同一目标的保存用进程内锁串行化，避免两个页签同时写同一文件时后写覆盖先写。
  （跨进程/跨输出文件的并发目前只保证不损坏文件，仍是“最后写入者生效”。）

- **安全输出**：所有写文件走 `safeio.save_with_backup()`——先写临时文件再原子替换，
  覆盖已有文件前生成 `文件名.bak-时间戳`；失败不会留下半成品。

- **受保护目录的写入降级**（重要，容易踩）：
  部分机器上 Desktop / Documents 被「受控文件夹访问」或安全软件保护，普通写文件
  会抛 `PermissionError`。处理约定：
  1. `backup_file()` 依次尝试「显式 backup_dir → 目标目录 → `default_backup_dir()`
     （AppData，再退回临时目录）」，任一成功即返回；
  2. `save_with_backup()` 在备份失败时**不抛错**，只把提示追加到 `warnings`，
     保存继续执行；
  3. `atomic_write()` 先用 `probe_cache()` 探测目录可写性，不可写时改在系统临时
     目录构建文件，再复制覆盖目标；复制前会把原文件复制到系统临时目录作为恢复副本，
     复制失败时自动还原，无法创建恢复副本时**直接失败、不碰原文件**；
  4. `_write_probe()` **必须用内建 `open()`**，不要用 `tempfile.mkstemp()`——
     在被拦截的目录上 `mkstemp` 会无限挂起而不是抛异常（实测）；
  5. `validation.validate_output()` 复用同一个探测，在流程开始前就把不可写目录
     报成错误，避免用户跑完 OCR 才失败。

- **模板存储**：默认在用户配置目录（Windows `%APPDATA%\TableFiller\templates`），
  可用环境变量 `TABLE_FILLER_HOME` 覆盖，便于测试或多套配置隔离。

- **低端机性能约定**：
  - 自绘控件（框选覆盖层、侧边栏）只重绘脏区，缓存 `QColor/QPen/QFont`；
  - 大面积读写用 `read_block()` / `write_block()` / `write_rows()`，不要逐单元格解析坐标；
  - 批量填充 `QTableWidget` 时先 `setUpdatesEnabled(False)`，结束再恢复；
  - 预览只保留前 200 行；复制缓冲有块数/单元格上限，避免占满内存。

### 3.3 界面与主题

- 所有视觉样式集中在 `app/ui/theme.py`：调色板常量、`build_stylesheet()`、`apply_theme(app)`。
  `main.py` 创建 `QApplication` 后立即调用 `apply_theme`，不要在页面里散写 `setStyleSheet`。
- 复用组件：
  - `Card`：白色圆角卡片，`Card(title, hint)`，内容加到 `.body`；
  - `CollapsibleCard`：可折叠卡片（执行报告用），`set_expanded(True/False)`；
  - `primary_button` / `ghost_button` / `danger_button`：按钮角色，靠动态属性 `role` 选择样式。
- 布局约定：功能页使用「配置卡片 + 标签页」结构，把预览 / 规则 / 映射放进 `QTabWidget`
  （对象名 `DetailTabs`，有独立 QSS），避免多张卡片在纵向被压扁。
- 主操作按钮统一用 `primary_button`；删除类操作用 `danger_button`，次要链接用 `ghost_button`。
- 应用图标由 `make_app_icon()` 运行时绘制，不依赖图片资源，打包时无需额外传入图标文件。
- 新增控件时优先复用上述组件与 QSS 选择器，避免出现与主题不一致的原生控件。

## 4. 常见问题

| 现象 | 原因 / 处理 |
| --- | --- |
| 图片识别填进去的内容串列 | 图片有透视变形，或预处理放大导致词框与线不在同一坐标系。先用规则字段模式，或把图片裁正。 |
| 识别不出内容 | 确认 OCR 引擎已安装（`--check`）。默认 RapidOCR，中文效果好。 |
| 照片表格识别差 | 表格线检测对规整扫描/截图效果好；照片建议先截图裁正。 |
| 图表/透视表丢失 | 直接读写引擎不保留复杂对象；改用 COM 引擎或装 Office/WPS。 |
| pip 装依赖很慢 | 国内网络可加镜像：`pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple` |
| 安装向导下载失败 | 安装程序已内置镜像回退（ghfast → gh-proxy → GitHub）；全部失败时检查网络/代理后重试。 |
| 任务栏未自动固定 | Windows 10/11 限制较多；从开始菜单右键程序选择“固定到任务栏”即可。 |
| 安装后启动无反应 | 查看安装目录下 `.venv\Scripts\python.exe` 是否存在；必要时删除安装目录重新安装。 |
| 报错「无法创建备份文件：Permission denied」/「输出目录不可写」 | 目标在 Desktop、Documents 等受保护目录，被「受控文件夹访问」或安全软件拦截。把文件移到普通目录（如 `D:\表格`），或在 Windows 安全中心关闭「受控文件夹访问」后重试。备份已能自动兜底到 AppData/临时目录，仍报错说明连目标文件本身都无法覆盖。 |
| 跨文件粘贴时提示无法保存 | 目标文件正被 Excel / WPS 打开。先关闭目标文件，或在主界面把输出路径设为另一个文件后再粘贴。 |

## 5. 已知限制

- 图片为照片/透视变形时，网格检测退化为按词聚类，建议先裁正。
- 直接读写引擎保留单元格值与样式，但复杂对象（图表、透视表）可能丢失。
- Word/PPT 表格行追加依赖 python-docx / python-pptx；复杂模板请在目标程序中复核。
- `.xls`（旧版二进制）不支持，请另存为 `.xlsx`。
- `.docm` / `.pptm`（宏启用文档）不支持：python-docx 无法打开 `.docm`，
  python-pptx 保存 `.pptm` 会丢掉 `vbaProject.bin`；请先另存为 `.docx` / `.pptx`。
  `.xlsm` / `.xltm` 通过 openpyxl `keep_vba` 保留宏。
- COM 引擎需要已安装 Office 或 WPS，且未在本机验证（本机未装 Office）。
- 跨文件框选复制仅支持 Windows，且需要正在运行的可见 Excel / WPS；
  WPS 若不支持 `RangeFromPoint` 会提示改用 Microsoft Excel。

## 6. 扩展点（建议的下一步）

1. **透视校正**：在 `table_detect.detect_grid` 前加一步四点透视变换，提升照片表格准确率。
2. **更多 OCR**：接入 PaddleOCR / 百度/腾讯云 OCR，替换 `ocr.py` 中的引擎即可。
3. **Excel 公式/样式保护**：直接读写时对公式单元格做保护标记，避免误覆盖。
4. **目标单元格可视化选择**：跨文件填表目前靠手填位置参数，可做点击选单元格。
5. **OnlyOffice 专用适配器**：OnlyOffice 无 COM，可加其文档服务器 API 适配（当前走 OOXML 已可用）。
6. **发布自动化**：用 GitHub Actions 在打 tag 时自动生成 `app-<版本>.zip`、签名清单并创建 Release。

## 7. 推送到 GitHub

仓库地址：`https://github.com/findzhouqwq/office-table-filler`

```bash
cd office-table-filler
git add .
git commit -m "feat: 说明本次改动"
git push origin main
```

首次推送或更换机器时需要 GitHub 凭据：

- 已安装 gh：`gh auth login --web`，用浏览器输入设备码完成授权；
- 或为 https 远程配置个人访问令牌（PAT）。

约定：

- 正常 commit 叠加历史，**不使用 force push**，旧版本始终保留。
- **不要把 PAT、私钥等凭据写进仓库、脚本或文档**；只在当次明确授权的操作中临时使用，
  用后尽快到 GitHub 设置里撤销并重新生成。

`.gitignore` 已排除 `.venv/`、`demo_output/`、`samples/`、日志、临时文件，
以及构建产物 `installer/TableFiller-Setup.exe`、`dist/`，仓库保持干净。

### 7.1 发布新版本（含完整性签名）

安装程序只接受内置公钥对应的私钥签名的清单，因此发布必须走以下流程：

```powershell
# 1. 提交要发布的代码（发布包来自 HEAD）
git add . && git commit -m "release: v1.4.8" && git push origin main

# 2. 用私钥生成 app-1.4.8.zip + manifest-1.4.8.json + manifest-1.4.8.sig
$env:TABLEFILLER_SIGNING_KEY = 'D:\keys\tablefiller-signing.xml'
pwsh -File installer\sign-release.ps1 -Version 1.4.8

# 3. 上传为 Release 资产（安装程序优先 releases/latest/download，失败回退到 v<版本> tag）
gh release create v1.4.8 dist\app-1.4.8.zip dist\manifest-1.4.8.json dist\manifest-1.4.8.sig --title "v1.4.8" --notes "发布说明"
```

资产名带版本号，避免 CDN / 镜像缓存把旧清单混进新版本；安装程序按自身版本号取对应文件，
找不到 latest 中的对应资产时回退到 `releases/download/v<版本>/`。

代码签名（安装程序 EXE，可选但强烈建议）：

```bat
set SIGN_PFX=D:\certs\my.pfx
set SIGN_PASSWORD=******
installer\build-setup.bat
```

签名私钥**绝不提交**；丢失私钥后需要重新生成密钥对、更新安装器内置公钥并重新发布。

## 8. 目录地址

- 当前工作区：`/workspace/office-table-filler`
- 持久化副本：`/data/user/projects/office-table-filler`
- Windows 本地示例：`D:\work\office-table-filler`
- 开发虚拟环境：项目下 `.venv`
- 样例数据 / 演示输出：`samples` / `demo_output`

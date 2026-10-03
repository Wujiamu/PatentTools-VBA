# 专利文档工具箱

用于 Microsoft Word 的 VBA 工具集，帮助处理中文专利文档中的重复操作：补充附图标记、转换已有权利要求的固定表述、同步页眉案号，以及清理文本格式。

工具按预设规则处理已有文本，技术方案、申请文件内容和最终表述由使用者编写与确认。

## Windows 安装入口

需要试用已编译模板时，下载并完整解压[2026-10-03 预发布安装包](dist/PatentTools-Windows-preview-2026-10-03.zip)，保存并关闭自己的 Word 文档、退出 Word，再双击包内 **`install-package.cmd`**。安装器会核对哈希、备份旧版并复制到实际 Word Startup；重复安装相同模板会显示 `Already installed`。重开 Word，在宏列表运行 `专利文档工具箱`。

本次实测是 **Windows 10 Pro 22H2 19045.7417 + Word 16.0.20430.20092（64 位）**，完整记录见[验收报告](docs/windows-validation-2026-10-03.md)。**Windows 7 + Word 2010 尚未实测，待同事在目标环境按清单验收。**

需要在目标 Word 从源码构建时，下载[完整构建包](dist/PatentTools-build-kit.zip)，双击完整解压后最外层的 **`安装专利文档工具箱.vbs`**。构建前由使用者按组织策略启用“信任对 VBA 项目对象模型的访问”并关闭 Word；再按命令窗口提示编译、检查六项功能，全部通过后确认。详细步骤见[Windows 新版构建与安装](#windows-新版构建与安装)。

## 功能

| 工具 | 处理范围 | 作用 |
| --- | --- | --- |
| 权利要求标号 | 选中的权利要求 | 根据文档中的附图标记说明，为部件名称补充括号标记，如 `壳体` → `壳体（1）` |
| 具体实施方式标号 | 选中的具体实施方式 | 根据同一份附图标记说明补充标记，如 `壳体` → `壳体1` |
| 权利要求转发明内容 | 选中的权利要求段落 | 按规则处理编号、引用和固定用语，转换为“本发明提供…”、“在一些实施例中…”等表述 |
| 页眉双模式同步 | 文档各节的页眉第一行 | 从文件名提取案号，或以首页页眉第一行为准进行同步 |
| 一键改格式：全文 | 文档正文 | 清理 Markdown 标记、部分不可见字符和标点，统一中英文字体；运行时关闭修订 |
| 一键改格式：选区 | 当前选区 | 对选中文本进行格式清理；可在开启修订时使用，但部分操作不记录修订 |

格式工具当前将中文字体设为楷体，西文字体设为 Times New Roman。运行前请确认这符合所用文档模板的要求。

## 版本与运行环境

当前仓库提供三种形态：

- **源码版**：包含统一的“专利文档工具箱”面板，需要导入 Word 测试模板后使用。
- **[2026-10-03 预发布安装包](dist/PatentTools-Windows-preview-2026-10-03.zip)**：包含从当前源码编译的新模板、安装器、校验值与测试记录，供同事复测。单独的版本化模板为 [`PatentTools-2026-10-03-preview.dotm`](dist/PatentTools-2026-10-03-preview.dotm)。
- **[现有模板](dist/PatentTools.dotm)**：保留六个独立功能宏，尚未包含源码中的工具面板和新入口名称。

`dist/PatentTools.dotm` 是保留的原始基线。Windows 构建脚本从 `src/` 生成候选模板；经目标 Word 编译和功能检查后，才会输出安装目录。发布文件校验值见 [`SHA256SUMS-2026-10-03.txt`](dist/SHA256SUMS-2026-10-03.txt)。预发布包的 Word 构建信息、源码哈希和来源提交分别在包内 `BUILD_INFO.txt`、`RELEASE_INFO.json` 中。

源码按 **Word 2010 的对象模型和 VBA 语法**编写，Windows 桌面版 Word 仍是主要目标。附图标记、权利要求转换和页眉同步现在通过 `modPatentCompat` 使用纯 VBA 解析与 `Collection` 映射回退；在没有 `Scripting.Dictionary` 或 `VBScript.RegExp` 的环境中不再因为这两个组件直接失败。`Scripting.Dictionary` 仍会在可用时优先使用，但不是必需依赖。

这不等于已经证明所有平台都兼容。当前在本机 Microsoft Word for Mac 上验证了兼容模块的导入、编译和附图标记运行；Mac 的 VBE 对带中文文件名的模块导入曾返回 `&H80004005`，而 `.cls` 导出文件会被当作普通模块导入。Mac 手工测试时请使用脚本的 `-AsciiFileNames` 输出，并在 VBE 中新建 `clsStringMap` 类后导入类代码。尚未有 Word 2010 Windows 虚拟机或实体机的集成结果，不能把本机 Word 版本测试写成 Word 2010 已实测。

## 使用现有模板

1. 下载 `dist/PatentTools.dotm`，保存到本地。
2. 在 Word 的“开发工具 → 文档模板 → 模板和加载项”中添加并勾选该模板，按所在环境的宏安全策略启用。
3. 打开待处理的文档并保存副本。使用标号、文本转换或选区格式工具时，先选中目标文本。
4. 在“开发工具 → 宏”中选择对应功能并运行。
5. 检查处理结果，再决定是否保留修改。

现有模板中的格式工具名称分别是 `一键改格式_全文修改_不兼容修订` 和 `一键改格式_选中部分修改_兼容修订`。

## 常用操作

### 补充附图标记

文档中需要有“附图标记说明如下”及对应的名称、标记，例如：

```text
附图标记说明如下：
1 壳体；2 支撑架；3 驱动机构。
```

选中需要处理的权利要求或具体实施方式，再运行对应标号工具。名称应与附图标记说明一致；运行后重点检查名称相互包含、已有标记和同名部件等位置。

### 转换权利要求表述

先将需要转换的权利要求复制到目标位置，再选中这些段落运行工具。**转换会直接修改选区中的原文**。

工具按固定规则删除或替换权利要求编号、附图标记、“所述”、引用语句和“其特征在于”等用语。转换后需要通读，重点核对引用关系、方法步骤顺序和技术含义。

### 同步页眉案号

运行“页眉双模式同步”后，按弹窗选择：

- **是**：从已保存文档的文件名提取案号，更新各节页眉第一行。
- **否**：以首页页眉第一行为准，同步各节页眉。
- **取消**：退出。

处理后检查分节处，以及启用了“首页不同”或“奇偶页不同”的页眉。

页眉第一行已经等于目标案号时不重写，该位置不计入更新数，也不新增修订。两节克隆模式的回归样例见[页眉同步记录](docs/bugs/header-no-op.md)。

### 清理格式

局部处理时点击面板上的“一键改格式：选区（兼容修订）”；需要统一正文格式时点击“一键改格式：全文（不兼容修订）”。公式、化学式、网址、英文内容中的标点和符号可能具有实际含义，应在处理后核对。

全文无修订版在发现文档已有修订时会停止，避免把既有修订静默改成无修订内容；没有既有修订时才临时关闭修订并在成功、取消和异常路径恢复原状态。选区修订兼容版在修订开启时直接写入，撤销记录会在结束时关闭；对反引号、引号等逐项修改会产生修订。标号、权利要求转换和页眉同步会跳过触及既有修订的命中并报告数量，不接受或拒绝用户已有修订。

两项标号工具在开始时记录已有修订的位置，随后插入的标号不会被当成已有修订而阻止后续同名命中。已带正确标号的位置会跳过，重复运行不会重复加号或误报已有修订。复现样例和实测结果见[标号修订回归记录](docs/bugs/figure-tag-revisions.md)。

## 从源码手工导入（可选）

推荐使用下文的 Windows 构建包流程；这一节保留既有的手工导入方式，需要 PowerShell，不是一键安装流程。

仓库中的源码以 UTF-8 保存。导入中文 Windows 的 VBA 编辑器前，在仓库根目录运行：

```powershell
.\scripts\prepare_vbe_import.ps1
```

脚本会将源码严格转换为代码页 936 的导入副本，先回读校验，输出到 `build/vbe-import/`；遇到 GBK 无法表示的字符会直接报错，不会静默写入问号。若目标 VBE 对中文文件名处理异常，可使用：

```powershell
.\scripts\prepare_vbe_import.ps1 -AsciiFileNames
```

该选项依据 `Attribute VB_Name` 生成 ASCII 文件名，模块内部的中文过程名、提示语和注释仍保持原文。`clsStringMap.cls` 必须作为类模块导入，不能改名后当作标准模块；`ThisDocument.cls` 仍是宿主文档类的导出记录，不作为普通模块导入。

1. 新建一份用于测试的 Word 启用宏的模板（`.dotm`）。
2. 打开 VBA 编辑器，选中该模板的工程，导入 `build/vbe-import/` 中的 `.bas` 文件、`clsStringMap.cls` 和 `frmPatentToolbox.frm`；配套的 `frmPatentToolbox.frx` 必须与 `.frm` 放在同一目录供 VBE 自动读取，无需单独导入。`ThisDocument.cls` 是文档类的导出记录，当前不含业务代码，无需作为普通类模块导入。
3. 执行“调试 → 编译 VBAProject”，保存模板。
4. 加载模板，在 Word 的宏列表中运行 `专利文档工具箱`，通过面板选择功能。
5. 在文档副本中验证六项功能后，再用于日常文档。

更新过旧版源码、且绑定了旧入口 `专利撰写工具箱` 的快捷键或工具栏按钮，需要重新绑定到 `专利文档工具箱`。`dist/PatentTools.dotm` 是历史二进制模板，本次源码兼容层和保护规则的变更不会自动写入该文件；导入源码并编译后才能得到包含本次修正的模板。

编码转换脚本只准备导入文件，不会自动生成或更新 `dist/PatentTools.dotm`。当前仓库也未提供覆盖各 Word 版本的兼容性测试结果。

## Windows 新版构建与安装

下载[Windows 构建包](dist/PatentTools-build-kit.zip)，完整解压到目标 Windows 电脑，双击最外层的 `安装专利文档工具箱.vbs`。也可以在 GitHub 仓库页面点击 **Code → Download ZIP** 取得完整源码，再双击同一文件。构建包包含当前源码和脚本，不含已编译的新版 `.dotm`。入口会打开命令窗口，调用 Windows 自带的 VBScript、Word COM、ADO 和 `certutil`；整个流程不依赖 PowerShell。它会检查系统代码页 936，核对 UTF-8 源码解码及 GBK 回读，将导入副本写入 `build/runs/`，在新建的 `.dotm` 中导入当前源码，并检查模块名称、类型及代码是否存在。它不会修改 `Normal.dotm` 或 Word 宏安全设置。运行前需按上文路径手动启用“信任对 VBA 项目对象模型的访问”并关闭 Word；若该设置被组织策略禁用，构建不能继续。

导入后，脚本选中候选工程 `PatentToolsToolbox`，要求构建者在 Word VBA 编辑器中确认“调试 → 编译 PatentToolsToolbox”，并按 [`tests/windows-smoke.md`](tests/windows-smoke.md) 用人工构造的测试文档检查面板及六项功能。确认后，脚本才会在 `build/runs/<编号>/package/` 中生成安装目录；从根目录入口启动时，接着会自动在本机运行安装程序。`BUILD_INFO.txt` 记录源码文件（含窗体 `.frx`）和模板的 SHA-256、工程名、Word 版本及构建时间。尚未经过实际 Windows Word 构建与测试前，不应将脚本输出称为已验证发布版。

使用者打开经验证的安装包目录，双击其中的 `install-package.cmd`。安装程序不依赖 PowerShell；先根据 `PatentTools.sha256` 验证模板，要求关闭 Word，再从 Word 读取实际 Startup 路径；如已有同名模板，会备份到用户本地应用数据目录，然后安装新版。安装后启动 Word，在“视图 → 宏 → 查看宏”中确认 `专利文档工具箱`，先用文档副本试运行。脚本不修改全局宏安全策略；Windows 7 或组织策略可能仍要求使用者在 Word 中确认宏运行。

校验文件支持 Windows 的 CRLF、LF 或无末尾换行；模板哈希不匹配时在启动 Word 和替换模板前退出。相关复现见[安装校验文件换行问题](docs/bugs/installer-hash-line-ending.md)。

安装器在独立脚本进程中读取 Word Startup 路径，释放 Word 自动化引用后最多等待 30 秒；仍检测到 Word 进程时会退出并保留原模板。相关复现见[Word 退出等待问题](docs/bugs/installer-word-lifetime.md)。

### 维护构建包

开发者修改源码、脚本或文档后，用 `python scripts/package_build_kit.py` 重建源码 ZIP，再运行 `python -m unittest discover -s tests -p test_*.py` 核对源码、包内文件和 Windows 校验文件拒绝路径。Python 只用于仓库维护；Windows 用户的构建和安装流程使用 VBS/CMD。

`.gitattributes` 固定 VBA/VBS/CMD 为 CRLF、文档和 Python 为 LF，保证重新克隆后仍能逐字节核对构建包和来源哈希。

## 源码结构

| 路径 | 内容 |
| --- | --- |
| [`src/`](src/) | 六项功能的 VBA 源码、兼容层、`clsStringMap` 类、工具面板源码 `frmPatentToolbox.frm` 与配套资源 `frmPatentToolbox.frx`，以及统一入口 |
| [`安装专利文档工具箱.vbs`](安装专利文档工具箱.vbs) | Windows 用户双击的构建及本机安装入口 |
| [`scripts/prepare_vbe_import.ps1`](scripts/prepare_vbe_import.ps1) | 准备中文 Windows VBA 编辑器使用的导入副本 |
| [`scripts/build-package-windows.cmd`](scripts/build-package-windows.cmd) 与 [`scripts/build-package-windows.vbs`](scripts/build-package-windows.vbs) | 在 Windows Word 中从当前源码构建新版安装包，需人工编译和功能检查 |
| [`scripts/install-package.cmd`](scripts/install-package.cmd) 与 [`scripts/install-package.vbs`](scripts/install-package.vbs) | 随验证后的安装包分发，核对哈希并安装到 Word Startup |
| [`dist/PatentTools-build-kit.zip`](dist/PatentTools-build-kit.zip) | 当前源码的 Windows 构建包；尚需目标 Word 编译与功能验证 |
| [`dist/PatentTools-Windows-preview-2026-10-03.zip`](dist/PatentTools-Windows-preview-2026-10-03.zip) | 本次预编译测试包，包含新版模板与安装器；Windows 7 + Word 2010 待验证 |
| [`scripts/package_build_kit.py`](scripts/package_build_kit.py) | 开发者用 Python 标准库重建源码包，配套测试核对包内文件与当前源码一致 |
| [`docs/windows-validation-2026-10-03.md`](docs/windows-validation-2026-10-03.md) | 环境、六项功能、构建/安装结果、哈希和原始错误记录 |
| [`dist/PatentTools.dotm`](dist/PatentTools.dotm) | 尚未集成工具面板的现有模板 |
| [`metadata/source-manifest.md`](metadata/source-manifest.md) | 原始模板校验值及模块来源记录 |

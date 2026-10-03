# Windows Word 构建与安装验收记录（2026-10-03）

## 结论与范围

源码的六项功能在人工编造的文档中通过实际面板按钮检查。最终候选重新编译并保存，模块代码与已测源码一致；新版模板已安装到 Startup，旧版备份校验通过，重复安装返回 `Already installed`，没有重复备份或改写模板。

安装后重开 Word 的唯一宏入口已确认。重开后的选区清理经使用者实际点击面板按钮，再由 Word 对象模型核对，文字、选区外格式、修订和应用状态均通过；测试文档保存、关闭、重开后结果保持。

实测环境是 Windows 10 + Word 2024。Windows 7 + 桌面版 Word 2010 无可用机器，按用户要求交由同事测试；本报告不认定该组合通过。没有使用真实专利文件、客户资料或 PowerShell，没有修改宏安全设置、Normal/CAD 模块。

## 环境与来源

| 项目 | 实际值 |
| --- | --- |
| Windows | Windows 10 Pro 22H2，19045.7417 |
| 系统语言 / ANSI 代码页 | zh-CN / 936（GBK） |
| Word 产品 | Microsoft Office Professional Plus 2024 Retail（ProPlus2024Retail） |
| Word 准确版本 / 位数 | WINWORD.EXE `16.0.20430.20092` / 64 位；COM `Version=16.0` |
| VBA 项目访问设置 | 本来已启用 `AccessVBOM=1`；本次未修改 |
| GitHub 下载基线提交 | `027d8817e19c088440ea2c3b03147c5baaa4ad01` |
| 最后一次源码及安装器修复提交 | `9c42b749bb7863dbee1d218a52a9dbf5c105d8ae`；发布提交另包含同步的文档、测试和分发文件 |
| 原下载构建包 SHA-256 | `007c3b4ea12bc963f18f07e0ae6452e926b7516fd9eaaaedaed7177b9a14b6d5` |
| 最终 Word 构建时的源码包 SHA-256 | `0185fd1d6f8f570f5f6a9cc34b6f12d733c42a0d8e1bf30afb99cd09aae8f7cc` |
| 最终新版模板 SHA-256 | `5dbfb7d8954b2964b2b3b7ae460746bb250690543a8801c200d144b5be4d34b7` |
| 安装前旧模板 SHA-256 | `9ff8f22cdb86e3835da1a51ad4fcf47e5f77dac630826a8c388d0e662b2e2282` |

最终分发 ZIP 的校验值见 [`dist/SHA256SUMS-2026-10-03.txt`](../dist/SHA256SUMS-2026-10-03.txt)。Word 构建后又同步 README、验收文档和安装器修复，重新打包的源码 ZIP 哈希会变化；VBA 源码与窗体资源没有再改。

构建包完整解压，最外层有 `安装专利文档工具箱.vbs`；确认 `.frm`、`.frx`、类模块、所有业务模块和构建/安装脚本齐全。根目录 VBS 曾实际启动构建命令窗口；最终复测以同一入口调用的 `cscript.exe //nologo scripts\build-package-windows.vbs --install` 在完整解压目录执行。包内没有把原始 `dist/PatentTools.dotm` 当作新版。该基线文件保持原字节。

## 编译、源码和引用

- GBK 临时导入副本经 UTF-8 解码和 GBK 回读核对；Git 源码仍为 UTF-8。
- 最终候选工程为 `PatentToolsToolbox`；VBE 实际执行编译，随后“编译 PatentToolsToolbox”显示 disabled，保存无错误。
- 11 个导入组件的代码与 `src/` 一致（排除 VBE 自动改写标识符大小写和导出头）；没有额外测试模块或 CAD 模块。窗体 `.frx` SHA-256 为 `4d8b15870acddf9ee48b2f7fea0bf649e934fd3c843abd1d81cf77a615cc9523`。
- VBA、Word、stdole、Office、MSForms 五项引用的 `IsBroken` 均为 False。
- 最终模板正文为空；发布安装包中有 `BUILD_INFO.txt`，逐个记录源码及 `.frx` 的哈希。
- 六项完整面板测试来自本次修复后的同源候选；最终重新构建时再次编译、比较源码。没有把旧模板的功能结果计为新版结果。

## 按 `tests/windows-smoke.md` 检查

| 步骤 | 预期 | 实际结果与错误 | 结果 |
| --- | --- | --- | --- |
| 1 编译、宏列表、面板 | 编译无错；本项目只公开一个入口；六按钮、中文标题和文档/选区信息正确 | 同源候选的实际面板检查通过。最终候选编译 disabled，候选过滤只显示 `专利文档工具箱`。安装后 `PatentTools.dotm（共用模板）` 过滤也只显示此入口。最终面板文字读取恢复，六按钮、中文标题、文档1和6字符选区可读；使用者确认面板显示并点击选区按钮，无报错 | 通过；最终点击由使用者执行 |
| 2 权利要求标号 | 两处壳体、两处支架全部加括号标号；说明和选区外不变；重复运行不再添加或误报 | 四处得到 `壳体（1）` / `支架（2）`，产生 4 条修订；第二次文字、修订数不变，无既有修订误报。实际按钮运行，无宏报错 | 通过 |
| 3 具体实施方式标号 | 四处名称加纯数字；选区外不变；重复运行稳定 | `壳体1与支架2连接，壳体1支撑支架2。`，4 条修订；再次运行文字和修订数不变，无误报。实际按钮运行，无宏报错 | 通过 |
| 4 权利要求转发明内容 | 只转换所选权利要求为“本发明提供…” | 在合成副本接受本次修订后：`前文。\r本发明提供一种装置，包括壳体。\r后文。`；选区外保留。实际按钮运行，无宏报错 | 通过 |
| 5 页眉双模式同步 | 两节独立页眉，克隆模式只同步第二节第一行；其余行和节保留 | 选择“否”，提示 `处理完成！共更新 1 处页眉。`；首页无新增修订；第二节 3 条修订。合成副本接受后两节首行 `TEST-001`，`保留1`/`保留2` 和正文不变，仍为两节 | 通过 |
| 6 选区格式清理 | 仅 `**测试**` 变为 `测试` | 同源候选实际按钮：`前文 测试 后文`，0 条修订，前后文保留。候选关闭重开后又通过一次实际按钮检查 | 通过 |
| 7 全文格式清理 | Markdown 清除、楷体/Times New Roman；保存重开仍可用 | `标题\r普通正文。`，字体符合说明；合成 `.docx` 保存、关闭、重开后文字和字体保持。实际按钮运行，无宏报错 | 通过 |
| 8 模板/Word 重开 | 重开后入口和至少一项功能仍可运行 | 正式安装后新 Word 进程确认 Startup 自动加载、唯一入口。使用者点击“一键改格式：选区（兼容修订）”后，严格得到 `前文 测试 后文`，0条修订，TrackRevisions=False、ScreenUpdating=True；仅“测试”为楷体/Times New Roman，前后文仍为宋体/Arial。测试文档保存关闭重开后文字和字体保持。另一台干净 Windows 未实测 | 本机通过；异机待同事复测 |

只有人工编造的文档副本曾接受本次修订以比较最终文字。没有接受、拒绝或覆盖客户文档的修订。六项标准样例不等于已覆盖复杂域、公式、内容控件、所有奇偶/首页页眉组合或真实业务样例。

## 构建、安装、备份与重复安装

1. 根目录 VBS 的启动路径、完整包解压和源码导入已验证；最终候选位于 `build/build-kit-final-20261003/build/runs/rad29968.tmp/PatentTools-Candidate.dotm`。
2. 经已测源码、最终编译和引用核对后，按用户后来解除限制的授权输入完成词。构建器保存候选、关闭并重开核对组件，生成 `package/PatentTools.dotm`、SHA-256、安装脚本和 BUILD_INFO。
3. 原安装器先后暴露校验文件换行和 Word COM 生命周期问题，均在正式替换前失败。两项已修复；只更新安装目录的安装器，VBA 模板没有改。安装器与当前 `scripts/` 逐字节一致，最终独立运行安装成功（退出码 0）。这不是未经修复的 `--install` 运行直接成功。
4. Word 实际 Startup 为 `%APPDATA%\Microsoft\Word\STARTUP`。新版 `PatentTools.dotm` 为 176,814 字节，安装包和 Startup 的哈希均为上表新版值。
5. 安装时没有 Word 进程；旧版备份到 `%LOCALAPPDATA%\PatentTools-VBA\backups\PatentTools-radEEDBC.tmp.dotm`，66,489 字节，哈希与安装前旧文件完全一致。
6. 第二次运行同一安装器，退出码 0，原文：`Already installed: c:\users\wjm\appdata\roaming\microsoft\word\startup\PatentTools.dotm`。模板哈希、大小、备份列表都没有变化，仍只有一次旧版备份。
7. 新 Word 启动曾自动恢复旧测试候选，核对其路径在本任务 `build/` 后关闭，不保存。新建合成文档附加的是 Normal.dotm，`AddIns` 中 Startup 的 `PatentTools.dotm` 为 Installed=True，未附加候选模板进行正式安装复验。
8. 正式安装后的选区工具及保存重开检查通过，关闭本任务的合成文档和 Word 后，再核对 Startup 和备份：字节数及 SHA-256 与安装时相同，未因功能运行改写模板。
9. 将预发布 ZIP 解压到另一个本地目录，再运行包内安装器，退出码0，仍为 `Already installed`，stderr为空；Startup及备份哈希均未改变。这是同一台机器换解压目录的重复安装，未当作另一台干净机器测试。

## 错误原文、处理和人工位置

| 错误/限制 | 处理与结果 |
| --- | --- |
| `CScript 错误: Windows 脚本宿主执行失败。 (内存资源不足，无法完成此操作。 )` | 初次根目录启动偶发，后续多次启动成功，没有认定为宏错误 |
| `编译错误: 属性的使用无效`（Application.StatusBar） | 移除两个格式模块对 Word 不支持的该属性使用，最终编译通过 |
| `ERROR: PatentTools.sha256 is invalid.` | 补最小样例：CRLF/LF 原来失败、无换行通过；移除换行后，三个子用例都进入正确的模板哈希不匹配拒绝分支；正式安装随后通过 |
| `ERROR: Word stayed open after locating Startup; close it and retry.` | 两次复现，WSH 退出后 Word 才消失；改为独立宿主读取 Startup 并释放 COM，等待进程结束，安装和重复安装均通过 |
| `ERROR: Close Word before building.` | 一次关闭 Word 后立即重启构建触发，进程实际结束后重试成功；保护分支保留 |
| `ERROR: Build was not confirmed. No installable package was created.` | 早期候选选择不明确时主动取消，没有在失败阶段继续打包 |
| `coordinate input geometry is unavailable` / `FrameArrived timed out: timed out waiting on channel` / `window capture timed out: timed out waiting on channel` | Computer Use 点击/截图失败；停止操作链，交接诊断，改用已观察菜单的键盘编译；最终编译通过 |
| `accessibility:null` | 打开最终面板后暂时不能读状态；后来文字读取恢复，六按钮和上下文可读。Raise仍报坐标几何不可用，停止输入，最后由使用者点击选区按钮，随后核对实际结果通过 |
| 首次现场点击后观察到 `前文测试 后文`，缺少一个选区外空格 | 使用者说明无意间改动了选区，该次输入范围无法确认，不作通过或代码缺陷结论。重置原文并核对Start=3、End=9、Selection.Text=`**测试**`；使用者确认未动正文或选区后再次点击，严格得到 `前文 测试 后文`，字体和状态均通过。此次没有因此猜改业务代码 |
| `无法运行指定的宏`（内部 Option Private Module，HRESULT -2147352573） | 诊断时直接调用隐藏内部过程被拒绝，未把它作为验收入口或通过证据；正式入口仍为工具面板 |
| 指纹变量/函数冲突、UTF-8 字节读取、无有效窗体资源的早期错误 | 已修复并复测导入；早期完整错误文本未留存，未补写虚构原文 |

使用者仍需手工保存并关闭自己的 Word 文档；若 VBA 项目访问未启用，构建需要由使用者按组织策略开启。源码构建仍要求实际编译和六项功能验收后输入完成词。此次编译由 Computer Use 执行；最终重开后的选区按钮由使用者现场点击，随后用 Word 对象模型核对结果，未把接口调用成功当成功能通过。验收清单已写明面板按钮完整名称和六字符选区。Windows 7 + Word 2010 的目标环境验收由同事完成。

## 分发与同事复测

- `python -m unittest discover -s tests -p test_*.py`：13项检查通过。覆盖源码保护规则、安装哈希文件CRLF/LF拒绝路径、构建包逐文件一致性，以及发布模板、安装器、来源信息、空白正文和校验清单的一致性；这些检查不代替 Word 功能测试。
- 原 `dist/PatentTools.dotm` 保留作为回退基线。
- 新版为 `dist/PatentTools-2026-10-03-preview.dotm`；配套预发布安装 ZIP 包含模板、校验值、安装器、构建来源和本报告。
- Windows 7 + Word 2010 应记录准确版本、位数、语言/代码页、缺失引用和原始报错，按 `tests/windows-smoke.md` 全部复测。需要在目标 Word 重新编译时使用源码构建包。
- 提交不包含 AGENTS.md、临时导入副本、Word 调试模块、真实文件或客户资料。自动化源码/包检查不能替代目标 Word 的功能测试。

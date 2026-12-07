# 专利文档工具箱

把撰写专利申请文件时反复要做的机械操作做成 Word 里的工具。需要哪项，点一下就能批量处理。

## Windows 安装

[**下载 Windows 预发布安装包 ZIP**](https://raw.githubusercontent.com/Wujiamu/PatentTools-VBA/main/dist/PatentTools-Windows-preview-2026-10-03.zip) · 2026-10-03 版

已验证环境包括 Windows 7 + Word 2010，以及 Windows 10 22H2 + Word 2024（64 位）。

1. 完整解压安装包。保存正在编辑的文档并退出 Word。
2. 双击解压目录中的 `install-package.cmd`，等待安装完成。
3. 重新打开 Word 和待处理的文档副本，进入 **视图 → 宏 → 查看宏**，运行 **专利文档工具箱**。需要处理指定段落时，先选中文字，再点击面板上的对应按钮。

<details>
<summary>宏安全提示、安装位置与卸载</summary>

包内模板未签名，Word 可能提示来自互联网的宏已被阻止。确认下载来源、核对校验值且所在组织允许后，退出 Word，右键单击已安装的 `PatentTools.dotm`，在「属性 → 常规」中勾选「取消阻止」，再重开 Word。单位策略阻止运行时，请由管理员处理。[安装包校验值](https://github.com/Wujiamu/PatentTools-VBA/blob/main/dist/SHA256SUMS-2026-10-03.txt) · [微软关于宏拦截的说明](https://learn.microsoft.com/zh-cn/microsoft-365-apps/security/internet-macros-blocked#从文件中删除-web-标记)

安装程序会显示模板在本机 Word 启动文件夹中的位置。替换旧模板时，备份保存在 `%LOCALAPPDATA%\PatentTools-VBA\backups`。卸载时退出 Word，从启动文件夹移走 `PatentTools.dotm` 即可。卸载只涉及这个模板文件。

</details>

## 面板能做什么

| 你要做的事 | 工具怎么处理 |
| --- | --- |
| 给权利要求补标记 | 按本篇文档的附图标记说明，把选区里的「壳体」补成「壳体（1）」。 |
| 给具体实施方式补标记 | 使用同一份标记说明，把选区里的「壳体」补成「壳体1」。 |
| 把权利要求整理成发明内容 | 将权利要求复制到「发明内容」后选中，按规则整理编号、引用和固定用语，生成「本发明提供……」「在一些实施例中……」等表述。转换后核对引用关系和技术含义。 |
| 同步页眉案号 | 从已保存的文件名提取案号，或沿用首页页眉第一行，把案号同步到各节页眉的第一行。 |
| 清理全文格式 | 清理正文中的 Markdown 标记、部分不可见字符和标点，统一中英文字体。 |
| 清理选区格式 | 对选中的文字做局部清理。 |

<details>
<summary>文档有修订时怎么处理</summary>

全文格式清理遇到已有修订会停止。选区清理可在修订开启时运行，部分改动可能不显示为修订。补标记、权利要求转换和页眉同步会跳过涉及既有修订的位置。两项格式工具默认把中文设为楷体，西文设为 Times New Roman。

</details>

## 用一段虚构文字试试

在空白 Word 文档中输入下面两段，只选中第二段，打开面板，点击 **具体实施方式标号**。

```text
附图标记说明如下：1 壳体；2 支架。
壳体与支架连接。
```

处理后，第二段应显示为「壳体1与支架2连接。」完整试用步骤随安装包提供，也可以直接查看[六项功能的试用清单](https://github.com/Wujiamu/PatentTools-VBA/blob/main/tests/windows-smoke.md)。

<details>
<summary>源码安装与旧版模板</summary>

已用预发布安装包的读者可跳过源码构建。需要在目标电脑重建模板时，可下载[Windows 源码构建包](https://raw.githubusercontent.com/Wujiamu/PatentTools-VBA/main/dist/PatentTools-build-kit.zip)。

- [2026-10-03 的 Windows 10 + Word 2024 验收记录](https://github.com/Wujiamu/PatentTools-VBA/blob/main/docs/windows-validation-2026-10-03.md)
- [Windows 源码构建与安装步骤](https://github.com/Wujiamu/PatentTools-VBA/blob/dec53dc8877b089b7271d6237a849c290383a923/README.md#windows-新版构建与安装)
- [手工导入说明](https://github.com/Wujiamu/PatentTools-VBA/blob/dec53dc8877b089b7271d6237a849c290383a923/README.md#从源码手工导入可选) · [旧版独立宏模板](https://github.com/Wujiamu/PatentTools-VBA/blob/main/dist/PatentTools.dotm)

</details>

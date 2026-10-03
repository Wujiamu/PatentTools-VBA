# 安装器拒绝构建器生成的校验文件

## 最小复现和原始错误

构建器写出的 `PatentTools.sha256` 是 64 位十六进制哈希加 CRLF。安装器原先只用 VBScript `Trim`，末尾换行仍在字符串中，导致正则校验失败：

```text
ERROR: PatentTools.sha256 is invalid.
ERROR: The package was built, but installation failed. Keep the package folder shown above for diagnosis.
```

安装失败发生在启动 Word 和修改 Startup 之前，旧模板保持原哈希。

## 修复与回归

读取校验文件时移除 CR、LF，再去掉外围空格并校验 64 位十六进制字符串；后续仍比较模板的实际 SHA-256。

`tests/test_installer_hash_file.py` 用人工编造的无效模板和错误的 64 位哈希分别覆盖 CRLF、LF、无换行。修复前 CRLF、LF 两个子用例复现上述错误；修复后全部进入正确的哈希不匹配分支：

```text
ERROR: Template SHA-256 does not match. Nothing was installed.
```

这些负向用例在操作 Word 或 Startup 前结束。完整模板的安装、备份和重复安装结果另见本次 Windows 验收报告。

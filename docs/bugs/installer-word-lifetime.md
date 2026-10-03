# 读取 Startup 后 Word 进程未及时结束

Windows 10 Pro 22H2 / Word 16.0.20430.20092 64 位，关闭全部 Word 后运行安装器，两次得到：

```text
ERROR: Word stayed open after locating Startup; close it and retry.
```

两次错误之后，脚本退出，再检查 `WINWORD.EXE` 都已经消失。旧模板仍保持原哈希。原流程在安装器本进程创建 Word、调用 Quit 并清空变量，再等 5 秒，无法确保脚本宿主已经释放全部自动化引用。

修复为安装器以 `--startup-path` 参数启动自身的独立脚本进程，只读取 Startup 路径、退出 Word 并结束宿主。主进程读取结果，等独立宿主结束，再最多等 30 秒确认所有 Word 进程已退出。未关闭时保留原模板，不强制结束进程。

如果读取路径时出现另一个文档，会停止并保留该文档，要求使用者关闭 Word 后重试。最终安装和重复安装的实测结果见 Windows 验收报告。

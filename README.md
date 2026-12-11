# StartFuckingWork

一键启动微信、Teams 和飞书，微信连续启动两次以便多开。

```powershell
.\StartFuckingWork.ps1
```

自动查找常见安装路径，运行时无状态输出。软件安装在其他目录时，修改脚本中的路径列表。

如需隐藏 PowerShell 窗口，在脚本所在目录运行：

```powershell
powershell.exe -NoProfile -WindowStyle Hidden -File .\StartFuckingWork.ps1
```

[MIT License](LICENSE)

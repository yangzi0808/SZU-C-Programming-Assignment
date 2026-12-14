# 用脚本操作 Dev-C++

这份文档说明为什么这套工具要专门处理 Dev-C++，以及它实际怎么控制这个老程序。

## 遇到的问题

Dev-C++ 5.11 不是新式应用。它使用的是较早的 Delphi/VCL 窗口结构。

一开始尝试普通的界面自动化时，会遇到两个问题：

1. 有时能找到 Dev-C++ 进程，却找不到真正用来写代码的编辑框。
2. 有时界面自动化调用会卡住，没有办法继续保存或运行。

这不是命令没写对，而是 Dev-C++ 本身对新式界面接口支持得不完整。

## 最后采用的办法

这里没有继续依赖新式 UI Automation，而是使用 `pywinauto` 的旧式 Windows 窗口接口：

```python
Application(backend="win32")
```

它能直接找到：

| 内容 | 类名或控件 |
| --- | --- |
| Dev-C++ 主窗口 | `TMainForm` |
| 代码编辑器 | `TSynEdit` |
| 保存对话框 | `#32770` |
| 文件名输入框 | 控件 ID `1148` |
| 保存按钮 | 控件 ID `1` |

找到这些内容以后，就可以完成新建、粘贴、保存和运行。

## 常用操作对应什么

| 要做的事 | 实际动作 |
| --- | --- |
| 新建文件 | 发送 `Ctrl+N` |
| 写入代码 | 把文本放进剪贴板，再粘贴到 `TSynEdit` |
| 保存 | 发送 `Ctrl+S` |
| 第一次另存为 | 在保存对话框里填写完整路径 |
| 编译并运行 | 从编辑器发送 `F11` |
| 确认运行成功 | 检查窗口标题里的 `[Executing]` 或新生成的 `.exe` |

## 为什么优先从编辑器按 F11

如果焦点落在菜单、文件树或其他控件上，F11 不一定会按预期触发。

更稳定的做法是先把焦点放回代码编辑区，再从编辑器发送 F11。

## 需要输入数据的程序

编译运行以后，Dev-C++ 通常会打开 Windows Terminal 运行程序。

输入多个数字时，不要把普通空格直接塞进按键字符串。使用明确写法更可靠：

```text
12{SPACE}89{SPACE}45{ENTER}
```

这样程序收到的才是可预期的一次输入。

## 截图为什么要单独处理

只截 Dev-C++ 主窗口不够，因为运行结果在另一个终端窗口里。

只截终端也不够，因为看不到完整源码。

截图脚本现在不再把终端硬压在源码上，而是分别拍下两个真实窗口，再把源码放在上面、终端放在下面，组成一张图。

具体做法是：

1. 暂时隐藏终端，把 Dev-C++ 源码拍完整。
2. 源码较长时，用 `Ctrl+鼠标滚轮` 临时缩小编辑器字号，并检查识别到的源码行是否齐全。
3. 截完以后按相反方向恢复字号，即使中间失败也会在 `finally` 中恢复。
4. 把终端窗口完整放到屏幕内再截图，检查最后一行没有贴住底边。
5. 如果源码或终端仍超出可读范围，脚本返回 `ok: false`，不会悄悄交出一张缺行的图。

## 安装依赖

```powershell
python -m pip install pywinauto pywin32 psutil Pillow numpy
```

## 设置 Dev-C++ 路径

默认会找：

```text
C:\Program Files\Dev-Cpp\devcpp.exe
```

如果安装位置不同：

```powershell
setx DEVCPP_EXE "C:\你的路径\Dev-Cpp\devcpp.exe"
```

设置后重新打开终端。

## 检查状态

```powershell
python skills\devcpp-control\scripts\devcpp_control.py status
```

正常情况下会返回：

- 进程号
- 主窗口句柄
- 当前窗口标题
- 可见编辑器数量

如果出现多个 Dev-C++ 主窗口，脚本会报错并停止。不要盲选其中一个，先关闭多余窗口。

## 打开源码

```powershell
python skills\devcpp-control\scripts\devcpp_control.py open --path "C:\path\program.c"
```

## 写入源码

新文件：

```powershell
python skills\devcpp-control\scripts\devcpp_control.py write --path "C:\path\program.c" --text-file "C:\path\source.txt"
```

替换旧文件：

```powershell
python skills\devcpp-control\scripts\devcpp_control.py write --path "C:\path\program.c" --text-file "C:\path\source.txt" --overwrite
```

替换前应先读取旧文件并确认用户确实要覆盖。

## 编译运行

```powershell
python skills\devcpp-control\scripts\devcpp_control.py compile-run --path "C:\path\program.c"
```

成功时至少满足一项：

- 窗口标题出现 `[Executing]`
- 对应的 `.exe` 已生成

如果有编译错误，应查看 Dev-C++ 底部输出，而不是反复按 F11。

## 已验证的情况

- Dev-C++ 5.11
- TDM-GCC 4.9.2 64-bit Release
- 新建源码并保存
- 向编辑器粘贴代码
- F11 编译运行
- 多数字键盘输入
- 生成 `.exe`
- 获取正常退出信息

## 注意事项

- 不要在有未保存代码时强制关闭 Dev-C++。
- 不要在程序还没运行完时关闭终端。
- 不要同时开多个 Dev-C++ 主窗口。
- 不要用脚本无提示覆盖别人的源码。
- 界面自动化需要未锁屏的 Windows 桌面。

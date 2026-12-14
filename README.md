# SZU C Programming Assignment

这是一套给 Windows 用的 C 作业工具。

它做的事情很直接：把“去课程网站看题、在教材 PDF 里找题、在 Dev-C++ 里写代码和运行、截一张完整图、最后汇总成 Word”这条重复流程整理成固定步骤，并配了几个可以重复使用的脚本。

它**不会自动交作业**。程序写完、Word 做完以后，仍然需要你自己检查并提交。

## 它具体能帮什么

- 读取课程作业说明，分清哪些题是网站上直接给的，哪些题要去教材 PDF 里找。
- 操作 Dev-C++ 新建源码、填入代码、保存、按 F11 编译运行。
- 需要键盘输入的程序，可以自动输入测试数据。
- 把 Dev-C++ 源码和运行结果放进同一张截图，避免只截到一半。
- 把多道题按“题号、源码、截图、必要的分析”汇总成一个 Word。
- 检查源码里有没有注释、可执行文件有没有生成、Word 里的图片数量对不对。

## 仓库里有什么

```text
SZU-C-Programming-Assignment/
|-- README.md
|-- requirements.txt
|-- docs/
|   `-- devcpp-automation.md
|-- examples/
|   |-- hello.c
|   |-- manifest.example.json
|   `-- README.md
`-- skills/
    |-- szu-c-homework/
    `-- devcpp-control/
```

`examples` 目录有不带个人信息的示例源码和 Word 清单，可以先照着改。

### `szu-c-homework`

负责整个作业流程：

- 看作业说明
- 找教材题目
- 生成 Word 和检查结果

### `devcpp-control`

负责操作 Dev-C++ 本身：

- 找到 Dev-C++ 窗口
- 新建或打开源码
- 写入并保存代码
- 编译和运行

## 适合什么环境

这套工具是在下面这些环境中实际跑通的：

- Windows
- Dev-C++ 5.11
- TDM-GCC 4.9.2 64-bit Release
- Microsoft Word
- Python 3

它使用的是 Windows 窗口自动化，所以电脑需要保持登录状态，桌面也不能锁屏。Linux、macOS 和网页版 Dev-C++ 不适用。

## 安装

### 1. 安装 Python 依赖

```powershell
python -m pip install -r requirements.txt
```

### 2. 设置 Dev-C++ 路径

如果 Dev-C++ 不在默认路径，就设置一个环境变量：

```powershell
setx DEVCPP_EXE "C:\你的路径\Dev-Cpp\devcpp.exe"
```

设置后重新打开终端，让新环境变量生效。

### 3. 安装 Codex skills

把仓库里的两个 skill 文件夹复制到：

```text
%USERPROFILE%\.codex\skills
```

复制后应得到：

```text
%USERPROFILE%\.codex\skills\szu-c-homework
%USERPROFILE%\.codex\skills\devcpp-control
```

### 4. 设置作业项目目录

作业项目可以放在任何位置。建议设置：

```powershell
setx SZU_C_HOMEWORK_ROOT "D:\你的C作业项目"
```

这个目录通常包含：

```text
C语言程序第5版.pdf
作业\code
作业\work
```

## 怎么触发

最直接的方法是在 Codex 里明确写：

```text
$szu-c-homework 完成第四次作业
```

只想单独操作 Dev-C++ 时：

```text
$devcpp-control 在 Dev-C++ 中运行这个 C 文件
```

`szu-c-homework` 默认是“只在明确叫它时才工作”。如果项目里的 `AGENTS.md` 已规定“本项目做 C 作业时使用该 skill”，也可以直接说：

```text
完成第四次作业
```

## 单独运行脚本

检查 Dev-C++ 是否已打开：

```powershell
python skills\devcpp-control\scripts\devcpp_control.py status
```

在 Dev-C++ 里打开源码：

```powershell
python skills\devcpp-control\scripts\devcpp_control.py open --path "C:\path\program.c"
```

编译运行并输入测试数据：

```powershell
python skills\szu-c-homework\scripts\run_devcpp.py --source "C:\path\program.c" --input "12{SPACE}5{ENTER}"
```

抓取源码加运行结果：

```powershell
python skills\szu-c-homework\scripts\capture_devcpp_screenshot.py capture --source "C:\path\program.c" --output "C:\path\shot.png"
```

关闭运行窗口：

```powershell
python skills\szu-c-homework\scripts\capture_devcpp_screenshot.py close-console
```

## 为什么不用普通的界面自动化

Dev-C++ 5.11 是较早的 32 位程序。常见的界面自动化接口有时找不到它的内部编辑器，或者会卡住。

这里改用 `pywinauto` 的 `win32` 后端，直接找旧式窗口和控件，实际测试更稳定。详细原因和踩坑记录见：

[docs/devcpp-automation.md](docs/devcpp-automation.md)

## 隐私和安全

这个公开仓库不包含：

- 姓名和学号
- 课程账号或密码
- LMS 登录信息
- 课程 PDF
- 个人作业源码、Word 或截图

脚本只操作本机文件和本机窗口。仓库不会自动提交 LMS 作业，也不会在后台上传文件。

## 局限

- 不同版本的 Dev-C++ 控件可能不同，需要重新检查窗口类名和控件 ID。
- Word 自动检查依赖本机 Microsoft Word；没有 Word 时只能生成文件，不能完整做 PDF 页面检查。
- 扫描版教材没有可复制文字，需要先把相关页面渲染成图片再人工核对。
- 截图会自动临时调整编辑器字号并恢复；如果可读字号下限内仍放不下，脚本会明确报错，需要重新检查截图布局。

## 使用建议

先拿一道简单题完整跑一遍，确认本机的 Dev-C++ 路径、编辑器控件和 Word 页面都正常，再批量处理整次作业。

如果脚本找错窗口，不要直接重复点击。先关闭多余窗口，再重新运行，避免把内容写进错误的文件。

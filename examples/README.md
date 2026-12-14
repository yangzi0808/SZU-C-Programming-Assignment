# 示例

这里放一些不含个人信息的例子，用来看懂工具的输入格式。

## 示例源码

`hello.c` 是一个最小程序，只输出一行文字。

```c
#include <stdio.h>

int main(void)
{
    printf("Hello from Dev-C++\n");
    return 0;
}
```

## 示例 manifest

`manifest.example.json` 是生成 Word 时使用的工作清单。

实际使用时，把下面这些占位内容换掉：

- `<YOUR_NAME>`：你的姓名
- `<YOUR_ID>`：你的学号
- `<PROJECT_ROOT>`：你的作业项目目录
- `<SCREENSHOT_PATH>`：Dev-C++ 源码加运行结果截图

每一项代表一个独立程序。只有题目原话明确要求“分析结果”“说明理由”或“比较”时，才设置 `analysis_required: true`，并同时填写题目原话和回答。题目没要求时保持 `false`，不要加 `analysis`。

`verification` 用来记录程序输入和应该出现的输出。没有输入时把 `stdin` 写成空字符串。

## 生成 Word

```powershell
python skills\szu-c-homework\scripts\build_homework_docx.py --manifest examples\manifest.example.json --output "C:\path\第一次作业.docx"
```

生成后会得到：

1. 顶部居中标题“C程序设计作业”
2. 下一行姓名和学号
3. 每道题的题号
4. 完整源码
5. 对应截图
6. 可选的题目分析

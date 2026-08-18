# dps2md

[English](README.md) | [简体中文](README.zh-CN.md)

一个轻量的 Python 库与命令行工具，用于将 **WPS 演示 `.dps`** 文件
（承载二进制 MS-PPT 风格记录树的 OLE2 复合文档）转换为结构化文本与
Markdown。同时作为回退，也支持传统 **PowerPoint 97-2003 `.ppt`** 文件。

`.dps` 是 WPS Office 的原生演示格式。与 `.pptx`（OOXML/zip，可用
`python-pptx` 读取）不同，`.dps` 文件是一个二进制 OLE2 容器，其
`PowerPoint Document` 流是一棵 PPT 记录树。

本库专门处理的关键特性：WPS Office **并不**把幻灯片文字存在标准的
`TextCharsAtom`（`0x0FBA`）里——那些原子只装着 `Office Theme` 之类的
模板 chrome。真正的文字存在一个 WPS 专有的文本原子（`0x0FA0`，
UTF-16LE）中，嵌在每张幻灯片的 OfficeArt 形状树深处。`dps2md` 遍历记录
树，按幻灯片收集这些原子，跳过母版的占位样板文本，并把结果渲染为
Markdown。

本项目在设计上镜像
[`wps2md`](https://github.com/listeng/wps2md)（处理 `.wps`/`.doc`
Word 二进制文件的姊妹库）。

## 安装

```bash
pip install dps2md
```

## 命令行

```bash
dps2md example.dps                  # 把 Markdown 输出到 stdout
dps2md example.dps > example.md
dps2md example.ppt                  # 也支持传统 .ppt
python -m dps2md example.dps        # 等价写法
```

## 库用法

```python
from dps2md import parse, to_markdown

doc = parse("example.dps")             # 路径（str 或 pathlib.Path）
# 也支持传入原始 bytes（例如来自上传、S3、zip 内成员等）
# doc = parse(open("example.dps", "rb").read())
print(doc.main_text)                   # 所有幻灯片文字的拼接
print(doc.num_pages)                   # 幻灯片张数
print(to_markdown(doc.slides))         # Markdown

for slide in doc.slides:
    print(slide.text_runs)             # list[str]，每个形状文字一项
    print(slide.text)                  # 各 run 以换行拼接
```

## API

- `parse(source) -> DpsDocument` —— 从路径（`str` 或
  `pathlib.Path`）或原始 `bytes` 解析 `.dps`/`.ppt` 文件。
- `DpsDocument` —— dataclass，含 `slides`、`main_text`、`encoding`、
  `num_pages`。
- `Slide` —— dataclass，含 `text_runs: list[str]`（按 z-order，每个形状
  文字一项；多段落形状会按 PPT 段落分隔符 `0x0D` 拆成多个 run）。
  `Slide.text` 将各 run 用换行拼接。
- `to_markdown(slides) -> str` —— 每张幻灯片渲染为一个 `## ` 小节
  （标题取首个 run，正文为其余 run）。
- `DpsParseError` —— 遇到不支持的扩展名、非 OLE2 输入、缺失
  `PowerPoint Document` 流或不可读流时抛出。

## 工作原理

1. 用 `olefile` 打开 OLE2 容器，读取 `PowerPoint Document` 流。
2. 遍历顶层 PPT 记录（8 字节头：`U16 verInstance | U16 recType |
   U32 recLen`；`recVer == 0x0F` 表示容器）。
3. 每张 **WPS 正文幻灯片** 是类型为 `0x03EE` 的顶层容器。对每个此类
   容器，递归下钻其 OfficeArt 形状树，收集每一个 `0x0FA0`（WPS，
   UTF-16LE）文本原子；为兼容 `.ppt`，也一并收集标准的
   `0x0FBA`/`0x0FA8` 原子。
4. 把每个文本原子按 `0x0D`（PPT 段落分隔符）拆成多个 run。
5. 母版幻灯片（`0x03F8`）及其 `Click to edit Master ...` 占位样板会被
   跳过。对 `.ppt`（没有 `0x03EE` 幻灯片）的情况，则改用 `0x03F8`
   记录，并识别、丢弃其中的母版。

## 局限

- 只恢复文字——图片、图表、表格、动画、版式/位置信息不提取。
- 幻灯片结构是扁平的（每张幻灯片一个 text run 列表）；run 到占位符
  （标题 vs 正文）的映射是启发式的（首个 run 作标题），不一定总与视觉
  版式吻合。
- 不支持加密/带密码的文件。

## 许可

MIT

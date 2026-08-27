**中文** | [English](README.md)

# docx-object-extractor

一个用 Python 批量提取 Word（.docx）文档中**图片**和**嵌入对象（OLE 附件）**的小工具，附带完整的原理分析与踩坑记录。

## 为什么需要它

Word 中以「插入 → 对象 → 由文件创建」方式嵌入的附件（`.py`、`.whl`、`.pdf` 等），**在 Word 里没有批量导出功能**——只能逐个双击打开再手动另存。本项目通过解析 docx 的底层结构（zip 包 + OLE 复合文件 + `Ole10Native` 流），用一个 100 行左右的纯 Python 脚本一次性提取全部对象。

## 目录结构

```text
.
├── README.md                          # English
├── README_zh.md                       # 中文
├── requirements.txt                   # 依赖清单（仅 olefile）
├── scripts/
│   └── extract_docx_objects.py        # 提取脚本（可直接运行）
└── docs/
    ├── extract-docx-embedded-objects.md      # 完整教程（中文）
    └── extract-docx-embedded-objects.en.md   # Full tutorial (English)
```

## 快速开始

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 运行（第二个参数为可选的输出目录，默认为 <文档名>_extracted）
python scripts/extract_docx_objects.py 你的文档.docx 输出目录
```

输出示例：

```text
提取图片 -> 输出目录\images
  [图片] image1.png (118461 字节)
提取嵌入对象 -> 输出目录\embeddings
  [嵌入附件] example.py (4647 字节) <- oleObject2
```

## 支持的嵌入形态

| 形态 | 处理方式 |
|------|----------|
| 图片 | 直接从 `word/media/` 提取 |
| 以「附件」插入的文件（`Ole10Native` 流） | 解析流结构，还原原始文件与文件名 |
| 以「对象」嵌入的 Office 文档（`Package` 流） | 保存为 `_package.bin` |
| 其他 OLE 对象（内嵌 Excel/Visio 等） | 原样保存 `.bin`（可直接用对应程序打开） |

## 原理速览

1. `.docx` 本质是 zip 包：图片在 `word/media/`，嵌入对象在 `word/embeddings/*.bin`；
2. `.bin` 是 OLE 复合文件（魔数 `D0 CF 11 E0 A1 B1 1A E1`），附件封装在 `\x01Ole10Native` 流中；
3. 该流的二进制格式（含实测修正）见 [教程文档](docs/extract-docx-embedded-objects.md)。

详细内容、完整代码与 6 个踩坑记录请阅读 **[docs/extract-docx-embedded-objects.md](docs/extract-docx-embedded-objects.md)**。

## ⚠️ 安全提示

从**不可信来源**的 Office 文档中提取嵌入对象后，不要直接运行提取出的可执行文件或脚本——OLE 附件是常见的恶意载荷投递方式。

## 环境要求

- Python 3.8+
- olefile（`pip install olefile`）

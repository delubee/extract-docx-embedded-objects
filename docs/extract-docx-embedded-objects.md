**中文** | [English](extract-docx-embedded-objects.en.md)

# Word 文档中的嵌入对象（附件）如何批量提取？——用 100 行 Python 解决 Word 做不到的事

> **摘要**：Word 文档中以"插入 → 对象 → 由文件创建"方式嵌入的附件（.py、.whl、.pdf 等），在 Word 里**没有批量导出功能**，只能逐个双击打开再另存。本文记录了完整的解决思路：利用 docx 本质是 zip 包 + OLE 复合文件（`Ole10Native` 流）的结构，用纯 Python 一次性提取所有图片与嵌入附件。附完整可运行代码、`Ole10Native` 流的实测二进制格式，以及一路上踩过的坑。

---

## 1. 背景：一个看似简单的需求

我拿到一份 `.docx` 技术文档，里面嵌入了 3 个对象：

- `quark_python-0.0.1-py3-none-any.whl`（Python 安装包）
- `python2quark.py`（示例代码）
- `quark_connector_python.py`（示例代码）

需求很简单：**把这 3 个文件提取出来**。

### 1.1 在 Word 里尝试过的方案（全部失败或不可接受）

| 方案 | 结果 |
|------|------|
| 双击对象 → 另存为 | 可行，但每个对象都要双击打开（需要本机装了对应程序）、再手动另存，对象多时纯体力活 |
| "另存为网页（.htm）" | 只会导出图片和 Package 封装的对象，`Ole10Native` 附件原样保留为 `.bin`，还是打不开 |
| 另存为 .docx 后改后缀为 .zip 解压 | 只能拿到 `oleObject1.bin` 这样的 OLE 复合文件，**附件被封装在里面**，还是拿不到 |
| 第三方"文档提取器"类小工具 | 大多收费，且对 OLE 附件支持参差不齐 |

结论：**Word 本身不提供"批量提取嵌入附件"的能力**。那就换思路——用代码拆解文件格式。

---

## 2. 原理：docx 文件的三层结构

### 2.1 第一层：docx 就是一个 zip

`.docx` 是 Office Open XML 格式，本质是一个 zip 压缩包。用任意解压工具（或 Python 的 `zipfile`）打开，典型结构如下：

```text
├── [Content_Types].xml
├── _rels/.rels
├── docProps/                    # 文档元信息
└── word/
    ├── document.xml             # 正文内容
    ├── _rels/document.xml.rels  # 关系表：正文里的对象引用 → 实际文件
    ├── media/                   # ★ 所有图片都在这里
    │   ├── image1.png
    │   └── image3.emf           # OLE 对象的预览图也是图片
    └── embeddings/              # ★ 所有嵌入对象都在这里
        ├── oleObject1.bin
        ├── oleObject2.bin
        └── oleObject3.bin
```

所以**图片**的提取毫无难度：把 `word/media/` 下的文件全部读出即可。

真正的硬骨头是 `word/embeddings/*.bin`。

### 2.2 第二层：.bin 是 OLE 复合文件

检查 `.bin` 文件头，前 8 个字节固定是：

```text
D0 CF 11 E0 A1 B1 1A E1
```

这是 **OLE2 复合文档**（Compound File Binary Format）的魔数——微软上世纪 90 年代设计的"文件中的文件系统"，内部有目录、有多个"流"（stream，相当于文件）。Python 有现成的库可以解析它：

```bash
pip install olefile
```

用 `olefile` 打开一个 `.bin`，可以看到内部流列表。以"由文件创建"方式插入的附件，其内容都在名为 **`\x01Ole10Native`** 的流中（`\x01` 是流名前缀的不可见字符）。

### 2.3 第三层：Ole10Native 流的内部格式

这是网上资料最少、也是本次踩坑最多的部分。`Ole10Native` 流没有严格的公开规范文档，不同资料给出的格式互有出入。**我对实际文件做了字节级分析**，实测格式如下：

```text
┌─────────────────────────────────────────────────────────────┐
│ 4 字节  总长度（小端）                                        │
│ 2 字节  标志                                                  │
│ N 字节  标签 = 原文件名（ANSI 编码，\0 结尾）                  │
│ N 字节  原始完整路径（ANSI 编码，\0 结尾）                     │
│ 4 字节  保留（本例为 \x00\x00\x03\x00）                       │
│ 4 字节  临时路径长度                                          │
│ N 字节  临时路径（Word 打开文档时释放附件用的临时目录）          │
│ 4 字节  ★ 真实数据长度（这才是附件的真实字节数）                │
│ N 字节  ★ 附件真实数据                                        │
│ 剩余    结尾元数据：若干 [4字节长度][UTF-16 字符串] 字段        │
└─────────────────────────────────────────────────────────────┘
```

关键点：

1. **附件的真实长度在"临时路径之后"**，而不是网上很多教程说的"前 4 字节之后"——按错误位置读取会把路径字符串混进附件数据；
2. **结尾还有一段元数据**（UTF-16 编码的临时路径、文件名、源路径），如果按错误的长度读取，这段垃圾会拼在附件尾部；
3. 字符串字段是 **ANSI（系统代码页）**，而结尾元数据是 **UTF-16**，两种编码混杂。

---

## 3. 解决方案：完整代码

思路串起来就是三步：`zipfile` 解包 → `olefile` 读流 → 按实测格式切出真实数据。

```python
# -*- coding: utf-8 -*-
"""
从 docx 文档中提取所有嵌入对象：图片、OLE 嵌入文件（附件）等。

用法：
    python scripts/extract_docx_objects.py <docx路径> [输出目录]

依赖：
    pip install olefile   # 用于解析 OLE 复合文件（嵌入对象）
"""
import io
import os
import re
import sys
import zipfile

try:
    import olefile
except ImportError:
    olefile = None


def safe_filename(name: str) -> str:
    """清理文件名中的非法字符"""
    return re.sub(r'[\\/:*?"<>|]', '_', name).strip() or 'unnamed'


def extract_images(zf: zipfile.ZipFile, out_dir: str) -> None:
    """提取 word/media/ 下的所有图片"""
    img_dir = os.path.join(out_dir, 'images')
    count = 0
    for entry in zf.infolist():
        if entry.filename.startswith('word/media/'):
            os.makedirs(img_dir, exist_ok=True)
            fname = os.path.basename(entry.filename)
            with open(os.path.join(img_dir, fname), 'wb') as f:
                f.write(zf.read(entry.filename))
            print(f'  [图片] {fname} ({entry.file_size} 字节)')
            count += 1
    if count == 0:
        print('  （未发现图片）')


def extract_ole_native(ole_bin: bytes, base_name: str, out_dir: str) -> None:
    """解析 OLE 复合文件，提取其中嵌入的原始文件（Ole10Native 封装的附件）"""
    ole = olefile.OleFileIO(io.BytesIO(ole_bin))
    extracted = False

    # 情况1：以"附件"形式插入的文件 -> Ole10Native 流
    if ole.exists('\x01Ole10Native'):
        stream = ole.openstream('\x01Ole10Native').read()
        # 实测格式: 4字节总长 | 2字节标志 | 标签(ANSI,\0结尾) | 原路径(ANSI,\0结尾)
        #          | 4字节保留 | 4字节临时路径长 | 临时路径 | 4字节真实数据长 | 数据
        #          | 结尾元数据(UTF-16 路径/文件名)
        pos = 4  # 跳过总长
        pos += 2  # 跳过标志
        fields = []
        for _ in range(2):
            end = stream.index(b'\x00', pos)
            fields.append(stream[pos:end].decode('mbcs', 'replace') if os.name == 'nt'
                          else stream[pos:end].decode('utf-8', 'replace'))
            pos = end + 1
        # 从当前位置向后扫描：找到第一个 DWORD，使 当前位置+4+DWORD 处恰好是
        # 结尾 UTF-16 元数据的起点（以 \x00\x00 长度前缀开头，或直接命中标签）
        label_u16 = fields[0].encode('utf-16-le')
        meta_start = stream.find(label_u16)
        data = None
        scan = pos
        while scan <= len(stream) - 4:
            cand_len = int.from_bytes(stream[scan:scan + 4], 'little')
            cand_end = scan + 4 + cand_len
            if 0 < cand_len < len(stream) and cand_end <= len(stream):
                if cand_end == meta_start:
                    data = stream[scan + 4:cand_end]
                    break
                nxt = stream[cand_end:cand_end + 6]
                # 结尾元数据的每个字段都是 [4字节长度][UTF-16字符串]，
                # 长度前缀低 2 字节非零、高 2 字节为零
                if len(nxt) >= 6 and nxt[0] != 0 and nxt[1] == 0 and nxt[2:4] == b'\x00\x00':
                    data = stream[scan + 4:cand_end]
                    break
            scan += 1
        if data is None:
            # 回退：取最后一个长度自洽的候选（总长字段）
            data = stream[pos + 4:]
            print(f'  [警告] {base_name}: 未能精确定位数据边界，采用回退策略')

        fname = safe_filename(os.path.basename(fields[0])) or f'{base_name}.bin'
        with open(os.path.join(out_dir, fname), 'wb') as f:
            f.write(data)
        print(f'  [嵌入附件] {fname} ({len(data)} 字节) <- {base_name}')
        extracted = True

    # 情况2：以"对象"方式嵌入的 Office 文档（Package 流）
    elif ole.exists('Package'):
        stream = ole.openstream('Package').read()
        with open(os.path.join(out_dir, f'{base_name}_package.bin'), 'wb') as f:
            f.write(stream)
        print(f'  [嵌入Package] {base_name}_package.bin ({len(stream)} 字节)')
        extracted = True

    # 情况3：其他 OLE 对象（如内嵌的 Excel/Visio 工作表），直接保存整个复合文件
    if not extracted:
        streams = ['/'.join(s) for s in ole.listdir()]
        print(f'  [OLE对象] {base_name} 内部流: {streams}，已原样保存 .bin')

    ole.close()


def extract_ole_objects(zf: zipfile.ZipFile, out_dir: str) -> None:
    """提取 word/embeddings/ 下的所有 OLE 嵌入对象"""
    emb_dir = os.path.join(out_dir, 'embeddings')
    count = 0
    for entry in zf.infolist():
        if entry.filename.startswith('word/embeddings/'):
            os.makedirs(emb_dir, exist_ok=True)
            data = zf.read(entry.filename)
            base_name = os.path.splitext(os.path.basename(entry.filename))[0]
            # 原样保留一份 .bin
            with open(os.path.join(emb_dir, os.path.basename(entry.filename)), 'wb') as f:
                f.write(data)
            count += 1

            if olefile and olefile.isOleFile(io.BytesIO(data)):
                extract_ole_native(data, base_name, emb_dir)
            else:
                print(f'  [嵌入对象] {base_name}: 非 OLE 格式，已原样保存')
    if count == 0:
        print('  （未发现嵌入对象）')


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    docx_path = sys.argv[1]
    out_dir = sys.argv[2] if len(sys.argv) > 2 else docx_path + '_extracted'

    if olefile is None:
        print('警告: 未安装 olefile，OLE 对象只能原样保存。安装命令: pip install olefile')

    with zipfile.ZipFile(docx_path) as zf:
        print(f'提取图片 -> {os.path.join(out_dir, "images")}')
        extract_images(zf, out_dir)
        print(f'提取嵌入对象 -> {os.path.join(out_dir, "embeddings")}')
        extract_ole_objects(zf, out_dir)

    print(f'\n完成，输出目录: {out_dir}')


if __name__ == '__main__':
    main()
```

运行：

```bash
pip install olefile
python scripts/extract_docx_objects.py "你的文档.docx" [输出目录]
```

### 实际提取效果

```text
提取图片 -> docx_extracted\images
  [图片] image1.png (118461 字节)
  [图片] image2.png (149723 字节)
  ...
提取嵌入对象 -> docx_extracted\embeddings
  [嵌入附件] quark_python-0.0.1-py3-none-any.whl (53519 字节) <- oleObject1
  [嵌入附件] python2quark.py (4647 字节) <- oleObject2
  [嵌入附件] quark_connector_python.py (5034 字节) <- oleObject3
```

验证结果：两个 `.py` 文件 `py_compile` 语法编译通过、中文注释显示正常；`.whl` 是合法 zip，内含 26 个文件，CRC 校验通过。

---

## 4. 踩坑实录（本文最有价值的部分）

### 坑 1：网上流传的 Ole10Native 格式是"简化版"

很多教程给出的格式是 `总长 | 标志 | 标签 | 路径 | 数据长度 | 数据`，照此解析会发现提取出的 `.py` 文件**开头混入了路径字符串**、**结尾拖着几百字节的乱码**，编辑器直接报"二进制文件或不受支持的文本编码"。

实测发现真实格式在"原路径"之后还有 **4 字节保留字段 + 临时路径长度 + 临时路径**，真正的数据长度字段在更靠后的位置；且数据尾部还附带 UTF-16 编码的元数据。

**教训：解析私有/半私有格式时，不要迷信教程，用十六进制编辑器或脚本对着真实样本逐字节验证。**

### 坑 2：扫描定位长度字段时的"误匹配"

由于不确定保留字段的准确宽度，代码采用"向后扫描 4 字节长度候选值"的策略。第一版判断条件太宽松（"数据结束处的下一个字节是 `\x00`"），结果命中的是**临时路径长度字段**，只提取出 15~25 个字节。

修正方案：结尾元数据的每个字段都是 `[4字节长度][UTF-16 字符串]`，其长度前缀必然满足"低 2 字节非零、高 2 字节为零"（字符串长度 1~65535 字符），用这个强约束做判断才稳定。

**教训：在二进制流中靠"猜测 + 校验"定位字段时，校验条件要尽可能有区分度。**

### 坑 3：编码混乱（ANSI 与 UTF-16 混杂）

`Ole10Native` 流里同时存在三种编码：

- 头部标签、路径：**ANSI（系统代码页，中文 Windows 上是 GBK）**，用 `decode('mbcs')`；
- 结尾元数据：**UTF-16-LE**；
- 附件本身：保留原始字节，**不要做任何解码**（`.py` 源码是 UTF-8，`.whl` 是二进制）。

### 坑 4：编辑器报"二进制文件或不受支持的文本编码"

提取出的 `.py` 内容本身完全正确（无 NUL 字节、可完整按 UTF-8 解码），但**没有 BOM 头**。在中文 Windows 上，部分编辑器默认按 GBK 打开，遇到 UTF-8 中文字节解码失败，就误判为二进制文件。

解决：在文件头部写入 UTF-8 BOM（`\xef\xbb\xbf`），或在编辑器里手动选择"以 UTF-8 编码重新打开"。

### 坑 5：终端乱码 ≠ 文件损坏

脚本运行时控制台输出 `ȡͼƬ -> ...` 这类乱码，是 **Windows 控制台代码页（GBK）与脚本输出（UTF-8）不匹配**导致的显示问题，与提取结果无关。可用 `python -X utf8` 运行，或 `chcp 65001` 切换代码页。

### 坑 6：Shell 传递中文文件名

某些沙箱/终端环境传递含中文的参数时会出现编码转换错误（GBK 字节被当 UTF-16 解码），导致命令卡死或找不到文件。稳妥做法是在脚本内部用 `glob` 匹配文件，避免中文经过命令行。

---

## 5. 延伸与注意事项

1. **三种嵌入形态**：代码覆盖了 `Ole10Native`（附件）、`Package`（打包对象）和其他流（如内嵌 Excel 工作表，此时 `.bin` 本身就是该文档的 OLE 载体，可用 Excel 直接打开）。
2. **安全提醒**：从不可信来源的 Office 文档中提取嵌入对象时，**不要直接运行**提取出的可执行文件/脚本——OLE 附件是常见的恶意载荷投递方式。
3. **批量场景**：本脚本天然支持批量，外层套一个目录遍历即可处理整个文件夹的 docx。
4. **`.doc`（旧格式）**：本文针对 `.docx`。旧版 `.doc` 本身就是 OLE 复合文件，可直接用 `olefile` 打开后在 `ObjectPool` 存储目录下找各对象的 `Ole10Native` 流，思路相同。

---

## 6. 总结

- Word 文档 = zip 包；图片在 `word/media/`，嵌入对象在 `word/embeddings/`；
- 嵌入附件封装在 OLE 复合文件的 `\x01Ole10Native` 流中；
- 该流的真实格式比网上流传的版本多了"保留字段 + 临时路径"，且尾部有 UTF-16 元数据，**必须以实测样本为准**；
- 100 行 Python（`zipfile` + `olefile`）即可实现 Word 做不到的批量提取。

遇到"软件不提供导出功能"的场景，不妨回到文件格式本身——**大多数"打不开"的东西，拆开看都只是字节**。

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

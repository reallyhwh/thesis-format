# -*- coding: utf-8 -*-
"""unpack.py —— 用标准库 zipfile 解包 docx 为目录（供 fix_thesis_format.py 使用）。

不依赖任何外部 skill 路径，纯标准库实现。
用法：python scripts/unpack.py <input.docx> <output_dir>
"""
import sys
import os
import zipfile

def unpack(docx_path, out_dir):
    with zipfile.ZipFile(docx_path, 'r') as z:
        try:
            os.makedirs(out_dir, exist_ok=False)
        except FileExistsError as exc:
            raise FileExistsError(f"解包目录已存在，请使用新的目录：{out_dir}") from exc
        z.extractall(out_dir)
    return out_dir

if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("用法: python scripts/unpack.py <input.docx> <output_dir>")
        sys.exit(1)
    try:
        unpack(sys.argv[1], sys.argv[2])
    except FileExistsError as exc:
        raise SystemExit(f"错误：{exc}") from None
    print("解包完成 ->", sys.argv[2])

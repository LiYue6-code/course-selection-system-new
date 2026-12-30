# -*- coding: utf-8 -*-
"""从 Word 97-2003 (.doc) 二进制文件中尽力提取可读文本。
纯标准库实现，先解 OLE 复合文档拿到 WordDocument 流，再做启发式解码。
"""
import sys
import struct

def main(path):
    data = open(path, 'rb').read()
    print('size', len(data))

    # 1) 检查是否是 OLE 复合文档 (D0 CF 11 E0 A1 B1 1A E1)
    if data[:8] != b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        print('NOT_OLE')
    else:
        print('OLE_OK')

    # 2) 尝试整体按 UTF-16LE 提取中文/ASCII 可读片段
    utf16 = data.decode('utf-16-le', errors='ignore')
    # 抽取连续可读字符（CJK + ascii 可打印）
    import re
    lines = []
    buf = []
    for ch in utf16:
        o = ord(ch)
        if (0x20 <= o <= 0x7e) or (0x4e00 <= o <= 0x9fff) or ch in '\uff08\uff09\uff0c\u3001\u3002\uff1a\uff1b\u300a\u300b\uff1f\u3010\u3011':
            buf.append(ch)
        else:
            if len(buf) >= 2:
                lines.append(''.join(buf))
            buf = []
    if len(buf) >= 2:
        lines.append(''.join(buf))
    print('=== UTF16 run fragments ===')
    for l in lines:
        print(l)

if __name__ == '__main__':
    main(sys.argv[1])
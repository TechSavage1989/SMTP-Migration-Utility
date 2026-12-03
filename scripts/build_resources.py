"""Build the Windows version resource (a COFF .syso object) that Go links into
SmtpMigrationUtility.exe. The updater checks ProductName and FileVersion from it.

    python scripts/build_resources.py --version 1.2.3

Also embeds the app icon (src/app/Assets/SmtpMigrationUtility.ico) as icon group 1,
which Explorer, the taskbar and the download prompt show.

No third-party tools; adapted from the resource builder used in the owner's
other apps. Writes src/rsrc_windows_amd64.syso (ignored by git).
"""
import argparse
import pathlib
import re
import struct

PRODUCT = 'SMTP Migration Utility'
EXE = 'SmtpMigrationUtility.exe'
ICON = pathlib.Path(__file__).resolve().parents[1] / 'src' / 'app' / 'Assets' / 'SmtpMigrationUtility.ico'


def align(n, a=4):
    return (n + a - 1) & ~(a - 1)


def wide(s):
    return (s + '\0').encode('utf-16le')


def block(key, value=b'', children=(), text=False):
    data = bytearray(struct.pack('<HHH', 0, len(value) // 2 if text else len(value), 1 if text else 0) + wide(key))
    data.extend(b'\0' * (align(len(data)) - len(data)))
    data.extend(value)
    for child in children:
        data.extend(b'\0' * (align(len(data)) - len(data)))
        data.extend(child)
    struct.pack_into('<H', data, 0, len(data))
    return bytes(data)


def version_info(version):
    match = re.fullmatch(r'(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})', version)
    if not match:
        raise ValueError('version must be X.Y.Z')
    major, minor, patch = (int(v) for v in match.groups())
    if any(v > 65535 for v in (major, minor, patch)):
        raise ValueError('version outside the Windows metadata range')
    ms = (major << 16) | minor
    ls = patch << 16
    fixed = struct.pack('<13I', 0xfeef04bd, 0x10000, ms, ls, ms, ls, 0x3f, 0, 0x40004, 1, 0, 0, 0)
    values = {
        'CompanyName': 'TechSavage1989',
        'FileDescription': PRODUCT,
        'FileVersion': version,
        'InternalName': 'SmtpMigrationUtility',
        'LegalCopyright': 'TechSavage1989',
        'OriginalFilename': EXE,
        'ProductName': PRODUCT,
        'ProductVersion': version,
    }
    table = block('040904b0', children=[block(k, wide(v), text=True) for k, v in values.items()])
    strings = block('StringFileInfo', children=[table])
    variables = block('VarFileInfo', children=[block('Translation', struct.pack('<HH', 1033, 1200))])
    return block('VS_VERSION_INFO', fixed, [strings, variables])


def icon_resources(path):
    """Split an .ico file into RT_ICON images and one RT_GROUP_ICON directory."""
    data = pathlib.Path(path).read_bytes()
    reserved, kind, count = struct.unpack_from('<HHH', data, 0)
    if reserved != 0 or kind != 1 or count == 0:
        raise ValueError(f'not an icon file: {path}')
    icons = {}
    group = bytearray(struct.pack('<HHH', 0, 1, count))
    for i in range(count):
        w, h, colors, res, planes, bits, size, offset = struct.unpack_from('<BBBBHHII', data, 6 + 16 * i)
        if offset + size > len(data):
            raise ValueError(f'icon image {i} is truncated')
        icons[i + 1] = {1033: data[offset:offset + size]}
        group.extend(struct.pack('<BBBBHHIH', w, h, colors, res, planes, bits, size, i + 1))
    return icons, {1: {1033: bytes(group)}}


def build(version, icon=ICON):
    icons, group = icon_resources(icon)
    tree = {3: icons, 14: group, 16: {1: {1033: version_info(version)}}}
    buf = bytearray()
    relocations = []

    def alloc(size):
        offset = align(len(buf))
        buf.extend(b'\0' * (offset - len(buf) + size))
        return offset

    def directory(children):
        offset = alloc(16 + 8 * len(children))
        struct.pack_into('<IIHHHH', buf, offset, 0, 0, 0, 0, 0, len(children))
        for i, (key, value) in enumerate(sorted(children.items())):
            if isinstance(value, dict):
                target = directory(value) | 0x80000000
            else:
                target = alloc(16)
                raw = alloc(len(value))
                buf[raw:raw + len(value)] = value
                struct.pack_into('<IIII', buf, target, raw, len(value), 0, 0)
                relocations.append(target)
            struct.pack_into('<II', buf, offset + 16 + i * 8, key, target)
        return offset

    assert directory(tree) == 0
    raw_start = 60
    reloc_start = raw_start + len(buf)
    symbol_start = reloc_start + 10 * len(relocations)
    header = struct.pack('<HHIIIHH', 0x8664, 1, 0, symbol_start, 1, 0, 0)
    section = struct.pack('<8sIIIIIIHHI', b'.rsrc\0\0\0', 0, 0, len(buf), raw_start, reloc_start, 0, len(relocations), 0, 0x40000040)
    relocs = b''.join(struct.pack('<IIH', offset, 0, 3) for offset in relocations)
    symbol = struct.pack('<8sIhHBB', b'.rsrc\0\0\0', 0, 1, 0, 3, 0)
    return header + section + bytes(buf) + relocs + symbol + struct.pack('<I', 4)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--version', required=True)
    parser.add_argument('--output', default='src/rsrc_windows_amd64.syso')
    args = parser.parse_args()
    pathlib.Path(args.output).write_bytes(build(args.version))
    print(args.output)

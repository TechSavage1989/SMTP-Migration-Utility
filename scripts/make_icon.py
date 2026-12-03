"""Pack the PNGs from scripts/render_icon.js into src/app/Assets/SmtpMigrationUtility.ico.

    node scripts/render_icon.js src/app/Assets/app-icon.svg build/icon
    python scripts/make_icon.py build/icon

Sizes below 256 are stored as 32-bit BMP (works everywhere, including Server 2012),
256 as PNG. Needs Pillow. The .ico is committed, so normal builds don't need this.
"""
import io
import pathlib
import struct
import sys

from PIL import Image

SIZES = [16, 20, 24, 32, 40, 48, 64, 96, 128, 256]


def bmp(im):
    w, h = im.size
    px = im.convert('RGBA').tobytes('raw', 'BGRA')
    rows = [px[y * w * 4:(y + 1) * w * 4] for y in range(h)][::-1]
    mask_row = ((w + 31) // 32) * 4
    header = struct.pack('<IiiHHIIiiII', 40, w, h * 2, 1, 32, 0, w * h * 4 + mask_row * h, 0, 0, 0, 0)
    return header + b''.join(rows) + b'\0' * (mask_row * h)


def main(src):
    images = []
    for s in SIZES:
        im = Image.open(pathlib.Path(src) / f'icon-{s}.png').convert('RGBA')
        assert im.size == (s, s), (s, im.size)
        if s >= 256:
            out = io.BytesIO(); im.save(out, 'PNG', optimize=True); data = out.getvalue()
        else:
            data = bmp(im)
        images.append((s, data))
    head = struct.pack('<HHH', 0, 1, len(images))
    offset = 6 + 16 * len(images)
    entries, blobs = b'', b''
    for s, data in images:
        entries += struct.pack('<BBBBHHII', s % 256, s % 256, 0, 0, 1, 32, len(data), offset + len(blobs))
        blobs += data
    target = pathlib.Path(__file__).resolve().parents[1] / 'src/app/Assets/SmtpMigrationUtility.ico'
    target.write_bytes(head + entries + blobs)
    print(target)


if __name__ == '__main__':
    main(sys.argv[1])

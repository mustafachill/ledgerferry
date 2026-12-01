"""Write a small application icon (a white ferry on a blue square) to the
path given as the only argument. Drawn here with the standard library, so no
artwork from anywhere else is involved."""

import struct
import sys
import zlib

SIZES = (16, 32, 48, 256)
BLUE = (0x1F, 0x5F, 0xA8, 255)
WHITE = (255, 255, 255, 255)
CLEAR = (0, 0, 0, 0)


def _inside(poly, x, y):
    inside = False
    j = len(poly) - 1
    for i in range(len(poly)):
        xi, yi = poly[i]
        xj, yj = poly[j]
        if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / (yj - yi) + xi:
            inside = not inside
        j = i
    return inside


# Shapes in a 0..1 square: hull, cabin and funnel of the ferry.
HULL = [(0.14, 0.58), (0.86, 0.58), (0.74, 0.76), (0.26, 0.76)]
CABIN = [(0.28, 0.58), (0.28, 0.40), (0.70, 0.40), (0.70, 0.58)]
FUNNEL = [(0.40, 0.40), (0.40, 0.26), (0.54, 0.26), (0.54, 0.40)]


def _pixel(size, px, py):
    x, y = (px + 0.5) / size, (py + 0.5) / size
    r = 0.18
    cx, cy = min(max(x, r), 1 - r), min(max(y, r), 1 - r)
    if (x - cx) ** 2 + (y - cy) ** 2 > r * r:
        return CLEAR
    if any(_inside(shape, x, y) for shape in (HULL, CABIN, FUNNEL)):
        return WHITE
    if 0.80 <= y <= 0.86 and 0.10 <= x <= 0.90:
        return WHITE
    return BLUE


def _png(size):
    rows = []
    for py in range(size):
        row = bytearray([0])
        for px in range(size):
            row += bytes(_pixel(size, px, py))
        rows.append(bytes(row))

    def chunk(kind, data):
        body = kind + data
        return (struct.pack(">I", len(data)) + body
                + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF))

    return (b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(b"".join(rows), 9))
            + chunk(b"IEND", b""))


def main(path):
    images = [(size, _png(size)) for size in SIZES]
    out = bytearray(struct.pack("<HHH", 0, 1, len(images)))
    offset = 6 + 16 * len(images)
    for size, data in images:
        out += struct.pack("<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32,
                           len(data), offset)
        offset += len(data)
    for _size, data in images:
        out += data
    with open(path, "wb") as handle:
        handle.write(out)


if __name__ == "__main__":
    main(sys.argv[1])

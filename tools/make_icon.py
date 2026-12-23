"""Рисует значок программы (assets/icon.ico) без сторонних библиотек.

Значок: лист документа с загнутым углом и красный кружок с крестом —
«в документе есть нерабочая ссылка». Запуск: python tools/make_icon.py
"""

import os
import struct

SIZES = (16, 32, 48, 64)

WHITE = (250, 250, 250, 255)
BORDER = (90, 100, 115, 255)
LINE = (150, 160, 175, 255)
FOLD = (205, 212, 222, 255)
RED = (200, 45, 45, 255)
CROSS = (255, 255, 255, 255)
CLEAR = (0, 0, 0, 0)


def draw(size: int):
    """Возвращает пиксели RGBA как список строк сверху вниз."""
    scale = size / 32.0
    pixels = [[CLEAR] * size for _ in range(size)]

    def unit(x0, y0, x1, y1, color):
        """Прямоугольник в координатах эталонного значка 32x32."""
        for y in range(int(round(y0 * scale)), int(round(y1 * scale))):
            for x in range(int(round(x0 * scale)), int(round(x1 * scale))):
                if 0 <= x < size and 0 <= y < size:
                    pixels[y][x] = color

    unit(5, 2, 25, 30, BORDER)            # лист с рамкой
    unit(6, 3, 24, 29, WHITE)
    unit(18, 3, 24, 9, FOLD)              # загнутый угол
    for row in (12, 16, 20):              # строки текста
        unit(9, row, 21, row + 1.6, LINE)

    # Красный кружок с белым крестом в правом нижнем углу.
    centre_x, centre_y, radius = 22.0, 22.0, 8.0
    for y in range(size):
        for x in range(size):
            dx = (x + 0.5) / scale - centre_x
            dy = (y + 0.5) / scale - centre_y
            distance = (dx * dx + dy * dy) ** 0.5
            if distance <= radius:
                on_cross = abs(abs(dx) - abs(dy)) < 1.5 and max(abs(dx), abs(dy)) < 4.2
                pixels[y][x] = CROSS if on_cross else RED
    return pixels


def image_blob(pixels, size: int) -> bytes:
    """BITMAPINFOHEADER + пиксели снизу вверх + пустая маска прозрачности."""
    header = struct.pack("<IiiHHIIiiII", 40, size, size * 2, 1, 32, 0,
                         size * size * 4, 0, 0, 0, 0)
    body = bytearray()
    for row in reversed(pixels):
        for red, green, blue, alpha in row:
            body += bytes((blue, green, red, alpha))
    mask_row = ((size + 31) // 32) * 4
    return header + bytes(body) + bytes(mask_row * size)


def main() -> None:
    blobs = [(size, image_blob(draw(size), size)) for size in SIZES]
    offset = 6 + 16 * len(blobs)
    out = bytearray(struct.pack("<HHH", 0, 1, len(blobs)))
    for size, blob in blobs:
        out += struct.pack("<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32,
                           len(blob), offset)
        offset += len(blob)
    for _size, blob in blobs:
        out += blob
    folder = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "icon.ico")
    with open(path, "wb") as handle:
        handle.write(out)
    print(f"Значок записан: {path} ({len(out)} байт)")


if __name__ == "__main__":
    main()

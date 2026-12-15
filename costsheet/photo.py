"""제품 사진: 중국 소요량 파일에서 꺼내고, 원가서 양식의 사진 자리에 바꿔 넣는다."""
from __future__ import annotations

import io
from dataclasses import dataclass

from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D

EMU_PER_PX = 9525
MAX_SIDE = 1200          # 엑셀에 넣을 때 긴 변 최대 픽셀 (파일 크기 줄이기)


@dataclass
class Photo:
    data: bytes          # 원본 이미지
    row: int             # 붙어 있던 위치 (1부터)
    col: int
    width: int           # 원본 픽셀
    height: int

    def thumbnail(self, side: int = 360) -> bytes:
        from PIL import Image, ImageOps
        im = ImageOps.exif_transpose(Image.open(io.BytesIO(self.data))).convert("RGB")
        im.thumbnail((side, side))
        out = io.BytesIO()
        im.save(out, "JPEG", quality=85)
        return out.getvalue()


def extract(ws) -> list[Photo]:
    """시트에 붙은 그림들. 위쪽(행이 작은) 것부터."""
    from PIL import Image
    out = []
    for im in getattr(ws, "_images", []):
        try:
            data = im._data()
            w, h = Image.open(io.BytesIO(data)).size
        except Exception:
            continue
        fr = im.anchor._from
        out.append(Photo(data, fr.row + 1, fr.col + 1, w, h))
    out.sort(key=lambda p: (p.row, -(p.width * p.height)))
    return out


def product_index(photos: list[Photo]) -> int | None:
    """제품 사진으로 볼 그림: 맨 위에 붙은 것. 없으면 None."""
    return 0 if photos else None


# ---------------------------------------------------------------------------
def _col_px(ws, idx: int) -> float:
    default = ws.sheet_format.defaultColWidth or ((ws.sheet_format.baseColWidth or 8) + 0.43)
    for dim in ws.column_dimensions.values():
        lo, hi = dim.min or 0, dim.max or 0
        if lo <= idx <= hi:
            if dim.hidden:
                return 0
            return (dim.width if dim.width else default) * 7 + 5
    return default * 7 + 5


def _row_px(ws, idx: int) -> float:
    rd = ws.row_dimensions.get(idx) if hasattr(ws.row_dimensions, "get") else ws.row_dimensions[idx]
    if rd is not None and rd.hidden:
        return 0
    h = rd.height if (rd is not None and rd.height) else (ws.sheet_format.defaultRowHeight or 15)
    return h * 96 / 72


def _abs_px(ws, col0: int, off_emu: int, row0: int, roff_emu: int) -> tuple[float, float]:
    """0부터 세는 칸 위치 + 오프셋 → 시트 왼쪽 위에서의 픽셀."""
    x = sum(_col_px(ws, c) for c in range(1, col0 + 1)) + off_emu / EMU_PER_PX
    y = sum(_row_px(ws, r) for r in range(1, row0 + 1)) + roff_emu / EMU_PER_PX
    return x, y


def _to_marker(ws, x: float, y: float) -> AnchorMarker:
    col0, acc = 0, 0.0
    while True:
        w = _col_px(ws, col0 + 1)
        if acc + w > x or col0 > 300:
            break
        acc += w
        col0 += 1
    row0, accy = 0, 0.0
    while True:
        h = _row_px(ws, row0 + 1)
        if accy + h > y or row0 > 3000:
            break
        accy += h
        row0 += 1
    return AnchorMarker(col=col0, colOff=int((x - acc) * EMU_PER_PX), row=row0, rowOff=int((y - accy) * EMU_PER_PX))


def _box(ws, im) -> tuple[float, float, float, float] | None:
    """그림이 차지하는 영역 (x, y, w, h) 픽셀."""
    a = im.anchor
    fr = a._from
    x0, y0 = _abs_px(ws, fr.col, fr.colOff or 0, fr.row, fr.rowOff or 0)
    to = getattr(a, "to", None)
    if to is not None:
        x1, y1 = _abs_px(ws, to.col, to.colOff or 0, to.row, to.rowOff or 0)
    else:
        ext = getattr(a, "ext", None)
        if ext is not None and ext.width:
            x1, y1 = x0 + ext.width / EMU_PER_PX, y0 + ext.height / EMU_PER_PX
        else:
            x1, y1 = x0 + (im.width or 0), y0 + (im.height or 0)
    if x1 - x0 < 5 or y1 - y0 < 5:
        return None
    return x0, y0, x1 - x0, y1 - y0


def _frame_box(ws, im, img_box):
    """그림을 둘러싼 테두리 칸(사진 틀)을 찾아 그 영역 (x, y, w, h). 못 찾으면 None."""
    fr = im.anchor._from
    r0, c0 = fr.row + 1, fr.col + 1

    def side(r, c, which):
        b = ws.cell(r, c).border
        if which == "L":
            return bool(b.left.style) or (c > 1 and bool(ws.cell(r, c - 1).border.right.style))
        if which == "R":
            return bool(b.right.style) or bool(ws.cell(r, c + 1).border.left.style)
        if which == "T":
            return bool(b.top.style) or (r > 1 and bool(ws.cell(r - 1, c).border.bottom.style))
        return bool(b.bottom.style) or bool(ws.cell(r + 1, c).border.top.style)

    def walk(start, step, test, limit):
        v = start
        for _ in range(limit):
            if test(v):
                return v
            v += step
            if v < 1:
                return None
        return None

    left = walk(c0, -1, lambda c: side(r0, c, "L"), 12)
    right = walk(c0, 1, lambda c: side(r0, c, "R"), 12)
    top = walk(r0, -1, lambda r: side(r, c0, "T"), 15)
    bottom = walk(r0, 1, lambda r: side(r, c0, "B"), 20)
    if None in (left, right, top, bottom):
        return None
    x0, y0 = _abs_px(ws, left - 1, 0, top - 1, 0)
    x1, y1 = _abs_px(ws, right, 0, bottom, 0)
    pad = 4
    box = (x0 + pad, y0 + pad, x1 - x0 - 2 * pad, y1 - y0 - 2 * pad)
    # 틀이 원래 사진보다 작거나 지나치게 크면 쓰지 않음
    ix, iy, iw, ih = img_box
    if box[2] < iw * 0.8 or box[3] < ih * 0.8 or box[2] > iw * 4 or box[3] > ih * 4:
        return None
    return box


def find_slot(ws, header_row: int):
    """원가서 양식의 제품 사진: 표 머리글 위쪽 그림 중 가장 오른쪽 (왼쪽 위는 브랜드 로고)."""
    cands = [im for im in getattr(ws, "_images", []) if im.anchor._from.row + 1 < header_row]
    if not cands:
        return None
    return max(cands, key=lambda im: (im.anchor._from.col, im.anchor._from.row))


def _prepare(data: bytes, aspect: float | None = None) -> tuple[bytes, int, int]:
    """aspect(가로/세로)가 주어지면 가운데를 그 비율로 잘라 냄."""
    from PIL import Image, ImageOps
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")
    if aspect:
        w, h = im.size
        if w / h > aspect:
            nw = int(h * aspect)
            im = im.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
        else:
            nh = int(w / aspect)
            im = im.crop((0, (h - nh) // 2, w, (h - nh) // 2 + nh))
    im.thumbnail((MAX_SIDE, MAX_SIDE))
    out = io.BytesIO()
    im.save(out, "JPEG", quality=88)
    return out.getvalue(), im.width, im.height


def replace(ws, slot, data: bytes | None, fill: bool = False) -> bool:
    """slot 그림을 지우고 data 를 같은 자리(비율 유지, 가운데)에 넣는다. data 가 None 이면 지우기만.
    fill=True 면 자리 비율에 맞게 가장자리를 잘라 꽉 채움."""
    box = _box(ws, slot)
    if box is not None:
        box = _frame_box(ws, slot, box) or box
    ws._images.remove(slot)
    if data is None:
        return True
    if box is None:
        return False
    bx, by, bw, bh = box
    jpg, w, h = _prepare(data, bw / bh if fill else None)
    scale = min(bw / w, bh / h)
    nw, nh = w * scale, h * scale
    x, y = bx + (bw - nw) / 2, by + (bh - nh) / 2
    img = XLImage(io.BytesIO(jpg))
    img.width, img.height = int(nw), int(nh)
    img.anchor = OneCellAnchor(_from=_to_marker(ws, x, y),
                               ext=XDRPositiveSize2D(int(nw * EMU_PER_PX), int(nh * EMU_PER_PX)))
    ws.add_image(img)
    return True

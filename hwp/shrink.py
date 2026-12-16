"""문서 용량 줄이기: HWPX·DOCX·PPTX·XLSX(속은 zip) 안의 사진을 줄여서 새 파일로 저장.

원본은 건드리지 않고 '파일이름_용량축소.확장자' 로 저장한다.
사진의 파일 이름·형식(jpg는 jpg, png는 png)은 그대로 두고 픽셀 크기와 화질만 줄이므로
문서 안에서 사진이 보이는 크기는 바뀌지 않는다.
"""
import io
import os
import zipfile

ZIP_EXT = ('.hwpx', '.docx', '.pptx', '.xlsx', '.odt', '.odp', '.ods')
IMG_EXT = ('.jpg', '.jpeg', '.png', '.bmp')


class ShrinkError(Exception):
    pass


def _pil():
    try:
        from PIL import Image
        return Image
    except ImportError:
        raise ShrinkError('사진 줄이기 부품(Pillow)이 없습니다. 최신 GongmunHwp.exe 를 다시 받아 주세요.')


def shrink_image(data, ext, max_px=1600, quality=80):
    """사진 바이트를 줄여서 돌려준다. 줄지 않으면 원래 바이트."""
    Image = _pil()
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
    except Exception:
        return data
    w, h = im.size
    s = min(1.0, float(max_px) / max(w, h))
    if s < 1:
        im = im.resize((max(1, int(w * s)), max(1, int(h * s))), Image.LANCZOS)
    out = io.BytesIO()
    try:
        if ext in ('.jpg', '.jpeg'):
            if im.mode not in ('RGB', 'L'):
                im = im.convert('RGB')
            im.save(out, 'JPEG', quality=quality, optimize=True, progressive=True)
        elif ext == '.png':
            im.save(out, 'PNG', optimize=True)
        elif ext == '.bmp':
            im.save(out, 'BMP')
        else:
            return data
    except Exception:
        return data
    b = out.getvalue()
    return b if len(b) < len(data) else data


def out_path(path):
    base, ext = os.path.splitext(path)
    return base + '_용량축소' + ext


def shrink_file(path, max_px=1600, quality=80, dest=None):
    """파일 하나를 줄인다. (새 경로, 전 크기, 후 크기, 줄인 사진 수)"""
    ext = os.path.splitext(path)[1].lower()
    if ext == '.hwp':
        raise ShrinkError('.hwp 파일은 바로 줄일 수 없습니다. 한글에서 [파일 → 다른 이름으로 저장 → 파일 형식: HWPX]로 '
                          '저장한 뒤 그 .hwpx 파일을 고르세요.')
    before = os.path.getsize(path)
    dest = dest or out_path(path)
    if ext in IMG_EXT:
        with open(path, 'rb') as f:
            data = f.read()
        res = shrink_image(data, ext, max_px, quality)
        with open(dest, 'wb') as f:
            f.write(res)
        return dest, before, len(res), int(res is not data)
    if ext not in ZIP_EXT:
        raise ShrinkError('줄일 수 있는 파일: hwpx, docx, pptx, xlsx, jpg, png')
    try:
        zin = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise ShrinkError('파일을 열 수 없습니다 (암호가 걸렸거나 손상된 파일일 수 있습니다).')
    n = 0
    with zin, zipfile.ZipFile(dest, 'w') as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            e = os.path.splitext(info.filename)[1].lower()
            if e in IMG_EXT and not info.is_dir():
                new = shrink_image(data, e, max_px, quality)
                if new is not data:
                    n += 1
                    data = new
            ni = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            ni.external_attr = info.external_attr
            ni.flag_bits = info.flag_bits & 0x800  # 한글 파일 이름 표시(UTF-8) 유지
            # mimetype 은 맨 앞·압축 안 함 (hwpx·odf 규칙)
            ni.compress_type = zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED
            zout.writestr(ni, data, compresslevel=None if info.filename == 'mimetype' else 9)
    return dest, before, os.path.getsize(dest), n


def human(n):
    for u in ('바이트', 'KB', 'MB', 'GB'):
        if n < 1024 or u == 'GB':
            return ('%d%s' if u == '바이트' else '%.1f%s') % (n, u)
        n /= 1024.0

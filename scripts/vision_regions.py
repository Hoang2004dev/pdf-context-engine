"""Build labeled image sheets. All extracted values still come from Vision."""

from hashlib import sha256
from io import BytesIO
import re

from scripts import pdf_engine


VERSION = 'vision-regions-v2'
WIDTH = 1180
HEIGHT = 1600
HEADER = {'classification': .30, 'van-ban-di': .32}
LABEL_HEIGHT = 32
BODY = ((.20, 1.0),)
NAME_CLUE = re.compile(
    r'\b(?:họ\s+(?:và\s+)?tên|ông|bà|anh|chị|cháu|đương sự|bị đơn|nguyên đơn|đồng chí'
    r'|nguyễn|trần|lê|phạm|huỳnh|hoàng|phan|đặng|vũ|võ|đỗ|bùi|trương|lý|ngô|dương|đinh|tô|mai|hồ|lương|trịnh)\b',
    flags=re.IGNORECASE,
)

REGION_RULES = """ĐẦU và CUỐI cùng khung thuộc một ID; CUỐI chủ yếu để đọc tờ số.
followup=full nếu thiếu tiêu đề hành chính, cần vùng ngoài khung để đọc trường chính, tờ số khó đọc, ảnh xoay/cắt dở hoặc chưa chắc trang trắng.
followup=names chỉ cho tiêu đề hành chính đọc được, chưa có tên và vụ việc có thể liên quan trực tiếp đến cá nhân. D chỉ ghi tiêu đề.
followup=none nếu đủ căn cứ. Trang có chữ không trả blank."""

NAME_RULES = """Dùng các đoạn THÂN BÀI và tiêu đề dữ liệu cùng ID. Đếm mỗi người trực tiếp liên quan một lần, bỏ người chỉ ký, nhận hoặc được nhắc qua.
Với 1–4 người, addition chỉ nối tên đọc rõ (“đối với…”, “cho…”, “giữa… và…”). Rỗng nếu trên 4, việc chung hoặc không rõ tên. Không lặp tiêu đề hay thêm chi tiết khác.
needs_full=true nếu vùng cắt thiếu tên, vai trò hay danh sách cần để quyết định; còn lại false."""


def name_regions(result):
    """Pick image strips around possible names, including nearby context."""
    lines = [line for line in result.lines if line.y >= BODY[0][0]]
    if not lines or sum(line.confidence < .85 for line in lines) * 4 >= len(lines):
        return BODY

    def possible_name(line):
        words = re.findall(r'[^\W\d_]+', line.text)
        capitalized = [len(word) > 1 and word[0].isupper() for word in words]
        return (line.confidence < .85 or NAME_CLUE.search(line.text)
                or any(a and b for a, b in zip(capitalized, capitalized[1:])))

    spans = []
    for y in sorted(line.y for line in lines if possible_name(line)):
        start, end = max(.20, y - .043), min(1.0, y + .065)
        if spans and start <= spans[-1][1] + .018:
            spans[-1] = (spans[-1][0], end)
        else:
            spans.append((start, end))
    if sum(end - start + .02 for start, end in spans) >= .72:
        return BODY
    return tuple(spans)


def render_sheets(pdf, ids, folder, dpi, quality, profile, stop, *, body_spans=None):
    """Pack cropped page cards without shrinking them to fit the next card."""
    from PIL import Image, ImageDraw, ImageFont
    import pymupdf

    body_spans = body_spans or {}
    try:
        font = ImageFont.load_default(size=22)
    except TypeError:
        font = ImageFont.load_default()

    def label(image, y, value):
        ImageDraw.Draw(image).text((12, y + 4), value, fill='black', font=font)

    def save(cards):
        image = Image.new('RGB', (max(card.width for _, card in cards),
                                  sum(card.height for _, card in cards) + (len(cards) - 1) * 4), 'white')
        y = 0
        for _, card in cards:
            image.paste(card, (0, y))
            y += card.height
            if y < image.height:
                ImageDraw.Draw(image).rectangle((0, y, image.width, y + 3), fill='black')
                y += 4
        pages = [page for page, _ in cards]
        key = '-'.join(map(str, pages))
        if profile == 'body':
            spans = [body_spans.get(page, BODY) for page in pages]
            key += '-' + sha256(repr(spans).encode('ascii')).hexdigest()[:12]
        path = folder / f'{profile}_{key}_{dpi}_{quality}.jpg'
        if not path.exists():
            data = BytesIO()
            image.save(data, format='JPEG', quality=quality, subsampling=0, optimize=True)
            pdf_engine.atomic_write(path, data.getvalue())
        return pages, path

    cards, height = [], 0
    blanks, full = set(), set()
    with pymupdf.open(pdf) as doc:
        for page in ids:
            if stop.is_set():
                break
            source = doc[page - 1]
            pix = source.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
            pixels = pix.samples
            image = Image.frombytes('RGB', (pix.width, pix.height), pixels)
            if all(lo == 255 for lo, _ in image.getextrema()) and profile != 'classification':
                blanks.add(page)
                continue
            if profile in ('van-ban-di', 'tu-phap') and (source.rect.width >= source.rect.height
                                                        or source.rotation in (90, 270)):
                full.add(page)
                continue

            if profile == 'body':
                spans = body_spans.get(page, BODY)
                parts = [(f'THÂN BÀI {i}', span) for i, span in enumerate(spans, 1)]
            elif profile == 'tu-phap':
                # Registration dates on civil status forms sit inside the lower-middle zone (58%-89%).
                parts = [('TOÀN TRANG', (0, 1))]
            else:
                parts = [('ĐẦU TRANG', (0, HEADER[profile]))]
                if profile != 'classification':
                    parts.append(('CUỐI TRANG', (.89, 1)))
            bands = [(name, image.crop((0, round(image.height * start),
                                       image.width, max(1, round(image.height * end)))))
                     for name, (start, end) in parts]
            if profile in ('van-ban-di', 'tu-phap') and all(
                    lo == 255 for lo, _ in bands[0][1].getextrema()):
                full.add(page)
                continue
            labels = LABEL_HEIGHT * len(bands)
            scale = min(1, WIDTH / image.width, (HEIGHT - labels) / sum(v.height for _, v in bands))
            sizes = [(name, v.resize((max(1, int(v.width * scale)), max(1, int(v.height * scale))),
                                     Image.Resampling.LANCZOS))
                     for name, v in bands]
            card = Image.new('RGB', (sizes[0][1].width, sum(v.height for _, v in sizes) + labels), 'white')
            y = 0
            for i, (name, band) in enumerate(sizes):
                label(card, y, f'PDF PAGE {page:06d}   {name}' if i == 0 else name)
                card.paste(band, (0, y + LABEL_HEIGHT))
                y += band.height + LABEL_HEIGHT
            if cards and height + card.height + 4 > HEIGHT:
                yield save(cards), blanks, full
                blanks, full = set(), set()
                cards, height = [], 0
            height += card.height + (4 if cards else 0)
            cards.append((page, card))
    if cards or blanks or full:
        yield save(cards) if cards else None, blanks, full

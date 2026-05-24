import argparse
import json
import sys
import tempfile
from pathlib import Path


def add_dependency_path(path: str) -> None:
    if path and path not in sys.path:
        sys.path.insert(0, path)


SLIDE_W = 13.333333
SLIDE_H = 7.5
TITLE_BLUE = "003BFF"
TITLE_Y = 0.15
TITLE_H = 0.55
UNIFORM_SCALE = SLIDE_H / 1000.0
ARROW_CHAR = "\uf0e0"
BODY_RIGHT_MARGIN = 0.25
BODY_FONT_MAX = 24
BODY_FONT_MIN = 22
BODY_LINE_HEIGHT_AT_24 = 0.38
BODY_VERTICAL_GAP = 0.08
PICTURE_VERTICAL_GAP = 0.08
SLIDE_BOTTOM_MARGIN = 0.06
CONTENT_TOP_MIN = TITLE_Y + TITLE_H + 0.08
LAYOUT_CANDIDATES = (
    (24, 1.50, 0.00),
    (24, 1.35, 0.00),
    (24, 1.20, 0.00),
    (24, 1.00, 0.00),
    (24, 1.08, 0.00),
    (24, 0.96, 0.00),
    (24, 0.96, -0.18),
    (24, 0.96, 0.18),
    (23, 1.35, 0.00),
    (23, 1.20, 0.00),
    (23, 1.00, 0.00),
    (23, 0.96, 0.00),
    (23, 0.92, 0.00),
    (23, 0.92, -0.18),
    (23, 0.92, 0.18),
    (22, 1.20, 0.00),
    (22, 1.00, 0.00),
    (22, 0.96, 0.00),
    (22, 0.92, 0.00),
    (22, 0.88, 0.00),
    (22, 0.88, -0.18),
    (22, 0.88, 0.18),
)


def find_one(base: Path, patterns: list[str], label: str) -> Path:
    matches: list[Path] = []
    for pattern in patterns:
        matches.extend(sorted(base.glob(pattern)))
    matches = [path for path in matches if path.is_file()]
    if not matches:
        raise FileNotFoundError(f"Could not find {label} in {base}")
    return matches[0]


def clean_text(text: str) -> str:
    return (
        text.replace("\uf0e0", ARROW_CHAR)
        .replace("\uf0d8", "-")
        .replace("\uf0b7", "-")
        .replace("", "->")
        .replace("", ARROW_CHAR)
        .strip()
    )


def add_text_runs(paragraph, text: str, font_name: str, font_size: int, color: str) -> None:
    from pptx.dml.color import RGBColor
    from pptx.util import Pt

    pending = []

    def flush_pending() -> None:
        if not pending:
            return
        run = paragraph.add_run()
        run.text = "".join(pending)
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor.from_string(color)
        pending.clear()

    for char in text:
        if char == ARROW_CHAR:
            flush_pending()
            run = paragraph.add_run()
            run.text = ARROW_CHAR
            run.font.name = "Wingdings"
            run.font.size = Pt(font_size)
            run.font.color.rgb = RGBColor.from_string(color)
        else:
            pending.append(char)
    flush_pending()


def text_bbox_to_inches(bbox):
    x1, y1, x2, y2 = bbox
    return (
        x1 / 1000 * SLIDE_W,
        y1 / 1000 * SLIDE_H,
        (x2 - x1) / 1000 * SLIDE_W,
        (y2 - y1) / 1000 * SLIDE_H,
    )


def image_box_to_inches(bbox):
    x1, y1, x2, y2 = bbox
    cx = ((x1 + x2) / 2) / 1000 * SLIDE_W
    w = (x2 - x1) * UNIFORM_SCALE
    h = (y2 - y1) * UNIFORM_SCALE
    return (cx - w / 2, y1 / 1000 * SLIDE_H, w, h)


def crop_pdf_region(doc, page_idx: int, bbox, out_dir: Path, zoom: float = 4.0) -> Path:
    page = doc[page_idx]
    rect = page.rect
    clip = fitz.Rect(
        bbox[0] / 1000 * rect.width,
        bbox[1] / 1000 * rect.height,
        bbox[2] / 1000 * rect.width,
        bbox[3] / 1000 * rect.height,
    )
    pad_x = rect.width * 0.002
    pad_y = rect.height * 0.002
    clip = fitz.Rect(
        max(rect.x0, clip.x0 - pad_x),
        max(rect.y0, clip.y0 - pad_y),
        min(rect.x1, clip.x1 + pad_x),
        min(rect.y1, clip.y1 + pad_y),
    )
    out = out_dir / f"p{page_idx:03d}_{bbox[0]}_{bbox[1]}_{bbox[2]}_{bbox[3]}.png"
    if not out.exists():
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
        pix.save(out)
    return out


def add_title(slide, text: str, bbox):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_textbox(Inches(0), Inches(TITLE_Y), Inches(SLIDE_W), Inches(TITLE_H))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = None
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_text_runs(p, clean_text(text), "Comic Sans MS", 36, TITLE_BLUE)
    return (0, TITLE_Y, SLIDE_W, TITLE_H)


def estimate_wrapped_line_count(lines, width: float, font_size: int) -> int:
    char_width = 0.105 * (font_size / 24)
    capacity = max(12, int(width / char_width))
    count = 0
    for line in lines:
        count += max(1, (len(line) + capacity - 1) // capacity)
    return count


def body_text_geometry(text: str, bbox, font_size: int = BODY_FONT_MAX, x_shift: float = 0.0):
    x, y, _, h = text_bbox_to_inches(bbox)
    x = min(max(0.0, x + x_shift), SLIDE_W - BODY_RIGHT_MARGIN - 0.2)
    w = max(SLIDE_W - x - BODY_RIGHT_MARGIN, 0.2)
    lines = (clean_text(text) or "").splitlines() or [""]
    line_height = BODY_LINE_HEIGHT_AT_24 * (font_size / 24)
    h = max(h, estimate_wrapped_line_count(lines, w, font_size) * line_height)
    return x, y, w, h, lines


def body_collision_geometry(text: str, bbox, font_size: int = BODY_FONT_MAX, x_shift: float = 0.0):
    x, y, w, h, lines = body_text_geometry(text, bbox, font_size, x_shift)
    longest = max((len(line) for line in lines), default=0)
    estimated_text_w = max(0.45, longest * 0.13 * (font_size / 24))
    original_x, _, original_w, _ = text_bbox_to_inches(bbox)
    visual_w = min(w, max(original_w, estimated_text_w))
    return x, y, visual_w, h


def add_body_text(
    slide,
    text: str,
    bbox,
    y_override: float | None = None,
    font_size: int = BODY_FONT_MAX,
    x_shift: float = 0.0,
):
    from pptx.util import Inches, Pt

    x, y, w, h, lines = body_text_geometry(text, bbox, font_size, x_shift)
    if y_override is not None:
        y = y_override
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(max(w, 0.05)), Inches(max(h, 0.05)))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = 1.1
        p.space_after = Pt(0)
        add_text_runs(p, line, "Arial", font_size, "000000")
    return (x, y, w, h)


def picture_geometry(image_path: Path, bbox, scale: float = 1.0):
    box_x, box_y, box_w, box_h = image_box_to_inches(bbox)
    if box_w <= 0 or box_h <= 0:
        return None

    with Image.open(image_path) as im:
        img_w, img_h = im.size
    if img_w <= 0 or img_h <= 0:
        return None
    img_aspect = img_w / img_h
    box_aspect = box_w / box_h
    if img_aspect >= box_aspect:
        w = box_w
        h = w / img_aspect
    else:
        h = box_h
        w = h * img_aspect
    w *= scale
    h *= scale
    x = box_x + (box_w - w) / 2
    y = box_y + (box_h - h) / 2
    return x, y, w, h


def add_picture_keep_aspect(slide, image_path: Path, bbox, y_override: float | None = None, scale: float = 1.0):
    from pptx.util import Inches

    geom = picture_geometry(image_path, bbox, scale)
    if geom is None:
        return None
    x, y, w, h = geom
    if y_override is not None:
        y = y_override
    slide.shapes.add_picture(str(image_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    return (x, y, w, h)


def x_overlap_ratio(a, b) -> float:
    left = max(a[0], b[0])
    right = min(a[0] + a[2], b[0] + b[2])
    overlap = max(0.0, right - left)
    return overlap / max(min(a[2], b[2]), 0.01)


def avoid_vertical_collisions(geom, placed, gap: float) -> float:
    x, y, w, h = geom
    new_y = y
    for prior in placed:
        if x_overlap_ratio((x, new_y, w, h), prior) < 0.12:
            continue
        prior_bottom = prior[1] + prior[3]
        if new_y < prior_bottom + gap and new_y + h > prior[1] + gap:
            new_y = prior_bottom + gap
    max_y = max(0.0, SLIDE_H - h - SLIDE_BOTTOM_MARGIN)
    return min(new_y, max_y)


def shifted_geom(geom, y):
    return (geom[0], y, geom[2], geom[3])


def layout_atoms(atoms):
    for atom in atoms:
        atom["y"] = atom["draw_geom"][1]

    for _ in range(4):
        # Forward pass: remove overlaps by pushing later atoms downward.
        for idx, atom in enumerate(atoms):
            y = max(atom["y"], CONTENT_TOP_MIN)
            for prior in atoms[:idx]:
                geom = shifted_geom(atom["coll_geom"], y)
                prior_geom = shifted_geom(prior["coll_geom"], prior["y"])
                if x_overlap_ratio(geom, prior_geom) < 0.12:
                    continue
                prior_bottom = prior_geom[1] + prior_geom[3]
                if y < prior_bottom + atom["gap"] and y + geom[3] > prior_geom[1] + atom["gap"]:
                    y = prior_bottom + atom["gap"]
            atom["y"] = y

        overflow = any(atom["y"] + atom["draw_geom"][3] > SLIDE_H - SLIDE_BOTTOM_MARGIN for atom in atoms)
        if not overflow:
            continue

        # Backward pass: if the chain hits the slide bottom, pull it upward while preserving order.
        for idx in range(len(atoms) - 1, -1, -1):
            atom = atoms[idx]
            max_y = SLIDE_H - atom["draw_geom"][3] - SLIDE_BOTTOM_MARGIN
            y = min(atom["y"], max_y)
            for later in atoms[idx + 1 :]:
                geom = shifted_geom(atom["coll_geom"], y)
                later_geom = shifted_geom(later["coll_geom"], later["y"])
                if x_overlap_ratio(geom, later_geom) < 0.12:
                    continue
                if y + geom[3] > later_geom[1] - atom["gap"] and y < later_geom[1] + later_geom[3]:
                    y = later_geom[1] - atom["gap"] - geom[3]
            atom["y"] = max(CONTENT_TOP_MIN, y)

    for atom in atoms:
        max_y = SLIDE_H - atom["draw_geom"][3] - SLIDE_BOTTOM_MARGIN
        atom["y"] = min(max(atom["y"], CONTENT_TOP_MIN), max_y)
    return atoms


def overlap_penalty(atoms) -> float:
    penalty = 0.0
    for idx, atom in enumerate(atoms):
        geom = shifted_geom(atom["coll_geom"], atom["y"])
        for other in atoms[:idx]:
            other_geom = shifted_geom(other["coll_geom"], other["y"])
            if x_overlap_ratio(geom, other_geom) < 0.12:
                continue
            top = max(geom[1], other_geom[1])
            bottom = min(geom[1] + geom[3], other_geom[1] + other_geom[3])
            if bottom > top:
                penalty += bottom - top
    return penalty


def bottom_pressure(atoms) -> float:
    pressure = 0.0
    bottom_limit = SLIDE_H - SLIDE_BOTTOM_MARGIN
    for atom in atoms:
        bottom = atom["y"] + atom["draw_geom"][3]
        if bottom > bottom_limit:
            pressure += bottom - bottom_limit
        elif bottom > bottom_limit - 0.08:
            pressure += (bottom - (bottom_limit - 0.08)) * 0.25
    return pressure


def build_atoms(atom_specs, body_font_size: int, picture_scale: float, text_x_shift: float):
    atoms = []
    for spec in atom_specs:
        if spec["kind"] == "picture":
            geom = picture_geometry(spec["image_path"], spec["bbox"], picture_scale)
            if geom is None:
                continue
            atoms.append(
                {
                    **spec,
                    "draw_geom": geom,
                    "coll_geom": geom,
                    "gap": PICTURE_VERTICAL_GAP,
                    "picture_scale": picture_scale,
                }
            )
        elif spec["kind"] == "text":
            atoms.append(
                {
                    **spec,
                    "draw_geom": body_text_geometry(spec["text"], spec["bbox"], body_font_size, text_x_shift)[:4],
                    "coll_geom": body_collision_geometry(spec["text"], spec["bbox"], body_font_size, text_x_shift),
                    "gap": BODY_VERTICAL_GAP,
                    "body_font_size": body_font_size,
                    "text_x_shift": text_x_shift,
                }
            )
    return atoms


def choose_layout(atom_specs):
    best = None
    for body_font_size, picture_scale, text_x_shift in LAYOUT_CANDIDATES:
        atoms = layout_atoms(build_atoms(atom_specs, body_font_size, picture_scale, text_x_shift))
        score = (
            overlap_penalty(atoms) * 1000
            + bottom_pressure(atoms) * 300
            + (BODY_FONT_MAX - body_font_size) * 1.2
            + abs(picture_scale - 1.0) * 2
            + max(0.0, 1.0 - picture_scale) * 2
            - max(0.0, picture_scale - 1.0) * 3
            + abs(text_x_shift) * 2
        )
        if best is None or score < best[0]:
            best = (score, atoms, body_font_size, picture_scale, text_x_shift)
    return best[1] if best else []


def should_crop_as_original(item) -> bool:
    typ = item.get("type")
    text = item.get("text", "")
    if typ in ("equation", "image", "chart"):
        return True
    if typ in ("text", "header") and (
        "$" in text or "\\" in text or "??" in text or "∀" in text or "triangledown" in text
    ):
        return True
    if typ == "list":
        return any("$" in x or "??" in x for x in item.get("list_items", []))
    return False


def top_title_items(page_items):
    candidates = [
        item
        for item in page_items
        if item.get("type") in ("text", "header")
        and item.get("bbox")
        and item.get("text")
        and item["bbox"][2] - item["bbox"][0] > 40
        and item["bbox"][3] - item["bbox"][1] > 15
    ]
    if not candidates:
        return set()
    non_math_candidates = [
        item
        for item in candidates
        if "$" not in item.get("text", "")
        and "\\" not in item.get("text", "")
        and "??" not in item.get("text", "")
    ]
    if non_math_candidates:
        candidates = non_math_candidates
    top = min(candidates, key=lambda item: (item["bbox"][1], item["bbox"][0]))
    return {id(top)}


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert a MinerU PDF export folder to a 16:9 PPTX deck.")
    parser.add_argument("mineru_dir", type=Path)
    parser.add_argument("out_pptx", type=Path)
    parser.add_argument("--pages", type=int, help="Number of pages to convert. Defaults to all detected pages.")
    parser.add_argument("--content-json", type=Path, help="Explicit MinerU *_content_list.json path.")
    parser.add_argument("--pdf", type=Path, help="Explicit source/origin PDF path.")
    parser.add_argument("--deps", default=".deps")
    args = parser.parse_args()

    add_dependency_path(args.deps)
    global fitz, Image
    import fitz
    from PIL import Image
    from pptx import Presentation
    from pptx.util import Inches

    mineru_dir = args.mineru_dir.expanduser().resolve()
    content_path = args.content_json.expanduser().resolve() if args.content_json else find_one(
        mineru_dir,
        ["*_content_list.json", "content_list.json"],
        "MinerU content list JSON",
    )
    pdf_path = args.pdf.expanduser().resolve() if args.pdf else find_one(
        mineru_dir,
        ["*_origin.pdf", "origin.pdf", "*.pdf"],
        "source PDF",
    )
    items = json.loads(content_path.read_text(encoding="utf-8"))
    doc = fitz.open(pdf_path)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]
    tmp = Path(tempfile.mkdtemp(prefix="mineru_pptx_v5_"))

    max_page_from_items = max((item.get("page_idx", -1) for item in items), default=-1) + 1
    page_count = args.pages if args.pages is not None else max_page_from_items
    page_count = min(page_count, len(doc), max_page_from_items)
    page_items = {idx: [] for idx in range(page_count)}
    for item in items:
        idx = item.get("page_idx")
        if idx in page_items:
            page_items[idx].append(item)

    for page_idx in range(page_count):
        slide = prs.slides.add_slide(blank)
        title_ids = top_title_items(page_items[page_idx])
        atom_specs = []
        for item in sorted(page_items[page_idx], key=lambda x: (x.get("bbox", [0, 0, 0, 0])[1], x.get("bbox", [0, 0, 0, 0])[0])):
            bbox = item.get("bbox")
            if not bbox:
                continue
            typ = item.get("type")
            if typ in ("aside_text", "footer", "page_number"):
                continue

            if id(item) in title_ids:
                add_title(slide, item.get("text", ""), bbox)
                continue

            if should_crop_as_original(item):
                image_path = None
                if typ in ("image", "chart") and item.get("img_path"):
                    img = mineru_dir / item["img_path"]
                    if img.exists():
                        image_path = img
                if image_path is None:
                    image_path = crop_pdf_region(doc, page_idx, bbox, tmp)
                geom = picture_geometry(image_path, bbox)
                if geom is not None:
                    atom_specs.append(
                        {
                            "kind": "picture",
                            "image_path": image_path,
                            "bbox": bbox,
                        }
                    )
                continue

            if typ == "list":
                text = "\n".join(item.get("list_items", []))
                atom_specs.append(
                    {
                        "kind": "text",
                        "text": text,
                        "bbox": bbox,
                    }
                )
            elif typ in ("text", "header"):
                text = item.get("text", "")
                atom_specs.append(
                    {
                        "kind": "text",
                        "text": text,
                        "bbox": bbox,
                    }
                )

        for atom in choose_layout(atom_specs):
            if atom["kind"] == "picture":
                add_picture_keep_aspect(
                    slide,
                    atom["image_path"],
                    atom["bbox"],
                    y_override=atom["y"],
                    scale=atom.get("picture_scale", 1.0),
                )
            elif atom["kind"] == "text":
                add_body_text(
                    slide,
                    atom["text"],
                    atom["bbox"],
                    y_override=atom["y"],
                    font_size=atom.get("body_font_size", BODY_FONT_MAX),
                    x_shift=atom.get("text_x_shift", 0.0),
                )

    args.out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(args.out_pptx)
    print(args.out_pptx)
    print(f"slides {page_count}")
    print(f"content_json {content_path}")
    print(f"pdf {pdf_path}")


if __name__ == "__main__":
    main()

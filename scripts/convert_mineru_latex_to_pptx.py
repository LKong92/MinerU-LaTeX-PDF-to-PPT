import argparse
import re
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path


SLIDE_W = 13.333333
SLIDE_H = 7.5
TITLE_BLUE = "003BFF"
BODY_RIGHT_MARGIN = 0.35


def add_dependency_path(path: str) -> None:
    if path and path not in sys.path:
        sys.path.insert(0, path)


def find_tex(path: Path) -> Path:
    path = path.expanduser().resolve()
    if path.is_file():
        return path
    matches = sorted(path.glob("MinerU_latex_*.tex")) or sorted(path.glob("*.tex"))
    if not matches:
        raise FileNotFoundError(f"Could not find a LaTeX file in {path}")
    return matches[0]


def prepare_latex_input(path: Path) -> tuple[Path, list[Path]]:
    path = path.expanduser().resolve()
    if path.is_file() and path.suffix.lower() == ".zip":
        tmp = Path(tempfile.mkdtemp(prefix="mineru_latex_zip_"))
        with zipfile.ZipFile(path) as archive:
            archive.extractall(tmp)
        return find_tex(tmp), [path.parent]
    return find_tex(path), [path.parent if path.is_file() else path]


def find_nearby_layout_inputs(tex_path: Path, extra_roots: list[Path] | None = None) -> tuple[Path, Path, Path] | None:
    candidates = [tex_path.parent, tex_path.parent.parent]
    candidates.extend(extra_roots or [])
    for base in candidates:
        if not base.exists() or not base.is_dir():
            continue
        content = sorted(base.glob("*_content_list.json"))
        pdf = sorted(base.glob("*_origin.pdf")) or sorted(base.glob("*.pdf"))
        if content and pdf:
            preferred = [path for path in content if "_v2" not in path.stem]
            return base, (preferred or content)[0], pdf[0]
    return None


def delegate_to_coordinate_converter(tex_path: Path, out_pptx: Path, deps: str, extra_roots: list[Path] | None = None) -> bool:
    layout_inputs = find_nearby_layout_inputs(tex_path, extra_roots)
    if layout_inputs is None:
        return False
    base, content_json, pdf = layout_inputs
    converter = Path(__file__).with_name("convert_mineru_to_pptx.py")
    cmd = [
        sys.executable,
        str(converter),
        str(base),
        str(out_pptx),
        "--content-json",
        str(content_json),
        "--pdf",
        str(pdf),
        "--deps",
        deps,
    ]
    subprocess.run(cmd, check=True)
    print("latex entry delegated_to_coordinate_layout")
    print(f"tex {tex_path}")
    return True


def read_braced(text: str, open_idx: int) -> tuple[str, int]:
    if text[open_idx] != "{":
        raise ValueError("Expected opening brace")
    depth = 0
    out: list[str] = []
    idx = open_idx
    while idx < len(text):
        char = text[idx]
        escaped = idx > 0 and text[idx - 1] == "\\"
        if char == "{" and not escaped:
            depth += 1
            if depth > 1:
                out.append(char)
        elif char == "}" and not escaped:
            depth -= 1
            if depth == 0:
                return "".join(out), idx + 1
            out.append(char)
        else:
            if depth >= 1:
                out.append(char)
        idx += 1
    raise ValueError("Unclosed brace")


def strip_label_prefix(text: str) -> str:
    return re.sub(r"^\s*\\label\{[^}]*\}", "", text, flags=re.S).strip()


def unwrap_texorpdfstring(text: str) -> str:
    marker = r"\texorpdfstring"
    if not text.startswith(marker):
        return text
    idx = len(marker)
    while idx < len(text) and text[idx].isspace():
        idx += 1
    if idx >= len(text) or text[idx] != "{":
        return text
    try:
        first, _ = read_braced(text, idx)
        return first
    except ValueError:
        return text


def clean_latex_text(text: str) -> str:
    text = unwrap_texorpdfstring(text)
    replacements = {
        r"\textbackslash": "\\",
        r"\_": "_",
        r"\%": "%",
        r"\&": "&",
        r"\{": "{",
        r"\}": "}",
        r"\thinspace": " ",
        r"\quad": " ",
        r"\qquad": " ",
        "``": '"',
        "''": '"',
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = re.sub(r"\\label\{[^}]*\}", "", text)
    text = re.sub(r"\\href\{([^}]*)\}\{([^}]*)\}", r"\2", text)
    text = re.sub(r"\\url\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\(boldsymbol|mathbf|mathsf|mathrm|pmb|text|operatorname)\s*\{([^{}]*)\}", r"\2", text)
    text = re.sub(r"\\[a-zA-Z]+(\*?)", lambda m: "\\" + m.group(0).lstrip("\\") if m.group(0) in (r"\nabla", r"\partial") else "", text)
    text = text.replace("{", "").replace("}", "")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


@dataclass
class ContentPart:
    kind: str
    value: str


@dataclass
class Section:
    title: str
    content: str
    parts: list[ContentPart] = field(default_factory=list)


@dataclass
class SlideSpec:
    title: str
    headers: list[str] = field(default_factory=list)
    parts: list[ContentPart] = field(default_factory=list)


def extract_sections(tex: str) -> list[Section]:
    if r"\begin{document}" in tex:
        tex = tex.split(r"\begin{document}", 1)[1]
    if r"\end{document}" in tex:
        tex = tex.split(r"\end{document}", 1)[0]

    matches = list(re.finditer(r"\\section(?:\[[^\]]*\])?\s*\{", tex, flags=re.S))
    sections: list[Section] = []
    for idx, match in enumerate(matches):
        title, end = read_braced(tex, match.end() - 1)
        next_start = matches[idx + 1].start() if idx + 1 < len(matches) else len(tex)
        content = strip_label_prefix(tex[end:next_start])
        section = Section(clean_latex_text(title), content)
        section.parts = parse_content_parts(content)
        sections.append(section)
    return sections


def parse_content_parts(content: str) -> list[ContentPart]:
    content = strip_label_prefix(content)
    image_pattern = re.compile(r"\\pandocbounded\{\\includegraphics(?:\[[^\]]*\])?\{([^}]*)\}\}", re.S)
    parts: list[ContentPart] = []
    cursor = 0
    for match in image_pattern.finditer(content):
        before = content[cursor:match.start()]
        parts.extend(text_to_parts(before))
        parts.append(ContentPart("image", match.group(1).strip()))
        cursor = match.end()
    parts.extend(text_to_parts(content[cursor:]))
    return [part for part in parts if part.value.strip()]


def text_to_parts(text: str) -> list[ContentPart]:
    text = re.sub(r"\\begin\{enumerate\}|\\end\{enumerate\}|\\tightlist|\\def\\labelenumi\{[^}]*\}|\\setcounter\{enumi\}\{[^}]*\}", "", text)
    text = re.sub(r"\\item\s*", "\n- ", text)
    text = re.sub(r"\\\[(.*?)\\\]", lambda m: "\n$$\n" + m.group(1).strip() + "\n$$\n", text, flags=re.S)
    text = re.sub(r"\\begin\{array\}.*?\\end\{array\}", lambda m: m.group(0).replace("\n", " "), text, flags=re.S)
    text = clean_latex_text(text)
    if not text:
        return []
    blocks = []
    for chunk in re.split(r"\n\s*\n", text):
        chunk = chunk.strip()
        if chunk:
            blocks.append(ContentPart("text", chunk))
    return blocks


def section_has_content(section: Section) -> bool:
    return bool(section.parts)


def compact_count(slide: SlideSpec) -> int:
    text_len = sum(len(part.value) for part in slide.parts if part.kind == "text")
    image_count = sum(1 for part in slide.parts if part.kind == "image")
    return text_len + image_count * 350


def should_append_without_header(current: SlideSpec | None, section: Section) -> bool:
    if current is None:
        return False
    if compact_count(current) > 900:
        return False
    next_weight = sum(len(part.value) for part in section.parts if part.kind == "text")
    next_weight += sum(350 for part in section.parts if part.kind == "image")
    return compact_count(current) + next_weight < 1100


def build_slide_specs(sections: list[Section]) -> list[SlideSpec]:
    slides: list[SlideSpec] = []
    pending_headers: list[str] = []
    current: SlideSpec | None = None
    for section in sections:
        if not section_has_content(section):
            pending_headers.append(section.title)
            continue

        if pending_headers:
            if current is not None:
                slides.append(current)
            current = SlideSpec(title=section.title, headers=pending_headers[:], parts=section.parts[:])
            pending_headers.clear()
        elif current is not None and should_append_without_header(current, section):
            current.parts.append(ContentPart("heading", section.title))
            current.parts.extend(section.parts)
        else:
            if current is not None:
                slides.append(current)
            current = SlideSpec(title=section.title, parts=section.parts[:])

    if current is not None:
        slides.append(current)
    return slides


def estimate_lines(text: str, chars_per_line: int) -> int:
    return sum(max(1, (len(line) + chars_per_line - 1) // chars_per_line) for line in text.splitlines() or [""])


def add_run(paragraph, text: str, font_name: str, size: int, color: str) -> None:
    from pptx.dml.color import RGBColor
    from pptx.util import Pt

    run = paragraph.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)


def add_text_box(slide, text: str, x: float, y: float, w: float, h: float, size: int, color: str = "000000", font: str = "Arial", bold: bool = False):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Inches, Pt

    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(max(h, 0.05)))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    lines = text.splitlines() or [text]
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(0)
        p.line_spacing = 1.05
        run = p.add_run()
        run.text = line
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor.from_string(color)
    return shape


def resolve_image(tex_dir: Path, rel_path: str) -> Path | None:
    path = (tex_dir / rel_path).resolve()
    if path.exists():
        return path
    alt = (tex_dir.parent / rel_path).resolve()
    if alt.exists():
        return alt
    return None


def add_picture_fit(slide, image_path: Path, x: float, y: float, max_w: float, max_h: float):
    from PIL import Image
    from pptx.util import Inches

    with Image.open(image_path) as img:
        iw, ih = img.size
    if iw <= 0 or ih <= 0:
        return 0.0
    scale = min(max_w / iw, max_h / ih)
    w = iw * scale
    h = ih * scale
    slide.shapes.add_picture(str(image_path), Inches(x + (max_w - w) / 2), Inches(y), width=Inches(w), height=Inches(h))
    return h


def render_slide(prs, blank, slide_spec: SlideSpec, tex_dir: Path):
    slide = prs.slides.add_slide(blank)
    header_text = " / ".join(h for h in slide_spec.headers if h)
    title_y = 0.12
    if header_text:
        add_text_box(slide, header_text, 0.35, 0.08, 12.65, 0.22, 11, "666666", "Arial")
        title_y = 0.28

    add_text_box(slide, slide_spec.title, 0.35, title_y, 12.65, 0.55, 30 if len(slide_spec.title) < 55 else 24, TITLE_BLUE, "Comic Sans MS", True)

    y = title_y + 0.75
    usable_h = SLIDE_H - y - 0.25
    text_weight = sum(estimate_lines(part.value, 72) for part in slide_spec.parts if part.kind in ("text", "heading"))
    image_count = sum(1 for part in slide_spec.parts if part.kind == "image")
    body_size = 18
    if text_weight > 22 or image_count >= 2:
        body_size = 15
    if text_weight > 34:
        body_size = 12
    if text_weight > 48:
        body_size = 10

    image_max_h = 2.15 if image_count == 1 else 1.45
    if text_weight > 30:
        image_max_h = 1.15

    for part in slide_spec.parts:
        if y > SLIDE_H - 0.35:
            break
        if part.kind == "heading":
            h = 0.26
            add_text_box(slide, clean_latex_text(part.value), 0.55, y, 12.1, h, max(13, body_size + 2), TITLE_BLUE, "Arial", True)
            y += h + 0.05
        elif part.kind == "text":
            text = part.value
            chars_per_line = 90 if body_size <= 12 else 72
            h = max(0.22, estimate_lines(text, chars_per_line) * (body_size / 72.0) * 1.25)
            h = min(h, max(0.25, SLIDE_H - y - 0.18))
            font = "Cambria Math" if "$" in text or "\\" in text else "Arial"
            add_text_box(slide, text, 0.55, y, 12.1, h, body_size, "000000", font)
            y += h + 0.06
        elif part.kind == "image":
            image_path = resolve_image(tex_dir, part.value)
            if image_path is None:
                continue
            max_h = min(image_max_h, SLIDE_H - y - 0.18)
            if max_h <= 0.15:
                continue
            used_h = add_picture_fit(slide, image_path, 1.1, y, 11.1, max_h)
            y += used_h + 0.08

    return slide


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert a MinerU LaTeX ZIP/folder/.tex export to a 16:9 PPTX deck.")
    parser.add_argument("latex_input", type=Path, help="MinerU_latex_*.zip, extracted MinerU LaTeX folder, or .tex file")
    parser.add_argument("out_pptx", type=Path)
    parser.add_argument("--deps", default=".codex_deps", help="Directory containing python-pptx dependencies")
    parser.add_argument("--latex-only", action="store_true", help="Do not use nearby MinerU JSON/PDF layout data")
    args = parser.parse_args()

    add_dependency_path(args.deps)
    from pptx import Presentation
    from pptx.util import Inches

    tex_path, extra_roots = prepare_latex_input(args.latex_input)
    if not args.latex_only and delegate_to_coordinate_converter(tex_path, args.out_pptx, args.deps, extra_roots):
        return

    tex_dir = tex_path.parent
    sections = extract_sections(tex_path.read_text(encoding="utf-8"))
    slides = build_slide_specs(sections)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]
    for slide_spec in slides:
        render_slide(prs, blank, slide_spec, tex_dir)

    args.out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(args.out_pptx)
    print(args.out_pptx)
    print(f"slides {len(slides)}")
    print(f"tex {tex_path}")


if __name__ == "__main__":
    main()

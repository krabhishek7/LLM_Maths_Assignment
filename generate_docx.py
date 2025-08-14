import re
from pathlib import Path

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image, ImageDraw, ImageFont
import textwrap
import os


TAG_TITLE = "@title"
TAG_DESCRIPTION = "@description"
TAG_QUESTION = "@question"
TAG_INSTRUCTION = "@instruction"
TAG_DIFFICULTY = "@difficulty"
TAG_ORDER = "@Order"
TAG_OPTION = "@option"
TAG_OPTION_CORRECT = "@@option"
TAG_EXPLANATION = "@explanation"
TAG_SUBJECT = "@subject"
TAG_UNIT = "@unit"
TAG_TOPIC = "@topic"
TAG_PLUSMARKS = "@plusmarks"


def parse_shadow_markdown(md_text: str):
    title = None
    description = None
    questions = []
    current = None

    def finalize_current():
        nonlocal current
        if current and current.get("question_text"):
            current.setdefault("options", [])
            questions.append(current)
        current = None

    for raw_line in md_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        if line.startswith(TAG_TITLE):
            title = line[len(TAG_TITLE):].strip()
            continue
        if line.startswith(TAG_DESCRIPTION):
            description = line[len(TAG_DESCRIPTION):].strip()
            continue

        if line.startswith(TAG_QUESTION):
            finalize_current()
            current = {
                "order": None,
                "question_text": line[len(TAG_QUESTION):].strip(),
                "instruction": None,
                "difficulty": None,
                "options": [],
                "explanation": None,
                "subject": None,
                "unit": None,
                "topic": None,
                "plusmarks": None,
            }
            continue

        if current is None:
            continue

        if line.startswith(TAG_INSTRUCTION):
            current["instruction"] = line[len(TAG_INSTRUCTION):].strip()
        elif line.startswith(TAG_DIFFICULTY):
            current["difficulty"] = line[len(TAG_DIFFICULTY):].strip()
        elif line.startswith(TAG_ORDER):
            current["order"] = line[len(TAG_ORDER):].strip()
        elif line.startswith(TAG_OPTION_CORRECT):
            option_text = line[len(TAG_OPTION_CORRECT):].strip()
            current["options"].append((option_text, True))
        elif line.startswith(TAG_OPTION):
            option_text = line[len(TAG_OPTION):].strip()
            current["options"].append((option_text, False))
        elif line.startswith(TAG_EXPLANATION):
            current["explanation"] = line[len(TAG_EXPLANATION):].strip()
        elif line.startswith(TAG_SUBJECT):
            current["subject"] = line[len(TAG_SUBJECT):].strip()
        elif line.startswith(TAG_UNIT):
            current["unit"] = line[len(TAG_UNIT):].strip()
        elif line.startswith(TAG_TOPIC):
            current["topic"] = line[len(TAG_TOPIC):].strip()
        elif line.startswith(TAG_PLUSMARKS):
            current["plusmarks"] = line[len(TAG_PLUSMARKS):].strip()
        else:

            if current.get("explanation"):
                current["explanation"] = (current["explanation"] + " " + line).strip()

    finalize_current()
    return title, description, questions


def _wrap_text(text: str, width: int) -> str:
    if not text:
        return ""
    return "\n".join(textwrap.wrap(text, width=width))


def _generate_question_image(out_path: Path, q_number: str, question_text: str):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    width, height = 1200, 400
    bg_color = (255, 255, 255)
    title_color = (22, 64, 129)
    text_color = (0, 0, 0)

    img = Image.new("RGB", (width, height), bg_color)
    draw = ImageDraw.Draw(img)

    font_paths = [
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/Library/Fonts/Arial.ttf",
        "/System/Library/Fonts/Supplemental/Tahoma.ttf",
    ]
    title_font = None
    body_font = None
    for p in font_paths:
        if os.path.exists(p):
            try:
                title_font = ImageFont.truetype(p, 36)
                body_font = ImageFont.truetype(p, 28)
                break
            except Exception:
                continue
    if title_font is None:
        title_font = ImageFont.load_default()
        body_font = ImageFont.load_default()

    title_text = f"Question {q_number}"
    draw.text((40, 30), title_text, fill=title_color, font=title_font)

    wrapped = _wrap_text(question_text, width=70)
    draw.multiline_text((40, 100), wrapped, fill=text_color, font=body_font, spacing=6)

    img.save(str(out_path), format="PNG")


def attach_images_to_questions(questions: list, base_dir: Path):
    images_dir = base_dir / "images"
    for idx, q in enumerate(questions, start=1):
        qnum = q.get("order") or str(idx)
        out_path = images_dir / f"q{qnum}.png"
        q_text = q.get("question_text", "")

        try:
            order_int = int(str(qnum).rstrip('b')) if isinstance(qnum, str) else int(qnum)
        except Exception:
            order_int = idx

        made = False
        if order_int == 2:
            _draw_shape_sequence(out_path)
            made = True
        elif order_int == 6:
            _draw_altitude_line_graph(out_path)
            made = True
        elif order_int == 10:
            _draw_segment_midpoints(out_path)
            made = True
        elif order_int == 17:
            _draw_grid_shading(out_path, rows=2, cols=3, shaded_count=4)
            made = True
        elif order_int == 19:
            _draw_right_triangle(out_path, leg_a=6, leg_b=8)
            made = True
        elif order_int == 21:
            _draw_punch_card(out_path)
            made = True
        elif order_int == 24:
            _draw_inscribed_circle(out_path, side=400)
            made = True

        if made:
            q["image_path"] = str(out_path)


def _get_font(size: int):
    font_paths = [
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/Library/Fonts/Arial.ttf",
        "/System/Library/Fonts/Supplemental/Tahoma.ttf",
    ]
    for p in font_paths:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _draw_shape_sequence(out_path: Path):
    width, height = 1200, 260
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    title_font = _get_font(32)
    d.text((30, 20), "Repeating Shapes", fill=(22, 64, 129), font=title_font)

    shapes = ["triangle", "square", "circle", "pentagon"]
    start_x = 50
    y = 140
    spacing = 260
    size = 80
    for i in range(8):
        shape = shapes[i % len(shapes)]
        x = start_x + i * spacing // 2
        _draw_shape(d, shape, x, y, size)
    img.save(str(out_path), format="PNG")


def _draw_shape(d: ImageDraw.ImageDraw, shape: str, cx: int, cy: int, size: int):
    half = size // 2
    if shape == "square":
        d.rectangle((cx - half, cy - half, cx + half, cy + half), outline=(0, 0, 0), width=3)
    elif shape == "circle":
        d.ellipse((cx - half, cy - half, cx + half, cy + half), outline=(0, 0, 0), width=3)
    elif shape == "triangle":
        pts = [(cx, cy - half), (cx - half, cy + half), (cx + half, cy + half)]
        d.polygon(pts, outline=(0, 0, 0))
    elif shape == "pentagon":
        pts = []
        for k in range(5):
            angle = (54 + 72 * k) * 3.14159 / 180.0
            px = cx + half * 0.95 * float(__import__('math').cos(angle))
            py = cy - half * 0.95 * float(__import__('math').sin(angle))
            pts.append((px, py))
        d.polygon(pts, outline=(0, 0, 0))
    else:
        d.rectangle((cx - half, cy - half, cx + half, cy + half), outline=(0, 0, 0), width=3)


def _draw_altitude_line_graph(out_path: Path):
    width, height = 1200, 500
    margin = 80
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    title_font = _get_font(32)
    axis_font = _get_font(20)
    d.text((30, 20), "Altitude During a Hike", fill=(22, 64, 129), font=title_font)

    d.line((margin, height - margin, width - margin, height - margin), fill=(0, 0, 0), width=3)
    d.line((margin, height - margin, margin, margin), fill=(0, 0, 0), width=3)
    d.text((width - margin - 60, height - margin + 10), "Time (h)", fill=(0, 0, 0), font=axis_font)
    d.text((10, margin - 30), "Altitude (m)", fill=(0, 0, 0), font=axis_font)

    def sx(t):
        return margin + (width - 2 * margin) * (t / 4.0)

    def sy(a):
        return height - margin - (height - 2 * margin) * ((a - 200) / (560 - 200))

    pts = [(0, 200), (4, 560)]
    for i in range(len(pts) - 1):
        x1, y1 = sx(pts[i][0]), sy(pts[i][1])
        x2, y2 = sx(pts[i + 1][0]), sy(pts[i + 1][1])
        d.line((x1, y1, x2, y2), fill=(31, 119, 180), width=4)

    for t in range(0, 5):
        x = sx(t)
        d.line((x, height - margin, x, height - margin + 8), fill=(0, 0, 0), width=2)
        d.text((x - 5, height - margin + 12), str(t), fill=(0, 0, 0), font=axis_font)
    for a in [200, 300, 400, 500, 560]:
        y = sy(a)
        d.line((margin - 8, y, margin, y), fill=(0, 0, 0), width=2)
        d.text((20, y - 10), str(a), fill=(0, 0, 0), font=axis_font)

    img.save(str(out_path), format="PNG")


def _draw_grid_shading(out_path: Path, rows: int, cols: int, shaded_count: int):
    cell = 120
    pad = 40
    width = cols * cell + 2 * pad
    height = rows * cell + 2 * pad
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle((pad, pad, width - pad, height - pad), outline=(0, 0, 0), width=3)
    shaded = 0
    for r in range(rows):
        for c in range(cols):
            x1 = pad + c * cell
            y1 = pad + r * cell
            x2 = x1 + cell
            y2 = y1 + cell
            d.rectangle((x1, y1, x2, y2), outline=(0, 0, 0), width=1)
            if shaded < shaded_count:
                d.rectangle((x1 + 4, y1 + 4, x2 - 4, y2 - 4), fill=(200, 220, 255))
                shaded += 1
    img.save(str(out_path), format="PNG")


def _draw_segment_midpoints(out_path: Path):
    width, height = 1200, 220
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    font = _get_font(24)
    y = height // 2
    margin = 100
    d.line((margin, y, width - margin, y), fill=(0, 0, 0), width=4)
    xs = [margin, margin + 300, margin + 600, width - margin]
    labels = ["R", "S", "T", "V"]
    for x, label in zip(xs, labels):
        d.ellipse((x - 6, y - 6, x + 6, y + 6), fill=(0, 0, 0))
        d.text((x - 8, y + 12), label, fill=(0, 0, 0), font=font)
    img.save(str(out_path), format="PNG")


def _draw_right_triangle(out_path: Path, leg_a: int, leg_b: int):
    width, height = 800, 600
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    font = _get_font(22)
    origin = (120, 450)
    ax = origin[0] + 480
    ay = origin[1]
    bx = origin[0]
    by = origin[1] - 360
    d.line((origin[0], origin[1], ax, ay), fill=(0, 0, 0), width=3)
    d.line((origin[0], origin[1], bx, by), fill=(0, 0, 0), width=3)
    d.line((bx, by, ax, ay), fill=(0, 0, 0), width=3)
    d.text(((origin[0] + ax) // 2, ay + 10), f"{leg_a}", fill=(0, 0, 0), font=font)
    d.text((bx - 40, (origin[1] + by) // 2 - 10), f"{leg_b}", fill=(0, 0, 0), font=font)
    d.rectangle((origin[0], origin[1] - 40, origin[0] + 40, origin[1]), outline=(0, 0, 0), width=2)
    img.save(str(out_path), format="PNG")


def _draw_punch_card(out_path: Path):
    width, height = 500, 500
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    pad = 60
    d.rectangle((pad, pad, width - pad, height - pad), outline=(0, 0, 0), width=4)
    d.ellipse((pad + 60, pad + 80, pad + 110, pad + 130), fill=(0, 0, 0))
    d.ellipse((width - pad - 130, height - pad - 110, width - pad - 80, height - pad - 60), fill=(0, 0, 0))
    img.save(str(out_path), format="PNG")


def _draw_inscribed_circle(out_path: Path, side: int = 400):
    pad = 60
    width = side + 2 * pad
    height = side + 2 * pad
    img = Image.new("RGB", (width, height), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle((pad, pad, pad + side, pad + side), outline=(0, 0, 0), width=4)
    d.ellipse((pad, pad, pad + side, pad + side), outline=(0, 0, 0), width=4)
    img.save(str(out_path), format="PNG")


def build_docx(title: str, description: str, questions: list, output_path: Path):
    doc = Document()

    if title:
        t = doc.add_paragraph(title)
        t.style = doc.styles["Title"]
        t.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if description:
        p = doc.add_paragraph(description)
        p_format = p.paragraph_format
        p_format.space_after = Pt(12)

    for idx, q in enumerate(questions, start=1):
        order_label = q.get("order") or str(idx)
   
        heading = doc.add_paragraph()
        run = heading.add_run(f"Q{order_label}. ")
        run.bold = True
        run.font.size = Pt(12)
        heading.add_run(q.get("question_text", ""))

        if q.get("instruction"):
            instr = doc.add_paragraph()
            r = instr.add_run(q["instruction"])
            r.italic = True

        meta_parts = []
        if q.get("difficulty"):
            meta_parts.append(f"Difficulty: {q['difficulty']}")
        if q.get("plusmarks"):
            meta_parts.append(f"Marks: {q['plusmarks']}")
        if meta_parts:
            doc.add_paragraph(" | ".join(meta_parts))

        if q.get("options"):
            for opt_text, is_correct in q["options"]:
                para = doc.add_paragraph(style=None)
                run = para.add_run("- ")
                run.bold = True
                para.add_run(opt_text)
                if is_correct:
                    para.add_run("  (Correct)")

        image_path = q.get("image_path")
        if image_path and Path(image_path).exists():
            try:
                doc.add_picture(image_path, width=Inches(6.0))
            except Exception:
                pass

        if q.get("explanation"):
            expl = doc.add_paragraph()
            r1 = expl.add_run("Explanation: ")
            r1.bold = True
            expl.add_run(q["explanation"])

        tags = []
        if q.get("subject"):
            tags.append(f"Subject: {q['subject']}")
        if q.get("unit"):
            tags.append(f"Unit: {q['unit']}")
        if q.get("topic"):
            tags.append(f"Topic: {q['topic']}")
        if tags:
            doc.add_paragraph(" | ".join(tags))
        doc.add_paragraph("")

    doc.save(str(output_path))


def main():
    md_path = Path("shadow-questions.md")
    if not md_path.exists():
        raise SystemExit("shadow-questions.md not found in the current directory.")

    md_text = md_path.read_text(encoding="utf-8")
    title, description, questions = parse_shadow_markdown(md_text)
    attach_images_to_questions(questions, md_path.parent)

    output_path = Path("Shadow_Assessment_25_Shadow_Questions.docx")
    build_docx(title, description, questions, output_path)
    print(f"Generated: {output_path.resolve()}")


if __name__ == "__main__":
    main()



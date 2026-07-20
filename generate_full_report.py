import json
import re
import urllib.request
from pathlib import Path
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics

BASE_DIR = Path(__file__).resolve().parent
DOCX_PATH = BASE_DIR / "client_responses.docx"
MAP_PATH = BASE_DIR / "ai_studio_code.txt"
OUTPUT_PATH = BASE_DIR / "Rienzie_Discovery_Report_Full.pdf"
LOGO_PATH = BASE_DIR / "logo.png"
SCALE = 1440.0 / 1120.0

TEAL = HexColor("#004F6E")
CORAL = HexColor("#FA613E")
GREY = HexColor("#F0F3F5")
DARK = HexColor("#111111")


def install_font():
    def try_register(path):
        if not path:
            return False
        full_path = Path(path)
        if full_path.exists():
            try:
                pdfmetrics.registerFont(TTFont("Jost", str(full_path)))
                return True
            except Exception:
                return False
        return False

    candidates = [
        BASE_DIR / "Jost-Regular.ttf",
        BASE_DIR / "Jost-Medium.ttf",
        Path("C:/Windows/Fonts/Jost-Regular.ttf"),
        Path("C:/Windows/Fonts/Jost-Medium.ttf"),
        Path("C:/Windows/Fonts/SegoeUI.ttf"),
        Path("C:/Windows/Fonts/Arial.ttf"),
    ]
    for path in candidates:
        if try_register(path):
            return "Jost"

    for url, filename in [
        ("https://fonts.gstatic.com/s/jost/v20/92zPtBhPNqw79Ij1E865zBUv7myjJQVG.ttf", BASE_DIR / "Jost-Regular.ttf"),
        ("https://fonts.gstatic.com/s/jost/v20/92zPtBhPNqw79Ij1E865zBUv7myRJQVG.ttf", BASE_DIR / "Jost-Medium.ttf"),
    ]:
        try:
            urllib.request.urlretrieve(url, str(filename))
        except Exception:
            continue
        if try_register(filename):
            return "Jost"

    return "Helvetica"

FONT = install_font()


def clean(text: str) -> str:
    return " ".join(text.replace("\n", " ").split())


def extract_docx_data(path: Path):
    doc = Document(path)
    paragraphs = [clean(p.text) for p in doc.paragraphs if clean(p.text)]
    tables = []
    for table in doc.tables:
        rows = []
        for row in table.rows:
            rows.append([clean(cell.text) for cell in row.cells])
        tables.append(rows)

    title = next((p for p in paragraphs if "DISCOVERY REPORT" in p.upper()), "Discovery Report")
    student_name = next((p for p in paragraphs if p.startswith("Rienzie") and "Nunes" in p), paragraphs[4] if len(paragraphs) > 4 else "Rienzie")
    first_name = student_name.split()[0]

    page_headings = [p for p in paragraphs if p.startswith("PAGE")]

    def find_table_by_header(header, tables):
        for table in tables:
            if table and table[0] and any(header.lower() in str(cell).lower() for cell in table[0]):
                return table
        return []

    mi_table = find_table_by_header("Intrapersonal", tables) or (tables[0] if tables else [])
    ria_table = find_table_by_header("Social", tables) or (tables[1] if len(tables) > 1 else [])
    personality_table = find_table_by_header("Dimension", tables) or (tables[2] if len(tables) > 2 else [])
    skills_table = find_table_by_header("Verbal Ability", tables) or (tables[3] if len(tables) > 3 else [])
    micro_actions_table = tables[8] if len(tables) > 8 else []

    scores = {}
    for row in mi_table[1:] if len(mi_table) > 1 else []:
        if row and len(row) >= 3:
            score = re.findall(r"\d+", row[2])
            if score:
                scores[row[0]] = int(score[0])

    ria_map = {}
    for row in ria_table[1:] if len(ria_table) > 1 else []:
        if row and len(row) >= 3:
            name = row[0].split("(")[0].strip()
            score = re.findall(r"\d+", row[2])
            if score:
                ria_map[name] = int(score[0])

    personality_map = {}
    for row in personality_table[1:] if len(personality_table) > 1 else []:
        if row and len(row) >= 3:
            personality_map[row[0]] = row[1]

    skills_map = {}
    for row in skills_table[1:] if len(skills_table) > 1 else []:
        if row and len(row) >= 3:
            skills_map[row[0]] = re.findall(r"\d+", row[2])

    interpersonal_score = scores.get("Interpersonal", 69)
    verbal_score = int(skills_map.get("Verbal Ability", [80])[0]) if skills_map.get("Verbal Ability") else 80
    feeling_score = int(personality_map.get("Feeling", "57").replace("%", "")) if personality_map.get("Feeling") else 57
    primary_code_letters = "".join([c for c in "SAE" if c in str(ria_map)]) or "SAE"

    micro_actions = []
    for row in micro_actions_table[1:] if len(micro_actions_table) > 1 else []:
        if row and len(row) >= 3:
            micro_actions.append(row[0])

    return {
        "title": title,
        "student_name": student_name,
        "first_name": first_name,
        "page_headings": page_headings,
        "interpersonal_score": interpersonal_score,
        "verbal_score": verbal_score,
        "feeling_score": feeling_score,
        "primary_code_letters": primary_code_letters,
        "micro_actions": micro_actions[:6],
        "paragraphs": paragraphs,
    }


def load_layout_map(path: Path):
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def draw_text(c, x, y, text, size=12, color=TEAL, align="left", weight="regular", max_width=None):
    c.setFont(FONT, size)
    c.setFillColor(color)

    if max_width is None:
        if align == "center":
            c.drawCentredString(x, y, text)
        else:
            c.drawString(x, y, text)
        return

    if pdfmetrics.stringWidth(text, FONT, size) <= max_width:
        if align == "center":
            c.drawCentredString(x, y, text)
        else:
            c.drawString(x, y, text)
        return

    words = text.split()
    line = ""
    line_height = int(size * 1.2)
    for w in words:
        candidate = (line + " " + w).strip()
        if pdfmetrics.stringWidth(candidate, FONT, size) <= max_width:
            line = candidate
        else:
            if align == "center":
                c.drawCentredString(x, y, line)
            else:
                c.drawString(x, y, line)
            y -= line_height
            line = w
    if line:
        if align == "center":
            c.drawCentredString(x, y, line)
        else:
            c.drawString(x, y, line)


def draw_background(c, title_text="", subtitle=""):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    c.setFillColor(TEAL)
    c.rect(0, 0, 1120, 10, fill=1, stroke=0)
    c.setFillColor(CORAL)
    c.rect(56, 54, 1008, 4, fill=1, stroke=0)
    if title_text:
        draw_text(c, 64, 560, title_text, size=24, color=CORAL)
    if subtitle:
        draw_text(c, 64, 520, subtitle, size=12, color=TEAL)


def draw_cover(c, data):
    c.setFillColor(HexColor("#FFFFFF"))
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    c.setFillColor(HexColor("#FFD1C4"))
    c.rect(0, 0, 560, 630, fill=1, stroke=0)

    draw_text(c, 280, 365, "Discovery Report", size=60, color=DARK, align="center", weight="extrabold")
    draw_text(c, 280, 295, data["student_name"], size=40, color=CORAL, align="center", weight="bold")

    if LOGO_PATH.exists():
        c.drawImage(
            str(LOGO_PATH),
            675,
            345,
            width=330,
            height=130,
            preserveAspectRatio=True,
            mask='auto',
        )
    draw_text(c, 840, 295, "Discover the real, shape the whole", size=30, color=CORAL, align="center")


def draw_toc(c, data):
    c.setFillColor(HexColor("#FFD1C4"))
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)

    c.setFillColor(TEAL)
    path = c.beginPath()
    path.moveTo(0, 630)
    path.lineTo(0, 360)
    path.curveTo(220, 320, 380, 420, 560, 360)
    path.curveTo(740, 300, 900, 420, 1120, 360)
    path.lineTo(1120, 630)
    path.close()
    c.drawPath(path, fill=1, stroke=0)

    c.setFillColor(CORAL)
    c.circle(1040, 560, 70, fill=1, stroke=0)
    c.setFillColor(TEAL)
    c.circle(1060, 570, 30, fill=1, stroke=0)

    draw_text(c, 80, 520, "What is inside", size=48, color=CORAL, weight="extrabold")

    items = [
        "01. The Discovery Process",
        f"02. The True Picture of {data['first_name']}",
        "03. The Awareness Quotient",
        "04. The Action Alignment Dashboard",
        "05. The Next Steps",
    ]
    y = 410
    for item in items:
        draw_text(c, 110, y, item, size=28, color=DARK, weight="regular")
        y -= 58

    if LOGO_PATH.exists():
        c.drawImage(
            str(LOGO_PATH),
            80,
            30,
            width=240,
            height=80,
            preserveAspectRatio=True,
            mask=[255, 255, 255],
        )

def draw_page_3(c, data):
    # Data Privacy & Non-clinical Disclaimer page
    c.setFillColor(HexColor("#FFFFFF"))
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)

    if LOGO_PATH.exists():
        logo_w = 420
        logo_h = 160
        c.drawImage(str(LOGO_PATH), (1120 - logo_w) / 2, 420, width=logo_w, height=logo_h, preserveAspectRatio=True, mask='auto')

    draw_text(c, 560, 380, "Data Privacy & Non-clinical Disclaimer", size=24, color=CORAL, align="center")

    y = 335
    draw_text(c, 120, y, "Thank you for providing your consent and facilitating your child's assent to participate in the Chisel study.", size=12, color=HexColor("#222222"))
    y -= 28

    sections = [
        ("Data Protection:", "We are committed to protecting your privacy. We process all data in alignment with applicable data protection law. Your information is treated with strict confidentiality and used solely for the purposes of this developmental study."),
        ("Nature of the Study:", "Please note that the Chisel framework is a developmental tool, not a clinical or diagnostic instrument. The insights provided are intended for self-awareness and personal growth; they are not a substitute for professional psychological advice, diagnosis, or treatment."),
        ("Recommendation:", "If you have concerns regarding mental health or require a clinical evaluation, we strongly recommend consulting a qualified healthcare professional or subject matter expert."),
    ]
    for label, text in sections:
        draw_text(c, 120, y, label, size=13, color=DARK, weight="bold")
        y -= 20
        words = text.split()
        line = ""
        max_w = 880
        for w in words:
            candidate = (line + " " + w).strip()
            if pdfmetrics.stringWidth(candidate, FONT, 12) > max_w:
                c.drawString(120, y, line)
                y -= 18
                line = w
            else:
                line = candidate
        if line:
            c.drawString(120, y, line)
            y -= 26

    if LOGO_PATH.exists():
        c.drawImage(str(LOGO_PATH), 20, 12, width=90, height=30, preserveAspectRatio=True, mask='auto')


def draw_section(c, title, body, page_no):
    draw_background(c, title, f"Page {page_no}")
    if body:
        y = 450
        for line in body[:12]:
            if len(line) > 120:
                line = line[:117] + "..."
            draw_text(c, 96, y, line, size=11, color=HexColor("#333333"))
            y -= 28


def draw_chart_page(c, data):
    draw_background(c, "Multiple Intelligence Profile", "Cognitive Profile")
    draw_text(c, 96, 460, f"Interpersonal: {data['interpersonal_score']}%", size=16, color=CORAL)
    c.setFillColor(CORAL)
    c.rect(96, 410, 320, 18, fill=1, stroke=0)
    c.setFillColor(TEAL)
    c.rect(96, 410, 320, 18, fill=0, stroke=1)


def draw_ria_page(c, data):
    draw_background(c, "RIASEC Interest Profile", "Career Orientation")
    draw_text(c, 96, 460, f"Primary Code: {data['primary_code_letters']}", size=18, color=TEAL)
    draw_text(c, 96, 420, "Social | Artistic | Enterprising", size=16, color=CORAL)


def draw_personality_page(c, data):
    draw_background(c, "Personality Profile", "Big 5")
    draw_text(c, 96, 460, f"Feeling: {data['feeling_score']}%", size=16, color=CORAL)
    c.setFillColor(TEAL)
    c.rect(320, 300, 380, 8, fill=1, stroke=0)
    c.setFillColor(CORAL)
    c.rect(320, 300, 380 * (data['feeling_score'] / 100.0), 8, fill=1, stroke=0)


def draw_skills_page(c, data):
    draw_background(c, "Skills & Abilities", "Growth Profile")
    draw_text(c, 96, 460, f"Verbal Ability: {data['verbal_score']}%", size=16, color=CORAL)
    c.setFillColor(TEAL)
    c.circle(220, 300, 60, stroke=1, fill=0)
    c.setStrokeColor(CORAL)
    c.arc(220, 300, 60, 90, 90 - (data['verbal_score'] * 3.6))


def draw_action_page(c, data):
    draw_background(c, "Action Alignment", data['student_name'])
    y = 440
    for action in data['micro_actions']:
        draw_text(c, 96, y, "• " + action, size=12, color=HexColor("#444444"))
        y -= 30


def scale_canvas(c):
    c.scale(SCALE, SCALE)


def build_pdf(output_path: Path, data):
    c = canvas.Canvas(str(output_path), pagesize=(1440, 810))
    c.setTitle("Rienzie Discovery Report")
    c.setAuthor("Chisel Discovery")

    # Render cover, TOC and a custom disclaimer page explicitly
    scale_canvas(c)
    draw_cover(c, data)
    c.showPage()

    scale_canvas(c)
    draw_toc(c, data)
    c.showPage()

    scale_canvas(c)
    draw_page_3(c, data)
    c.showPage()

    # Remaining pages (sections + supporting pages)
    pages = [
        ("section", "PAGE 1 — MULTIPLE INTELLIGENCES PROFILE"),
        ("section", "PAGE 2 — RIASEC INTEREST PROFILE"),
        ("section", "PAGE 3 — RIASEC ANALYSIS: SAE EXPLAINED"),
        ("section", "PAGE 4 — PERSONALITY PROFILE"),
        ("section", "PAGE 5 — SKILLS AND ABILITIES"),
        ("section", "PAGE 6 — RIENZIE'S CORE NEEDS"),
        ("section", "PAGE 7 — THE TRUE PICTURE: WHO IS RIENZIE?"),
        ("section", "PAGE 8 — THE ICEBERG MODEL"),
        ("section", "PAGE 9 — BRIGHT SPOTS"),
        ("section", "PAGE 10 — BLIND SPOTS"),
        ("section", "PAGE 11 — OVERALL AWARENESS SUMMARY"),
        ("section", "PAGE 12 — RIENZIE'S ACTIONS: HELPING OR HINDERING?"),
        ("section", "PAGE 13 — MYKE'S (FATHER'S) ACTIONS: HELPING OR HINDERING?"),
        ("section", "PAGE 14 — SUZANNE'S (MOTHER'S) ACTIONS: HELPING OR HINDERING?"),
        ("section", "PAGE 15 — NEXT STEPS"),
        ("chart", None),
        ("ria", None),
        ("personality", None),
        ("skills", None),
        ("action", None),
        ("chart", None),
        ("ria", None),
        ("personality", None),
        ("skills", None),
    ]

    for idx, (kind, title_text) in enumerate(pages, start=4):
        scale_canvas(c)
        if kind == "section":
            title = title_text.split("—", 1)[1].strip() if "—" in title_text else title_text
            body = [line for line in data["paragraphs"] if line and line.startswith("PAGE") is False][:14]
            draw_section(c, title, body, idx)
        elif kind == "chart":
            draw_chart_page(c, data)
        elif kind == "ria":
            draw_ria_page(c, data)
        elif kind == "personality":
            draw_personality_page(c, data)
        elif kind == "skills":
            draw_skills_page(c, data)
        elif kind == "action":
            draw_action_page(c, data)
        c.showPage()

    c.save()


def main():
    data = extract_docx_data(DOCX_PATH)
    build_pdf(OUTPUT_PATH, data)
    print(f"Created: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()

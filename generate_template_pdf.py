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
OUTPUT_PATH = BASE_DIR / "Rienzie_Discovery_Report_Template_out.pdf"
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
        ("https://fonts.gstatic.com/s/jost/v20/92zPtBhPNqw79Ij1E865zBUv7myjQVG.ttf", BASE_DIR / "Jost-Regular.ttf"),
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

    age_school = ""
    for para in paragraphs:
        if para.startswith("Age"):
            age_school = para
            break

    def find_table_by_header(header, tables):
        for table in tables:
            if table and table[0] and any(header.lower() in str(cell).lower() for cell in table[0]):
                return table
        return []

    mi_table = find_table_by_header("Intrapersonal", tables) or tables[0] if tables else []
    ria_table = find_table_by_header("Social", tables) or tables[1] if len(tables) > 1 else []
    personality_table = find_table_by_header("Dimension", tables) or tables[2] if len(tables) > 2 else []
    skills_table = find_table_by_header("Verbal Ability", tables) or tables[3] if len(tables) > 3 else []
    micro_actions_table = tables[8] if len(tables) > 8 else []

    scores = {}
    for row in mi_table[1:] if len(mi_table) > 1 else []:
        if row and len(row) >= 3:
            name = row[0]
            score = re.findall(r"\d+", row[2])
            if score:
                scores[name] = int(score[0])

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

    # Extract a few values for dynamic placement.
    interpersonal_score = scores.get("Interpersonal", 69)
    verbal_score = int(skills_map.get("Verbal Ability", [80])[0]) if skills_map.get("Verbal Ability") else 80
    feeling_score = int(personality_map.get("Feeling", "57").replace("%", "")) if personality_map.get("Feeling") else 57
    primary_code_letters = ''.join([c for c in "SAE" if c in str(ria_map)])
    if not primary_code_letters:
        primary_code_letters = "SAE"

    micro_actions = []
    for row in micro_actions_table[1:] if len(micro_actions_table) > 1 else []:
        if row and len(row) >= 3:
            micro_actions.append(row[0])

    return {
        "title": title,
        "student_name": student_name,
        "first_name": first_name,
        "age_school": age_school,
        "interpersonal_score": interpersonal_score,
        "verbal_score": verbal_score,
        "feeling_score": feeling_score,
        "primary_code_letters": primary_code_letters,
        "micro_actions": micro_actions[:6],
    }


def load_layout_map(path: Path):
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def draw_text(c, x, y, text, size=12, weight="regular", color=TEAL, align="left", max_width=None):
    c.setFont(FONT, size)
    c.setFillColor(color)

    # Simple wrapping based on measured string width
    if max_width is None:
        if align == "center":
            c.drawCentredString(x, y, text)
        else:
            c.drawString(x, y, text)
        return

    # If the whole text fits, draw it directly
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





def draw_page_2(c, data, layout):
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
    for item_text in items:
        draw_text(c, 110, y, item_text, size=28, color=DARK, weight="regular")
        y -= 58

    if LOGO_PATH.exists():
        c.drawImage(
            str(LOGO_PATH),
            80,
            30,
            width=240,
            height=80,
            preserveAspectRatio=True,
            mask='auto',
        )


def draw_page_3(c, data, layout):
    # Page 3 — Data Privacy & Non-clinical Disclaimer
    c.setFillColor(HexColor("#FFFFFF"))
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)

    # Large centered logo
    if LOGO_PATH.exists():
        logo_w = 420
        logo_h = 160
        c.drawImage(str(LOGO_PATH), (1120 - logo_w) / 2, 420, width=logo_w, height=logo_h, preserveAspectRatio=True, mask='auto')

    # Title under logo
    draw_text(c, 560, 380, "Data Privacy & Non-clinical Disclaimer", size=24, color=CORAL, align="center", weight="medium")

    # Body paragraphs with bold labels
    y = 335
    paragraph_lines = [
        "Thank you for providing your consent and facilitating your child's assent to participate in the Chisel study.",
        "",
    ]
    for line in paragraph_lines:
        draw_text(c, 120, y, line, size=12, color=HexColor("#222222"))
        y -= 20

    # Sections
    sections = [
        ("Data Protection:", "We are committed to protecting your privacy. We process all data in alignment with applicable data protection law. Your information is treated with strict confidentiality and used solely for the purposes of this developmental study."),
        ("Nature of the Study:", "Please note that the Chisel framework is a developmental tool, not a clinical or diagnostic instrument. The insights provided are intended for self-awareness and personal growth; they are not a substitute for professional psychological advice, diagnosis, or treatment."),
        ("Recommendation:", "If you have concerns regarding mental health or require a clinical evaluation, we strongly recommend consulting a qualified healthcare professional or subject matter expert."),
    ]
    for label, text in sections:
        draw_text(c, 120, y, label, size=13, color=DARK, weight="bold")
        y -= 20
        # wrap the paragraph approximately
        words = text.split()
        line = ""
        for w in words:
            if len(line) + len(w) + 1 > 90:
                draw_text(c, 120, y, line, size=12, color=HexColor("#333333"))
                y -= 18
                line = w
            else:
                line = (line + " " + w).strip()
        if line:
            draw_text(c, 120, y, line, size=12, color=HexColor("#333333"))
            y -= 26

    # Small chisel logo bottom-left
    if LOGO_PATH.exists():
        c.drawImage(str(LOGO_PATH), 20, 12, width=90, height=30, preserveAspectRatio=True, mask='auto')


def draw_page_7(c, data, layout):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    for item in layout:
        if item["page"] == 7 and item["element"] == "Cognitive Profile Header":
            draw_text(c, item["x_px"], 630 - item["y_px"], item["text"], size=24, weight="extrabold", color=CORAL)
        elif item["page"] == 7 and item["element"] == "Horizontal Bar: Interpersonal":
            bar_width = int(item["bar_width_max_px"] * (data["interpersonal_score"] / 100.0))
            c.setFillColor(CORAL)
            c.rect(item["x_px_label"], 630 - item["y_px_bar_start"] - 20, bar_width, 18, fill=1, stroke=0)
            c.setFillColor(TEAL)
            c.rect(item["x_px_label"], 630 - item["y_px_bar_start"] - 20, item["bar_width_max_px"], 18, fill=0, stroke=1)
            draw_text(c, item["x_px_label"], 630 - item["y_px_bar_start"] + 2, f"Interpersonal {data['interpersonal_score']}%", size=12, weight="bold", color=CORAL)


def draw_page_8(c, data, layout):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    for item in layout:
        if item["page"] == 8 and item["element"] == "RIASEC Block Social Accent":
            c.setFillColor(HexColor("#299F72"))
            c.roundRect(item["x_px"] - 32, 630 - item["y_px"] - 34, 64, 64, 10, fill=1, stroke=0)
            draw_text(c, item["x_px"], 630 - item["y_px"], item["text"], size=36, weight="black", color=HexColor("#FFFFFF"), align="center")
    draw_text(c, 220, 390, f"Primary Code: {data['primary_code_letters']}", size=18, weight="bold", color=TEAL)


def draw_page_10(c, data, layout):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    for item in layout:
        if item["page"] == 10 and item["element"] == "Big 5 Slider Label: Feeling":
            draw_text(c, item["x_px"], 630 - item["y_px"], item["text"].replace("{feeling}% Feeling", f"{data['feeling_score']}% Feeling"), size=11, weight="bold", color=CORAL, align="center")
    c.setFillColor(TEAL)
    c.rect(320, 300, 380, 8, fill=1, stroke=0)
    c.setFillColor(CORAL)
    c.rect(320, 300, 380 * (data["feeling_score"] / 100.0), 8, fill=1, stroke=0)


def draw_page_11(c, data, layout):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    for item in layout:
        if item["page"] == 11 and item["element"] == "Skills Ability Circle Verbal":
            c.setStrokeColor(TEAL)
            c.setLineWidth(10)
            c.circle(item["x_px"], 630 - item["y_px"], 52, stroke=1, fill=0)
            c.setStrokeColor(CORAL)
            c.arc(item["x_px"], 630 - item["y_px"], 52, 90, 90 - (data["verbal_score"] * 3.6))
            draw_text(c, item["x_px"], 630 - item["y_px"] - 6, f"{data['verbal_score']}%", size=12, weight="black", color=DARK, align="center")


def draw_page_14(c, data, layout):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    for item in layout:
        if item["page"] == 14 and item["element"] == "Iceberg Above Water Label":
            draw_text(c, item["x_px"], 630 - item["y_px"], item["text"], size=10, weight="bold", color=CORAL, align="center")
    c.setFillColor(TEAL)
    c.rect(100, 400, 160, 120, fill=1, stroke=0)
    c.setFillColor(CORAL)
    c.rect(260, 400, 160, 120, fill=1, stroke=0)
    draw_text(c, 180, 560, "What we see", size=12, weight="bold", color=TEAL)


def draw_page_21(c, data, layout):
    c.setFillColor(GREY)
    c.rect(0, 0, 1120, 630, fill=1, stroke=0)
    for item in layout:
        if item["page"] == 21 and item["element"] == "Action Slide Student Header":
            draw_text(c, item["x_px"], 630 - item["y_px"], item["text"].replace("{studentName}", data["student_name"]), size=24, weight="extrabold", color=CORAL)
        elif item["page"] == 21 and item["element"] == "Student Micro Actions Card List":
            y = item["y_px_start"]
            for action in data["micro_actions"]:
                draw_text(c, item["x_px"], 630 - y, "• " + action, size=11, weight="regular", color=HexColor("#444444"))
                y += item["y_px_spacing"]


def scale_canvas(c):
    c.scale(SCALE, SCALE)


def build_pdf(output_path: Path, data, layout_map):
    c = canvas.Canvas(str(output_path), pagesize=(1440, 810))
    c.setTitle("Rienzie Discovery Report")
    c.setAuthor("Chisel Discovery")

    # Start with page 2 (page 1 removed because it was duplicate)
    scale_canvas(c)
    draw_page_2(c, data, layout_map)
    c.showPage()

    # Disclaimer page
    scale_canvas(c)
    draw_page_3(c, data, layout_map)
    c.showPage()

    # Follow-up pages — ensure each page has its own scaling and showPage
    scale_canvas(c)
    draw_page_7(c, data, layout_map)
    c.showPage()

    scale_canvas(c)
    draw_page_8(c, data, layout_map)
    c.showPage()

    scale_canvas(c)
    draw_page_10(c, data, layout_map)
    c.showPage()

    scale_canvas(c)
    draw_page_11(c, data, layout_map)
    c.showPage()

    scale_canvas(c)
    draw_page_14(c, data, layout_map)
    c.showPage()

    scale_canvas(c)
    draw_page_21(c, data, layout_map)
    c.showPage()

    c.save()


def main():
    data = extract_docx_data(DOCX_PATH)
    layout_map = load_layout_map(MAP_PATH)
    build_pdf(OUTPUT_PATH, data, layout_map)
    print(f"Created: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
